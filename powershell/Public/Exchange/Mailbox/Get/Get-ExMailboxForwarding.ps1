
<#
	.SYNOPSIS
	Get mailbox forwarding configuration

	.DESCRIPTION
	Get mailbox forwarding configuration from ForwardingAddress, ForwardingSMTPAddress and Inbox Rules

	.EXAMPLE
	Get-ExMailboxForwarding

	Returns all mailboxes with forwarding configuration.

	.EXAMPLE
	Get-ExMailboxForwarding -Mailboxes "user1@example.com","user2@example.com"

	Returns forwarding configuration for specified mailboxes.

	.EXAMPLE
	Get-ExMailboxForwarding -ForwardingAndForwardingSMTPOnly

	Returns only mailboxes with ForwardingAddress or ForwardingSMTPAddress set.

	.EXAMPLE
	Get-ExMailboxForwarding -InboxRulesOnly

	Returns only mailboxes with inbox rules that forward emails.

	.PARAMETER ThrottleLimit
	Number of mailboxes whose inbox rules are read at the same time (default 10). Parallel processing needs PowerShell 7 and Exchange Online; otherwise, or with 1, the mailboxes are read one by one.
	Mailboxes that fail in parallel are read again sequentially.

	.EXAMPLE
	Get-ExMailboxForwarding -InboxRulesOnly -ThrottleLimit 5

	Reads the inbox rules of 5 mailboxes at a time.

	.PARAMETER ExportToExcel
	If specified, exports the results to an Excel file in the user's profile directory.

	.EXAMPLE
	Get-ExMailboxForwarding -ExportToExcel

	Exports results to an Excel file.

	.LINK
	https://ps365.clidsys.com/docs/commands/Get-ExMailboxForwarding

	.NOTES
	Which forwarding is applied when several are set (see the Precedence column in the output):
	1. ForwardingAddress: applied first. If it is set, ForwardingSMTPAddress and inbox rules are ignored.
	2. ForwardingSMTPAddress: used when ForwardingAddress is empty. If it is set, inbox rules are ignored.
	3. Inbox rules: only used when 1 and 2 are empty (or when DeliverToMailboxAndForward is set to $true).
	   See https://support.microsoft.com/en-us/help/3069075

	Who can configure forwarding:
	- ForwardingAddress and ForwardingSMTPAddress can be set by an administrator (Set-Mailbox) and, depending on the role assignment policy of the mailbox, by the user in OWA (Settings > Mail > Forwarding).
	  A user can therefore overwrite a value set by an administrator, and the reverse is true.
	- Inbox rules (forward or redirect) can be created by the user in Outlook or OWA.

	Whether a forwarding really works to an external address depends on the Remote Domain(s) (AutoForwardEnabled) and on the AutoForwardingMode of the outbound spam policy(ies).
	See ForwardingWorks in the output.
#>

function Get-ExMailboxForwarding {

    [CmdletBinding()]
    param (
        [Parameter(Mandatory = $false, position=0, ValueFromPipeline = $true, ValueFromPipelineByPropertyName = $true)]
        [ValidateNotNullOrEmpty()]
        [string[]]$Identity,

        [Parameter(Mandatory = $false)]
        [switch]$ForwardingAndForwardingSMTPOnly,

        [Parameter(Mandatory = $false)]
        [switch]$InboxRulesOnly,

        [Parameter(Mandatory = $false)]
        [ValidateRange(1, 20)]
        [int]$ThrottleLimit = 10,

        [Parameter(Mandatory = $false)]
        [switch]$ExportToExcel,

        [Parameter(Mandatory = $false, HelpMessage = 'Optional output directory for the Excel export (defaults to the user profile).')]
        [string]$ExportPath,

        [Parameter(Mandatory = $false)]
        [switch]$ExchangeOnPremise
    )

    begin { $pipelineIdentities = [System.Collections.Generic.List[string]]::new() }
    process {
        foreach ($pipelineIdentity in $Identity) { $pipelineIdentities.Add($pipelineIdentity) }
    }
    end {
        # Do not assign an empty array back to the validated parameter when no identity was supplied.
        $requestedIdentities = $pipelineIdentities.ToArray()
        $Mailboxes = @()
        function ConvertFrom-Recipient {
            param (
                [Parameter(Mandatory = $true)]
                [string]$Recipient
            )

            # "name" [EX:/o=ExchangeLabs/ou=Exchange Administrative Group (FYDIBOHF23SPDLT)/cn=Recipients/cn=xxxx] if recipient is an object in the organization (mailbox, mail contact, etc.)
            # "name" [SMTP: is not in the same organization

            if ($Recipient -like '*`[SMTP:*@*') {
                # need to escape the [
                $recipientConverted = ($Recipient -split 'SMTP:')[1].TrimEnd(']')
            }
            # we use the LegacyExchangeDN after the EX: to get the recipient domain
            elseif ($Recipient -like '*`[EX:*') {
                # remove the last character (])
                $temp = ($Recipient -split 'EX:')[1].TrimEnd(']')
                $recipientConverted = $hashRecipients[$temp]
            }
            else {
                $recipientConverted = 'unknown format'
            }

            return $recipientConverted
        }
        $mailboxesList = [System.Collections.Generic.List[PSCustomObject]]::new()
        $forwardList = [System.Collections.Generic.List[PSCustomObject]]::new()
        $forwardListMailboxSet = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        $inboxForwardList = [System.Collections.Generic.List[PSCustomObject]]::new()
        Assert-PS365ExchangeOnlineConnection
        Write-Host -ForegroundColor cyan 'Get Accepted Domain in Exchange Online to identify internal/external forward'
        $internalDomains = (Get-AcceptedDomain).DomainName
        $remoteDomains = Get-RemoteDomain
        foreach ($remoteDomain in $remoteDomains) {
            Write-Host "Remote Domain '$remotedomain' AutoForwardEnabled: $($remoteDomain.AutoForwardEnabled)" -ForegroundColor Cyan
        }

        # Enabled transport rules that look like they block external forwarding (heuristic, to be verified manually):
        # condition on auto-forward messages or on external recipients + action reject/delete
        $blockingTransportRules = @()
        try {
            $blockingTransportRules = @(Get-TransportRule -ResultSize Unlimited -ErrorAction Stop | Where-Object {
                    $_.State -eq 'Enabled' -and
                    ($_.MessageTypeMatches -eq 'AutoForward' -or $_.SentToScope -eq 'NotInOrganization') -and
                    ($_.RejectMessageReasonText -or $_.RejectMessageEnhancedStatusCode -or $_.DeleteMessage)
                })
        }
        catch {
            Write-Warning "Unable to read transport rules: $($_.Exception.Message)"
        }
        foreach ($blockingTransportRule in $blockingTransportRules) {
            Write-Host "Transport rule that may block external forwarding: '$($blockingTransportRule.Name)'" -ForegroundColor Yellow
        }

        function Get-ForwardingRemoteDomainMatch {
            param (
                [Parameter(Mandatory = $true)]
                [string]$Domain
            )

            # The most specific remote domain wins ('*' is the default one). Longest matching DomainName = most specific.
            $matchedRemoteDomain = $remoteDomains |
                Where-Object { $Domain -like [string]$_.DomainName } |
                Sort-Object { ([string]$_.DomainName).Length } -Descending |
                Select-Object -First 1
            return $matchedRemoteDomain
        }
        if (-not $ExchangeOnPremise) {
            $outboundSpamPolicies = [array](Get-HostedOutboundSpamFilterPolicy)

            Write-Host -ForegroundColor Cyan "You have $($outboundSpamPolicies.Count) OutboundSpamPolicies":
            $outboundSpamRules = [array](Get-HostedOutboundSpamFilterRule)

            foreach ($outboundSpamPolicy in $outboundSpamPolicies) {

                # The default policy has no rule: it always applies to every sender not covered by a custom policy
                if ($outboundSpamPolicy.IsDefault) {
                    $state = 'Enabled'
                }
                else {
                    $state = ($outboundSpamRules | Where-Object { $_.HostedOutboundSpamFilterPolicy -eq $outboundSpamPolicy.Name }).State
                }

                if ($state -eq 'Enabled') {
                    $prefix = ''
                    $color = 'Cyan'
                }
                else {
                    $prefix = '[NOT ENABLED] '
                    $color = 'Gray'
                }

                Write-Host "- $prefix`OutboundSpamPolicy '$($outboundSpamPolicy.Name)' - AutoForwardingMode: $($outboundSpamPolicy.AutoForwardingMode)" -ForegroundColor $color

                $autoForwardMode = $outboundSpamPolicy.AutoForwardingMode

                if ($autoForwardMode -eq 'Automatic' -and $state -eq 'Enabled') {
                    Write-Host "Careful, the value 'Automatic is now the same as AutoForwardEnable=Off, means autoForward is disabled even if the Remote domain(s) are configured with AutoForwardEnable = `$true
		Sources:
		https://office365itpros.com/2020/11/12/microsoft-clamps-down-mail-forwarding-exchange-online/
		http://blog.icewolf.ch/archive/2020/10/06/how-to-control-the-many-ways-of-email-forwarding-in.aspx
		https://learn.microsoft.com/en-us/microsoft-365/security/office-365-security/external-email-forwarding?view=o365-worldwide
		https://techcommunity.microsoft.com/t5/exchange-team-blog/all-you-need-to-know-about-automatic-email-forwarding-in/ba-p/2074888

		RoadMap ID: MC221113" -ForeGround Yellow
                }
            }
        }
        $hashRecipients = @{}
        Write-Host -ForegroundColor Cyan 'Get all Exchange recipients'
        if (-not $ExchangeOnPremise) {
            $recipients = Get-EXORecipient -ResultSize Unlimited
        }
        else {
            $recipients = Get-Recipient -ResultSize Unlimited
        }
        $recipients | ForEach-Object {
            $hashRecipients.Add($_.Name, $_.PrimarySmtpAddress)
        }
        $properties = @('Identity', 'Name', 'DistinguishedName', 'PrimarySmtpAddress', 'ForwardingAddress', 'ForwardingSmtpAddress', 'DeliverToMailboxAndForward', 'LegacyExchangeDN', 'UserPrincipalName', 'DisplayName')
        if (-not $ExchangeOnPremise) {

            # Get-EOMailbox doesn't contain all the properties we need by default, so we need to specify them
            Get-EXOMailbox -ResultSize Unlimited -Properties $properties | Select-Object $properties | ForEach-Object {
                $mailboxesList.Add($_)
                $hashRecipients.Add($_.LegacyExchangeDN, $_.PrimarySmtpAddress)
            }

            Get-DistributionGroup -ResultSize Unlimited | ForEach-Object {
                $hashRecipients.Add($_.LegacyExchangeDN, $_.PrimarySmtpAddress)
            }

            Get-UnifiedGroup -ResultSize Unlimited | ForEach-Object {
                $hashRecipients.Add($_.LegacyExchangeDN, $_.PrimarySmtpAddress)
            }
        }
        else {
            Get-Mailbox -ResultSize Unlimited | Select-Object $properties | ForEach-Object {
                $mailboxesList.Add($_)
                $hashRecipients.Add($_.LegacyExchangeDN, $_.PrimarySmtpAddress)
            }

            Get-DistributionGroup -ResultSize Unlimited | ForEach-Object {
                $hashRecipients.Add($_.LegacyExchangeDN, $_.PrimarySmtpAddress)
            }
        }
        if ($requestedIdentities.Count -gt 0) {
            # Build a hashtable keyed on PrimarySMTPAddress for O(1) lookups instead of O(N*M)
            # linear scans when the caller passes multiple identities against a large mailbox list.
            $mailboxByPrimarySmtp = @{}
            foreach ($mbxObj in $mailboxesList) {
                $mailboxByPrimarySmtp[[string]$mbxObj.PrimarySMTPAddress] = $mbxObj
            }

            $tempMailboxesList = [System.Collections.Generic.List[PSCustomObject]]::new()
            foreach ($mbx in $requestedIdentities) {
                $mailbox = $mailboxByPrimarySmtp[$mbx]
                if ($mailbox) {
                    $tempMailboxesList.Add($mailbox)
                }
                else {
                    Write-Warning "$mbx mailbox not found."
                }
            }

            $mailboxesList = $tempMailboxesList
        }
        # else get all mailboxes
        else {
            # all mailboxes are in $mailboxesList
            # nothing to do here
        }
        if (-not($InboxRulesOnly)) {
            foreach ($mailbox in $mailboxesList) {
                Write-Host -ForegroundColor cyan "Processing ForwardingAddress|ForwardingSMTPAddress - $($mailbox.Name) - $($mailbox.PrimarySMTPAddress)"
                #$forward = $mailbox | Where-Object { ($null -ne $_.ForwardingSMTPAddress) -or ($null -ne $_.ForwardingAddress) } | Select-Object Name, PrimarySmtpAddress, ForwardingSMTPAddress, ForwardingAddress, @{Name = 'ForwardingAddressConvertSMTP'; Expression = { if ($null -ne $_.ForwardingAddress) { $hashRecipients[$_.ForwardingAddress] } } }, DeliverToMailboxAndForward

                <# --- Forwarding Address part ---
			ForwardingAddress is a RecipientIdParameter and used when you want to forward emails to a mail-enabled object.
			The target object should exists in your ActiveDirectory | Exchange Online as a mail-enabled object like MailUser, Contact or RemoteMailUser.
			If you do not have a mail-enabled object for your forwarding address then this will not work.
			ForwardingAddress can be set by using the -ForwardingAddress parameter in the command set-mailbox.
			#>

                if ($ExchangeOnPremise) {
                    $forwardingAddress = $mailbox | Where-Object { ($null -ne $_.ForwardingAddress) } | Select-Object Name, PrimarySmtpAddress, ForwardingAddress, @{Name = 'ForwardingAddressConverted'; Expression = { if ($null -ne $_.ForwardingAddress) { $hashRecipients[$_.ForwardingAddress.Name].Address } } }, DeliverToMailboxAndForward
                }
                else {
                    $forwardingAddress = $mailbox | Where-Object { ($null -ne $_.ForwardingAddress) } | Select-Object Name, PrimarySmtpAddress, ForwardingAddress, @{Name = 'ForwardingAddressConverted'; Expression = { if ($null -ne $_.ForwardingAddress) { $hashRecipients[$_.ForwardingAddress] } } }, DeliverToMailboxAndForward
                }

                #$forward = $mailbox | Where-Object { ($null -ne $_.ForwardingSMTPAddress -and -not($internalDomains -contains $_.ForwardingSMTPAddress.split('@')[1])) -or ($null -ne $_.ForwardingAddress -and -not($internalDomains -contains $hashRecipients[$_.ForwardingSMTPAddress].split('@')[1]) ) } | Select-Object Name, PrimarySmtpAddress, ForwardingSMTPAddress, ForwardingAddress, @{Name = 'ForwardingAddressConvertSMTP'; Expression = { if ($null -ne $_.ForwardingAddress) { $hashRecipients[$_.ForwardingAddress] } } }, DeliverToMailboxAndForward

                if ($null -ne $forwardingAddress) {
                    Write-Host -ForegroundColor yellow "$($mailbox.Name) - $($mailbox.PrimarySMTPAddress) - 1 forwardingAddress parameter found"

                    $recipientDomain = $forwardingAddress.ForwardingAddressConverted.Split('@')[1]

                    if ($internalDomains -contains $recipientDomain) {
                        $forwardingWorks = "True ($recipientDomain = internalDomain)"
                    }
                    elseif ($autoForwardMode -eq 'Automatic' -or $autoForwardMode -eq 'Off') {
                        $forwardingWorks = "False (Autoforward mode = $autoForwardMode)"
                    }
                    else {
                        $forwardingWorks = "True (Autoforward mode = $autoForwardMode) and address used is an internal object (contact or mailbox)"
                    }

                    $object = [PSCustomObject][ordered]@{
                        Identity                               = $mailbox.Identity
                        Name                                   = $mailbox.Name
                        DisplayName                            = $mailbox.DisplayName
                        PrimarySmtpAddress                     = $mailbox.PrimarySmtpAddress
                        UserPrincipalName                      = $mailbox.UserPrincipalName
                        ForwardingAddressConverted             = $forwardingAddress.ForwardingAddressConverted
                        ForwardType                            = 'ForwardingAddress'
                        ForwardScope                           = ''
                        Precedence                             = '-'
                        ForwardingAddress                      = $forwardingAddress.ForwardingAddress
                        ForwardingSMTPAddress                  = '-'
                        ForwardingWorks                        = $forwardingWorks
                        DeliverToMailboxAndForward             = $forwardingAddress.DeliverToMailboxAndForward
                        InboxRulePriority                      = '-'
                        InboxRuleEnabled                       = '-'
                        InboxRuleForwardAddressConverted       = '-'
                        InboxRuleRedirectTo                    = '-'
                        InboxRuleForwardTo                     = '-'
                        InboxRuleForwardAsAttachmentTo         = '-'
                        InboxRuleSendTextMessageNotificationTo = '-'
                        InboxRuleDescription                   = '-'
                    }

                    #Add object to an array
                    $forwardList.Add($object)
                    [void]$forwardListMailboxSet.Add([string]$mailbox.PrimarySmtpAddress)
                }

                <# --- Forwarding SMTP Address part ---
			On the other hand, ForwardingSMTPAddress, it is a ProxyAddresses Value and has lower priority than ForwardingAddress.
			You can set this attribute with a remote SMTP address even if there is no mail-enabled Object exists in your ActiveDirectory | Exchange Online
			User can set ForwardingSMTPAddress in OWA.
			The ForwardingSMTPAddress has a higher priority than InboxRule :
			'This is expected behavior. Forwarding on a mailbox overrides an inbox redirection rule. To enable the redirection rule, remove forwarding on the mailbox.'
			(https://support.microsoft.com/en-us/help/3069075/inbox-rule-to-redirect-messages-doesn-t-work-if-forwarding-is-set-up-o
			)

			#>
                $forwardingSMTPAddress = $mailbox | Where-Object { ($null -ne $_.ForwardingSMTPAddress) }
                #$forward = $mailbox | Where-Object { ($null -ne $_.ForwardingSMTPAddress -and -not($internalDomains -contains $_.ForwardingSMTPAddress.split('@')[1])) -or ($null -ne $_.ForwardingAddress -and -not($internalDomains -contains $hashRecipients[$_.ForwardingSMTPAddress].split('@')[1]) ) } | Select-Object Name, PrimarySmtpAddress, ForwardingSMTPAddress, ForwardingAddress, @{Name = 'ForwardingAddressConvertSMTP'; Expression = { if ($null -ne $_.ForwardingAddress) { $hashRecipients[$_.ForwardingAddress] } } }, DeliverToMailboxAndForward

                if ($null -ne $forwardingSMTPAddress) {
                    Write-Host -ForegroundColor yellow "$($mailbox.Name) - $($mailbox.PrimarySMTPAddress) - 1 forwardingSMTPAddress parameter found"

                    # O(1) HashSet lookup instead of an O(N) scan through $forwardList.PrimarySMTPAddress
                    if ($forwardListMailboxSet.Contains([string]$mailbox.PrimarySmtpAddress)) {
                        $precedence = 'ForwardingAddress is already set for this mailbox. ForwardingAddress has a higher priority than the ForwardingSMTPAddress. This ForwardingSMTPAddress is ignored'
                    }
                    else {
                        $precedence = '-'
                    }

                    if ($ExchangeOnPremise) {
                        # in exchange on premise, the ForwardingSMTPAddress is a ProxyAddress and is stored in the ProxyAddressesString attribute (the value is smtp:xxx)
                        $recipientDomain = $forwardingSMTPAddress.ForwardingSmtpAddress.ProxyAddressString.Split('@')[1]
                        $forwardingAddressConverted = $forwardingSMTPAddress.ForwardingSmtpAddress.ProxyAddressString.replace('smtp:', '')
                    }
                    else {
                        $recipientDomain = $forwardingSMTPAddress.forwardingSMTPAddress.Split('@')[1]
                        $forwardingAddressConverted = $forwardingSMTPAddress.forwardingSMTPAddress.replace('smtp:', '')
                    }


                    if ($internalDomains -contains $recipientDomain) {
                        $forwardingWorks = "True ($recipientDomain = internalDomain)"
                    }
                    elseif ($autoForwardMode -eq 'Automatic' -or $autoForwardMode -eq 'Off') {
                        $forwardingWorks = "False (Autoforward mode = $autoForwardMode)"
                    }
                    else {
                        $matchedRemoteDomain = Get-ForwardingRemoteDomainMatch -Domain $recipientDomain
                        if ($null -eq $matchedRemoteDomain) {
                            $forwardingWorks = "Maybe (Autoforward mode = $autoForwardMode), no RemoteDomain matches '$recipientDomain', check RemoteDomain(s) and TransportRule(s)"
                        }
                        elseif (-not $matchedRemoteDomain.AutoForwardEnabled) {
                            $forwardingWorks = "False (RemoteDomain '$($matchedRemoteDomain.Name)' [$($matchedRemoteDomain.DomainName)] AutoForwardEnabled = False)"
                        }
                        elseif ($blockingTransportRules.Count -gt 0) {
                            $forwardingWorks = "Maybe (RemoteDomain '$($matchedRemoteDomain.Name)' [$($matchedRemoteDomain.DomainName)] AutoForwardEnabled = True), check TransportRule(s) that may block external forwarding: $($blockingTransportRules.Name -join ', ')"
                        }
                        else {
                            $forwardingWorks = "True (Autoforward mode = $autoForwardMode, RemoteDomain '$($matchedRemoteDomain.Name)' [$($matchedRemoteDomain.DomainName)] AutoForwardEnabled = True, no blocking TransportRule found)"
                        }
                    }

                    $object = [PSCustomObject][ordered]@{
                        Identity                               = $mailbox.Identity
                        Name                                   = $mailbox.Name
                        DisplayName                            = $mailbox.DisplayName
                        PrimarySmtpAddress                     = $mailbox.PrimarySmtpAddress
                        UserPrincipalName                      = $mailbox.UserPrincipalName
                        ForwardingAddressConverted             = $forwardingAddressConverted
                        ForwardType                            = 'ForwardingSMTPAddress'
                        ForwardScope                           = ''
                        Precedence                             = $precedence
                        ForwardingAddress                      = '-'
                        ForwardingSMTPAddress                  = $forwardingSMTPAddress.ForwardingSMTPAddress
                        ForwardingWorks                        = $forwardingWorks
                        DeliverToMailboxAndForward             = $forwardingSMTPAddress.DeliverToMailboxAndForward
                        InboxRulePriority                      = '-'
                        InboxRuleEnabled                       = '-'
                        InboxRuleForwardAddressConverted       = '-'
                        InboxRuleRedirectTo                    = '-'
                        InboxRuleForwardTo                     = '-'
                        InboxRuleForwardAsAttachmentTo         = '-'
                        InboxRuleSendTextMessageNotificationTo = '-'
                        InboxRuleDescription                   = '-'
                    }

                    #Add object to an array
                    $forwardList.Add($object)
                    [void]$forwardListMailboxSet.Add([string]$mailbox.PrimarySmtpAddress)
                }
            }
        }
        $i = 0
        if (-not($ForwardingAndForwardingSMTPOnly)) {
            # Inbox rules read in parallel (PowerShell 7 + Exchange Online): each thread imports the temporary module
            # created by Connect-ExchangeOnline, which reuses the connection of this session.
            # Mailboxes that fail in parallel are read again sequentially in the loop below.
            $prefetchedInboxRules = @{}
            $exoModulePath = $null
            if ($PSVersionTable.PSVersion.Major -ge 7 -and -not $ExchangeOnPremise -and $ThrottleLimit -gt 1 -and $mailboxesList.Count -gt 1) {
                $exoModulePath = (Get-Command -Name Get-InboxRule -ErrorAction SilentlyContinue).Module.Path
            }

            if ($exoModulePath) {
                Write-Host -ForegroundColor Cyan "Processing Inbox rules of $($mailboxesList.Count) mailbox(es) with $ThrottleLimit concurrent thread(s)"
                $progress = [hashtable]::Synchronized(@{ Count = 0 })
                $mailboxesCount = $mailboxesList.Count

                $parallelResults = $mailboxesList | ForEach-Object -ThrottleLimit $ThrottleLimit -Parallel {
                    $mailbox = $_
                    $sync = $using:progress
                    [System.Threading.Monitor]::Enter($sync.SyncRoot)
                    try { $sync.Count++; $index = $sync.Count } finally { [System.Threading.Monitor]::Exit($sync.SyncRoot) }
                    Write-Host -ForegroundColor Cyan "Processing Inbox rules - $($mailbox.Name) - $($mailbox.PrimarySMTPAddress) [$index/$($using:mailboxesCount)]"

                    try {
                        Import-Module -Name $using:exoModulePath -DisableNameChecking -WarningAction SilentlyContinue -ErrorAction Stop
                        $rules = @(Get-InboxRule -Mailbox "$($mailbox.DistinguishedName)" -IncludeHidden -ErrorAction Stop | Where-Object { ($null -ne $_.ForwardTo) -or ($null -ne $_.ForwardAsAttachmentTo) -or ($null -ne $_.RedirectTo) -or ($_.SendTextMessageNotificationTo.count -gt 0) } | Select-Object Identity, Enabled, ForwardTo, ForwardAsAttachmentTo, RedirectTo, SendTextMessageNotificationTo, Description, Priority)
                        [PSCustomObject]@{ DistinguishedName = [string]$mailbox.DistinguishedName; Rules = $rules }
                    }
                    catch {
                        Write-Host -ForegroundColor Yellow "$($mailbox.PrimarySMTPAddress) - failed in parallel, will be retried sequentially: $($_.Exception.Message)"
                    }
                }

                foreach ($parallelResult in $parallelResults) {
                    $prefetchedInboxRules[$parallelResult.DistinguishedName] = $parallelResult.Rules
                }
            }

            foreach ($mailbox in $mailboxesList) {
                if ($prefetchedInboxRules.ContainsKey([string]$mailbox.DistinguishedName)) {
                    $inboxForwardRules = @($prefetchedInboxRules[[string]$mailbox.DistinguishedName])
                }
                else {
                    $i++
                    Write-Host -ForegroundColor cyan "Processing Inbox rules - $($mailbox.Name) - $($mailbox.PrimarySMTPAddress) [$i/$($mailboxesList.count - $prefetchedInboxRules.Count)]"

                    $inboxForwardRules = @(Get-InboxRule -Mailbox "$($mailbox.DistinguishedName)" -IncludeHidden | Where-Object { ($null -ne $_.ForwardTo) -or ($null -ne $_.ForwardAsAttachmentTo) -or ($null -ne $_.RedirectTo) -or ($_.SendTextMessageNotificationTo.count -gt 0) }) | Select-Object Identity, Enabled, ForwardTo, ForwardAsAttachmentTo, RedirectTo, SendTextMessageNotificationTo, Description, Priority
                }

                if ($inboxForwardRules.count -gt 0) {
                    Write-Host -ForegroundColor yellow "$($mailbox.Name) - $($mailbox.PrimarySMTPAddress) - $(($inboxForwardRules ).count) forward rule(s) found"
                }

                foreach ($inboxForwardRule in $inboxForwardRules) {
                    # O(1) HashSet lookup instead of an O(N) scan over $forwardList.PrimarySMTPAddress
                    if ($forwardListMailboxSet.Contains([string]$mailbox.PrimarySmtpAddress)) {
                        $precedence = 'ForwardingAddress | ForwardingSMTPAddress is already set for this mailbox. They have a higher priority than inbox rules. This inbox rule will be ignored unless DeliverToMailboxAndForward is set to $true'
                    }
                    else {
                        $precedence = '-'
                    }

                    # ForwardTo, ForwardAsAttachmentTo, RedirectTo are in the following format:
                    # "name" [EX:/o=ExchangeLabs/ou=Exchange Administrative Group (FYDIBOHF23SPDLT)/cn=Recipients/cn=xxxx] if recipient is an object in the organization (mailbox, mail contact, etc.)
                    # "name" [SMTP: is not in the same organization
                    # ForwardTo, ForwardAsAttachmentTo, RedirectTo can be a list of recipients
                    # SendTextMessageNotificationTo is a list of phone numbers

                    foreach ($forwardTo in $inboxForwardRule.ForwardTo) {

                        if ($ExchangeOnPremise) {
                            $inboxForwardRuleDescription = $inboxForwardRule.description.ToString().replace("`t", '') # delete line breaks and tabs
                        }
                        else {
                            $inboxForwardRuleDescription = $inboxForwardRule.description.replace("`r`n", ' ').replace("`t", '') # delete line breaks and tabs
                        }

                        $recipientConverted = ConvertFrom-Recipient -Recipient $forwardTo

                        $object = [PSCustomObject][ordered]@{
                            Identity                               = $mailbox.Identity
                            Name                                   = $mailbox.Name
                            DisplayName                            = $mailbox.DisplayName
                            PrimarySmtpAddress                     = $mailbox.PrimarySmtpAddress
                            UserPrincipalName                      = $mailbox.UserPrincipalName
                            WhenCreated                            = $mailbox.WhenCreated
                            WhenChanged                            = $mailbox.WhenChanged
                            ForwardingAddressConverted             = $recipientConverted
                            ForwardType                            = 'InboxRule'
                            ForwardScope                           = $forwardingScope
                            Precedence                             = $precedence
                            ForwardingAddress                      = '-'
                            ForwardingSMTPAddress                  = '-'
                            ForwardingWorks                        = 'Not evaluated yet (check precedence and InboxRuleEnabled and forward address)'
                            DeliverToMailboxAndForward             = '-'
                            InboxRulePriority                      = $inboxForwardRule.Priority
                            InboxRuleEnabled                       = $inboxForwardRule.Enabled
                            InboxRuleForwardAddressConverted       = $recipientConverted
                            InboxRuleRedirectTo                    = '-'
                            InboxRuleForwardTo                     = $forwardTo
                            InboxRuleForwardAsAttachmentTo         = '-'
                            InboxRuleSendTextMessageNotificationTo = '-'
                            InboxRuleDescription                   = $inboxForwardRuleDescription
                        }

                        #Add object to an array
                        # $forwardList.Add($object)
                        $inboxForwardList.Add($object)
                    }

                    foreach ($forwardAsAttachmentTo in $inboxForwardRule.ForwardAsAttachmentTo) {
                        if ($ExchangeOnPremise) {
                            $inboxForwardRuleDescription = $inboxForwardRule.description.ToString().("`r`n", ' ').replace("`t", '') # delete line breaks and tabs
                        }
                        else {
                            $inboxForwardRuleDescription = $inboxForwardRule.description.replace("`r`n", ' ').replace("`t", '') # delete line breaks and tabs
                        }

                        $recipientConverted = ConvertFrom-Recipient -Recipient $forwardAsAttachmentTo

                        $object = [PSCustomObject][ordered]@{
                            Identity                               = $mailbox.Identity
                            Name                                   = $mailbox.Name
                            DisplayName                            = $mailbox.DisplayName
                            PrimarySmtpAddress                     = $mailbox.PrimarySmtpAddress
                            UserPrincipalName                      = $mailbox.UserPrincipalName
                            ForwardingAddressConverted             = $recipientConverted
                            ForwardType                            = 'InboxRule'
                            ForwardScope                           = $forwardingScope
                            Precedence                             = $precedence
                            ForwardingAddress                      = '-'
                            ForwardingSMTPAddress                  = '-'
                            ForwardingWorks                        = 'Not evaluated yet (check precedence and InboxRuleEnabled and forward address)'
                            DeliverToMailboxAndForward             = '-'
                            InboxRulePriority                      = $inboxForwardRule.Priority
                            InboxRuleEnabled                       = $inboxForwardRule.Enabled
                            InboxRuleForwardAddressConverted       = $recipientConverted
                            InboxRuleRedirectTo                    = '-'
                            InboxRuleForwardTo                     = '-'
                            InboxRuleForwardAsAttachmentTo         = $forwardAsAttachmentTo
                            InboxRuleSendTextMessageNotificationTo = '-'
                            InboxRuleDescription                   = $inboxForwardRuleDescription
                            MailboxWhenCreated                     = $mailbox.WhenCreated
                            MailboxWhenModified                    = $mailbox.WhenChanged
                        }

                        #Add object to an array
                        #$forwardList.Add($object)
                        $inboxForwardList.Add($object)
                    }

                    foreach ($redirectTo in $inboxForwardRule.RedirectTo) {

                        if ($ExchangeOnPremise) {
                            $inboxForwardRuleDescription = $inboxForwardRule.description.ToString().replace("`r`n", ' ').replace("`t", '') # delete line breaks and tabs
                        }
                        else {
                            $inboxForwardRuleDescription = $inboxForwardRule.description.replace("`r`n", ' ').replace("`t", '') # delete line breaks and tabs
                        }

                        $recipientConverted = ConvertFrom-Recipient -Recipient $redirectTo

                        $object = [PSCustomObject][ordered]@{
                            Identity                               = $mailbox.Identity
                            Name                                   = $mailbox.Name
                            DisplayName                            = $mailbox.DisplayName
                            PrimarySmtpAddress                     = $mailbox.PrimarySmtpAddress
                            UserPrincipalName                      = $mailbox.UserPrincipalName
                            ForwardingAddressConverted             = $recipientConverted
                            ForwardType                            = 'InboxRule'
                            ForwardScope                           = $forwardingScope
                            Precedence                             = $precedence
                            ForwardingAddress                      = '-'
                            ForwardingSMTPAddress                  = '-'
                            ForwardingWorks                        = 'Not evaluated yet (check precedence and InboxRuleEnabled and forward address)'
                            DeliverToMailboxAndForward             = '-'
                            InboxRulePriority                      = $inboxForwardRule.Priority
                            InboxRuleEnabled                       = $inboxForwardRule.Enabled
                            InboxRuleForwardAddressConverted       = $recipientConverted
                            InboxRuleRedirectTo                    = $redirectTo
                            InboxRuleForwardTo                     = '-'
                            InboxRuleForwardAsAttachmentTo         = '-'
                            InboxRuleSendTextMessageNotificationTo = '-'
                            InboxRuleDescription                   = $inboxForwardRuleDescription
                            MailboxWhenCreated                     = $mailbox.WhenCreated
                            MailboxWhenModified                    = $mailbox.WhenChanged
                        }

                        #Add object to an array
                        #$forwardList.Add($object)
                        $inboxForwardList.Add($object)
                    }

                    foreach ($sendTextMessageNotificationTo in $inboxForwardRule.SendTextMessageNotificationTo) {

                        if ($ExchangeOnPremise) {
                            $sendTextMessageNotificationToDescription = $sendTextMessageNotificationTo.Description.ToString().("`r`n", ' ').replace("`t", '') # delete line breaks and tabs
                        }
                        else {
                            $sendTextMessageNotificationToDescription = $sendTextMessageNotificationTo.Description.replace("`r`n", ' ').replace("`t", '') # delete line breaks and tabs
                        }

                        $forwardingScope = 'External'

                        $object = [PSCustomObject][ordered]@{
                            Identity                               = $mailbox.Identity
                            Name                                   = $mailbox.Name
                            DisplayName                            = $mailbox.DisplayName
                            PrimarySmtpAddress                     = $mailbox.PrimarySmtpAddress
                            UserPrincipalName                      = $mailbox.UserPrincipalName
                            ForwardingAddressConverted             = $sendTextMessageNotificationTo
                            ForwardType                            = 'InboxRule'
                            ForwardScope                           = $forwardingScope
                            InboxRulePriority                      = $inboxForwardRule.Priority
                            InboxRuleEnabled                       = $inboxForwardRule.Enabled
                            InboxRuleForwardAddressConverted       = $temp
                            InboxRuleRedirectTo                    = '-'
                            InboxRuleForwardTo                     = '-'
                            InboxRuleForwardAsAttachmentTo         = '-'
                            InboxRuleSendTextMessageNotificationTo = $sendTextMessageNotificationTo
                            InboxRuleDescription                   = $sendTextMessageNotificationToDescription
                            MailboxWhenCreated                     = $mailbox.WhenCreated
                            MailboxWhenModified                    = $mailbox.WhenChanged
                        }

                        #Add object to an array
                        #$forwardList.Add($object)
                        $inboxForwardList.Add($object)
                    }
                }
            }
        }
        $inboxForwardList | ForEach-Object {
            $forwardList.Add($_)
        }
        Write-Host -ForegroundColor cyan "$($forwardList.count) forward(s) found"
        $forwardList | ForEach-Object {
            if ((($_.ForwardingAddressConverted -like '*@*') -and -not($internalDomains -contains $_.ForwardingAddressConverted.split('@')[1])) -or (($_.ForwardingSMTPAddress -like '*@*') -and -not($internalDomains -contains $_.ForwardingSMTPAddress.split('@')[1])) -or (($_.InboxRuleForwardAddressConverted -like '*@*') -and -not($internalDomains -contains $_.InboxRuleForwardAddressConverted.split('@')[1]))) {
                $_.ForwardScope = 'External'
            }
            else {
                $_.ForwardScope = 'Internal'
            }
        }
        if ($ExportToExcel.IsPresent) {
            $now = Get-Date -Format 'yyyy-MM-dd_HHmmss'
            $excelFilePath = "$(if ($ExportPath) { $ExportPath } else { $env:userprofile })\$now-ExMailboxForwarding.xlsx"
            Write-Host -ForegroundColor Cyan 'Exporting to Excel...'

            # First worksheet: notes to help read the results
            [System.Collections.Generic.List[PSCustomObject]]$notesList = @()
            $notesRows = @(
                @('Which forwarding is applied (1)', '1 - ForwardingAddress: applied first. If it is set, ForwardingSMTPAddress and inbox rules are ignored.'),
                @('Which forwarding is applied (2)', '2 - ForwardingSMTPAddress: used when ForwardingAddress is empty. If it is set, inbox rules are ignored.'),
                @('Which forwarding is applied (3)', '3 - Inbox rules: only used when ForwardingAddress and ForwardingSMTPAddress are empty (or when DeliverToMailboxAndForward is True). The Precedence column of each row tells which one is ignored.'),
                @('Who can configure forwarding', 'ForwardingAddress and ForwardingSMTPAddress can be set by an administrator (Set-Mailbox) and, depending on the role assignment policy of the mailbox, by the user in OWA (Settings > Mail > Forwarding). A user can overwrite a value set by an administrator, and the reverse is true. Inbox rules (forward or redirect) can be created by the user in Outlook or OWA.'),
                @('ForwardingWorks', 'True, False or Maybe. For an external address, it depends on the Remote Domain(s) (AutoForwardEnabled), the AutoForwardingMode of the outbound spam policy(ies) and the transport rule(s) that may block external forwarding.'),
                @('ForwardScope', 'External when the forward address domain is not one of the accepted domains of the tenant, otherwise Internal.')
            )
            foreach ($noteRow in $notesRows) {
                $object = [PSCustomObject][ordered]@{
                    Topic   = $noteRow[0]
                    Details = $noteRow[1]
                }
                $notesList.Add($object)
            }

            $excelPackage = $notesList | Export-Excel -Path $excelFilePath -WorksheetName 'Notes' -TableStyle Light9 -PassThru
            $notesSheet = $excelPackage.Workbook.Worksheets['Notes']
            $notesSheet.Column(1).Width = 30
            $notesSheet.Column(2).Width = 120
            $notesSheet.Cells[$notesSheet.Dimension.Address].Style.WrapText = $true
            $notesSheet.Cells[$notesSheet.Dimension.Address].Style.VerticalAlignment = [OfficeOpenXml.Style.ExcelVerticalAlignment]::Top
            Close-ExcelPackage -ExcelPackage $excelPackage

            $forwardList | Export-Excel -Path $excelFilePath -AutoSize -AutoFilter -WorksheetName 'ExMailboxForwarding' -TableStyle Light9
            Add-PS365ExcelAboutSheet -Path $excelFilePath
            Write-Host -ForegroundColor Green 'Excel report exported to:'
            Write-Host -ForegroundColor White "  $excelFilePath"
        }
        else {
            return $forwardList
        }
    }
}
