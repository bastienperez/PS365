<#
    .SYNOPSIS
    Retrieves message trace information based on specified criteria.

    .DESCRIPTION
    This function retrieves message trace information from Exchange Online based on the specified criteria. It supports filtering by sender address, recipient address, start date, end date, connector name, transport rule name, and using connector flag.

    .PARAMETER SenderAddress
    Specifies the sender address to filter the message trace. This parameter accepts a string or an array of strings. Wildcards (*) can be used to match multiple sender addresses.

    .PARAMETER RecipientAddress
    Specifies the recipient address to filter the message trace. This parameter accepts a string or an array of strings. Wildcards (*) can be used to match multiple recipient addresses.

    .PARAMETER StartDate
    Specifies the start date to filter the message trace. This parameter accepts a DateTime object.

    .PARAMETER EndDate
    Specifies the end date to filter the message trace. This parameter accepts a DateTime object.

    .PARAMETER ByConnectorName
    Specifies the connector name to filter the message trace. This parameter accepts a string.

    .PARAMETER ByTransportRuleName
    Specifies the transport rule name to filter the message trace. This parameter accepts a string.

    .PARAMETER UsingConnector
    Specifies whether to filter the message trace using a connector. This parameter is a switch parameter.

    .PARAMETER IncludeJunkEmailConfiguration
    Adds the properties that explain why a message landed in the Junk Email folder, without Microsoft Graph:
    - DeliveryFolder: the DefaultFolderType of the RecipientStatus value (e.g. JunkEmail, Inbox), searched in every trace detail event of the message.
    - JunkReason: filtering reason, first matching rule wins:
      SFV=BLK or SenderIsBlocked=True => 'Sender blocked by the recipient (BlockedSendersAndDomains)';
      SFV=SKS or SKA => 'Sender allowed (transport rule or allow list)';
      SFV=SKN or SKI => 'Filtering skipped (transport rule or internal)';
      SFV=SPM => 'Bulk' when the trace carries CAT:BULK, otherwise 'Spam';
      DeliveryFolder=JunkEmail, SFV=NSPM, TrustedListsOnly=True and SenderIsSafe=False => 'Trusted lists only (TrustedListsOnly)';
      DeliveryFolder=Inbox => empty;
      otherwise, when DeliveryFolder is JunkEmail or QuarantinedEmailSecured => 'Undetermined (SFV=<value>, SCL=<value>)'.
    - SFV, SCL, SenderCountry: EOP spam filter verdict, spam confidence level and sender country, read from the trace detail events.
    - RecipientStatus: the raw RecipientStatus value.
    - JunkEnabled, TrustedListsOnly, ContactsTrusted: from Get-MailboxJunkEmailConfiguration on the recipient mailbox.
    - Status: moved next to DeliveryFolder.
    - MatchedSafeEntry / MatchedBlockedEntry: the TrustedSendersAndDomains / BlockedSendersAndDomains value(s) that matched the sender (exact address, domain, or parent domain of a subdomain: contoso.com matches mail.contoso.com), comma separated; empty when none.
    - SenderIsSafe / SenderIsBlocked: True when MatchedSafeEntry / MatchedBlockedEntry is set.
    When a quarantined message comes from a sender blocked by the recipient, a verbose message reminds that Get-QuarantineMessage only lists it with -IncludeMessagesFromBlockedSenderAddress.
    - SenderIsInternal: the sender domain is an accepted domain of the tenant.
    Get-MailboxJunkEmailConfiguration is called once per recipient. When the recipient is not a mailbox of the tenant (external address, group, missing mailbox), the junk properties stay empty and a verbose message is written.

    .EXAMPLE
    Get-ExMessageTraceInfo -SenderAddress "john.doe@example.com" -RecipientAddress "jane.doe@example.com" -StartDate (Get-Date).AddDays(-7) -EndDate (Get-Date) -ByConnectorName "OutboundConnector" -UsingConnector
    
    Retrieves message trace information for messages sent by "john.doe@example.com" to "jane.doe@example.com" within the last 7 days, using the "OutboundConnector" connector.

    .EXAMPLE
    Get-ExMessageTraceInfo -RecipientAddress "jane.doe@example.com" -StartDate (Get-Date).AddDays(-30) -EndDate (Get-Date) -ByTransportRuleName "Confidential" -UsingConnector
    
    Retrieves message trace information for messages received by "jane.doe@example.com" within the last 30 days, filtered by the "Confidential" transport rule, using a connector.

    .EXAMPLE
    Get-ExMessageTraceInfo -RecipientAddress "jane.doe@example.com" -StartDate (Get-Date).AddDays(-2) -IncludeJunkEmailConfiguration | Where-Object DeliveryFolder -eq 'JunkEmail'

    Lists the messages delivered to the Junk Email folder of "jane.doe@example.com" in the last 2 days, with the junk email settings of the mailbox and whether the sender is in its safe or blocked senders list.

    .LINK
    https://ps365.clidsys.com/docs/commands/Get-ExMessageTraceInfo

    .NOTES
    This function requires the Exchange Online PowerShell module to be installed and connected to an Exchange Online organization.

    For some event, it will fail to get messagetracedetail
#>

function Get-ExMessageTraceInfo {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $false)]
        [String[]] $SenderAddress,
        [Parameter(Mandatory = $false)]
        [String[]] $RecipientAddress,
        [Parameter(Mandatory = $false)]
        [datetime] $StartDate,
        [Parameter(Mandatory = $false)]
        [datetime] $EndDate,
        [Parameter(Mandatory = $false)]
        [String] $ByConnectorName,
        [Parameter(Mandatory = $false)]
        [String]$ByTransportRuleName,
        [Parameter(Mandatory = $false)]
        [Switch] $UsingConnector,
        [Parameter(Mandatory = $false)]
        [Switch] $IncludeJunkEmailConfiguration
    )

    $messagesInfo = [System.Collections.Generic.List[PSObject]]::new()
    $messagesList = [System.Collections.Generic.List[PSObject]]::new()

    # PageSize maximum default = 1000; Max PageSize = 5000
    # There isn't really a reason to decrease this in this instance.
    <#
    not present with Get-MessageTraceV2
    $messageTraceParams = @{
        PageSize = 5000
    }
    #>

    # Always initialize so later $messageTraceParams.Add(...) calls work even when
    # neither RecipientAddress nor SenderAddress was supplied.
    $messageTraceParams = @{}
    if ($RecipientAddress) {
        $messageTraceParams['RecipientAddress'] = $RecipientAddress
    }
    if ($SenderAddress) {
        $messageTraceParams['SenderAddress'] = $SenderAddress
    }

    # convert to UTC because Exchange Online used UTC time
    if ($StartDate) {
        $messageTraceParams.Add('StartDate', $StartDate.ToUniversalTime())
        
        if ($EndDate) {
            $messageTraceParams.Add('EndDate', $EndDate.ToUniversalTime())
        }
        else {
            $messageTraceParams.Add('EndDate', $((Get-Date).ToUniversalTime()))
        }
    }

    <#
    Not present with Get-MessageTraceV2
    $messageTraceParams.Add('Page', 1)
    $maxPage = 1000
    
    
    $page = 1
    $maxPage = 1000
    $pageSize = 5000 # Max pagesize is 5000. There isn't really a reason to decrease this in this instance.
    #>

    $messages = Get-MessageTraceV2 @messageTraceParams | Select-Object MessageId, Received, SenderAddress, RecipientAddress, Subject, Status, ToIP, FromIP, Size, MessageTraceId, StartDate, EndDate
    
    foreach ($message in $messages) {
        $messagesList.Add($message)
    }

    Write-Host -ForegroundColor Cyan "Found $($messagesList.Count) messages (in total, without the filter)"
    
    $oldProgressPreference = $ProgressPreference

    $ProgressPreference = 'SilentlyContinue'

    # Parses the Data XML of a trace detail event into a hashtable of MEP Name => value
    function ConvertFrom-TraceDetailData {
        param([string]$Data)

        $mepTable = @{}
        if ([string]::IsNullOrWhiteSpace($Data)) {
            return $mepTable
        }
        try {
            $mepNodes = ([XML]$Data).GetElementsByTagName('MEP')
        }
        catch {
            Write-Verbose "Could not parse trace detail Data as XML: $($_.Exception.Message)"
            return $mepTable
        }
        foreach ($mepNode in $mepNodes) {
            if ($mepNode.Attributes.Count -ge 2) {
                # Indexer assignment tolerates duplicate keys
                $mepTable[$mepNode.Attributes[0].Value.ToString()] = $mepNode.Attributes[1].Value.ToString()
            }
        }
        return $mepTable
    }

    # Entries of a safe or blocked senders list that match the sender: exact address, domain, or parent domain
    # of a subdomain (an entry contoso.com matches mail.contoso.com). Comparisons are case-insensitive
    function Find-SenderListEntry {
        param(
            [string[]]$Entries,
            [string]$Address,
            [string]$Domain
        )

        foreach ($entry in $Entries) {
            $entryValue = ([string]$entry).Trim().TrimStart('@')
            if ([string]::IsNullOrWhiteSpace($entryValue)) {
                continue
            }
            if ($Address -and $entryValue -eq $Address) {
                $entry
            }
            elseif ($Domain -and $entryValue -notlike '*@*' -and ($Domain -eq $entryValue -or $Domain -like "*.$entryValue")) {
                $entry
            }
        }
    }

    if ($IncludeJunkEmailConfiguration.IsPresent) {
        $acceptedDomains = @((Get-AcceptedDomain).DomainName | ForEach-Object { [string]$_ })
        # One Get-MailboxJunkEmailConfiguration call per recipient; $null is cached too (not a tenant mailbox)
        $junkConfigurationCache = @{}
    }

    foreach ($message in $messagesList) {
        # One Get-MessageTraceDetailV2 call per message: the filters below and the delivery folder lookup reuse it
        $allTraceDetails = @($message | Get-MessageTraceDetailV2)

        # Ignore Journaling events if exist
        if ($UsingConnector.IsPresent) {
            $traceDetail = $allTraceDetails | Where-Object { $_.Action -eq 'RouteMessageUsingConnector' -and $_.Event -ne 'Journal' }
        }
        elseif ($ByTransportRuleName) {
            $traceDetail = $allTraceDetails | Where-Object { $_.Detail -like "*$ByTransportRuleName*" }
        }
        elseif ($ByConnectorName) {
            #$traceDetail = $message | Get-MessageTraceDetailV2 -Event RECEIVE | Where-Object { $_.Data -like "*S:InboundConnectorData=Name=$ByConnectorName*" }
            $traceDetail = $allTraceDetails | Where-Object { $_.Data -like "*S:Microsoft.Exchange.Hygiene.TenantOutboundConnectorCustomData=Name=$ByConnectorName*" }
        }
        else {
            #$traceDetail = $message | Get-MessageTraceDetailV2 -Event RECEIVE | Where-Object { $_.Event -ne 'Journal' }
            # Event: -Event RECEIVE, SEND, FAIL, DELIVER, EXPAND, TRANSFER, DEFER, DROP
            # event list: https://learn.microsoft.com/en-us/exchange/mail-flow/transport-logs/message-tracking?view=exchserver-2019#event-types-in-the-message-tracking-log

            # $message is always a single object inside this foreach, so the old
            # "$message.Count -eq 1" test was always true and the Journal filter
            # below never ran. Apply it directly and take the last matching event.
            $traceDetail = @($allTraceDetails | Where-Object { $_.Event -ne 'Journal' })[-1]
        }

        if ($IncludeJunkEmailConfiguration.IsPresent -and $null -ne $traceDetail) {
            # Delivery folder: the RecipientStatus MEP can be on any event (not only the last one)
            # e.g. String="DefaultFolderType:JunkEmail-Mailbox Delivery Filter Agent" => JunkEmail
            # EOP spam verdict: SFV, SCL and CTRY MEPs are carried by the events processed after the spam
            # filter (e.g. transport rule events), so the first value found in any event is kept
            $recipientStatus = $null
            $deliveryFolder = $null
            $spamFilterVerdict = $null
            $spamConfidenceLevel = $null
            $senderCountry = $null
            $spamCategory = $null
            foreach ($eventDetail in $allTraceDetails) {
                $eventMeps = ConvertFrom-TraceDetailData -Data $eventDetail.Data
                if ($null -eq $deliveryFolder -and $eventMeps.ContainsKey('RecipientStatus')) {
                    $recipientStatus = $eventMeps['RecipientStatus']
                    if ($recipientStatus -match 'DefaultFolderType:([^-;\s]+)') {
                        $deliveryFolder = $Matches[1]
                    }
                }
                if ($null -eq $spamFilterVerdict -and $eventMeps.ContainsKey('SFV')) {
                    $spamFilterVerdict = $eventMeps['SFV']
                }
                if ($null -eq $spamConfidenceLevel -and $eventMeps.ContainsKey('SCL')) {
                    $spamConfidenceLevel = [int]$eventMeps['SCL']
                }
                if ($null -eq $senderCountry -and $eventMeps.ContainsKey('CTRY')) {
                    $senderCountry = $eventMeps['CTRY']
                }
                if ($null -eq $spamCategory -and $eventMeps.ContainsKey('CAT')) {
                    $spamCategory = $eventMeps['CAT']
                }
            }

            # Junk email configuration of the recipient mailbox
            $recipientKey = ([string]$message.RecipientAddress).ToLowerInvariant()
            if (-not $junkConfigurationCache.ContainsKey($recipientKey)) {
                try {
                    $junkConfigurationCache[$recipientKey] = Get-MailboxJunkEmailConfiguration -Identity $recipientKey -ErrorAction Stop
                }
                catch {
                    Write-Verbose "$recipientKey - no junk email configuration (external recipient, group or mailbox not found): $($_.Exception.Message)"
                    $junkConfigurationCache[$recipientKey] = $null
                }
            }
            $junkConfiguration = $junkConfigurationCache[$recipientKey]

            $senderSmtp = [string]$message.SenderAddress
            $senderDomain = if ($senderSmtp -like '*@*') { $senderSmtp.Split('@')[-1] } else { $null }

            $junkProperties = [ordered]@{
                DeliveryFolder      = $deliveryFolder
                Status              = $message.Status
                MatchedSafeEntry    = $null
                MatchedBlockedEntry = $null
                JunkReason       = $null
                SFV              = $spamFilterVerdict
                SCL              = $spamConfidenceLevel
                SenderCountry    = $senderCountry
                RecipientStatus  = $recipientStatus
                JunkEnabled      = $null
                TrustedListsOnly = $null
                ContactsTrusted  = $null
                SenderIsSafe     = $null
                SenderIsBlocked  = $null
                SenderIsInternal = if ($senderDomain) { $acceptedDomains -contains $senderDomain } else { $null }
            }

            if ($null -ne $junkConfiguration) {
                $trustedEntries = @($junkConfiguration.TrustedSendersAndDomains | ForEach-Object { [string]$_ })
                $blockedEntries = @($junkConfiguration.BlockedSendersAndDomains | ForEach-Object { [string]$_ })

                $junkProperties.JunkEnabled = $junkConfiguration.Enabled
                $junkProperties.TrustedListsOnly = $junkConfiguration.TrustedListsOnly
                $junkProperties.ContactsTrusted = $junkConfiguration.ContactsTrusted
                $matchedSafeEntries = @(Find-SenderListEntry -Entries $trustedEntries -Address $senderSmtp -Domain $senderDomain)
                $matchedBlockedEntries = @(Find-SenderListEntry -Entries $blockedEntries -Address $senderSmtp -Domain $senderDomain)

                $junkProperties.SenderIsSafe = $matchedSafeEntries.Count -gt 0
                $junkProperties.SenderIsBlocked = $matchedBlockedEntries.Count -gt 0
                $junkProperties.MatchedSafeEntry = if ($matchedSafeEntries.Count -gt 0) { $matchedSafeEntries -join ', ' } else { $null }
                $junkProperties.MatchedBlockedEntry = if ($matchedBlockedEntries.Count -gt 0) { $matchedBlockedEntries -join ', ' } else { $null }
            }

            if ($message.Status -eq 'Quarantined' -and $junkProperties.SenderIsBlocked) {
                Write-Verbose "$($message.RecipientAddress) - message from $senderSmtp is quarantined and the sender is blocked by the recipient ($($junkProperties.MatchedBlockedEntry)): it only shows in Get-QuarantineMessage with -IncludeMessagesFromBlockedSenderAddress"
            }

            # JunkReason, first matching rule wins (SFV values:
            # https://learn.microsoft.com/en-us/defender-office-365/message-headers-eop-mdo)
            $junkProperties.JunkReason = if ($spamFilterVerdict -eq 'BLK' -or $junkProperties.SenderIsBlocked -eq $true) {
                'Sender blocked by the recipient (BlockedSendersAndDomains)'
            }
            elseif ($spamFilterVerdict -in @('SKS', 'SKA')) {
                'Sender allowed (transport rule or allow list)'
            }
            elseif ($spamFilterVerdict -in @('SKN', 'SKI')) {
                'Filtering skipped (transport rule or internal)'
            }
            elseif ($spamFilterVerdict -eq 'SPM') {
                # Bulk when the trace carries CAT:BULK, otherwise spam
                if ($spamCategory -eq 'BULK') { 'Bulk' } else { 'Spam' }
            }
            elseif ($deliveryFolder -eq 'JunkEmail' -and $spamFilterVerdict -eq 'NSPM' -and $junkProperties.TrustedListsOnly -eq $true -and $junkProperties.SenderIsSafe -eq $false) {
                'Trusted lists only (TrustedListsOnly)'
            }
            elseif ($deliveryFolder -eq 'Inbox') {
                $null
            }
            elseif ($deliveryFolder -in @('JunkEmail', 'QuarantinedEmailSecured')) {
                "Undetermined (SFV=$spamFilterVerdict, SCL=$spamConfidenceLevel)"
            }
            else {
                $null
            }
        }

        # redirect has no messagetracedetails in event receive
        if ($null -ne $traceDetail) {

            # Get-MessageTraceDetailV2 + Where-Object can return multiple rows. Casting an array to
            # [XML] fails with "This document already has a 'DocumentElement' node", so we iterate
            # one row at a time and emit one object per detail record.
            foreach ($detail in @($traceDetail)) {
                $hashTable = @{}

                $XMLDoc = $null
                try {
                    $XMLDoc = [XML]$detail.Data
                }
                catch {
                    Write-Verbose "Could not parse trace detail Data as XML: $($_.Exception.Message)"
                }

                $MEPNodes = $null
                if ($XMLDoc) {
                    try {
                        $MEPNodes = $XMLDoc.GetElementsByTagName('MEP')
                    }
                    catch {
                        Write-Verbose "Could not get MEP nodes: $($_.Exception.Message)"
                    }
                }

                if ($MEPNodes) {
                    for ($nodeval = 0; $nodeval -lt $MEPNodes.Count; $nodeval++) {
                        $key = $MEPNodes[$nodeval].Attributes[0].Value.ToString()
                        $value = $MEPNodes[$nodeval].Attributes[1].Value.ToString()
                        # Use [hashtable] indexer assignment instead of .Add() to tolerate duplicate keys.
                        $hashTable[$key] = $value
                    }
                }

                # Helper: extract a CustomData S:<Key>=<Value> fragment regardless of ordering.
                $customData = $hashTable['customdata']
                $extractFromCustomData = {
                    param([string]$Key)
                    if ([string]::IsNullOrWhiteSpace($customData)) { return $null }
                    $match = $customData -split ";'" -split ';' | Where-Object { $_ -match "^S:$Key=" } | Select-Object -First 1
                    if ($match) { return ($match -replace "^S:$Key=", '').Trim() }
                    return $null
                }

                # Mail client / user-agent best-effort extraction. The exact field that carries the
                # client name varies by event (SUBMIT, RECEIVE, DELIVER) and source (SMTP, OWA, mobile),
                # so we surface every known candidate so the user can pick whichever is populated.
                $userAgent         = & $extractFromCustomData 'UserAgent'
                $messageSourceName = & $extractFromCustomData 'MessageSourceName'
                $clientName        = & $extractFromCustomData 'ClientName'

                $properties = [ordered]@{
                    SenderAddress        = $message.SenderAddress
                    RecipientAddress     = $message.RecipientAddress
                    ReturnPath           = $hashTable['ReturnPath']
                    Subject              = $message.Subject
                    Detail               = $detail.Detail
                    Status               = $message.Status
                    'Received(UTC)'      = $message.Received
                    FromIP               = $message.FromIP
                    ToIP                 = $message.ToIP
                    ClientIP             = $hashTable['ClientIP']
                    UserAgent            = $userAgent
                    MessageSourceName    = $messageSourceName
                    ClientName           = $clientName
                    DeliveryPriority     = $hashTable['DeliveryPriority']
                    # CustomData is parsed below
                    #CustomData          = $hashTable['CustomData']
                    InboundConnectorData = (& $extractFromCustomData 'InboundConnectorData') -replace '^Name=', ''
                    ConnectorType        = ($customData -split ";'" -split ';' -match 'ConnectorType' -split 'ConnectorType=')[1]
                    TLSVersion           = & $extractFromCustomData 'tlsversion'
                    TLSCipher            = & $extractFromCustomData 'tlscipher'
                    OriginOrg            = & $extractFromCustomData 'Oorg'
                    MessageID            = $detail.MessageId
                    MessageTraceID       = $detail.MessageTraceId
                }

                if ($IncludeJunkEmailConfiguration.IsPresent) {
                    # Status moves next to DeliveryFolder and the matched list entries
                    $properties.Remove('Status')
                    foreach ($junkProperty in $junkProperties.Keys) {
                        $properties[$junkProperty] = $junkProperties[$junkProperty]
                    }
                }

                $object = [PSCustomObject]$properties
                $messagesInfo.Add($object)
            }
        }
    }

    $ProgressPreference = $oldProgressPreference
    
    return $messagesInfo
}

Set-Alias -Name Get-MessageTraceInfo -Value Get-ExMessageTraceInfo
