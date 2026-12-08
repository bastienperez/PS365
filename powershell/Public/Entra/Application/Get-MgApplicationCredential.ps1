<#
    .SYNOPSIS
    Retrieves all Microsoft Entra ID applications and their credentials (key and password).

    .DESCRIPTION
    This function returns a list of all Microsoft Entra ID applications with their credentials information,
    including key credentials and password credentials, along with their validity status.
    The function also retrieves the owners of each application.
    
    .PARAMETER ObjectID
    (Optional) Retrieves the credentials for a specific application by its ObjectID.

    .PARAMETER DisplayName
    (Optional) Retrieves the credentials for a specific application by its DisplayName.
    Supports wildcards (* and ?) for partial name matching (e.g. "Azure*", "*Portal*").

    .PARAMETER ExportToExcel
    (Optional) If specified, exports the results to an Excel file in the user's profile directory.

    .PARAMETER ForceNewToken
    (Optional) Forces the function to disconnect and reconnect to Microsoft Graph to obtain a new access token.

    .PARAMETER RunFromAzureAutomation
    (Optional) If specified, uses managed identity authentication instead of interactive authentication.
    This is useful when running the script in Azure environments like Azure Functions, Logic Apps, or VMs with managed identity enabled.
    When this parameter is used, ExpirationThresholdDays, NotificationRecipient and NotificationSender are required.

    PowerShell modules used in Azure Automation must be a MAXIMUM of version 2.25.0 when using PowerShell < 7.4.0, because starting from version 2.26.0, PowerShell 7.4.0 is required, and Azure Automation does not support it yet as of February 2026. For PowerShell 7.4.0+, there are no version restrictions.
    https://github.com/microsoftgraph/msgraph-sdk-powershell/issues/3147
    https://github.com/microsoftgraph/msgraph-sdk-powershell/issues/3151
    https://github.com/microsoftgraph/msgraph-sdk-powershell/issues/3166

    .PARAMETER ExpirationThresholdDays
    (Required when RunFromAzureAutomation is enabled) Number of days threshold for expiration notification. Default is 30 days.

    .PARAMETER NotificationRecipient
    (Required when RunFromAzureAutomation is enabled) One or more email addresses to receive expiration notifications. Pass an array, or one string separated by commas or semicolons.

    .PARAMETER NotificationSender
    (Required when RunFromAzureAutomation is enabled) Email address of the sender for expiration notifications.

    .PARAMETER DisableParallel
    (Optional) Forces sequential processing. By default, on PowerShell 7+ the function processes applications in
    parallel (ForEach-Object -Parallel) to speed up discovery; on PowerShell 5.1 it always runs sequentially.

    .PARAMETER ThrottleLimit
    (Optional) Maximum number of concurrent runspaces when running in parallel. Default is 5.
    Keep this value moderate to avoid Microsoft Graph throttling (HTTP 429).

    .PARAMETER UseBatchRequest
    (Optional) Uses the Microsoft Graph JSON $batch endpoint (via Invoke-MgGraphBatchRequest, 20 requests per
    HTTP call with automatic HTTP 429 retry) to retrieve the application owners, instead of ForEach-Object -Parallel.
    Requires the PS365 module (Invoke-MgGraphBatchRequest); when the command is not available (e.g. script
    deployed standalone), the function warns and falls back to the default behavior.

    .EXAMPLE
    Get-MgApplicationCredential

    Retrieves all Microsoft Entra ID applications and their credentials.

    .EXAMPLE
    Get-MgApplicationCredential -UseBatchRequest

    Uses the Graph JSON $batch endpoint to retrieve the application owners (20 requests per HTTP call, automatic 429 retry).

    .EXAMPLE
    Get-MgApplicationCredential -DisableParallel

    Forces sequential processing even on PowerShell 7+ (useful for debugging or to avoid concurrent Graph calls).

    .EXAMPLE
    Get-MgApplicationCredential -ObjectID "xxx-xxx-xxx"

    Retrieves the credentials for a specific application by its ObjectID.

    .EXAMPLE
    Get-MgApplicationCredential -DisplayName "My Application"

    Retrieves the credentials for a specific application by its DisplayName.

    .EXAMPLE
    Get-MgApplicationCredential -DisplayName "Azure*"

    Retrieves the credentials for all applications whose DisplayName starts with "Azure".

    .EXAMPLE
    Get-MgApplicationCredential -DisplayName "*Portal*"

    Retrieves the credentials for all applications whose DisplayName contains "Portal".

    .EXAMPLE
    Get-MgApplicationCredential -ForceNewToken

    Forces the function to disconnect and reconnect to Microsoft Graph to obtain a new access token.

    .EXAMPLE
    Get-MgApplicationCredential -ExportToExcel

    Gets all application credentials and exports them to an Excel file.

    .EXAMPLE
    Gets all application credentials using managed identity, exports them to an Excel file, and sends notification for credentials expiring within 15 days.

    .EXAMPLE
    Get-MgApplicationCredential -RunFromAzureAutomation -ExpirationThresholdDays 30 -NotificationRecipient 'admin@company.com' -NotificationSender 'automation@company.com'

    Gets all application credentials using managed identity authentication and sends notification for credentials expiring within 30 days.

    .EXAMPLE
    Get-MgApplicationCredential -RunFromAzureAutomation -ExpirationThresholdDays 7 -NotificationRecipient 'admin@company.com' -NotificationSender 'automation@company.com'

    Gets all application credentials using managed identity and sends email notification for credentials expiring within 7 days.

    .LINK
    https://ps365.clidsys.com/docs/commands/Get-MgApplicationCredential

#>

function Get-MgApplicationCredential {
    [CmdletBinding(DefaultParameterSetName = 'All')]
    param (
        [Parameter(Mandatory = $false, ParameterSetName = 'ByObjectId')]
        [Alias('Identity')]
        [string]$ObjectID,

        [Parameter(Mandatory = $false, ParameterSetName = 'ByDisplayName')]
        [string]$DisplayName,

        [Parameter(Mandatory = $false)]
        [switch]$ExportToExcel,

        [Parameter(Mandatory = $false, HelpMessage = 'Optional output directory for the Excel export (defaults to the user profile).')]
        [string]$ExportPath,

        [Parameter(Mandatory = $false)]
        [switch]$ForceNewToken,

        [Parameter(Mandatory = $false)]
        [switch]$RunFromAzureAutomation,

        [Parameter(Mandatory = $false)]
        [int]$ExpirationThresholdDays = 30,

        [Parameter(Mandatory = $false)]
        [string[]]$NotificationRecipient,

        [Parameter(Mandatory = $false)]
        [string]$NotificationSender,

        [Parameter(Mandatory = $false)]
        [switch]$DisableParallel,

        [Parameter(Mandatory = $false)]
        [ValidateRange(1, 20)]
        [int]$ThrottleLimit = 5,

        [Parameter(Mandatory = $false)]
        [switch]$UseBatchRequest
    )

    # Execution duration, displayed in the Azure Automation HTML report footer
    $executionStopwatch = [System.Diagnostics.Stopwatch]::StartNew()

    # Batch mode requires Invoke-MgGraphBatchRequest (PS365 module). When the script is deployed
    # standalone (e.g. copied to a client environment or an Azure Automation runbook), fall back
    # to the default parallel/sequential behavior instead of failing.
    $useBatch = $UseBatchRequest.IsPresent
    if ($useBatch -and -not (Get-Command 'Invoke-MgGraphBatchRequest' -ErrorAction SilentlyContinue)) {
        Write-Warning 'UseBatchRequest requires the Invoke-MgGraphBatchRequest command (PS365 module), which is not available. Falling back to the default discovery method.'
        $useBatch = $false
    }

    # Run in parallel by default on PowerShell 7+ (ForEach-Object -Parallel); always sequential on PowerShell 5.1.
    $useParallel = (-not $useBatch) -and ($PSVersionTable.PSVersion.Major -ge 7) -and -not $DisableParallel

    # Validate notification parameters
    if ($RunFromAzureAutomation.IsPresent) {
        # Accepts several addresses: an array, or one string separated by commas or semicolons (Azure Automation runbook input)
        $NotificationRecipient = @($NotificationRecipient -split '[,;]' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
        if ($NotificationRecipient.Count -eq 0) {
            Write-Error 'NotificationRecipient parameter is required when RunFromAzureAutomation is enabled.'
            return
        }
        if ([string]::IsNullOrWhiteSpace($NotificationSender)) {
            Write-Error 'NotificationSender parameter is required when RunFromAzureAutomation is enabled.'
            return
        }
        if ($ExpirationThresholdDays -le 0) {
            Write-Error 'ExpirationThresholdDays must be greater than 0 when RunFromAzureAutomation is enabled.'
            return
        }
    }

    # Microsoft Graph GET through Invoke-MgGraphRequest, following @odata.nextLink.
    # Self-contained (no PS365 private helper) so the script also runs standalone in an Azure Automation runbook.
    # Throws on error.
    $getGraphItems = {
        param([string]$Uri)
        $nextLink = $Uri
        while ($nextLink) {
            try {
                $page = Invoke-MgGraphRequest -Uri $nextLink -Method GET -OutputType PSObject -ErrorAction Stop
            }
            catch {
                # Same message as the SDK cmdlets: the Graph error code and message from the JSON body
                if ([string]$_.ErrorDetails.Message -match '(?s)(\{"error".*\})\s*$') {
                    $graphError = ($Matches[1] | ConvertFrom-Json -ErrorAction SilentlyContinue).error
                    if ($graphError) {
                        throw [System.Exception]::new("[$($graphError.code)] : $($graphError.message)", $_.Exception)
                    }
                }
                throw
            }
            if ($null -ne $page.PSObject.Properties['value'] -and [string]$page.'@odata.context' -notmatch '/\$entity$') {
                foreach ($item in $page.value) { $item }
                $nextLink = $page.'@odata.nextLink'
            }
            else {
                $page
                $nextLink = $null
            }
        }
    }

    $isConnected = $false

    $isConnected = $null -ne (Get-MgContext -ErrorAction SilentlyContinue)
    
    if ($ForceNewToken.IsPresent) {
        Write-Verbose 'Disconnecting from Microsoft Graph'
        $null = Disconnect-MgGraph -ErrorAction SilentlyContinue
        $isConnected = $false
    }
    
    $permissionsNeeded = @('Application.Read.All')
    if ($RunFromAzureAutomation.IsPresent) {
        $permissionsNeeded += 'Mail.Send'
    }

    # Version check for Azure Automation before connecting
    if ($RunFromAzureAutomation.IsPresent) {
        # Only check module version if PowerShell < 7.4 (Azure Automation limitation)
        if ($PSVersionTable.PSVersion -lt [version]'7.4.0') {
            $mgAuth = Get-Module 'Microsoft.Graph.Authentication' -ListAvailable | Sort-Object Version -Descending | Select-Object -First 1
            if ($mgAuth -and [version]$mgAuth.Version -gt [version]'2.25.0') {
                Write-Error "Microsoft.Graph.Authentication v$($mgAuth.Version) is not compatible with Azure Automation on PowerShell $($PSVersionTable.PSVersion). Maximum supported version is 2.25.0. Script execution stopped."
                return
            }
        }
    }

    if (-not $isConnected) {
        if ($RunFromAzureAutomation.IsPresent) {
            Write-Verbose 'Connecting to Microsoft Graph using Managed Identity'
            Connect-MgGraph -Identity -NoWelcome
        }
        else {
            Write-Verbose "Connecting to Microsoft Graph. Scopes: $($permissionsNeeded -join ',')"
            $null = Connect-MgGraph -Scopes $permissionsNeeded -NoWelcome
        }
    }

    # Skip scope check in Azure Automation: Managed Identity uses fixed app-registration scopes,
    # and Test-MgGraphPermission lives in Private/ which isn't available when the script is deployed standalone in a runbook.
    if (-not $RunFromAzureAutomation.IsPresent) {
        if (-not (Test-MgGraphPermission -RequiredScopes $permissionsNeeded -CallerName $MyInvocation.MyCommand.Name)) {
            return
        }
    }

    $credentialsArray = [System.Collections.Generic.List[PSCustomObject]]::new()

    # When running from Azure Automation, verify that all required permissions are granted to the managed identity
    if ($RunFromAzureAutomation.IsPresent) {
        $currentScopes = (Get-MgContext).Scopes
        $missingPermissions = $permissionsNeeded | Where-Object { $_ -notin $currentScopes }
        # Mail.Send is non-blocking: the send right can come from Exchange (RBAC for Applications) without the Graph role in the token.
        # The send is attempted anyway and a failure is reported as a warning.
        if ($missingPermissions -contains 'Mail.Send') {
            Write-Warning "The token has no 'Mail.Send' Graph role. Sending the notification anyway (it works if the right comes from Exchange RBAC for Applications)."
        }
        $criticalMissing = $missingPermissions | Where-Object { $_ -ne 'Mail.Send' }
        if ($criticalMissing) {
            Write-Error "The managed identity is missing the following required Graph permissions: $($criticalMissing -join ', '). Please grant these permissions to the managed identity and try again."
            return
        }
    }

    # Determine how to search for the Application(s): by ObjectID (GUID), by DisplayName, or all
    if ($ObjectID) {
        try {
            $mgApps = & $getGraphItems "/v1.0/applications/$ObjectID"
        }
        catch {
            Write-Error -ErrorRecord $_
            $mgApps = $null
        }
    }
    elseif ($DisplayName) {
        if ($DisplayName -match '[*?]') {
            # Wildcard mode: extract base search keyword for server-side pre-filter
            $searchKeyword = ($DisplayName -replace '[*?]', '').Trim()
            Write-Verbose "Wildcard detected. Using Graph \$search with keyword '$searchKeyword' then PowerShell -like '$DisplayName'"

            if ($searchKeyword) {
                $uri = "/v1.0/applications?`$search=`"displayName:$searchKeyword`"&`$count=true&`$select=id,displayName"
                $result = Invoke-MgGraphRequest -Uri $uri -Method GET -Headers @{ 'ConsistencyLevel' = 'eventual' }
            }
            else {
                # Pattern is only wildcards (e.g. "*") — fetch all
                $uri = '/v1.0/applications?$select=id,displayName'
                $result = Invoke-MgGraphRequest -Uri $uri -Method GET
            }

            $candidateItems = @(& { $page = $result; while ($page) { $page.value; $nextPage = $page.'@odata.nextLink'; $page = if ($nextPage) { Invoke-MgGraphRequest -Uri $nextPage -Method GET -Headers @{ ConsistencyLevel = 'eventual' } -ErrorAction Stop } else { $null } } })
            $matchingIds = ($candidateItems | Where-Object { $_.displayName -like $DisplayName }).id

            if ($matchingIds) {
                $mgApps = @($matchingIds | ForEach-Object {
                        try {
                            & $getGraphItems "/v1.0/applications/$_"
                        }
                        catch {
                            Write-Error -ErrorRecord $_
                        }
                    })
                Write-Verbose "Found $($mgApps.Count) application(s) matching wildcard pattern '$DisplayName'"
            }
            else {
                $mgApps = @()
            }
        }
        else {
            # Exact match mode (no wildcards)
            $escaped = $DisplayName -replace "'", "''"
            $filter = "DisplayName eq '$escaped'"
            Write-Verbose "Filtering applications with: $filter"
            $mgApps = & $getGraphItems "/v1.0/applications?`$filter=$([System.Uri]::EscapeDataString($filter))"

            # If no exact match found, try to find apps where trimmed DisplayName matches
            if (-not $mgApps) {
                Write-Verbose "No exact match found. Searching for apps with trimmed DisplayName matching '$DisplayName'..."
                $filter = "startswith(DisplayName, '$escaped')"
                $candidateApps = & $getGraphItems "/v1.0/applications?`$filter=$([System.Uri]::EscapeDataString($filter))"

                # Filter in PowerShell to find apps where trimmed name matches
                $mgApps = $candidateApps | Where-Object { $_.DisplayName.Trim() -eq $DisplayName }

                if ($mgApps) {
                    Write-Verbose "Found $($mgApps.Count) application(s) with trimmed DisplayName matching '$DisplayName'"
                }
            }
        }
    }
    else {
        $mgApps = & $getGraphItems '/v1.0/applications'
    }

    if (-not $mgApps) {
        Write-Host 'No applications found' -ForegroundColor Yellow
        return
    }

    Write-Host "$($mgApps.Count) application(s) found" -ForegroundColor Green

    # Per-application processing. Emits one object per credential (or a fallback object).
    # Shared by the sequential, parallel and batch paths: the batch path fetches the owners upfront
    # via the $batch endpoint and passes them as PreFetchedOwners.
    $processApp = {
        param($mgApp, $Prefix = '', $PreFetchedOwners = $null)

        Write-Host "$Prefix$($mgApp.DisplayName)" -ForegroundColor Cyan

        # Reset to $null before each call: prevents previous iteration's value from bleeding through on silent errors
        $ownerObjects = $null
        $ownerString = $null
        $ownerObjects = if ($null -ne $PreFetchedOwners) {
            $PreFetchedOwners
        }
        else {
            # Every page of owners. Self-contained calls: this scriptblock also runs in parallel runspaces.
            try {
                $ownersUri = "/v1.0/applications/$($mgApp.Id)/owners"
                while ($ownersUri) {
                    $ownersPage = Invoke-MgGraphRequest -Uri $ownersUri -Method GET -OutputType PSObject -ErrorAction Stop
                    $ownersPage.value
                    $ownersUri = $ownersPage.'@odata.nextLink'
                }
            }
            catch {
                Write-Warning "Could not read the owners of '$($mgApp.DisplayName)': $($_.Exception.Message)"
            }
        }

        # Build owners string: DisplayName for each owner, joined with '|'
        if ($ownerObjects) {
            $ownerString = ($ownerObjects | ForEach-Object {
                    $ownerDisplayName = if ($_.PSObject.Properties['displayName']) {
                        $_.displayName
                    }

                    if ([string]::IsNullOrEmpty($ownerDisplayName)) { $_.Id } else { $ownerDisplayName }
                }) -join '|'
        }

        # Check for leading/trailing spaces in DisplayName
        $recommendation = $null
        if ($mgApp.DisplayName -ne $mgApp.DisplayName.Trim()) {
            $recommendation = 'DisplayName contains leading or trailing spaces - consider renaming'
            Write-Warning "Application '$($mgApp.DisplayName)' has leading or trailing spaces in the displayName"
        }

        foreach ($keyCredential in $mgApp.KeyCredentials) {
            [PSCustomObject][ordered]@{
                DisplayName             = $mgApp.DisplayName
                Recommendation          = $recommendation
                CredentialType          = 'KeyCredentials'
                AppId                   = $mgApp.AppId
                EntraUrl                = "https://entra.microsoft.com/#view/Microsoft_AAD_RegisteredApps/ApplicationMenuBlade/~/Credentials/appId/$($mgApp.AppId)"
                CredentialDescription   = $keyCredential.DisplayName
                CredentialStartDate     = $keyCredential.StartDateTime
                CredentialExpiryDate    = $keyCredential.EndDateTime
                # CredentialExpiryDate is date time, compared to now and see it is valid
                CredentialValid         = $keyCredential.EndDateTime -gt (Get-Date)
                CredentialExpiresInDays = if ($keyCredential.EndDateTime) { [int](New-TimeSpan -Start (Get-Date) -End $keyCredential.EndDateTime).TotalDays } else { $null }
                Type                    = $keyCredential.Type
                Usage                   = $keyCredential.Usage
                Owners                  = $ownerString
            }
        }

        foreach ($passwordCredential in $mgApp.PasswordCredentials) {
            [PSCustomObject][ordered]@{
                DisplayName             = $mgApp.DisplayName
                Recommendation          = $recommendation
                CredentialType          = 'PasswordCredentials'
                AppId                   = $mgApp.AppId
                EntraUrl                = "https://entra.microsoft.com/#view/Microsoft_AAD_RegisteredApps/ApplicationMenuBlade/~/Credentials/appId/$($mgApp.AppId)"
                CredentialDescription   = $passwordCredential.DisplayName
                CredentialStartDate     = $passwordCredential.StartDateTime
                CredentialExpiryDate    = $passwordCredential.EndDateTime
                # CredentialExpiryDate is date time, compared to now and see it is valid
                CredentialValid         = $passwordCredential.EndDateTime -gt (Get-Date)
                CredentialExpiresInDays = if ($passwordCredential.EndDateTime) { [int](New-TimeSpan -Start (Get-Date) -End $passwordCredential.EndDateTime).TotalDays } else { $null }
                Type                    = 'NA'
                Usage                   = 'NA'
                Owners                  = $ownerString
            }
        }

        # Apps without any KeyCredentials or PasswordCredentials are intentionally skipped.
    }

    if ($useBatch) {
        Write-Verbose 'Retrieving application owners with the Graph $batch endpoint (20 requests per HTTP call)...'
        $ownersRequests = [System.Collections.Generic.List[hashtable]]::new()
        foreach ($mgApp in $mgApps) {
            $ownersRequests.Add(@{
                    id     = "$($mgApp.Id)"
                    method = 'GET'
                    url    = "/applications/$($mgApp.Id)/owners"
                })
        }

        $ownersResponses = Invoke-MgGraphBatchRequest -Requests $ownersRequests -GraphVersion 'v1.0' -Activity 'Getting application owners'

        $i = 0
        $mgAppsCount = @($mgApps).Count
        foreach ($mgApp in $mgApps) {
            $i++
            # A failed/missing batch response passes $null: the scriptblock then reads the owners itself
            $ownersResponse = $ownersResponses["$($mgApp.Id)"]
            # A response with more pages (@odata.nextLink) is read again in full by the scriptblock
            $preFetchedOwners = if ($ownersResponse -and $ownersResponse.status -eq 200 -and -not $ownersResponse.body.'@odata.nextLink') { @($ownersResponse.body.value) } else { $null }

            $results = & $processApp $mgApp "($i/$mgAppsCount) - " $preFetchedOwners
            foreach ($result in $results) {
                if ($result) { $credentialsArray.Add($result) }
            }
        }
    }
    elseif ($useParallel) {
        Write-Verbose "Processing applications in parallel (ThrottleLimit: $ThrottleLimit)..."
        $processText = $processApp.ToString()
        $parallelResults = $mgApps | ForEach-Object -ThrottleLimit $ThrottleLimit -Parallel {
            Import-Module Microsoft.Graph.Authentication -ErrorAction SilentlyContinue
            $sb = [scriptblock]::Create($using:processText)
            & $sb $_
        }
        foreach ($result in $parallelResults) {
            if ($result) { $credentialsArray.Add($result) }
        }
    }
    else {
        $i = 0
        foreach ($mgApp in $mgApps) {
            $i++
            $results = & $processApp $mgApp "($i/$($mgApps.Count)) - "
            foreach ($result in $results) {
                if ($result) { $credentialsArray.Add($result) }
            }
        }
    }

    # Check for expiring credentials and send notification if enabled
    if ($RunFromAzureAutomation.IsPresent) {
        # Report footer version: resolved from the loaded PS365 module, with a hardcoded fallback for
        # standalone deployments (e.g. Azure Automation runbook) where the module is not available.
        # Keep the fallback in sync with ModuleVersion in PS365.psd1.
        $ps365Module = Get-Module -Name 'PS365' -ErrorAction SilentlyContinue
        $ps365Version = if ($ps365Module) { $ps365Module.Version } else { '0.7.1' }
        $ps365VersionDisplay = " (PS365 v$ps365Version)"

        # Human-readable execution duration for the report footer (e.g. '4 min 32 s' or '45 s')
        $executionElapsed = $executionStopwatch.Elapsed
        $executionTimeDisplay = if ($executionElapsed.TotalMinutes -ge 1) {
            '{0} min {1} s' -f [int][Math]::Floor($executionElapsed.TotalMinutes), $executionElapsed.Seconds
        }
        else {
            '{0} s' -f [int][Math]::Ceiling($executionElapsed.TotalSeconds)
        }

        $expiringCredentials = $credentialsArray | Where-Object {
            $null -ne $_.CredentialExpiresInDays -and 
            $_.CredentialExpiresInDays -le $ExpirationThresholdDays
        }
        
        # Calculate statistics for different expiration categories
        $halfThreshold = [int]($ExpirationThresholdDays / 2)
        $expiredCredentials = $credentialsArray | Where-Object { 
            $null -ne $_.CredentialExpiresInDays -and $_.CredentialExpiresInDays -le 0 
        }
        $credentialsExpiringCritical =$credentialsArray | Where-Object { 
            $null -ne $_.CredentialExpiresInDays -and $_.CredentialExpiresInDays -le $halfThreshold -and $_.CredentialExpiresInDays -gt 0 
        }
        $credentialsExpiringWarning =$credentialsArray | Where-Object { 
            $null -ne $_.CredentialExpiresInDays -and $_.CredentialExpiresInDays -le $ExpirationThresholdDays -and $_.CredentialExpiresInDays -gt 0 
        }
        
        Write-Verbose "Sending notification email. Found $($expiringCredentials.Count) credentials expiring within $ExpirationThresholdDays days."

        $expiringCredentials = $expiringCredentials | Sort-Object CredentialExpiresInDays
            
        $emailBody = @"
<!DOCTYPE html>
<html>
<head>
<title>Microsoft Entra ID Application Credentials Expiration Alert</title>
<style>
    body { 
        font-family: Segoe UI, SegoeUI, Roboto, "Helvetica Neue", Arial, sans-serif; 
        margin: 0; 
        padding: 20px; 
        color: #11100f; 
        font-size: 14px;
        line-height: 20px;
        background-color: #ffffff;
    }

    h2 { 
        padding-top: 0; 
        margin: 0 0 16px 0; 
        font-family: "Segoe UI Semibold", SegoeUISemibold, "Segoe UI", SegoeUI, Roboto, "Helvetica Neue", Arial, sans-serif;
        font-weight: 600; 
        font-size: 20px; 
        line-height: 28px;
        color: #323130;
    }
    
    table { 
        border-spacing: 0; 
        border-collapse: collapse; 
        width: 100%; 
        margin-bottom: 20px;
        background-color: #ffffff;
        border-radius: 8px;
        overflow: hidden;
        box-shadow: 0 2px 8px rgba(0,0,0,0.1);
    }
    
    th { 
        vertical-align: middle;
        color: #ffffff;
        background-color: #323130;
        padding: 3px 8px;
        text-align: left;
        font-family: "Segoe UI Semibold", SegoeUISemibold, "Segoe UI", SegoeUI, Roboto, "Helvetica Neue", Arial, sans-serif;
        font-weight: 600;
        font-size: 12px;
        line-height: 16px;
        word-wrap: break-word;
    }
    
    td { 
        vertical-align: middle;
        color: #11100f;
        padding: 3px 8px;
        border-bottom: solid 1px #c8c6c4;
        word-wrap: break-word;
        font-size: 12px;
        line-height: 16px;
    }
    
    .critical { background-color: #FFF0F0; color: #A80000; }
    .warning { background-color: #FDEFD0; color: #7A3A00; }
    .caution { background-color: #CCE4FF; color: #003882; }
    
    .footer {
        margin-top: 30px;
        padding: 20px;
        background-color: #faf9f8;
        border-radius: 8px;
        border-top: 3px solid #de761d;
    }
    
    .footer p {
        margin: 8px 0;
        font-size: 13px;
        color: #605e5c;
    }
    
    .action-required {
        font-weight: 600;
        color: #d73502;
    }
</style>
</head>
<body>
    <!-- PS365 branding: plain table with inline styles, the only layout Outlook renders reliably -->
    <table border="0" cellspacing="0" cellpadding="0" width="100%" style="width:100%;border-collapse:collapse;margin-bottom:16px;background:#de761d;border-radius:0;box-shadow:none;border-bottom:3px solid #00353f;" role="presentation">
        <tr>
            <td style="padding:12px 16px;border-bottom:none;">
                <span style="font-family:'Segoe UI Semibold','Segoe UI',sans-serif;font-size:16px;font-weight:700;color:#00353f;">Microsoft Entra ID Application Credentials Expiration Alert</span><br>
                <span style="font-family:'Segoe UI',sans-serif;font-size:12px;color:#00353f;"><a href="https://ps365.clidsys.com" style="color:#00353f;font-weight:700;text-decoration:none;">PS365</a> by <a href="https://clidsys.com" style="color:#ffffff;background:#00353f;padding:0 5px;font-weight:700;text-decoration:none;">Clidsys</a></span>
            </td>
        </tr>
    </table>
    <table border="0" cellspacing="0" cellpadding="0" width="100%" style="width:100%;border-collapse:collapse;margin-bottom:12px;background:transparent;box-shadow:none;" role="presentation">
        <tr>
            <td width="33%" valign="top" style="width:33%;padding:4pt 3pt 4pt 5pt;">
                <table border="0" cellspacing="0" cellpadding="0" width="100%" style="width:100%;background:#FFF0F0;border-collapse:collapse;margin-bottom:0;box-shadow:none;" role="presentation">
                    <tr>
                        <td valign="top" style="padding:6pt 8pt 6pt 8pt;border-bottom:none;">
                            <h4 align="center" style="margin:0 0 5pt 0;text-align:center;line-height:14pt;font-size:11pt;font-family:'Segoe UI Semibold',sans-serif;color:#A80000;font-weight:600;">Expired secrets</h4>
                            <table border="0" cellspacing="0" cellpadding="0" width="100%" style="width:100%;border-collapse:collapse;margin-bottom:0;background:transparent;box-shadow:none;" role="presentation">
                                <tr>
                                    <td width="50%" valign="top" style="width:50%;padding:2pt 0 2pt 0;text-align:right;border-bottom:none;">
                                        <span style="font-size:18pt;font-family:'Segoe UI',sans-serif;color:#A80000;font-weight:bold;">$($expiredCredentials.Count)</span>
                                    </td>
                                    <td width="50%" valign="middle" style="width:50%;padding:2pt 0 2pt 6pt;font-size:9pt;font-family:'Segoe UI',sans-serif;color:#A80000;border-bottom:none;vertical-align:middle;">
                                        secrets already expired
                                    </td>
                                </tr>
                            </table>
                        </td>
                    </tr>
                </table>
            </td>
            <td width="34%" valign="top" style="width:34%;padding:4pt 3pt 4pt 3pt;">
                <table border="0" cellspacing="0" cellpadding="0" width="100%" style="width:100%;background:#FDEFD0;border-collapse:collapse;margin-bottom:0;box-shadow:none;" role="presentation">
                    <tr>
                        <td valign="top" style="padding:6pt 8pt 6pt 8pt;border-bottom:none;">
                            <h4 align="center" style="margin:0 0 5pt 0;text-align:center;line-height:14pt;font-size:11pt;font-family:'Segoe UI Semibold',sans-serif;color:#7A3A00;font-weight:600;">Expiring within $halfThreshold days</h4>
                            <table border="0" cellspacing="0" cellpadding="0" width="100%" style="width:100%;border-collapse:collapse;margin-bottom:0;background:transparent;box-shadow:none;" role="presentation">
                                <tr>
                                    <td width="50%" valign="top" style="width:50%;padding:2pt 0 2pt 0;text-align:right;border-bottom:none;">
                                        <span style="font-size:18pt;font-family:'Segoe UI',sans-serif;color:#7A3A00;font-weight:bold;">$($credentialsExpiringCritical.Count)</span>
                                    </td>
                                    <td width="50%" valign="middle" style="width:50%;padding:2pt 0 2pt 6pt;font-size:9pt;font-family:'Segoe UI',sans-serif;color:#7A3A00;border-bottom:none;vertical-align:middle;">
                                        secrets expire within $halfThreshold days
                                    </td>
                                </tr>
                            </table>
                        </td>
                    </tr>
                </table>
            </td>
            <td width="33%" valign="top" style="width:33%;padding:4pt 5pt 4pt 3pt;">
                <table border="0" cellspacing="0" cellpadding="0" width="100%" style="width:100%;background:#CCE4FF;border-collapse:collapse;margin-bottom:0;box-shadow:none;" role="presentation">
                    <tr>
                        <td valign="top" style="padding:6pt 8pt 6pt 8pt;border-bottom:none;">
                            <h4 align="center" style="margin:0 0 5pt 0;text-align:center;line-height:14pt;font-size:11pt;font-family:'Segoe UI Semibold',sans-serif;color:#003882;font-weight:600;">Expiring within $ExpirationThresholdDays days</h4>
                            <table border="0" cellspacing="0" cellpadding="0" width="100%" style="width:100%;border-collapse:collapse;margin-bottom:0;background:transparent;box-shadow:none;" role="presentation">
                                <tr>
                                    <td width="50%" valign="top" style="width:50%;padding:2pt 0 2pt 0;text-align:right;border-bottom:none;">
                                        <span style="font-size:18pt;font-family:'Segoe UI',sans-serif;color:#003882;font-weight:bold;">$($credentialsExpiringWarning.Count)</span>
                                    </td>
                                    <td width="50%" valign="middle" style="width:50%;padding:2pt 0 2pt 6pt;font-size:9pt;font-family:'Segoe UI',sans-serif;color:#003882;border-bottom:none;vertical-align:middle;">
                                        secrets expire within $ExpirationThresholdDays days
                                    </td>
                                </tr>
                            </table>
                        </td>
                    </tr>
                </table>
            </td>
        </tr>
    </table>

    <h2>Credentials requiring attention</h2>
    <table>
        <tr>
            <th>Application</th>
            <th>Credential Type</th>
            <th>Description</th>
            <th>Expires In (Days)</th>
            <th>Expiry Date</th>
            <th>Owners</th>
        </tr>
"@

        foreach ($cred in $expiringCredentials) {
            $rowClass = if ($cred.CredentialExpiresInDays -le 0) { 'critical' } elseif ($cred.CredentialExpiresInDays -le $halfThreshold) { 'warning' } else { 'caution' }
            $expiresInDaysDisplay = if ($cred.CredentialExpiresInDays -lt 0) { "$($cred.CredentialExpiresInDays) (already expired)" } else { $cred.CredentialExpiresInDays }
            $appLink = "<strong style=`"color:#11100f;font-size:12px;line-height:16px;`">$($cred.DisplayName)</strong> <a href=`"$($cred.EntraUrl)`" style=`"text-decoration:none;font-size:14px;line-height:16px;`" title=`"Open in Entra`">&#x1F517;</a>"
            $ownersList = @($cred.Owners -split '\|' | Where-Object { $_ })
            $ownersHtml = if ($ownersList.Count -gt 1) { ($ownersList | ForEach-Object { "- $_" }) -join '<br>' } else { $ownersList -join '' }
            $emailBody += "<tr class=`"$rowClass`"><td>$appLink</td><td>$($cred.CredentialType)</td><td>$($cred.CredentialDescription)</td><td><strong>$expiresInDaysDisplay</strong></td><td>$($cred.CredentialExpiryDate)</td><td>$ownersHtml</td></tr>"
        }

        if ($expiringCredentials.Count -eq 0) {
            $emailBody += '<tr><td colspan="6" style="text-align:center;padding:12px 8px;color:#605e5c;font-style:italic;">No credentials requiring attention - all credentials are healthy.</td></tr>'
        }
            
        $emailFooter = if ($expiringCredentials.Count -gt 0) {
            '<p class="action-required">Action Required:</p><p>Please review and renew these credentials before they expire to avoid service disruptions.</p>'
        }
        else {
            '<p style="color:#107C10;font-weight:600;">All credentials are healthy. No action required at this time.</p>'
        }

        $emailSubject = if ($expiringCredentials.Count -gt 0) {
            "Microsoft Entra ID Application Credentials Expiring ($($expiringCredentials.Count) credentials)"
        }
        else {
            'Microsoft Entra ID Application Credentials - All Healthy'
        }

        $emailBody += @"
    </table>
    
    <div class="footer">
        $emailFooter
        <hr style="border: none; border-top: 1px solid #d2d0ce; margin: 15px 0;">
        <p>Generated by <a href="https://ps365.clidsys.com" style="color:#00353f;font-weight:600;">PS365</a> - built and maintained by <a href="https://clidsys.com" style="color:#b35a10;font-weight:600;">Clidsys</a></p>
        <p><em>Generated on $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') by Get-MgApplicationCredential$ps365VersionDisplay - execution time: $executionTimeDisplay</em></p>
    </div>
</body>
</html>
"@

        try {
            $params = @{
                message         = @{
                    subject      = $emailSubject
                    body         = @{
                        contentType = 'HTML'
                        content     = $emailBody
                    }
                    toRecipients = @(
                        $NotificationRecipient | ForEach-Object {
                            @{
                                emailAddress = @{
                                    address = $_
                                }
                            }
                        }
                    )
                }
                saveToSentItems = $false
            }

            $mailParams = @{
                Method      = 'POST'
                Uri         = "/v1.0/users/$NotificationSender/sendMail"
                Body        = ($params | ConvertTo-Json -Depth 10)
                ContentType = 'application/json'
                ErrorAction = 'Stop'
            }
            $null = Invoke-MgGraphRequest @mailParams
            Write-Host -ForegroundColor Green "Expiration notification email sent successfully to $($NotificationRecipient -join ', ')"
        }
        catch {
            Write-Warning "Failed to send notification email: $($_.Exception.Message)"
        }
    }

    if ($ExportToExcel.IsPresent) {
        $now = Get-Date -Format 'yyyy-MM-dd_HHmmss'
        $excelFilePath = "$(if ($ExportPath) { $ExportPath } else { $env:userprofile })\$now-MgApplicationCredential.xlsx"
        Write-Host -ForegroundColor Cyan 'Exporting application credentials to Excel...'
        $credentialsArray | Export-Excel -Path $excelFilePath -AutoSize -AutoFilter -WorksheetName 'EntraApplicationCredentials' -TableStyle Light9
        # Private helper: absent when the script is deployed standalone as an Azure Automation runbook
        if (Get-Command -Name Add-PS365ExcelAboutSheet -ErrorAction SilentlyContinue) { Add-PS365ExcelAboutSheet -Path $excelFilePath }
        Write-Host -ForegroundColor Green 'Excel report exported to:'
        Write-Host -ForegroundColor White "  $excelFilePath"
    }
    elseif (-not $RunFromAzureAutomation.IsPresent) {
        return $credentialsArray
    }
}
