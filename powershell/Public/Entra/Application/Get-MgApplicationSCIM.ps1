<#
    .SYNOPSIS
    Retrieves all Entra ID applications configured for SCIM provisioning.

    .DESCRIPTION
    This function returns a list of all Entra ID applications with SCIM provisioning enabled,
    along with their synchronization job details and settings.

    .PARAMETER ExcludeAttributeMappings
    (Optional) If specified, skips the retrieval of the attribute mapping schema (ObjectMappings). This speeds up execution significantly when mapping details are not needed.

    .PARAMETER IncludeFailedObjects
    (Optional) If specified, fetches the list of objects currently in error (escrowed) for each synchronization job via the provisioning audit logs API.
    Requires the AuditLog.Read.All permission. If connecting interactively, this scope is added automatically.

    .PARAMETER ExportToExcel
    (Optional) If specified, exports the results to an Excel file in the user's profile directory.

    .PARAMETER ForceNewToken
    (Optional) Forces the function to disconnect and reconnect to Microsoft Graph to obtain a new access token.

    .PARAMETER ObjectID
    (Optional) Retrieves the SCIM configuration for a specific application by its ObjectID.

    .PARAMETER DisplayName
    (Optional) Retrieves the SCIM configuration for a specific application by its DisplayName.
    Supports wildcards (* and ?) for partial name matching (e.g. "Azure*", "*Portal*").

    .PARAMETER RunFromAzureAutomation
    (Optional) If specified, uses managed identity authentication instead of interactive authentication.
    This is useful when running the script in Azure environments like Azure Functions, Logic Apps, or VMs with managed identity enabled.
    When this parameter is used, NotificationRecipient and NotificationSender are required.

    PowerShell modules used in Azure Automation must be a MAXIMUM of version 2.25.0 when using PowerShell < 7.4.0, because starting from version 2.26.0, PowerShell 7.4.0 is required, and Azure Automation does not support it yet as of February 2026. For PowerShell 7.4.0+, there are no version restrictions.
    https://github.com/microsoftgraph/msgraph-sdk-powershell/issues/3147
    https://github.com/microsoftgraph/msgraph-sdk-powershell/issues/3151
    https://github.com/microsoftgraph/msgraph-sdk-powershell/issues/3166

    .PARAMETER NotificationRecipient
    (Required when RunFromAzureAutomation is enabled) One or more email addresses to receive synchronization health notifications. Pass an array, or one string separated by commas or semicolons.

    .PARAMETER NotificationSender
    (Required when RunFromAzureAutomation is enabled) Email address of the sender for synchronization health notifications.

    .PARAMETER DisableParallel
    (Optional) Forces sequential processing. By default, on PowerShell 7+ the function scans service principals in
    parallel (ForEach-Object -Parallel) to speed up discovery; on PowerShell 5.1 it always runs sequentially.

    .PARAMETER UseBatchRequest
    (Optional) Uses the Microsoft Graph JSON $batch endpoint (via Invoke-MgGraphBatchRequest, 20 requests per
    HTTP call with automatic HTTP 429 retry) for the synchronization jobs discovery phase, instead of
    ForEach-Object -Parallel. Requires the PS365 module (Invoke-MgGraphBatchRequest); when the command is not
    available (e.g. script deployed standalone), the function warns and falls back to the default behavior.

    .PARAMETER ThrottleLimit
    (Optional) Maximum number of concurrent runspaces when running in parallel. Default is 5.
    Keep this value moderate to avoid Microsoft Graph throttling (HTTP 429).

    .PARAMETER EntraCloudSync
    (Optional) Returns only Entra Cloud Sync jobs (synchronization templateId 'AD2AADProvisioning' or 'AD2AADPasswordHash'),
    excluding application provisioning (SCIM) jobs.
    Note: Microsoft Graph has no tenant-wide endpoint to list synchronization jobs by templateId; jobs are nested per
    service principal, so this filter is applied client-side after enumerating service principals.

    .EXAMPLE
    $scimApps = Get-MgApplicationSCIM

    Retrieves all Entra ID applications with SCIM provisioning enabled.

    .EXAMPLE
    Get-MgApplicationSCIM -DisableParallel

    Forces sequential processing even on PowerShell 7+ (useful for debugging or to avoid concurrent Graph calls).

    .EXAMPLE
    Get-MgApplicationSCIM -UseBatchRequest

    Uses the Graph JSON $batch endpoint for the discovery phase (20 requests per HTTP call, automatic 429 retry).
    Requires the PS365 module; falls back to the default behavior when Invoke-MgGraphBatchRequest is not available.

    .EXAMPLE
    Get-MgApplicationSCIM -EntraCloudSync

    Returns only Entra Cloud Sync jobs, excluding application provisioning (SCIM) jobs.

    .EXAMPLE
    Get-MgApplicationSCIM -ForceNewToken

    Forces the function to disconnect and reconnect to Microsoft Graph to obtain a new access token.

    .EXAMPLE
    Get-MgApplicationSCIM -ExportToExcel

    Exports the SCIM configuration details to an Excel file.

    .EXAMPLE
    Get-MgApplicationSCIM -ObjectID "xxx-xxx-xxx"

    Retrieves the SCIM configuration for a specific application by its ObjectID.

    .EXAMPLE
    Get-MgApplicationSCIM -DisplayName "My App"

    Retrieves the SCIM configuration for a specific application by its DisplayName.

    .EXAMPLE
    Get-MgApplicationSCIM -DisplayName "Azure*"

    Retrieves the SCIM configuration for all applications whose DisplayName starts with "Azure".

    .EXAMPLE
    Get-MgApplicationSCIM -DisplayName "*Provisioning*"

    Retrieves the SCIM configuration for all applications whose DisplayName contains "Provisioning".

    .EXAMPLE
    Get-MgApplicationSCIM -RunFromAzureAutomation -NotificationRecipient 'admin@company.com' -NotificationSender 'automation@company.com'

    Gets all SCIM provisioning jobs using managed identity and sends a health report for apps with synchronization issues.

    .LINK
    https://ps365.clidsys.com/docs/commands/Get-MgApplicationSCIM

    .NOTES
    LIMITATIONS
    The groups assignments are not retrieved because based on https://main.iam.ad.ext.azure.com

    This function requires the Microsoft.Graph.Authentication module.
#>

function Get-MgApplicationSCIM {
    [CmdletBinding(DefaultParameterSetName = 'All')]
    param (
        [Parameter(Mandatory = $false, ParameterSetName = 'ByObjectId')]
        [Alias('Identity')]
        [string]$ObjectID,

        [Parameter(Mandatory = $false, ParameterSetName = 'ByDisplayName')]
        [string]$DisplayName,

        [Parameter(Mandatory = $false)]
        [switch]$ExcludeAttributeMappings,

        [Parameter(Mandatory = $false)]
        [switch]$IncludeFailedObjects,

        [Parameter(Mandatory = $false)]
        [switch]$ForceNewToken,
        
        [Parameter(Mandatory = $false)]
        [switch]$ExportToExcel,

        [Parameter(Mandatory = $false, HelpMessage = 'Optional output directory for the Excel export (defaults to the user profile).')]
        [string]$ExportPath,

        [Parameter(Mandatory = $false)]
        [switch]$RunFromAzureAutomation,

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
        [switch]$UseBatchRequest,

        [Parameter(Mandatory = $false)]
        [switch]$EntraCloudSync
    )

    # Execution duration, displayed in the Azure Automation HTML health report footer
    $executionStopwatch = [System.Diagnostics.Stopwatch]::StartNew()

    # Entra Cloud Sync jobs are identified by these synchronization template IDs.
    $cloudSyncTemplateIds = @('AD2AADProvisioning', 'AD2AADPasswordHash')
    $templateFilter = if ($EntraCloudSync) { $cloudSyncTemplateIds } else { $null }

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

        # Only check module version if PowerShell < 7.4 (Azure Automation limitation)
        if ($PSVersionTable.PSVersion -lt [version]'7.4.0') {
            $mgAuth = Get-Module 'Microsoft.Graph.Authentication' -ListAvailable | Sort-Object Version -Descending | Select-Object -First 1
            if ($mgAuth -and [version]$mgAuth.Version -gt [version]'2.25.0') {
                Write-Error "Microsoft.Graph.Authentication v$($mgAuth.Version) is not compatible with Azure Automation on PowerShell $($PSVersionTable.PSVersion). Maximum supported version is 2.25.0. Script execution stopped."
                return
            }
        }
    }

    $synchronizationJobsArray = [System.Collections.Generic.List[PSCustomObject]]::new()
    $synchronizationJobsDetailsArray = [System.Collections.Generic.List[PSCustomObject]]::new()

    if ($ForceNewToken.IsPresent) {
        if (Get-MgContext) {
            $null = Disconnect-MgGraph
        }
    }

    $permissionsNeeded = [System.Collections.Generic.List[string]]@('Application.Read.All', 'Synchronization.Read.All')
    # Mail.Send is not checked: the send right often comes from Exchange RBAC for Applications,
    # which does not put the Mail.Send role in the token. A failed send is reported as a warning.
    if ($IncludeFailedObjects.IsPresent) {
        $permissionsNeeded.Add('AuditLog.Read.All')
    }

    if (-not (Get-MgContext -ErrorAction SilentlyContinue)) {
        if ($RunFromAzureAutomation.IsPresent) {
            Write-Verbose 'Connecting to Microsoft Graph using Managed Identity'
            $null = Connect-MgGraph -Identity -NoWelcome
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

    # Verify AuditLog.Read.All permission when IncludeFailedObjects is requested
    if ($IncludeFailedObjects) {
        $currentScopes = (Get-MgContext).Scopes
        if ($currentScopes -notcontains 'AuditLog.Read.All') {
            Write-Error "AuditLog.Read.All permission is required when -IncludeFailedObjects is specified. Current scopes: $($currentScopes -join ', '). Please use -ForceNewToken to reconnect with the required scope."
            return
        }
        Write-Verbose 'AuditLog.Read.All permission verified.'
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

    # Determine how to search for the Service Principal(s): by ObjectID (GUID), by DisplayName, or all
    if ($ObjectID) {
        try {
            $servicePrincipals = & $getGraphItems "/v1.0/servicePrincipals/$ObjectID"
        }
        catch {
            Write-Error -ErrorRecord $_
            $servicePrincipals = $null
        }
    }
    elseif ($DisplayName) {
        if ($DisplayName -match '[*?]') {
            # Wildcard mode: extract base search keyword for server-side pre-filter
            $searchKeyword = ($DisplayName -replace '[*?]', '').Trim()
            Write-Verbose "Wildcard detected. Using Graph \$search with keyword '$searchKeyword' then PowerShell -like '$DisplayName'"

            if ($searchKeyword) {
                $uri = "/v1.0/servicePrincipals?`$search=`"displayName:$searchKeyword`"&`$count=true&`$select=displayName,id"
                $result = Invoke-MgGraphRequest -Uri $uri -Method GET -Headers @{ 'ConsistencyLevel' = 'eventual' }
            }
            else {
                # Pattern is only wildcards — fetch all
                $uri = '/v1.0/servicePrincipals?$select=displayName,id'
                $result = Invoke-MgGraphRequest -Uri $uri -Method GET
            }

            $candidateItems = @(& { $page = $result; while ($page) { $page.value; $nextPage = $page.'@odata.nextLink'; $page = if ($nextPage) { Invoke-MgGraphRequest -Uri $nextPage -Method GET -Headers @{ ConsistencyLevel = 'eventual' } -ErrorAction Stop } else { $null } } })
            $matchingItems = $candidateItems | Where-Object { $_.displayName -like $DisplayName }
            $servicePrincipals = @($matchingItems | ForEach-Object {
                    [PSCustomObject]@{ DisplayName = $_.displayName; Id = $_.id }
                })
            Write-Verbose "Found $($servicePrincipals.Count) service principal(s) matching wildcard pattern '$DisplayName'"
        }
        else {
            # Exact match mode (no wildcards)
            $escaped = $DisplayName -replace "'", "''"
            $filter = "DisplayName eq '$escaped'"
            Write-Verbose "Filtering service principals with: $filter"
            $servicePrincipals = & $getGraphItems "/v1.0/servicePrincipals?`$filter=$([System.Uri]::EscapeDataString($filter))&`$select=displayName,id"

            # If no exact match found, try to find apps where trimmed DisplayName matches
            if (-not $servicePrincipals) {
                Write-Verbose "No exact match found. Searching for service principals with trimmed DisplayName matching '$DisplayName'..."
                $filter = "startswith(DisplayName, '$escaped')"
                $candidateSPs = & $getGraphItems "/v1.0/servicePrincipals?`$filter=$([System.Uri]::EscapeDataString($filter))&`$select=displayName,id"
                $servicePrincipals = $candidateSPs | Where-Object { $_.DisplayName.Trim() -eq $DisplayName }

                if ($servicePrincipals) {
                    Write-Verbose "Found $($servicePrincipals.Count) service principal(s) with trimmed DisplayName matching '$DisplayName'"
                }
            }
        }
    }
    else {
        $servicePrincipals = & $getGraphItems '/v1.0/servicePrincipals?$select=displayName,id'
    }

    Write-Host "$($servicePrincipals.Count) service principals found"

    # Per-service-principal processing. Returns the enriched synchronization job object, or nothing
    # if the service principal has no synchronization job. Shared by the sequential, parallel and batch
    # paths: the batch path fetches the jobs upfront via the $batch endpoint and passes them as PreFetchedJobs.
    # Every path reads the raw Graph JSON (camelCase); the emitted job keeps the PascalCase shape of the
    # former Microsoft Graph SDK object (BulkUpload, Id, Status, TemplateId...) so the output does not change.
    $processServicePrincipal = {
        param($servicePrincipal, $Prefix = '', $TemplateFilter = $null, $PreFetchedJobs = $null)

        # Copies $Source into an ordered object with the given PascalCase property names, in that order.
        # $Nested maps a property name to the property list of its own nested object (null becomes an
        # object of nulls, like the SDK models did).
        $toSdkShape = {
            param($Source, [string[]]$Names, [hashtable]$Nested = @{})
            $shaped = [ordered]@{}
            foreach ($name in $Names) {
                $value = if ($null -ne $Source) { $Source.$name } else { $null }
                if ($Nested.ContainsKey($name)) {
                    $value = & $toSdkShape $value $Nested[$name]
                }
                $shaped[$name] = $value
            }
            [PSCustomObject]$shaped
        }

        $errorNames = @('Code', 'Message', 'TenantActionable')
        $executionNames = @('ActivityIdentifier', 'CountEntitled', 'CountEntitledForProvisioning', 'CountEscrowed', 'CountEscrowedRaw', 'CountExported', 'CountExports', 'CountImported', 'CountImportedDeltas', 'CountImportedReferenceDeltas', 'Error', 'State', 'TimeBegan', 'TimeEnded')

        $toSdkJob = {
            param($rawJob)
            $rawStatus = $rawJob.status
            $status = [ordered]@{
                Code                               = $rawStatus.code
                CountSuccessiveCompleteFailures    = $rawStatus.countSuccessiveCompleteFailures
                EscrowsPruned                      = $rawStatus.escrowsPruned
                LastExecution                      = & $toSdkShape $rawStatus.lastExecution $executionNames @{ Error = $errorNames }
                LastSuccessfulExecution            = & $toSdkShape $rawStatus.lastSuccessfulExecution $executionNames @{ Error = $errorNames }
                LastSuccessfulExecutionWithExports = & $toSdkShape $rawStatus.lastSuccessfulExecutionWithExports $executionNames @{ Error = $errorNames }
                Progress                           = @($rawStatus.progress | ForEach-Object { & $toSdkShape $_ @('CompletedUnits', 'ProgressObservationDateTime', 'TotalUnits', 'Units') })
                Quarantine                         = & $toSdkShape $rawStatus.quarantine @('CurrentBegan', 'Error', 'NextAttempt', 'Reason', 'SeriesBegan', 'SeriesCount') @{ Error = $errorNames }
                SteadyStateFirstAchievedTime       = $rawStatus.steadyStateFirstAchievedTime
                SteadyStateLastAchievedTime        = $rawStatus.steadyStateLastAchievedTime
                SynchronizedEntryCountByType       = @($rawStatus.synchronizedEntryCountByType | ForEach-Object { & $toSdkShape $_ @('Key', 'Value') })
                TroubleshootingUrl                 = $rawStatus.troubleshootingUrl
            }

            # The schedule interval is an ISO 8601 duration ('PT40M'): a TimeSpan, as the SDK returned it
            $interval = $rawJob.schedule.interval
            if ($interval -is [string] -and $interval) {
                $interval = [System.Xml.XmlConvert]::ToTimeSpan($interval)
            }

            [ordered]@{
                BulkUpload           = [PSCustomObject]@{ Id = $rawJob.bulkUpload.id }
                Id                   = $rawJob.id
                Schedule             = [PSCustomObject][ordered]@{ Expiration = $rawJob.schedule.expiration; Interval = $interval; State = $rawJob.schedule.state }
                Schema               = $null
                Status               = [PSCustomObject]$status
                TemplateId           = $rawJob.templateId
                AdditionalProperties = @{}
            }
        }

        Write-Host "$Prefix$($servicePrincipal.DisplayName): check for synchronization jobs" -ForegroundColor Cyan

        $jobs = if ($null -ne $PreFetchedJobs) {
            $PreFetchedJobs
        }
        else {
            # Self-contained call: this scriptblock also runs in parallel runspaces
            $jobsUri = "/v1.0/servicePrincipals/$($servicePrincipal.Id)/synchronization/jobs"
            while ($jobsUri) {
                $jobsPage = Invoke-MgGraphRequest -Uri $jobsUri -Method GET -OutputType PSObject
                $jobsPage.value
                $jobsUri = $jobsPage.'@odata.nextLink'
            }
        }

        # Optionally keep only jobs matching the requested synchronization template IDs (e.g. Entra Cloud Sync)
        if ($TemplateFilter) {
            $jobs = $jobs | Where-Object { $_.templateId -in $TemplateFilter }
        }

        if (-not $jobs) {
            Write-Host "$($servicePrincipal.DisplayName) - No synchronization job found" -ForegroundColor Yellow
            return
        }

        Write-Host "$($servicePrincipal.DisplayName) - $(@($jobs).Count) synchronization job(s) found" -ForegroundColor Green

        # A service principal can hold more than one synchronization job: process each one individually.
        foreach ($job in $jobs) {
            $rawJobPropertyNames = @($job.PSObject.Properties.Name)
            $job | Add-Member -MemberType NoteProperty -Name ServicePrincipalId -Value $servicePrincipal.Id
            $job | Add-Member -MemberType NoteProperty -Name DisplayName -Value $servicePrincipal.DisplayName
            $job | Add-Member -MemberType NoteProperty -Name EntraUrl -Value "https://entra.microsoft.com/#view/Microsoft_AAD_IAM/ManagedAppMenuBlade/~/ProvisioningActivity/objectId/$($servicePrincipal.Id)"

            $provisioningSettings = Invoke-MgGraphRequest -Uri "https://graph.microsoft.com/v1.0/servicePrincipals/$($servicePrincipal.Id)/synchronization/secrets" -Method Get -OutputType PSObject

            $job | Add-Member -MemberType NoteProperty -Name ProvisioningBaseAddress -Value $($provisioningSettings.Value | Where-Object { $_.key -eq 'BaseAddress' }).Value
            $job | Add-Member -MemberType NoteProperty -Name ProvisioningSyncAll -Value $($provisioningSettings.Value | Where-Object { $_.key -eq 'SyncAll' }).Value
            $SyncNotificationSettings = ($provisioningSettings.Value | Where-Object { $_.key -eq 'SyncNotificationSettings' }).Value | ConvertFrom-Json
            $job | Add-Member -MemberType NoteProperty -Name ProvisioningNotificationEnabled -Value $SyncNotificationSettings.Enabled
            $job | Add-Member -MemberType NoteProperty -Name ProvisioningNotificationRecipientAddress -Value $SyncNotificationSettings.Recipients
            $job | Add-Member -MemberType NoteProperty -Name ProvisioningNotificationDeleteThresholdEnabled -Value $SyncNotificationSettings.DeleteThresholdEnabled
            $job | Add-Member -MemberType NoteProperty -Name ProvisioningNotificationDeleteThresholdValue -Value $SyncNotificationSettings.DeleteThresholdValue
            $job | Add-Member -MemberType NoteProperty -Name ProvisioningNotificationHumanResourcesLookaheadQueryEnabled -Value $SyncNotificationSettings.HumanResourcesLookaheadQueryEnabled
            $job | Add-Member -MemberType NoteProperty -Name ProvisioningSkipOutOfScopeDeletions -Value $($provisioningSettings.Value | Where-Object { $_.key -eq 'SkipOutOfScopeDeletions' }).Value

            # Check for leading/trailing spaces in DisplayName
            $recommendation = $null
            if ($servicePrincipal.DisplayName -ne $servicePrincipal.DisplayName.Trim()) {
                $recommendation = 'DisplayName contains leading or trailing spaces - consider renaming'
                Write-Warning "Application '$($servicePrincipal.DisplayName)' has leading or trailing spaces in the displayName"
            }
            $job | Add-Member -MemberType NoteProperty -Name Recommendation -Value $recommendation

            # status Value
            $job | Add-Member -MemberType NoteProperty -Name StatusCode -Value $job.Status.Code
            $job | Add-Member -MemberType NoteProperty -Name StatusCountSuccessiveCompleteFailures -Value $job.Status.CountSuccessiveCompleteFailures
            $job | Add-Member -MemberType NoteProperty -Name StatusEscrowsPruned -Value $job.Status.EscrowsPruned
            $job | Add-Member -MemberType NoteProperty -Name StatusSteadyStateFirstAchievedTime -Value $job.Status.SteadyStateFirstAchievedTime
            $job | Add-Member -MemberType NoteProperty -Name StatusSteadyStateLastAchievedTime -Value $job.Status.SteadyStateLastAchievedTime
            $job | Add-Member -MemberType NoteProperty -Name StatusTroubleshootingUrl -Value $job.Status.TroubleshootingUrl

            # synchronizationJobSettings Value
            foreach ($property in $job.SynchronizationJobSettings) {
                $job | Add-Member -MemberType NoteProperty -Name $property.Name -Value $property.Value -Force
            }

            # Emit the enriched job (SynchronizationJobSettings dropped - not useful as a column): the columns
            # added above first, then the job properties in the former SDK shape
            $emittedJob = [ordered]@{}
            foreach ($property in $job.PSObject.Properties) {
                if ($property.Name -notin $rawJobPropertyNames) {
                    $emittedJob[$property.Name] = $property.Value
                }
            }
            $sdkJob = & $toSdkJob $job
            foreach ($key in $sdkJob.Keys) {
                $emittedJob[$key] = $sdkJob[$key]
            }
            [PSCustomObject]$emittedJob
        }
    }

    if ($useBatch) {
        Write-Verbose 'Scanning service principals with the Graph $batch endpoint (20 requests per HTTP call)...'
        $jobsRequests = [System.Collections.Generic.List[hashtable]]::new()
        foreach ($servicePrincipal in $servicePrincipals) {
            $jobsRequests.Add(@{
                    id     = "$($servicePrincipal.Id)"
                    method = 'GET'
                    url    = "/servicePrincipals/$($servicePrincipal.Id)/synchronization/jobs"
                })
        }

        $jobsResponses = Invoke-MgGraphBatchRequest -Requests $jobsRequests -GraphVersion 'v1.0' -Activity 'Getting synchronization jobs'

        $i = 0
        $servicePrincipalsCount = @($servicePrincipals).Count
        foreach ($servicePrincipal in $servicePrincipals) {
            $i++
            $response = $jobsResponses["$($servicePrincipal.Id)"]
            # Non-200 responses mean the service principal has no synchronization resource: not a SCIM app
            if (-not $response -or $response.status -ne 200) {
                continue
            }

            # A response with more pages (@odata.nextLink) is read again in full by the scriptblock
            $preFetchedJobs = if ($response.body.'@odata.nextLink') { $null } else { @($response.body.value) }
            $results = & $processServicePrincipal $servicePrincipal "($i/$servicePrincipalsCount) - " $templateFilter $preFetchedJobs
            foreach ($result in $results) {
                if ($result) { $synchronizationJobsArray.Add($result) }
            }
        }
    }
    elseif ($useParallel) {
        Write-Verbose "Scanning service principals in parallel (ThrottleLimit: $ThrottleLimit)..."
        # ForEach-Object -Parallel runs in separate runspaces of the same process; the Microsoft.Graph
        # auth session is process-wide, but the cmdlet modules must be imported in each runspace.
        # The scriptblock is passed as text and rebuilt to avoid runspace affinity issues.
        $processText = $processServicePrincipal.ToString()
        $parallelResults = $servicePrincipals | ForEach-Object -ThrottleLimit $ThrottleLimit -Parallel {
            Import-Module Microsoft.Graph.Authentication -ErrorAction SilentlyContinue
            $sb = [scriptblock]::Create($using:processText)
            & $sb $_ '' $using:templateFilter
        }
        foreach ($result in $parallelResults) {
            if ($result) { $synchronizationJobsArray.Add($result) }
        }
    }
    else {
        $i = 0
        foreach ($servicePrincipal in $servicePrincipals) {
            $i++
            $results = & $processServicePrincipal $servicePrincipal "($i/$($servicePrincipals.Count)) - " $templateFilter
            foreach ($result in $results) {
                if ($result) { $synchronizationJobsArray.Add($result) }
            }
        }
    }

    $j = 0
    foreach ($job in $synchronizationJobsArray) {
        $j++

        Write-Host "Get synchronization settings $($job.DisplayName) ($j/$($synchronizationJobsArray.Count))"

        if (-not $ExcludeAttributeMappings) {
            $jobSchema = Invoke-MgGraphRequest -Uri "/v1.0/servicePrincipals/$($job.ServicePrincipalId)/synchronization/jobs/$($job.Id)/schema" -Method GET -OutputType PSObject
        }

        $job | Add-Member -MemberType NoteProperty -Name Scheduling -Value $job.Schedule.Interval
        $job | Add-Member -MemberType NoteProperty -Name SchedulingState -Value $job.Schedule.State

        if ($job.Status.Quarantine.CurrentBegan) {
            $job | Add-Member -MemberType NoteProperty -Name Quarantined -Value $true
            $quarantineSeriesBegan = if ($job.Status.Quarantine.SeriesBegan) { " (series started: $($job.Status.Quarantine.SeriesBegan))" } else { '' }
            $quarantineReason = if ($job.Status.Quarantine.Reason) { " | Reason: $($job.Status.Quarantine.Reason)" } else { '' }
            $quarantineNextAttempt = if ($job.Status.Quarantine.NextAttempt) { " | Next attempt: $($job.Status.Quarantine.NextAttempt)" } else { '' }
            $quarantineRecommendation = "Application is in quarantine since $($job.Status.Quarantine.CurrentBegan)$quarantineSeriesBegan$quarantineReason$quarantineNextAttempt - please review provisioning logs in Entra"
            if (-not [string]::IsNullOrWhiteSpace($job.Recommendation)) {
                $job.Recommendation += " | $quarantineRecommendation"
            }
            else {
                $job.Recommendation = $quarantineRecommendation
            }
        }
        else {
            $job | Add-Member -MemberType NoteProperty -Name Quarantined -Value $false
        }

        $job | Add-Member -MemberType NoteProperty -Name LastSuccessfulExecutionDate -Value $job.Status.LastSuccessfulExecution.TimeEnded
        $job | Add-Member -MemberType NoteProperty -Name LastSuccessfulExecutionState -Value $job.Status.LastSuccessfulExecution.State
        $job | Add-Member -MemberType NoteProperty -Name LastSuccessfulExecutionCountEscrowed -Value $job.Status.LastSuccessfulExecution.CountEscrowed
        $job | Add-Member -MemberType NoteProperty -Name LastSuccessfulExecutionWithExportsDate -Value $job.Status.LastSuccessfulExecutionWithExports.TimeEnded
        $job | Add-Member -MemberType NoteProperty -Name LastSuccessfulExecutionWithExportsState -Value $job.Status.LastSuccessfulExecutionWithExports.State
        $job | Add-Member -MemberType NoteProperty -Name LastExecutionCountEscrowed -Value $job.Status.LastExecution.CountEscrowed
        $job | Add-Member -MemberType NoteProperty -Name LastExecutionCountEscrowedRaw -Value $job.Status.LastExecution.CountEscrowedRaw

        if ($IncludeFailedObjects) {
            Write-Verbose "Fetching failed objects for $($job.DisplayName)..."
            $escrowedObjectsList = [System.Collections.Generic.List[PSCustomObject]]::new()
            $dateFrom = (Get-Date).AddDays(-30).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ss.fffZ')
            $dateTo = (Get-Date).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ss.fffZ')
            $spId = $job.ServicePrincipalId
            $spName = [Uri]::EscapeDataString($job.DisplayName)
            $escrowFilter = "(activityDateTime ge $dateFrom and activityDateTime le $dateTo and (provisioningStatusInfo/status eq microsoft.graph.provisioningResult'failure') and (contains(tolower(servicePrincipal/id), '$spId') or contains(tolower(servicePrincipal/displayName), '$spName')))"
            $escrowUri = "https://graph.microsoft.com/v1.0/auditLogs/provisioning?`$filter=$escrowFilter&`$top=500&`$orderby=activityDateTime desc"
            do {
                $escrowResponse = Invoke-MgGraphRequest -Method GET -Uri $escrowUri
                foreach ($item in $escrowResponse['value']) {
                    $failedStep = $item['provisioningSteps'] | Where-Object { $_['status'] -eq 'failure' } | Select-Object -First 1
                    $failedStepDetails = if ($failedStep -and $failedStep['details']) {
                        ($failedStep['details'].GetEnumerator() | ForEach-Object { "$($_.Key): $($_.Value)" }) -join ' | '
                    }
                    else { $null }

                    $errorInfo = $item['provisioningStatusInfo']['errorInformation']
                    $errorCode = if ($errorInfo) { $errorInfo['errorCode'] } elseif ($failedStep) { $failedStep['name'] } else { $null }
                    $reason = if ($errorInfo) { $errorInfo['reason'] } elseif ($failedStep) { $failedStep['description'] } else { $null }

                    $srcDetails = $item['sourceIdentity']['details']
                    $dn = if ($srcDetails -is [System.Collections.IDictionary]) {
                        $srcDetails['DistinguishedName']
                    }
                    elseif ($srcDetails) {
                        ($srcDetails | Where-Object { $_['key'] -eq 'DistinguishedName' })['value']
                    }
                    else { $null }

                    $escrowedObjectsList.Add([PSCustomObject]@{
                            ActivityDateTime      = $item['activityDateTime']
                            SourceDisplayName     = $item['sourceIdentity']['displayName']
                            SourceId              = $item['sourceIdentity']['id']
                            DistinguishedName     = $dn
                            TargetDisplayName     = $item['targetIdentity']['displayName']
                            FailedStep            = if ($failedStep) { $failedStep['name'] } else { $null }
                            FailedStepType        = if ($failedStep) { $failedStep['provisioningStepType'] } else { $null }
                            FailedStepDescription = if ($failedStep) { $failedStep['description'] } else { $null }
                            FailedStepDetails     = $failedStepDetails
                            ErrorCode             = $errorCode
                            Reason                = $reason
                        })
                }
                $escrowUri = $escrowResponse['@odata.nextLink']
            } while ($escrowUri)

            $failedObjectsStats = $escrowedObjectsList |
            Group-Object FailedStep, ErrorCode |
            Sort-Object Count -Descending |
            ForEach-Object {
                $parts = $_.Name -split ', ', 2
                [PSCustomObject]@{
                    FailedStep = $parts[0]
                    ErrorCode  = $parts[1]
                    Count      = $_.Count
                }
            }

            $latestFailedObjects = $escrowedObjectsList |
            Group-Object SourceId |
            ForEach-Object {
                $_.Group | Sort-Object ActivityDateTime -Descending | Select-Object -First 1
            }

            $job | Add-Member -MemberType NoteProperty -Name FailedObjectsStats -Value $failedObjectsStats
            $job | Add-Member -MemberType NoteProperty -Name LatestFailedObjects -Value $latestFailedObjects
            $job | Add-Member -MemberType NoteProperty -Name FailedObjects -Value $escrowedObjectsList
        }

        foreach ($type in $job.Status.SynchronizedEntryCountByType) {
            $key = $type.Key -replace 'urn:ietf:params:scim:schemas:extension:enterprise:2\.0:', '' -replace 'urn:ietf:params:scim:schemas:core:2\.0:', ''
            $count = $type.Value

            $job | Add-Member -MemberType NoteProperty -Name "SynchronizedEntryCountByType_$key" -Value $count
        }

        $attributesArray = [System.Collections.Generic.List[PSCustomObject]]::new()

        if (-not $ExcludeAttributeMappings) {
            foreach ($objectMapping in $jobSchema.SynchronizationRules.ObjectMappings) {

                foreach ($mapping in $objectMapping) {
                    $res = $null

                    if ($mapping.TargetObjectName -like 'urn:ietf:params:scim:schemas:extension:enterprise:2.0:*') {
                        Write-Warning "Object type '$($mapping.TargetObjectName)' includes 'urn:ietf:params:scim:schemas:extension:enterprise:2.0:'. It is removed to improve column name readability and allow reuse of the same column for other SCIM types using only user/group instead of urn:ietf:params:scim:schemas:extension:enterprise:2.0:x"
                        $targetObjectType = $mapping.TargetObjectName -replace 'urn:ietf:params:scim:schemas:extension:enterprise:2.0:', ''
                    }
                    elseif ($mapping.TargetObjectName -like 'urn:ietf:params:scim:schemas:core:2.0:*') {
                        Write-Warning "Object type '$($mapping.TargetObjectName)' includes 'urn:ietf:params:scim:schemas:core:2.0:'. It is removed to improve column name readability and allow reuse of the same column for other SCIM types using only user/group instead of urn:ietf:params:scim:schemas:core:2.0:x"
                        $targetObjectType = $mapping.TargetObjectName -replace 'urn:ietf:params:scim:schemas:core:2.0:', ''
                    }
                    else {
                        $targetObjectType = $mapping.TargetObjectName
                    }

                    $flowTypes = ($mapping.FlowTypes -join ',')
                    $mappingMeta = "Enabled: $($mapping.Enabled) | FlowTypes: $flowTypes | Name: $($mapping.Name) | Source: $($mapping.SourceObjectName)"
                    $job | Add-Member -MemberType NoteProperty -Name "ObjectMapping-$targetObjectType" -Value $mappingMeta -Force

                    if ($flowTypes -ne 'Add,Update,Delete') {
                        $flowTypeRecommendation = "Object mapping for ``$targetObjectType`` has FlowType ``$flowTypes`` expected ``Add,Update,Delete``, please review to be sure it's intentional"
                        if (-not [string]::IsNullOrWhiteSpace($job.Recommendation)) {
                            $job.Recommendation += " | $flowTypeRecommendation"
                        }
                        else {
                            $job.Recommendation = $flowTypeRecommendation
                        }
                    }

                    foreach ($attribute in $mapping.AttributeMappings) {

                        $object = [PSCustomObject][ordered]@{
                            Type                    = $targetObjectType
                            DefaultValue            = $attribute.DefaultValue
                            ExportMissingReferences = $attribute.ExportMissingReferences
                            FlowBehavior            = $attribute.FlowBehavior
                            FlowType                = $attribute.FlowType
                            MatchingPriority        = $attribute.MatchingPriority
                            SourceExpression        = $attribute.Source.Expression
                            SourceAttributeName     = $attribute.Source.AttributeName
                            TargetAttributeName     = $attribute.TargetAttributeName
                        }

                        $attributesArray.Add($object)

                        if ($null -ne $res) {
                            $res = "$res | "
                        }

                        if ([string]::IsNullOrWhiteSpace($object.SourceAttributeName)) {
                            $res = "$res$($object.SourceExpression) --> $($object.TargetAttributeName)"
                        }
                        else {
                            $res = "$res$($object.SourceAttributeName) --> $($object.TargetAttributeName)"
                        }
                    }

                    if ($objectType -like 'urn:ietf:params:scim:schemas:extension:enterprise:2.0:*') {
                        Write-Warning "Object type '$objectType' includes 'urn:ietf:params:scim:schemas:extension:enterprise:2.0:'. It is removed to improve column name readability and allow reuse of the same column for other SCIM types using only user/group instead of urn:ietf:params:scim:schemas:extension:enterprise:2.0:x"
                        $object.Type = $object.Type -replace 'urn:ietf:params:scim:schemas:extension:enterprise:2.0:', ''
                    }
                    $job | Add-Member -MemberType NoteProperty -Name "Attributes-$($object.Type)" -Value $res -Force
                }
            }
        } # end if -not ExcludeAttributeMappings

        $job = $job | Select-Object * -ExcludeProperty Schedule, Schema

        $synchronizationJobsDetailsArray.Add($job)
    }

    # Send health report if running from Azure Automation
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

        $unhealthyJobs = $synchronizationJobsDetailsArray | Where-Object {
            $_.Quarantined -eq $true -or
            $_.CountSuccessiveCompleteFailures -gt 0
        }

        $quarantinedJobs = $synchronizationJobsDetailsArray | Where-Object { $_.Quarantined -eq $true }
        $failingJobs = $synchronizationJobsDetailsArray | Where-Object { $_.CountSuccessiveCompleteFailures -gt 0 }
        $healthyJobs = $synchronizationJobsDetailsArray | Where-Object {
            $_.Quarantined -ne $true -and
            -not ($_.CountSuccessiveCompleteFailures -gt 0)
        }

        Write-Verbose "Sending SCIM health report email ($($unhealthyJobs.Count) issues found out of $($synchronizationJobsDetailsArray.Count) jobs)."

        $emailBody = @"
<!DOCTYPE html>
<html>
<head>
<title>Microsoft Entra ID SCIM Provisioning Health Report</title>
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
                <span style="font-family:'Segoe UI Semibold','Segoe UI',sans-serif;font-size:16px;font-weight:700;color:#00353f;">Microsoft Entra ID SCIM Provisioning Health Report</span><br>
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
                            <h4 align="center" style="margin:0 0 5pt 0;text-align:center;line-height:14pt;font-size:11pt;font-family:'Segoe UI Semibold',sans-serif;color:#A80000;font-weight:600;">Quarantined</h4>
                            <table border="0" cellspacing="0" cellpadding="0" width="100%" style="width:100%;border-collapse:collapse;margin-bottom:0;background:transparent;box-shadow:none;" role="presentation">
                                <tr>
                                    <td width="50%" valign="top" style="width:50%;padding:2pt 0 2pt 0;text-align:right;border-bottom:none;">
                                        <span style="font-size:18pt;font-family:'Segoe UI',sans-serif;color:#A80000;font-weight:bold;">$($quarantinedJobs.Count)</span>
                                    </td>
                                    <td width="50%" valign="middle" style="width:50%;padding:2pt 0 2pt 6pt;font-size:9pt;font-family:'Segoe UI',sans-serif;color:#A80000;border-bottom:none;vertical-align:middle;">
                                        apps in quarantine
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
                            <h4 align="center" style="margin:0 0 5pt 0;text-align:center;line-height:14pt;font-size:11pt;font-family:'Segoe UI Semibold',sans-serif;color:#7A3A00;font-weight:600;">Successive Failures</h4>
                            <table border="0" cellspacing="0" cellpadding="0" width="100%" style="width:100%;border-collapse:collapse;margin-bottom:0;background:transparent;box-shadow:none;" role="presentation">
                                <tr>
                                    <td width="50%" valign="top" style="width:50%;padding:2pt 0 2pt 0;text-align:right;border-bottom:none;">
                                        <span style="font-size:18pt;font-family:'Segoe UI',sans-serif;color:#7A3A00;font-weight:bold;">$($failingJobs.Count)</span>
                                    </td>
                                    <td width="50%" valign="middle" style="width:50%;padding:2pt 0 2pt 6pt;font-size:9pt;font-family:'Segoe UI',sans-serif;color:#7A3A00;border-bottom:none;vertical-align:middle;">
                                        apps with successive failures
                                    </td>
                                </tr>
                            </table>
                        </td>
                    </tr>
                </table>
            </td>
            <td width="33%" valign="top" style="width:33%;padding:4pt 5pt 4pt 3pt;">
                <table border="0" cellspacing="0" cellpadding="0" width="100%" style="width:100%;background:#DFF6DD;border-collapse:collapse;margin-bottom:0;box-shadow:none;" role="presentation">
                    <tr>
                        <td valign="top" style="padding:6pt 8pt 6pt 8pt;border-bottom:none;">
                            <h4 align="center" style="margin:0 0 5pt 0;text-align:center;line-height:14pt;font-size:11pt;font-family:'Segoe UI Semibold',sans-serif;color:#107C10;font-weight:600;">Healthy</h4>
                            <table border="0" cellspacing="0" cellpadding="0" width="100%" style="width:100%;border-collapse:collapse;margin-bottom:0;background:transparent;box-shadow:none;" role="presentation">
                                <tr>
                                    <td width="50%" valign="top" style="width:50%;padding:2pt 0 2pt 0;text-align:right;border-bottom:none;">
                                        <span style="font-size:18pt;font-family:'Segoe UI',sans-serif;color:#107C10;font-weight:bold;">$($synchronizationJobsDetailsArray.Count - $unhealthyJobs.Count)</span>
                                    </td>
                                    <td width="50%" valign="middle" style="width:50%;padding:2pt 0 2pt 6pt;font-size:9pt;font-family:'Segoe UI',sans-serif;color:#107C10;border-bottom:none;vertical-align:middle;">
                                        apps healthy
                                    </td>
                                </tr>
                            </table>
                        </td>
                    </tr>
                </table>
            </td>
        </tr>
    </table>

"@

        if ($unhealthyJobs.Count -gt 0) {
            $emailBody += @'
    <h2>SCIM Provisioning Jobs Requiring Attention</h2>
    <table>
        <tr>
            <th>Application</th>
            <th>Status</th>
            <th>Quarantined</th>
            <th>Successive Failures</th>
            <th>Escrowed (last run)</th>
            <th>Last Successful Sync</th>
            <th>Scheduling State</th>
        </tr>
'@
            $unhealthyJobs = $unhealthyJobs | Sort-Object Quarantined -Descending

            foreach ($job in $unhealthyJobs) {
                $rowClass = if ($job.Quarantined) { 'critical' } elseif ($job.CountSuccessiveCompleteFailures -gt 0) { 'warning' } else { 'caution' }
                $appLink = "<strong style=`"color:#11100f;font-size:12px;line-height:16px;`">$($job.DisplayName)</strong> <a href=`"$($job.EntraUrl)`" style=`"text-decoration:none;font-size:14px;line-height:16px;`" title=`"Open in Entra`">&#x1F517;</a>"
                $quarantinedDisplay = if ($job.Quarantined) { '<strong>Yes</strong>' } else { 'No' }
                $escrowedCount = $job.LastExecutionCountEscrowed
                $escrowedDisplay = if ($escrowedCount -gt 0) { "<strong style=`"color:#A80000;`">$escrowedCount</strong>" } else { "$escrowedCount" }
                $emailBody += "<tr class=`"$rowClass`"><td>$appLink</td><td>$($job.StatusCode)</td><td>$quarantinedDisplay</td><td>$($job.CountSuccessiveCompleteFailures)</td><td>$escrowedDisplay</td><td>$($job.LastSuccessfulExecutionDate)</td><td>$($job.SchedulingState)</td></tr>"
            }

            $emailBody += '    </table>'

            if ($IncludeFailedObjects) {
                $jobsWithFailedObjects = $unhealthyJobs | Where-Object { $_.FailedObjects -and $_.FailedObjects.Count -gt 0 }
                if ($jobsWithFailedObjects.Count -gt 0) {
                    $emailBody += '    <h2>Failed Objects Detail (Last 30 Days)</h2>'
                    foreach ($failedJob in $jobsWithFailedObjects) {
                        $emailBody += "    <h3 style=`"font-size:14px;margin:16px 0 6px 0;color:#323130;`">$($failedJob.DisplayName) <span style=`"color:#A80000;`">($($failedJob.FailedObjects.Count) failed objects)</span></h3>"

                        # Stats grouped by FailedStep + ErrorCode
                        $statsGroups = $failedJob.FailedObjects | Group-Object FailedStep, ErrorCode | Sort-Object Count -Descending
                        $emailBody += @'
    <table>
        <tr>
            <th>Failed Step</th>
            <th>Error Code</th>
            <th>Count</th>
        </tr>
'@
                        foreach ($grp in $statsGroups) {
                            $parts = $grp.Name -split ', ', 2
                            $emailBody += "<tr class=`"warning`"><td>$($parts[0])</td><td>$($parts[1])</td><td><strong>$($grp.Count)</strong></td></tr>"
                        }
                        $emailBody += '    </table>'

                        # Detail table for each object
                        $emailBody += "    <p style=`"font-size:12px;margin:12px 0 4px 0;color:#605e5c;`"><em>Object detail:</em></p>"
                        $emailBody += @'
    <table>
        <tr>
            <th>Activity Date</th>
            <th>Source Name</th>
            <th>Source ID</th>
            <th>Target Name</th>
            <th>Failed Step</th>
            <th>Step Type</th>
            <th>Step Description</th>
            <th>Step Details</th>
            <th>Error Code</th>
            <th>Reason</th>
        </tr>
'@
                        foreach ($obj in $failedJob.FailedObjects) {
                            $emailBody += "<tr class=`"critical`"><td>$($obj.ActivityDateTime)</td><td>$($obj.SourceDisplayName)</td><td>$($obj.SourceId)</td><td>$($obj.TargetDisplayName)</td><td>$($obj.FailedStep)</td><td>$($obj.FailedStepType)</td><td>$($obj.FailedStepDescription)</td><td>$($obj.FailedStepDetails)</td><td>$($obj.ErrorCode)</td><td>$($obj.Reason)</td></tr>"
                        }
                        $emailBody += '    </table>'
                    }
                }
            }
        }
        else {
            $emailBody += "    <p style=`"color:#107c10;font-weight:600;`">All SCIM provisioning jobs are healthy.</p>"
        }

        # Always list the healthy jobs too, so the recipient can verify which applications are covered
        if ($healthyJobs.Count -gt 0) {
            $emailBody += @'
    <h2>Healthy SCIM Provisioning Jobs</h2>
    <table>
        <tr>
            <th>Application</th>
            <th>Status</th>
            <th>Escrowed (last run)</th>
            <th>Last Successful Sync</th>
            <th>Scheduling</th>
            <th>Scheduling State</th>
        </tr>
'@
            foreach ($job in ($healthyJobs | Sort-Object DisplayName)) {
                $appLink = "<strong style=`"color:#11100f;font-size:12px;line-height:16px;`">$($job.DisplayName)</strong> <a href=`"$($job.EntraUrl)`" style=`"text-decoration:none;font-size:14px;line-height:16px;`" title=`"Open in Entra`">&#x1F517;</a>"
                $emailBody += "<tr><td>$appLink</td><td>$($job.StatusCode)</td><td>$($job.LastExecutionCountEscrowed)</td><td>$($job.LastSuccessfulExecutionDate)</td><td>$($job.Scheduling)</td><td>$($job.SchedulingState)</td></tr>"
            }
            $emailBody += '    </table>'
        }

        $emailBody += @"

    <div class="footer">
        $(if ($unhealthyJobs.Count -gt 0) { '<p class="action-required">Action Required:</p><p>Please review these SCIM provisioning jobs to avoid user provisioning disruptions.</p>' } else { '<p>No action required. All provisioning jobs are running as expected.</p>' })
        <hr style="border: none; border-top: 1px solid #d2d0ce; margin: 15px 0;">
        <p>Generated by <a href="https://ps365.clidsys.com" style="color:#00353f;font-weight:600;">PS365</a> - built and maintained by <a href="https://clidsys.com" style="color:#b35a10;font-weight:600;">Clidsys</a></p>
        <p><em>Generated on $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') by Get-MgApplicationSCIM$ps365VersionDisplay - execution time: $executionTimeDisplay</em></p>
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
            Write-Host -ForegroundColor Green "SCIM health notification email sent successfully to $($NotificationRecipient -join ', ')"
        }
        catch {
            Write-Warning "Failed to send notification email: $($_.Exception.Message)"
        }
    }

    if ($ExportToExcel.IsPresent) {
        $now = Get-Date -Format 'yyyy-MM-dd_HHmmss'
        $excelFilePath = "$(if ($ExportPath) { $ExportPath } else { $env:userprofile })\$now-MgApplicationSCIM-SynchronizationJobsInfo.xlsx"
        Write-Host -ForegroundColor Cyan 'Exporting SCIM synchronization jobs to Excel...'
        $synchronizationJobsDetailsArray | Export-Excel -Path $excelFilePath -AutoSize -AutoFilter -WorksheetName 'Entra-ApplicationSCIM' -TableStyle Light9
        # Private helper: absent when the script is deployed standalone as an Azure Automation runbook
        if (Get-Command -Name Add-PS365ExcelAboutSheet -ErrorAction SilentlyContinue) { Add-PS365ExcelAboutSheet -Path $excelFilePath }
        Write-Host -ForegroundColor Green 'Excel report exported to:'
        Write-Host -ForegroundColor White "  $excelFilePath"
    }
    elseif (-not $RunFromAzureAutomation.IsPresent) {
        return $synchronizationJobsDetailsArray
    }
}
