<#
    .SYNOPSIS
        Move Multi-Geo OneDrive sites to the preferred data location (PDL) of their owner, SharePoint-only.

    .DESCRIPTION
        In a Microsoft 365 Multi-Geo tenant, changing a user's preferredDataLocation (PDL) in Entra ID makes
        SharePoint queue a pending OneDrive move in state 'ReadyToTrigger', with the destination already computed
        from the PDL. This function works exclusively with that queue, through the SharePoint Online module only,
        no Microsoft Graph call:

        1. Optional Multi-Geo compatibility check (Get-SPOGeoMoveCrossCompatibilityStatus), warning only
        2. Get-SPOUserAndContentMoveState lists the moves in state 'ReadyToTrigger' (PDL changed, move not started)
           and 'Failed' (previous attempt to retry)
        3. Each candidate is validated with Start-SPOUserAndContentMove -ValidationOnly: VALIDATION ONLY is the
           default mode, nothing is moved without the -StartMove switch
        4. With -StartMove, the moves whose validation succeeded are queued (optional begin/end window),
           and -Wait polls until every started move reaches Success or Failed

        Prerequisites: Multi-Geo licence with satellite locations configured, PDL already set on the users in
        Entra ID (this function does not set it; without a PDL change there is nothing in the queue),
        Microsoft.Online.SharePoint.PowerShell module and a SharePoint Administrator role.
        Recent versions of the module support PowerShell 7; with an older one on PS7/Windows, the function
        falls back to the Windows PowerShell compatibility layer (Import-Module -UseWindowsPowerShell).

    .PARAMETER AdminUrl
        SharePoint admin center (https://<tenant>-admin.sharepoint.com, a satellite one works too). Optional when
        an SPO connection is open: its admin center is used.
        The pending moves queue of a OneDrive is only visible from its geo, so the function finds the geo
        locations of the tenant, reads the queue of every geo admin center (https://<tenant><geo>-admin.sharepoint.com)
        and validates and starts each move from the admin center of its source geo (AdminCenter column).

    .PARAMETER Identity
        Array of user principal names: restrict the processing to these users. Without it, every pending move
        in the queue is processed.

    .PARAMETER SourceDataLocation
        Array of geo codes (EUR, NAM, APC...): restrict the processing to the moves LEAVING these locations
        (where the OneDrive currently lives). Combines with Identity and DestinationDataLocation.
        Useful to drain one geography at a time.

    .PARAMETER DestinationDataLocation
        Array of geo codes (EUR, NAM, APC...): restrict the processing to the moves GOING TO these locations
        (the PDL of the users, as computed by SharePoint). Combines with Identity and SourceDataLocation.
        Useful to run the migration in waves per target geography.

    .PARAMETER StartMove
        Actually queue the moves whose validation succeeded.
        Without this switch, the function only validates and reports (dry run).

    .PARAMETER PreferredMoveBeginDate
        Earliest date Microsoft should begin the moves. Must be within 30 days. Only used with -StartMove.

    .PARAMETER PreferredMoveEndDate
        Latest date Microsoft should complete the moves. Must be after PreferredMoveBeginDate. Only used with -StartMove.

    .PARAMETER Wait
        With -StartMove, poll Get-SPOUserAndContentMoveState every 30 seconds until every started move reaches
        Success or Failed. Moves can take hours: without this switch the function returns immediately after queuing.

    .PARAMETER ThrottleLimit
        Number of moves validated (and queued with -StartMove) in parallel, from 1 (sequential) to 20, default 5.
        Parallelism requires PowerShell 7 with the SPO module natively imported: on Windows PowerShell 5.1 or through
        the compatibility layer, the processing automatically falls back to sequential.
        Keep it moderate: too many concurrent calls trigger SharePoint Online throttling (429).

    .PARAMETER ExportToExcel
        Export the per-user report to an Excel workbook in the user profile folder.

    .PARAMETER ClientId
        Application (client) id for an app-only connection with a certificate (with TenantId and
        CertificateThumbprint). Connect-SPOService keeps one connection at a time, so working on several geos
        interactively asks to sign in once per geo: the app-only connection avoids it.

    .PARAMETER TenantId
        Tenant id for the app-only connection.

    .PARAMETER CertificateThumbprint
        Thumbprint of the certificate of the app, in the current user's store, for the app-only connection.


    .EXAMPLE
        Move-SPOneDriveToPreferredDataLocation -AdminUrl 'https://contoso-admin.sharepoint.com'

        Validation only: lists the pending OneDrive moves (users whose PDL changed) and whether each can be
        triggered. Nothing is moved.

    .EXAMPLE
        Move-SPOneDriveToPreferredDataLocation -AdminUrl 'https://contoso-admin.sharepoint.com' -StartMove

        Queues every pending move whose validation succeeded.

    .EXAMPLE
        Move-SPOneDriveToPreferredDataLocation -Identity 'alice@contoso.com' -StartMove -PreferredMoveBeginDate (Get-Date).AddDays(2) -Wait

        Queues the move for one user, asking Microsoft to begin no earlier than in two days, and polls until completion.

    .EXAMPLE
        Move-SPOneDriveToPreferredDataLocation -DestinationDataLocation 'APC' -StartMove

        Wave per target geography: queues only the pending moves going to APC (users whose PDL is APC).

    .EXAMPLE
        Move-SPOneDriveToPreferredDataLocation -SourceDataLocation 'EUR' -DestinationDataLocation 'NAM'

        Validation only, restricted to the moves leaving EUR for NAM.

    .LINK
    https://ps365.clidsys.com/docs/commands/Move-SPOneDriveToPreferredDataLocation

    .NOTES
    Once the moves are queued, track them with the companion function Get-SPOneDriveMoveStatus (summary by state,
    -Watch mode refreshing until completion), or with the native Get-SPOUserAndContentMoveState -MoveState All.

    .CHANGELOG

    [1.3.0] - 2026-12-08
    # Changed
    - Moved from PS365.Clidsys to PS365 (PowerShell 7). Excel export with the PS365 About sheet

    [1.2.0] - 2026-12-08
    # Added
    - Every geo by default: the pending moves queue of each geo admin center is read (a user whose OneDrive is in
      a satellite was missed when connected to the primary), and each move is validated, started and tracked
      from the admin center of its source geo, as Microsoft documents. AdminCenter column in the report
    # Changed
    - AdminUrl is always used, even when a connection to another geo is already open. Without it, the admin
      center of the open connection is the starting point
    - Interactive sign-in in the default browser by default (Connect-SPOService -UseSystemBrowser): FIDO2 keys
      work. ClientId, TenantId and CertificateThumbprint connect app-only, without prompts

    [1.1.1] - 2026-09-02
    # Fixed
    - With -StartMove -Wait and zero move actually queued (every validation failed), the function reported a
      phantom '1 move(s) queued' and polled Get-SPOUserAndContentMoveState with an empty UserPrincipalName:
      expanding .UserPrincipalName on an empty selection yields @($null), turned into one empty entry by the
      List[string] cast. The list is now built with a loop. MoveQueued is also forced to a real boolean
      (it was an empty string when nothing was queued)

    [1.1.0] - 2026-09-02
    # Added
    - Parameters `SourceDataLocation` and `DestinationDataLocation` (arrays of geo codes) to restrict the
      processing to the moves leaving and/or going to given geographies, combinable with `Identity`.
      Filtering is applied on the queue before any validation, so the untouched moves stay pending

    [1.0.0] - 2026-08-14
    # Added
    - Initial version, SharePoint-only (no Microsoft Graph): the pending moves queue created by SharePoint when a
      user's PDL changes (Get-SPOUserAndContentMoveState, states ReadyToTrigger and Failed) is the source, so the
      destination is always the PDL as computed by the service. Validation-only by default
      (Start-SPOUserAndContentMove -ValidationOnly), -StartMove to queue, -Wait to poll until completion.
      Inspired by https://github.com/AlyaKoni/ALYADO-ADM-Public (Move-UserContentToMultiGeoLocation.ps1)
#>
function Move-SPOneDriveToPreferredDataLocation {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory = $false)]
        [string]$AdminUrl,

        [Parameter(Mandatory = $false)]
        [string[]]$Identity,

        [Parameter(Mandatory = $false)]
        [string[]]$SourceDataLocation,

        [Parameter(Mandatory = $false)]
        [string[]]$DestinationDataLocation,

        [Parameter(Mandatory = $false)]
        [switch]$StartMove,

        [Parameter(Mandatory = $false)]
        [datetime]$PreferredMoveBeginDate,

        [Parameter(Mandatory = $false)]
        [datetime]$PreferredMoveEndDate,

        [Parameter(Mandatory = $false)]
        [switch]$Wait,

        [Parameter(Mandatory = $false)]
        [ValidateRange(1, 20)]
        [int]$ThrottleLimit = 5,

        [Parameter(Mandatory = $false)]
        [switch]$ExportToExcel,

        [Parameter(Mandatory = $false)]
        [string]$ClientId,

        [Parameter(Mandatory = $false)]
        [string]$TenantId,

        [Parameter(Mandatory = $false)]
        [string]$CertificateThumbprint
    )

    if ($PreferredMoveBeginDate -and $PreferredMoveEndDate -and $PreferredMoveEndDate -le $PreferredMoveBeginDate) {
        Write-Warning 'PreferredMoveEndDate must be after PreferredMoveBeginDate'
        return
    }

    # SPO module: recent versions support PowerShell 7 natively; older ones are Windows PowerShell only,
    # so on PS7/Windows we fall back to the compatibility layer
    $spoCompatibilityLayer = $false

    try {
        Import-Module Microsoft.Online.SharePoint.PowerShell -ErrorAction Stop -Verbose:$false
    }
    catch {
        if ($PSVersionTable.PSEdition -eq 'Core' -and $IsWindows) {
            Write-Host -ForegroundColor Yellow 'Native import failed on PowerShell 7, loading Microsoft.Online.SharePoint.PowerShell through the Windows PowerShell compatibility layer'

            try {
                Import-Module Microsoft.Online.SharePoint.PowerShell -UseWindowsPowerShell -ErrorAction Stop -Verbose:$false
                $spoCompatibilityLayer = $true
            }
            catch {
                Write-Warning "The Microsoft.Online.SharePoint.PowerShell module is required. Update it (recent versions support PowerShell 7). $($_.Exception.Message)"
                return
            }
        }
        else {
            Write-Warning "The Microsoft.Online.SharePoint.PowerShell module is required. Install-Module Microsoft.Online.SharePoint.PowerShell. $($_.Exception.Message)"
            return
        }
    }

    # Every geo admin center: the queue of a OneDrive is only visible from its geo, and Microsoft says to start
    # a OneDrive move from the admin center of the geo where the OneDrive currently is
    # App-only connection when the three values are given, interactive otherwise
    $connectParams = @{}
    if ($ClientId -and $TenantId -and $CertificateThumbprint) {
        $connectParams = @{
            ClientId              = $ClientId
            TenantId              = $TenantId
            CertificateThumbprint = $CertificateThumbprint
        }
    }
    elseif ($ClientId -or $TenantId -or $CertificateThumbprint) {
        Write-Warning 'App-only connection needs ClientId, TenantId and CertificateThumbprint together'
        return
    }
    else {
        # Interactive sign-in in the default browser (MSAL) rather than the embedded window: it accepts a FIDO2
        # security key. The browser opens once per geo the session is not connected to yet
        $connectParams = @{ UseSystemBrowser = $true }
    }

    $geoInfo = Resolve-SPOGeoAdminCenter -AdminUrl $AdminUrl -ConnectParams $connectParams
    if (-not $geoInfo) {
        return
    }
    $geoAdminCenter = $geoInfo.GeoAdminCenter
    $connection = @{ Url = $geoInfo.ConnectedUrl }

    # Connects to an admin center unless the session is already on it
    function ConnectGeoAdminCenter {
        param ([string]$Url)

        if (-not $Url -or $connection.Url -eq $Url) {
            return
        }
        $connection.Url = $null
        Connect-SPOService -Url $Url @connectParams -ErrorAction Stop
        $connection.Url = $Url
    }

    # Geo compatibility: incompatible pairs would fail their move anyway, surface them upfront (warning only)
    try {
        $incompatibleGeoPairs = @(Get-SPOGeoMoveCrossCompatibilityStatus -ErrorAction Stop | Where-Object { "$($_.CompatibilityStatus)" -notmatch 'Compatible' })

        foreach ($incompatibleGeoPair in $incompatibleGeoPairs) {
            Write-Warning "Geo pair not compatible for moves: $($incompatibleGeoPair.SourceDataLocation) -> $($incompatibleGeoPair.DestinationDataLocation) ($($incompatibleGeoPair.CompatibilityStatus))"
        }
    }
    catch {
        Write-Verbose "Unable to get the geo compatibility status. $($_.Exception.Message)"
    }

    # The queue is the source of truth: SharePoint creates a 'ReadyToTrigger' entry when a user's PDL changes,
    # destination already computed from the PDL. 'Failed' entries are kept to allow a retry
    Write-Host -ForegroundColor Cyan 'Getting the pending OneDrive moves queue (Get-SPOUserAndContentMoveState)'

    # One entry per user: a pending move is listed by its source and its destination geo.
    # AdminCenter is the admin center of the source geo, where the move is validated and started
    [System.Collections.Generic.List[PSCustomObject]]$pendingMoveList = @()
    $seenUsers = @{}
    # The geo the session is on first: an interactive session signs in once per other geo only
    $urlsToRead = @($geoInfo.ReadUrls | Sort-Object { $_ -ne $connection.Url })
    if ($urlsToRead.Count -eq 0) {
        $urlsToRead = @($null)
    }

    foreach ($url in $urlsToRead) {
        try {
            ConnectGeoAdminCenter -Url $url
            $geoQueue = @(Get-SPOUserAndContentMoveState -ErrorAction Stop | Where-Object { $_.MoveState -in @('ReadyToTrigger', 'Failed') })
        }
        catch {
            Write-Warning "Unable to get the moves queue ($url). $($_.Exception.Message)"
            return
        }

        foreach ($geoMove in $geoQueue) {
            $userPrincipalName = "$($geoMove.UserPrincipalName)"
            if ($seenUsers.ContainsKey($userPrincipalName)) {
                continue
            }
            $seenUsers[$userPrincipalName] = $true

            $sourceGeo = "$($geoMove.SourceDataLocation)"
            if ($geoAdminCenter.ContainsKey($sourceGeo)) {
                $adminCenter = $geoAdminCenter[$sourceGeo]
            }
            elseif ($geoInfo.PrimaryUrl -and $geoAdminCenter.Count -gt 0) {
                # Source geo without a suffixed admin center: the primary one
                $adminCenter = $geoInfo.PrimaryUrl
            }
            else {
                $adminCenter = $url
            }

            $pendingMoveList.Add([PSCustomObject]@{
                    UserPrincipalName       = $userPrincipalName
                    SourceDataLocation      = $sourceGeo
                    DestinationDataLocation = "$($geoMove.DestinationDataLocation)"
                    MoveState               = "$($geoMove.MoveState)"
                    AdminCenter             = $adminCenter
                })
        }
    }
    $pendingMoves = @($pendingMoveList)

    if ($Identity) {
        $pendingMoves = @($pendingMoves | Where-Object { $_.UserPrincipalName -in $Identity })

        foreach ($userPrincipalName in $Identity) {
            if ($pendingMoves.UserPrincipalName -notcontains $userPrincipalName) {
                Write-Warning "$userPrincipalName has no pending move: either the OneDrive is already in the PDL, or the PDL was never changed in Entra ID"
            }
        }
    }

    # Geo filters: the geo codes come from the queue itself (computed by SharePoint from the PDL)
    if ($SourceDataLocation) {
        $pendingMoves = @($pendingMoves | Where-Object { "$($_.SourceDataLocation)" -in $SourceDataLocation })
        Write-Host -ForegroundColor Cyan "Filter on source location(s) $($SourceDataLocation -join ', '): $($pendingMoves.Count) move(s) kept"
    }

    if ($DestinationDataLocation) {
        $pendingMoves = @($pendingMoves | Where-Object { "$($_.DestinationDataLocation)" -in $DestinationDataLocation })
        Write-Host -ForegroundColor Cyan "Filter on destination location(s) $($DestinationDataLocation -join ', '): $($pendingMoves.Count) move(s) kept"
    }

    if ($pendingMoves.Count -eq 0) {
        if ($SourceDataLocation -or $DestinationDataLocation) {
            Write-Host -ForegroundColor Yellow 'No pending OneDrive move matches the geo filters: the other moves stay pending in the queue'
        }
        else {
            Write-Host -ForegroundColor Green 'No pending OneDrive move: every PDL change has been applied (or no PDL was changed)'
        }
        return
    }

    if ($StartMove.IsPresent) {
        Write-Host -ForegroundColor Cyan "Validating then queuing $($pendingMoves.Count) OneDrive move(s)"
    }
    else {
        Write-Host -ForegroundColor Cyan "VALIDATION ONLY: checking $($pendingMoves.Count) pending OneDrive move(s), nothing will be moved (use -StartMove to queue the moves)"
    }

    # Parallelism needs PS7 runspaces and the natively imported SPO module (the authenticated context is
    # process-wide, so each runspace only re-imports the module without reconnecting).
    # The compatibility layer (implicit remoting) and Windows PowerShell 5.1 stay sequential
    $canRunParallel = ($ThrottleLimit -gt 1) -and ($PSVersionTable.PSEdition -eq 'Core') -and (-not $spoCompatibilityLayer) -and ($pendingMoves.Count -gt 1)

    if ($ThrottleLimit -gt 1 -and -not $canRunParallel -and $pendingMoves.Count -gt 1) {
        Write-Host -ForegroundColor Yellow 'Parallel processing requires PowerShell 7 with the SPO module natively imported: falling back to sequential'
    }

    $moveReport = [System.Collections.Generic.List[PSObject]]::new()

    # Locals because $using: cannot dereference properties or automatic variables
    $parentVerbosePreference = $VerbosePreference
    $startMovePresent = $StartMove.IsPresent
    $pendingMovesCount = $pendingMoves.Count

    # Thread-safe completion counter so -Verbose keeps a [done/total] progress in parallel too.
    # A [ref] with Interlocked.Increment is NOT atomic through the PowerShell binder (it unwraps the value),
    # hence the explicit Monitor lock on a synchronized hashtable
    $parallelProgress = [hashtable]::Synchronized(@{ Completed = 0 })
    $moveIndex = 0

    # One batch per admin center: the session is connected to the source geo of the moves it validates and starts
    foreach ($geoBatch in ($pendingMoves | Group-Object AdminCenter | Sort-Object { $_.Name -ne $connection.Url })) {
        $groupMoves = @($geoBatch.Group)
        $batchAdminCenter = $geoBatch.Name

        if ($geoInfo.ReadUrls.Count -gt 1) {
            Write-Host -ForegroundColor Cyan "$($groupMoves.Count) move(s) from $batchAdminCenter"
        }

        try {
            ConnectGeoAdminCenter -Url $batchAdminCenter
        }
        catch {
            Write-Warning "Unable to connect to $batchAdminCenter, its $($groupMoves.Count) move(s) are skipped. $($_.Exception.Message)"
            continue
        }

        if ($canRunParallel -and $groupMoves.Count -gt 1) {
            Write-Host -ForegroundColor Cyan "Processing with $ThrottleLimit parallel runspaces"

            $parallelResults = $groupMoves | ForEach-Object -ThrottleLimit $ThrottleLimit -Parallel {
                # Write-Verbose and Write-Warning are broken inside -Parallel runspaces on several PS7 versions
                # (the runspace host has null stream colors: 'Cannot convert null to type System.ConsoleColor').
                # Progress goes through Write-Host with an explicit color instead, gated on the caller's -Verbose
                $isVerbose = "$($using:parentVerbosePreference)" -eq 'Continue'

                # Each runspace loads the module; the SPO authenticated context is shared process-wide
                Import-Module Microsoft.Online.SharePoint.PowerShell -ErrorAction SilentlyContinue -Verbose:$false

                $pendingMove = $_
                $userPrincipalName = "$($pendingMove.UserPrincipalName)"
                $moveDestinationDataLocation = "$($pendingMove.DestinationDataLocation)"

                if ($isVerbose) {
                    Write-Host -ForegroundColor DarkGray "VERBOSE: Validating $userPrincipalName -> $moveDestinationDataLocation (queue state: $($pendingMove.MoveState))"
                }

                $validationState = ''
                $moveState = ''
                $message = ''

                # Same core as the sequential branch below: validate first, queue only on success
                try {
                    $validationResult = Start-SPOUserAndContentMove -UserPrincipalName $userPrincipalName -DestinationDataLocation $moveDestinationDataLocation -ValidationOnly -ErrorAction Stop

                    if ($null -ne $validationResult.ValidationState) {
                        $validationState = "$($validationResult.ValidationState)"
                    }
                    else {
                        $validationState = "$validationResult"
                    }
                }
                catch {
                    $validationState = 'Error'
                    $message = $_.Exception.Message
                }

                $validationSucceeded = $validationState -eq 'Success'

                if (-not $validationSucceeded) {
                    Write-Host -ForegroundColor Yellow "  $userPrincipalName -> $moveDestinationDataLocation : $validationState $message"
                }

                if ($using:startMovePresent -and $validationSucceeded) {
                    if ($isVerbose) {
                        Write-Host -ForegroundColor DarkGray "VERBOSE: Queuing the move for $userPrincipalName"
                    }

                    try {
                        $moveParams = @{
                            UserPrincipalName       = $userPrincipalName
                            DestinationDataLocation = $moveDestinationDataLocation
                            ErrorAction             = 'Stop'
                        }

                        if ($using:PreferredMoveBeginDate) {
                            $moveParams.PreferredMoveBeginDate = $using:PreferredMoveBeginDate
                        }

                        if ($using:PreferredMoveEndDate) {
                            $moveParams.PreferredMoveEndDate = $using:PreferredMoveEndDate
                        }

                        $moveResult = Start-SPOUserAndContentMove @moveParams
                        $moveState = "$($moveResult.MoveState)"
                        Write-Host -ForegroundColor Green "  $userPrincipalName -> $moveDestinationDataLocation : move queued ($moveState)"
                    }
                    catch {
                        $moveState = 'Error'
                        $message = $_.Exception.Message
                        Write-Host -ForegroundColor Yellow "WARNING: Unable to queue the move for $userPrincipalName. $($_.Exception.Message)"
                    }
                }

                $parallelProgressLocal = $using:parallelProgress
                [System.Threading.Monitor]::Enter($parallelProgressLocal.SyncRoot)
                try {
                    $parallelProgressLocal.Completed++
                    $completedCount = $parallelProgressLocal.Completed
                }
                finally {
                    [System.Threading.Monitor]::Exit($parallelProgressLocal.SyncRoot)
                }

                if ($isVerbose) {
                    Write-Host -ForegroundColor DarkGray "VERBOSE: [$completedCount/$($using:pendingMovesCount)] done: $userPrincipalName ($validationState)"
                }

                [PSCustomObject]@{
                    UserPrincipalName       = $userPrincipalName
                    SourceDataLocation      = "$($pendingMove.SourceDataLocation)"
                    DestinationDataLocation = $moveDestinationDataLocation
                    QueueState              = "$($pendingMove.MoveState)"
                    ValidationState         = $validationState
                    MoveQueued              = [bool]($moveState -and $moveState -ne 'Error')
                    MoveState               = $moveState
                    AdminCenter             = "$($pendingMove.AdminCenter)"
                    Message                 = $message
                }
            }

            # Runspaces complete in arbitrary order, restore a stable one
            foreach ($parallelResult in ($parallelResults | Sort-Object UserPrincipalName)) {
                $moveReport.Add($parallelResult)
            }
        }
        else {
            foreach ($pendingMove in $groupMoves) {
                $userPrincipalName = "$($pendingMove.UserPrincipalName)"
                $moveDestinationDataLocation = "$($pendingMove.DestinationDataLocation)"

                $moveIndex++
                Write-Verbose "[$moveIndex/$($pendingMoves.Count)] Validating $userPrincipalName -> $moveDestinationDataLocation (queue state: $($pendingMove.MoveState))"

                $validationState = ''
                $moveState = ''
                $message = ''

                # Always validate first, even with -StartMove: only provably possible moves are queued
                try {
                    $validationResult = Start-SPOUserAndContentMove -UserPrincipalName $userPrincipalName -DestinationDataLocation $moveDestinationDataLocation -ValidationOnly -ErrorAction Stop

                    if ($null -ne $validationResult.ValidationState) {
                        $validationState = "$($validationResult.ValidationState)"
                    }
                    else {
                        $validationState = "$validationResult"
                    }
                }
                catch {
                    $validationState = 'Error'
                    $message = $_.Exception.Message
                }

                $validationSucceeded = $validationState -eq 'Success'

                if (-not $validationSucceeded) {
                    # Typical blockers: subsites, retention or hold on the site, licence issue on the destination geo
                    Write-Host -ForegroundColor Yellow "  $userPrincipalName -> $moveDestinationDataLocation : $validationState $message"
                }

                if ($StartMove.IsPresent -and $validationSucceeded) {
                    Write-Verbose "[$moveIndex/$($pendingMoves.Count)] Queuing the move for $userPrincipalName"

                    try {
                        $moveParams = @{
                            UserPrincipalName       = $userPrincipalName
                            DestinationDataLocation = $moveDestinationDataLocation
                            ErrorAction             = 'Stop'
                        }

                        if ($PreferredMoveBeginDate) {
                            $moveParams.PreferredMoveBeginDate = $PreferredMoveBeginDate
                        }

                        if ($PreferredMoveEndDate) {
                            $moveParams.PreferredMoveEndDate = $PreferredMoveEndDate
                        }

                        $moveResult = Start-SPOUserAndContentMove @moveParams
                        $moveState = "$($moveResult.MoveState)"
                        Write-Host -ForegroundColor Green "  $userPrincipalName -> $moveDestinationDataLocation : move queued ($moveState)"
                    }
                    catch {
                        $moveState = 'Error'
                        $message = $_.Exception.Message
                        Write-Warning "Unable to queue the move for $userPrincipalName. $($_.Exception.Message)"
                    }
                }

                $moveReport.Add([PSCustomObject]@{
                        UserPrincipalName       = $userPrincipalName
                        SourceDataLocation      = "$($pendingMove.SourceDataLocation)"
                        DestinationDataLocation = $moveDestinationDataLocation
                        QueueState              = "$($pendingMove.MoveState)"
                        ValidationState         = $validationState
                        MoveQueued              = [bool]($moveState -and $moveState -ne 'Error')
                        MoveState               = $moveState
                        AdminCenter             = "$($pendingMove.AdminCenter)"
                        Message                 = $message
                    })
            }
        }
    }

    $validCount = @($moveReport | Where-Object { $_.ValidationState -eq 'Success' }).Count
    # Built with a loop: expanding .UserPrincipalName on an empty selection yields @($null),
    # which a List[string] cast turns into one empty entry (phantom '1 move(s) queued')
    $startedUserPrincipalNames = [System.Collections.Generic.List[string]]::new()
    foreach ($reportRow in $moveReport) {
        if ($reportRow.MoveQueued) {
            $startedUserPrincipalNames.Add($reportRow.UserPrincipalName)
        }
    }

    Write-Host -ForegroundColor Cyan "$($pendingMoves.Count) pending move(s) evaluated: $validCount possible"

    if ($StartMove.IsPresent) {
        Write-Host -ForegroundColor Green "$($startedUserPrincipalNames.Count) move(s) queued"

        # Optional polling: moves are performed by Microsoft in the background and can take hours
        if ($Wait.IsPresent -and $startedUserPrincipalNames.Count -gt 0) {
            Write-Host -ForegroundColor Cyan 'Waiting for the queued moves to complete (poll every 30 seconds, Ctrl+C to stop waiting, the moves continue server-side)'

            [System.Collections.Generic.List[string]]$remainingUserPrincipalNames = @($startedUserPrincipalNames)

            while ($remainingUserPrincipalNames.Count -gt 0) {
                Start-Sleep -Seconds 30

                foreach ($userPrincipalName in @($remainingUserPrincipalNames | Sort-Object { ($moveReport | Where-Object UserPrincipalName -eq $_ | Select-Object -First 1).AdminCenter })) {
                    try {
                        # The move state is read from the source geo of the move
                        ConnectGeoAdminCenter -Url (($moveReport | Where-Object { $_.UserPrincipalName -eq $userPrincipalName } | Select-Object -First 1).AdminCenter)
                        $currentState = Get-SPOUserAndContentMoveState -UserPrincipalName $userPrincipalName -ErrorAction Stop
                        $currentMoveState = "$($currentState.MoveState | Select-Object -First 1)"
                        Write-Verbose "Move state for $userPrincipalName : $currentMoveState ($($remainingUserPrincipalNames.Count) move(s) still tracked)"
                    }
                    catch {
                        Write-Warning "Unable to get the move state for $userPrincipalName. $($_.Exception.Message)"
                        continue
                    }

                    if ($currentMoveState -in @('Success', 'Failed', 'Stopped')) {
                        $null = $remainingUserPrincipalNames.Remove($userPrincipalName)

                        $reportRow = $moveReport | Where-Object { $_.UserPrincipalName -eq $userPrincipalName }
                        if ($reportRow) {
                            $reportRow.MoveState = $currentMoveState
                        }

                        if ($currentMoveState -eq 'Success') {
                            Write-Host -ForegroundColor Green "  $userPrincipalName : move completed"
                        }
                        else {
                            Write-Host -ForegroundColor Yellow "  $userPrincipalName : move ended in state $currentMoveState"
                        }
                    }
                }

                if ($remainingUserPrincipalNames.Count -gt 0) {
                    Write-Host -ForegroundColor Cyan "  $($remainingUserPrincipalNames.Count) move(s) still running"
                }
            }
        }
        elseif ($startedUserPrincipalNames.Count -gt 0) {
            Write-Host -ForegroundColor Cyan 'Track the moves later with Get-SPOneDriveMoveStatus (-Watch to follow until completion)'
        }
    }
    else {
        Write-Host -ForegroundColor Cyan 'Validation only: nothing was moved. Re-run with -StartMove to queue the moves'
    }

    if ($ExportToExcel.IsPresent) {
        $now = Get-Date -Format 'yyyy-MM-dd_HHmmss'
        $excelFilePath = "$($env:userprofile)\$now-SPOneDrivePDLMove_Report.xlsx"
        Write-Host -ForegroundColor Cyan 'Exporting the report to Excel...'
        $moveReport | Export-Excel -Path $excelFilePath -AutoSize -AutoFilter -WorksheetName 'OneDrive-PDL-Moves' -TableStyle Light9
        Add-PS365ExcelAboutSheet -Path $excelFilePath
        Write-Host -ForegroundColor Green 'Excel report exported to:'
        Write-Host -ForegroundColor White "  $excelFilePath"
        return
    }

    return $moveReport
}
