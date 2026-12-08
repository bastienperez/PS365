<#
    .SYNOPSIS
        Track the Multi-Geo OneDrive moves: summary by state and detail of the unfinished ones.

    .DESCRIPTION
        Companion of Move-SPOneDriveToPreferredDataLocation: once the moves are queued, they run on Microsoft's
        side (hours to days per site) and this function tracks them through Get-SPOUserAndContentMoveState.

        It prints a summary by state (Scheduled, InProgress, Success, Failed...) and returns one object per move.
        With -Watch, it refreshes the summary at a regular interval until every move reaches a terminal state
        (Success, Failed or Stopped), or until Ctrl+C: stopping the watch never stops the moves themselves.

    .PARAMETER AdminUrl
        SharePoint admin center (https://<tenant>-admin.sharepoint.com, a satellite one works too). Optional when an
        SPO connection is open: its admin center is used.
        Get-SPOUserAndContentMoveState only returns the moves into or out of the geo the session is connected to,
        so the function finds the geo locations of the tenant (Get-SPOGeoMoveCrossCompatibilityStatus, admin
        centers https://<tenant><geo>-admin.sharepoint.com checked by DNS, without connecting), reads each geo
        admin center and merges the moves, each move once. With -Watch, only the geos with a running move are
        read again.
        Several URLs: exactly these admin centers are read, without discovery.
        Interactive sign-in: one per geo other than the connected one at each read (Connect-SPOService keeps one
        connection at a time). ClientId, TenantId and CertificateThumbprint connect app-only, without prompts.

    .PARAMETER Identity
        Array of user principal names: restrict the tracking to these users.

    .PARAMETER Watch
        Refresh the summary at a regular interval until every tracked move reaches a terminal state.
        The final snapshot is returned (or exported) when the watch ends.

    .PARAMETER RefreshSeconds
        Refresh interval of the -Watch mode, from 30 to 3600 seconds, default 30.
        Raise it (300+) for long-running batches: the moves progress slowly and hammering the API brings nothing.

    .PARAMETER ExportToExcel
        Export the move list to an Excel workbook in the user profile folder.

    .PARAMETER ClientId
        Application (client) id for an app-only connection with a certificate (with TenantId and
        CertificateThumbprint). Connect-SPOService keeps one connection at a time, so reading several geos
        interactively asks to sign in once per geo at each read: the app-only connection avoids it.

    .PARAMETER TenantId
        Tenant id for the app-only connection.

    .PARAMETER CertificateThumbprint
        Thumbprint of the certificate of the app, in the current user's store, for the app-only connection.


    .EXAMPLE
        Get-SPOneDriveMoveStatus -AdminUrl 'https://contoso-admin.sharepoint.com'

        Summary by state and one object per move, for every geo location of the tenant. AdminCenter gives the
        admin center of the source geo of each move.

    .EXAMPLE
        Get-SPOneDriveMoveStatus -Watch

        Refreshes the summary every 30 seconds until every move is finished.

    .EXAMPLE
        Get-SPOneDriveMoveStatus -Watch -RefreshSeconds 300

        Same, refreshing every 5 minutes, better suited to long-running batches.

    .EXAMPLE
        Get-SPOneDriveMoveStatus -AdminUrl 'https://contoso-admin.sharepoint.com', 'https://contosoeur-admin.sharepoint.com', 'https://contosoaus-admin.sharepoint.com' -Watch

        Reads exactly these three admin centers, without discovery.

    .EXAMPLE
        Get-SPOneDriveMoveStatus -Identity 'alice@contoso.com', 'bob@contoso.com'

        Tracks only these two users.

    .LINK
    https://ps365.clidsys.com/docs/commands/Get-SPOneDriveMoveStatus

    .NOTES
    .CHANGELOG

    [1.1.0] - 2026-12-08
    # Changed
    - Moved from PS365.Clidsys to PS365 (PowerShell 7). Excel export with the PS365 About sheet

    [1.0.0] - 2026-08-14
    # Added
    - Initial version: summary by state, detail objects, -Watch mode with configurable refresh until every move
      reaches a terminal state

    [1.1.0] - 2026-12-08
    # Added
    - Every geo is read by default from the primary admin center: the satellite admin centers are found and read
      too, the moves merged (a move out of a satellite is no longer missed)
    - AdminCenter column: the admin center of the source geo of each move
    - ClientId, TenantId and CertificateThumbprint for an app-only connection: no sign-in prompt per geo
    - Interactive sign-in in the default browser by default (Connect-SPOService -UseSystemBrowser): FIDO2 keys work
    - AdminUrl also takes an explicit list of admin centers, read without discovery
    # Changed
    - AdminUrl is always used, even when a connection to another geo is already open
    - Without AdminUrl, the admin center of the open connection is the starting point of the discovery
#>
function Get-SPOneDriveMoveStatus {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory = $false)]
        [string[]]$AdminUrl,

        [Parameter(Mandatory = $false)]
        [string[]]$Identity,

        [Parameter(Mandatory = $false)]
        [switch]$Watch,

        [Parameter(Mandatory = $false)]
        [ValidateRange(30, 3600)]
        [int]$RefreshSeconds = 30,

        [Parameter(Mandatory = $false)]
        [switch]$ExportToExcel,

        [Parameter(Mandatory = $false)]
        [string]$ClientId,

        [Parameter(Mandatory = $false)]
        [string]$TenantId,

        [Parameter(Mandatory = $false)]
        [string]$CertificateThumbprint
    )

    # Recent versions of the SPO module support PowerShell 7 natively; older ones are Windows PowerShell only
    try {
        Import-Module Microsoft.Online.SharePoint.PowerShell -ErrorAction Stop -Verbose:$false
    }
    catch {
        if ($PSVersionTable.PSEdition -eq 'Core' -and $IsWindows) {
            try {
                Import-Module Microsoft.Online.SharePoint.PowerShell -UseWindowsPowerShell -ErrorAction Stop -Verbose:$false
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

    $AdminUrl = @($AdminUrl | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | ForEach-Object { $_.Trim().TrimEnd('/') } | Select-Object -Unique)

    # Get-SPOUserAndContentMoveState only sees the moves into or out of the geo it is connected to, so every
    # geo admin center is read. $geoAdminCenter maps a geo code to its admin center, $readUrls is what is read.
    # $connection tracks the admin center the session is on (a failed Connect-SPOService may drop it)
    $geoAdminCenter = @{}
    $primaryUrl = $null
    [System.Collections.Generic.List[string]]$readUrls = @()
    $connection = @{ Url = $null }

    if ($AdminUrl.Count -gt 1) {
        # Explicit list, one admin center per geo: no discovery
        foreach ($url in $AdminUrl) {
            $readUrls.Add($url)
        }
    }
    else {
        $geoInfo = Resolve-SPOGeoAdminCenter -AdminUrl ($AdminUrl | Select-Object -First 1) -ConnectParams $connectParams
        if (-not $geoInfo) {
            return
        }
        $geoAdminCenter = $geoInfo.GeoAdminCenter
        $primaryUrl = $geoInfo.PrimaryUrl
        foreach ($url in $geoInfo.ReadUrls) {
            $readUrls.Add($url)
        }
        $connection.Url = $geoInfo.ConnectedUrl
    }

    # ReadyToTrigger (PDL changed, move not started by an admin) does not move on its own: -Watch does not wait for it
    $terminalStates = @('Success', 'Failed', 'Stopped')

    # One snapshot of the moves of every geo read, one entry per move, filtered on Identity when given.
    # AdminCenter is the admin center of the source geo, where Microsoft says a OneDrive move is managed.
    # Urls: the admin centers to read (all of them by default). The one the session is on is read first, so an
    # interactive session signs in once per other geo only
    function GetMovesSnapshot {
        param ([string[]]$Urls = @($readUrls))

        [System.Collections.Generic.List[PSObject]]$moves = @()
        $seenMoves = @{}

        $urlsToRead = @($Urls | Sort-Object { $_ -ne $connection.Url })
        if ($urlsToRead.Count -eq 0) {
            $urlsToRead = @($null)
        }

        foreach ($url in $urlsToRead) {
            if ($url -and $connection.Url -ne $url) {
                $connection.Url = $null
                Connect-SPOService -Url $url @connectParams -ErrorAction Stop
                $connection.Url = $url
            }
            foreach ($geoMove in @(Get-SPOUserAndContentMoveState -MoveState All -ErrorAction Stop)) {
                $moveKey = '{0}|{1}|{2}' -f $geoMove.UserPrincipalName, $geoMove.SourceDataLocation, $geoMove.DestinationDataLocation
                if ($seenMoves.ContainsKey($moveKey)) { continue }
                $seenMoves[$moveKey] = $true

                $sourceGeo = "$($geoMove.SourceDataLocation)"
                if ($geoAdminCenter.ContainsKey($sourceGeo)) {
                    $adminCenter = $geoAdminCenter[$sourceGeo]
                }
                elseif ($primaryUrl -and $geoAdminCenter.Count -gt 0) {
                    # Source geo without a suffixed admin center: the primary one
                    $adminCenter = $primaryUrl
                }
                elseif ($url) {
                    $adminCenter = $url
                }
                else {
                    $adminCenter = '(open connection)'
                }

                $moves.Add([PSCustomObject]@{
                        UserPrincipalName       = "$($geoMove.UserPrincipalName)"
                        SourceDataLocation      = $sourceGeo
                        DestinationDataLocation = "$($geoMove.DestinationDataLocation)"
                        MoveState               = "$($geoMove.MoveState)"
                        AdminCenter             = $adminCenter
                    })
            }
        }

        if ($Identity) {
            $moves = [System.Collections.Generic.List[PSObject]]@($moves | Where-Object { $_.UserPrincipalName -in $Identity })
        }

        return , $moves
    }

    function ShowSummary {
        param ($Snapshot)

        $stateGroups = $Snapshot | Group-Object MoveState | Sort-Object Name

        foreach ($stateGroup in $stateGroups) {
            if ($stateGroup.Name -eq 'Success') {
                Write-Host -ForegroundColor Green ("  {0,-15} {1}" -f $stateGroup.Name, $stateGroup.Count)
            }
            elseif ($stateGroup.Name -in @('Failed', 'Stopped')) {
                Write-Host -ForegroundColor Yellow ("  {0,-15} {1}" -f $stateGroup.Name, $stateGroup.Count)
            }
            else {
                Write-Host -ForegroundColor Cyan ("  {0,-15} {1}" -f $stateGroup.Name, $stateGroup.Count)
            }
        }
    }

    try {
        $movesSnapshot = GetMovesSnapshot
    }
    catch {
        Write-Warning "Unable to get the moves. $($_.Exception.Message)"
        return
    }

    if ($movesSnapshot.Count -eq 0) {
        Write-Host -ForegroundColor Green 'No OneDrive move found'
        return
    }

    $timestamp = Get-Date -Format 'HH:mm:ss'
    Write-Host -ForegroundColor Cyan "[$timestamp] $($movesSnapshot.Count) move(s):"
    ShowSummary -Snapshot $movesSnapshot

    if ($Watch.IsPresent) {
        $activeMoves = @($movesSnapshot | Where-Object { $_.MoveState -notin $terminalStates -and $_.MoveState -ne 'ReadyToTrigger' })

        while ($activeMoves.Count -gt 0) {
            Write-Host -ForegroundColor Cyan "$($activeMoves.Count) move(s) still running, next refresh in $RefreshSeconds second(s) (Ctrl+C stops the watch, never the moves)"
            Start-Sleep -Seconds $RefreshSeconds

            # Only the geos with a running move are read again (one sign-in per geo in an interactive session),
            # the finished moves of the other geos are kept from the previous read
            $activeAdminCenters = @($activeMoves | ForEach-Object { $_.AdminCenter } | Where-Object { $_ -match '^https://' } | Select-Object -Unique)
            if ($activeAdminCenters.Count -eq 0) {
                $activeAdminCenters = @($readUrls)
            }

            try {
                $refreshedMoves = GetMovesSnapshot -Urls $activeAdminCenters
            }
            catch {
                Write-Warning "Unable to refresh the moves. $($_.Exception.Message)"
                continue
            }

            $refreshedKeys = @{}
            foreach ($refreshedMove in $refreshedMoves) {
                $refreshedKeys['{0}|{1}|{2}' -f $refreshedMove.UserPrincipalName, $refreshedMove.SourceDataLocation, $refreshedMove.DestinationDataLocation] = $true
            }
            foreach ($previousMove in $movesSnapshot) {
                $previousKey = '{0}|{1}|{2}' -f $previousMove.UserPrincipalName, $previousMove.SourceDataLocation, $previousMove.DestinationDataLocation
                if (-not $refreshedKeys.ContainsKey($previousKey) -and $previousMove.AdminCenter -notin $activeAdminCenters) {
                    $refreshedMoves.Add($previousMove)
                }
            }
            $movesSnapshot = $refreshedMoves

            $timestamp = Get-Date -Format 'HH:mm:ss'
            Write-Host -ForegroundColor Cyan "[$timestamp] $($movesSnapshot.Count) move(s):"
            ShowSummary -Snapshot $movesSnapshot

            $activeMoves = @($movesSnapshot | Where-Object { $_.MoveState -notin $terminalStates -and $_.MoveState -ne 'ReadyToTrigger' })
        }

        Write-Host -ForegroundColor Green 'Every move reached a terminal state'

        $failedMoves = @($movesSnapshot | Where-Object { $_.MoveState -in @('Failed', 'Stopped') })
        foreach ($failedMove in $failedMoves) {
            Write-Host -ForegroundColor Yellow "  $($failedMove.UserPrincipalName) : $($failedMove.MoveState)"
        }
    }

    if ($ExportToExcel.IsPresent) {
        $now = Get-Date -Format 'yyyy-MM-dd_HHmmss'
        $excelFilePath = "$($env:userprofile)\$now-SPOneDriveMoveStatus_Report.xlsx"
        Write-Host -ForegroundColor Cyan 'Exporting the move list to Excel...'
        $movesSnapshot | Export-Excel -Path $excelFilePath -AutoSize -AutoFilter -WorksheetName 'OneDrive-Moves' -TableStyle Light9
        Add-PS365ExcelAboutSheet -Path $excelFilePath
        Write-Host -ForegroundColor Green 'Excel report exported to:'
        Write-Host -ForegroundColor White "  $excelFilePath"
        return
    }

    return $movesSnapshot
}
