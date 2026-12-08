function Resolve-SPOGeoAdminCenter {
    <#
    .SYNOPSIS
        Find the SharePoint admin center of every geo location of a Multi-Geo tenant.

    .DESCRIPTION
        Get-SPOUserAndContentMoveState and Start-SPOUserAndContentMove only see the OneDrive moves into or out of
        the geo the session is connected to, so the OneDrive move functions read every geo admin center.

        Starting point: AdminUrl when given (connected to), otherwise the admin center of the open SPO connection,
        otherwise the tenant name asked with Read-Host.
        A satellite admin center works as starting point too. The geo codes come from
        Get-SPOGeoMoveCrossCompatibilityStatus, the satellite admin centers follow
        https://<tenant><geo>-admin.sharepoint.com and each one is checked by DNS only: an admin center that does
        not exist does not resolve, so the discovery never connects (each interactive Connect-SPOService is a
        sign-in prompt).

        Returns $null (with a warning) when no connection can be made. On a tenant without Multi-Geo, ReadUrls
        holds the starting admin center only.

        Output properties:
        - PrimaryUrl: admin center of the primary geo (the starting one when the tenant is not Multi-Geo)
        - ReadUrls: every admin center to read, primary first
        - GeoAdminCenter: hashtable geo code -> admin center of the satellites (a geo code missing from it is the
          primary one)
        - ConnectedUrl: admin center the session is connected to when the function returns
    #>
    [CmdletBinding()]
    param (
        [Parameter(Mandatory = $false)]
        [string]$AdminUrl,

        # Extra Connect-SPOService parameters (ClientId, TenantId, CertificateThumbprint for app-only)
        [Parameter(Mandatory = $false)]
        [hashtable]$ConnectParams = @{}
    )

    $geoAdminCenter = @{}
    [System.Collections.Generic.List[string]]$readUrls = @()

    if (-not [string]::IsNullOrWhiteSpace($AdminUrl)) {
        $startUrl = $AdminUrl.Trim().TrimEnd('/')
        Write-Host -ForegroundColor Cyan "Connecting to SharePoint Online: $startUrl"
        try {
            Connect-SPOService -Url $startUrl @ConnectParams -ErrorAction Stop
        }
        catch {
            Write-Warning "Unable to connect to SharePoint Online ($startUrl). $($_.Exception.Message)"
            return $null
        }
    }
    else {
        try {
            $null = Get-SPOTenant -ErrorAction Stop
        }
        catch {
            # No connection yet: ask for the tenant instead of stopping
            $tenantAnswer = "$(Read-Host -Prompt 'No SharePoint Online connection. Tenant name (contoso) or admin center URL')".Trim().TrimEnd('/')
            if (-not $tenantAnswer) {
                Write-Warning 'No SharePoint Online connection and no AdminUrl provided. Use -AdminUrl https://<tenant>-admin.sharepoint.com'
                return $null
            }

            if ($tenantAnswer -match '^https://') {
                $promptUrl = $tenantAnswer
            }
            else {
                $promptUrl = "https://$(($tenantAnswer -replace '\.onmicrosoft\.com$', '' -replace '\.sharepoint\.com$', '' -replace '-admin$', ''))-admin.sharepoint.com"
            }

            return Resolve-SPOGeoAdminCenter -AdminUrl $promptUrl -ConnectParams $ConnectParams
        }

        $startUrl = $null
        try {
            $startUrl = "$([Microsoft.Online.SharePoint.PowerShell.SPOService]::CurrentService.Context.Url)".TrimEnd('/')
        }
        catch {
            Write-Verbose "Connected admin center not read from the SPO module: $($_.Exception.Message)"
        }

        if (-not $startUrl) {
            # Fallback: the host of any site of the connected geo gives the tenant (and geo) prefix
            try {
                $anySite = Get-SPOSite -Limit 1 -ErrorAction Stop | Select-Object -First 1
                if ("$($anySite.Url)" -match '^https://([^./]+)\.sharepoint\.com') {
                    $startUrl = "https://$($Matches[1] -replace '-my$', '')-admin.sharepoint.com"
                }
            }
            catch {
                Write-Verbose "Connected admin center not found from the sites: $($_.Exception.Message)"
            }
        }
    }

    $connectedUrl = $startUrl

    # Geo codes of the tenant, from the geo compatibility matrix (empty on a tenant without Multi-Geo)
    $geoCodes = @()
    try {
        $geoCodes = @(Get-SPOGeoMoveCrossCompatibilityStatus -ErrorAction Stop | ForEach-Object { "$($_.SourceDataLocation)"; "$($_.DestinationDataLocation)" } | Where-Object { $_ } | Select-Object -Unique)
    }
    catch {
        Write-Verbose "No Multi-Geo location found: $($_.Exception.Message)"
    }

    if ($geoCodes.Count -eq 0 -or -not ($startUrl -match '^https://([^/]+)-admin\.sharepoint\.com$')) {
        if ($geoCodes.Count -gt 0) {
            Write-Warning 'Admin center of the open connection not found: only its geo is read. Use -AdminUrl https://<tenant>-admin.sharepoint.com to read every geo.'
        }
        if ($startUrl) {
            $readUrls.Add($startUrl)
        }

        return [PSCustomObject]@{
            PrimaryUrl     = $startUrl
            ReadUrls       = $readUrls
            GeoAdminCenter = $geoAdminCenter
            ConnectedUrl   = $connectedUrl
        }
    }

    # Tenant prefix: the starting URL may be a satellite one (https://<tenant><geo>-admin.sharepoint.com)
    # (a tenant name that happens to end with a geo code is kept when the shorter admin center does not resolve)
    $tenantPrefix = $Matches[1]
    foreach ($geoCode in ($geoCodes | Sort-Object Length -Descending)) {
        $geoSuffix = $geoCode.ToLower()
        if ($tenantPrefix.Length -gt $geoSuffix.Length -and $tenantPrefix.EndsWith($geoSuffix)) {
            $shorterPrefix = $tenantPrefix.Substring(0, $tenantPrefix.Length - $geoSuffix.Length)
            try {
                $null = Test-SPOAdminCenterHost -HostName "$shorterPrefix-admin.sharepoint.com"
                $tenantPrefix = $shorterPrefix
            }
            catch {
                Write-Verbose "$shorterPrefix-admin.sharepoint.com does not resolve: $tenantPrefix is the tenant name"
            }
            break
        }
    }
    $primaryUrl = "https://$tenantPrefix-admin.sharepoint.com"
    $readUrls.Add($primaryUrl)

    foreach ($geoCode in $geoCodes) {
        $geoUrl = "https://$tenantPrefix$($geoCode.ToLower())-admin.sharepoint.com"
        try {
            $null = Test-SPOAdminCenterHost -HostName "$tenantPrefix$($geoCode.ToLower())-admin.sharepoint.com"
            $geoAdminCenter[$geoCode] = $geoUrl
            $readUrls.Add($geoUrl)
        }
        catch {
            # The primary geo has no suffixed admin center: its host does not resolve
            Write-Verbose "No admin center for geo $geoCode ($geoUrl does not resolve)"
        }
    }

    Write-Host -ForegroundColor Cyan "Multi-Geo: $($readUrls.Count) admin center(s) read"
    foreach ($url in $readUrls) {
        Write-Host -ForegroundColor White "  $url"
    }

    return [PSCustomObject]@{
        PrimaryUrl     = $primaryUrl
        ReadUrls       = $readUrls
        GeoAdminCenter = $geoAdminCenter
        ConnectedUrl   = $connectedUrl
    }
}

function Test-SPOAdminCenterHost {
    # Throws when the host does not resolve: an admin center that does not exist has no DNS record
    param ([string]$HostName)

    $null = [System.Net.Dns]::GetHostAddresses($HostName)
}
