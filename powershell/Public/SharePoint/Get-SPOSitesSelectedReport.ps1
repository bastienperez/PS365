function Get-SPOSitesSelectedReport {
    <#
    .SYNOPSIS
    Lists, for every SharePoint Online site, the Entra ID applications granted a right through Sites.Selected,
    with their role.

    .DESCRIPTION
    Get-SPOSitesSelectedReport answers "which applications can reach which site through Sites.Selected, and
    with which role". An application holding the Sites.Selected permission (Microsoft Graph or SharePoint)
    has no access by default: each site must grant it a role (read, write, manage or fullcontrol). Those
    grants are invisible in the Entra admin center and in the SharePoint admin center, so this function reads
    them site by site.

    HOW IT WORKS
    1. Connects to the SharePoint admin center with the same app-only connection as Get-SPOSiteReport.
    2. Lists the site collections with Get-PnPTenantSite (OneDrive sites only with IncludeOneDriveSites) and skips the
       redirect sites (template RedirectSite#0), which hold no grant of their own. With SiteUrl, only the
       given sites are read and the tenant-wide listing is skipped.
    3. For each site, reads the grants with Get-PnPEntraIDAppSitePermission (Get-PnPAzureADAppSitePermission
       on older PnP.PowerShell versions). The list call leaves Roles empty (Microsoft Graph limit on the list
       endpoint), so every grant found is read again by its PermissionId to get its role.

    MULTI-GEO TENANTS
    As in Get-SPOSiteReport, every geo location of a Multi-Geo tenant is enumerated automatically (detected
    with Get-PnPTenantInstance): one more PnP connection is opened per satellite geo admin center, its sites
    are listed there, and the grants of each site are read on the connection of its own geo. The Geo column
    gives the geo code of each row. On a single-geo tenant, or when the detection is unavailable, only the
    default geo is read and Geo is 'Default'. Use ExcludeGeo to skip one or more geo locations.
    An explicit AdminUrl targets that one geo on purpose: no Multi-Geo detection then. SiteUrl does not
    resolve the geo of each URL either (same behaviour as Get-SPOSiteReport): the grants are read on the
    connection of the admin center used and Geo is 'Default', even for a satellite site.

    A site that cannot be read (deleted, locked, access denied) is reported with a warning giving its URL and
    the error, and the run continues with the next site.

    Sites without any grant produce no row: the output has one row per site and application pair.

    PERMISSIONS
    The app-only connection needs an Entra app registration with a certificate and:
    - the SharePoint (Office 365 SharePoint Online) Sites.FullControl.All application permission, for the
      tenant-level site listing through the admin center;
    - the Microsoft Graph Sites.FullControl.All application permission: the Sites.Selected grants are only
      readable through the Graph sites/{id}/permissions endpoint, which requires it.
    The account or application must have access to the SharePoint admin center.

    SITE-LEVEL GRANTS ONLY
    Only the grants made on a whole site are reported. The finer grants made through
    Lists.SelectedOperations.Selected, ListItems.SelectedOperations.Selected or Files.SelectedOperations.Selected
    on a list, a folder, a list item or a file are not covered.

    .PARAMETER ClientId
    (Mandatory) Application (client) ID of the Entra app registration used for the app-only connection.

    .PARAMETER Tenant
    (Mandatory) Tenant domain name for the PnP connection, for example contoso.onmicrosoft.com.

    .PARAMETER CertificateThumbprint
    Thumbprint of the certificate located in the current user's Windows certificate store.
    Provide exactly one of CertificateThumbprint, CertificatePath or CertificateBase64Encoded.

    .PARAMETER CertificatePath
    Path to a local .pfx certificate file. Use CertificatePassword when the file is protected.

    .PARAMETER CertificatePassword
    (Optional) SecureString password protecting the .pfx file passed to CertificatePath.

    .PARAMETER CertificateBase64Encoded
    Base64-encoded certificate (with its private key) passed directly to Connect-PnPOnline.

    .PARAMETER AdminUrl
    (Optional) URL of the SharePoint admin center. Derived from Tenant when omitted; provide it when Tenant
    is a vanity domain, or to target a specific Multi-Geo location.
    An AdminUrl given as the root site, the OneDrive host (-my) or with a path is turned into the admin center
    URL with a warning. A renamed SharePoint domain is detected and the admin center of the real domain used.

    .PARAMETER ApplicationId
    (Optional) Application (client) ID of one application: only its grants are reported. Passed to the PnP
    cmdlet as AppIdentity, so the application display name is accepted too.

    .PARAMETER SiteUrl
    (Optional) One or more site URLs to audit instead of every site of the tenant.

    .PARAMETER IncludeOneDriveSites
    (Optional) Also audits the personal OneDrive sites. They are left out by default, as in the PnP sample:
    a large tenant holds one OneDrive per user, which makes the run much longer. Ignored with SiteUrl.

    .PARAMETER ExcludeGeo
    (Optional) On a Multi-Geo tenant, excludes one or more geo locations from the automatic enumeration (see
    MULTI-GEO TENANTS above), matched by their geo code (for example 'CHE', 'TWN', case-insensitive). A value
    that does not match any detected geo is ignored with a warning; excluding every detected geo returns
    nothing with a warning. Has no effect when SiteUrl or an explicit AdminUrl already restrict the report to
    a single geo.

    .PARAMETER ExportToExcel
    (Optional) Exports the result to an .xlsx file instead of returning the objects to the pipeline.

    .PARAMETER ExportPath
    (Optional) Output directory for the Excel export. Defaults to the user profile directory.

    .EXAMPLE
    Get-SPOSitesSelectedReport -ClientId $clientId -Tenant 'contoso.onmicrosoft.com' -CertificateThumbprint $thumb

    Lists every Sites.Selected grant of every site of the tenant, with the application and its role.

    .EXAMPLE
    Get-SPOSitesSelectedReport -ClientId $clientId -Tenant 'contoso.onmicrosoft.com' -CertificateThumbprint $thumb -ApplicationId '11111111-2222-3333-4444-555555555555' -ExportToExcel

    Lists the sites one application was granted through Sites.Selected, with its role on each, and exports
    them to Excel.

    .EXAMPLE
    $urls = 'https://contoso.sharepoint.com/sites/finance', 'https://contoso.sharepoint.com/sites/hr'
    Get-SPOSitesSelectedReport -ClientId $clientId -Tenant 'contoso.onmicrosoft.com' -CertificateThumbprint $thumb -SiteUrl $urls

    Lists the Sites.Selected grants of these two sites only.

    .EXAMPLE
    Get-SPOSitesSelectedReport -ClientId $clientId -Tenant 'contoso.onmicrosoft.com' -CertificateThumbprint $thumb -ExcludeGeo 'CHE', 'TWN' -ExportToExcel

    On a Multi-Geo tenant, audits every geo location except Switzerland and Taiwan, and exports the grants
    with their Geo column to Excel.

    .LINK
    https://ps365.clidsys.com/docs/commands/Get-SPOSitesSelectedReport

    .LINK
    https://pnp.github.io/script-samples/spo-serviceprincipals-sites.selected-permission-sites/README.html
    #>

    [CmdletBinding()]
    param (
        [Parameter(Mandatory = $true)]
        [ValidateNotNullOrEmpty()]
        [string]$ClientId,

        [Parameter(Mandatory = $true)]
        [ValidateNotNullOrEmpty()]
        [string]$Tenant,

        [Parameter(Mandatory = $false)]
        [string]$CertificateThumbprint,

        [Parameter(Mandatory = $false)]
        [string]$CertificatePath,

        [Parameter(Mandatory = $false)]
        [securestring]$CertificatePassword,

        [Parameter(Mandatory = $false)]
        [string]$CertificateBase64Encoded,

        [Parameter(Mandatory = $false)]
        [string]$AdminUrl,

        [Parameter(Mandatory = $false)]
        [ValidateNotNullOrEmpty()]
        [string]$ApplicationId,

        [Parameter(Mandatory = $false)]
        [ValidateNotNullOrEmpty()]
        [string[]]$SiteUrl,

        [Parameter(Mandatory = $false)]
        [switch]$IncludeOneDriveSites,

        [Parameter(Mandatory = $false)]
        [ArgumentCompleter({
                param($CommandName, $ParameterName, $WordToComplete, $CommandAst, $FakeBoundParameters)
                # The 5-parameter positional signature above is mandated by ArgumentCompleter itself:
                # only $WordToComplete is actually needed here, the rest must still be declared in order.
                $null = $CommandName, $ParameterName, $CommandAst, $FakeBoundParameters

                # Microsoft 365 Geography codes (PreferredDataLocation/PDL). Suggestions only, never
                # enforced, so a future/unlisted PDL code still works (the runtime already warns on values
                # that do not match any geo actually detected on the tenant).
                @(
                    'APC', 'AUS', 'AUT', 'BRA', 'CAN', 'CHL', 'DNK', 'EUR', 'FRA', 'DEU',
                    'IND', 'IDN', 'ISR', 'ITA', 'JPN', 'KOR', 'MYS', 'MEX', 'NZL', 'NOR',
                    'POL', 'QAT', 'ZAF', 'ESP', 'SWE', 'CHE', 'TWN', 'ARE', 'GBR', 'NAM'
                ) | Where-Object { $_ -like "$WordToComplete*" }
            })]
        [string[]]$ExcludeGeo,

        [Parameter(Mandatory = $false)]
        [switch]$ExportToExcel,

        [Parameter(Mandatory = $false, HelpMessage = 'Optional output directory for the Excel export (defaults to the user profile).')]
        [string]$ExportPath
    )

    # Exactly one certificate method is required for the app-only connection
    $certMethods = @($CertificateThumbprint, $CertificatePath, $CertificateBase64Encoded | Where-Object { $_ })
    if ($certMethods.Count -ne 1) {
        Write-Warning 'Provide exactly one certificate method: CertificateThumbprint, CertificatePath or CertificateBase64Encoded.'
        return
    }

    if (-not (Get-Module PnP.PowerShell -ListAvailable)) {
        Write-Warning 'Please install the PnP.PowerShell module: Install-Module PnP.PowerShell'
        return
    }

    $pnpAuthParams = @{
        ClientId = $ClientId
        Tenant   = $Tenant
    }
    if ($CertificateThumbprint) {
        $pnpAuthParams.Add('Thumbprint', $CertificateThumbprint)
    }
    elseif ($CertificatePath) {
        $pnpAuthParams.Add('CertificatePath', $CertificatePath)
        if ($CertificatePassword) {
            $pnpAuthParams.Add('CertificatePassword', $CertificatePassword)
        }
    }
    else {
        $pnpAuthParams.Add('CertificateBase64Encoded', $CertificateBase64Encoded)
    }

    # An explicit AdminUrl targets one geo on purpose: no Multi-Geo enumeration then
    $adminUrlWasExplicit = [bool]$AdminUrl
    $AdminUrl = Resolve-SPOAdminUrl -AdminUrl $AdminUrl -Tenant $Tenant

    try {
        $adminCenter = Connect-SPOAdminCenter -AdminUrl $AdminUrl -PnpAuthParams $pnpAuthParams
    }
    catch {
        Write-Warning "Unable to connect to the SharePoint admin center: $_"
        return
    }

    $adminConnection = $adminCenter.Connection

    # Get-PnPAzureADAppSitePermission was renamed Get-PnPEntraIDAppSitePermission in PnP.PowerShell 2.x.
    # Resolved after the connection, which is what loads the module
    $permissionCmdlet = $null
    foreach ($cmdletName in @('Get-PnPEntraIDAppSitePermission', 'Get-PnPAzureADAppSitePermission')) {
        if (Get-Command -Name $cmdletName -ErrorAction SilentlyContinue) {
            $permissionCmdlet = $cmdletName
            break
        }
    }

    if (-not $permissionCmdlet) {
        Write-Warning 'Neither Get-PnPEntraIDAppSitePermission nor Get-PnPAzureADAppSitePermission is available: update the PnP.PowerShell module (Update-Module PnP.PowerShell).'
        return
    }

    if ($ExcludeGeo -and @($ExcludeGeo).Count -gt 0 -and ($SiteUrl -or $adminUrlWasExplicit)) {
        Write-Warning 'ExcludeGeo has no effect here: SiteUrl and an explicit AdminUrl both already restrict the report to a single geo.'
    }

    # One entry per site to read: its URL, its geo and the PnP connection of that geo's admin center
    [System.Collections.Generic.List[PSCustomObject]]$siteTargets = @()

    if ($SiteUrl) {
        foreach ($url in @($SiteUrl | ForEach-Object { $_.Trim().TrimEnd('/') } | Where-Object { $_ } | Select-Object -Unique)) {
            $siteTargets.Add([PSCustomObject]@{ Url = $url; Geo = 'Default'; Connection = $adminConnection })
        }
    }
    else {
        # Multi-Geo detection, same logic as Get-SPOGeoInstance in Get-SPOSiteReport (only when the admin
        # URL was derived from the tenant). $null or empty means a single-geo tenant, or a PnP.PowerShell
        # version without Get-PnPTenantInstance: the default geo is then read alone
        [System.Collections.Generic.List[PSCustomObject]]$geoInstances = @()
        if (-not $adminUrlWasExplicit) {
            $rawGeoInstances = $null
            try {
                $rawGeoInstances = Get-PnPTenantInstance -Connection $adminConnection -ErrorAction Stop
            }
            catch {
                Write-Verbose "Get-PnPTenantInstance failed or is unavailable (older PnP.PowerShell version?): $_"
            }

            foreach ($rawGeoInstance in @($rawGeoInstances | Where-Object { $_ })) {
                $geoAdminUrl = $null
                foreach ($propertyName in @('TenantAdminUrl', 'AdminUrl', 'Url', 'SPOAdminUrl')) {
                    if ($rawGeoInstance.$propertyName) {
                        $geoAdminUrl = $rawGeoInstance.$propertyName
                        break
                    }
                }

                $geoName = $null
                foreach ($propertyName in @('DataLocation', 'GeoLocation', 'Geo', 'Name', 'PreferredDataLocation')) {
                    if ($rawGeoInstance.$propertyName) {
                        $geoName = $rawGeoInstance.$propertyName
                        break
                    }
                }

                if (-not $geoAdminUrl) {
                    Write-Warning "Unable to determine the admin URL of a Multi-Geo instance from Get-PnPTenantInstance output. Skipping this geo: $geoName"
                    continue
                }

                $geoInstance = [PSCustomObject]@{
                    GeoName   = if ($geoName) { "$geoName" } else { $geoAdminUrl }
                    AdminUrl  = $geoAdminUrl
                    IsDefault = [bool]$rawGeoInstance.IsDefaultDataLocation
                }
                $geoInstances.Add($geoInstance)
            }

            if ($geoInstances.Count -gt 0 -and $ExcludeGeo -and @($ExcludeGeo).Count -gt 0) {
                $excludedInstances = @($geoInstances | Where-Object { $_.GeoName -in $ExcludeGeo })
                if ($excludedInstances.Count -gt 0) {
                    Write-Host -ForegroundColor Yellow "Excluding geo location(s) from enumeration: $(($excludedInstances.GeoName) -join ', ')"
                }

                $unmatchedExclusions = @($ExcludeGeo | Where-Object { $_ -notin $geoInstances.GeoName })
                if ($unmatchedExclusions.Count -gt 0) {
                    Write-Warning "ExcludeGeo value(s) not found among detected geo locations, ignored: $($unmatchedExclusions -join ', ')"
                }

                [System.Collections.Generic.List[PSCustomObject]]$geoInstances = @($geoInstances | Where-Object { $_.GeoName -notin $ExcludeGeo })
                if ($geoInstances.Count -eq 0) {
                    Write-Warning 'All Multi-Geo locations were excluded by ExcludeGeo: nothing to enumerate.'
                    return
                }
            }
        }

        if ($geoInstances.Count -eq 0) {
            $geoInstances.Add([PSCustomObject]@{ GeoName = 'Default'; AdminUrl = $adminCenter.AdminUrl; IsDefault = $true })
        }
        elseif ($geoInstances.Count -gt 1) {
            Write-Host -ForegroundColor Cyan "[$(Get-Date -Format 'HH:mm:ss')] Multi-Geo tenant detected: $($geoInstances.Count) geo location(s). Enumerating the sites of each geo..."
        }

        Write-Host -ForegroundColor Cyan "[$(Get-Date -Format 'HH:mm:ss')] Retrieving the SharePoint Online sites (can take several minutes on a large tenant)..."

        foreach ($geoInstance in $geoInstances) {
            try {
                # The default geo is the one $adminConnection points to: no second connection to it
                $geoConnection = if ($geoInstance.IsDefault) {
                    $adminConnection
                }
                else {
                    Connect-PnPOnline -Url $geoInstance.AdminUrl @pnpAuthParams -ReturnConnection -ErrorAction Stop
                }

                $geoSites = @(Get-PnPTenantSite -IncludeOneDriveSites:$IncludeOneDriveSites.IsPresent -Connection $geoConnection -ErrorAction Stop)
            }
            catch {
                Write-Warning "Unable to list the sites of geo '$($geoInstance.GeoName)' ($($geoInstance.AdminUrl)): $_"
                continue
            }

            # Redirect sites (left behind by a site URL change) hold no grant of their own
            $geoSiteUrls = @($geoSites | Where-Object { $_.Template -ne 'RedirectSite#0' } | ForEach-Object { $_.Url })
            foreach ($url in $geoSiteUrls) {
                $siteTargets.Add([PSCustomObject]@{ Url = $url; Geo = $geoInstance.GeoName; Connection = $geoConnection })
            }

            if ($geoInstances.Count -gt 1) {
                Write-Host -ForegroundColor Cyan "[$(Get-Date -Format 'HH:mm:ss')] Geo '$($geoInstance.GeoName)': $($geoSiteUrls.Count) site(s)."
            }
        }
    }

    $siteCount = $siteTargets.Count
    Write-Host -ForegroundColor Cyan "[$(Get-Date -Format 'HH:mm:ss')] Reading the Sites.Selected grants of $siteCount site(s)..."

    [System.Collections.Generic.List[PSCustomObject]]$sitesSelectedArray = @()
    $failedSiteCount = 0
    $siteIndex = 0

    foreach ($siteTarget in $siteTargets) {
        $url = $siteTarget.Url
        $siteIndex++
        $progressParams = @{
            Activity        = 'Reading Sites.Selected grants'
            Status          = "$siteIndex / $siteCount - $url"
            PercentComplete = [int](($siteIndex / [Math]::Max($siteCount, 1)) * 100)
        }
        Write-Progress @progressParams

        $listParams = @{
            Site        = $url
            Connection  = $siteTarget.Connection
            ErrorAction = 'Stop'
        }
        if ($ApplicationId) {
            $listParams.Add('AppIdentity', $ApplicationId)
        }

        try {
            $permissions = @(& $permissionCmdlet @listParams)

            foreach ($permission in $permissions) {
                if (-not $permission -or -not $permission.Id) {
                    continue
                }

                # The list call does not return Roles: read the grant again by its id to get them
                $detailParams = @{
                    Site         = $url
                    PermissionId = $permission.Id
                    Connection   = $siteTarget.Connection
                    ErrorAction  = 'Stop'
                }
                $permissionDetail = & $permissionCmdlet @detailParams | Select-Object -First 1
                if (-not $permissionDetail) {
                    $permissionDetail = $permission
                }

                $roles = @($permissionDetail.Roles | Where-Object { $_ }) -join ', '

                # A grant can name several applications: one row per application
                $apps = @($permissionDetail.Apps)
                if (-not $permissionDetail.Apps) {
                    $apps = @($permission.Apps)
                }

                foreach ($app in $apps) {
                    if ($ApplicationId -and $app.Id -and $app.Id -ne $ApplicationId -and $app.DisplayName -ne $ApplicationId) {
                        continue
                    }

                    $object = [PSCustomObject][ordered]@{
                        SiteUrl         = $url
                        Geo             = $siteTarget.Geo
                        ApplicationName = $app.DisplayName
                        ApplicationId   = $app.Id
                        Roles           = $roles
                        PermissionId    = $permission.Id
                    }
                    $sitesSelectedArray.Add($object)
                }
            }
        }
        catch {
            $failedSiteCount++
            Write-Warning "Unable to read the Sites.Selected grants of $url : $($_.Exception.Message)"
        }
    }

    Write-Progress -Activity 'Reading Sites.Selected grants' -Completed

    $siteWithGrantCount = @($sitesSelectedArray | Select-Object -ExpandProperty SiteUrl -Unique).Count
    Write-Host -ForegroundColor Green "[$(Get-Date -Format 'HH:mm:ss')] Found $($sitesSelectedArray.Count) Sites.Selected grant(s) on $siteWithGrantCount site(s), out of $siteCount site(s) read."
    if ($failedSiteCount -gt 0) {
        Write-Host -ForegroundColor Yellow "[$(Get-Date -Format 'HH:mm:ss')] $failedSiteCount site(s) could not be read (see the warnings above). An error on every site usually means the app registration lacks the Microsoft Graph Sites.FullControl.All application permission."
    }

    if ($ExportToExcel.IsPresent) {
        $now = Get-Date -Format 'yyyy-MM-dd_HHmmss'
        $exportDirectory = if ($ExportPath) { $ExportPath } else { $env:userprofile }
        $excelFilePath = Join-Path -Path $exportDirectory -ChildPath "$now-SPOSitesSelectedReport.xlsx"

        Write-Host -ForegroundColor Cyan "[$(Get-Date -Format 'HH:mm:ss')] Exporting the Sites.Selected grants to Excel..."
        # An application name is chosen by the app owner (a third-party multi-tenant app included).
        # Export-Excel writes a value starting with '=' as a formula, so any text starting with
        # =, +, -, @, a tab or a carriage return gets a leading apostrophe in the file. The objects
        # returned without -ExportToExcel keep their real values.
        $excelRows = foreach ($row in $sitesSelectedArray) {
            $safeRow = [ordered]@{}
            foreach ($property in $row.PSObject.Properties) {
                $value = $property.Value
                if ($value -is [string] -and $value -match '^[=+\-@\t\r]') {
                    $value = "'$value"
                }
                $safeRow[$property.Name] = $value
            }
            [PSCustomObject]$safeRow
        }

        $excelRows | Export-Excel -Path $excelFilePath -AutoSize -AutoFilter -WorksheetName 'SPO-SitesSelected' -TableStyle Light9
        Add-PS365ExcelAboutSheet -Path $excelFilePath
        Write-Host -ForegroundColor Green "[$(Get-Date -Format 'HH:mm:ss')] Excel report exported to:"
        Write-Host -ForegroundColor White "  $excelFilePath"
    }
    else {
        return $sitesSelectedArray
    }
}
