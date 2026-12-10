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

    if ($SiteUrl) {
        $siteUrls = @($SiteUrl | ForEach-Object { $_.Trim().TrimEnd('/') } | Where-Object { $_ } | Select-Object -Unique)
    }
    else {
        Write-Host -ForegroundColor Cyan "[$(Get-Date -Format 'HH:mm:ss')] Retrieving the SharePoint Online sites (can take several minutes on a large tenant)..."

        try {
            $tenantSites = @(Get-PnPTenantSite -IncludeOneDriveSites:$IncludeOneDriveSites.IsPresent -Connection $adminConnection -ErrorAction Stop)
        }
        catch {
            Write-Warning "Unable to list the sites of the tenant: $_"
            return
        }

        # Redirect sites (left behind by a site URL change) hold no grant of their own
        $siteUrls = @($tenantSites | Where-Object { $_.Template -ne 'RedirectSite#0' } | ForEach-Object { $_.Url })
    }

    $siteCount = $siteUrls.Count
    Write-Host -ForegroundColor Cyan "[$(Get-Date -Format 'HH:mm:ss')] Reading the Sites.Selected grants of $siteCount site(s)..."

    [System.Collections.Generic.List[PSCustomObject]]$sitesSelectedArray = @()
    $failedSiteCount = 0
    $siteIndex = 0

    foreach ($url in $siteUrls) {
        $siteIndex++
        $progressParams = @{
            Activity        = 'Reading Sites.Selected grants'
            Status          = "$siteIndex / $siteCount - $url"
            PercentComplete = [int](($siteIndex / [Math]::Max($siteCount, 1)) * 100)
        }
        Write-Progress @progressParams

        $listParams = @{
            Site        = $url
            Connection  = $adminConnection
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
                    Connection   = $adminConnection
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
