<#
    .SYNOPSIS
    Creates an Entra ID app to use Connect-MgGraph with a browser sign-in instead of WAM, read-only or read-write.

    .DESCRIPTION
    Creates a single-tenant public client application (redirect URI http://localhost) with delegated
    Microsoft Graph permissions, then:
    - creates the enterprise application, with assignment required
    - grants admin consent for these permissions
    - assigns the signed-in account to the application

    The application is for any Connect-MgGraph use (your own scripts and commands), not only for PS365.
    Both sets include every permission the PS365 functions need.
    - -Access ReadOnly (default): read permissions on the directory, applications, policies, roles, logs and
      reports, governance, risk, Intune, Windows 365, Teams and SharePoint settings.
    - -Access ReadWrite: the same, plus the ReadWrite permissions on these areas (users, passwords, groups,
      applications and consents, roles and PIM, Conditional Access and the other policies, governance, Intune...).
      This application is highly privileged.
    The two applications have different default names, so both can exist in the same tenant: use the
    read-only one every day and the read-write one only when a change is needed.

    The permissions are delegated: a user signed in through this app can never do more than his own Entra ID
    roles allow.

    Run it once per tenant, as Global Administrator or Privileged Role Administrator.

    .PARAMETER Access
    ReadOnly (default) or ReadWrite. ReadWrite adds the ReadWrite permissions (highly privileged application).

    .PARAMETER AppName
    Display name of the application. Default: 'Microsoft Graph PowerShell - Custom - ReadOnly' or
    'Microsoft Graph PowerShell - Custom - ReadWrite', depending on -Access.

    .PARAMETER AllowBitLockerKeyRead
    Lets the app read the BitLocker recovery keys themselves (BitLockerKey.Read.All), needed by
    Get-MgBitlockerKeyInfo to show the keys. Without it, only the key metadata is readable
    (BitLockerKey.ReadBasic.All): which devices have a key and when it was backed up.

    .PARAMETER AllowLapsPasswordRead
    Lets the app read the LAPS local administrator passwords themselves (DeviceLocalCredential.Read.All),
    needed by Get-MgLAPSPassword to show the passwords. Without it, only the metadata is readable
    (DeviceLocalCredential.ReadBasic.All): which devices have a password and when it was rotated.

    .PARAMETER AdditionalScope
    Additional delegated Microsoft Graph permissions to add to the application (e.g. 'Mail.Read').

    .EXAMPLE
    New-MgPowerShellApp

    Creates the read-only application, grants admin consent and assigns the signed-in account,
    then shows the Connect-MgGraph command to use it.

    .EXAMPLE
    New-MgPowerShellApp -AllowBitLockerKeyRead -AllowLapsPasswordRead -AdditionalScope 'Mail.Read'

    Same, and the BitLocker recovery keys, the LAPS passwords and the mails are readable.

    .EXAMPLE
    New-MgPowerShellApp -Access ReadWrite

    Creates the read-write application, to use only when a change is needed.

    .LINK
    https://ps365.clidsys.com/docs/commands/New-MgPowerShellApp

    .NOTES
    Scope(s) required:
    - Application.ReadWrite.All
    - DelegatedPermissionGrant.ReadWrite.All
    - AppRoleAssignment.ReadWrite.All
    - User.Read
#>

function New-MgPowerShellApp {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param (
        [Parameter(Mandatory = $false)]
        [ValidateSet('ReadOnly', 'ReadWrite')]
        [string]$Access = 'ReadOnly',

        [Parameter(Mandatory = $false)]
        [ValidateNotNullOrEmpty()]
        [string]$AppName,

        [Parameter(Mandatory = $false)]
        [switch]$AllowBitLockerKeyRead,

        [Parameter(Mandatory = $false)]
        [switch]$AllowLapsPasswordRead,

        [Parameter(Mandatory = $false)]
        [string[]]$AdditionalScope
    )

    $graphAppId = '00000003-0000-0000-c000-000000000000'
    if (-not $AppName) { $AppName = "Microsoft Graph PowerShell - Custom - $Access" }
    if ($Access -eq 'ReadWrite') {
        $appDescription = 'Custom app for Connect-MgGraph: browser sign-in instead of WAM. Delegated read/write Microsoft Graph permissions (highly privileged). Only assigned accounts can use it.'
    }
    else {
        $appDescription = 'Custom app for Connect-MgGraph: browser sign-in instead of WAM. Delegated read-only Microsoft Graph permissions. Only assigned accounts can use it.'
    }

    # Read permissions (both sets): general use and every read permission checked by the PS365 functions
    [System.Collections.Generic.List[string]]$scopes = @(
        # Directory
        'Directory.Read.All'
        'User.Read.All'
        'Group.Read.All'
        'Device.Read.All'
        'Domain.Read.All'
        'Organization.Read.All'
        'AdministrativeUnit.Read.All'
        'Member.Read.Hidden'
        'CustomSecAttributeAssignment.Read.All'
        'CustomSecAttributeDefinition.Read.All'
        'UserAuthenticationMethod.Read.All'

        # Applications
        'Application.Read.All'
        'Synchronization.Read.All'
        'APIConnectors.Read.All'

        # Roles and PIM
        'RoleManagement.Read.All'
        'PrivilegedEligibilitySchedule.Read.AzureADGroup'

        # Policies
        'Policy.Read.All'
        'Policy.Read.PermissionGrant'

        # Governance and risk
        'AccessReview.Read.All'
        'EntitlementManagement.Read.All'
        'Agreement.Read.All'
        'IdentityRiskyUser.Read.All'
        'IdentityRiskEvent.Read.All'
        'DirectoryRecommendations.Read.All'
        'ConfigurationMonitoring.Read.All'

        # Hybrid, external identities
        'OnPremDirectorySynchronization.Read.All'
        'MultiTenantOrganization.Read.All'
        'CrossTenantInformation.ReadBasic.All'
        'IdentityProvider.Read.All'
        'IdentityUserFlow.Read.All'

        # Logs and reports
        'AuditLog.Read.All'
        'Reports.Read.All'
        'ReportSettings.Read.All'
        'ServiceHealth.Read.All'

        # Teams, SharePoint settings
        'TeamSettings.Read.All'
        'ChannelSettings.Read.All'
        'TeamsTab.Read.All'
        'SharePointTenantSettings.Read.All'

        # Intune, Windows 365
        'DeviceManagementApps.Read.All'
        'DeviceManagementConfiguration.Read.All'
        'DeviceManagementManagedDevices.Read.All'
        'DeviceManagementRBAC.Read.All'
        'DeviceManagementScripts.Read.All'
        'DeviceManagementServiceConfig.Read.All'
        'CloudPC.Read.All'
    )

    # BitLocker recovery keys and LAPS passwords: metadata only, unless explicitly allowed
    if ($AllowBitLockerKeyRead.IsPresent) { $scopes.Add('BitLockerKey.Read.All') } else { $scopes.Add('BitLockerKey.ReadBasic.All') }
    if ($AllowLapsPasswordRead.IsPresent) { $scopes.Add('DeviceLocalCredential.Read.All') } else { $scopes.Add('DeviceLocalCredential.ReadBasic.All') }

    # Write permissions (ReadWrite set only), including those of the PS365 functions that change something
    if ($Access -eq 'ReadWrite') {
        $writeScopes = @(
            # Directory
            'Directory.ReadWrite.All'
            'Directory.AccessAsUser.All'
            'User.ReadWrite.All'
            'User-PasswordProfile.ReadWrite.All'
            'User.EnableDisableAccount.All'
            'UserAuthenticationMethod.ReadWrite.All'
            'Group.ReadWrite.All'
            'AdministrativeUnit.ReadWrite.All'
            'Domain.ReadWrite.All'
            'Organization.ReadWrite.All'

            # Applications and consent
            'Application.ReadWrite.All'            # Set-MgEnterpriseAppStatus, Set-MgRegisteredAppStatus, New-IntuneEnrollmentServicePrincipal
            'AppRoleAssignment.ReadWrite.All'
            'DelegatedPermissionGrant.ReadWrite.All'
            'Policy.ReadWrite.PermissionGrant'
            'Policy.ReadWrite.ConsentRequest'
            'Policy.ReadWrite.ApplicationConfiguration'
            'Synchronization.ReadWrite.All'        # Restart-MgSynchronizationJob

            # Roles and PIM
            'RoleManagement.ReadWrite.Directory'
            'RoleManagementPolicy.ReadWrite.Directory'
            'PrivilegedEligibilitySchedule.ReadWrite.AzureADGroup'
            'PrivilegedAssignmentSchedule.ReadWrite.AzureADGroup'

            # Policies
            'Policy.ReadWrite.ConditionalAccess'
            'Policy.ReadWrite.AuthenticationMethod'
            'Policy.ReadWrite.AuthenticationFlows'
            'Policy.ReadWrite.Authorization'
            'Policy.ReadWrite.CrossTenantAccess'
            'Policy.ReadWrite.SecurityDefaults'
            'Policy.ReadWrite.DeviceConfiguration'
            'Policy.ReadWrite.MobilityManagement'  # Set-IntuneAutoMDMEnrollmentPolicy

            # Governance and risk
            'AccessReview.ReadWrite.All'
            'EntitlementManagement.ReadWrite.All'
            'LifecycleWorkflows.ReadWrite.All'
            'Agreement.ReadWrite.All'
            'IdentityRiskyUser.ReadWrite.All'
            'IdentityRiskEvent.ReadWrite.All'

            # Hybrid, external identities
            'OnPremDirectorySynchronization.ReadWrite.All'
            'MultiTenantOrganization.ReadWrite.All'
            'IdentityProvider.ReadWrite.All'
            'IdentityUserFlow.ReadWrite.All'

            # Teams, SharePoint settings
            'TeamSettings.ReadWrite.All'
            'ChannelSettings.ReadWrite.All'
            'SharePointTenantSettings.ReadWrite.All'

            # Intune, Windows 365
            'DeviceManagementApps.ReadWrite.All'
            'DeviceManagementConfiguration.ReadWrite.All'
            'DeviceManagementManagedDevices.ReadWrite.All'
            'DeviceManagementRBAC.ReadWrite.All'
            'DeviceManagementScripts.ReadWrite.All'
            'DeviceManagementServiceConfig.ReadWrite.All'
            'CloudPC.ReadWrite.All'
        )
        foreach ($writeScope in $writeScopes) { $scopes.Add($writeScope) }
    }

    foreach ($scope in $AdditionalScope) {
        if ($scope -and -not $scopes.Contains($scope)) { $scopes.Add($scope) }
    }

    $requiredScopes = @('Application.ReadWrite.All', 'DelegatedPermissionGrant.ReadWrite.All', 'AppRoleAssignment.ReadWrite.All', 'User.Read')
    if (-not (Test-MgGraphPermission -RequiredScopes $requiredScopes -CallerName $MyInvocation.MyCommand.Name)) {
        return
    }

    # Stop if an application with this name already exists
    $appFilter = [System.Uri]::EscapeDataString("displayName eq '$($AppName.Replace("'", "''"))'")
    $existingApps = @((Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/applications?`$filter=$appFilter&`$select=id,appId" -OutputType PSObject).value)
    if ($existingApps.Count -gt 0) {
        Write-Warning "An application named '$AppName' already exists (ClientId: $($existingApps[0].appId)). Use another -AppName or delete it first."
        return
    }

    # Map the permission names to their IDs
    $graphSp = Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/servicePrincipals(appId='$graphAppId')?`$select=id,oauth2PermissionScopes" -OutputType PSObject
    $permissions = @($graphSp.oauth2PermissionScopes | Where-Object { $_.value -in $scopes })
    $missingScopes = @($scopes | Where-Object { $_ -notin $permissions.value })
    if ($missingScopes.Count -gt 0) {
        Write-Warning "Unknown delegated Microsoft Graph permission(s), skipped: $($missingScopes -join ', ')"
    }
    if ($permissions.Count -eq 0) {
        Write-Warning 'No delegated Microsoft Graph permission found: nothing created.'
        return
    }

    if (-not $PSCmdlet.ShouldProcess($AppName, "Create the application with $($permissions.Count) delegated permission(s) and grant admin consent")) {
        return
    }

    # A new object can take a few seconds to replicate: retry the requests that depend on it
    $invokeWithRetry = {
        param ([string]$Uri, [string]$Body)
        for ($attempt = 1; $attempt -le 6; $attempt++) {
            try {
                return Invoke-MgGraphRequest -Method POST -Uri $Uri -Body $Body -ContentType 'application/json' -OutputType PSObject -ErrorAction Stop
            }
            catch {
                if ($attempt -eq 6) { throw }
                Start-Sleep -Seconds 5
            }
        }
    }

    try {
        Write-Host -ForegroundColor Cyan "Creating the application '$AppName'..."
        $body = @{
            displayName            = $AppName
            description            = $appDescription
            notes                  = $appDescription
            signInAudience         = 'AzureADMyOrg'
            isFallbackPublicClient = $true
            publicClient           = @{ redirectUris = @('http://localhost') }
            requiredResourceAccess = @(
                @{
                    resourceAppId  = $graphAppId
                    resourceAccess = @($permissions | ForEach-Object { @{ id = $_.id; type = 'Scope' } })
                }
            )
        } | ConvertTo-Json -Depth 5
        $app = Invoke-MgGraphRequest -Method POST -Uri 'https://graph.microsoft.com/v1.0/applications' -Body $body -ContentType 'application/json' -OutputType PSObject -ErrorAction Stop

        # Enterprise application, with assignment required
        # The tag makes it visible in the Enterprise applications view
        Write-Host -ForegroundColor Cyan 'Creating the enterprise application (assignment required)...'
        $body = @{
            appId                     = $app.appId
            appRoleAssignmentRequired = $true
            description               = $appDescription
            notes                     = $appDescription
            tags                      = @('WindowsAzureActiveDirectoryIntegratedApp')
        } | ConvertTo-Json
        $sp = & $invokeWithRetry -Uri 'https://graph.microsoft.com/v1.0/servicePrincipals' -Body $body

        Write-Host -ForegroundColor Cyan 'Granting admin consent...'
        $body = @{
            clientId    = $sp.id
            consentType = 'AllPrincipals'
            resourceId  = $graphSp.id
            scope       = $permissions.value -join ' '
        } | ConvertTo-Json
        $null = & $invokeWithRetry -Uri 'https://graph.microsoft.com/v1.0/oauth2PermissionGrants' -Body $body

        $me = Invoke-MgGraphRequest -Method GET -Uri 'https://graph.microsoft.com/v1.0/me?$select=id,userPrincipalName' -OutputType PSObject -ErrorAction Stop
        Write-Host -ForegroundColor Cyan "Assigning $($me.userPrincipalName) to the application..."
        $body = @{
            principalId = $me.id
            resourceId  = $sp.id
            appRoleId   = '00000000-0000-0000-0000-000000000000'
        } | ConvertTo-Json
        $null = & $invokeWithRetry -Uri "https://graph.microsoft.com/v1.0/servicePrincipals/$($sp.id)/appRoleAssignedTo" -Body $body
    }
    catch {
        Write-Warning "Failed to create the application '$AppName': $($_.Exception.Message)"
        if ($app) {
            Write-Warning "The application was partially created (ClientId: $($app.appId)): delete it in Entra ID before running the command again."
        }
        return
    }

    $tenantId = (Get-MgContext).TenantId
    $connectCommand = "Connect-MgGraph -ClientId '$($app.appId)' -TenantId '$tenantId' -NoWelcome"

    Write-Host -ForegroundColor Green "Application '$AppName' created. Other accounts must be assigned to it (Enterprise applications > Users and groups) before they can use it."
    Write-Host -ForegroundColor Green 'Connect with:'
    Write-Host -ForegroundColor White "  $connectCommand"

    $object = [PSCustomObject][ordered]@{
        DisplayName        = $AppName
        ClientId           = $app.appId
        TenantId           = $tenantId
        ObjectId           = $app.id
        ServicePrincipalId = $sp.id
        AssignedTo         = $me.userPrincipalName
        Scopes             = ($permissions.value | Sort-Object) -join ', '
        ConnectCommand     = $connectCommand
    }

    return $object
}
