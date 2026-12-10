# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Goals

- Reduce PR rejections due to CI/validation failures or misbehavior.
- Minimize shell failures.
- Help the agent complete tasks quickly with fewer exploratory steps.

## Module Overview

**PS365** is an alpha-stage PowerShell module for Microsoft 365 administration. It targets Exchange Online, Entra ID (Azure AD), Intune, and related services. It requires PowerShell 7.x and depends on `ImportExcel`, `ExchangeOnlineManagement`, and `Microsoft.Graph.Authentication` (the only Microsoft Graph module: no SDK data cmdlet such as `Get-MgUser` is used).

## Common Commands

```powershell
# Install from PowerShell Gallery
Install-Module PS365

# Import locally from source
Import-Module .\PS365.psd1 -Force

# Publish to PowerShell Gallery
Publish-Module -Name PS365 -NuGetApiKey <key>
```

There is no build/test runner script and no test folder. Do not add Pester tests. Validate a change with a throwaway mock harness outside the repo (fake cmdlets), or manually against a test tenant.

## Repository Structure

```
PS365/
├── Public/          # All exported functions, organized by service
│   ├── Azure/       # Azure Automation (Copy-AzAutomationRunbook)
│   ├── Entra/       # Microsoft Graph / Entra ID functions
│   ├── Exchange/    # Exchange Online functions
│   │   └── Mailbox/
│   │       ├── Get/ # Retrieval functions (12 files)
│   │       └── Set/ # Configuration functions
│   ├── Intune/      # Intune / MDM functions
│   ├── M365Apps/    # Office deployment
│   ├── Misc/        # Utilities (Find-*, Convert-*, Switch-*)
│   ├── MSCommerce/  # Licensing
│   ├── ServiceHealth/
│   ├── SharePoint/  # PnP.PowerShell reports (checked inside each function)
│   └── UnifiedLogs/
├── Private/         # Internal helpers + SharePoint client DLLs
├── PS365.psd1       # Module manifest: add new functions to FunctionsToExport (never change ModuleVersion)
└── PS365.psm1       # Loader: dot-sources all *.ps1 under Public/ and Private/ recursively
```

- Functions are organized by service: `/Public/[Service]/[Category]/[Function].ps1`
- Services: Azure, Entra, Exchange, Intune, M365Apps, Misc, MSCommerce, ServiceHealth, SharePoint, UnifiedLogs

## Adding a New Function

1. Create a `.ps1` file under the appropriate `Public/<Service>/` subfolder.
2. Add the function name to `FunctionsToExport` in `PS365.psd1`.
3. Do NOT change `ModuleVersion` in `PS365.psd1` and do NOT edit the website docs (`.mdx`): the maintainer bumps the version and writes the docs himself.
4. If the function calls Microsoft Graph, add the mandatory permission check (see "Graph Permission Check Pattern" below).

The loader (`PS365.psm1`) automatically dot-sources every `.ps1` file — no registration needed.

## Microsoft 365 Domain Knowledge

- Primary services: Entra ID (Azure AD), Exchange Online, Intune, Microsoft Graph
- Common cmdlet prefixes: `Get-Mg*` (Graph), `Get-Ex*` (Exchange), `Get-Az*` (Azure)
- Tenant-wide operations often require administrative privileges and specific scopes
- Many functions support both individual user operations and bulk/tenant-wide operations
- Guest users (`#EXT#` pattern) often need special handling or exclusion
- Password policies have complex inheritance: user-level > domain-level > tenant-level
- Synchronized users (`OnPremisesSyncEnabled`) have different behavior than cloud-only users

## Function Conventions

### Naming
- `Get-Ex*` — Exchange Online retrieval; `Set-Ex*` — Exchange Online configuration
- `Get-Mg*` — Microsoft Graph / Entra ID queries; `Set-Mg*` — configuration
- Prefix reflects the underlying API, not just the M365 service area.
- Pattern: `[Verb]-[ServicePrefix][NounDescription]` (e.g. `Get-MgUserPasswordInfo`, `Set-ExMailboxMaxSize`)
- Service prefixes: `Mg` (Graph), `Ex` (Exchange), `Az` (Azure), `Intune` (Intune)
- Use PowerShell approved verbs consistently (`Get-`, `Set-`, `New-`, `Remove-`, `Find-`, `Switch-`)

### Nomenclature
- **Variables**: camelCase with descriptive suffixes — `$mgUsersList`, `$passwordsInfoArray`, `$lookupHashTable`
- **Parameters**: PascalCase — `UserPrincipalName`, `FilterByDomain`, `ExportToExcel`, `IncludeExchangeDetails`
- **Object properties**: PascalCase, consistent with Microsoft Graph property names where possible
- **Excel file names**: `yyyy-MM-dd_HHmmss-[Context]_Report.xlsx` (e.g. `2024-02-14_143022-MgUserPasswordInfo_Report.xlsx`)
- **Excel worksheet names**: service prefix + descriptive purpose (e.g. `Entra-PasswordInfo`, `Exchange-MailboxPermissions`)

### Standard Param Block
```powershell
[CmdletBinding()]
param (
    [Parameter(Mandatory = $false, Position = 0,
               ValueFromPipeline = $true,
               ValueFromPipelineByPropertyName = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$Identity,

    [Parameter(Mandatory = $false)]
    [string]$ByDomain,

    [Parameter(Mandatory = $false)]
    [switch]$ExportToExcel
)
```

### Parameter Patterns
- Use `[switch]` for boolean flags
- Use `ValidateSet`/`ValidateRange` for constrained values
- Use `[string[]]` for array inputs when multiple values expected
- Group related parameters with `ParameterSetName` when applicable

### ExportToExcel Pattern
Every `Get-*` function must offer `-ExportToExcel`. The pattern is:

```powershell
if ($ExportToExcel.IsPresent) {
    $now = Get-Date -Format 'yyyy-MM-dd_HHmmss'
    $excelFilePath = "$($env:userprofile)\$now-<FunctionSuffix>.xlsx"
    Write-Host -ForegroundColor Cyan 'Exporting <what> to Excel...'
    $array | Export-Excel -Path $excelFilePath -AutoSize -AutoFilter -WorksheetName '<WorksheetName>' -TableStyle Light9
    Add-PS365ExcelAboutSheet -Path $excelFilePath
    Write-Host -ForegroundColor Green 'Excel report exported to:'
    Write-Host -ForegroundColor White "  $excelFilePath"
}
else {
    return $array
}
```

- Console messages: the progress line (Cyan) carries no path; the completion line is the label in Green, then the path alone on the next line in White, indented by two spaces, so it stands out and copies in one go. Same layout for every export format: `'HTML report exported to:'`, `'CSV report exported to:'`, `'JSON file exported to:'`. Never `'Export completed successfully!'` nor a path inline in a Green or Cyan message.
- Branding (PS365 by Clidsys): every Excel export calls the private helper `Add-PS365ExcelAboutSheet -Path <file>` right after its last `Export-Excel` (header row of every data worksheet in the brand orange #B85C10 with white bold text and frozen, an 'About' worksheet with the logo and links, the file properties). Do not style or freeze the header in the export itself: the helper does it for every worksheet. In a function that can run standalone as an Azure Automation runbook, guard it: `if (Get-Command -Name Add-PS365ExcelAboutSheet -ErrorAction SilentlyContinue) { ... }`. Every interactive HTML report builds its top bar, page heading, footer, favicon and base CSS from `Get-PS365HtmlBranding -Title '<Report title>' -Subtitle '...' -ActionsHtml '...'` (placeholders `PS365_BRAND_FAVICON`, `PS365_BRAND_CSS`, `PS365_BRAND_HEADER`, `PS365_BRAND_PAGEHEAD`, `PS365_BRAND_FOOTER`). The design is the 365Ops one (`365ops/docs/design/Results.dc.html`): white top bar, large page title, white cards (12px corners) on a #F4F5F7 page, Plus Jakarta Sans (embedded, SIL OFL, `Private/Assets/fonts`), `.btn`/`.btn-primary`, `.pill-*`, `.st`/`.dot`, `table.ps365-table`, Clidsys orange for the primary button and the links. Reuse these classes rather than new colors. Placeholder names must never be a prefix of another one (String.Replace is literal). Email reports cannot use it (Outlook ignores SVG and most CSS): they carry an inline-styled table band and a footer line with the same links. Logo files: `Private/Assets/PS365-logo.svg` (HTML) and `PS365-logo.png` (Excel).
- A function offering both `-ExportToExcel` and `-ExportToHtml` must accept both in the same call (two independent `if` blocks, not `if`/`elseif`), and returns the objects only when no export is requested.
- File lands in `$env:userprofile` (not `$env:temp`).
- Filename format: `yyyy-MM-dd_HHmmss-<FunctionSuffix>.xlsx`.
- `WorksheetName` mirrors the function suffix (e.g. `ExMailboxMaxSize`).
- Do **not** call `Invoke-Item` on the file.

### Result Collection
Always use `[System.Collections.Generic.List[PSCustomObject]]`, not plain arrays:
```powershell
[System.Collections.Generic.List[PSCustomObject]]$resultsArray = @()
$resultsArray.Add($object)
```

Use ordered PSCustomObject with consistent PascalCase property naming:
```powershell
$object = [PSCustomObject][ordered]@{
    UserPrincipalName = $user.UserPrincipalName
    DisplayName       = $user.DisplayName
    # Additional properties...
}
```

### Pipeline Functions (begin/process/end)
When a function accepts pipeline input and needs `-ExportToExcel`, accumulate in the `begin` block, collect in `process`, export/return in `end`:

```powershell
begin   { $resultsArray = [System.Collections.Generic.List[PSCustomObject]]@() }
process { $resultsArray.Add($result) }
end     { if ($ExportToExcel.IsPresent) { ... Export-Excel ... } else { return $resultsArray } }
```

### Console Output Colors
| Color  | Meaning                              |
|--------|--------------------------------------|
| Cyan   | Progress / informational messages    |
| Yellow | Warnings / items requiring attention |
| Green  | Success / completed operations       |
| Red    | Errors (use `Write-Error` instead when appropriate) |

### Encoding
Never use Unicode symbols or emoji (✓, ✗, ⚠, etc.) in PowerShell strings — they break compatibility with PowerShell 5.1 which uses a non-Unicode console encoding by default. Use plain ASCII alternatives instead (e.g. `OK`, `KO`, `WARNING`).

HTML strings (e.g. inside email bodies built with here-strings) are safe to use HTML entities instead of literal Unicode characters. Common equivalents:

| Symbol | HTML entity |
|--------|-------------|
| ✓ (tick / check mark) | `&#10003;` |
| ✗ (cross / X mark)    | `&#10007;` |
| ⚠ (warning)           | `&#9888;`  |
| ℹ (info)              | `&#8505;`  |
| → (right arrow)       | `&#8594;`  |

### Comment-Based Help
Every function requires `.SYNOPSIS`, `.DESCRIPTION`, `.PARAMETER` (each param), `.EXAMPLE` (at minimum one showing `-ExportToExcel`), and `.LINK` pointing to `https://ps365.clidsys.com/docs/commands/<FunctionName>`.

`.EXAMPLE` format: the command line is followed by a **blank line**, then the description. Never put the description on the line immediately after the command.

```powershell
.EXAMPLE
Get-ExMailboxMaxSize -Identity "user@contoso.com"

Retrieves the max send and receive size limits for the specified mailbox.

.EXAMPLE
Get-ExMailboxMaxSize -ExportToExcel

Exports results to an Excel file.
```

## Microsoft Graph Connection Pattern

```powershell
$isConnected = $null -ne (Get-MgContext -ErrorAction SilentlyContinue)
if ($ForceNewToken.IsPresent) {
    $null = Disconnect-MgGraph -ErrorAction SilentlyContinue
    $isConnected = $false
}
if (-not $isConnected) {
    $null = Connect-MgGraph -Scopes $permissionsNeeded -NoWelcome
}
```

## Graph Permission Check Pattern (MANDATORY)

Every function (new or modified) that calls Microsoft Graph (`Get-Mg*`, `New-Mg*`, `Set-Mg*`, `Update-Mg*`, `Remove-Mg*`, `Invoke-MgGraphRequest`) MUST verify the token scopes with the private helper `Test-MgGraphPermission` before its first Graph call. The check is blocking: on failure it writes an actionable warning (with the exact `Connect-MgGraph -Scopes` command) and the function returns. No bypass switch - do NOT add a `-NoPermissionCheck` / `-SkipPermissionCheck` parameter.

```powershell
$requiredScopes = @('Group.Read.All')   # scopes actually needed by the Graph calls below
if (-not (Test-MgGraphPermission -RequiredScopes $requiredScopes -CallerName $MyInvocation.MyCommand.Name)) {
    return
}
```

Rules:
- Place the check after early parameter validation and before the first Graph call. In `begin/process/end` functions, put it in `begin`.
- If the function already builds a scopes variable for `Connect-MgGraph` (e.g. `$permissionsNeeded`), reuse it and place the check AFTER the variable is fully built (including conditional `+=` additions). Do not maintain two scope lists.
- If the function has a `-RunFromAzureAutomation` switch, skip the check in that mode (Managed Identity uses fixed app-registration scopes, and `Private/` helpers are unavailable when the script is deployed standalone in a runbook):

```powershell
if (-not $RunFromAzureAutomation.IsPresent) {
    if (-not (Test-MgGraphPermission -RequiredScopes $requiredScopes -CallerName $MyInvocation.MyCommand.Name)) {
        return
    }
}
```

- Request least-privilege scopes: prefer `ReadBasic` over `Read` over `ReadWrite` when the actual Graph calls allow it, computing the scope dynamically from parameters when relevant (see `Get-MgBitlockerKeyInfo` / `Get-MgLAPSPassword`).
- `Test-MgGraphPermission` already accepts a stronger granted scope for a weaker requirement (`ReadBasic` < `Read` < `ReadWrite`): list only the minimal scopes, never add the stronger variants "just in case".
- When the Graph endpoint accepts several unrelated permissions (as listed in the Microsoft Graph docs), declare them as alternatives in a single entry separated by `|`: any one of them satisfies the requirement (e.g. `@('Policy.Read.All|Policy.ReadWrite.MobilityManagement')`).
- If some code paths perform no Graph call at all (e.g. an Exchange Online only mode), skip the check for those paths.
- Wrapper functions that only orchestrate other PS365 functions do not need their own check: the inner functions perform it.

## Error Handling Patterns

- Wrap `Import-Module` calls in `try/catch` blocks with `Write-Warning` for failures
- Use `-ErrorAction Stop` for critical operations that should halt execution
- Use `Write-Warning` instead of `Write-Error` for non-critical issues
- Handle API rate limiting and connection issues gracefully
- For bulk operations, continue processing other items when individual items fail

## Microsoft Graph API Patterns

- Only `Microsoft.Graph.Authentication` is used (`Connect-MgGraph`, `Get-MgContext`, `Disconnect-MgGraph`, `Invoke-MgGraphRequest`). Never call an SDK data cmdlet (`Get-MgUser`, `Get-MgGroup`, `Update-Mg*`...) and never import another `Microsoft.Graph.*` module.
- Read collections with the private helper `Invoke-MgGraphPagedRequest` (follows `@odata.nextLink`, retries 429, writes a non-terminating error that `-ErrorAction` controls); add `-FirstPageOnly` for a single page. Many requests at once: `Invoke-MgGraphBatchRequest`.
- Functions with `-RunFromAzureAutomation` and scriptblocks run in `ForEach-Object -Parallel` cannot see private helpers: call `Invoke-MgGraphRequest` directly there (see the `$getGraphItems` scriptblock in `Get-MgApplicationCredential`).
- Raw responses are camelCase PSCustomObjects with dates already converted to `[datetime]`; build output objects with explicit PascalCase properties.
- Advanced queries (`endswith`, `ne null`, `$search`, `$count`): header `ConsistencyLevel = 'eventual'` and `$count=true`
- Use `$select` to request only the needed fields, and URL-encode `$filter` values with `[System.Uri]::EscapeDataString()`
- Prefer a server-side `$filter` over `Where-Object` for performance

## User Filtering Patterns

- Filter guest users: `$users | Where-Object { $_.UserPrincipalName -notmatch '#EXT#' }`
- Filter by domain: `endswith(userPrincipalName,'domain.com') and not endswith(userPrincipalName,'#EXT#@domain.com')`
- Check for null values: `if ($null -eq $property) { $false } else { $property }`

## Date Handling Patterns

```powershell
if ($date -and $date -ne [datetime]::new(1601, 1, 1, 0, 0, 0, [DateTimeKind]::Utc)) {
    # Process valid date (Graph returns 1601-01-01 for "no date" instead of null)
}
```

## Performance Patterns

Use hashtables for lookups when processing large datasets:
```powershell
$lookupTable = @{}
$items | ForEach-Object { $lookupTable.Add($_.Id, $_.Property) }
```

## Conditional Logic Patterns

- Check connection status before performing operations
- Validate input parameters early in function execution
- Use consistent property checking: `if ($null -eq $property)`
- Handle optional features with feature flags (e.g. `IncludeExchangeDetails`, `IncludeSignInStats`)
- Support both single item and bulk operations in the same function

## Key Dependencies

| Module | Purpose |
|--------|---------|
| `ImportExcel` | Required — used by every `Export-Excel` call |
| `ExchangeOnlineManagement` | Exchange Online cmdlets (`Get-EXOMailbox`, `Get-MailboxStatistics`, etc.) |
| `Microsoft.Graph.Authentication` | Connection and `Invoke-MgGraphRequest` for every Entra ID, sign-in log, application and role call |