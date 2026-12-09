<#
.SYNOPSIS
  Creates the Microsoft Entra ID app registration for Johnny Bravo SharePoint Cost Management.

.DESCRIPTION
  - Public client (desktop app) with redirect URI http://localhost, single tenant.
  - Delegated permissions: Microsoft Graph User.Read, Sites.Read.All, Reports.Read.All,
    Group.Read.All and Mail.Send (for e-mail alerts); SharePoint AllSites.FullControl.
  - Grants admin consent for those delegated permissions.
  - Requires user assignment and assigns the app to the given users (by default: you), so only
    those accounts can sign in to it.

  The app only acts as the signed-in user: what someone can see and change is still limited by
  their own roles (SharePoint Administrator, site collection admin, Reports Reader).

  Run as Global Administrator, or as Cloud Application Administrator plus Privileged Role
  Administrator (needed to grant consent). Needs the Microsoft.Graph PowerShell module:
    Install-Module Microsoft.Graph -Scope CurrentUser

.PARAMETER TenantId
  Tenant ID or domain, for example fre365.onmicrosoft.com.

.PARAMETER AssignTo
  User principal names that may use the app. Defaults to the account that runs this script.

.PARAMETER NoMail
  Leave out Mail.Send (no e-mail alerts).

.EXAMPLE
  ./New-AppRegistration.ps1 -TenantId fre365.onmicrosoft.com -AssignTo john@funda.nl, it-admin@funda.nl
#>
[CmdletBinding()]
param(
  [Parameter(Mandatory = $true)][string]$TenantId,
  [string]$DisplayName = 'Johnny Bravo SharePoint Cost Management',
  [string[]]$AssignTo,
  [switch]$NoMail
)

$ErrorActionPreference = 'Stop'
Import-Module Microsoft.Graph.Applications -ErrorAction Stop
Import-Module Microsoft.Graph.Identity.SignIns -ErrorAction Stop
Import-Module Microsoft.Graph.Users -ErrorAction Stop

Connect-MgGraph -TenantId $TenantId -NoWelcome -Scopes @(
  'Application.ReadWrite.All',
  'DelegatedPermissionGrant.ReadWrite.All',
  'AppRoleAssignment.ReadWrite.All',
  'User.Read.All'
)

$graphAppId = '00000003-0000-0000-c000-000000000000'   # Microsoft Graph
$spoAppId   = '00000003-0000-0ff1-ce00-000000000000'   # Office 365 SharePoint Online

$graphSp = Get-MgServicePrincipal -Filter "appId eq '$graphAppId'"
$spoSp   = Get-MgServicePrincipal -Filter "appId eq '$spoAppId'"
if (-not $spoSp) { throw 'The SharePoint Online service principal was not found in this tenant.' }

function Get-ScopeId($sp, [string]$name) {
  $id = ($sp.Oauth2PermissionScopes | Where-Object { $_.Value -eq $name }).Id
  if (-not $id) { throw "Delegated permission $name not found on $($sp.DisplayName)." }
  return $id
}

$graphScopes = @('User.Read', 'Sites.Read.All', 'Reports.Read.All', 'Group.Read.All')
if (-not $NoMail) { $graphScopes += 'Mail.Send' }
$spoScopes = @('AllSites.FullControl')

$required = @(
  @{ ResourceAppId = $graphAppId; ResourceAccess = @($graphScopes | ForEach-Object { @{ Id = (Get-ScopeId $graphSp $_); Type = 'Scope' } }) },
  @{ ResourceAppId = $spoAppId;   ResourceAccess = @($spoScopes   | ForEach-Object { @{ Id = (Get-ScopeId $spoSp $_);   Type = 'Scope' } }) }
)

Write-Host "Creating app registration '$DisplayName'..."
$app = New-MgApplication -DisplayName $DisplayName `
  -SignInAudience 'AzureADMyOrg' `
  -IsFallbackPublicClient `
  -PublicClient @{ RedirectUris = @('http://localhost') } `
  -RequiredResourceAccess $required `
  -Notes 'Desktop app that reports and manages SharePoint Online, OneDrive, Teams and Microsoft 365 Groups storage. Delegated permissions only.'

$sp = New-MgServicePrincipal -AppId $app.AppId -AppRoleAssignmentRequired:$true -Tags @('WindowsAzureActiveDirectoryIntegratedApp')

Write-Host 'Granting admin consent...'
New-MgOauth2PermissionGrant -BodyParameter @{ ClientId = $sp.Id; ConsentType = 'AllPrincipals'; ResourceId = $graphSp.Id; Scope = ($graphScopes -join ' ') } | Out-Null
New-MgOauth2PermissionGrant -BodyParameter @{ ClientId = $sp.Id; ConsentType = 'AllPrincipals'; ResourceId = $spoSp.Id;   Scope = ($spoScopes -join ' ') } | Out-Null

if (-not $AssignTo -or $AssignTo.Count -eq 0) { $AssignTo = @((Get-MgContext).Account) }
foreach ($upn in $AssignTo) {
  $user = Get-MgUser -UserId $upn
  New-MgServicePrincipalAppRoleAssignedTo -ServicePrincipalId $sp.Id -PrincipalId $user.Id -ResourceId $sp.Id -AppRoleId ([Guid]::Empty) | Out-Null
  Write-Host "Assigned to $upn"
}

$tenant = (Get-MgContext).TenantId
Write-Host ''
Write-Host 'Done. Enter these values in the app under Settings:' -ForegroundColor Green
Write-Host "  Application (client) ID : $($app.AppId)"
Write-Host "  Tenant ID               : $tenant"
Write-Host ''
Write-Host 'Users who need tenant-wide data also need the SharePoint Administrator role (or Reports Reader for read-only reports).'
