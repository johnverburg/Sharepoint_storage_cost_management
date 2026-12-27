<#
.SYNOPSIS
  Sets up app-only (certificate) sign-in for Johnny Bravo SharePoint Cost Management.

.DESCRIPTION
  - Creates an app registration, or adds to an existing one (-ClientId).
  - Uploads the certificate (.cer) that the app created under Settings > App-only.
  - Adds APPLICATION permissions and grants admin consent:
      SharePoint  Sites.FullControl.All   (tenant admin API, libraries, versions, recycle bins)
      Graph       Sites.Read.All, Reports.Read.All, Group.Read.All
      Graph       Mail.Send               (only with -IncludeMail, for e-mail alerts)
  App-only means the app acts as itself, for the whole tenant. Keep the certificate on managed
  devices only. Mail.Send as an application permission can send as any mailbox: limit it with an
  Exchange Online RBAC for Applications scope or application access policy.

  Run as Global Administrator, or Cloud Application Administrator + Privileged Role
  Administrator. Needs: Install-Module Microsoft.Graph -Scope CurrentUser

.EXAMPLE
  ./New-AppOnlyRegistration.ps1 -TenantId fre365.onmicrosoft.com -CertificatePath ./Johnny-Bravo-SharePoint-Cost-Management.cer
.EXAMPLE
  ./New-AppOnlyRegistration.ps1 -TenantId fre365.onmicrosoft.com -CertificatePath ./cert.cer -ClientId 00000000-0000-0000-0000-000000000000 -IncludeMail
#>
[CmdletBinding()]
param(
  [Parameter(Mandatory = $true)][string]$TenantId,
  [Parameter(Mandatory = $true)][string]$CertificatePath,
  [string]$ClientId,
  [string]$DisplayName = 'Johnny Bravo SharePoint Cost Management (app-only)',
  [switch]$IncludeMail
)

$ErrorActionPreference = 'Stop'
Import-Module Microsoft.Graph.Applications -ErrorAction Stop

Connect-MgGraph -TenantId $TenantId -NoWelcome -Scopes @('Application.ReadWrite.All', 'AppRoleAssignment.ReadWrite.All')

$graphSp = Get-MgServicePrincipal -Filter "appId eq '00000003-0000-0000-c000-000000000000'"
$spoSp   = Get-MgServicePrincipal -Filter "appId eq '00000003-0000-0ff1-ce00-000000000000'"

function Get-RoleId($sp, [string]$name) {
  $id = ($sp.AppRoles | Where-Object { $_.Value -eq $name -and $_.AllowedMemberTypes -contains 'Application' }).Id
  if (-not $id) { throw "Application permission $name not found on $($sp.DisplayName)." }
  return $id
}

$graphRoles = @('Sites.Read.All', 'Reports.Read.All', 'Group.Read.All')
if ($IncludeMail) { $graphRoles += 'Mail.Send' }
$spoRoles = @('Sites.FullControl.All')

# certificate
$certFile = Resolve-Path $CertificatePath
$cert = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2 -ArgumentList $certFile.Path
$newKey = @{
  Type = 'AsymmetricX509Cert'; Usage = 'Verify'; Key = $cert.RawData
  DisplayName = "CN=$($cert.GetNameInfo('SimpleName', $false))"
  StartDateTime = $cert.NotBefore.ToUniversalTime(); EndDateTime = $cert.NotAfter.ToUniversalTime()
}

if ($ClientId) {
  $app = Get-MgApplication -Filter "appId eq '$ClientId'"
  if (-not $app) { throw "No app registration with client ID $ClientId." }
  Write-Host "Adding to app registration '$($app.DisplayName)'..."
} else {
  Write-Host "Creating app registration '$DisplayName'..."
  $app = New-MgApplication -DisplayName $DisplayName -SignInAudience 'AzureADMyOrg' `
    -Notes 'App-only (certificate) access for Johnny Bravo SharePoint Cost Management.'
}

# keep existing certificates (Graph matches them by KeyId), add the new one unless it is already there
$keys = @($app.KeyCredentials | ForEach-Object { @{ KeyId = $_.KeyId; Type = $_.Type; Usage = $_.Usage; DisplayName = $_.DisplayName; StartDateTime = $_.StartDateTime; EndDateTime = $_.EndDateTime } })
$thumb = $cert.Thumbprint
$already = $app.KeyCredentials | Where-Object { $_.CustomKeyIdentifier -and ([Convert]::ToHexString($_.CustomKeyIdentifier) -eq $thumb) }
$addCert = -not $already
if ($addCert) { $keys += $newKey }

# application permissions on the registration (keeps what is already there)
$rra = @{}
foreach ($r in $app.RequiredResourceAccess) { $rra[$r.ResourceAppId] = @($r.ResourceAccess | ForEach-Object { @{ Id = $_.Id; Type = $_.Type } }) }
function Add-Access($resourceAppId, $ids) {
  if (-not $rra.ContainsKey($resourceAppId)) { $rra[$resourceAppId] = @() }
  foreach ($id in $ids) { if (-not ($rra[$resourceAppId] | Where-Object { $_.Id -eq $id -and $_.Type -eq 'Role' })) { $rra[$resourceAppId] += @{ Id = $id; Type = 'Role' } } }
}
$graphIds = $graphRoles | ForEach-Object { Get-RoleId $graphSp $_ }
$spoIds   = $spoRoles   | ForEach-Object { Get-RoleId $spoSp $_ }
Add-Access $graphSp.AppId $graphIds
Add-Access $spoSp.AppId $spoIds
$required = $rra.GetEnumerator() | ForEach-Object { @{ ResourceAppId = $_.Key; ResourceAccess = $_.Value } }

Update-MgApplication -ApplicationId $app.Id -RequiredResourceAccess $required
if ($addCert) {
  try {
    Update-MgApplication -ApplicationId $app.Id -KeyCredentials $keys
  } catch {
    Write-Warning "Could not add the certificate automatically ($($_.Exception.Message)). Upload $($certFile.Path) by hand: Entra admin centre > App registrations > the app > Certificates & secrets > Certificates > Upload certificate."
  }
}

$sp = Get-MgServicePrincipal -Filter "appId eq '$($app.AppId)'"
if (-not $sp) { $sp = New-MgServicePrincipal -AppId $app.AppId }

Write-Host 'Granting admin consent for the application permissions...'
$existing = Get-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $sp.Id -All
function Grant($resourceSp, $roleId) {
  if ($existing | Where-Object { $_.ResourceId -eq $resourceSp.Id -and $_.AppRoleId -eq $roleId }) { return }
  New-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $sp.Id -PrincipalId $sp.Id -ResourceId $resourceSp.Id -AppRoleId $roleId | Out-Null
}
foreach ($id in $graphIds) { Grant $graphSp $id }
foreach ($id in $spoIds) { Grant $spoSp $id }

Write-Host ''
Write-Host 'Done. In the app: Settings > Sign in as: App-only (certificate)' -ForegroundColor Green
Write-Host "  Application (client) ID : $($app.AppId)"
Write-Host "  Tenant ID               : $((Get-MgContext).TenantId)"
Write-Host "  Certificate thumbprint  : $thumb (valid until $($cert.NotAfter.ToString('yyyy-MM-dd')))"
