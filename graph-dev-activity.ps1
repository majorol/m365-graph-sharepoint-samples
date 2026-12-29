<#
  graph-dev-activity.ps1
  Real Microsoft Graph development work against your own tenant:
    Part 1: delegated Graph calls as the signed-in admin
    Part 2: registers an Entra app, grants it application permissions,
            and calls Graph with the app's own credentials (client credentials flow)

  Run in PowerShell 7 (or Windows PowerShell 5.1) as a tenant admin of your test tenant.
  Run it again over several days.
#>

$ErrorActionPreference = 'Stop'

# --- 0. Prerequisites ------------------------------------------------------
# Only the Authentication module is needed (the script uses Invoke-MgGraphRequest).
# Avoiding the full Microsoft.Graph meta-module prevents version-mismatch errors.
if (-not (Get-Module -ListAvailable Microsoft.Graph.Authentication)) {
    Install-Module Microsoft.Graph.Authentication -Scope CurrentUser -Force
}
Import-Module Microsoft.Graph.Authentication -Force
Write-Host "Microsoft.Graph.Authentication $((Get-Module Microsoft.Graph.Authentication).Version) loaded" -ForegroundColor Gray

# --- Part 1: delegated calls ----------------------------------------------
$scopes = @(
    'User.Read.All', 'Group.ReadWrite.All', 'Directory.Read.All',
    'Application.ReadWrite.All', 'AppRoleAssignment.ReadWrite.All'
)

# --- Login -----------------------------------------------------------------
Write-Host "`n=== Sign in to Microsoft Graph ===" -ForegroundColor Cyan

$tenant = Read-Host 'Tenant domain or ID (for example contoso.onmicrosoft.com)'
if ([string]::IsNullOrWhiteSpace($tenant)) { throw 'A tenant is required.' }

$expectedAccount = Read-Host 'Admin account you will sign in with (for example admin@contoso.onmicrosoft.com)'
if ([string]::IsNullOrWhiteSpace($expectedAccount)) { throw 'An admin account is required.' }

Write-Host "Sign-in method:  [1] Browser window (default)   [2] Device code (use if the browser fails)"
$method = Read-Host 'Choose 1 or 2'

# Start from a clean session so no old account is reused
try { Disconnect-MgGraph | Out-Null } catch { }

if ($method -eq '2') {
    Write-Host 'Follow the device code instructions below...' -ForegroundColor Yellow
    Connect-MgGraph -TenantId $tenant -Scopes $scopes -UseDeviceCode -NoWelcome
} else {
    Write-Host "A browser window will open. Sign in as $expectedAccount and approve the permissions." -ForegroundColor Yellow
    Connect-MgGraph -TenantId $tenant -Scopes $scopes -NoWelcome
}

$ctx = Get-MgContext
if (-not $ctx) { throw 'Sign-in failed or was cancelled.' }
Write-Host "Connected to tenant $($ctx.TenantId) as $($ctx.Account)" -ForegroundColor Green

# Make sure the right account was used
if ($ctx.Account -ne $expectedAccount) {
    Write-Host "You signed in as '$($ctx.Account)' but expected '$expectedAccount'." -ForegroundColor Red
    $go = Read-Host 'Continue anyway? (y/N)'
    if ($go -notmatch '^[yY]') { Disconnect-MgGraph | Out-Null; throw 'Stopped. Run the script again and sign in with the correct account.' }
}

# Check the account has a role that can register apps and grant consent
try {
    $myRoles = (Invoke-MgGraphRequest GET 'https://graph.microsoft.com/v1.0/me/memberOf/microsoft.graph.directoryRole').value.displayName
    Write-Host "Your directory roles: $($myRoles -join ', ')" -ForegroundColor Gray
    $okRoles = 'Global Administrator', 'Application Administrator', 'Cloud Application Administrator'
    if (-not ($myRoles | Where-Object { $_ -in $okRoles })) {
        Write-Host 'Warning: no Global/Application Administrator role found. Part 2 (app registration and consent) will likely fail.' -ForegroundColor Yellow
        Write-Host '(Roles you only hold as PIM-eligible are not shown until activated.)' -ForegroundColor Yellow
        $go = Read-Host 'Continue anyway? (y/N)'
        if ($go -notmatch '^[yY]') { Disconnect-MgGraph | Out-Null; throw 'Stopped. Assign the role in Entra and run again.' }
    }
} catch {
    if ($_.Exception.Message -like 'Stopped*') { throw }
    Write-Host "Could not check roles: $($_.Exception.Message)" -ForegroundColor Yellow
}

function Try-Graph($label, [scriptblock]$block) {
    try   { $r = & $block; Write-Host "[ok]   $label" -ForegroundColor Green; $r }
    catch { Write-Host "[skip] $label : $($_.Exception.Message)" -ForegroundColor Yellow }
}

Try-Graph 'Organization'      { Invoke-MgGraphRequest GET 'https://graph.microsoft.com/v1.0/organization' }
Try-Graph 'Domains'           { Invoke-MgGraphRequest GET 'https://graph.microsoft.com/v1.0/domains' }
Try-Graph 'Subscribed SKUs'   { Invoke-MgGraphRequest GET 'https://graph.microsoft.com/v1.0/subscribedSkus' }
Try-Graph 'Users'             { Invoke-MgGraphRequest GET 'https://graph.microsoft.com/v1.0/users?$select=displayName,userPrincipalName,onPremisesSyncEnabled' }
Try-Graph 'Groups'            { Invoke-MgGraphRequest GET 'https://graph.microsoft.com/v1.0/groups?$select=displayName,groupTypes' }
Try-Graph 'Directory roles'   { Invoke-MgGraphRequest GET 'https://graph.microsoft.com/v1.0/directoryRoles' }
Try-Graph 'Applications'      { Invoke-MgGraphRequest GET 'https://graph.microsoft.com/v1.0/applications?$select=displayName,appId' }

# Write operation: create (or reuse) a test group and add yourself to it
$groupName = 'dev-activity-test'
Try-Graph "Create/reuse group '$groupName'" {
    $existing = (Invoke-MgGraphRequest GET "https://graph.microsoft.com/v1.0/groups?`$filter=displayName eq '$groupName'").value
    if (-not $existing) {
        $body = @{
            displayName     = $groupName
            mailEnabled     = $false
            mailNickname    = $groupName
            securityEnabled = $true
        } | ConvertTo-Json
        Invoke-MgGraphRequest POST 'https://graph.microsoft.com/v1.0/groups' -Body $body -ContentType 'application/json'
    } else { $existing[0] }
}

# --- Part 2: app registration + app-only (client credentials) calls --------
$appName = 'dev-activity-graph-app'

$app = (Invoke-MgGraphRequest GET "https://graph.microsoft.com/v1.0/applications?`$filter=displayName eq '$appName'").value | Select-Object -First 1
if (-not $app) {
    $app = Invoke-MgGraphRequest POST 'https://graph.microsoft.com/v1.0/applications' `
        -Body (@{ displayName = $appName; signInAudience = 'AzureADMyOrg' } | ConvertTo-Json) `
        -ContentType 'application/json'
    Write-Host "Created app registration: $($app.appId)" -ForegroundColor Green
} else {
    Write-Host "Reusing app registration: $($app.appId)" -ForegroundColor Green
}

# Service principal for the app
$sp = (Invoke-MgGraphRequest GET "https://graph.microsoft.com/v1.0/servicePrincipals?`$filter=appId eq '$($app.appId)'").value | Select-Object -First 1
if (-not $sp) {
    $sp = Invoke-MgGraphRequest POST 'https://graph.microsoft.com/v1.0/servicePrincipals' `
        -Body (@{ appId = $app.appId } | ConvertTo-Json) -ContentType 'application/json'
}

# Look up Microsoft Graph's own service principal and the app roles we want
$graphSp = (Invoke-MgGraphRequest GET "https://graph.microsoft.com/v1.0/servicePrincipals?`$filter=appId eq '00000003-0000-0000-c000-000000000000'").value[0]
$wanted  = 'User.Read.All', 'Group.Read.All', 'Directory.Read.All'
$roles   = $graphSp.appRoles | Where-Object { $_.value -in $wanted -and $_.allowedMemberTypes -contains 'Application' }

# Declare the permissions on the app, then grant admin consent
$resourceAccess = @($roles | ForEach-Object { @{ id = $_.id; type = 'Role' } })
Invoke-MgGraphRequest PATCH "https://graph.microsoft.com/v1.0/applications/$($app.id)" `
    -Body (@{ requiredResourceAccess = @(@{ resourceAppId = $graphSp.appId; resourceAccess = $resourceAccess }) } | ConvertTo-Json -Depth 5) `
    -ContentType 'application/json'

$assigned = (Invoke-MgGraphRequest GET "https://graph.microsoft.com/v1.0/servicePrincipals/$($sp.id)/appRoleAssignments").value.appRoleId
foreach ($role in $roles) {
    if ($role.id -notin $assigned) {
        Invoke-MgGraphRequest POST "https://graph.microsoft.com/v1.0/servicePrincipals/$($sp.id)/appRoleAssignments" `
            -Body (@{ principalId = $sp.id; resourceId = $graphSp.id; appRoleId = $role.id } | ConvertTo-Json) `
            -ContentType 'application/json' | Out-Null
        Write-Host "Granted $($role.value)" -ForegroundColor Green
    }
}

# Client secret (shown once, kept only in memory; this script does not save it)
$secret = Invoke-MgGraphRequest POST "https://graph.microsoft.com/v1.0/applications/$($app.id)/addPassword" `
    -Body (@{ passwordCredential = @{ displayName = 'dev-activity'; endDateTime = (Get-Date).AddDays(30).ToUniversalTime().ToString('o') } } | ConvertTo-Json -Depth 4) `
    -ContentType 'application/json'

Write-Host 'Waiting 45 seconds for consent to propagate...'
Start-Sleep -Seconds 45

# Get an app-only token and call Graph without any signed-in user
$tokenBody = @{
    client_id     = $app.appId
    client_secret = $secret.secretText
    scope         = 'https://graph.microsoft.com/.default'
    grant_type    = 'client_credentials'
}
$token = $null
for ($i = 1; $i -le 5 -and -not $token; $i++) {
    try {
        $token = (Invoke-RestMethod -Method Post -Uri "https://login.microsoftonline.com/$($ctx.TenantId)/oauth2/v2.0/token" -Body $tokenBody).access_token
    } catch {
        Write-Host "Token attempt $i failed, retrying in 20s..." -ForegroundColor Yellow
        Start-Sleep -Seconds 20
    }
}
if (-not $token) { throw 'Could not obtain an app-only token.' }

$headers = @{ Authorization = "Bearer $token" }
foreach ($endpoint in 'users?$select=displayName,userPrincipalName', 'groups?$select=displayName', 'organization') {
    $result = Invoke-RestMethod -Headers $headers -Uri "https://graph.microsoft.com/v1.0/$endpoint"
    Write-Host "[app-only ok] $endpoint -> $($result.value.Count) item(s)" -ForegroundColor Cyan
}

Write-Host "`nDone. Run again over the next days; it reuses the app and group." -ForegroundColor Green
