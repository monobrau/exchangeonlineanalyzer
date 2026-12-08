<#
.SYNOPSIS
    Creates an Entra app registration for Graph security investigation reports (app-only) and grants admin consent.
.DESCRIPTION
    Creates app "River Run Security Investigator" with permissions for inbox rules, audit logs, sign-in logs,
    Conditional Access, app registrations, organization read (tenant display name via GET /organization), reports,
    SharePoint, security alerts, MFA, and web-runner containment writes (User.RevokeSessions.All,
    User.EnableDisableAccount.All, UserAuthenticationMethod.ReadWrite.All, Device.ReadWrite.All,
    Application.ReadWrite.All, User-PasswordProfile.ReadWrite.All, DelegatedPermissionGrant.ReadWrite.All,
    RoleManagement.ReadWrite.Directory, GroupMember.ReadWrite.All, DeviceManagementManagedDevices.ReadWrite.All,
    DeviceManagementManagedDevices.PrivilegedOperations.All). Saves to WCM when -SaveToWCM.
    Use -UpdateExisting to add missing application permissions and admin-consent them on the
    current River Run Security Investigator app (or the WCM ClientId for this tenant) without
    rotating the client secret. Create mode still prompts: Update scopes / Replace / Cancel.
    Use -ReplaceExisting to delete the current app and create a new secret without a console prompt.
    Requires: Application.ReadWrite.All, AppRoleAssignment.ReadWrite.All, Organization.Read.All (admin).
.PARAMETER SaveToWCM
    Save TenantId, ClientId, ClientSecret to Windows Credential Manager for this tenant.
    Requires: Install-Module CredentialManager
.PARAMETER TenantId
    Optional. If set, passed to Connect-MgGraph for tenant-scoped sign-in.
.PARAMETER UseDeviceCode
    Use device code sign-in instead of the default interactive/WAM flow.
.PARAMETER UpdateExisting
    Patch requiredResourceAccess and grant missing app-role assignments. Does not create a
    new secret or rewrite WCM. After it finishes, run Graph Auth again for a new token.
.PARAMETER ReplaceExisting
    Delete the existing River Run Security Investigator app in this tenant, then create a
    new app and client secret and save them to WCM.
.EXAMPLE
    .\New-GraphInboxRulesApp.ps1 -SaveToWCM
.EXAMPLE
    .\New-GraphInboxRulesApp.ps1 -SaveToWCM -TenantId "xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx"
#>

#Requires -Version 5.1

param(
    [switch]$SaveToWCM = $false,
    [string]$TenantId = $null,
    [switch]$UseDeviceCode = $false,
    [switch]$UpdateExisting = $false,
    [switch]$ReplaceExisting = $false,
    [string]$LoginHint = $null,
    [string]$RecordUid = $null
)

$ErrorActionPreference = 'Stop'
$projectRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
# Optional EOA_GRAPH_APP_JOB_ID (GUID) isolates result/log files when multiple browsers create apps in parallel.
$graphAppJobId = [string]$env:EOA_GRAPH_APP_JOB_ID
if ($graphAppJobId -and $graphAppJobId -match '^[0-9a-fA-F]{8}(?:-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}$') {
    $jobToken = $graphAppJobId.ToLowerInvariant()
    $resultPath = Join-Path $env:TEMP "EOA-GraphAppCreate-$jobToken-result.json"
    $script:graphAppCreateTranscriptPath = Join-Path $env:TEMP "EOA-GraphAppCreate-$jobToken-last.log"
} else {
    $resultPath = Join-Path $env:TEMP 'EOA-GraphAppCreate-result.json'
    $script:graphAppCreateTranscriptPath = Join-Path $env:TEMP 'EOA-GraphAppCreate-last.log'
}
$script:graphAppCreateTenantId = $null
$script:graphAppCreateTenantDisplayName = $null
$script:graphAppCreateClientId = $null
$script:graphAppCreateScriptError = $null
$script:graphAppCreateWcmSaved = $false
$script:graphAppCreateWcmError = $null
$script:graphAppCreateUpdatedExisting = $false
$script:graphAppCreateRolesGranted = 0
$script:graphAppCreateRolesAlready = 0
$script:graphAppCreateRolesFailed = 0
$script:graphAppCreateReplaced = $false

function Write-GraphAppCreateResultFile {
    try {
        @{
            TenantId          = $script:graphAppCreateTenantId
            TenantDisplayName = $script:graphAppCreateTenantDisplayName
            ClientId          = $script:graphAppCreateClientId
            WcmSaved          = [bool]$script:graphAppCreateWcmSaved
            WcmError          = $script:graphAppCreateWcmError
            UpdatedExisting   = [bool]$script:graphAppCreateUpdatedExisting
            RolesGranted      = [int]$script:graphAppCreateRolesGranted
            RolesAlready      = [int]$script:graphAppCreateRolesAlready
            RolesFailed       = [int]$script:graphAppCreateRolesFailed
            ScriptError       = $script:graphAppCreateScriptError
            Replaced          = [bool]$script:graphAppCreateReplaced
            Timestamp         = (Get-Date).ToString('o')
        } | ConvertTo-Json | Set-Content -Path $resultPath -Encoding UTF8 -Force
    } catch {
        Write-Warning "Could not write result file $resultPath : $($_.Exception.Message)"
    }
}

function Ensure-TransportDataPlatformServicePrincipal {
    # Microsoft-managed app required before Graph messageTraces will authorize (see Graph message trace onboarding).
    $tdpAppId = '8bd644d1-64a1-4d4b-ae52-2e0cbf64e373'
    try {
        $existing = @(Get-MgServicePrincipal -Filter "appId eq '$tdpAppId'" -ErrorAction SilentlyContinue)
        if ($existing.Count -gt 0) {
            Write-Host "Transport Data Platform service principal already present (Graph message trace)." -ForegroundColor DarkGray
            return
        }
    } catch { }
    try {
        New-MgServicePrincipal -AppId $tdpAppId -ErrorAction Stop | Out-Null
        Write-Host "Provisioned Transport Data Platform service principal (required for Graph messageTraces). Propagation can take a few hours." -ForegroundColor Green
    } catch {
        $msg = $_.Exception.Message
        if ($msg -match 'already|ObjectConflict|duplicate|being provisioned') {
            Write-Host "Transport Data Platform service principal already present." -ForegroundColor DarkGray
        } else {
            Write-Warning "Could not provision Transport Data Platform SP ($tdpAppId): $msg"
        }
    }
}

function Resolve-GraphAppCreateModuleVersion {
    <#
    .SYNOPSIS
        Highest version where required Graph submodules are all installed (avoids Auth 2.37 + Applications 2.36 mismatch).
    #>
    $required = @('Microsoft.Graph.Authentication', 'Microsoft.Graph.Applications')
    $candidates = @(Get-Module -ListAvailable -Name Microsoft.Graph.Authentication | Sort-Object Version -Descending)
    if ($candidates.Count -eq 0) {
        throw "Microsoft Graph PowerShell SDK not installed. In pwsh run: Install-Module Microsoft.Graph -Scope CurrentUser -Force"
    }
    foreach ($c in $candidates) {
        $ver = $c.Version
        $ok = $true
        foreach ($name in $required) {
            if (-not (Get-Module -ListAvailable -Name $name | Where-Object { $_.Version -eq $ver })) {
                $ok = $false
                break
            }
        }
        if ($ok) { return $ver }
    }
    $latestAuth = $candidates[0].Version
    throw @"
Microsoft Graph submodules are out of sync (e.g. Authentication $latestAuth but Applications not installed at that version).
In pwsh run: Update-Module Microsoft.Graph* -Scope CurrentUser -Force
"@
}

function Import-GraphAppCreateModuleStack {
    <#
    .SYNOPSIS
        Loads only missing Graph submodules needed for app registration (same version). Skips Import-Module when already loaded.
    #>
    $previousAutoLoad = $PSModuleAutoloadingPreference
    $PSModuleAutoloadingPreference = 'None'

    try {
        $ver = Resolve-GraphAppCreateModuleVersion
        $stack = [System.Collections.Generic.List[string]]::new()
        [void]$stack.Add('Microsoft.Graph.Authentication')
        [void]$stack.Add('Microsoft.Graph.Applications')
        if (Get-Module -ListAvailable -Name Microsoft.Graph.Identity.DirectoryManagement | Where-Object { $_.Version -eq $ver }) {
            [void]$stack.Add('Microsoft.Graph.Identity.DirectoryManagement')
        }

        $loaded = @(Get-Module -Name $stack -ErrorAction SilentlyContinue)
        $wrongVersion = @($loaded | Where-Object { $_.Version -ne $ver })
        if ($wrongVersion.Count -gt 0) {
            Write-Host "Reloading Graph modules (version mismatch)..." -ForegroundColor Gray
            foreach ($m in $loaded) {
                Remove-Module -Name $m.Name -Force -ErrorAction SilentlyContinue
            }
        }

        $toImport = [System.Collections.Generic.List[string]]::new()
        foreach ($name in $stack) {
            $m = Get-Module -Name $name -ErrorAction SilentlyContinue
            if ($m -and $m.Version -eq $ver) { continue }
            [void]$toImport.Add($name)
        }

        if ($toImport.Count -eq 0) {
            Write-Host "Graph modules already loaded (version $ver)." -ForegroundColor Gray
            return
        }

        Write-Host "Loading Graph modules for app create (version $ver)..." -ForegroundColor Gray
        foreach ($name in $toImport) {
            Write-Host "  $name" -ForegroundColor DarkGray
            Import-Module $name -RequiredVersion $ver -ErrorAction Stop
        }
    }
    finally {
        $PSModuleAutoloadingPreference = $previousAutoLoad
    }
}

try {
    Start-Transcript -Path $script:graphAppCreateTranscriptPath -Force -ErrorAction SilentlyContinue | Out-Null
} catch { }

try {
if ($UpdateExisting) {
    Write-Host "`n=== Update Graph App scopes ===" -ForegroundColor Cyan
    Write-Host "Complete browser sign-in. This adds missing application permissions on the existing app and does not rotate the secret." -ForegroundColor Yellow
} else {
    Write-Host "`n=== Create Graph Inbox Rules App ===" -ForegroundColor Cyan
    Write-Host "Complete browser sign-in and answer the prompts below. Do not close this window until you see 'App Created' or an error." -ForegroundColor Yellow
}
Import-GraphAppCreateModuleStack

$guidPattern = '^[0-9a-fA-F]{8}-([0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}$'
$resolvedTenantId = $null
if ($TenantId -and $TenantId.Trim() -notmatch $guidPattern) {
    throw "Invalid -TenantId: expected a directory GUID."
}
if ($TenantId -and $TenantId.Trim() -match $guidPattern) {
    $resolvedTenantId = $TenantId.Trim()
    Write-Host "Using -TenantId: $resolvedTenantId" -ForegroundColor Gray
}

$scopes = @('Application.ReadWrite.All', 'AppRoleAssignment.ReadWrite.All', 'Organization.Read.All')

# Graph 2.37 uses the Windows account broker unless the broker is disabled here.
# The broker can report a blank "InteractiveBrowserCredential authentication failed" after sign-in.
$env:MSAL_FORCE_WAM = '0'
$env:AZURE_IDENTITY_DISABLE_BROKER = 'true'
$env:MSAL_DISABLE_BROKER = '1'
$env:MSAL_EXPERIMENTAL_DISABLE_BROKER = '1'

# Isolated MSAL cache for this run (do not call Disconnect-MgGraph / GraphSession here - loading those
# assemblies before Connect-MgGraph causes "assembly already loaded" version conflicts in pwsh).
$authCacheDir = Join-Path $env:TEMP "EOA_GraphAppCreate_$(Get-Date -Format 'yyyyMMdd_HHmmss')"
try {
    if (Test-Path $authCacheDir) { Remove-Item -Path $authCacheDir -Recurse -Force -ErrorAction SilentlyContinue }
    New-Item -ItemType Directory -Path $authCacheDir -Force -ErrorAction Stop | Out-Null
    $env:MSAL_CACHE_DIR = $authCacheDir
    $env:IDENTITY_SERVICE_CACHE_DIR = $authCacheDir
} catch {}
try {
    $graphCache = Join-Path $env:LOCALAPPDATA "Microsoft\Graph"
    if (Test-Path $graphCache) { Get-ChildItem -Path $graphCache -Recurse -File -ErrorAction SilentlyContinue | Remove-Item -Force -ErrorAction SilentlyContinue }
} catch {}
try {
    $defaultMsalCache = Join-Path $env:LOCALAPPDATA ".IdentityService"
    if (Test-Path $defaultMsalCache) {
        Get-ChildItem -Path $defaultMsalCache -Recurse -File -ErrorAction SilentlyContinue | Remove-Item -Force -ErrorAction SilentlyContinue
    }
} catch {}

function Get-GraphKeeperSilentToken {
    param([string[]]$Scopes, [string]$TenantId, [string]$LoginHint, [string]$RecordUid)
    Import-Module (Join-Path $projectRoot 'Modules\KeeperClientLogin.psm1') -Force
    $uid = [string]$RecordUid
    if (-not $uid) {
        $indexPath = Join-Path $projectRoot 'web-runner\keeper-vault.index.json'
        $index = Get-Content -LiteralPath $indexPath -Raw -Encoding UTF8 | ConvertFrom-Json
        foreach ($row in @($index.records)) {
            $totpOk = $true
            if ($row.PSObject.Properties['hasTotp']) { $totpOk = [bool]$row.hasTotp }
            if ([string]$row.login -eq $LoginHint -and $row.hasPassword -and $totpOk) { $uid = [string]$row.uid; break }
        }
    }
    if (-not $uid) { throw 'Keeper has no authenticator code for this sign-in account.' }
    return Get-KeeperMicrosoftToken -RecordUid $uid -Login $LoginHint -Scopes $Scopes -TenantId $TenantId
}

function Connect-GraphWithScopes {
    param([string[]]$Scopes, [string]$TenantId, [string]$LoginHint, [string]$RecordUid, [switch]$UseDeviceCode)

    $connectParams = @{
        Scopes       = $Scopes
        ContextScope = 'Process'
        NoWelcome    = $true
        ErrorAction  = 'Stop'
    }
    if ($UseDeviceCode) { $connectParams.UseDeviceCode = $true }
    if ($TenantId)      { $connectParams.TenantId = $TenantId }
    else                { $connectParams.Audience = 'organizations' }
    if ($LoginHint -and $LoginHint -match '@') {
        if (-not $UseDeviceCode) {
            Write-Host 'Signing in with the Keeper account and authenticator code.' -ForegroundColor Cyan
            $accessToken = Get-GraphKeeperSilentToken -Scopes $Scopes -TenantId $TenantId -LoginHint $LoginHint.Trim() -RecordUid $RecordUid
            $secure = ConvertTo-SecureString $accessToken -AsPlainText -Force
            $accessToken = $null
            Connect-MgGraph -AccessToken $secure -NoWelcome -ErrorAction Stop
            return
        }
    }

    if ($UseDeviceCode -and $env:EOA_GRAPH_APP_DEVICE_FILE -and (Test-Path -LiteralPath $env:EOA_GRAPH_APP_DEVICE_FILE)) {
        $pending = Get-Content -LiteralPath $env:EOA_GRAPH_APP_DEVICE_FILE -Raw | ConvertFrom-Json
        $code = [string]$pending.user_code
        $url = if ($pending.verification_uri) { [string]$pending.verification_uri } else { 'https://login.microsoft.com/device' }
        Write-Host "To sign in, use a web browser to open the page $url and enter the code $code to authenticate."
        $interval = 5
        if ($pending.interval) { $interval = [Math]::Max(5, [int]$pending.interval) }
        $expires = 900
        if ($pending.expires_in) { $expires = [int]$pending.expires_in }
        $audience = if ($pending.audience) { [string]$pending.audience } elseif ($TenantId) { $TenantId } else { 'organizations' }
        $deadline = (Get-Date).AddSeconds($expires)
        $accessToken = $null
        while ((Get-Date) -lt $deadline) {
            Start-Sleep -Seconds $interval
            # SkipHttpErrorCheck: authorization_pending (70016) is the normal wait, not a failure to record.
            $resp = Invoke-WebRequest -Method POST -Uri "https://login.microsoftonline.com/$audience/oauth2/v2.0/token" -ContentType 'application/x-www-form-urlencoded' -Body @{
                client_id   = '14d82eec-204b-4c2f-b7e8-296a70dab67e'
                grant_type  = 'urn:ietf:params:oauth:grant-type:device_code'
                device_code = [string]$pending.device_code
            } -SkipHttpErrorCheck
            $errBody = [string]$resp.Content
            if ($resp.StatusCode -ge 200 -and $resp.StatusCode -lt 300) {
                $tok = $errBody | ConvertFrom-Json
                $accessToken = [string]$tok.access_token
                break
            }
            if ($errBody -match 'authorization_pending') { continue }
            if ($errBody -match 'slow_down') { $interval += 5; continue }
            if ($errBody -match 'authorization_declined|access_denied') { throw 'Sign-in was declined. Start again from the page.' }
            if ($errBody -match 'expired_token') { throw 'That sign-in code expired. Start again from the page.' }
            throw "Device sign-in failed ($($resp.StatusCode)): $errBody"
        }
        if ([string]::IsNullOrWhiteSpace($accessToken)) { throw 'Sign-in timed out before the code was entered.' }
        $secure = ConvertTo-SecureString $accessToken -AsPlainText -Force
        Connect-MgGraph -AccessToken $secure -NoWelcome -ErrorAction Stop
        return
    }
    if ($UseDeviceCode) {
        Write-Host "Connecting (device code) with $($Scopes -join ', ')..." -ForegroundColor Yellow
    } else {
        Write-Host "Connecting (browser) with $($Scopes -join ', ')..." -ForegroundColor Yellow
    }
    Connect-MgGraph @connectParams
}

# --- Connect and verify tenant -----------------------------------------------
$maxAttempts = 3
for ($attempt = 1; $attempt -le $maxAttempts; $attempt++) {
    try {
        if ($attempt -eq 1) {
            Connect-GraphWithScopes -Scopes $scopes -TenantId $resolvedTenantId -LoginHint $LoginHint -RecordUid $RecordUid -UseDeviceCode:$UseDeviceCode
        } else {
            Write-Host "`nRetrying with device code (choose the correct account in the browser)..." -ForegroundColor Cyan
            Connect-GraphWithScopes -Scopes $scopes -TenantId $resolvedTenantId -LoginHint $LoginHint -UseDeviceCode
        }
    } catch {
        $detail = [string]$_.Exception.Message
        $inner = $_.Exception.InnerException
        while ($inner) {
            if ($inner.Message -and $detail -notlike "*$($inner.Message)*") { $detail = "$detail $($inner.Message)" }
            $inner = $inner.InnerException
        }
        if ($_.ErrorDetails -and $_.ErrorDetails.Message -and $detail -notlike "*$($_.ErrorDetails.Message)*") {
            $detail = "$detail $($_.ErrorDetails.Message)"
        }
        if ($attempt -ge $maxAttempts -or ($LoginHint -and $LoginHint -match '@')) { throw "Graph connect failed: $detail" }
        Write-Host "Sign-in did not complete: $detail" -ForegroundColor Yellow
        Write-Host "Retrying with a device code. Complete that prompt in the browser." -ForegroundColor Cyan
        continue
    }

    $tenantId = (Get-MgContext).TenantId
    $script:graphAppCreateTenantId = $tenantId
    $tenantDisplayName = $null
    try {
        $org = Invoke-MgGraphRequest -Method GET -Uri 'https://graph.microsoft.com/v1.0/organization' -ErrorAction Stop
        if ($org.value -and $org.value[0].displayName) {
            $tenantDisplayName = [string]$org.value[0].displayName
        }
    } catch {
        Write-Warning "Could not read organization display name: $($_.Exception.Message)"
    }
    if ([string]::IsNullOrWhiteSpace($tenantDisplayName) -or $tenantDisplayName -eq $tenantId) {
        $tenantDisplayName = $tenantId
    }
    $script:graphAppCreateTenantDisplayName = $tenantDisplayName
    Write-Host "Connected. Tenant: $tenantDisplayName ($tenantId)" -ForegroundColor Green

    if ($env:EOA_GRAPH_APP_AUTOCONFIRM -eq '1') {
        Write-Host "Using tenant $tenantDisplayName ($tenantId). No console on this host, so the signed-in tenant is accepted." -ForegroundColor Yellow
        break
    }
    Write-Host "`n>>> Is this the correct tenant? Type Y and press Enter (n = sign in to a different tenant): " -ForegroundColor Yellow -NoNewline
    $confirm = Read-Host
    if ($confirm -eq '' -or $confirm -ieq 'y') { break }

    Write-Host "Wrong tenant - disconnecting..." -ForegroundColor Yellow
    try { Disconnect-MgGraph -ErrorAction SilentlyContinue } catch { }

    if ($attempt -eq $maxAttempts) {
        throw "Unable to connect to the desired tenant after $maxAttempts attempts."
    }
}

Ensure-TransportDataPlatformServicePrincipal

# Microsoft Graph resource app ID
$graphAppId = '00000003-0000-0000-c000-000000000000'

# Canonical role catalog: Get-RiverRunInvestigatorExpectedAppRoles in GraphAppCredential.psm1.
# Existing River Run apps: Update scopes (-UpdateExisting or U at the prompt) or replace (Y).
Import-Module (Join-Path $projectRoot 'Modules\GraphAppCredential.psm1') -Force -ErrorAction Stop
$appRoleIds = @(Get-RiverRunInvestigatorExpectedAppRoles | ForEach-Object {
    @{ id = [string]$_.Id; name = [string]$_.Name }
})
$requiredResourceAccess = @{
    resourceAccess = $appRoleIds | ForEach-Object { @{ id = $_.id; type = 'Role' } }
    resourceAppId = $graphAppId
}

$displayName = 'River Run Security Investigator'

function Get-ExistingInvestigatorApps {
    $apps = @()
    try {
        $found = Get-MgApplication -Filter "displayName eq '$displayName'" -ErrorAction SilentlyContinue
        if ($found) { $apps = @($found) }
    } catch {}
    $wcmClientId = $null
    try {
        Import-Module (Join-Path $projectRoot 'Modules\GraphAppCredential.psm1') -Force -ErrorAction Stop
        $wcm = Get-GraphAppCredentialFromWCM -TenantId $tenantId
        if ($wcm -and $wcm.ClientId) { $wcmClientId = [string]$wcm.ClientId }
    } catch {}
    if ($wcmClientId) {
        try {
            $byId = Get-MgApplication -Filter "appId eq '$wcmClientId'" -ErrorAction SilentlyContinue
            if ($byId) { return @($byId) }
        } catch {}
    }
    return @($apps)
}

function Update-ExistingInvestigatorAppRoles {
    param([Parameter(Mandatory = $true)]$TargetApps)

    foreach ($app in @($TargetApps)) {
        Write-Host "`nUpdating requiredResourceAccess on $($app.DisplayName) ($($app.AppId))..." -ForegroundColor Yellow
        $payloadAccess = @()
        foreach ($r in @($app.RequiredResourceAccess)) {
            $rid = [string]$r.ResourceAppId
            if (-not $rid -or $rid -eq $graphAppId) { continue }
            $payloadAccess += @{
                resourceAppId  = $rid
                resourceAccess = @($r.ResourceAccess | ForEach-Object { @{ id = [string]$_.Id; type = [string]$_.Type } })
            }
        }
        $payloadAccess += @{
            resourceAppId  = $graphAppId
            resourceAccess = @($appRoleIds | ForEach-Object { @{ id = $_.id; type = 'Role' } })
        }
        Invoke-MgGraphRequest -Method PATCH -Uri "https://graph.microsoft.com/v1.0/applications/$($app.Id)" -Body @{
            requiredResourceAccess = @($payloadAccess)
        } -ErrorAction Stop
        Write-Host "  Manifest updated." -ForegroundColor Green

        $graphSp = Get-MgServicePrincipal -Filter "appId eq '$graphAppId'"
        $sp = @(Get-MgServicePrincipal -Filter "appId eq '$($app.AppId)'" -ErrorAction SilentlyContinue) | Select-Object -First 1
        if (-not $sp) {
            Write-Host "Creating service principal..." -ForegroundColor Yellow
            $sp = New-MgServicePrincipal -AppId $app.AppId
        }

        $existingRole = @{}
        try {
            $uri = "https://graph.microsoft.com/v1.0/servicePrincipals/$($sp.Id)/appRoleAssignments?`$top=999"
            do {
                $page = Invoke-MgGraphRequest -Method GET -Uri $uri -ErrorAction Stop
                foreach ($a in @($page.value)) {
                    if ([string]$a.resourceId -eq [string]$graphSp.Id) {
                        $existingRole[[string]$a.appRoleId] = $true
                    }
                }
                $uri = $page.'@odata.nextLink'
            } while ($uri)
        } catch {}

        Write-Host "Granting missing admin consent (app role assignments)..." -ForegroundColor Yellow
        foreach ($role in $appRoleIds) {
            if ($existingRole.ContainsKey([string]$role.id)) {
                Write-Host "  $($role.name) - already consented" -ForegroundColor DarkGray
                $script:graphAppCreateRolesAlready++
                continue
            }
            try {
                New-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $sp.Id -PrincipalId $sp.Id -AppRoleId $role.id -ResourceId $graphSp.Id -ErrorAction Stop | Out-Null
                Write-Host "  $($role.name) - granted" -ForegroundColor Green
                $script:graphAppCreateRolesGranted++
            } catch {
                $msg = $_.Exception.Message
                if ($msg -match 'already|PermissionGrant') {
                    Write-Host "  $($role.name) - already consented" -ForegroundColor DarkGray
                    $script:graphAppCreateRolesAlready++
                } else {
                    Write-Warning "  $($role.name) - $msg"
                    $script:graphAppCreateRolesFailed++
                }
            }
        }
        $script:graphAppCreateClientId = $app.AppId
    }
    $script:graphAppCreateUpdatedExisting = $true
}

function Write-GraphAppUpdateComplete {
    Write-GraphAppCreateResultFile
    Write-Host "`n=== App scopes updated ===" -ForegroundColor Cyan
    Write-Host "TenantId:  $tenantId"
    Write-Host "ClientId:  $($script:graphAppCreateClientId)"
    Write-Host "Granted:   $($script:graphAppCreateRolesGranted)  already: $($script:graphAppCreateRolesAlready)  failed: $($script:graphAppCreateRolesFailed)"
    Write-Host "`nClient secret and WCM credentials were not changed." -ForegroundColor Green
    Write-Host "Run Graph Auth again on this tenant so the worker gets a token with the new roles." -ForegroundColor Yellow
    Write-Host "App-only password reset still needs the User Administrator directory role on this app." -ForegroundColor Yellow
    Write-Host ""
}

$existingApps = Get-ExistingInvestigatorApps

if ($UpdateExisting) {
    if ($existingApps.Count -eq 0) {
        throw "No River Run Security Investigator app (and no matching WCM ClientId) in tenant $tenantId. Use Create Graph App instead."
    }
    Write-Host "`nUpdating $($existingApps.Count) existing app(s):" -ForegroundColor Yellow
    foreach ($a in $existingApps) {
        Write-Host "  - AppId: $($a.AppId)" -ForegroundColor Gray
    }
    Update-ExistingInvestigatorAppRoles -TargetApps $existingApps
    Write-GraphAppUpdateComplete
    exit 0
}

if ($existingApps.Count -gt 0) {
    Write-Host "`nFound $($existingApps.Count) existing app(s) named '$displayName':" -ForegroundColor Yellow
    foreach ($a in $existingApps) {
        Write-Host "  - AppId: $($a.AppId)" -ForegroundColor Gray
    }
    $replaceApps = $false
    if ($ReplaceExisting -or $env:EOA_GRAPH_APP_AUTOCONFIRM -eq '1') {
        $replaceApps = $true
        Write-Host "Existing app is already in this tenant. Replacing it so this host gets a new secret." -ForegroundColor Yellow
    } else {
        Write-Host "`nU = update scopes on the existing app (keeps the client secret and WCM entry)" -ForegroundColor Yellow
        Write-Host "Y = replace (delete and create a new secret — re-export .eoa-creds)" -ForegroundColor Yellow
        Write-Host "N = cancel" -ForegroundColor Yellow
        Write-Host "Choice (U/Y/N): " -ForegroundColor Yellow -NoNewline
        $reply = Read-Host
        if ($reply -ieq 'u') {
            Update-ExistingInvestigatorAppRoles -TargetApps $existingApps
            Write-GraphAppUpdateComplete
            exit 0
        }
        if ($reply -ne 'y' -and $reply -ne 'Y') {
            Write-Host "Cancelled." -ForegroundColor Gray
            exit 0
        }
        $replaceApps = $true
    }
    if ($replaceApps) {
        $script:graphAppCreateReplaced = $true
        foreach ($a in $existingApps) {
            Write-Host "Deleting app $($a.AppId)..." -ForegroundColor Yellow
            try {
                $sps = Get-MgServicePrincipal -Filter "appId eq '$($a.AppId)'" -ErrorAction SilentlyContinue
                if ($sps) {
                    foreach ($sp in @($sps)) {
                        Remove-MgServicePrincipal -ServicePrincipalId $sp.Id -ErrorAction SilentlyContinue
                    }
                }
                Remove-MgApplication -ApplicationId $a.Id -ErrorAction Stop
                Write-Host "  Deleted." -ForegroundColor Green
            } catch {
                Write-Warning "  Failed to delete: $($_.Exception.Message)"
            }
        }
    }
}

Write-Host "`nCreating app: $displayName" -ForegroundColor Yellow
$app = New-MgApplication -DisplayName $displayName -RequiredResourceAccess $requiredResourceAccess
Write-Host "  AppId: $($app.AppId)" -ForegroundColor Gray

Write-Host "`nCreating service principal..." -ForegroundColor Yellow
$graphSp = Get-MgServicePrincipal -Filter "appId eq '$graphAppId'"
$sp = New-MgServicePrincipal -AppId $app.AppId
Write-Host "  ServicePrincipalId: $($sp.Id)" -ForegroundColor Gray

Write-Host "`nGranting admin consent (app role assignments)..." -ForegroundColor Yellow
foreach ($role in $appRoleIds) {
    try {
        New-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $sp.Id -PrincipalId $sp.Id -AppRoleId $role.id -ResourceId $graphSp.Id -ErrorAction Stop | Out-Null
        Write-Host "  $($role.name) - granted" -ForegroundColor Green
    } catch { Write-Warning "  $($role.name) - $($_.Exception.Message)" }
}

Write-Host "`nCreating client secret..." -ForegroundColor Yellow
$cred = Add-MgApplicationPassword -ApplicationId $app.Id
Write-Host "  Secret created (expires: $($cred.endDateTime))" -ForegroundColor Gray

$script:graphAppCreateClientId = $app.AppId
if ($SaveToWCM) {
    if (-not (Get-Module -ListAvailable -Name CredentialManager)) {
        Write-Host "Installing CredentialManager module (one-time)..." -ForegroundColor Gray
        try {
            Install-Module CredentialManager -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
        } catch {
            Write-Warning "Could not install CredentialManager: $($_.Exception.Message). WCM save will use CredWrite/cmdkey fallback."
        }
    }
    Write-Host "`nSaving to Windows Credential Manager..." -ForegroundColor Yellow
    try {
        if ([string]::IsNullOrWhiteSpace($tenantDisplayName) -or $tenantDisplayName -eq $tenantId) {
            try {
                $org = Invoke-MgGraphRequest -Method GET -Uri 'https://graph.microsoft.com/v1.0/organization' -ErrorAction Stop
                if ($org.value -and $org.value[0].displayName) {
                    $tenantDisplayName = [string]$org.value[0].displayName
                    $script:graphAppCreateTenantDisplayName = $tenantDisplayName
                }
            } catch {
                Write-Warning "Could not read organization display name before WCM save: $($_.Exception.Message)"
            }
        }
        Import-Module (Join-Path $projectRoot 'Modules\GraphAppCredential.psm1') -Force -ErrorAction Stop
        $nameToStore = if ($tenantDisplayName -and $tenantDisplayName -ne $tenantId) { $tenantDisplayName } else { $null }
        Save-GraphAppCredentialToWCM -TenantId $tenantId -ClientId $app.AppId -ClientSecret $cred.secretText -TenantDisplayName $nameToStore
        if (Get-GraphAppCredentialFromWCM -TenantId $tenantId) {
            $script:graphAppCreateWcmSaved = $true
            Write-Host "  Saved and verified in Credential Manager." -ForegroundColor Green
        }
        else {
            throw 'Save completed but credential could not be read back from Credential Manager.'
        }
    } catch {
        $script:graphAppCreateWcmError = $_.Exception.Message
        Write-Warning "Could not save to WCM: $($script:graphAppCreateWcmError)"
    }
}

Write-GraphAppCreateResultFile

if ($SaveToWCM -and -not $script:graphAppCreateWcmSaved) {
    Write-Host "`nERROR: App exists in Entra but was NOT stored in Windows Credential Manager." -ForegroundColor Red
    Write-Host "The App reg tenant dropdown will not list this tenant until WCM save succeeds." -ForegroundColor Red
    if ($script:graphAppCreateWcmError) { Write-Host "Detail: $($script:graphAppCreateWcmError)" -ForegroundColor Red }
    exit 2
}

Write-Host "`n=== App Created ===" -ForegroundColor Cyan
Write-Host "TenantId:  $tenantId"
Write-Host "ClientId:  $($app.AppId)"
Write-Host "Secret:    $($cred.secretText)"
Write-Host "`nSave the secret now - it is shown only once." -ForegroundColor Yellow
Write-Host ""

}
catch {
    $script:graphAppCreateScriptError = $_.Exception.Message
    Write-GraphAppCreateResultFile
    Write-Host ""
    Write-Host "ERROR: $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}
finally {
    try { Stop-Transcript -ErrorAction SilentlyContinue | Out-Null } catch { }
    Write-Host ""
    if ($env:EOA_GRAPH_APP_AUTOCONFIRM -eq '1') {
        Write-Host "Finished." -ForegroundColor Yellow
    } else {
        Write-Host "Press Enter to close this window." -ForegroundColor Yellow
        try { [void](Read-Host) } catch { }
    }
}
