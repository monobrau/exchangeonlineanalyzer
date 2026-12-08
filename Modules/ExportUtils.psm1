# Safe DoEvents - no-op when running in worker/console context (System.Windows.Forms not loaded)
function Invoke-DoEventsSafe {
    try { [System.Windows.Forms.Application]::DoEvents() } catch { }
}

function Invoke-MgGraphRequestWithRetry {
    param(
        [string]$Uri,
        [string]$Method = 'GET',
        [int]$MaxRetries = 3,
        [int]$DefaultWaitSeconds = 10
    )
    for ($attempt = 1; $attempt -le ($MaxRetries + 1); $attempt++) {
        try {
            return (Invoke-MgGraphRequestCompat -Method $Method -Uri $Uri -ErrorAction Stop)
        } catch {
            $is429 = $_.Exception.Message -like "*429*" -or $_.Exception.Message -like "*throttle*" -or $_.Exception.Message -like "*TooManyRequests*"
            if (-not $is429 -or $attempt -gt $MaxRetries) { throw }
            $wait = $DefaultWaitSeconds
            if ($_.Exception.Response) {
                try {
                    $retryHeader = $_.Exception.Response.Headers | Where-Object { $_.Key -ieq 'Retry-After' } | Select-Object -First 1
                    if ($retryHeader.Value) { $parsed = 0; if ([int]::TryParse(($retryHeader.Value | Select-Object -First 1), [ref]$parsed) -and $parsed -gt 0) { $wait = $parsed } }
                } catch {}
            }
            Write-Warning "Rate limited (attempt $attempt/$MaxRetries). Waiting $wait seconds..."
            Start-Sleep -Seconds $wait
        }
    }
}

# Get current tenant ID from Graph or Exchange context (for WCM lookup)
function Get-CurrentTenantId {
    try {
        $ctx = Get-MgContext -ErrorAction SilentlyContinue
        if ($ctx -and $ctx.TenantId) { return $ctx.TenantId }
    } catch {}
    try {
        $conn = Get-ConnectionInformation -ErrorAction SilentlyContinue
        $c = if ($conn -is [Array] -and $conn.Count -gt 0) { $conn[0] } else { $conn }
        if ($c -and $c.TenantId) { return $c.TenantId }
    } catch {}
    try {
        $org = Get-OrganizationConfig -ErrorAction SilentlyContinue
        if ($org -and $org.ExternalDirectoryOrganizationId) { return $org.ExternalDirectoryOrganizationId }
    } catch {}
    try {
        $bearer = Get-GraphRestBearerToken
        if ($bearer) {
            $jwt = Get-EoaJwtPayload -Token $bearer
            if ($jwt -and $jwt.tid) { return [string]$jwt.tid }
        }
    } catch {}
    return $null
}

# Resolve a closed UTC window. Prefer explicit Start/End; otherwise DaysBack ending at now.
function Get-ExportUtcDateWindow {
    param(
        [int]$DaysBack = 10,
        [DateTime]$StartDate = [DateTime]::MinValue,
        [DateTime]$EndDate = [DateTime]::MinValue
    )
    $hasRange = $StartDate -and $EndDate -and $StartDate -ne [DateTime]::MinValue -and $EndDate -ne [DateTime]::MinValue -and $EndDate -ge $StartDate
    if ($hasRange) {
        $startUtc = $StartDate.ToUniversalTime()
        $endUtc = $EndDate.ToUniversalTime()
        $startLocal = $StartDate
        $endLocal = $EndDate
    } else {
        $endUtc = (Get-Date).ToUniversalTime()
        $startUtc = $endUtc.AddDays(-[Math]::Max(1, $DaysBack))
        $startLocal = $startUtc.ToLocalTime()
        $endLocal = $endUtc.ToLocalTime()
    }
    return [pscustomobject]@{
        StartUtc   = $startUtc
        EndUtc     = $endUtc
        StartLocal = $startLocal
        EndLocal   = $endLocal
        StartIso   = $startUtc.ToString('yyyy-MM-ddTHH:mm:ssZ')
        EndIso     = $endUtc.ToString('yyyy-MM-ddTHH:mm:ssZ')
        DaysSpan   = [Math]::Max(1, [int][Math]::Ceiling(($endUtc - $startUtc).TotalDays))
    }
}

# Graph REST for bulk web worker (EXO + Graph SDK in one process breaks Microsoft.Graph.Authentication).
$script:GraphRestBearerToken = $null

function Set-GraphRestBearerToken {
    param([string]$Token)
    $script:GraphRestBearerToken = $Token
}

function Clear-GraphRestBearerToken {
    $script:GraphRestBearerToken = $null
}

function Test-GraphRestBearerToken {
    return -not [string]::IsNullOrWhiteSpace($script:GraphRestBearerToken)
}

function Get-GraphRestBearerToken {
    return $script:GraphRestBearerToken
}

function Test-GraphSessionAvailable {
    if (Test-GraphRestBearerToken) { return $true }
    try { return ($null -ne (Get-MgContext -ErrorAction SilentlyContinue)) } catch { return $false }
}

function Invoke-GraphRestRequest {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Uri,
        [string]$Method = 'GET',
        [hashtable]$Headers = @{},
        [string]$Body
    )
    if (-not (Test-GraphRestBearerToken)) { throw 'Graph REST bearer token is not set.' }
    $h = @{ Authorization = "Bearer $($script:GraphRestBearerToken)"; Accept = 'application/json' }
    foreach ($k in $Headers.Keys) { $h[$k] = $Headers[$k] }
    $params = @{ Uri = $Uri; Method = $Method; Headers = $h; ErrorAction = 'Stop' }
    if ($Body) { $params.Body = $Body; $params.ContentType = 'application/json' }
    Invoke-RestMethod @params
}

function Invoke-GraphRestPaged {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Uri,
        [hashtable]$Headers = @{},
        [int]$Maximum = 0
    )
    $all = [System.Collections.ArrayList]::new()
    $next = $Uri
    while ($next) {
        $resp = Invoke-GraphRestRequest -Uri $next -Headers $Headers
        if ($resp.value) { foreach ($v in @($resp.value)) { [void]$all.Add($v) } }
        elseif ($resp -and $resp.'@odata.nextLink') { }
        elseif ($resp -and $resp.id) { [void]$all.Add($resp) }
        $next = $resp.'@odata.nextLink'
        if ($Maximum -gt 0 -and $all.Count -ge $Maximum) {
            while ($all.Count -gt $Maximum) { $all.RemoveAt($all.Count - 1) }
            break
        }
    }
    return ,$all
}

function Invoke-MgGraphRequestCompat {
    param(
        [string]$Method = 'GET',
        [Parameter(Mandatory = $true)]
        [string]$Uri,
        [hashtable]$Headers = @{},
        [string]$OutputFilePath
    )
    if (Test-GraphRestBearerToken) {
        $h = @{}
        foreach ($k in $Headers.Keys) { $h[$k] = $Headers[$k] }
        if ($OutputFilePath) {
            $baseH = @{ Authorization = "Bearer $($script:GraphRestBearerToken)" }
            foreach ($k in $h.Keys) { $baseH[$k] = $h[$k] }
            Invoke-WebRequest -Uri $Uri -Method $Method -Headers $baseH -OutFile $OutputFilePath -UseBasicParsing | Out-Null
            return $null
        }
        return Invoke-GraphRestRequest -Uri $Uri -Method $Method -Headers $h
    }
    if ($OutputFilePath) {
        return Invoke-MgGraphRequest -Method $Method -Uri $Uri -Headers $Headers -OutputFilePath $OutputFilePath -ErrorAction Stop
    }
    return Invoke-MgGraphRequest -Method $Method -Uri $Uri -Headers $Headers -ErrorAction Stop
}

function Get-MgUserCompat {
    param(
        [Parameter(Mandatory = $true)]
        [string]$UserId,
        [string]$Property
    )
    if (Test-GraphRestBearerToken) {
        $select = if ($Property) { '?$select=' + ($Property -replace '\s', '') } else { '' }
        $enc = [Uri]::EscapeDataString($UserId)
        return Invoke-GraphRestRequest -Uri "https://graph.microsoft.com/v1.0/users/$enc$select"
    }
    if ($Property) { return Get-MgUser -UserId $UserId -Property $Property -ErrorAction Stop }
    return Get-MgUser -UserId $UserId -ErrorAction Stop
}

function Connect-MgGraphForReportSession {
    <#
    .SYNOPSIS
        Ensures Microsoft Graph is connected for report collection (WCM app-only or existing session).
    .NOTES
        Does not use Connect-MgGraph -AccessToken (UserProvidedTokenCredential fails on Graph 2.37+).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $false)]
        [string]$TenantId,
        [Parameter(Mandatory = $false)]
        [string]$GraphAccessToken
    )
    if ($GraphAccessToken -and -not [string]::IsNullOrWhiteSpace($GraphAccessToken)) {
        Set-GraphRestBearerToken -Token $GraphAccessToken
        return $true
    }
    try {
        $ctx = Get-MgContext -ErrorAction SilentlyContinue
        if ($ctx -and ($ctx.Account -or $ctx.ClientId -or $ctx.AuthType -eq 'AppOnly')) {
            return $true
        }
    } catch {}

    $tid = $TenantId
    if (-not $tid) { $tid = Get-CurrentTenantId }
    if (-not $tid) { return $false }

    $graphAppMod = Join-Path $PSScriptRoot 'GraphAppCredential.psm1'
    if (-not (Test-Path $graphAppMod)) { return $false }
    Import-Module $graphAppMod -Force -ErrorAction SilentlyContinue
    if (-not (Get-Command Connect-MgGraphWithWcmApp -ErrorAction SilentlyContinue)) { return $false }
    try {
        if (-not (Get-Module Microsoft.Graph.Authentication -ErrorAction SilentlyContinue)) {
            Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
        }
        Connect-MgGraphWithWcmApp -TenantId $tid -ErrorAction Stop
        return $true
    } catch {
        Write-Warning "Connect-MgGraphWithWcmApp failed: $($_.Exception.Message)"
        return $false
    }
}

# POC: Get Graph access token from current MgGraph context for token passing (avoids extra auth prompts in runspaces)
function Get-GraphAccessToken {
    param(
        [Parameter(Mandatory=$false)]
        [scriptblock]$DiagnosticCallback = $null
    )
    $log = { param($msg) if ($DiagnosticCallback) { & $DiagnosticCallback $msg } }
    $token = $null
    $method = $null

    if (Test-GraphRestBearerToken) {
        return $script:GraphRestBearerToken
    }

    # Method 1: Direct AccessToken property (some SDK versions)
    try {
        $ctx = Get-MgContext -ErrorAction Stop
        if ($ctx -and $ctx.PSObject.Properties['AccessToken']) {
            $token = $ctx.AccessToken
            $method = 'AccessToken'
        } else {
            & $log "Get-MgContext.AccessToken: property not found"
        }
    } catch {
        & $log "Get-MgContext.AccessToken: $($_.Exception.Message)"
    }

    # Method 2: TokenCache.AccessToken (RestrictedSender pattern)
    if (-not $token) {
        try {
            $cache = Get-MgContext -ErrorAction Stop | Select-Object -ExpandProperty TokenCache -ErrorAction SilentlyContinue
            if ($cache -and $cache.PSObject.Properties['AccessToken']) {
                $token = $cache.AccessToken
                $method = 'TokenCache'
            } else {
                & $log "TokenCache.AccessToken: property not found or null"
            }
        } catch {
            & $log "TokenCache.AccessToken: $($_.Exception.Message)"
        }
    }

    # Method 3: Extract from Invoke-MgGraphRequestCompat HttpResponseMessage (GitHub #2023 workaround)
    if (-not $token) {
        try {
            $resp = Invoke-MgGraphRequestCompat -Uri 'https://graph.microsoft.com/v1.0/me' -Method GET -OutputType HttpResponseMessage -ErrorAction Stop
            if ($resp -and $resp.RequestMessage -and $resp.RequestMessage.Headers -and $resp.RequestMessage.Headers.Authorization) {
                $param = $resp.RequestMessage.Headers.Authorization.Parameter
                if ($param -and $param.Length -gt 10) {
                    $token = $param
                    $method = 'HttpResponseMessage'
                }
            } else {
                & $log "HttpResponseMessage: Authorization header not found"
            }
        } catch {
            & $log "HttpResponseMessage: $($_.Exception.Message)"
        }
    }

    # Method 4: Try TokenCache with different property paths (SDK v2.x variations)
    if (-not $token) {
        try {
            $ctx = Get-MgContext -ErrorAction Stop
            $raw = $ctx | ConvertTo-Json -Depth 5 -Compress -ErrorAction SilentlyContinue
            if ($ctx.TokenCache) {
                $tc = $ctx.TokenCache
                if ($tc.AccessToken) { $token = $tc.AccessToken; $method = 'TokenCache.AccessToken' }
                elseif ($tc.PSObject.Properties['AccessToken']) { $token = $tc.AccessToken; $method = 'TokenCache.AccessToken' }
            }
            if (-not $token) { & $log "TokenCache variations: no AccessToken found" }
        } catch {
            & $log "TokenCache variations: $($_.Exception.Message)"
        }
    }

    if ($method) { & $log "Token acquired via: $method" }
    else { & $log "All token extraction methods failed" }
    return $token
}

# Returns:
#   @{ SecurityDefaultsEnabled = <bool>; CAPoliciesRequireMfa = <bool>; Users = <list of user objects> }
# MFA coverage logic: user is covered if ANY of: per-user MFA, Security Defaults (tenant-wide), or CA policy requiring MFA.
# Security Defaults supersedes per-user (tenant-wide); when enabled, all users are covered regardless of per-user registration.
# CA supersedes per-user only when the user is in scope of an MFA CA policy (includeUsers/Groups/Roles, exclude not hit).
function Get-MfaCoverageReport {
    param(
        [Parameter(Mandatory=$false)]
        [array]$SelectedUsers = @()
    )
    
    try {
        # 1) Security Defaults status (authoritative)
        $secDefaultsEnabled = $false
        try {
            $secDefaults = Invoke-MgGraphRequestCompat -Method GET -Uri 'https://graph.microsoft.com/v1.0/policies/identitySecurityDefaultsEnforcementPolicy' -ErrorAction Stop
            if ($secDefaults -and $secDefaults.isEnabled -ne $null) { $secDefaultsEnabled = [bool]$secDefaults.isEnabled }
        } catch {}

        # 2) Conditional Access policies requiring MFA (tenant-wide set)
        $caPolicies = @()
        $caPoliciesFetched = $false
        $caPoliciesFetchError = $null
        try {
            $uri = 'https://graph.microsoft.com/v1.0/identity/conditionalAccess/policies?$top=999'
            do {
                $resp = Invoke-MgGraphRequestCompat -Method GET -Uri $uri -ErrorAction Stop
                $caPoliciesFetched = $true
                if ($resp.value) {
                    $caPolicies += @($resp.value)
                }
                elseif ($caPolicies.Count -eq 0 -and $resp -is [System.Collections.IEnumerable] -and -not ($resp -is [string])) {
                    $caPolicies += @($resp)
                }
                $uri = $null
                if ($resp) { $uri = $resp.'@odata.nextLink' }
            } while ($uri)
        } catch {
            $caPoliciesFetchError = $_.Exception.Message
            Write-Warning "Could not load Conditional Access policies for MFA coverage: $caPoliciesFetchError"
        }

        # Filter enabled policies that require MFA
        $mfaPolicies = [System.Collections.ArrayList]::new()
        foreach ($p in $caPolicies) {
            $enabled = ($p.state -eq 'enabled')
            if (-not $enabled) { continue }
            $grant = $p.grantControls
            $requiresMfa = $false
            if ($grant) {
                if ($grant.builtInControls -contains 'mfa') { $requiresMfa = $true }
                # authenticationStrength (e.g. "Require MFA", "Require Phishing-resistant MFA") also implies MFA
                if (-not $requiresMfa -and $grant.authenticationStrength) { $requiresMfa = $true }
            }
            if ($requiresMfa) { [void]$mfaPolicies.Add($p) }
        }

        # 3) Users and per-user evaluation - filter server-side if SelectedUsers provided
        $users = [System.Collections.ArrayList]::new()
        try {
            # Directory roles map (for policy role assignment evaluation) - needed for CA policy evaluation
            $roles = @(); $roleIdToName = @{}
            try {
                if (Test-GraphRestBearerToken) { $roles = @(Invoke-GraphRestPaged -Uri 'https://graph.microsoft.com/v1.0/directoryRoles') }
                else { $roles = @(Get-MgDirectoryRole -All -ErrorAction SilentlyContinue) }
            } catch {}
            foreach ($r in $roles) { $roleIdToName[$r.Id] = $r.DisplayName }

            # If SelectedUsers provided, only query those users (server-side filtering)
            if ($SelectedUsers -and $SelectedUsers.Count -gt 0) {
                $userPage = [System.Collections.ArrayList]::new()
                foreach ($user in $SelectedUsers) {
                    $upn = if ($user -is [string]) { $user } elseif ($user.UserPrincipalName) { $user.UserPrincipalName } else { continue }
                    try {
                        $u = Get-MgUserCompat -UserId $upn -Property 'id,displayName,userPrincipalName'
                        if ($u) {
                            [void]$userPage.Add($u)
                        }
                    } catch {
                        Write-Warning "User not found for MFA coverage: ${upn}: $($_.Exception.Message)"
                    }
                }
            } else {
                # No selection - get all users
                $userPage = Get-MgUser -All -Property 'id,displayName,userPrincipalName' -PageSize 999 -ErrorAction Stop
            }

            foreach ($u in $userPage) {
                $directMfa = $false
                # Attempt to detect registered methods (requires UserAuthenticationMethod.Read.All). Best-effort.
                try {
                    $methodsUri = "https://graph.microsoft.com/v1.0/users/{0}/authentication/methods" -f $u.Id
                    $allMethods = @()
                    do {
                        $methods = Invoke-MgGraphRequestCompat -Method GET -Uri $methodsUri -ErrorAction SilentlyContinue
                        if ($methods -and $methods.value) {
                            $allMethods += @($methods.value)
                        }
                        $methodsUri = $null
                        if ($methods) { $methodsUri = $methods.'@odata.nextLink' }
                    } while ($methodsUri)

                    foreach ($m in $allMethods) {
                        $otype = $m.'@odata.type'
                        if ($otype -eq '#microsoft.graph.microsoftAuthenticatorAuthenticationMethod' -or
                            $otype -eq '#microsoft.graph.phoneAuthenticationMethod' -or
                            $otype -eq '#microsoft.graph.softwareOathAuthenticationMethod' -or
                            $otype -eq '#microsoft.graph.fido2AuthenticationMethod' -or
                            $otype -eq '#microsoft.graph.temporaryAccessPassAuthenticationMethod' -or
                            $otype -eq '#microsoft.graph.windowsHelloForBusinessAuthenticationMethod' -or
                            $otype -eq '#microsoft.graph.externalAuthenticationMethod') {
                            $directMfa = $true
                            break
                        }
                    }
                } catch {}

                # Determine if any MFA CA policy applies to this user
                $userGroups = [System.Collections.ArrayList]::new()
                $userRoles = [System.Collections.ArrayList]::new()
                try {
                    if (Test-GraphRestBearerToken) {
                        $memberId = [Uri]::EscapeDataString([string]$u.Id)
                        $mem = @(Invoke-GraphRestPaged -Uri "https://graph.microsoft.com/v1.0/users/$memberId/memberOf")
                    } else {
                        $mem = @(Get-MgUserMemberOf -UserId $u.Id -All -ErrorAction SilentlyContinue)
                    }
                    foreach ($m in $mem) {
                        if ($m.'@odata.type' -eq '#microsoft.graph.group') { [void]$userGroups.Add($m.Id) }
                        elseif ($m.'@odata.type' -eq '#microsoft.graph.directoryRole') {
                            # CA policies use roleTemplateId; directoryRole has roleTemplateId
                            $rtId = if ($m.roleTemplateId) { $m.roleTemplateId } elseif ($m.RoleTemplateId) { $m.RoleTemplateId } else { $m.Id }
                            [void]$userRoles.Add($rtId)
                        }
                    }
                } catch {}

                # When CA policies could not be loaded, do not report False — that implies "checked, no MFA CA".
                $userCaRequiresMfa = $null
                if ($caPoliciesFetched) {
                    $userCaRequiresMfa = $false
                    foreach ($p in $mfaPolicies) {
                        $conds = $p.conditions
                        if (-not $conds) { continue }
                        $usersCond = $conds.users
                        $incAll = $false
                        $incUser = $false
                        $excluded = $false

                        if ($usersCond) {
                            # Include
                            if ($usersCond.includeUsers -and ($usersCond.includeUsers -contains 'All' -or $usersCond.includeUsers -contains $u.Id)) { $incAll = $usersCond.includeUsers -contains 'All'; if (-not $incAll) { $incUser = $true } }
                            if (-not $incUser -and $usersCond.includeGroups) { foreach ($groupId in @($usersCond.includeGroups)) { if ($userGroups -contains $groupId) { $incUser = $true; break } } }
                            if (-not $incUser -and $usersCond.includeRoles) { foreach ($roleId in @($usersCond.includeRoles)) { if ($userRoles -contains $roleId) { $incUser = $true; break } } }

                            # Exclude
                            if ($usersCond.excludeUsers -and ($usersCond.excludeUsers -contains $u.Id)) { $excluded = $true }
                            if ($usersCond.excludeGroups) { foreach ($groupId in @($usersCond.excludeGroups)) { if ($userGroups -contains $groupId) { $excluded = $true; break } } }
                            if ($usersCond.excludeRoles) { foreach ($roleId in @($usersCond.excludeRoles)) { if ($userRoles -contains $roleId) { $excluded = $true; break } } }
                        }

                        $applies = ($incAll -or $incUser)
                        if ($applies -and -not $excluded) { $userCaRequiresMfa = $true; break }
                    }
                }

                # MFA covered if any known control applies. Unknown CA is not treated as "not required".
                $covered = ($directMfa -or $secDefaultsEnabled -or ($userCaRequiresMfa -eq $true))
                [void]$users.Add([pscustomobject]@{
                    DisplayName          = $u.displayName
                    UserPrincipalName    = $u.userPrincipalName
                    PerUserMfaEnabled    = $directMfa
                    SecurityDefaults     = $secDefaultsEnabled
                    CARequiresMfa        = if ($null -eq $userCaRequiresMfa) { 'Unknown' } else { $userCaRequiresMfa }
                    CAPoliciesFetched    = $caPoliciesFetched
                    MfaCovered           = $covered
                    MfaCoveredIncomplete = (-not $caPoliciesFetched)
                })
            }
        } catch {}

        $tenantLevelCaMfa = if ($caPoliciesFetched) { ($mfaPolicies.Count -gt 0) } else { $null }
        return @{
            SecurityDefaultsEnabled = $secDefaultsEnabled
            CAPoliciesRequireMfa    = $tenantLevelCaMfa
            CAPoliciesFetched       = $caPoliciesFetched
            CAPoliciesFetchError    = $caPoliciesFetchError
            Users                   = $users
        }
    } catch {
        Write-Error "Get-MfaCoverageReport failed: $($_.Exception.Message)"; return @{ SecurityDefaultsEnabled=$false; CAPoliciesRequireMfa=$false; Users=@() }
    }
}

# Flattens user membership in directory roles and security groups
function Get-UserSecurityGroupsReport {
    param(
        [Parameter(Mandatory=$false)]
        [array]$SelectedUsers = @()
    )
    
    try {
        $results = New-Object System.Collections.Generic.List[object]

        # Directory roles (e.g., Global Administrator)
        $roles = @()
        try {
            if (Test-GraphRestBearerToken) { $roles = @(Invoke-GraphRestPaged -Uri 'https://graph.microsoft.com/v1.0/directoryRoles') }
            else { $roles = @(Get-MgDirectoryRole -All -ErrorAction SilentlyContinue) }
        } catch {}
        $roleIdToName = @{}
        foreach ($r in $roles) { $roleIdToName[$r.Id] = $r.DisplayName }

        # Users - filter server-side if SelectedUsers provided
        $users = [System.Collections.ArrayList]::new()
        if ($SelectedUsers -and $SelectedUsers.Count -gt 0) {
            foreach ($user in $SelectedUsers) {
                $upn = if ($user -is [string]) { $user } elseif ($user.UserPrincipalName) { $user.UserPrincipalName } else { continue }
                try {
                    $u = Get-MgUserCompat -UserId $upn -Property 'id,displayName,userPrincipalName'
                    if ($u) { [void]$users.Add($u) }
                } catch {
                    Write-Warning "User not found: ${upn}: $($_.Exception.Message)"
                }
            }
        } else {
            # No selection - get all users
            try { $users = Get-MgUser -All -Property 'id,displayName,userPrincipalName' -PageSize 999 -ErrorAction Stop } catch {}
        }

        foreach ($u in $users) {
            $groups = @()
            try {
                if (Test-GraphRestBearerToken) {
                    $memberId = [Uri]::EscapeDataString([string]$u.Id)
                    $mem = @(Invoke-GraphRestPaged -Uri "https://graph.microsoft.com/v1.0/users/$memberId/memberOf")
                } else {
                    $mem = @(Get-MgUserMemberOf -UserId $u.Id -All -ErrorAction SilentlyContinue)
                }
                foreach ($m in $mem) {
                    $name = $null
                    if ($m.'@odata.type' -eq '#microsoft.graph.group') { $name = $m.DisplayName }
                    elseif ($m.'@odata.type' -eq '#microsoft.graph.directoryRole') { $name = if ($roleIdToName.ContainsKey($m.Id)) { $roleIdToName[$m.Id] } else { 'Directory Role' } }
                    if ($name) { $groups += $name }
                }
            } catch {}

            $results.Add([pscustomobject]@{
                DisplayName       = $u.DisplayName
                UserPrincipalName = $u.UserPrincipalName
                GroupsAndRoles    = ($groups | Sort-Object -Unique) -join '; '
            }) | Out-Null
        }

        return [System.Collections.ArrayList]$results
    } catch { Write-Error "Get-UserSecurityGroupsReport failed: $($_.Exception.Message)"; return @() }
}
function Format-InboxRuleXlsx {
    param(
        [Parameter(Mandatory=$true)]
        [string]$CsvPath,
        [Parameter(Mandatory=$true)]
        [string]$XlsxPath
    )

    $excel = $null; $workbook = $null; $worksheet = $null; $usedRange = $null; $columns = $null; $rows = $null; $headerRange = $null
    $xlOpenXMLWorkbook = 51
    $missing = [System.Reflection.Missing]::Value

    try { $excel = New-Object -ComObject Excel.Application -ErrorAction Stop } 
    catch { 
        $ex = $_.Exception
        Write-Error ("Excel COM object creation failed: {0}" -f $ex.Message)
        return $false 
    }

    try {
        $excel.Visible = $false; $excel.DisplayAlerts = $false    
        $workbook = $excel.Workbooks.Open($CsvPath); $workbook.SaveAs($XlsxPath, $xlOpenXMLWorkbook); $workbook.Close($false) 
        $workbook = $excel.Workbooks.Open($XlsxPath); $worksheet = $workbook.Worksheets.Item(1); $usedRange = $worksheet.UsedRange; $columns = $usedRange.Columns; $rows = $usedRange.Rows

        if ($usedRange.Rows.Count -gt 0) {
            $columns.AutoFit() | Out-Null
            $rows.AutoFit() | Out-Null
            $headerRange = $worksheet.Rows.Item(1)
            $headerRange.Font.Bold = $true
            $headerRange.Interior.Color = 15773696 # Blue header (RGB: 224, 235, 255)
            $headerRange.Font.Color = 1 # Black text
            $headerRange.Borders.LineStyle = 1
            # Find Description column
            $descCol = 0
            $isHiddenCol = 0
            $isCols = @{}
            for ($i = 1; $i -le $usedRange.Columns.Count; $i++) {
                $header = $worksheet.Cells.Item(1, $i).Text
                if ($header -eq 'Description') { $descCol = $i }
                if ($header -eq 'IsHidden') { $isHiddenCol = $i }
                if ($header -like 'Is*') { $isCols[$i] = $header }
            }
            # Wrap and autofit Description column
            if ($descCol -gt 0) {
                $descRange = $worksheet.Columns.Item($descCol)
                $descRange.WrapText = $true
                $descRange.EntireColumn.AutoFit() | Out-Null
            }
            # Apply alternating white/grey background to all data rows
            if ($usedRange.Rows.Count -gt 1) {
                $dataRange = $usedRange.Offset(1,0).Resize($usedRange.Rows.Count -1)
                for ($i = 1; $i -le $dataRange.Rows.Count; $i++) {
                    $rowRange = $dataRange.Rows.Item($i)
                    $rowNum = $i + 1
                    $isHidden = $isHiddenCol -gt 0 -and $worksheet.Cells.Item($rowNum, $isHiddenCol).Value2 -eq $true
                    if ($isHidden) {
                        $rowRange.Interior.Color = 65535 # Bright yellow
                    } elseif ($i % 2 -eq 1) {
                        $rowRange.Interior.Color = 16777215 # White
                    } else {
                        $rowRange.Interior.Color = 15132390 # Light grey (RGB: 230, 230, 230)
                    }
                    $rowRange.Borders.LineStyle = 1
                    # Highlight Is<item> columns that are TRUE
                    for ($colIdx = 1; $colIdx -le $usedRange.Columns.Count; $colIdx++) {
                        $cell = $worksheet.Cells.Item($rowNum, $colIdx)
                        if ($cell.Value2 -eq $true -or ($cell.Value2 -is [string] -and $cell.Value2.ToLower() -eq 'true')) {
                            $cell.Interior.Color = 13421823 # Light red
                        }
                    }
                    # Wrap and autofit Description cell height
                    if ($descCol -gt 0) {
                        $descCell = $worksheet.Cells.Item($rowNum, $descCol)
                        $descCell.WrapText = $true
                        $descCell.EntireRow.AutoFit() | Out-Null
                    }
                }
            }
            # Set RuleID column to text format
            $ruleIdCol = 0
            for ($i = 1; $i -le $usedRange.Columns.Count; $i++) {
                if ($worksheet.Cells.Item(1, $i).Text -eq 'RuleID') { $ruleIdCol = $i; break }
            }
            if ($ruleIdCol -gt 0) {
                $worksheet.Columns.Item($ruleIdCol).NumberFormat = "@"
            }
        }
        $workbook.Save(); $workbook.Close()
    } catch {
        $ex = $_.Exception
        Write-Error ("Excel formatting/conversion error: {0}`n{1}" -f $ex.Message, $ex.ScriptStackTrace)
        try { if ($workbook -ne $null) { $workbook.Close($false) } } catch {}
        return $false 
    } finally {
        if ($columns) {[System.Runtime.InteropServices.Marshal]::ReleaseComObject($columns) | Out-Null}
        if ($rows) {[System.Runtime.InteropServices.Marshal]::ReleaseComObject($rows) | Out-Null}
        if ($usedRange) {[System.Runtime.InteropServices.Marshal]::ReleaseComObject($usedRange) | Out-Null}
        if ($worksheet) {[System.Runtime.InteropServices.Marshal]::ReleaseComObject($worksheet) | Out-Null}
        if ($workbook) {[System.Runtime.InteropServices.Marshal]::ReleaseComObject($workbook) | Out-Null}
        if ($excel) {$excel.Quit();[System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null}
        [gc]::Collect(); [gc]::WaitForPendingFinalizers();
    }
    return $true
}

# Runs independent Graph collectors in parallel (AuditLogs, CA, AppReg, SharePoint, OneDrive, Teams, Sharing, Alerts, Incidents, MFA)
# NOTE: This function uses PowerShell runspaces for parallel execution. Each runspace runs in a separate PowerShell process
# and does not have access to modules loaded in the parent session. Therefore, ExportUtils.psm1 must import itself
# within each runspace scriptblock to make its functions available. This is intentional and necessary for parallel execution.
function Invoke-IndependentGraphCollectorsParallel {
    param([hashtable]$Params)
    $r = @{}
    $exportUtilsPath = Join-Path $PSScriptRoot 'ExportUtils.psm1'
    $securityAnalysisPath = Join-Path $PSScriptRoot "SecurityAnalysis.psm1"
    $collectorScript = {
        param($CollectorName, $DaysBack, $SelectedUsers, $ExportUtilsPath, $SecurityAnalysisPath, $UseDateRange, $StartDate, $EndDate, $GraphTenantId, $GraphAccessToken)
        Import-Module $ExportUtilsPath -Force -ErrorAction Stop
        if ($GraphAccessToken -and -not [string]::IsNullOrWhiteSpace($GraphAccessToken)) {
            $null = Connect-MgGraphForReportSession -TenantId $GraphTenantId -GraphAccessToken $GraphAccessToken
        } elseif ($GraphTenantId -and -not [string]::IsNullOrWhiteSpace($GraphTenantId)) {
            $null = Connect-MgGraphForReportSession -TenantId $GraphTenantId
        } else {
            Connect-MgGraph -NoWelcome -ErrorAction SilentlyContinue | Out-Null
        }
        $dateArgs = if ($UseDateRange -and $StartDate -and $EndDate) { @{ StartDate = $StartDate; EndDate = $EndDate } } else { @{ DaysBack = $DaysBack } }
        switch ($CollectorName) {
            'AuditLogs' { return Get-GraphAuditLogs @dateArgs -SelectedUsers $SelectedUsers }
            'CAPolicies' { Import-Module $SecurityAnalysisPath -Force -ErrorAction SilentlyContinue; return Get-ConditionalAccessPolicies -ErrorAction Stop }
            'AppRegistrations' { Import-Module $SecurityAnalysisPath -Force -ErrorAction SilentlyContinue; return Get-AppRegistrations -ErrorAction Stop }
            'SharePointActivity' { return Get-SharePointActivityLogs @dateArgs -SelectedUsers $SelectedUsers }
            'OneDriveActivity' { return Get-OneDriveActivityLogs @dateArgs -SelectedUsers $SelectedUsers }
            'TeamsActivity' { return Get-TeamsActivityLogs @dateArgs -SelectedUsers $SelectedUsers }
            'SharePointSharing' { return Get-SharePointSharingLinks -SelectedUsers $SelectedUsers }
            'SharePointFileSharingLinks' { return Get-SharePointFileSharingLinks -SelectedUsers $SelectedUsers }
            'SecurityAlerts' { return Get-SecurityAlerts @dateArgs -SelectedUsers $SelectedUsers }
            'SecurityIncidents' { return Get-SecurityIncidents @dateArgs }
            'MfaCoverage' { return Get-MfaCoverageReport -SelectedUsers $SelectedUsers }
            'UserSecurityGroups' { return Get-UserSecurityGroupsReport -SelectedUsers $SelectedUsers }
            default { return $null }
        }
    }
    $collectorNames = [System.Collections.ArrayList]::new()
    if ($Params.IncludeAuditLogs) { [void]$collectorNames.Add('AuditLogs') }
    if ($Params.IncludeConditionalAccessPolicies -and (Test-Path $securityAnalysisPath)) { [void]$collectorNames.Add('CAPolicies') }
    if ($Params.IncludeAppRegistrations -and (Test-Path $securityAnalysisPath)) { [void]$collectorNames.Add('AppRegistrations') }
    # SP/OD UAL subsets are skipped when full UAL is also requested (avoids ~2x duplicate CSV materialization).
    $skipSpOdDup = ($Params.IncludeUnifiedAuditLogs -eq $true)
    if ($Params.IncludeSharePointActivity -and -not $skipSpOdDup) { [void]$collectorNames.Add('SharePointActivity') }
    if ($Params.IncludeOneDriveActivity -and -not $skipSpOdDup) { [void]$collectorNames.Add('OneDriveActivity') }
    if ($Params.IncludeTeamsActivity) { [void]$collectorNames.Add('TeamsActivity') }
    if ($Params.IncludeSharePointSharing) { [void]$collectorNames.Add('SharePointSharing') }
    if ($Params.IncludeSharePointFileSharingLinks) { [void]$collectorNames.Add('SharePointFileSharingLinks') }
    if ($Params.IncludeSecurityAlerts) { [void]$collectorNames.Add('SecurityAlerts') }
    if ($Params.IncludeSecurityIncidents) { [void]$collectorNames.Add('SecurityIncidents') }
    if ($Params.IncludeMfaCoverage) { [void]$collectorNames.Add('MfaCoverage'); [void]$collectorNames.Add('UserSecurityGroups') }
    if ($collectorNames.Count -eq 0) { return $r }
    $iss = [System.Management.Automation.Runspaces.InitialSessionState]::CreateDefault2()
    $iss.ImportPSModule($exportUtilsPath)
    foreach ($mod in @('Microsoft.Graph.Authentication', 'Microsoft.Graph.Reports', 'Microsoft.Graph.Users', 'Microsoft.Graph.Identity.SignIns', 'Microsoft.Graph.Applications', 'Microsoft.Graph.Identity.ConditionalAccess')) {
        try { $iss.ImportPSModule($mod) } catch { }
    }
    $runspacePool = [runspacefactory]::CreateRunspacePool(1, [Math]::Min(8, [Math]::Max(1, $collectorNames.Count)), $iss, $Host)
    $runspacePool.Open()
    $jobs = New-Object System.Collections.ArrayList
    foreach ($name in $collectorNames) {
        $ps = [PowerShell]::Create()
        $ps.RunspacePool = $runspacePool
        $tok = if ($Params.ContainsKey('GraphTenantId')) { $Params.GraphTenantId } else { $null }
        $accessTok = if ($Params.ContainsKey('GraphAccessToken')) { $Params.GraphAccessToken } else { $null }
        $null = $ps.AddScript($collectorScript).AddArgument($name).AddArgument($Params.DaysBack).AddArgument($Params.SelectedUsers).AddArgument($exportUtilsPath).AddArgument($securityAnalysisPath).AddArgument(($Params.UseDateRange -eq $true)).AddArgument($Params.StartDate).AddArgument($Params.EndDate).AddArgument($tok).AddArgument($accessTok)
        $jobs.Add(@{ Name = $name; PowerShell = $ps; Handle = $ps.BeginInvoke() }) | Out-Null
    }
    foreach ($j in $jobs) {
        try {
            $result = $j.PowerShell.EndInvoke($j.Handle)
            $val = if ($result -and $result.Count -gt 0) { $result[0] } else { $result }
            switch ($j.Name) {
                'AuditLogs' { $r.AuditLogs = $val }
                'CAPolicies' { $r.ConditionalAccessPolicies = $val }
                'AppRegistrations' { $r.AppRegistrations = $val }
                'SharePointActivity' { $r.SharePointActivity = $val }
                'OneDriveActivity' { $r.OneDriveActivity = $val }
                'TeamsActivity' { $r.TeamsActivity = $val }
                'SharePointSharing' { $r.SharePointSharing = $val }
                'SharePointFileSharingLinks' { $r.SharePointFileSharingLinks = $val }
                'SecurityAlerts' { $r.SecurityAlerts = $val }
                'SecurityIncidents' { $r.SecurityIncidents = $val }
                'MfaCoverage' { $r.MfaCoverage = $val }
                'UserSecurityGroups' { $r.UserSecurityGroups = $val }
            }
        } catch { }
        $j.PowerShell.Dispose()
    }
    $runspacePool.Close()
    $runspacePool.Dispose()
    return $r
}

function New-SecurityInvestigationReport {
    param(
        [Parameter(Mandatory=$false)]
        [string]$InvestigatorName = "Security Administrator",
        [Parameter(Mandatory=$false)]
        [string]$CompanyName = "Organization",
        [Parameter(Mandatory=$false)]
        [int]$DaysBack = 10,
        [Parameter(Mandatory=$false)]
        [object]$StatusLabel,
        [Parameter(Mandatory=$false)]
        [object]$MainForm,
        [Parameter(Mandatory=$false)]
        [string]$OutputFolder,
        [Parameter(Mandatory=$false)]
        [bool]$IncludeMessageTrace = $true,
        [Parameter(Mandatory=$false)]
        [bool]$IncludeInboxRules = $true,
        [Parameter(Mandatory=$false)]
        [bool]$IncludeTransportRules = $true,
        [Parameter(Mandatory=$false)]
        [bool]$IncludeMailFlowConnectors = $true,
        [Parameter(Mandatory=$false)]
        [bool]$IncludeMailboxForwarding = $true,
        [Parameter(Mandatory=$false)]
        [bool]$IncludeMailboxForwardingTenantHunt = $false,
        [Parameter(Mandatory=$false)]
        [bool]$IncludeAuditLogs = $true,
        [Parameter(Mandatory=$false)]
        [bool]$IncludeConditionalAccessPolicies = $true,
        [Parameter(Mandatory=$false)]
        [bool]$IncludeAppRegistrations = $true,
        [Parameter(Mandatory=$false)]
        [bool]$IncludeSignInLogs = $false,
        [Parameter(Mandatory=$false)]
        [bool]$IncludeIntuneDevices = $false,
        [Parameter(Mandatory=$false)]
        [bool]$IncludeMfaCoverage = $false,
        [Parameter(Mandatory=$false)]
        [int]$SignInLogsDaysBack = 7,
        [Parameter(Mandatory=$false)]
        [int]$MessageTraceDaysBack = 10,
        [Parameter(Mandatory=$false)]
        [string[]]$MessageTraceStatuses = @(),
        [Parameter(Mandatory=$false)]
        [DateTime]$StartDate = [DateTime]::MinValue,
        [Parameter(Mandatory=$false)]
        [DateTime]$EndDate = [DateTime]::MinValue,
        [Parameter(Mandatory=$false)]
        [array]$SelectedUsers = @(),
        [Parameter(Mandatory=$false)]
        [string[]]$TicketNumbers = @(),
        [Parameter(Mandatory=$false)]
        [string]$TicketContent = '',
        [Parameter(Mandatory=$false)]
        [bool]$IncludeSharePointActivity = $true,
        [Parameter(Mandatory=$false)]
        [bool]$IncludeOneDriveActivity = $true,
        [Parameter(Mandatory=$false)]
        [bool]$IncludeTeamsActivity = $true,
        [Parameter(Mandatory=$false)]
        [bool]$IncludeSharePointSharing = $true,
        [Parameter(Mandatory=$false)]
        [bool]$IncludeSecurityAlerts = $true,
        [Parameter(Mandatory=$false)]
        [bool]$IncludeSecurityIncidents = $true,
        [Parameter(Mandatory=$false)]
        [bool]$IncludeAnonymousSharePointSharing = $false,
        [Parameter(Mandatory=$false)]
        [bool]$IncludeSharePointFileSharingLinks = $false,
        [Parameter(Mandatory=$false)]
        [bool]$IncludeDLPViolations = $false,
        [Parameter(Mandatory=$false)]
        [bool]$IncludeSharePointOneDriveFileActions = $false,
        [Parameter(Mandatory=$false)]
        [bool]$IncludeUnifiedAuditLogs = $true,
        [Parameter(Mandatory=$false)]
        [bool]$IncludeExchangeItemAggregated = $false,
        [Parameter(Mandatory=$false)]
        [bool]$IncludeUnifiedAuditLogRawAuditData = $false,
        [Parameter(Mandatory=$false)]
        [bool]$ExcludeUalNoiseOperations = $true,
        [Parameter(Mandatory=$false)]
        [array]$UnifiedAuditLogRecordTypes = $null,
        [Parameter(Mandatory=$false)]
        [scriptblock]$ProgressCallback = $null,
        [Parameter(Mandatory=$false)]
        [string]$SessionId = $null,
        [Parameter(Mandatory=$false)]
        [string]$StatusFile = $null,
        [Parameter(Mandatory=$false)]
        [switch]$NoParallel = $false,
        [Parameter(Mandatory=$false)]
        [string]$GraphAccessToken = $null,
        [Parameter(Mandatory=$false)]
        [string]$GraphTenantId = $null
    )

    try {
        if ($StatusLabel -and $StatusLabel.GetType().Name -eq "Label") {
            $StatusLabel.Text = "Starting comprehensive security investigation..."
        }
        if ($MainForm -and $MainForm.GetType().Name -eq "Form") {
            $MainForm.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
        }
    } catch {
        # Ignore Windows Forms errors when running outside GUI context
    }
    if ($ProgressCallback) { try { & $ProgressCallback "Starting report generation..." } catch {} }
    if (Get-Command Set-LogContext -ErrorAction SilentlyContinue) { Set-LogContext -CompanyName $CompanyName -TicketNumbers $TicketNumbers }
    if (Get-Command Write-Log -ErrorAction SilentlyContinue) { Write-Log -Message "Starting report generation" -Level Info -Component ExportUtils }

    $report = @{}
    $report.Timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $report.Investigator = $InvestigatorName
    $report.Company = $CompanyName
    Clear-UnifiedAuditLogPullCache
    # Closed window for all time-based collectors. DaysBack only seeds Start/End when missing.
    if (-not $PSBoundParameters.ContainsKey('DaysBack')) { $DaysBack = 10 }
    $useDateRange = $StartDate -and $EndDate -and $StartDate -ne [DateTime]::MinValue -and $EndDate -ne [DateTime]::MinValue -and $EndDate -ge $StartDate
    if (-not $useDateRange) {
        $EndDate = Get-Date
        $StartDate = $EndDate.AddDays(-[Math]::Max(1, $DaysBack))
        $useDateRange = $true
    }
    $effectiveDaysBack = [Math]::Max(1, [int][Math]::Ceiling(($EndDate - $StartDate).TotalDays))
    $report.DaysAnalyzed = $effectiveDaysBack
    $report.StartDate = $StartDate
    $report.EndDate = $EndDate
    $report.DataSources = @("Exchange Online", "Microsoft Graph", "Entra ID")
    $report.FilePaths = @{}
    $report.TicketNumbers = $TicketNumbers
    $report.TicketContent = $TicketContent

    # Resolve output folder (tenant-scoped/timestamped)
    try {
        if ([string]::IsNullOrWhiteSpace($OutputFolder)) {
            # MyDocuments is empty on Linux; Get-EoaDocumentsFolder falls back to $HOME/Documents.
            $docsRoot = if (Get-Command Get-EoaDocumentsFolder -ErrorAction SilentlyContinue) {
                Get-EoaDocumentsFolder
            } else {
                $d = [Environment]::GetFolderPath('MyDocuments')
                if ([string]::IsNullOrWhiteSpace($d)) {
                    $home = [string]$env:HOME
                    if ([string]::IsNullOrWhiteSpace($home)) { $home = '/var/lib/exchangeonlineanalyzer' }
                    $d = Join-Path $home 'Documents'
                }
                $d
            }
            $root = Join-Path -Path $docsRoot -ChildPath "ExchangeOnlineAnalyzer\SecurityInvestigation"

            # Try to get tenant display name for folder scoping
            $tenantName = $null
            try {
                # Prefer BrowserIntegration helper for a unified identity fetch
                $bi = Join-Path $PSScriptRoot 'BrowserIntegration.psm1'
                if (Test-Path $bi) { Import-Module $bi -Force -ErrorAction SilentlyContinue }
                $ti = $null; try { $ti = Get-TenantIdentity } catch {}
                if ($ti) { if ($ti.TenantDisplayName) { $tenantName = $ti.TenantDisplayName } elseif ($ti.PrimaryDomain) { $tenantName = $ti.PrimaryDomain } }
                if (-not $tenantName) {
                    # Fallback to EXO org display name if available
                    try { $org = Get-OrganizationConfig -ErrorAction Stop; if ($org.DisplayName) { $tenantName = $org.DisplayName } elseif ($org.Name) { $tenantName = $org.Name } } catch {}
                }
            } catch {}

            if (-not $tenantName -or [string]::IsNullOrWhiteSpace($tenantName)) { $tenantName = 'Tenant' }

            # Sanitize folder name
            $invalid = [System.IO.Path]::GetInvalidFileNameChars()
            $safeName = ($tenantName.ToCharArray() | ForEach-Object { if ($invalid -contains $_) { '-' } else { $_ } }) -join ''
            $safeName = ($safeName -replace '\s+', ' ').Trim()
            if ($safeName.Length -gt 80) { $safeName = $safeName.Substring(0,80) }

            $tenantRoot = Join-Path $root $safeName
            $ts   = Get-Date -Format "yyyyMMdd_HHmmss"
            $OutputFolder = Join-Path $tenantRoot $ts
        }
        if (-not (Test-Path $OutputFolder)) { New-Item -ItemType Directory -Path $OutputFolder -Force | Out-Null }
        $report.OutputFolder = $OutputFolder
    } catch {
        Write-Warning "Could not create report output folder: $($_.Exception.Message)"
    }

    # Check connections (robust detection outside UI context)
    $exchangeConnected = $false
    try {
        # Lightweight call; succeeds only when connected to EXO
        $orgCfg = Get-OrganizationConfig -ErrorAction Stop
        $exchangeConnected = $true
        # Backfill report company when caller left the default placeholder
        if (([string]::IsNullOrWhiteSpace($report.Company) -or $report.Company -eq 'Organization') -and $orgCfg) {
            if ($orgCfg.DisplayName) { $report.Company = [string]$orgCfg.DisplayName }
            elseif ($orgCfg.Name) { $report.Company = [string]$orgCfg.Name }
        }
    } catch {
        # Fallback to UI flag if present
        if (Get-Variable -Name currentExchangeConnection -Scope Script -ErrorAction SilentlyContinue) {
            $exchangeConnected = ($script:currentExchangeConnection -eq $true)
        }
    }

    $graphConnected = $false
    try {
        $mgCtx = Get-MgContext -ErrorAction Stop
        if ($mgCtx -and $mgCtx.Account) { $graphConnected = $true }
    } catch {
        # Fallback to legacy/global flag if present
        if (Get-Variable -Name graphConnection -Scope Global -ErrorAction SilentlyContinue) {
            $graphConnected = ($global:graphConnection -ne $null)
        } elseif (Get-Variable -Name graphConnection -Scope Script -ErrorAction SilentlyContinue) {
            $graphConnected = ($script:graphConnection -ne $null)
        }
    }

    # If Graph not connected, try Windows Credential Manager (app-only creds)
    if (-not $graphConnected -and -not $GraphAccessToken) {
        $tenantId = Get-CurrentTenantId
        $graphAppMod = Join-Path $PSScriptRoot 'GraphAppCredential.psm1'
        if ($tenantId -and (Test-Path $graphAppMod)) {
            try {
                Import-Module $graphAppMod -Force -ErrorAction Stop
                $wcmFail = $null
                $wcmToken = Get-GraphAppTokenFromWCM -TenantId $tenantId -FailureVariable wcmFail
                if ($wcmToken) {
                    $GraphAccessToken = $wcmToken
                    if (-not $GraphTenantId) { $GraphTenantId = $tenantId }
                    $graphConnected = $true
                    if (Get-Command Write-Log -ErrorAction SilentlyContinue) { Write-Log -Message "Using Graph app credentials from Windows Credential Manager" -Level Info -Component ExportUtils }
                }
                elseif ($wcmFail) {
                    Write-Warning "Graph app-only token from WCM failed: $wcmFail"
                    if (Get-Command Write-Log -ErrorAction SilentlyContinue) { Write-Log -Message "WCM Graph token failed: $wcmFail" -Level Warning -Component ExportUtils }
                }
            } catch {}
        }
    }
    # Token passed from caller (e.g. GUI WCM lookup) counts as Graph connected
    if ($GraphAccessToken -and -not [string]::IsNullOrWhiteSpace($GraphAccessToken)) { $graphConnected = $true }
    if (-not $GraphAccessToken -and $GraphTenantId -and -not [string]::IsNullOrWhiteSpace($GraphTenantId)) {
        $graphAppMod = Join-Path $PSScriptRoot 'GraphAppCredential.psm1'
        if (Test-Path $graphAppMod) {
            try {
                Import-Module $graphAppMod -Force -ErrorAction SilentlyContinue
                $wcmToken = Get-GraphAppTokenFromWCM -TenantId $GraphTenantId
                if ($wcmToken) {
                    $GraphAccessToken = $wcmToken
                    $graphConnected = $true
                }
            } catch {}
        }
    }
    if ($GraphAccessToken -and -not [string]::IsNullOrWhiteSpace($GraphAccessToken)) {
        Set-GraphRestBearerToken -Token $GraphAccessToken
    }

    if (-not $exchangeConnected) {
        Write-Warning "Exchange Online connection required for complete analysis"
        $report.ExchangeConnection = "Not Connected"
    } else {
        $report.ExchangeConnection = "Connected"
    }

    if (-not $graphConnected) {
        Write-Warning "Microsoft Graph connection required for complete analysis"
        $report.GraphConnection = "Not Connected"
    } else {
        $report.GraphConnection = "Connected"
    }

    if ($ProgressCallback) { try { & $ProgressCallback "Connections verified. Starting data collection..." } catch {} }
    if (Get-Command Write-Log -ErrorAction SilentlyContinue) {
        Write-Log -Message "Connections verified. Exchange=$exchangeConnected Graph=$graphConnected" -Level Info -Component ExportUtils
    }

    # Collect data - parallel when GUI context; or when worker has Graph token (token passing avoids extra auth prompts)
    $hasTokenForParallel = ($GraphTenantId -and -not [string]::IsNullOrWhiteSpace($GraphTenantId)) -or ($GraphAccessToken -and -not [string]::IsNullOrWhiteSpace($GraphAccessToken))
    $useParallelCollection = $exchangeConnected -and $graphConnected -and (
        ($MainForm -and $StatusLabel -and -not $NoParallel -and -not $StatusFile) -or
        ($hasTokenForParallel -and $StatusFile -and -not $NoParallel)
    )
    $exchangeResult = @{}
    $graphResult = @{}

    if ($useParallelCollection) {
        try {
            $exportUtilsPath = Join-Path $PSScriptRoot 'ExportUtils.psm1'
            $params = @{
                DaysBack = $DaysBack
                MessageTraceDaysBack = $MessageTraceDaysBack
                MessageTraceStatuses = $MessageTraceStatuses
                SignInLogsDaysBack = $SignInLogsDaysBack
                StartDate = $StartDate
                EndDate = $EndDate
                UseDateRange = $useDateRange
                SelectedUsers = $SelectedUsers
                UseSequentialInboxRules = (-not $MainForm -or -not $StatusLabel)  # Worker/runspace: avoid parallel inbox rules to prevent extra auth prompts
                IncludeMessageTrace = $IncludeMessageTrace
                IncludeInboxRules = $IncludeInboxRules
                IncludeTransportRules = $IncludeTransportRules
                IncludeMailFlowConnectors = $IncludeMailFlowConnectors
                IncludeMailboxForwarding = $IncludeMailboxForwarding
                IncludeMailboxForwardingTenantHunt = $IncludeMailboxForwardingTenantHunt
                IncludeUnifiedAuditLogs = $IncludeUnifiedAuditLogs
                IncludeExchangeItemAggregated = $IncludeExchangeItemAggregated
                UnifiedAuditLogRecordTypes = $UnifiedAuditLogRecordTypes
                IncludeAuditLogs = $IncludeAuditLogs
                IncludeSignInLogs = $IncludeSignInLogs
                IncludeIntuneDevices = $IncludeIntuneDevices
                IncludeMfaCoverage = $IncludeMfaCoverage
                IncludeConditionalAccessPolicies = $IncludeConditionalAccessPolicies
                IncludeAppRegistrations = $IncludeAppRegistrations
                IncludeSharePointActivity = $IncludeSharePointActivity
                IncludeOneDriveActivity = $IncludeOneDriveActivity
                IncludeTeamsActivity = $IncludeTeamsActivity
                IncludeSharePointSharing = $IncludeSharePointSharing
                IncludeAnonymousSharePointSharing = $IncludeAnonymousSharePointSharing
                IncludeSharePointFileSharingLinks = $IncludeSharePointFileSharingLinks
                IncludeDLPViolations = $IncludeDLPViolations
                IncludeSharePointOneDriveFileActions = $IncludeSharePointOneDriveFileActions
                IncludeSecurityAlerts = $IncludeSecurityAlerts
                IncludeSecurityIncidents = $IncludeSecurityIncidents
                SessionId = $SessionId
                CompanyName = $CompanyName
                TicketNumbers = $TicketNumbers
                StatusFile = $StatusFile
                GraphTenantId = $GraphTenantId
                GraphAccessToken = $GraphAccessToken
            }

            # When token passing (worker): Exchange runs in main thread (reuse session, no extra auth); Graph in runspace with token
            # When GUI: both run in runspaces (Exchange runspace may prompt if cache not shared)
            $useHybridParallel = $hasTokenForParallel

            $exchangeScript = {
                param($ExportUtilsPath, $Params)
                # Import ExportUtils module in this runspace (modules from parent session are not available in runspaces)
                Import-Module $ExportUtilsPath -Force -ErrorAction Stop
                try { Initialize-Logger -MinLevel Info -ConsoleOutput $false -Component 'ExchangeRS' -SessionId $Params.SessionId -CompanyName $Params.CompanyName -TicketNumbers $Params.TicketNumbers | Out-Null } catch {}
                $writeStatus = { param($m) Write-ExportStatusLine -StatusFile $Params.StatusFile -Message $m }
                # Reuse cached Exchange connection if available (EXO v2 token cache)
                if (Get-Command Write-Log -ErrorAction SilentlyContinue) { Write-Log -Message "Exchange runspace: connecting..." -Level Info -Component ExchangeRS }
                try { & $writeStatus "Exchange runspace: connecting..." } catch {}
                Connect-ExchangeOnline -ShowBanner:$false -ErrorAction SilentlyContinue | Out-Null
                $r = @{}
                if ($Params.IncludeMessageTrace) {
                    if (Get-Command Write-Log -ErrorAction SilentlyContinue) { Write-Log -Message "Exchange runspace: collecting message trace..." -Level Info -Component ExchangeRS }
                    try { & $writeStatus "Exchange runspace: collecting message trace..." } catch {}
                    $r.MessageTrace = if ($Params.UseDateRange -and $Params.StartDate -and $Params.EndDate) { Get-ExchangeMessageTrace -StartDate $Params.StartDate -EndDate $Params.EndDate -SelectedUsers $Params.SelectedUsers -Status $Params.MessageTraceStatuses -StatusFile $Params.StatusFile } else { Get-ExchangeMessageTrace -DaysBack $Params.MessageTraceDaysBack -SelectedUsers $Params.SelectedUsers -Status $Params.MessageTraceStatuses -StatusFile $Params.StatusFile }
                    if (Get-Command Write-Log -ErrorAction SilentlyContinue) { Write-Log -Message "Exchange runspace: message trace done ($($r.MessageTrace.Count) entries)" -Level Info -Component ExchangeRS }
                    try { & $writeStatus "Exchange runspace: message trace done ($($r.MessageTrace.Count) entries)" } catch {}
                }
                if ($Params.IncludeInboxRules) {
                    if (Get-Command Write-Log -ErrorAction SilentlyContinue) { Write-Log -Message "Exchange runspace: collecting inbox rules..." -Level Info -Component ExchangeRS }
                    try { & $writeStatus "Exchange runspace: collecting inbox rules..." } catch {}
                    $r.InboxRules = Get-ExchangeInboxRules -SelectedUsers $Params.SelectedUsers -ForceSequential $Params.UseSequentialInboxRules
                    if (Get-Command Write-Log -ErrorAction SilentlyContinue) { Write-Log -Message "Exchange runspace: inbox rules done ($($r.InboxRules.Count) entries)" -Level Info -Component ExchangeRS }
                    try { & $writeStatus "Exchange runspace: inbox rules done ($($r.InboxRules.Count) entries)" } catch {}
                }
                if ($Params.IncludeTransportRules) {
                    if (Get-Command Write-Log -ErrorAction SilentlyContinue) { Write-Log -Message "Exchange runspace: collecting transport rules..." -Level Info -Component ExchangeRS }
                    try { & $writeStatus "Exchange runspace: collecting transport rules..." } catch {}
                    $r.TransportRules = Get-ExchangeTransportRules
                    if (Get-Command Write-Log -ErrorAction SilentlyContinue) { Write-Log -Message "Exchange runspace: transport rules done ($($r.TransportRules.Count) entries)" -Level Info -Component ExchangeRS }
                    try { & $writeStatus "Exchange runspace: transport rules done ($($r.TransportRules.Count) entries)" } catch {}
                }
                if ($Params.IncludeMailFlowConnectors) {
                    if (Get-Command Write-Log -ErrorAction SilentlyContinue) { Write-Log -Message "Exchange runspace: collecting mail flow connectors..." -Level Info -Component ExchangeRS }
                    try { & $writeStatus "Exchange runspace: collecting mail flow connectors..." } catch {}
                    $r.MailFlowConnectors = Get-MailFlowConnectors
                    if (Get-Command Write-Log -ErrorAction SilentlyContinue) { Write-Log -Message "Exchange runspace: mail flow connectors done ($($r.MailFlowConnectors.Count) entries)" -Level Info -Component ExchangeRS }
                    try { & $writeStatus "Exchange runspace: mail flow connectors done ($($r.MailFlowConnectors.Count) entries)" } catch {}
                }
                if ($Params.IncludeMailboxForwarding) {
                    if (Get-Command Write-Log -ErrorAction SilentlyContinue) { Write-Log -Message "Exchange runspace: collecting mailbox forwarding..." -Level Info -Component ExchangeRS }
                    try { & $writeStatus "Exchange runspace: collecting mailbox forwarding..." } catch {}
                    $r.MailboxForwarding = Get-MailboxForwardingAndDelegation -SelectedUsers $Params.SelectedUsers -IncludeTenantWideDelegateHunt:($Params.IncludeMailboxForwardingTenantHunt -eq $true)
                    if (Get-Command Write-Log -ErrorAction SilentlyContinue) { Write-Log -Message "Exchange runspace: mailbox forwarding done ($($r.MailboxForwarding.Count) mailboxes)" -Level Info -Component ExchangeRS }
                    try { & $writeStatus "Exchange runspace: mailbox forwarding done ($($r.MailboxForwarding.Count) mailboxes)" } catch {}
                }
                # Prefetch UAL for Exchange consumers only. Interactive Entra sign-ins come from Graph.
                Invoke-UnifiedAuditLogPrefetchForReport -StartDate $Params.StartDate -EndDate $Params.EndDate -DaysBack $Params.DaysBack -SelectedUsers $Params.SelectedUsers -StatusFile $Params.StatusFile -UseDateRange:($Params.UseDateRange -eq $true) -IncludeUnifiedAuditLogs:($Params.IncludeUnifiedAuditLogs -eq $true) -IncludeExchangeItemAggregated:($Params.IncludeExchangeItemAggregated -eq $true) -UnifiedAuditLogRecordTypes $Params.UnifiedAuditLogRecordTypes -IncludeSharePointOneDriveFileActions:($Params.IncludeSharePointOneDriveFileActions -eq $true) -IncludeAnonymousSharePointSharing:($Params.IncludeAnonymousSharePointSharing -eq $true) -IncludeDLPViolations:($Params.IncludeDLPViolations -eq $true) -IncludeSignInLogs:$false
                if ($Params.IncludeUnifiedAuditLogs) {
                    try {
                        if (Get-Command Write-Log -ErrorAction SilentlyContinue) { Write-Log -Message "Exchange runspace: collecting unified audit logs..." -Level Info -Component ExchangeRS }
                        try { & $writeStatus "Exchange runspace: collecting unified audit logs... (this may take 10+ minutes)" } catch {}
                        $r.UnifiedAuditLogs = if ($Params.UseDateRange -and $Params.StartDate -and $Params.EndDate) { Get-UnifiedAuditLogs -StartDate $Params.StartDate -EndDate $Params.EndDate -SelectedUsers $Params.SelectedUsers -StatusFile $Params.StatusFile -RecordTypes $Params.UnifiedAuditLogRecordTypes -IncludeExchangeItemAggregated:($Params.IncludeExchangeItemAggregated -eq $true) } else { Get-UnifiedAuditLogs -DaysBack $Params.DaysBack -SelectedUsers $Params.SelectedUsers -StatusFile $Params.StatusFile -RecordTypes $Params.UnifiedAuditLogRecordTypes -IncludeExchangeItemAggregated:($Params.IncludeExchangeItemAggregated -eq $true) }
                        if (Get-Command Write-Log -ErrorAction SilentlyContinue) { Write-Log -Message "Exchange runspace: unified audit logs done ($($r.UnifiedAuditLogs.Count) entries)" -Level Info -Component ExchangeRS }
                        try { & $writeStatus "Exchange runspace: unified audit logs done ($($r.UnifiedAuditLogs.Count) entries)" } catch {}
                    }
                    catch {
                        $r.UnifiedAuditLogs = @(); $r.UnifiedAuditLogsError = $_.Exception.Message
                        if (Get-Command Write-Log -ErrorAction SilentlyContinue) { Write-Log -Message "Exchange runspace: unified audit logs failed - $($_.Exception.Message)" -Level Warning -Component ExchangeRS }
                        try { & $writeStatus "Exchange runspace: unified audit logs failed - $($_.Exception.Message)" } catch {}
                    }
                }
                if ($Params.IncludeSharePointOneDriveFileActions) {
                    try {
                        $fileActionTypes = @('SharePointFileOperation', 'SharePoint', 'SharePointSharingOperation', 'OneDrive')
                        try { & $writeStatus "Exchange runspace: collecting SharePoint/OneDrive file actions..." } catch {}
                        $r.SharePointOneDriveFileActions = if ($Params.UseDateRange -and $Params.StartDate -and $Params.EndDate) {
                            Get-UnifiedAuditLogs -StartDate $Params.StartDate -EndDate $Params.EndDate -SelectedUsers $Params.SelectedUsers -StatusFile $Params.StatusFile -RecordTypes $fileActionTypes
                        } else {
                            Get-UnifiedAuditLogs -DaysBack $Params.DaysBack -SelectedUsers $Params.SelectedUsers -StatusFile $Params.StatusFile -RecordTypes $fileActionTypes
                        }
                    } catch {
                        $r.SharePointOneDriveFileActions = @(); $r.SharePointOneDriveFileActionsError = $_.Exception.Message
                    }
                }
                if ($Params.IncludeAnonymousSharePointSharing) {
                    try {
                        try { & $writeStatus "Exchange runspace: collecting anonymous SharePoint sharing..." } catch {}
                        $r.AnonymousSharePointSharing = if ($Params.UseDateRange -and $Params.StartDate -and $Params.EndDate) {
                            Get-AnonymousSharePointSharing -StartDate $Params.StartDate -EndDate $Params.EndDate -SelectedUsers $Params.SelectedUsers
                        } else {
                            Get-AnonymousSharePointSharing -DaysBack $Params.DaysBack -SelectedUsers $Params.SelectedUsers
                        }
                    } catch {
                        $r.AnonymousSharePointSharing = @(); $r.AnonymousSharePointSharingError = $_.Exception.Message
                    }
                }
                if ($Params.IncludeDLPViolations) {
                    try {
                        try { & $writeStatus "Exchange runspace: collecting DLP violations..." } catch {}
                        $r.DLPViolations = if ($Params.UseDateRange -and $Params.StartDate -and $Params.EndDate) {
                            Get-DLPViolations -StartDate $Params.StartDate -EndDate $Params.EndDate -SelectedUsers $Params.SelectedUsers
                        } else {
                            Get-DLPViolations -DaysBack $Params.DaysBack -SelectedUsers $Params.SelectedUsers
                        }
                    } catch {
                        $r.DLPViolations = @(); $r.DLPViolationsError = $_.Exception.Message
                    }
                }
                if (Get-Command Write-Log -ErrorAction SilentlyContinue) { Write-Log -Message "Exchange runspace: complete" -Level Info -Component ExchangeRS }
                try { & $writeStatus "Exchange runspace: complete" } catch {}
                return $r
            }

            $graphScript = {
                param($ExportUtilsPath, $Params)
                # Import ExportUtils module in this runspace (modules from parent session are not available in runspaces)
                Import-Module $ExportUtilsPath -Force -ErrorAction Stop
                try { Initialize-Logger -MinLevel Info -ConsoleOutput $false -Component 'GraphRS' -SessionId $Params.SessionId -CompanyName $Params.CompanyName -TicketNumbers $Params.TicketNumbers | Out-Null } catch {}
                $writeStatus = { param($m) Write-ExportStatusLine -StatusFile $Params.StatusFile -Message $m }
                if (Get-Command Write-Log -ErrorAction SilentlyContinue) { Write-Log -Message "Graph runspace: connecting..." -Level Info -Component GraphRS }
                try { & $writeStatus "Graph runspace: connecting..." } catch {}
                if ($Params.GraphAccessToken -and -not [string]::IsNullOrWhiteSpace($Params.GraphAccessToken)) {
                    $null = Connect-MgGraphForReportSession -TenantId $Params.GraphTenantId -GraphAccessToken $Params.GraphAccessToken
                } elseif ($Params.GraphTenantId -and -not [string]::IsNullOrWhiteSpace($Params.GraphTenantId)) {
                    try {
                        $connected = Connect-MgGraphForReportSession -TenantId $Params.GraphTenantId
                        if ($connected) {
                            Write-ExportStatusLine -StatusFile $Params.StatusFile -Message 'Graph runspace: connected via WCM app credentials'
                        } elseif (-not $connected) {
                            Connect-MgGraph -NoWelcome -ErrorAction SilentlyContinue | Out-Null
                        }
                    } catch {
                        Write-ExportStatusLine -StatusFile $Params.StatusFile -Message "Graph runspace: WCM connect failed ($($_.Exception.Message)), falling back to Connect-MgGraph"
                        Connect-MgGraph -NoWelcome -ErrorAction SilentlyContinue | Out-Null
                    }
                } else {
                    Connect-MgGraph -NoWelcome -ErrorAction SilentlyContinue | Out-Null
                }
                $r = @{}
                if ($Params.IncludeAuditLogs) {
                    if (Get-Command Write-Log -ErrorAction SilentlyContinue) { Write-Log -Message "Graph runspace: collecting audit logs..." -Level Info -Component GraphRS }
                    try { & $writeStatus "Graph runspace: collecting audit logs..." } catch {}
                    $r.AuditLogs = if ($Params.UseDateRange -and $Params.StartDate -and $Params.EndDate) { Get-GraphAuditLogs -StartDate $Params.StartDate -EndDate $Params.EndDate -SelectedUsers $Params.SelectedUsers } else { Get-GraphAuditLogs -DaysBack $Params.DaysBack -SelectedUsers $Params.SelectedUsers }
                    if (Get-Command Write-Log -ErrorAction SilentlyContinue) { Write-Log -Message "Graph runspace: audit logs done ($($r.AuditLogs.Count) entries)" -Level Info -Component GraphRS }
                    try { & $writeStatus "Graph runspace: audit logs done ($($r.AuditLogs.Count) entries)" } catch {}
                }
                if ($Params.IncludeSignInLogs) {
                    try {
                        if (Get-Command Write-Log -ErrorAction SilentlyContinue) { Write-Log -Message "Graph runspace: collecting interactive sign-in logs..." -Level Info -Component GraphRS }
                        try { & $writeStatus "Graph runspace: collecting interactive Entra sign-in logs..." } catch {}
                        $signInReport = @{ SignInLogs = @(); SignInLogsError = $null; SignInLogsCoverageNote = $null }
                        $null = Add-GraphSignInLogsToReport -Report $signInReport -DaysBack $Params.SignInLogsDaysBack -StartDate $Params.StartDate -EndDate $Params.EndDate -SelectedUsers $Params.SelectedUsers -StatusFile $Params.StatusFile
                        $r.SignInLogs = $signInReport.SignInLogs
                        $r.SignInLogsError = $signInReport.SignInLogsError
                        $r.SignInLogsCoverageNote = $signInReport.SignInLogsCoverageNote
                        $r.SignInLogsLicenseLimited = [bool]$signInReport.SignInLogsLicenseLimited
                        $r.SignInLogsPortalUrl = $signInReport.SignInLogsPortalUrl
                        if (Get-Command Write-Log -ErrorAction SilentlyContinue) { Write-Log -Message "Graph runspace: sign-in logs done ($($r.SignInLogs.Count) entries)" -Level Info -Component GraphRS }
                        try { & $writeStatus "Graph runspace: sign-in logs done ($($r.SignInLogs.Count) entries)" } catch {}
                    } catch {
                        $r.SignInLogs = @()
                        $r.SignInLogsError = $_.Exception.Message
                    }
                }
                if ($Params.IncludeIntuneDevices) {
                    try {
                        $r.IntuneDevices = Get-IntuneDeviceComplianceRecords -SelectedUsers $Params.SelectedUsers -DeviceIds @()
                    }
                    catch { $r.IntuneDevices = @(); $r.IntuneDevicesError = $_.Exception.Message }
                }
                if ($Params.IncludeMfaCoverage) {
                    try { $r.MfaCoverage = Get-MfaCoverageReport -SelectedUsers $Params.SelectedUsers; $r.UserSecurityGroups = Get-UserSecurityGroupsReport -SelectedUsers $Params.SelectedUsers }
                    catch { $r.MfaCoverage = $null; $r.UserSecurityGroups = $null }
                }
                $securityAnalysisModule = Join-Path (Split-Path $ExportUtilsPath) "SecurityAnalysis.psm1"
                if (Test-Path $securityAnalysisModule) {
                    Import-Module $securityAnalysisModule -Force -ErrorAction SilentlyContinue
                    if ($Params.IncludeConditionalAccessPolicies) { try { $r.ConditionalAccessPolicies = Get-ConditionalAccessPolicies -ErrorAction Stop } catch { $r.ConditionalAccessPolicies = @(); $r.CAPoliciesError = $_.Exception.Message } }
                    if ($Params.IncludeAppRegistrations) { try { $r.AppRegistrations = Get-AppRegistrations -ErrorAction Stop } catch { $r.AppRegistrations = @(); $r.AppRegistrationsError = $_.Exception.Message } }
                }
                if ($Params.IncludeSharePointActivity) { try { $r.SharePointActivity = if ($Params.UseDateRange -and $Params.StartDate -and $Params.EndDate) { Get-SharePointActivityLogs -StartDate $Params.StartDate -EndDate $Params.EndDate -SelectedUsers $Params.SelectedUsers } else { Get-SharePointActivityLogs -DaysBack $Params.DaysBack -SelectedUsers $Params.SelectedUsers } } catch { $r.SharePointActivity = @(); $r.SharePointActivityError = $_.Exception.Message } }
                if ($Params.IncludeOneDriveActivity) { try { $r.OneDriveActivity = if ($Params.UseDateRange -and $Params.StartDate -and $Params.EndDate) { Get-OneDriveActivityLogs -StartDate $Params.StartDate -EndDate $Params.EndDate -SelectedUsers $Params.SelectedUsers } else { Get-OneDriveActivityLogs -DaysBack $Params.DaysBack -SelectedUsers $Params.SelectedUsers } } catch { $r.OneDriveActivity = @(); $r.OneDriveActivityError = $_.Exception.Message } }
                if ($Params.IncludeTeamsActivity) { try { $r.TeamsActivity = if ($Params.UseDateRange -and $Params.StartDate -and $Params.EndDate) { Get-TeamsActivityLogs -StartDate $Params.StartDate -EndDate $Params.EndDate -SelectedUsers $Params.SelectedUsers } else { Get-TeamsActivityLogs -DaysBack $Params.DaysBack -SelectedUsers $Params.SelectedUsers } } catch { $r.TeamsActivity = @(); $r.TeamsActivityError = $_.Exception.Message } }
                if ($Params.IncludeSharePointSharing) { try { $r.SharePointSharing = Get-SharePointSharingLinks -SelectedUsers $Params.SelectedUsers } catch { $r.SharePointSharing = @(); $r.SharePointSharingError = $_.Exception.Message } }
                if ($Params.IncludeSharePointFileSharingLinks) { try { $r.SharePointFileSharingLinks = Get-SharePointFileSharingLinks -SelectedUsers $Params.SelectedUsers } catch { $r.SharePointFileSharingLinks = @(); $r.SharePointFileSharingLinksError = $_.Exception.Message } }
                if ($Params.IncludeSecurityAlerts) { try { $r.SecurityAlerts = if ($Params.UseDateRange -and $Params.StartDate -and $Params.EndDate) { Get-SecurityAlerts -StartDate $Params.StartDate -EndDate $Params.EndDate -SelectedUsers $Params.SelectedUsers } else { Get-SecurityAlerts -DaysBack $Params.DaysBack -SelectedUsers $Params.SelectedUsers } } catch { $r.SecurityAlerts = @(); $r.SecurityAlertsError = $_.Exception.Message } }
                if ($Params.IncludeSecurityIncidents) { try { $r.SecurityIncidents = if ($Params.UseDateRange -and $Params.StartDate -and $Params.EndDate) { Get-SecurityIncidents -StartDate $Params.StartDate -EndDate $Params.EndDate } else { Get-SecurityIncidents -DaysBack $Params.DaysBack } } catch { $r.SecurityIncidents = @(); $r.SecurityIncidentsError = $_.Exception.Message } }
                if (Get-Command Write-Log -ErrorAction SilentlyContinue) { Write-Log -Message "Graph runspace: complete" -Level Info -Component GraphRS }
                try { & $writeStatus "Graph runspace: complete" } catch {}
                return $r
            }

            $iss = [System.Management.Automation.Runspaces.InitialSessionState]::CreateDefault2()
            $iss.ImportPSModule((Join-Path $PSScriptRoot 'ExportUtils.psm1'))
            $graphAppModPath = Join-Path $PSScriptRoot 'GraphAppCredential.psm1'
            if (Test-Path $graphAppModPath) { $iss.ImportPSModule($graphAppModPath) }
            $loggingPath = Join-Path $PSScriptRoot 'Logging.psm1'
            if (Test-Path $loggingPath) { $iss.ImportPSModule($loggingPath) }
            foreach ($mod in @('ExchangeOnlineManagement')) {
                try { $iss.ImportPSModule($mod) } catch { }
            }

            $statusMsg = "Collecting Exchange and Graph data in parallel... This may take several minutes."
            if ($StatusLabel -and $StatusLabel.GetType().Name -eq "Label") { $StatusLabel.Text = $statusMsg }
            if ($ProgressCallback) { try { & $ProgressCallback $statusMsg } catch {} }
            if (Get-Command Write-Log -ErrorAction SilentlyContinue) { Write-Log -Message "Parallel collection started (Exchange + Graph)" -Level Info -Component ExportUtils }
            Invoke-DoEventsSafe
            Write-Host $statusMsg -ForegroundColor Cyan

            $exchangeResult = @{}
            $graphResult = @{}

            if ($useHybridParallel) {
                # Hybrid: Graph in runspace (token), Exchange in main thread (reuse session - no extra auth)
                $graphRunspace = [runspacefactory]::CreateRunspace($iss)
                $graphRunspace.Open()
                $graphPs = [PowerShell]::Create()
                $graphPs.Runspace = $graphRunspace
                $null = $graphPs.AddScript($graphScript).AddArgument($exportUtilsPath).AddArgument($params)
                $graphHandle = $graphPs.BeginInvoke()

                # Exchange in main thread (reuses existing session)
                $writeStatus = { param($m) Write-ExportStatusLine -StatusFile $StatusFile -Message $m }
                if ($IncludeMessageTrace) { try { & $writeStatus "Exchange (main): collecting message trace..." } catch {}; $exchangeResult.MessageTrace = if ($useDateRange -and $StartDate -and $EndDate) { Get-ExchangeMessageTrace -StartDate $StartDate -EndDate $EndDate -SelectedUsers $SelectedUsers -Status $MessageTraceStatuses -StatusFile $StatusFile } else { Get-ExchangeMessageTrace -DaysBack $MessageTraceDaysBack -SelectedUsers $SelectedUsers -Status $MessageTraceStatuses -StatusFile $StatusFile } }
                if ($IncludeInboxRules) { try { & $writeStatus "Exchange (main): collecting inbox rules..." } catch {}; $exchangeResult.InboxRules = Get-ExchangeInboxRules -SelectedUsers $SelectedUsers -ForceSequential $true -StatusFile $StatusFile }
                if ($IncludeTransportRules) { $exchangeResult.TransportRules = Get-ExchangeTransportRules }
                if ($IncludeMailFlowConnectors) { $exchangeResult.MailFlowConnectors = Get-MailFlowConnectors }
                if ($IncludeMailboxForwarding) { $exchangeResult.MailboxForwarding = Get-MailboxForwardingAndDelegation -SelectedUsers $SelectedUsers -IncludeTenantWideDelegateHunt:$IncludeMailboxForwardingTenantHunt }
                # Hybrid: Graph collectors run in another runspace — prefetch only Exchange UAL consumers.
                Invoke-UnifiedAuditLogPrefetchForReport -StartDate $StartDate -EndDate $EndDate -DaysBack $DaysBack -SelectedUsers $SelectedUsers -StatusFile $StatusFile -UseDateRange:$useDateRange -IncludeUnifiedAuditLogs:$IncludeUnifiedAuditLogs -IncludeExchangeItemAggregated:$IncludeExchangeItemAggregated -UnifiedAuditLogRecordTypes $UnifiedAuditLogRecordTypes -IncludeSharePointOneDriveFileActions:$IncludeSharePointOneDriveFileActions -IncludeAnonymousSharePointSharing:$IncludeAnonymousSharePointSharing -IncludeDLPViolations:$IncludeDLPViolations -IncludeSignInLogs:$false
                if ($IncludeUnifiedAuditLogs) { try { $exchangeResult.UnifiedAuditLogs = if ($useDateRange -and $StartDate -and $EndDate) { Get-UnifiedAuditLogs -StartDate $StartDate -EndDate $EndDate -SelectedUsers $SelectedUsers -StatusFile $StatusFile -RecordTypes $UnifiedAuditLogRecordTypes -IncludeExchangeItemAggregated:$IncludeExchangeItemAggregated } else { Get-UnifiedAuditLogs -DaysBack $DaysBack -SelectedUsers $SelectedUsers -StatusFile $StatusFile -RecordTypes $UnifiedAuditLogRecordTypes -IncludeExchangeItemAggregated:$IncludeExchangeItemAggregated } } catch { $exchangeResult.UnifiedAuditLogs = @(); $exchangeResult.UnifiedAuditLogsError = $_.Exception.Message } }
                if ($IncludeSharePointOneDriveFileActions) {
                    try {
                        $fileActionTypes = @('SharePointFileOperation', 'SharePoint', 'SharePointSharingOperation', 'OneDrive')
                        $exchangeResult.SharePointOneDriveFileActions = if ($useDateRange -and $StartDate -and $EndDate) {
                            Get-UnifiedAuditLogs -StartDate $StartDate -EndDate $EndDate -SelectedUsers $SelectedUsers -StatusFile $StatusFile -RecordTypes $fileActionTypes
                        } else {
                            Get-UnifiedAuditLogs -DaysBack $DaysBack -SelectedUsers $SelectedUsers -StatusFile $StatusFile -RecordTypes $fileActionTypes
                        }
                    } catch {
                        $exchangeResult.SharePointOneDriveFileActions = @()
                        $exchangeResult.SharePointOneDriveFileActionsError = $_.Exception.Message
                    }
                }
                if ($IncludeAnonymousSharePointSharing) {
                    try {
                        $exchangeResult.AnonymousSharePointSharing = if ($useDateRange -and $StartDate -and $EndDate) {
                            Get-AnonymousSharePointSharing -StartDate $StartDate -EndDate $EndDate -SelectedUsers $SelectedUsers
                        } else {
                            Get-AnonymousSharePointSharing -DaysBack $DaysBack -SelectedUsers $SelectedUsers
                        }
                    } catch {
                        $exchangeResult.AnonymousSharePointSharing = @()
                        $exchangeResult.AnonymousSharePointSharingError = $_.Exception.Message
                    }
                }
                if ($IncludeDLPViolations) {
                    try {
                        $exchangeResult.DLPViolations = if ($useDateRange -and $StartDate -and $EndDate) {
                            Get-DLPViolations -StartDate $StartDate -EndDate $EndDate -SelectedUsers $SelectedUsers
                        } else {
                            Get-DLPViolations -DaysBack $DaysBack -SelectedUsers $SelectedUsers
                        }
                    } catch {
                        $exchangeResult.DLPViolations = @()
                        $exchangeResult.DLPViolationsError = $_.Exception.Message
                    }
                }
                try { & $writeStatus "Exchange (main): complete" } catch {}

                $graphResultRaw = $graphPs.EndInvoke($graphHandle)
                $graphPs.Dispose(); $graphRunspace.Dispose()
                $graphResult = if ($graphResultRaw -is [hashtable]) { $graphResultRaw } elseif ($graphResultRaw -and $graphResultRaw.Count -gt 0) { $graphResultRaw[0] } else { @{} }
                # Clear Graph token from memory (security)
                if ($params.GraphAccessToken) { $params.GraphAccessToken = $null; [System.GC]::Collect() }
            } else {
                # GUI mode: both runspaces (Exchange runspace may prompt)
                $exchangeRunspace = [runspacefactory]::CreateRunspace($iss)
                $exchangeRunspace.Open()
                $exchangePs = [PowerShell]::Create()
                $exchangePs.Runspace = $exchangeRunspace
                $null = $exchangePs.AddScript($exchangeScript).AddArgument($exportUtilsPath).AddArgument($params)

                $graphRunspace = [runspacefactory]::CreateRunspace($iss)
                $graphRunspace.Open()
                $graphPs = [PowerShell]::Create()
                $graphPs.Runspace = $graphRunspace
                $null = $graphPs.AddScript($graphScript).AddArgument($exportUtilsPath).AddArgument($params)

                $exchangeHandle = $exchangePs.BeginInvoke()
                $graphHandle = $graphPs.BeginInvoke()

                $exchangeResultRaw = $exchangePs.EndInvoke($exchangeHandle)
                $waitMsg = "Exchange data collected. Waiting for Graph..."
                if ($StatusLabel -and $StatusLabel.GetType().Name -eq "Label") { $StatusLabel.Text = $waitMsg }
                if ($ProgressCallback) { try { & $ProgressCallback $waitMsg } catch {} }
                Invoke-DoEventsSafe
                $graphResultRaw = $graphPs.EndInvoke($graphHandle)

                $exchangePs.Dispose(); $exchangeRunspace.Dispose()
                $graphPs.Dispose(); $graphRunspace.Dispose()

                $exchangeResult = if ($exchangeResultRaw -is [hashtable]) { $exchangeResultRaw } elseif ($exchangeResultRaw -and $exchangeResultRaw.Count -gt 0) { $exchangeResultRaw[0] } else { @{} }
                $graphResult = if ($graphResultRaw -is [hashtable]) { $graphResultRaw } elseif ($graphResultRaw -and $graphResultRaw.Count -gt 0) { $graphResultRaw[0] } else { @{} }
                # Clear Graph token from memory (security)
                if ($params.GraphAccessToken) { $params.GraphAccessToken = $null; [System.GC]::Collect() }
            }

            # If runspaces returned empty (no connection reuse), fall back to sequential
            if (($exchangeResult.Keys.Count -eq 0 -and $exchangeConnected) -or ($graphResult.Keys.Count -eq 0 -and $graphConnected)) {
                Write-Warning "Parallel runspaces returned empty (token cache not shared). Falling back to sequential collection."
                if (Get-Command Write-Log -ErrorAction SilentlyContinue) { Write-Log -Message "Parallel runspaces returned empty, falling back to sequential" -Level Warning -Component ExportUtils }
                $useParallelCollection = $false
            } else {
                foreach ($k in $exchangeResult.Keys) { $report[$k] = $exchangeResult[$k] }
                foreach ($k in $graphResult.Keys) { $report[$k] = $graphResult[$k] }
            }

            if (-not $report.SignInLogs) { $report.SignInLogs = @() }
            $haveSignIns = $report.SignInLogs -and $report.SignInLogs.Count -gt 0
            if ($IncludeSignInLogs -and -not $haveSignIns) {
                if ($StatusFile) { Write-ExportStatusLine -StatusFile $StatusFile -Message 'Graph sign-ins empty or missing. Falling back to Exchange unified audit.' }
                Write-Host 'Graph sign-ins empty or missing. Falling back to Exchange unified audit...' -ForegroundColor Yellow
                if ($exchangeConnected -and (Add-UnifiedAuditSignInLogsToReport -Report $report -DaysBack $SignInLogsDaysBack -StartDate $StartDate -EndDate $EndDate -SelectedUsers $SelectedUsers -StatusFile $StatusFile)) {
                    # UAL failback succeeded
                } elseif (-not $report.SignInLogsError) {
                    $report.SignInLogsError = 'Microsoft Graph returned no interactive sign-in events, and Exchange unified audit was not available for failback.'
                }
            }
            if (-not $report.IntuneDevices) { $report.IntuneDevices = @() }
            if (-not $report.MfaCoverage) { $report.MfaCoverage = $null }
            if (-not $report.UserSecurityGroups) { $report.UserSecurityGroups = $null }
            if (-not $report.ConditionalAccessPolicies) { $report.ConditionalAccessPolicies = @() }
            if (-not $report.AppRegistrations) { $report.AppRegistrations = @() }
        } catch {
            Write-Warning "Parallel collection failed, falling back to sequential: $($_.Exception.Message)"
            if (Get-Command Write-Log -ErrorAction SilentlyContinue) { Write-Log -Message "Parallel collection failed: $($_.Exception.Message)" -Level Error -Component ExportUtils }
            $useParallelCollection = $false
        }
    }

    # Sequential collection (fallback or when only one connection exists)
    if (-not $useParallelCollection) {
    # Collect data from Exchange Online
    if ($exchangeConnected) {
        try {
            if ($IncludeMessageTrace) {
                $statusMsg = if ($useDateRange) {
                    "Collecting message trace data ($($StartDate.ToString('yyyy-MM-dd')) to $($EndDate.ToString('yyyy-MM-dd')))... This may take several minutes."
                } else {
                    "Collecting message trace data (last $MessageTraceDaysBack days)... This may take several minutes."
                }
                if ($StatusLabel -and $StatusLabel.GetType().Name -eq "Label") { $StatusLabel.Text = $statusMsg }
                if ($ProgressCallback) { try { & $ProgressCallback $statusMsg } catch {} }
                Invoke-DoEventsSafe
                Write-Host $statusMsg -ForegroundColor Cyan
                $report.MessageTrace = if ($useDateRange -and $StartDate -and $EndDate) { Get-ExchangeMessageTrace -StartDate $StartDate -EndDate $EndDate -SelectedUsers $SelectedUsers -Status $MessageTraceStatuses -StatusFile $StatusFile } else { Get-ExchangeMessageTrace -DaysBack $MessageTraceDaysBack -SelectedUsers $SelectedUsers -Status $MessageTraceStatuses -StatusFile $StatusFile }
                if ($ProgressCallback) { try { & $ProgressCallback "Collected $($report.MessageTrace.Count) message trace entries" } catch {} }
                Invoke-DoEventsSafe
            }

            if ($IncludeInboxRules) {
                $statusMsg = "Exporting inbox rules..."
                if ($StatusLabel -and $StatusLabel.GetType().Name -eq "Label") { $StatusLabel.Text = $statusMsg }
                if ($ProgressCallback) { try { & $ProgressCallback $statusMsg } catch {} }
                Invoke-DoEventsSafe
                Write-Host $statusMsg -ForegroundColor Cyan
                $report.InboxRules = Get-ExchangeInboxRules -SelectedUsers $SelectedUsers -ForceSequential:(-not $MainForm -or -not $StatusLabel) -StatusFile $StatusFile
                Write-Host "Collected $($report.InboxRules.Count) inbox rules" -ForegroundColor Green
                Invoke-DoEventsSafe
            }

            if ($IncludeTransportRules) {
                $statusMsg = "Collecting transport rules..."
                if ($StatusLabel -and $StatusLabel.GetType().Name -eq "Label") { $StatusLabel.Text = $statusMsg }
                if ($ProgressCallback) { try { & $ProgressCallback $statusMsg } catch {} }
                Invoke-DoEventsSafe
                Write-Host $statusMsg -ForegroundColor Cyan
                $report.TransportRules = Get-ExchangeTransportRules
                Write-Host "Collected $($report.TransportRules.Count) transport rules" -ForegroundColor Green
                Invoke-DoEventsSafe
            }

            if ($IncludeMailFlowConnectors) {
                $statusMsg = "Collecting mail flow connectors..."
                if ($StatusLabel -and $StatusLabel.GetType().Name -eq "Label") { $StatusLabel.Text = $statusMsg }
                if ($ProgressCallback) { try { & $ProgressCallback $statusMsg } catch {} }
                Invoke-DoEventsSafe
                Write-Host $statusMsg -ForegroundColor Cyan
                $report.MailFlowConnectors = Get-MailFlowConnectors
                Write-Host "Collected $($report.MailFlowConnectors.Count) mail flow connectors" -ForegroundColor Green
                Invoke-DoEventsSafe
            }

            if ($IncludeMailboxForwarding) {
                $statusMsg = "Collecting mailbox forwarding and delegation..."
                if ($StatusLabel -and $StatusLabel.GetType().Name -eq "Label") { $StatusLabel.Text = $statusMsg }
                if ($ProgressCallback) { try { & $ProgressCallback $statusMsg } catch {} }
                Invoke-DoEventsSafe
                Write-Host $statusMsg -ForegroundColor Cyan
                $report.MailboxForwarding = Get-MailboxForwardingAndDelegation -SelectedUsers $SelectedUsers -IncludeTenantWideDelegateHunt:$IncludeMailboxForwardingTenantHunt
                Write-Host "Collected mailbox forwarding data for $($report.MailboxForwarding.Count) mailboxes" -ForegroundColor Green
                Invoke-DoEventsSafe
            }

            Invoke-UnifiedAuditLogPrefetchForReport -StartDate $StartDate -EndDate $EndDate -DaysBack $DaysBack -SelectedUsers $SelectedUsers -StatusFile $StatusFile -UseDateRange:$useDateRange -IncludeUnifiedAuditLogs:$IncludeUnifiedAuditLogs -IncludeExchangeItemAggregated:$IncludeExchangeItemAggregated -UnifiedAuditLogRecordTypes $UnifiedAuditLogRecordTypes -IncludeSharePointOneDriveFileActions:$IncludeSharePointOneDriveFileActions -IncludeAnonymousSharePointSharing:$IncludeAnonymousSharePointSharing -IncludeDLPViolations:$IncludeDLPViolations -IncludeSharePointActivity:$IncludeSharePointActivity -IncludeOneDriveActivity:$IncludeOneDriveActivity -IncludeTeamsActivity:$IncludeTeamsActivity -IncludeSignInLogs:$IncludeSignInLogs

            if ($IncludeUnifiedAuditLogs) {
                try {
                    $statusMsg = "Collecting unified audit logs... This may take several minutes."
                    if ($StatusLabel -and $StatusLabel.GetType().Name -eq "Label") { $StatusLabel.Text = $statusMsg }
                    if ($ProgressCallback) { try { & $ProgressCallback $statusMsg } catch {} }
                    Invoke-DoEventsSafe
                    Write-Host $statusMsg -ForegroundColor Cyan
                    $report.UnifiedAuditLogs = if ($useDateRange -and $StartDate -and $EndDate) {
                        Get-UnifiedAuditLogs -StartDate $StartDate -EndDate $EndDate -SelectedUsers $SelectedUsers -StatusFile $StatusFile -RecordTypes $UnifiedAuditLogRecordTypes -IncludeExchangeItemAggregated:$IncludeExchangeItemAggregated
                    } else {
                        Get-UnifiedAuditLogs -DaysBack $DaysBack -SelectedUsers $SelectedUsers -StatusFile $StatusFile -RecordTypes $UnifiedAuditLogRecordTypes -IncludeExchangeItemAggregated:$IncludeExchangeItemAggregated
                    }
                    if ($null -eq $report.UnifiedAuditLogs) { $report.UnifiedAuditLogs = [System.Collections.ArrayList]::new() }
                    # Do not use @($list).Count — on List[object] PowerShell throws "Argument types do not match".
                    $ualCount = $report.UnifiedAuditLogs.Count
                    $statusMsg = "Collected $ualCount unified audit log entries"
                    if ($StatusLabel -and $StatusLabel.GetType().Name -eq "Label") { $StatusLabel.Text = $statusMsg }
                    if ($ProgressCallback) { try { & $ProgressCallback $statusMsg } catch {} }
                    Write-Host $statusMsg -ForegroundColor Green
                    Invoke-DoEventsSafe
                } catch {
                    if ($_.Exception.Message -like "*insufficient privileges*" -or $_.Exception.Message -like "*permission*" -or $_.Exception.Message -like "*access denied*") {
                        Write-Warning "Insufficient permissions to read unified audit logs. Requires 'View-Only Audit Logs' role."
                        $report.UnifiedAuditLogs = [System.Collections.ArrayList]::new()
                        $report.UnifiedAuditLogsError = "Permission denied - requires View-Only Audit Logs role"
                    } else {
                        Write-Warning "Failed to collect unified audit logs: $($_.Exception.Message)"
                        $report.UnifiedAuditLogs = [System.Collections.ArrayList]::new()
                        $report.UnifiedAuditLogsError = $_.Exception.Message
                    }
                }
            } else {
                $report.UnifiedAuditLogs = [System.Collections.ArrayList]::new()
            }

            # When full UAL is already collected, FileActions/SP/OD are RecordType subsets — skip re-materializing ~3x CSVs.
            $report.UalCoversSpOdFileActions = $IncludeUnifiedAuditLogs -and $report.UnifiedAuditLogs -and $report.UnifiedAuditLogs.Count -gt 0

            if ($IncludeSharePointOneDriveFileActions) {
                if ($report.UalCoversSpOdFileActions) {
                    $report.SharePointOneDriveFileActions = @()
                    $report.SharePointOneDriveFileActionsSkippedReason = 'Skipped duplicate export: covered by UnifiedAuditLogs (SharePointFileOperation/SharePoint/SharePointSharingOperation/OneDrive RecordTypes). Filter that CSV instead.'
                    Write-Host $report.SharePointOneDriveFileActionsSkippedReason -ForegroundColor DarkCyan
                    if ($ProgressCallback) { try { & $ProgressCallback 'Skipping SharePoint/OneDrive file actions CSV (covered by Unified Audit Logs)' } catch {} }
                } else {
                    try {
                        $statusMsg = "Collecting SharePoint/OneDrive file actions (unified audit)..."
                        if ($StatusLabel -and $StatusLabel.GetType().Name -eq "Label") { $StatusLabel.Text = $statusMsg }
                        if ($ProgressCallback) { try { & $ProgressCallback $statusMsg } catch {} }
                        Invoke-DoEventsSafe
                        Write-Host $statusMsg -ForegroundColor Cyan
                        $fileActionTypes = @('SharePointFileOperation', 'SharePoint', 'SharePointSharingOperation', 'OneDrive')
                        $report.SharePointOneDriveFileActions = if ($useDateRange -and $StartDate -and $EndDate) {
                            Get-UnifiedAuditLogs -StartDate $StartDate -EndDate $EndDate -SelectedUsers $SelectedUsers -RecordTypes $fileActionTypes
                        } else {
                            Get-UnifiedAuditLogs -DaysBack $DaysBack -SelectedUsers $SelectedUsers -RecordTypes $fileActionTypes
                        }
                        Write-Host "Collected $($report.SharePointOneDriveFileActions.Count) SharePoint/OneDrive file action entries" -ForegroundColor Green
                        Invoke-DoEventsSafe
                    } catch {
                        Write-Warning "Failed to collect SharePoint/OneDrive file actions: $($_.Exception.Message)"
                        $report.SharePointOneDriveFileActions = @()
                        $report.SharePointOneDriveFileActionsError = $_.Exception.Message
                    }
                }
            } else {
                $report.SharePointOneDriveFileActions = @()
            }

            if ($IncludeAnonymousSharePointSharing) {
                try {
                    $statusMsg = "Collecting anonymous SharePoint sharing events (unified audit)..."
                    if ($StatusLabel -and $StatusLabel.GetType().Name -eq "Label") { $StatusLabel.Text = $statusMsg }
                    if ($ProgressCallback) { try { & $ProgressCallback $statusMsg } catch {} }
                    Invoke-DoEventsSafe
                    Write-Host $statusMsg -ForegroundColor Cyan
                    $report.AnonymousSharePointSharing = if ($useDateRange -and $StartDate -and $EndDate) {
                        Get-AnonymousSharePointSharing -StartDate $StartDate -EndDate $EndDate -SelectedUsers $SelectedUsers
                    } else {
                        Get-AnonymousSharePointSharing -DaysBack $DaysBack -SelectedUsers $SelectedUsers
                    }
                    Write-Host "Collected $($report.AnonymousSharePointSharing.Count) anonymous SharePoint sharing events" -ForegroundColor Green
                } catch {
                    Write-Warning "Failed to collect anonymous SharePoint sharing: $($_.Exception.Message)"
                    $report.AnonymousSharePointSharing = @()
                    $report.AnonymousSharePointSharingError = $_.Exception.Message
                }
            } else {
                $report.AnonymousSharePointSharing = @()
            }

            if ($IncludeDLPViolations) {
                try {
                    $statusMsg = "Collecting DLP violations (unified audit / security alerts)..."
                    if ($StatusLabel -and $StatusLabel.GetType().Name -eq "Label") { $StatusLabel.Text = $statusMsg }
                    if ($ProgressCallback) { try { & $ProgressCallback $statusMsg } catch {} }
                    Invoke-DoEventsSafe
                    Write-Host $statusMsg -ForegroundColor Cyan
                    $report.DLPViolations = if ($useDateRange -and $StartDate -and $EndDate) {
                        Get-DLPViolations -StartDate $StartDate -EndDate $EndDate -SelectedUsers $SelectedUsers
                    } else {
                        Get-DLPViolations -DaysBack $DaysBack -SelectedUsers $SelectedUsers
                    }
                    Write-Host "Collected $($report.DLPViolations.Count) DLP violations" -ForegroundColor Green
                } catch {
                    Write-Warning "Failed to collect DLP violations: $($_.Exception.Message)"
                    $report.DLPViolations = @()
                    $report.DLPViolationsError = $_.Exception.Message
                }
            } else {
                $report.DLPViolations = @()
            }
        } catch {
            Write-Warning "Failed to collect Exchange Online data: $($_.Exception.Message)"
            $report.ExchangeDataError = $_.Exception.Message
        }
    } else {
        if ($IncludeAnonymousSharePointSharing) {
            $report.AnonymousSharePointSharing = @()
            $report.AnonymousSharePointSharingError = "Exchange Online not connected. Anonymous SharePoint sharing requires Unified Audit Log."
        }
        if ($IncludeDLPViolations) {
            $report.DLPViolations = @()
            $report.DLPViolationsError = "Exchange Online not connected. DLP violations require Unified Audit Log (ComplianceDLP*)."
        }
        if ($IncludeSharePointOneDriveFileActions) {
            $report.SharePointOneDriveFileActions = @()
            $report.SharePointOneDriveFileActionsError = "Exchange Online not connected. SharePoint/OneDrive file actions require Unified Audit Log."
        }
    }

    # Collect data from Microsoft Graph
    # When only inbox rules selected and we have Graph token (app reg/WCM), use Graph for inbox rules to avoid Exchange auth
    if ($graphConnected -and $IncludeInboxRules -and -not $exchangeConnected) {
        try {
            $statusMsg = "Exporting inbox rules via Graph API (app registration)..."
            if ($StatusLabel -and $StatusLabel.GetType().Name -eq "Label") { $StatusLabel.Text = $statusMsg }
            if ($ProgressCallback) { try { & $ProgressCallback $statusMsg } catch {} }
            Invoke-DoEventsSafe
            Write-Host $statusMsg -ForegroundColor Cyan
            $null = Connect-MgGraphForReportSession -TenantId $GraphTenantId -GraphAccessToken $GraphAccessToken
            $report.InboxRules = Get-GraphInboxRules -SelectedUsers $SelectedUsers
            if ($null -eq $report.InboxRules) {
                $report.InboxRules = @()
                Write-Warning "Graph inbox rules collection failed. Check that Microsoft.Graph.Mail is installed (Install-Module Microsoft.Graph.Mail -Scope CurrentUser) and the app has Mail.Read permission."
            } elseif ($report.InboxRules.Count -gt 0) {
                Write-Host "Collected $($report.InboxRules.Count) inbox rules via Graph" -ForegroundColor Green
            } else {
                Write-Host "Collected 0 inbox rules via Graph (no rules found for queried mailboxes)" -ForegroundColor Gray
                if (-not (Get-Command Get-MgUserMailFolderMessageRule -ErrorAction SilentlyContinue)) {
                    Write-Warning "Microsoft.Graph.Mail module required. Install: Install-Module Microsoft.Graph.Mail -Scope CurrentUser"
                }
            }
            Invoke-DoEventsSafe
        } catch {
            Write-Warning "Graph inbox rules failed: $($_.Exception.Message)"
            $report.InboxRules = @()
        }
    }

    # Sign-in logs: Exchange UAL preferred, Graph failback (needed before Intune device-id hints)
    if ($IncludeSignInLogs) {
        try {
            $statusMsg = if ($useDateRange -and $StartDate -and $EndDate) {
                "Collecting sign-in logs ($($StartDate.ToString('yyyy-MM-dd')) to $($EndDate.ToString('yyyy-MM-dd')))... This may take several minutes."
            } else {
                "Collecting sign-in logs (last $SignInLogsDaysBack days)... This may take several minutes."
            }
            if ($StatusLabel -and $StatusLabel.GetType().Name -eq "Label") { $StatusLabel.Text = $statusMsg }
            if ($ProgressCallback) { try { & $ProgressCallback $statusMsg } catch {} }
            Invoke-DoEventsSafe
            if ($graphConnected) {
                $null = Connect-MgGraphForReportSession -TenantId $GraphTenantId -GraphAccessToken $GraphAccessToken
            }
            Add-SignInLogsToReport -Report $report -DaysBack $SignInLogsDaysBack -StartDate $StartDate -EndDate $EndDate -SelectedUsers $SelectedUsers -StatusFile $StatusFile -ExchangeAvailable:$exchangeConnected -GraphAvailable:$graphConnected -ProgressCallback $ProgressCallback
            if ($report.SignInLogs -and $report.SignInLogs.Count -gt 0) {
                Write-Host "Collected $($report.SignInLogs.Count) sign-in log entries" -ForegroundColor Green
                try {
                    $requestedEnd = if ($useDateRange -and $EndDate -and $EndDate -ne [DateTime]::MinValue) { $EndDate } else { Get-Date }
                    $maxSi = $null
                    foreach ($siRow in @($report.SignInLogs)) {
                        $dt = $null
                        try { $dt = [datetime]$siRow.CreatedDateTime } catch {}
                        if ($dt -and ($null -eq $maxSi -or $dt -gt $maxSi)) { $maxSi = $dt }
                    }
                    if ($maxSi -and $requestedEnd -and ($requestedEnd - $maxSi).TotalHours -gt 36 -and -not $report.SignInLogsCoverageNote) {
                        $report.SignInLogsCoverageNote = "Latest sign-in in export is $($maxSi.ToString('yyyy-MM-dd HH:mm:ss')); requested end is $($requestedEnd.ToString('yyyy-MM-dd HH:mm:ss')). Often a quiet period for selected users (UAL STS/sign-in RecordTypes may match). Spot-check Entra if unexpected."
                        Write-Host "  Note: $($report.SignInLogsCoverageNote)" -ForegroundColor Yellow
                        if ($ProgressCallback) { try { & $ProgressCallback "Sign-in coverage note: latest $($maxSi.ToString('yyyy-MM-dd HH:mm')) vs end $($requestedEnd.ToString('yyyy-MM-dd HH:mm'))" } catch {} }
                    }
                } catch {}
            } elseif ($report.SignInLogsError) {
                Write-Warning "Sign-in log collection failed: $($report.SignInLogsError)"
            }
            Invoke-DoEventsSafe
        } catch {
            $signInDetail = Get-SignInLogErrorText $_
            Write-Warning "Failed to collect sign-in logs: $signInDetail"
            $report.SignInLogs = @()
            $report.SignInLogsError = $signInDetail
        }
    } else {
        $report.SignInLogs = @()
    }

    # Order: Intune after SignInLogs (uses DeviceIds), then independent collectors in parallel
    if ($graphConnected) {
        $null = Connect-MgGraphForReportSession -TenantId $GraphTenantId -GraphAccessToken $GraphAccessToken
        try {
            # Intune Device Records
            if ($IncludeIntuneDevices) {
                try {
                    $statusMsg = "Collecting Intune device compliance records..."
                    if ($StatusLabel -and $StatusLabel.GetType().Name -eq "Label") { $StatusLabel.Text = $statusMsg }
                    if ($ProgressCallback) { try { & $ProgressCallback $statusMsg } catch {} }
                    Invoke-DoEventsSafe
                    Write-Host $statusMsg -ForegroundColor Cyan
                    
                    # Extract DeviceIds from sign-in logs if available
                    $deviceIdsFromSignIns = @()
                    if ($report.SignInLogs -and $report.SignInLogs.Count -gt 0) {
                        foreach ($signIn in $report.SignInLogs) {
                            if ($signIn.DeviceId -and -not [string]::IsNullOrWhiteSpace($signIn.DeviceId)) {
                                if ($deviceIdsFromSignIns -notcontains $signIn.DeviceId) {
                                    $deviceIdsFromSignIns += $signIn.DeviceId
                                }
                            }
                        }
                        if ($deviceIdsFromSignIns.Count -gt 0) {
                            Write-Host "  Found $($deviceIdsFromSignIns.Count) unique device ID(s) in sign-in logs" -ForegroundColor Gray
                        }
                    }
                    
                    $report.IntuneDevices = Get-IntuneDeviceComplianceRecords -SelectedUsers $SelectedUsers -DeviceIds $deviceIdsFromSignIns
                    if ($report.IntuneDevices -and $report.IntuneDevices.Count -gt 0) {
                        Write-Host "Collected $($report.IntuneDevices.Count) Intune device record(s)" -ForegroundColor Green
                    } else {
                        Write-Host "No Intune device records found" -ForegroundColor Yellow
                        $report.IntuneDevices = @()
                    }
                    Invoke-DoEventsSafe
                } catch {
                    Write-Warning "Failed to collect Intune device records: $($_.Exception.Message)"
                    $report.IntuneDevices = @()
                    $report.IntuneDevicesError = $_.Exception.Message
                }
            } else {
                $report.IntuneDevices = @()
            }
        } catch {
            Write-Warning "Failed to collect Microsoft Graph data: $($_.Exception.Message)"
            $report.GraphDataError = $_.Exception.Message
        }
    } else {
        if (-not $IncludeSignInLogs) { $report.SignInLogs = @() }
        $report.IntuneDevices = @()
    }

    # Phase 3: Independent Graph collectors — parallel when GUI (no StatusFile), or bulk worker when GraphAccessToken is set (avoids runspace auth prompts)
    $graphParallelPhaseSucceeded = $false
    if ($graphConnected) {
        $usePhase3Parallel = -not $NoParallel -and ((-not $StatusFile) -or $hasTokenForParallel)
        if ($usePhase3Parallel) {
        try {
            $statusMsg = "Collecting independent Graph data in parallel... This may take several minutes."
            if ($StatusLabel -and $StatusLabel.GetType().Name -eq "Label") { $StatusLabel.Text = $statusMsg }
            if ($ProgressCallback) { try { & $ProgressCallback $statusMsg } catch {} }
            Invoke-DoEventsSafe
            Write-Host $statusMsg -ForegroundColor Cyan
            $parallelParams = @{
                DaysBack = $DaysBack
                StartDate = $StartDate
                EndDate = $EndDate
                UseDateRange = $useDateRange
                SelectedUsers = $SelectedUsers
                IncludeAuditLogs = $IncludeAuditLogs
                IncludeConditionalAccessPolicies = $IncludeConditionalAccessPolicies
                IncludeAppRegistrations = $IncludeAppRegistrations
                IncludeUnifiedAuditLogs = $IncludeUnifiedAuditLogs
                IncludeSharePointActivity = $IncludeSharePointActivity
                IncludeOneDriveActivity = $IncludeOneDriveActivity
                IncludeTeamsActivity = $IncludeTeamsActivity
                IncludeSharePointSharing = $IncludeSharePointSharing
                IncludeSharePointFileSharingLinks = $IncludeSharePointFileSharingLinks
                IncludeSecurityAlerts = $IncludeSecurityAlerts
                IncludeSecurityIncidents = $IncludeSecurityIncidents
                IncludeMfaCoverage = $IncludeMfaCoverage
                GraphTenantId = $GraphTenantId
                GraphAccessToken = $GraphAccessToken
            }
            $parallelResults = Invoke-IndependentGraphCollectorsParallel -Params $parallelParams
            if ($parallelResults.Keys.Count -gt 0) {
                foreach ($k in $parallelResults.Keys) { $report[$k] = $parallelResults[$k] }
                $graphParallelPhaseSucceeded = $true
            } else {
                Write-Warning "Parallel Graph collectors returned empty. Falling back to sequential."
            }
        } catch {
            Write-Warning "Parallel Graph collection failed: $($_.Exception.Message). Falling back to sequential."
        }
        }
        if (-not $graphParallelPhaseSucceeded) {
            if ($IncludeAuditLogs) {
                $statusMsg = "Collecting audit logs from Microsoft Graph..."
                if ($StatusLabel -and $StatusLabel.GetType().Name -eq "Label") { $StatusLabel.Text = $statusMsg }
                Write-Host $statusMsg -ForegroundColor Cyan
                $report.AuditLogs = if ($useDateRange -and $StartDate -and $EndDate) { Get-GraphAuditLogs -StartDate $StartDate -EndDate $EndDate -SelectedUsers $SelectedUsers } else { Get-GraphAuditLogs -DaysBack $DaysBack -SelectedUsers $SelectedUsers }
                Write-Host "Collected $($report.AuditLogs.Count) audit log entries" -ForegroundColor Green
            }
            if ($IncludeMfaCoverage) {
                try {
                    $report.MfaCoverage = Get-MfaCoverageReport -SelectedUsers $SelectedUsers
                    $report.UserSecurityGroups = Get-UserSecurityGroupsReport -SelectedUsers $SelectedUsers
                } catch { Write-Warning "Failed MFA/Groups: $($_.Exception.Message)" }
            }
            if ($IncludeConditionalAccessPolicies -or $IncludeAppRegistrations) {
                $securityAnalysisModule = Join-Path $PSScriptRoot "SecurityAnalysis.psm1"
                if (Test-Path $securityAnalysisModule) {
                    Import-Module $securityAnalysisModule -Force -ErrorAction SilentlyContinue
                    if ($IncludeConditionalAccessPolicies) {
                        try { $report.ConditionalAccessPolicies = Get-ConditionalAccessPolicies -ErrorAction Stop }
                        catch { $report.ConditionalAccessPolicies = @(); $report.CAPoliciesError = $_.Exception.Message }
                    }
                    if ($IncludeAppRegistrations) {
                        try { $report.AppRegistrations = Get-AppRegistrations -ErrorAction Stop }
                        catch { $report.AppRegistrations = @(); $report.AppRegistrationsError = $_.Exception.Message }
                    }
                }
            }
        }
    }

    if (-not $report.AuditLogs) { $report.AuditLogs = @() }
    if (-not $report.ConditionalAccessPolicies) { $report.ConditionalAccessPolicies = @() }
    if (-not $report.AppRegistrations) { $report.AppRegistrations = @() }

    # SharePoint/OneDrive/Teams Activity and Security Data (sequential fallback when parallel Phase 3 failed)
    if ($graphConnected -and -not $graphParallelPhaseSucceeded) {
        try {
            if ($IncludeSharePointActivity) {
                if ($report.UalCoversSpOdFileActions) {
                    $report.SharePointActivity = @()
                    $report.SharePointActivitySkippedReason = 'Skipped duplicate export: covered by UnifiedAuditLogs (SharePoint* RecordTypes). Filter that CSV instead.'
                    Write-Host $report.SharePointActivitySkippedReason -ForegroundColor DarkCyan
                    if ($ProgressCallback) { try { & $ProgressCallback 'Skipping SharePoint activity CSV (covered by Unified Audit Logs)' } catch {} }
                } else {
                try {
                    $statusMsg = "Collecting SharePoint activity logs (last $DaysBack days)... Requires Reports.Read.All permission."
                    if ($StatusLabel -and $StatusLabel.GetType().Name -eq "Label") { $StatusLabel.Text = $statusMsg }
                    if ($ProgressCallback) { try { & $ProgressCallback $statusMsg } catch {} }
                    Write-Host $statusMsg -ForegroundColor Cyan
                    $report.SharePointActivity = if ($useDateRange -and $StartDate -and $EndDate) { Get-SharePointActivityLogs -StartDate $StartDate -EndDate $EndDate -SelectedUsers $SelectedUsers } else { Get-SharePointActivityLogs -DaysBack $DaysBack -SelectedUsers $SelectedUsers }
                    Write-Host "Collected $($report.SharePointActivity.Count) SharePoint activity entries" -ForegroundColor Green
                } catch {
                    if ($_.Exception.Message -like "*insufficient privileges*" -or $_.Exception.Message -like "*permission*" -or $_.Exception.Message -like "*access denied*" -or $_.Exception.Message -like "*403*" -or $_.Exception.Message -like "*Forbidden*" -or $_.Exception.Message -like "*Authorization_RequestDenied*") {
                        Write-Warning "Insufficient permissions. Requires 'Reports.Read.All' permission."
                        $report.SharePointActivity = @()
                        $report.SharePointActivityError = "Permission denied - requires Reports.Read.All"
                    } elseif ($_.Exception.Message -like "*license*" -or $_.Exception.Message -like "*subscription*" -or $_.Exception.Message -like "*E5*") {
                        Write-Warning "SharePoint activity logs require Microsoft 365 E5 license or Reports.Read.All permission."
                        $report.SharePointActivity = @()
                        $report.SharePointActivityError = "License required - Microsoft 365 E5 or Reports.Read.All"
                    } else {
                        Write-Warning "Failed to collect SharePoint activity: $($_.Exception.Message)"
                        $report.SharePointActivity = @()
                        $report.SharePointActivityError = $_.Exception.Message
                    }
                }
                }
            } else {
                $report.SharePointActivity = @()
            }

            if ($IncludeOneDriveActivity) {
                if ($report.UalCoversSpOdFileActions) {
                    $report.OneDriveActivity = @()
                    $report.OneDriveActivitySkippedReason = 'Skipped duplicate export: covered by UnifiedAuditLogs (OneDrive/SharePointFileOperation RecordTypes). Filter that CSV instead.'
                    Write-Host $report.OneDriveActivitySkippedReason -ForegroundColor DarkCyan
                    if ($ProgressCallback) { try { & $ProgressCallback 'Skipping OneDrive activity CSV (covered by Unified Audit Logs)' } catch {} }
                } else {
                try {
                    $statusMsg = "Collecting OneDrive activity logs (last $DaysBack days)... Requires Reports.Read.All permission."
                    if ($StatusLabel -and $StatusLabel.GetType().Name -eq "Label") { $StatusLabel.Text = $statusMsg }
                    if ($ProgressCallback) { try { & $ProgressCallback $statusMsg } catch {} }
                    Write-Host $statusMsg -ForegroundColor Cyan
                    $report.OneDriveActivity = if ($useDateRange -and $StartDate -and $EndDate) { Get-OneDriveActivityLogs -StartDate $StartDate -EndDate $EndDate -SelectedUsers $SelectedUsers } else { Get-OneDriveActivityLogs -DaysBack $DaysBack -SelectedUsers $SelectedUsers }
                    Write-Host "Collected $($report.OneDriveActivity.Count) OneDrive activity entries" -ForegroundColor Green
                } catch {
                    if ($_.Exception.Message -like "*insufficient privileges*" -or $_.Exception.Message -like "*permission*" -or $_.Exception.Message -like "*access denied*" -or $_.Exception.Message -like "*403*" -or $_.Exception.Message -like "*Forbidden*" -or $_.Exception.Message -like "*Authorization_RequestDenied*") {
                        Write-Warning "Insufficient permissions. Requires 'Reports.Read.All' permission."
                        $report.OneDriveActivity = @()
                        $report.OneDriveActivityError = "Permission denied - requires Reports.Read.All"
                    } elseif ($_.Exception.Message -like "*license*" -or $_.Exception.Message -like "*subscription*" -or $_.Exception.Message -like "*E5*") {
                        Write-Warning "OneDrive activity logs require Microsoft 365 E5 license or Reports.Read.All permission."
                        $report.OneDriveActivity = @()
                        $report.OneDriveActivityError = "License required - Microsoft 365 E5 or Reports.Read.All"
                    } else {
                        Write-Warning "Failed to collect OneDrive activity: $($_.Exception.Message)"
                        $report.OneDriveActivity = @()
                        $report.OneDriveActivityError = $_.Exception.Message
                    }
                }
                }
            } else {
                $report.OneDriveActivity = @()
            }

            if ($IncludeTeamsActivity) {
                try {
                    $statusMsg = "Collecting Teams activity logs (last $DaysBack days)... Requires Reports.Read.All permission."
                    if ($StatusLabel -and $StatusLabel.GetType().Name -eq "Label") { $StatusLabel.Text = $statusMsg }
                    Write-Host $statusMsg -ForegroundColor Cyan
                    $report.TeamsActivity = if ($useDateRange -and $StartDate -and $EndDate) { Get-TeamsActivityLogs -StartDate $StartDate -EndDate $EndDate -SelectedUsers $SelectedUsers } else { Get-TeamsActivityLogs -DaysBack $DaysBack -SelectedUsers $SelectedUsers }
                    Write-Host "Collected $($report.TeamsActivity.Count) Teams activity entries" -ForegroundColor Green
                } catch {
                    if ($_.Exception.Message -like "*insufficient privileges*" -or $_.Exception.Message -like "*permission*" -or $_.Exception.Message -like "*access denied*" -or $_.Exception.Message -like "*403*" -or $_.Exception.Message -like "*Forbidden*" -or $_.Exception.Message -like "*Authorization_RequestDenied*") {
                        Write-Warning "Insufficient permissions. Requires 'Reports.Read.All' permission."
                        $report.TeamsActivity = @()
                        $report.TeamsActivityError = "Permission denied - requires Reports.Read.All"
                    } elseif ($_.Exception.Message -like "*license*" -or $_.Exception.Message -like "*subscription*" -or $_.Exception.Message -like "*E5*") {
                        Write-Warning "Teams activity logs require Microsoft 365 E5 license or Reports.Read.All permission."
                        $report.TeamsActivity = @()
                        $report.TeamsActivityError = "License required - Microsoft 365 E5 or Reports.Read.All"
                    } else {
                        Write-Warning "Failed to collect Teams activity: $($_.Exception.Message)"
                        $report.TeamsActivity = @()
                        $report.TeamsActivityError = $_.Exception.Message
                    }
                }
            } else {
                $report.TeamsActivity = @()
            }

            if ($IncludeSharePointSharing) {
                try {
                    $statusMsg = "Collecting SharePoint sharing links..."
                    if ($StatusLabel -and $StatusLabel.GetType().Name -eq "Label") { $StatusLabel.Text = $statusMsg }
                    Write-Host $statusMsg -ForegroundColor Cyan
                    $report.SharePointSharing = Get-SharePointSharingLinks -SelectedUsers $SelectedUsers
                    Write-Host "Collected $($report.SharePointSharing.Count) SharePoint sharing links" -ForegroundColor Green
                } catch {
                    Write-Warning "Failed to collect SharePoint sharing links: $($_.Exception.Message)"
                    $report.SharePointSharing = @()
                    $report.SharePointSharingError = $_.Exception.Message
                }
            } else {
                $report.SharePointSharing = @()
            }

            if ($IncludeSharePointFileSharingLinks) {
                try {
                    $statusMsg = "Collecting SharePoint file sharing links..."
                    if ($StatusLabel -and $StatusLabel.GetType().Name -eq "Label") { $StatusLabel.Text = $statusMsg }
                    Write-Host $statusMsg -ForegroundColor Cyan
                    $report.SharePointFileSharingLinks = Get-SharePointFileSharingLinks -SelectedUsers $SelectedUsers
                    Write-Host "Collected $($report.SharePointFileSharingLinks.Count) SharePoint file sharing links" -ForegroundColor Green
                } catch {
                    Write-Warning "Failed to collect SharePoint file sharing links: $($_.Exception.Message)"
                    $report.SharePointFileSharingLinks = @()
                    $report.SharePointFileSharingLinksError = $_.Exception.Message
                }
            } else {
                $report.SharePointFileSharingLinks = @()
            }

            if ($IncludeSecurityAlerts) {
                try {
                    $statusMsg = "Collecting security alerts (last $DaysBack days)... Requires SecurityAlert.Read.All permission."
                    if ($StatusLabel -and $StatusLabel.GetType().Name -eq "Label") { $StatusLabel.Text = $statusMsg }
                    Write-Host $statusMsg -ForegroundColor Cyan
                    $report.SecurityAlerts = if ($useDateRange -and $StartDate -and $EndDate) { Get-SecurityAlerts -StartDate $StartDate -EndDate $EndDate -SelectedUsers $SelectedUsers } else { Get-SecurityAlerts -DaysBack $DaysBack -SelectedUsers $SelectedUsers }
                    Write-Host "Collected $($report.SecurityAlerts.Count) security alerts" -ForegroundColor Green
                } catch {
                    if ($_.Exception.Message -like "*insufficient privileges*" -or $_.Exception.Message -like "*permission*" -or $_.Exception.Message -like "*access denied*" -or $_.Exception.Message -like "*403*" -or $_.Exception.Message -like "*Forbidden*" -or $_.Exception.Message -like "*Authorization_RequestDenied*") {
                        Write-Warning "Insufficient permissions. Requires 'SecurityAlert.Read.All' permission."
                        $report.SecurityAlerts = @()
                        $report.SecurityAlertsError = "Permission denied - requires SecurityAlert.Read.All"
                    } elseif ($_.Exception.Message -like "*license*" -or $_.Exception.Message -like "*subscription*" -or $_.Exception.Message -like "*E5*") {
                        Write-Warning "Security alerts require Microsoft Defender for Office 365 (E5) license or SecurityAlert.Read.All permission."
                        $report.SecurityAlerts = @()
                        $report.SecurityAlertsError = "License required - Microsoft Defender for Office 365 (E5) or SecurityAlert.Read.All"
                    } else {
                        Write-Warning "Failed to collect security alerts: $($_.Exception.Message)"
                        $report.SecurityAlerts = @()
                        $report.SecurityAlertsError = $_.Exception.Message
                    }
                }
            } else {
                $report.SecurityAlerts = @()
            }

            if ($IncludeSecurityIncidents) {
                try {
                    $statusMsg = "Collecting security incidents (last $DaysBack days)... Requires SecurityIncident.Read.All permission."
                    if ($StatusLabel -and $StatusLabel.GetType().Name -eq "Label") { $StatusLabel.Text = $statusMsg }
                    Write-Host $statusMsg -ForegroundColor Cyan
                    $report.SecurityIncidents = if ($useDateRange -and $StartDate -and $EndDate) { Get-SecurityIncidents -StartDate $StartDate -EndDate $EndDate } else { Get-SecurityIncidents -DaysBack $DaysBack }
                    Write-Host "Collected $($report.SecurityIncidents.Count) security incidents" -ForegroundColor Green
                } catch {
                    if ($_.Exception.Message -like "*insufficient privileges*" -or $_.Exception.Message -like "*permission*" -or $_.Exception.Message -like "*access denied*" -or $_.Exception.Message -like "*403*" -or $_.Exception.Message -like "*Forbidden*" -or $_.Exception.Message -like "*Authorization_RequestDenied*") {
                        Write-Warning "Insufficient permissions. Requires 'SecurityIncident.Read.All' permission."
                        $report.SecurityIncidents = @()
                        $report.SecurityIncidentsError = "Permission denied - requires SecurityIncident.Read.All"
                    } elseif ($_.Exception.Message -like "*license*" -or $_.Exception.Message -like "*subscription*" -or $_.Exception.Message -like "*E5*") {
                        Write-Warning "Security incidents require Microsoft Defender for Office 365 (E5) license or SecurityIncident.Read.All permission."
                        $report.SecurityIncidents = @()
                        $report.SecurityIncidentsError = "License required - Microsoft Defender for Office 365 (E5) or SecurityIncident.Read.All"
                    } else {
                        Write-Warning "Failed to collect security incidents: $($_.Exception.Message)"
                        $report.SecurityIncidents = @()
                        $report.SecurityIncidentsError = $_.Exception.Message
                    }
                }
            } else {
                $report.SecurityIncidents = @()
            }
        } catch {
            Write-Warning "Failed to collect SharePoint/Teams/OneDrive/Security data: $($_.Exception.Message)"
        }
    } elseif (-not $graphConnected) {
        # Graph not connected — do not wipe collectors already filled by parallel Phase 3
        if ($IncludeSharePointActivity) {
            $report.SharePointActivity = @()
            $report.SharePointActivityError = "Microsoft Graph not connected. Cannot collect SharePoint activity logs."
        }
        if ($IncludeOneDriveActivity) {
            $report.OneDriveActivity = @()
            $report.OneDriveActivityError = "Microsoft Graph not connected. Cannot collect OneDrive activity logs."
        }
        if ($IncludeTeamsActivity) {
            $report.TeamsActivity = @()
            $report.TeamsActivityError = "Microsoft Graph not connected. Cannot collect Teams activity logs."
        }
        if ($IncludeSharePointSharing) {
            $report.SharePointSharing = @()
            $report.SharePointSharingError = "Microsoft Graph not connected. Cannot collect SharePoint sharing links."
        }
        if ($IncludeSharePointFileSharingLinks) {
            $report.SharePointFileSharingLinks = @()
            $report.SharePointFileSharingLinksError = "Microsoft Graph not connected. Cannot collect SharePoint file sharing links."
        }
        if ($IncludeSecurityAlerts) {
            $report.SecurityAlerts = @()
            $report.SecurityAlertsError = "Microsoft Graph not connected. Cannot collect security alerts."
        }
        if ($IncludeSecurityIncidents) {
            $report.SecurityIncidents = @()
            $report.SecurityIncidentsError = "Microsoft Graph not connected. Cannot collect security incidents."
        }
    }
    }  # end if (-not $useParallelCollection)

    # Generate AI Investigation Prompt
    $statusMsg = "Generating AI investigation prompts..."
    if ($StatusLabel -and $StatusLabel.GetType().Name -eq "Label") { $StatusLabel.Text = $statusMsg }
    Write-Host $statusMsg -ForegroundColor Cyan
    $report.AIPrompt = New-AISecurityInvestigationPrompt -Report $report

    # Generate Ticketing System Message
    $statusMsg = "Generating non-technical incident summary..."
    if ($StatusLabel -and $StatusLabel.GetType().Name -eq "Label") { $StatusLabel.Text = $statusMsg }
    Write-Host $statusMsg -ForegroundColor Cyan
    $report.TicketMessage = New-TicketSecuritySummary -Report $report

    # Generate comprehensive report
    $statusMsg = "Generating comprehensive report summary..."
    if ($StatusLabel -and $StatusLabel.GetType().Name -eq "Label") { $StatusLabel.Text = $statusMsg }
    Write-Host $statusMsg -ForegroundColor Cyan
    $report.Summary = New-SecurityInvestigationSummary -Report $report

    $statusMsg = "Security investigation report completed"
    if ($StatusLabel -and $StatusLabel.GetType().Name -eq "Label") { $StatusLabel.Text = $statusMsg }
    Write-Host $statusMsg -ForegroundColor Green
    if ($MainForm -and $MainForm.GetType().Name -eq "Form") { $MainForm.Cursor = [System.Windows.Forms.Cursors]::Default }

    # Helper function to generate filename suffix with ticket numbers
    $getTicketSuffix = {
        param([array]$TicketNumbers)
        $ticketNumsArray = @()
        if ($TicketNumbers) {
            if ($TicketNumbers -is [string]) {
                $ticketNumsArray = @($TicketNumbers)
            } elseif ($TicketNumbers -is [array]) {
                $ticketNumsArray = $TicketNumbers
            } else {
                $ticketNumsArray = @($TicketNumbers)
            }
        }
        if ($ticketNumsArray.Count -gt 0) {
            $ticketSuffix = "_Ticket_" + ($ticketNumsArray -join '_')
            return $ticketSuffix
        }
        return ""
    }
    
    # Get ticket suffix for filenames
    $ticketSuffix = & $getTicketSuffix $report.TicketNumbers
    
    # Export datasets to CSV (and JSON fallback) if we have an output folder
    # Note: Data is already filtered server-side by the collection functions
    if ($report.OutputFolder) {
        $statusMsg = "Exporting data to CSV files..."
        if ($StatusLabel -and $StatusLabel.GetType().Name -eq "Label") { $StatusLabel.Text = $statusMsg }
        if ($ProgressCallback) { try { & $ProgressCallback $statusMsg } catch {} }
        Write-ExportStatusLine -StatusFile $StatusFile -Message $statusMsg
        Write-Host $statusMsg -ForegroundColor Cyan
        Write-Host "Output folder: $($report.OutputFolder)" -ForegroundColor Gray
        $exportError = $null
        try {
            $csv = Join-Path $report.OutputFolder "MessageTrace$ticketSuffix.csv"
            $json = Join-Path $report.OutputFolder "MessageTrace$ticketSuffix.json"
            if (Test-EoaMessageTraceSpillResult $report.MessageTrace) {
                $spill = [string]$report.MessageTrace.SpillPath
                if (Test-Path -LiteralPath $spill) {
                    Move-Item -LiteralPath $spill -Destination $csv -Force
                    $report.FilePaths.MessageTraceCsv = $csv
                    $report.MessageTrace = New-EoaMessageTraceSpillResult -Count ([int]$report.MessageTrace.Count) -SpillPath $csv
                }
            } elseif ($report.MessageTrace -and $report.MessageTrace.Count -gt 0) {
                try { $report.MessageTrace | Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8; $report.FilePaths.MessageTraceCsv = $csv }
                catch { $report.MessageTrace | ConvertTo-Json -Depth 8 | Out-File -FilePath $json -Encoding utf8; $report.FilePaths.MessageTraceJson = $json }
            }

            $csv = Join-Path $report.OutputFolder "InboxRules$ticketSuffix.csv"
            $json = Join-Path $report.OutputFolder "InboxRules$ticketSuffix.json"
            if ($report.InboxRules -and $report.InboxRules.Count -gt 0) {
                try { $report.InboxRules | Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8; $report.FilePaths.InboxRulesCsv = $csv }
                catch { $report.InboxRules | ConvertTo-Json -Depth 6 | Out-File -FilePath $json -Encoding utf8; $report.FilePaths.InboxRulesJson = $json }
            }

            # Transport Rules export
            $csv = Join-Path $report.OutputFolder "TransportRules$ticketSuffix.csv"
            $json = Join-Path $report.OutputFolder "TransportRules$ticketSuffix.json"
            if ($report.TransportRules -and $report.TransportRules.Count -gt 0) {
                try { $report.TransportRules | Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8; $report.FilePaths.TransportRulesCsv = $csv }
                catch { $report.TransportRules | ConvertTo-Json -Depth 8 | Out-File -FilePath $json -Encoding utf8; $report.FilePaths.TransportRulesJson = $json }
            }

            # Mail Flow Connectors export (combined Inbound + Outbound)
            $csv = Join-Path $report.OutputFolder "MailFlowConnectors$ticketSuffix.csv"
            $json = Join-Path $report.OutputFolder "MailFlowConnectors$ticketSuffix.json"
            if ($report.MailFlowConnectors -and $report.MailFlowConnectors.Count -gt 0) {
                try { $report.MailFlowConnectors | Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8; $report.FilePaths.MailFlowConnectorsCsv = $csv }
                catch { $report.MailFlowConnectors | ConvertTo-Json -Depth 8 | Out-File -FilePath $json -Encoding utf8; $report.FilePaths.MailFlowConnectorsJson = $json }
            }

            $csv = Join-Path $report.OutputFolder "GraphAuditLogs$ticketSuffix.csv"
            $json = Join-Path $report.OutputFolder "GraphAuditLogs$ticketSuffix.json"
            if ($report.AuditLogs -and $report.AuditLogs.Count -gt 0) {
                try { $report.AuditLogs | Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8; $report.FilePaths.AuditLogsCsv = $csv }
                catch { $report.AuditLogs | ConvertTo-Json -Depth 8 | Out-File -FilePath $json -Encoding utf8; $report.FilePaths.AuditLogsJson = $json }
            }

            # Unified Audit Logs — CSV only, slim columns (AuditData is the bulk of file size)
            $csv = Join-Path $report.OutputFolder "UnifiedAuditLogs$ticketSuffix.csv"
            if ($report.UnifiedAuditLogsError) {
                # Write error to a text file (${ticketSuffix} required — ${ticketSuffix}_Error is a different variable name in PS)
                $errorFile = Join-Path $report.OutputFolder "UnifiedAuditLogs${ticketSuffix}_Error.txt"
                "Error collecting Unified Audit Logs:`n$($report.UnifiedAuditLogsError)`n`nNote: Unified audit logs require Exchange Online connection and 'View-Only Audit Logs' role." | Out-File -FilePath $errorFile -Encoding utf8
                $report.FilePaths.UnifiedAuditLogsError = $errorFile
                Write-Host "Unified audit log collection failed - see UnifiedAuditLogs${ticketSuffix}_Error.txt" -ForegroundColor Yellow
            } elseif ($report.UnifiedAuditLogs -and $report.UnifiedAuditLogs.Count -gt 0) {
                try {
                    $ualExport = ConvertTo-SlimUnifiedAuditLogExportRows -Rows $report.UnifiedAuditLogs `
                        -ExcludeNoise:($ExcludeUalNoiseOperations -eq $true) `
                        -IncludeRawAuditData:($IncludeUnifiedAuditLogRawAuditData -eq $true)
                    $ualExport | Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8
                    $report.FilePaths.UnifiedAuditLogsCsv = $csv
                    $dropped = ([int]$report.UnifiedAuditLogs.Count) - ([int]$ualExport.Count)
                    if ($dropped -gt 0) {
                        Write-Host "Exported $($ualExport.Count) unified audit log entries to UnifiedAuditLogs.csv (omitted $dropped noisy bind/sync ops; slim columns, CSV only)" -ForegroundColor Green
                    } else {
                        Write-Host "Exported $($ualExport.Count) unified audit log entries to UnifiedAuditLogs.csv (slim columns, CSV only)" -ForegroundColor Green
                    }
                }
                catch {
                    Write-Warning "Failed to export unified audit logs to CSV: $($_.Exception.Message)"
                    $errorFile = Join-Path $report.OutputFolder "UnifiedAuditLogs${ticketSuffix}_Error.txt"
                    "Error exporting Unified Audit Logs:`n$($_.Exception.Message)" | Out-File -FilePath $errorFile -Encoding utf8
                    $report.FilePaths.UnifiedAuditLogsError = $errorFile
                }
            } elseif ($IncludeUnifiedAuditLogs) {
                # Requested but empty/$null (PS unwraps empty collections) — always leave a marker file
                $infoFile = Join-Path $report.OutputFolder "UnifiedAuditLogs${ticketSuffix}_NoResults.txt"
                $infoMsg = @"
Unified Audit Logs Query Completed - No Results Found

Query was requested (IncludeUnifiedAuditLogs=true) but no audit log entries were exported.

Date Range: Last $($report.DaysAnalyzed) days (or explicit Start/End on the job)
Query Time: $($report.Timestamp)

Possible reasons:
- No unified audit entries for the selected users in the window
- Search-UnifiedAuditLog returned empty (role, licensing, or audit disabled)
- RecordType filters excluded all entries
- Empty result was previously dropped before export (fixed: marker always written when requested)

Note: Requires Exchange Online connection and 'View-Only Audit Logs' (or equivalent) role.
"@
                $infoMsg | Out-File -FilePath $infoFile -Encoding utf8
                $report.FilePaths.UnifiedAuditLogsInfo = $infoFile
                Write-Host "Unified audit log query completed - no results found (see UnifiedAuditLogs${ticketSuffix}_NoResults.txt)" -ForegroundColor Yellow
            }

            # Sign-in Logs export
            $csv = Join-Path $report.OutputFolder "SignInLogs$ticketSuffix.csv"
            $json = Join-Path $report.OutputFolder "SignInLogs$ticketSuffix.json"
            if ($report.SignInLogs -and $report.SignInLogs.Count -gt 0) {
                try { 
                    $report.SignInLogs | Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8
                    $report.FilePaths.SignInLogsCsv = $csv
                    Write-Host "Exported $($report.SignInLogs.Count) sign-in log entries to SignInLogs.csv" -ForegroundColor Green
                }
                catch { 
                    $report.SignInLogs | ConvertTo-Json -Depth 8 | Out-File -FilePath $json -Encoding utf8
                    $report.FilePaths.SignInLogsJson = $json
                    Write-Warning "Failed to export sign-in logs to CSV, exported to JSON instead"
                }
                if ($report.SignInLogsCoverageNote) {
                    $coverageFile = Join-Path $report.OutputFolder "SignInLogs${ticketSuffix}_CoverageNote.txt"
                    $report.SignInLogsCoverageNote | Out-File -FilePath $coverageFile -Encoding utf8
                    $report.FilePaths.SignInLogsCoverageNote = $coverageFile
                }
            } elseif ($report.SignInLogsError) {
                # Write error to a text file
                $errorFile = Join-Path $report.OutputFolder "SignInLogs${ticketSuffix}_Error.txt"
                "Error collecting Sign-in Logs:`n$($report.SignInLogsError)`n`nNote: Sign-in logs require Azure AD Premium P1 or P2 license. Free tenants are limited to 7 days of data." | Out-File -FilePath $errorFile -Encoding utf8
                $report.FilePaths.SignInLogsError = $errorFile
                Write-Host "Sign-in log collection failed - see SignInLogs${ticketSuffix}_Error.txt" -ForegroundColor Yellow
            } elseif ($IncludeSignInLogs) {
                # Requested but no rows and no error (e.g. legitimately empty range) — still emit a marker file so bulk exports show sign-in was attempted
                $infoFile = Join-Path $report.OutputFolder "SignInLogs${ticketSuffix}_NoResults.txt"
                $infoMsg = @"
Sign-in Logs Query Completed - No Results Found

Sign-in logs were requested but no rows were returned (no exception was recorded).

Date range: last $SignInLogsDaysBack day(s) from collection settings (or report date range if used)
Query time: $($report.Timestamp)

If you expected data:
- Confirm AuditLog.Read.All (and licensing for ranges over 7 days on non-Premium tenants)
- Try all-users mode (clear per-user filters) if you used user-scoped export
- Check Entra portal Sign-in logs for the same window
"@
                $infoMsg | Out-File -FilePath $infoFile -Encoding utf8
                $report.FilePaths.SignInLogsInfo = $infoFile
                Write-Host "Sign-in logs: no rows exported (see SignInLogs${ticketSuffix}_NoResults.txt)" -ForegroundColor Yellow
            }
            if ($report.SignInLogsLicenseLimited) {
                $portal = if ($report.SignInLogsPortalUrl) { [string]$report.SignInLogsPortalUrl } else { 'https://entra.microsoft.com/#view/Microsoft_AAD_IAM/ActiveDirectoryMenuBlade/~/SignIns' }
                $licenseFile = Join-Path $report.OutputFolder "SignInLogs${ticketSuffix}_LicenseLimited.txt"
                @"
This tenant is not licensed for a full Microsoft Graph interactive sign-in export.
Entra ID P1 or P2 is required for auditLogs/signIns. A Global Administrator sign-in does not bypass that.

Any SignInLogs CSV in this pack is the Exchange unified-audit failback (thinner: no conditional access, risk, or device compliance).

Download the interactive sign-in log from the Entra portal and add that file to this pack:
$portal

Entra admin center → Identity → Monitoring & health → Sign-in logs → Download.
"@ | Out-File -FilePath $licenseFile -Encoding utf8
                $report.FilePaths.SignInLogsLicenseLimited = $licenseFile
            }

            # Intune Device Records export
            $csv = Join-Path $report.OutputFolder "IntuneDevices$ticketSuffix.csv"
            $json = Join-Path $report.OutputFolder "IntuneDevices$ticketSuffix.json"
            if ($report.IntuneDevicesError) {
                # Write error to a text file
                $errorFile = Join-Path $report.OutputFolder "IntuneDevices${ticketSuffix}_Error.txt"
                "Error collecting Intune Device Records:`n$($report.IntuneDevicesError)`n`nNote: Intune device records require DeviceManagementManagedDevices.Read.All permission and Intune license." | Out-File -FilePath $errorFile -Encoding utf8
                $report.FilePaths.IntuneDevicesError = $errorFile
                Write-Host "Intune device collection failed - see IntuneDevices${ticketSuffix}_Error.txt" -ForegroundColor Yellow
            } elseif ($report.IntuneDevices -and $report.IntuneDevices.Count -gt 0) {
                try { 
                    $report.IntuneDevices | Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8
                    $report.FilePaths.IntuneDevicesCsv = $csv
                    Write-Host "Exported $($report.IntuneDevices.Count) Intune device record(s) to IntuneDevices$ticketSuffix.csv" -ForegroundColor Green
                }
                catch { 
                    $report.IntuneDevices | ConvertTo-Json -Depth 8 | Out-File -FilePath $json -Encoding utf8
                    $report.FilePaths.IntuneDevicesJson = $json
                    Write-Warning "Failed to export Intune devices to CSV, exported to JSON instead"
                }
            } elseif ($IncludeIntuneDevices) {
                $infoFile = Join-Path $report.OutputFolder "IntuneDevices${ticketSuffix}_NoResults.txt"
                @"
Intune Device Records Query Completed - No Results Found

IncludeIntuneDevices=true but no device records were exported (and no exception was recorded).

Possible reasons:
- No Intune-managed devices for the selected users / tenant
- DeviceManagementManagedDevices.Read.All consented but Graph returned an empty set
- Sign-in logs had no device IDs to resolve

Query time: $($report.Timestamp)
"@ | Out-File -FilePath $infoFile -Encoding utf8
                $report.FilePaths.IntuneDevicesInfo = $infoFile
                Write-Host "No Intune device records found - see IntuneDevices${ticketSuffix}_NoResults.txt" -ForegroundColor Yellow
            }

            # Conditional Access Policies export
            $csv = Join-Path $report.OutputFolder "ConditionalAccessPolicies$ticketSuffix.csv"
            $json = Join-Path $report.OutputFolder "ConditionalAccessPolicies$ticketSuffix.json"
            if ($report.ConditionalAccessPolicies -and $report.ConditionalAccessPolicies.Count -gt 0) {
                try {
                    # Flatten CA policies for CSV export
                    $caPoliciesFlat = $report.ConditionalAccessPolicies | ForEach-Object {
                        [PSCustomObject]@{
                            PolicyId = $_.Id
                            DisplayName = $_.DisplayName
                            State = $_.State
                            CreatedDateTime = $_.CreatedDateTime
                            ModifiedDateTime = $_.ModifiedDateTime
                            RiskLevel = $_.RiskLevel
                            RiskScore = $_.Analysis.RiskScore
                            IsEnabled = $_.Analysis.IsEnabled
                            HasSuspiciousConditions = $_.Analysis.HasSuspiciousConditions
                            HasSuspiciousControls = $_.Analysis.HasSuspiciousControls
                            SuspiciousIndicators = ($_.Analysis.SuspiciousIndicators -join "; ")
                            UserIncludeAll = if ($_.Conditions.Users.IncludeUsers) { $_.Conditions.Users.IncludeUsers -contains "All" } else { $false }
                            UserExcludeCount = if ($_.Conditions.Users.ExcludeUsers) { $_.Conditions.Users.ExcludeUsers.Count } else { 0 }
                            LocationIncludeAll = if ($_.Conditions.Locations.IncludeLocations) { $_.Conditions.Locations.IncludeLocations -contains "All" } else { $false }
                            RequiresMfa = if ($_.GrantControls.BuiltInControls) { $_.GrantControls.BuiltInControls -contains "mfa" } else { $false }
                            RequiresCompliantDevice = if ($_.GrantControls.BuiltInControls) { $_.GrantControls.BuiltInControls -contains "compliantDevice" } else { $false }
                            RequiresHybridDevice = if ($_.GrantControls.BuiltInControls) { $_.GrantControls.BuiltInControls -contains "domainJoinedDevice" } else { $false }
                            SignInFrequencyHours = if ($_.SessionControls.SignInFrequency) { $_.SessionControls.SignInFrequency.Value } else { $null }
                        }
                    }
                    $caPoliciesFlat | Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8
                    $report.FilePaths.ConditionalAccessPoliciesCsv = $csv
                } catch {
                    Write-Warning "Failed to export CA Policies to CSV: $($_.Exception.Message)"
                    try {
                        $report.ConditionalAccessPolicies | ConvertTo-Json -Depth 10 | Out-File -FilePath $json -Encoding utf8
                        $report.FilePaths.ConditionalAccessPoliciesJson = $json
                    } catch {
                        Write-Warning "Failed to export CA Policies to JSON: $($_.Exception.Message)"
                    }
                }
            } elseif ($report.CAPoliciesError) {
                # Write error to a text file
                $errorFile = Join-Path $report.OutputFolder "ConditionalAccessPolicies${ticketSuffix}_Error.txt"
                "Error collecting Conditional Access Policies:`n$($report.CAPoliciesError)" | Out-File -FilePath $errorFile -Encoding utf8
                $report.FilePaths.ConditionalAccessPoliciesError = $errorFile
            } elseif ($IncludeConditionalAccessPolicies) {
                $infoFile = Join-Path $report.OutputFolder "ConditionalAccessPolicies${ticketSuffix}_NoResults.txt"
                @"
Conditional Access Policies Query Completed - No Results Found

IncludeConditionalAccessPolicies=true but no policies were exported (and no exception was recorded).

Possible reasons:
- Tenant has zero Conditional Access policies
- Policy.Read.All consented but Graph returned an empty set
- Azure AD Premium P1+ required for CA in some tenants

Query time: $($report.Timestamp)
"@ | Out-File -FilePath $infoFile -Encoding utf8
                $report.FilePaths.ConditionalAccessPoliciesInfo = $infoFile
                Write-Host "No Conditional Access policies exported - see ConditionalAccessPolicies${ticketSuffix}_NoResults.txt" -ForegroundColor Yellow
            }

            # App Registrations export
            $csv = Join-Path $report.OutputFolder "AppRegistrations$ticketSuffix.csv"
            $json = Join-Path $report.OutputFolder "AppRegistrations$ticketSuffix.json"
            if ($report.AppRegistrations -and $report.AppRegistrations.Count -gt 0) {
                try {
                    # Flatten app registrations for CSV export
                    $appRegsFlat = $report.AppRegistrations | ForEach-Object {
                        [PSCustomObject]@{
                            AppId = $_.AppId
                            DisplayName = $_.DisplayName
                            PublisherDomain = $_.PublisherDomain
                            CreatedDateTime = $_.CreatedDateTime
                            RiskLevel = $_.RiskLevel
                            RiskScore = $_.Analysis.RiskScore
                            HasHighPrivilegePermissions = $_.Analysis.HasHighPrivilegePermissions
                            HasSuspiciousPermissions = $_.Analysis.HasSuspiciousPermissions
                            HasUserConsent = $_.Analysis.HasUserConsent
                            SuspiciousIndicators = ($_.Analysis.SuspiciousIndicators -join "; ")
                            RequiredPermissions = ($_.RequiredPermissions -join "; ")
                            HasCertificates = $_.HasCertificates
                            HasPasswordCredentials = $_.HasPasswordCredentials
                            WebRedirectUris = ($_.WebRedirectUris -join "; ")
                            ServicePrincipalId = if ($_.ServicePrincipal) { $_.ServicePrincipal.Id } else { $null }
                            ServicePrincipalType = if ($_.ServicePrincipal) { $_.ServicePrincipal.ServicePrincipalType } else { $null }
                        }
                    }
                    $appRegsFlat | Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8
                    $report.FilePaths.AppRegistrationsCsv = $csv
                } catch {
                    Write-Warning "Failed to export App Registrations to CSV: $($_.Exception.Message)"
                    try {
                        $report.AppRegistrations | ConvertTo-Json -Depth 10 | Out-File -FilePath $json -Encoding utf8
                        $report.FilePaths.AppRegistrationsJson = $json
                    } catch {
                        Write-Warning "Failed to export App Registrations to JSON: $($_.Exception.Message)"
                    }
                }
            } elseif ($report.AppRegistrationsError) {
                # Write error to a text file
                $errorFile = Join-Path $report.OutputFolder "AppRegistrations${ticketSuffix}_Error.txt"
                "Error collecting App Registrations:`n$($report.AppRegistrationsError)" | Out-File -FilePath $errorFile -Encoding utf8
                $report.FilePaths.AppRegistrationsError = $errorFile
            } elseif ($IncludeAppRegistrations) {
                $infoFile = Join-Path $report.OutputFolder "AppRegistrations${ticketSuffix}_NoResults.txt"
                @"
App Registrations Query Completed - No Results Found

IncludeAppRegistrations=true but no apps were exported (and no exception was recorded).

Possible reasons:
- Tenant has zero app registrations (unusual)
- Application.Read.All consented but Graph returned an empty set

Query time: $($report.Timestamp)
"@ | Out-File -FilePath $infoFile -Encoding utf8
                $report.FilePaths.AppRegistrationsInfo = $infoFile
                Write-Host "No App Registrations exported - see AppRegistrations${ticketSuffix}_NoResults.txt" -ForegroundColor Yellow
            }

            # SharePoint Activity export
            $csv = Join-Path $report.OutputFolder "SharePointActivity$ticketSuffix.csv"
            $json = Join-Path $report.OutputFolder "SharePointActivity$ticketSuffix.json"
            if ($report.SharePointActivitySkippedReason) {
                $skipFile = Join-Path $report.OutputFolder "SharePointActivity${ticketSuffix}_Skipped.txt"
                $report.SharePointActivitySkippedReason | Out-File -FilePath $skipFile -Encoding utf8
                $report.FilePaths.SharePointActivitySkipped = $skipFile
                Write-Host "SharePoint Activity skipped (UAL duplicate) - see Skipped note" -ForegroundColor DarkCyan
            } elseif ($report.SharePointActivityError) {
                # Error occurred - write error file
                $errorFile = Join-Path $report.OutputFolder "SharePointActivity${ticketSuffix}_Error.txt"
                $report.SharePointActivityError | Out-File -FilePath $errorFile -Encoding UTF8
                $report.FilePaths.SharePointActivityError = $errorFile
                Write-Host "SharePoint Activity collection failed - see error file" -ForegroundColor Yellow
            } elseif ($report.SharePointActivity -and $report.SharePointActivity.Count -gt 0) {
                # Data collected - export CSV
                try { 
                    $report.SharePointActivity | Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8
                    $report.FilePaths.SharePointActivityCsv = $csv
                    Write-Host "Exported $($report.SharePointActivity.Count) SharePoint activity entries" -ForegroundColor Green
                }
                catch { 
                    $report.SharePointActivity | ConvertTo-Json -Depth 8 | Out-File -FilePath $json -Encoding utf8
                    $report.FilePaths.SharePointActivityJson = $json
                    Write-Warning "Failed to export SharePoint activity to CSV, exported to JSON instead"
                }
            } elseif ($IncludeSharePointActivity) {
                # No data and no error - create empty CSV with explanatory note
                try {
                    $emptyCsv = @"
Report Period
No data available for the specified time period.
Note: SharePoint activity reports require Reports.Read.All permission and Microsoft 365 E5 (or equivalent) license. If you expected data, check for permission/license issues.
"@
                    $emptyCsv | Out-File -FilePath $csv -Encoding UTF8
                    $report.FilePaths.SharePointActivityCsv = $csv
                    Write-Host "No SharePoint activity data found - created empty CSV" -ForegroundColor Gray
                } catch {
                    Write-Warning "Failed to create empty SharePoint activity CSV: $($_.Exception.Message)"
                }
            }

            # OneDrive Activity export
            $csv = Join-Path $report.OutputFolder "OneDriveActivity$ticketSuffix.csv"
            $json = Join-Path $report.OutputFolder "OneDriveActivity$ticketSuffix.json"
            if ($report.OneDriveActivitySkippedReason) {
                $skipFile = Join-Path $report.OutputFolder "OneDriveActivity${ticketSuffix}_Skipped.txt"
                $report.OneDriveActivitySkippedReason | Out-File -FilePath $skipFile -Encoding utf8
                $report.FilePaths.OneDriveActivitySkipped = $skipFile
                Write-Host "OneDrive Activity skipped (UAL duplicate) - see Skipped note" -ForegroundColor DarkCyan
            } elseif ($report.OneDriveActivityError) {
                # Error occurred - write error file
                $errorFile = Join-Path $report.OutputFolder "OneDriveActivity${ticketSuffix}_Error.txt"
                $report.OneDriveActivityError | Out-File -FilePath $errorFile -Encoding UTF8
                $report.FilePaths.OneDriveActivityError = $errorFile
                Write-Host "OneDrive Activity collection failed - see error file" -ForegroundColor Yellow
            } elseif ($report.OneDriveActivity -and $report.OneDriveActivity.Count -gt 0) {
                # Data collected - export CSV
                try { 
                    $report.OneDriveActivity | Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8
                    $report.FilePaths.OneDriveActivityCsv = $csv
                    Write-Host "Exported $($report.OneDriveActivity.Count) OneDrive activity entries" -ForegroundColor Green
                }
                catch { 
                    $report.OneDriveActivity | ConvertTo-Json -Depth 8 | Out-File -FilePath $json -Encoding utf8
                    $report.FilePaths.OneDriveActivityJson = $json
                    Write-Warning "Failed to export OneDrive activity to CSV, exported to JSON instead"
                }
            } elseif ($IncludeOneDriveActivity) {
                # No data and no error - create empty CSV with explanatory note
                try {
                    $emptyCsv = @"
Report Period
No data available for the specified time period.
Note: OneDrive activity reports require Reports.Read.All permission and Microsoft 365 E5 (or equivalent) license. If you expected data, check for permission/license issues.
"@
                    $emptyCsv | Out-File -FilePath $csv -Encoding UTF8
                    $report.FilePaths.OneDriveActivityCsv = $csv
                    Write-Host "No OneDrive activity data found - created empty CSV" -ForegroundColor Gray
                } catch {
                    Write-Warning "Failed to create empty OneDrive activity CSV: $($_.Exception.Message)"
                }
            }

            # Teams Activity export
            $csv = Join-Path $report.OutputFolder "TeamsActivity$ticketSuffix.csv"
            $json = Join-Path $report.OutputFolder "TeamsActivity$ticketSuffix.json"
            if ($report.TeamsActivityError) {
                # Error occurred - write error file
                $errorFile = Join-Path $report.OutputFolder "TeamsActivity${ticketSuffix}_Error.txt"
                $report.TeamsActivityError | Out-File -FilePath $errorFile -Encoding UTF8
                $report.FilePaths.TeamsActivityError = $errorFile
                Write-Host "Teams Activity collection failed - see error file" -ForegroundColor Yellow
            } elseif ($report.TeamsActivity -and $report.TeamsActivity.Count -gt 0) {
                # Data collected - export CSV
                try { 
                    $report.TeamsActivity | Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8
                    $report.FilePaths.TeamsActivityCsv = $csv
                    Write-Host "Exported $($report.TeamsActivity.Count) Teams activity entries" -ForegroundColor Green
                }
                catch { 
                    $report.TeamsActivity | ConvertTo-Json -Depth 8 | Out-File -FilePath $json -Encoding utf8
                    $report.FilePaths.TeamsActivityJson = $json
                    Write-Warning "Failed to export Teams activity to CSV, exported to JSON instead"
                }
            } elseif ($IncludeTeamsActivity) {
                # No data and no error - create empty CSV with explanatory note
                try {
                    $emptyCsv = @"
Report Period
No data available for the specified time period.
Note: Teams activity reports require Reports.Read.All permission and Microsoft 365 E5 (or equivalent) license. If you expected data, check for permission/license issues.
"@
                    $emptyCsv | Out-File -FilePath $csv -Encoding UTF8
                    $report.FilePaths.TeamsActivityCsv = $csv
                    Write-Host "No Teams activity data found - created empty CSV" -ForegroundColor Gray
                } catch {
                    Write-Warning "Failed to create empty Teams activity CSV: $($_.Exception.Message)"
                }
            }

            # SharePoint Sharing Links export
            $csv = Join-Path $report.OutputFolder "SharePointSharing$ticketSuffix.csv"
            $json = Join-Path $report.OutputFolder "SharePointSharing$ticketSuffix.json"
            if ($report.SharePointSharingError) {
                # Error occurred - write error file
                $errorFile = Join-Path $report.OutputFolder "SharePointSharing${ticketSuffix}_Error.txt"
                $report.SharePointSharingError | Out-File -FilePath $errorFile -Encoding UTF8
                $report.FilePaths.SharePointSharingError = $errorFile
                Write-Host "SharePoint Sharing collection failed - see error file" -ForegroundColor Yellow
            } elseif ($report.SharePointSharing -and $report.SharePointSharing.Count -gt 0) {
                # Data collected - export CSV
                try { 
                    $report.SharePointSharing | Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8
                    $report.FilePaths.SharePointSharingCsv = $csv
                    Write-Host "Exported $($report.SharePointSharing.Count) SharePoint sharing links" -ForegroundColor Green
                }
                catch { 
                    $report.SharePointSharing | ConvertTo-Json -Depth 8 | Out-File -FilePath $json -Encoding utf8
                    $report.FilePaths.SharePointSharingJson = $json
                    Write-Warning "Failed to export SharePoint sharing to CSV, exported to JSON instead"
                }
            } elseif ($IncludeSharePointSharing) {
                # No data and no error - create empty CSV with explanatory note
                try {
                    $emptyCsv = @"
SiteId
No sharing links found.
Note: SharePoint sharing links require Sites.Read.All permission. If you expected data, verify permissions.
"@
                    $emptyCsv | Out-File -FilePath $csv -Encoding UTF8
                    $report.FilePaths.SharePointSharingCsv = $csv
                    Write-Host "No SharePoint sharing links found - created empty CSV" -ForegroundColor Gray
                } catch {
                    Write-Warning "Failed to create empty SharePoint sharing CSV: $($_.Exception.Message)"
                }
            }

            # Security Alerts export
            $csv = Join-Path $report.OutputFolder "SecurityAlerts$ticketSuffix.csv"
            $json = Join-Path $report.OutputFolder "SecurityAlerts$ticketSuffix.json"
            if ($report.SecurityAlertsError) {
                # Error occurred - write error file
                $errorFile = Join-Path $report.OutputFolder "SecurityAlerts${ticketSuffix}_Error.txt"
                $report.SecurityAlertsError | Out-File -FilePath $errorFile -Encoding UTF8
                $report.FilePaths.SecurityAlertsError = $errorFile
                Write-Host "Security Alerts collection failed - see error file" -ForegroundColor Yellow
            } elseif ($report.SecurityAlerts -and $report.SecurityAlerts.Count -gt 0) {
                # Data collected - export CSV
                try { 
                    $report.SecurityAlerts | Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8
                    $report.FilePaths.SecurityAlertsCsv = $csv
                    Write-Host "Exported $($report.SecurityAlerts.Count) security alerts" -ForegroundColor Green
                }
                catch { 
                    $report.SecurityAlerts | ConvertTo-Json -Depth 8 | Out-File -FilePath $json -Encoding utf8
                    $report.FilePaths.SecurityAlertsJson = $json
                    Write-Warning "Failed to export security alerts to CSV, exported to JSON instead"
                }
            } elseif ($IncludeSecurityAlerts) {
                # No data and no error - create empty CSV with explanatory note
                try {
                    $emptyCsv = @"
Id
No security alerts found for the specified time period.
Note: Security alerts require SecurityAlert.Read.All permission and Microsoft Defender for Office 365 (E5). If you expected data, check for permission/license issues.
"@
                    $emptyCsv | Out-File -FilePath $csv -Encoding UTF8
                    $report.FilePaths.SecurityAlertsCsv = $csv
                    Write-Host "No security alerts found - created empty CSV" -ForegroundColor Gray
                } catch {
                    Write-Warning "Failed to create empty Security Alerts CSV: $($_.Exception.Message)"
                }
            }

            # Security Incidents export
            Write-Host "Exporting Security Incidents..." -ForegroundColor Gray
            $csv = Join-Path $report.OutputFolder "SecurityIncidents$ticketSuffix.csv"
            $json = Join-Path $report.OutputFolder "SecurityIncidents$ticketSuffix.json"
            if ($report.SecurityIncidentsError) {
                # Error occurred - write error file
                $errorFile = Join-Path $report.OutputFolder "SecurityIncidents${ticketSuffix}_Error.txt"
                $report.SecurityIncidentsError | Out-File -FilePath $errorFile -Encoding UTF8
                $report.FilePaths.SecurityIncidentsError = $errorFile
                Write-Host "Security Incidents collection failed - see error file" -ForegroundColor Yellow
            } elseif ($report.SecurityIncidents -and $report.SecurityIncidents.Count -gt 0) {
                # Data collected - export CSV
                try { 
                    $report.SecurityIncidents | Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8
                    $report.FilePaths.SecurityIncidentsCsv = $csv
                    Write-Host "Exported $($report.SecurityIncidents.Count) security incidents" -ForegroundColor Green
                }
                catch { 
                    $report.SecurityIncidents | ConvertTo-Json -Depth 8 | Out-File -FilePath $json -Encoding utf8
                    $report.FilePaths.SecurityIncidentsJson = $json
                    Write-Warning "Failed to export security incidents to CSV, exported to JSON instead"
                }
            } elseif ($IncludeSecurityIncidents) {
                # No data and no error - create empty CSV with explanatory note
                try {
                    $emptyCsv = @"
Id
No security incidents found for the specified time period.
Note: Security incidents require SecurityIncident.Read.All permission and Microsoft Defender for Office 365 (E5). If you expected data, check for permission/license issues.
"@
                    $emptyCsv | Out-File -FilePath $csv -Encoding UTF8
                    $report.FilePaths.SecurityIncidentsCsv = $csv
                    Write-Host "No security incidents found - created empty CSV" -ForegroundColor Gray
                } catch {
                    Write-Warning "Failed to create empty Security Incidents CSV: $($_.Exception.Message)"
                }
            }

            foreach ($extraExport in @(
                @{ Prop = 'AnonymousSharePointSharing'; File = 'AnonymousSharePointSharing'; Include = $IncludeAnonymousSharePointSharing; Note = 'Requires Exchange Online Unified Audit (View-Only Audit Logs).' },
                @{ Prop = 'SharePointFileSharingLinks'; File = 'SharePointFileSharingLinks'; Include = $IncludeSharePointFileSharingLinks; Note = 'Requires Sites.Read.All (scoped to selected users OneDrive when users are set).' },
                @{ Prop = 'DLPViolations'; File = 'DLPViolations'; Include = $IncludeDLPViolations; Note = 'Requires Exchange Online Unified Audit (ComplianceDLP*); Graph SecurityAlert.Read.All optional for alert enrichment.' },
                @{ Prop = 'SharePointOneDriveFileActions'; File = 'SharePointOneDriveFileActions'; Include = $IncludeSharePointOneDriveFileActions; Note = 'Requires View-Only Audit Logs (Exchange Online).' }
            )) {
                $csv = Join-Path $report.OutputFolder "$($extraExport.File)$ticketSuffix.csv"
                $json = Join-Path $report.OutputFolder "$($extraExport.File)$ticketSuffix.json"
                $errProp = "$($extraExport.Prop)Error"
                $skipProp = "$($extraExport.Prop)SkippedReason"
                $data = $report.($extraExport.Prop)
                $err = $report.$errProp
                $skipReason = $report.$skipProp
                if ($skipReason) {
                    $skipFile = Join-Path $report.OutputFolder "$($extraExport.File)${ticketSuffix}_Skipped.txt"
                    $skipReason | Out-File -FilePath $skipFile -Encoding UTF8
                    $report.FilePaths["$($extraExport.Prop)Skipped"] = $skipFile
                    Write-Host "$($extraExport.File) skipped (UAL duplicate) - see Skipped note" -ForegroundColor DarkCyan
                } elseif ($err) {
                    $errorFile = Join-Path $report.OutputFolder "$($extraExport.File)${ticketSuffix}_Error.txt"
                    $err | Out-File -FilePath $errorFile -Encoding UTF8
                    $report.FilePaths["$($extraExport.Prop)Error"] = $errorFile
                    Write-Host "$($extraExport.File) collection failed - see error file" -ForegroundColor Yellow
                } elseif ($data -and $data.Count -gt 0) {
                    try {
                        $data | Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8
                        $report.FilePaths["$($extraExport.Prop)Csv"] = $csv
                        Write-Host "Exported $($data.Count) $($extraExport.File) rows" -ForegroundColor Green
                    } catch {
                        $data | ConvertTo-Json -Depth 8 | Out-File -FilePath $json -Encoding utf8
                        $report.FilePaths["$($extraExport.Prop)Json"] = $json
                    }
                } elseif ($extraExport.Include) {
                    "No $($extraExport.File) data found.`nNote: $($extraExport.Note)" | Out-File -FilePath $csv -Encoding UTF8
                    $report.FilePaths["$($extraExport.Prop)Csv"] = $csv
                }
            }

            # User Security Posture export (combined MFA + Groups + Mailbox Forwarding/Delegation)
            try {
                Write-Host "Building User Security Posture export (MFA + groups + forwarding)..." -ForegroundColor Gray
                $userPosture = New-Object System.Collections.Generic.List[object]

                # Create lookup dictionary for mailbox forwarding/delegation by UPN
                $mbxLookup = @{}
                if ($report.MailboxForwarding) {
                    foreach ($mbx in $report.MailboxForwarding) {
                        $mbxLookup[$mbx.UserPrincipalName] = $mbx
                    }
                }

                # Create lookup dictionary for user groups by UPN
                $groupsLookup = @{}
                if ($report.UserSecurityGroups) {
                    foreach ($userGroup in $report.UserSecurityGroups) {
                        $groupsLookup[$userGroup.UserPrincipalName] = $userGroup.GroupsAndRoles
                    }
                }

                # Determine which users to include in the export
                $usersToExport = @()
                if ($SelectedUsers -and $SelectedUsers.Count -gt 0) {
                    # Filter to selected users only
                    $selectedUserSet = @{}
                    foreach ($user in $SelectedUsers) {
                        if ($user -is [string]) {
                            $selectedUserSet[$user.ToLower()] = $user
                        } elseif ($user.UserPrincipalName) {
                            $selectedUserSet[$user.UserPrincipalName.ToLower()] = $user.UserPrincipalName
                        }
                    }
                    
                    # Build list from selected users
                    foreach ($userKey in $selectedUserSet.Keys) {
                        $upn = $selectedUserSet[$userKey]
                        # Try to find user in MFA coverage, groups, or mailbox forwarding
                        $found = $false
                        if ($report.MfaCoverage -and $report.MfaCoverage.Users) {
                            $mfaUser = $report.MfaCoverage.Users | Where-Object { $_.UserPrincipalName -eq $upn -or $_.UserPrincipalName.ToLower() -eq $upn.ToLower() } | Select-Object -First 1
                            if ($mfaUser) {
                                $usersToExport += $mfaUser
                                $found = $true
                            }
                        }
                        if (-not $found) {
                            # Create a basic user object if not found in MFA coverage
                            $usersToExport += [pscustomobject]@{
                                UserPrincipalName = $upn
                                DisplayName = $upn
                                PerUserMfaEnabled = $false
                                SecurityDefaults = $false
                                CARequiresMfa = 'Unknown'
                                MfaCovered = $false
                                MfaCoveredIncomplete = $true
                            }
                        }
                    }
                } else {
                    # No selection - use all MFA coverage users
                    if ($report.MfaCoverage -and $report.MfaCoverage.Users) {
                        $usersToExport = $report.MfaCoverage.Users
                    }
                }

                # Import EntraInvestigator module for per-user MFA status
                $entraModuleLoaded = $false
                try {
                    $entraModulePath = Join-Path $PSScriptRoot 'EntraInvestigator.psm1'
                    if (Test-Path $entraModulePath) {
                        Import-Module $entraModulePath -Force -ErrorAction SilentlyContinue
                        $entraModuleLoaded = $true
                    }
                } catch {}

                $userExportCount = @($usersToExport).Count
                $doEntraPerUserDetail = $false
                if ($entraModuleLoaded -and -not (Test-GraphRestBearerToken)) {
                    try { if (Get-MgContext -ErrorAction Stop) { $doEntraPerUserDetail = $true } } catch {}
                }
                if ($userExportCount -gt 0) {
                    Write-Host "  User Security Posture: $userExportCount user row(s) to build$(if ($doEntraPerUserDetail) { ' (per-user Entra MFA detail — may take several minutes for full tenant)' } else { '' })" -ForegroundColor Gray
                }

                # Build user posture for each user
                $postureIdx = 0
                foreach ($mfaUser in @($usersToExport)) {
                    $postureIdx++
                    if ($postureIdx -eq 1 -or $postureIdx % 25 -eq 0 -or $postureIdx -eq $userExportCount) {
                        Write-Host "  User posture progress: $postureIdx / $userExportCount" -ForegroundColor DarkGray
                    }
                    $upn = $mfaUser.UserPrincipalName
                    $mbxData = $mbxLookup[$upn]
                    $groupsData = $groupsLookup[$upn]

                    # Get detailed per-user MFA status if module is available
                    $perUserMfaStatus = $null
                    $perUserMfaDetails = $null
                    $perUserMfaOverallStatus = $null
                    $perUserMfaSummary = $null
                    if ($doEntraPerUserDetail) {
                        try {
                            $mfaStatus = Get-EntraUserMfaStatus -UserPrincipalName $upn -ErrorAction SilentlyContinue
                            if ($mfaStatus) {
                                $perUserMfaStatus = $mfaStatus.PerUserMfa.Enabled
                                $perUserMfaDetails = $mfaStatus.PerUserMfa.Details
                                $perUserMfaOverallStatus = $mfaStatus.OverallStatus
                                $perUserMfaSummary = $mfaStatus.Summary
                            }
                        } catch {
                            # Ignore errors getting per-user MFA status
                        }
                    }

                    $userPosture.Add([pscustomobject]@{
                        UserPrincipalName           = $upn
                        DisplayName                 = $mfaUser.DisplayName
                        RecipientType               = if ($mbxData) { $mbxData.RecipientType } else { $null }
                        # MFA columns (from organization-wide MFA coverage)
                        PerUserMfaEnabled           = $mfaUser.PerUserMfaEnabled
                        SecurityDefaults            = $mfaUser.SecurityDefaults
                        CARequiresMfa               = $mfaUser.CARequiresMfa
                        MfaCovered                  = $mfaUser.MfaCovered
                        MfaCoveredIncomplete        = if ($null -ne $mfaUser.MfaCoveredIncomplete) { $mfaUser.MfaCoveredIncomplete } else { $false }
                        # Per-user detailed MFA status
                        PerUserMfaStatus            = $perUserMfaStatus
                        PerUserMfaDetails           = $perUserMfaDetails
                        PerUserMfaOverallStatus     = $perUserMfaOverallStatus
                        PerUserMfaSummary           = $perUserMfaSummary
                        # Groups/Roles
                        GroupsAndRoles              = $groupsData
                        # Mailbox Forwarding
                        ForwardingAddress           = if ($mbxData) { $mbxData.ForwardingAddress } else { $null }
                        ForwardingSmtpAddress       = if ($mbxData) { $mbxData.ForwardingSmtpAddress } else { $null }
                        DeliverToMailboxAndForward  = if ($mbxData) { $mbxData.DeliverToMailboxAndForward } else { $null }
                        # Delegation
                        FullAccessUsers             = if ($mbxData) { $mbxData.FullAccessUsers } else { $null }
                        SendAsUsers                 = if ($mbxData) { $mbxData.SendAsUsers } else { $null }
                        SendOnBehalfUsers           = if ($mbxData) { $mbxData.SendOnBehalfUsers } else { $null }
                    }) | Out-Null
                }

                # Export combined user security posture
                if ($userPosture.Count -gt 0) {
                    $csv = Join-Path $report.OutputFolder "UserSecurityPosture$ticketSuffix.csv"
                    try {
                        $userPosture | Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8
                        $report.FilePaths.UserSecurityPostureCsv = $csv
                        Write-Host "Exported $($userPosture.Count) User Security Posture row(s)" -ForegroundColor Green
                    } catch {}
                }
            } catch {
                Write-Warning "Failed to create UserSecurityPosture export: $($_.Exception.Message)"
            }
        } catch { $exportError = $_ }

        Write-Host "Primary CSV export phase complete." -ForegroundColor Gray
        try {
            $mcpMod = Join-Path $PSScriptRoot 'McpLogCase.psm1'
            if (Test-Path -LiteralPath $mcpMod) {
                Import-Module $mcpMod -Force
                $ticketText = ''
                if ($report.TicketNumbers) { $ticketText = (@($report.TicketNumbers) -join ' ') }
                $sent = Send-McpLogDirectory -Folder ([string]$report.OutputFolder) -Client ([string]$report.Company) -Ticket $ticketText
                if ($sent.Message) { Write-Host $sent.Message -ForegroundColor Cyan }
            }
        }
        catch {
            Write-Warning "Log MCP copy failed: $($_.Exception.Message)"
        }

        # Safety net: when sign-in logs were requested, ensure at least one sign-in artifact exists.
        # This prevents silent "no file" outcomes if an unexpected export-phase exception skips that section.
        if ($IncludeSignInLogs) {
            $hasSignInArtifact = ($report.FilePaths.SignInLogsCsv -or $report.FilePaths.SignInLogsJson -or $report.FilePaths.SignInLogsError -or $report.FilePaths.SignInLogsInfo)
            if (-not $hasSignInArtifact -and $report.OutputFolder) {
                $fallback = Join-Path $report.OutputFolder "SignInLogs$ticketSuffix`_ExportIssue.txt"
                $msg = @"
Sign-in Logs Export Artifact Missing

Sign-in logs were requested, but no SignInLogs CSV/JSON/Error/NoResults file was created.
This usually indicates another export-phase exception interrupted sign-in artifact writing.

Timestamp: $($report.Timestamp)
Output folder: $($report.OutputFolder)
IncludeSignInLogs: $IncludeSignInLogs
SignInLogsError (if set): $($report.SignInLogsError)
Export phase error (if set): $(if ($exportError) { $exportError.Exception.Message } else { 'None captured' })
"@
                try {
                    $msg | Out-File -FilePath $fallback -Encoding utf8
                    $report.FilePaths.SignInLogsExportIssue = $fallback
                    Write-Warning "Sign-in logs requested but no sign-in artifact was produced. See SignInLogs$ticketSuffix`_ExportIssue.txt"
                } catch {
                    Write-Warning "Failed to write sign-in export fallback marker: $($_.Exception.Message)"
                }
            }
        }

        # Generate Memberberry-Slim package (ticket + exceptions + settings) or fallback to AI readme
        $report.FilePaths.MemberberrySlimPackage = $null
        try {
            $ticketNumsArray = @()
            if ($report.TicketNumbers) {
                if ($report.TicketNumbers -is [string]) { $ticketNumsArray = @($report.TicketNumbers) }
                elseif ($report.TicketNumbers -is [array]) { $ticketNumsArray = $report.TicketNumbers }
                else { $ticketNumsArray = @($report.TicketNumbers) }
            }
            $ticketContent = if ($report.TicketContent) { $report.TicketContent } else { "" }
            $hasTicketInfo = ($ticketNumsArray.Count -gt 0) -or -not [string]::IsNullOrWhiteSpace($ticketContent)

            # Prefer Memberberry-Slim package (same as Memberberry-Slim.ahk) when available
            $memberberryMod = Join-Path $PSScriptRoot 'MemberberryIntegration.psm1'
            if (Test-Path $memberberryMod) { Import-Module $memberberryMod -Force -ErrorAction SilentlyContinue }
            if ($hasTicketInfo -and (Get-Command New-MemberberrySlimPackage -ErrorAction SilentlyContinue)) {
                $statusMsg = "Generating Memberberry-Slim package (ticket + exceptions + settings)..."
                if ($StatusLabel -and $StatusLabel.GetType().Name -eq "Label") { $StatusLabel.Text = $statusMsg }
                Write-Host $statusMsg -ForegroundColor Cyan
                $mbPath = ""
                if (Get-Command Get-AppSettings -ErrorAction SilentlyContinue) {
                    try { $s = Get-AppSettings; if ($s.MemberberryPath) { $mbPath = $s.MemberberryPath } } catch {}
                }
                # Company for ClientExceptions: ticket Company: field first, then Entra tenant name, then report.Company
                $companyForSlim = $null
                if (-not [string]::IsNullOrWhiteSpace($ticketContent) -and (Get-Command Get-CompanyFromTicket -ErrorAction SilentlyContinue)) {
                    try {
                        $extracted = Get-CompanyFromTicket -TicketContent $ticketContent
                        if ($extracted -and $extracted.Trim() -ne "") {
                            $companyForSlim = $extracted.Trim()
                            Write-Host "Using company from ticket for ClientExceptions: $companyForSlim" -ForegroundColor Green
                        }
                    } catch {}
                }
                if ([string]::IsNullOrWhiteSpace($companyForSlim)) {
                    $tenantName = $null
                    try {
                        $bi = Join-Path $PSScriptRoot 'BrowserIntegration.psm1'
                        if (Test-Path $bi) { Import-Module $bi -Force -ErrorAction SilentlyContinue }
                        $ti = $null; try { $ti = Get-TenantIdentity } catch {}
                        if ($ti) { if ($ti.TenantDisplayName) { $tenantName = $ti.TenantDisplayName } elseif ($ti.PrimaryDomain) { $tenantName = $ti.PrimaryDomain } }
                        if (-not $tenantName) { try { $org = Get-OrganizationConfig -ErrorAction Stop; if ($org.DisplayName) { $tenantName = $org.DisplayName } elseif ($org.Name) { $tenantName = $org.Name } } catch {} }
                    } catch {}
                    if ($tenantName -and -not [string]::IsNullOrWhiteSpace($tenantName)) {
                        $companyForSlim = $tenantName
                        Write-Host "Using Entra tenant name for ClientExceptions: $companyForSlim" -ForegroundColor Green
                    }
                }
                if ([string]::IsNullOrWhiteSpace($companyForSlim)) { $companyForSlim = $report.Company }
                if ([string]::IsNullOrWhiteSpace($companyForSlim) -or $companyForSlim -eq "Organization") { $companyForSlim = "Organization" }
                $slimPackage = New-MemberberrySlimPackage -TicketContent $ticketContent -TicketNumbers $ticketNumsArray -CompanyName $companyForSlim -OutputFolder $report.OutputFolder -MemberberryPath $mbPath
                if ($slimPackage -and (Test-Path $slimPackage.TicketPath)) {
                    $report.FilePaths.MemberberrySlimPackage = $slimPackage
                    Write-Host "Memberberry-Slim package created (Ticket, ClientExceptions, GlobalExceptions, Settings)" -ForegroundColor Green
                }
            }

            # Fallback to AI readme when slim package not used
            if (-not $report.FilePaths.MemberberrySlimPackage) {
                $statusMsg = "Generating AI readme instructions..."
                if ($StatusLabel -and $StatusLabel.GetType().Name -eq "Label") { $StatusLabel.Text = $statusMsg }
                Write-Host $statusMsg -ForegroundColor Cyan
                if ($ticketNumsArray.Count -gt 0) {
                    foreach ($ticketNum in $ticketNumsArray) {
                        try {
                            $ticketReport = $report.PSObject.Copy()
                            $ticketReport.TicketNumbers = @($ticketNum)
                            $ticketReport.LLMInstructions = New-LLMInvestigationInstructions -Report $ticketReport
                            $ticketLlmPath = Join-Path $report.OutputFolder "_AI_Readme_Ticket_$ticketNum.txt"
                            if ($ticketReport.LLMInstructions) {
                                $ticketReport.LLMInstructions | Out-File -FilePath $ticketLlmPath -Encoding utf8
                                $report.FilePaths["LLMInstructionsTxt_Ticket_$ticketNum"] = $ticketLlmPath
                                Write-Host "AI readme instructions saved for ticket #$ticketNum" -ForegroundColor Green
                            }
                        } catch { Write-Warning "Failed to generate AI readme for ticket #$ticketNum : $($_.Exception.Message)" }
                    }
                }
                $report.LLMInstructions = New-LLMInvestigationInstructions -Report $report
                $llmFileName = if ($ticketSuffix) { "_AI_Readme$ticketSuffix.txt" } else { "_AI_Readme.txt" }
                $llmPath = Join-Path $report.OutputFolder $llmFileName
                if ($report.LLMInstructions) { $report.LLMInstructions | Out-File -FilePath $llmPath -Encoding utf8 }
                $report.FilePaths.LLMInstructionsTxt = $llmPath
                Write-Host "AI readme instructions saved" -ForegroundColor Green
            }
        } catch {
            Write-Warning "Failed to generate instructions: $($_.Exception.Message)"
        }

        # Automatically create zip file (Memberberry-Slim files or _AI_Readme + CSVs/JSONs)
        try {
            $statusMsg = "Creating zip archive of security reports..."
            if ($StatusLabel -and $StatusLabel.GetType().Name -eq "Label") {
                $StatusLabel.Text = $statusMsg
            }
            Write-Host $statusMsg -ForegroundColor Cyan
            # Generate zip filename with ticket numbers
            $zipFileName = $null
            if ($ticketSuffix) {
                $timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
                $zipFileName = "SecurityInvestigation$ticketSuffix`_$timestamp.zip"
            }
            $zipPath = New-SecurityInvestigationZip -OutputFolder $report.OutputFolder -ZipFileName $zipFileName -MemberberrySlimPackage $report.FilePaths.MemberberrySlimPackage
            if ($zipPath) {
                $report.FilePaths.ZipFile = $zipPath
                if ($zipPath -like "*,*") {
                    # Multiple zip files created
                    $zipCount = ($zipPath -split ',').Count
                    Write-Host "Created $zipCount zip archive(s):" -ForegroundColor Green
                    foreach ($zip in ($zipPath -split ',')) {
                        Write-Host "  - $zip" -ForegroundColor Cyan
                    }
                } else {
                    Write-Host "Zip archive created: $zipPath" -ForegroundColor Green
                }
            }
        } catch {
            Write-Warning "Failed to create zip archive: $($_.Exception.Message)"
        }
        
        Write-Host "`nReport generation complete! All files saved to: $($report.OutputFolder)" -ForegroundColor Green
    }
    if (Get-Command Write-Log -ErrorAction SilentlyContinue) {
        Write-Log -Message "Report generation complete. OutputFolder=$($report.OutputFolder)" -Level Info -Component ExportUtils
    }
    return $report
}

function Get-ExchangeMessageTraceV2CommandInfo {
    # Resolve by name first, the same way every other EXO cmdlet is called, so we bind to the
    # live tmpEXO module. Each Connect-ExchangeOnline creates a new tmpEXO module, and both a
    # cached CommandInfo and Get-Module -All can hand back a disposed one, which then fails with
    # "You must call Connect-ExchangeOnline before calling any other cmdlet."
    $live = Microsoft.PowerShell.Core\Get-Command -Name Get-MessageTraceV2 -ErrorAction SilentlyContinue
    if ($live -and ($live.Source -like 'tmpEXO_*' -or $live.ModuleName -like 'tmpEXO_*')) {
        $global:EOA_MessageTraceV2Command = $live
        return $live
    }
    if ($global:EOA_MessageTraceV2Command) { return $global:EOA_MessageTraceV2Command }
    if (Get-Command Get-ExchangeMessageTraceV2Command -ErrorAction SilentlyContinue) {
        $cmd = Get-ExchangeMessageTraceV2Command
        if ($cmd) { return $cmd }
    }
    foreach ($mod in @(Get-Module -All -ErrorAction SilentlyContinue | Where-Object { $_.Name -like 'tmpEXO_*' })) {
        if ($mod.ExportedCommands -and $mod.ExportedCommands.ContainsKey('Get-MessageTraceV2')) {
            return $mod.ExportedCommands['Get-MessageTraceV2']
        }
    }
    return $null
}

function ConvertTo-EoaMessageTraceRow {
    param($Row)
    if (-not $Row) { return $null }
    $received = $Row.receivedDateTime
    if (-not $received) { $received = $Row.Received }
    $sender = $Row.senderAddress
    if (-not $sender) { $sender = $Row.SenderAddress }
    $recipient = $Row.recipientAddress
    if (-not $recipient) { $recipient = $Row.RecipientAddress }
    $messageId = $Row.messageId
    if (-not $messageId) { $messageId = $Row.MessageId }
    $traceId = $Row.id
    if (-not $traceId) { $traceId = $Row.MessageTraceId }
    [pscustomobject]@{
        Received          = $received
        SenderAddress     = $sender
        RecipientAddress  = $recipient
        Subject           = $(if ($Row.subject) { $Row.subject } else { $Row.Subject })
        Status            = $(if ($Row.status) { $Row.status } else { $Row.Status })
        ToIP              = $(if ($Row.toIP) { $Row.toIP } else { $Row.ToIP })
        FromIP            = $(if ($Row.fromIP) { $Row.fromIP } else { $Row.FromIP })
        Size              = $(if ($null -ne $Row.size) { $Row.size } else { $Row.Size })
        MessageId         = $messageId
        MessageTraceId    = $traceId
    }
}

function New-EoaMessageTraceSpillPath {
    $dir = Join-Path ([IO.Path]::GetTempPath()) 'EOA_MessageTraceSpill'
    if (-not (Test-Path -LiteralPath $dir)) {
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
    }
    return (Join-Path $dir ("MessageTrace_{0}.csv" -f [guid]::NewGuid().ToString('N')))
}

function Write-EoaMessageTraceSpillRows {
    # Append slim rows to a spill CSV so multi-week tenant pulls do not keep every EXO
    # object in memory (Linux lab boxes OOM/swap-thrash around a few hundred thousand rows).
    param(
        $Rows,
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][ref]$WroteHeader
    )
    $slim = New-Object System.Collections.Generic.List[object]
    foreach ($row in @($Rows)) {
        $mapped = ConvertTo-EoaMessageTraceRow $row
        if ($mapped) { [void]$slim.Add($mapped) }
    }
    if ($slim.Count -eq 0) { return 0 }
    if (-not $WroteHeader.Value -or -not (Test-Path -LiteralPath $Path)) {
        $slim | Export-Csv -LiteralPath $Path -NoTypeInformation -Encoding UTF8
        $WroteHeader.Value = $true
    } else {
        $slim | ConvertTo-Csv -NoTypeInformation | Select-Object -Skip 1 | Add-Content -LiteralPath $Path -Encoding UTF8
    }
    return $slim.Count
}

function New-EoaMessageTraceSpillResult {
    param(
        [Parameter(Mandatory = $true)][int]$Count,
        [Parameter(Mandatory = $true)][string]$SpillPath
    )
    return [pscustomobject]@{
        PSTypeName = 'EOA.MessageTraceSpill'
        Count      = $Count
        SpillPath  = $SpillPath
    }
}

function Test-EoaMessageTraceSpillResult {
    param($Value)
    if ($null -eq $Value) { return $false }
    $prop = $Value.PSObject.Properties['SpillPath']
    return ($null -ne $prop -and -not [string]::IsNullOrWhiteSpace([string]$prop.Value))
}

function Invoke-GraphMessageTraceQuery {
    param(
        [Parameter(Mandatory = $true)][datetime]$StartDate,
        [Parameter(Mandatory = $true)][datetime]$EndDate,
        [string]$SenderAddress,
        [string]$RecipientAddress,
        [string[]]$Status = @()
    )
    $startUtc = $StartDate.ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ss'Z'")
    $endUtc = $EndDate.ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ss'Z'")
    $filters = @(
        "receivedDateTime ge $startUtc",
        "receivedDateTime le $endUtc"
    )
    if ($SenderAddress) {
        $filters += "senderAddress eq '$($SenderAddress.Replace("'", "''"))'"
    }
    if ($RecipientAddress) {
        $filters += "recipientAddress eq '$($RecipientAddress.Replace("'", "''"))'"
    }
    $statusValues = @(Get-EoaNormalizedMessageTraceStatuses -Status $Status)
    if ($statusValues.Count -eq 1) {
        $filters += "status eq '$($statusValues[0].Replace("'", "''"))'"
    } elseif ($statusValues.Count -gt 1) {
        $ors = @($statusValues | ForEach-Object { "status eq '$($_.Replace("'", "''"))'" })
        $filters += '(' + ($ors -join ' or ') + ')'
    }
    $filter = $filters -join ' and '
    $uri = "https://graph.microsoft.com/v1.0/admin/exchange/tracing/messageTraces?`$top=1000&`$filter=$([uri]::EscapeDataString($filter))"
    $rows = [System.Collections.Generic.List[object]]::new()
    $next = $uri
    while ($next) {
        $resp = Invoke-MgGraphRequestCompat -Method GET -Uri $next
        foreach ($item in @($resp.value)) {
            $mapped = ConvertTo-EoaMessageTraceRow $item
            if ($mapped) { [void]$rows.Add($mapped) }
        }
        $next = $resp.'@odata.nextLink'
    }
    return $rows
}

function Get-EoaJwtPayload {
    param([string]$Token)
    if ([string]::IsNullOrWhiteSpace($Token)) { return $null }
    $parts = $Token.Split('.')
    if ($parts.Count -lt 2) { return $null }
    $p = $parts[1].Replace('-', '+').Replace('_', '/')
    switch ($p.Length % 4) {
        2 { $p += '==' }
        3 { $p += '=' }
    }
    try {
        return ([Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($p)) | ConvertFrom-Json)
    } catch {
        return $null
    }
}

function Invoke-EoaGraphJson {
    param(
        [string]$Method = 'GET',
        [Parameter(Mandatory = $true)][string]$Uri,
        $Body
    )
    $json = $null
    if ($null -ne $Body) {
        $json = if ($Body -is [string]) { $Body } else { ($Body | ConvertTo-Json -Depth 10 -Compress) }
    }
    if (Test-GraphRestBearerToken) {
        if ($json) { return Invoke-GraphRestRequest -Method $Method -Uri $Uri -Body $json }
        return Invoke-GraphRestRequest -Method $Method -Uri $Uri
    }
    $params = @{ Method = $Method; Uri = $Uri; ErrorAction = 'Stop' }
    if ($json) { $params.Body = $json }
    return Invoke-MgGraphRequest @params
}

function Enable-GraphMessageTraceAccess {
    param([string]$StatusFile = $null)
    $result = [pscustomobject]@{
        RetryReady = $false
        Granted    = $false
        TdpReady   = $false
        Detail     = $null
    }
    $roleId = '89b20d8a-76e2-4057-867b-9961f800b9a4'
    $roleName = 'ExchangeMessageTrace.Read.All'
    $graphAppId = '00000003-0000-0000-c000-000000000000'
    $tdpAppId = '8bd644d1-64a1-4d4b-ae52-2e0cbf64e373'

    $tenantId = Get-CurrentTenantId
    if (-not $tenantId) {
        $result.Detail = 'No tenant id (complete Graph Auth or WCM app-only first).'
        return $result
    }

    $graphAppMod = Join-Path $PSScriptRoot 'GraphAppCredential.psm1'
    if (Test-Path $graphAppMod) {
        Import-Module $graphAppMod -Force -ErrorAction SilentlyContinue
    }
    $cred = $null
    if (Get-Command Get-GraphAppCredentialFromWCM -ErrorAction SilentlyContinue) {
        $cred = Get-GraphAppCredentialFromWCM -TenantId $tenantId
    }
    if (-not $cred -or -not $cred.ClientId) {
        $result.Detail = 'No WCM Graph app credentials for this tenant. Use Update Graph App scopes, then Graph Auth.'
        return $result
    }

    $token = $null
    if (Get-Command Get-GraphAppTokenFromWCM -ErrorAction SilentlyContinue) {
        $token = Get-GraphAppTokenFromWCM -TenantId $tenantId
    }
    if (-not $token) {
        $result.Detail = 'Could not get a WCM app-only token to grant message-trace permission.'
        return $result
    }
    Set-GraphRestBearerToken -Token $token

    $payload = Get-EoaJwtPayload -Token $token
    $roles = @()
    if ($payload -and $payload.roles) { $roles = @($payload.roles) }
    $hasRole = $roles -contains $roleName
    $canWriteApps = ($roles -contains 'Application.ReadWrite.All')
    $canAssignRoles = ($roles -contains 'AppRoleAssignment.ReadWrite.All')

    Write-ExportStatusLine -StatusFile $StatusFile -Message "Graph messageTraces 403: ensuring $roleName and Transport Data Platform SP..."

    try {
        $tdp = Invoke-EoaGraphJson -Method GET -Uri "https://graph.microsoft.com/v1.0/servicePrincipals?`$filter=appId eq '$tdpAppId'"
        if (-not $tdp.value -or @($tdp.value).Count -eq 0) {
            try {
                $null = Invoke-EoaGraphJson -Method POST -Uri 'https://graph.microsoft.com/v1.0/servicePrincipals' -Body @{ appId = $tdpAppId }
                $result.TdpReady = $true
                Write-ExportStatusLine -StatusFile $StatusFile -Message 'Provisioned Transport Data Platform service principal (Graph message trace). Propagation can take a few hours.'
            } catch {
                $result.Detail = "Transport Data Platform SP create failed: $($_.Exception.Message)"
            }
        } else {
            $result.TdpReady = $true
        }
    } catch {
        $result.Detail = "Transport Data Platform SP lookup failed: $($_.Exception.Message)"
    }

    if (-not $hasRole) {
        if (-not $canWriteApps -or -not $canAssignRoles) {
            $result.Detail = "WCM token lacks Application.ReadWrite.All / AppRoleAssignment.ReadWrite.All, so $roleName cannot be granted automatically. Use Update Graph App scopes."
            return $result
        }
        try {
            $apps = Invoke-EoaGraphJson -Method GET -Uri "https://graph.microsoft.com/v1.0/applications?`$filter=appId eq '$($cred.ClientId)'"
            $app = @($apps.value) | Select-Object -First 1
            if (-not $app) { throw "WCM app $($cred.ClientId) was not found in this tenant." }

            $payloadAccess = @()
            $foundGraph = $false
            foreach ($r in @($app.requiredResourceAccess)) {
                $rid = [string]$r.resourceAppId
                if ($rid -eq $graphAppId) {
                    $foundGraph = $true
                    $access = @()
                    $have = $false
                    foreach ($a in @($r.resourceAccess)) {
                        $access += @{ id = [string]$a.id; type = [string]$a.type }
                        if ([string]$a.id -eq $roleId) { $have = $true }
                    }
                    if (-not $have) { $access += @{ id = $roleId; type = 'Role' } }
                    $payloadAccess += @{ resourceAppId = $graphAppId; resourceAccess = $access }
                } else {
                    $payloadAccess += @{
                        resourceAppId  = $rid
                        resourceAccess = @($r.resourceAccess | ForEach-Object { @{ id = [string]$_.id; type = [string]$_.type } })
                    }
                }
            }
            if (-not $foundGraph) {
                $payloadAccess += @{ resourceAppId = $graphAppId; resourceAccess = @(@{ id = $roleId; type = 'Role' }) }
            }
            $null = Invoke-EoaGraphJson -Method PATCH -Uri "https://graph.microsoft.com/v1.0/applications/$($app.id)" -Body @{
                requiredResourceAccess = @($payloadAccess)
            }

            $graphSp = @((Invoke-EoaGraphJson -Method GET -Uri "https://graph.microsoft.com/v1.0/servicePrincipals?`$filter=appId eq '$graphAppId'").value) | Select-Object -First 1
            $appSp = @((Invoke-EoaGraphJson -Method GET -Uri "https://graph.microsoft.com/v1.0/servicePrincipals?`$filter=appId eq '$($cred.ClientId)'").value) | Select-Object -First 1
            if (-not $graphSp -or -not $appSp) { throw 'Could not resolve Graph or River Run service principals for consent.' }

            $already = $false
            $asnUri = "https://graph.microsoft.com/v1.0/servicePrincipals/$($appSp.id)/appRoleAssignments?`$top=999"
            do {
                $page = Invoke-EoaGraphJson -Method GET -Uri $asnUri
                foreach ($a in @($page.value)) {
                    if ([string]$a.appRoleId -eq $roleId -and [string]$a.resourceId -eq [string]$graphSp.id) { $already = $true }
                }
                $asnUri = $page.'@odata.nextLink'
            } while ($asnUri -and -not $already)

            if (-not $already) {
                $null = Invoke-EoaGraphJson -Method POST -Uri "https://graph.microsoft.com/v1.0/servicePrincipals/$($appSp.id)/appRoleAssignments" -Body @{
                    principalId = $appSp.id
                    resourceId  = $graphSp.id
                    appRoleId   = $roleId
                }
            }
            $result.Granted = $true
            Write-ExportStatusLine -StatusFile $StatusFile -Message "Granted $roleName on the WCM Graph app. Requesting a new token..."
        } catch {
            $result.Detail = "Could not grant $roleName : $($_.Exception.Message)"
            return $result
        }
    }

    $fresh = Get-GraphAppTokenFromWCM -TenantId $tenantId
    if ($fresh) {
        Set-GraphRestBearerToken -Token $fresh
        $freshPayload = Get-EoaJwtPayload -Token $fresh
        $freshRoles = @()
        if ($freshPayload -and $freshPayload.roles) { $freshRoles = @($freshPayload.roles) }
        if ($freshRoles -contains $roleName) {
            $result.RetryReady = $true
            if (-not $result.Detail) { $result.Detail = "Token now includes $roleName." }
        } else {
            $result.RetryReady = $true
            if (-not $result.Detail) { $result.Detail = "New token requested; $roleName may still be propagating." }
        }
    } else {
        if (-not $result.Detail) { $result.Detail = 'Permission grant finished but a new WCM token could not be issued.' }
    }
    return $result
}

function Test-EoaGraphMessageTraceUnsupportedCloud {
    # Graph /admin/exchange/tracing is commercial-only; GCC returns 403 with this text.
    param([string]$ErrorText)
    return ($ErrorText -match 'not currently supported for Microsoft 365 GCC|not supported for Microsoft 365 GCC|GCC tenants')
}

function Test-GraphMessageTraceAvailable {
    param([string]$StatusFile = $null)
    if ($null -ne $global:EOA_GraphMessageTraceOk) {
        return [bool]$global:EOA_GraphMessageTraceOk
    }
    if (-not (Test-GraphSessionAvailable)) {
        $tid = Get-CurrentTenantId
        if ($tid -and (Get-Command Get-GraphAppTokenFromWCM -ErrorAction SilentlyContinue)) {
            try {
                $wcmToken = Get-GraphAppTokenFromWCM -TenantId $tid
                if ($wcmToken) { Set-GraphRestBearerToken -Token $wcmToken }
            } catch {}
        }
    }
    if (-not (Test-GraphSessionAvailable)) {
        $global:EOA_GraphMessageTraceOk = $false
        $global:EOA_GraphMessageTraceError = 'Graph is not connected (no WCM/app-only token and no interactive Graph session).'
        return $false
    }
    $tryQuery = {
        $end = (Get-Date).ToUniversalTime()
        $null = Invoke-GraphMessageTraceQuery -StartDate $end.AddMinutes(-30) -EndDate $end
    }
    try {
        & $tryQuery
        $global:EOA_GraphMessageTraceOk = $true
        $global:EOA_GraphMessageTraceError = $null
        return $true
    } catch {
        $err = [string]$_.Exception.Message
        $errBody = ''
        if ($_.ErrorDetails -and $_.ErrorDetails.Message) { $errBody = [string]$_.ErrorDetails.Message }
        if (Test-EoaGraphMessageTraceUnsupportedCloud -ErrorText "$err $errBody") {
            # Government clouds do not host this endpoint, so granting scopes or provisioning
            # the Transport Data Platform SP cannot ever make it answer. Do neither.
            $global:EOA_GraphMessageTraceOk = $false
            $global:EOA_GraphMessageTraceError = 'Graph message trace is not supported in Microsoft 365 Government (GCC/GCC High/DoD) tenants.'
            $msg = 'Graph messageTraces unavailable: not supported for Microsoft 365 Government (GCC) tenants. Skipping Transport Data Platform provisioning.'
            Write-Warning $msg
            Write-ExportStatusLine -StatusFile $StatusFile -Message $msg
            return $false
        }
        if ($err -match '401|403|Forbidden|Unauthorized|Authorization_RequestDenied') {
            $fix = Enable-GraphMessageTraceAccess -StatusFile $StatusFile
            if ($fix.RetryReady) {
                try {
                    & $tryQuery
                    $global:EOA_GraphMessageTraceOk = $true
                    $global:EOA_GraphMessageTraceError = $null
                    return $true
                } catch {
                    $err2 = [string]$_.Exception.Message
                    $global:EOA_GraphMessageTraceOk = $false
                    $global:EOA_GraphMessageTraceError = "$err2 (after grant: $($fix.Detail))"
                    return $false
                }
            }
            $global:EOA_GraphMessageTraceOk = $false
            $global:EOA_GraphMessageTraceError = "$err ($($fix.Detail))"
            return $false
        }
        $global:EOA_GraphMessageTraceOk = $false
        $global:EOA_GraphMessageTraceError = $err
        return $false
    }
}

function Get-GraphMessageTrace {
    param(
        [datetime]$StartDate,
        [datetime]$EndDate,
        [array]$SelectedUsers = @(),
        [string[]]$Status = @(),
        [string]$StatusFile = $null
    )
    $results = New-Object System.Collections.Generic.List[object]
    $traceCallCount = 0
    $script:EOA_GraphMessageTraceWindowErrors = 0
    $cursor = $StartDate
    $windowDays = 10
    $selectedUserList = @()
    foreach ($user in @($SelectedUsers)) {
        $upn = if ($user -is [string]) { $user } elseif ($user.UserPrincipalName) { $user.UserPrincipalName } else { $null }
        if ($upn) { $selectedUserList += $upn }
    }

    while ($cursor -lt $EndDate) {
        $winEnd = $cursor.AddDays($windowDays)
        if ($winEnd -gt $EndDate) { $winEnd = $EndDate }
        $dayLabel = '{0:yyyy-MM-dd} to {1:yyyy-MM-dd}' -f $cursor, $winEnd
        Write-ExportStatusLine -StatusFile $StatusFile -Message "Message trace (Graph): $dayLabel..."
        $calls = @()
        if ($selectedUserList.Count -gt 0) {
            foreach ($upn in $selectedUserList) {
                $calls += @{ Sender = $upn; Recipient = $null }
                $calls += @{ Sender = $null; Recipient = $upn }
            }
        } else {
            $calls += @{ Sender = $null; Recipient = $null }
        }
        foreach ($call in $calls) {
            try {
                if ($traceCallCount -gt 0 -and ($traceCallCount % 9) -eq 0) { Start-Sleep -Seconds 7 }
                $traceCallCount++
                foreach ($item in @(Invoke-GraphMessageTraceQuery -StartDate $cursor -EndDate $winEnd -SenderAddress $call.Sender -RecipientAddress $call.Recipient -Status $Status)) {
                    if ($item) { [void]$results.Add($item) }
                }
            } catch {
                $script:EOA_GraphMessageTraceWindowErrors++
                $traceErr = "Message trace (Graph) $dayLabel failed: $($_.Exception.Message)"
                Write-Warning $traceErr
                Write-ExportStatusLine -StatusFile $StatusFile -Message $traceErr
            }
        }
        $cursor = $winEnd
    }

    if ($selectedUserList.Count -gt 0) {
        $uniqueResults = @()
        $seenIds = @{}
        foreach ($item in $results) {
            if ($item.MessageId) { $uniqueKey = $item.MessageId }
            elseif ($item.MessageTraceId) { $uniqueKey = "$($item.SenderAddress)_$($item.RecipientAddress)_$($item.MessageTraceId)" }
            else { $uniqueKey = "$($item.SenderAddress)_$($item.RecipientAddress)_$($item.Subject)_$($item.Received)" }
            if ($uniqueKey -and -not $seenIds.ContainsKey($uniqueKey)) {
                $seenIds[$uniqueKey] = $true
                $uniqueResults += $item
            }
        }
        $uniqueResults = @(Select-EoaMessageTraceByStatus -Rows $uniqueResults -Status $Status)
        Write-ExportStatusLine -StatusFile $StatusFile -Message "Message trace collected: $($uniqueResults.Count) entries (Graph, filtered users)"
        return [System.Collections.ArrayList]$uniqueResults
    }

    $filtered = @(Select-EoaMessageTraceByStatus -Rows $results -Status $Status)
    Write-ExportStatusLine -StatusFile $StatusFile -Message "Message trace collected: $($filtered.Count) entries (Graph)"
    return [System.Collections.ArrayList]$filtered
}

$script:EOA_HistoricalJobPrefix = 'EOA-MT'

function ConvertTo-EoaMessageTraceRowFromHistorical {
    param($Row)
    if (-not $Row) { return $null }
    $n = @{}
    foreach ($p in $Row.PSObject.Properties) { $n[$p.Name.ToLowerInvariant()] = $p.Value }
    $get = {
        param([string[]]$Names)
        foreach ($name in $Names) {
            if ($n.ContainsKey($name) -and $null -ne $n[$name] -and $n[$name] -ne '') { return $n[$name] }
        }
        return $null
    }
    [pscustomobject]@{
        Received         = & $get @('origin_timestamp_utc', 'origin_timestamp', 'received', 'datetime', 'date_time')
        SenderAddress    = & $get @('sender_address', 'senderaddress', 'sender', 'from')
        RecipientAddress = & $get @('recipient_address', 'recipientaddress', 'recipient', 'to')
        Subject          = & $get @('message_subject', 'subject')
        Status           = & $get @('recipient_status', 'status', 'delivery_status')
        ToIP             = & $get @('to_ip', 'toip')
        FromIP           = & $get @('from_ip', 'fromip')
        Size             = & $get @('message_size', 'size')
        MessageId        = & $get @('message_id', 'messageid')
        MessageTraceId   = & $get @('network_message_id', 'messagetraceid', 'message_trace_id')
    }
}

function Get-HistoricalMessageTraceAddressFilters {
    param([array]$SelectedUsers = @())
    $recipients = [System.Collections.Generic.List[string]]::new()
    $senders = [System.Collections.Generic.List[string]]::new()
    foreach ($user in @($SelectedUsers)) {
        $upn = if ($user -is [string]) { $user } elseif ($user.UserPrincipalName) { $user.UserPrincipalName } else { $null }
        if ($upn) {
            [void]$recipients.Add($upn)
            [void]$senders.Add($upn)
        }
    }
    if ($recipients.Count -gt 0) {
        return [pscustomobject]@{ Recipients = @($recipients); Senders = @($senders) }
    }
    $domains = @()
    try {
        $domains = @(Get-AcceptedDomain -ErrorAction Stop | Where-Object { $_.DomainName } | ForEach-Object { [string]$_.DomainName })
    } catch { }
    foreach ($d in $domains) {
        if ($d -and $d -notmatch '\*') {
            [void]$recipients.Add("*@$d")
            [void]$senders.Add("*@$d")
        }
    }
    return [pscustomobject]@{ Recipients = @($recipients | Select-Object -First 100); Senders = @($senders | Select-Object -First 100) }
}

function Get-EoaHistoricalSearchPlan {
    # Exchange rejects a wildcard recipient combined with any other address, and
    # -SenderAddress does not support wildcards at all, so plan one job per wildcard
    # domain and drop wildcard senders instead of sending a request that always fails.
    param(
        [array]$Recipients = @(),
        [array]$Senders = @(),
        [int]$MaxWildcardJobs = 10
    )
    $recip = @($Recipients | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    $send  = @($Senders    | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })

    $wildcardRecipients = @($recip | Where-Object { $_ -match '\*' })
    $exactRecipients    = @($recip | Where-Object { $_ -notmatch '\*' })
    $exactSenders       = @($send  | Where-Object { $_ -notmatch '\*' })

    $runWildcards = @($wildcardRecipients | Select-Object -First $MaxWildcardJobs)

    return [pscustomobject]@{
        ExactRecipients   = $exactRecipients
        WildcardJobs      = $runWildcards
        SkippedWildcards  = @($wildcardRecipients | Select-Object -Skip $runWildcards.Count)
        ExactSenders      = $exactSenders
        DroppedWildcardSenders = @($send | Where-Object { $_ -match '\*' })
    }
}

function Get-EoaHistoricalSearchTitle {
    # Deterministic title so a re-run recognises its own pending job instead of queueing
    # a duplicate. Historical searches take hours, so duplicates starve the queue.
    param(
        [datetime]$StartDate,
        [datetime]$EndDate,
        [string]$Kind,
        [string]$Address
    )
    $slug = ([string]$Address) -replace '[^A-Za-z0-9]', '-'
    $slug = $slug.Trim('-')
    if ($slug.Length -gt 24) { $slug = $slug.Substring(0, 24) }
    return ('{0}_{1:yyyyMMdd}-{2:yyyyMMdd}_{3}_{4}' -f $script:EOA_HistoricalJobPrefix, $StartDate, $EndDate, $Kind, $slug)
}

function Get-EoaHistoricalSearchJobs {
    param([int]$MaxAgeDays = 14)
    if (-not (Get-Command Get-HistoricalSearch -ErrorAction SilentlyContinue)) { return @() }
    try { $all = @(Get-HistoricalSearch -ErrorAction Stop) } catch { return @() }
    $cutoff = (Get-Date).AddDays(-$MaxAgeDays)
    return @($all | Where-Object {
        ([string]$_.ReportTitle).StartsWith($script:EOA_HistoricalJobPrefix) -and
        ((-not $_.SubmitDate) -or ([datetime]$_.SubmitDate -ge $cutoff))
    })
}

function Import-HistoricalSearchFileUrl {
    param(
        [Parameter(Mandatory = $true)][string]$FileUrl,
        [string]$StatusFile = $null
    )
    $tmp = Join-Path $env:TEMP ("EOA_HistoricalMT_{0}.csv" -f [guid]::NewGuid().ToString('N'))
    try {
        Invoke-WebRequest -Uri $FileUrl -OutFile $tmp -UseBasicParsing -ErrorAction Stop
    } catch {
        Write-ExportStatusLine -StatusFile $StatusFile -Message "Historical report URL requires a signed-in browser download: $FileUrl"
        throw "Historical search finished but the CSV URL could not be downloaded from PowerShell ($($_.Exception.Message)). Open the FileUrl in a browser signed into the tenant, or download it from EAC."
    }
    $rows = Import-Csv -Path $tmp -ErrorAction Stop
    $mapped = [System.Collections.Generic.List[object]]::new()
    foreach ($row in @($rows)) {
        $item = ConvertTo-EoaMessageTraceRowFromHistorical $row
        if ($item -and ($item.SenderAddress -or $item.RecipientAddress -or $item.MessageId)) {
            [void]$mapped.Add($item)
        }
    }
    Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue
    return $mapped
}

function Submit-EoaHistoricalMessageTrace {
    # Fire-and-forget: historical searches run for hours on Microsoft's queue, so never wait.
    # Results are picked up by Receive-EoaHistoricalMessageTrace on a later run.
    param(
        [datetime]$StartDate,
        [datetime]$EndDate,
        [array]$SelectedUsers = @(),
        [string]$StatusFile = $null,
        [int]$MaxJobs = 8
    )
    if (-not (Get-Command Start-HistoricalSearch -ErrorAction SilentlyContinue)) {
        Write-ExportStatusLine -StatusFile $StatusFile -Message 'Historical message trace: Start-HistoricalSearch is not in this session, so the older span cannot be requested.'
        return [pscustomobject]@{ Submitted = 0; Skipped = 0; Failed = 0 }
    }
    $filters = Get-HistoricalMessageTraceAddressFilters -SelectedUsers $SelectedUsers
    if (-not $filters.Recipients -and -not $filters.Senders) {
        Write-ExportStatusLine -StatusFile $StatusFile -Message 'Historical message trace: no recipient, sender, or accepted domain to search, so nothing was requested.'
        return [pscustomobject]@{ Submitted = 0; Skipped = 0; Failed = 0 }
    }
    $plan = Get-EoaHistoricalSearchPlan -Recipients $filters.Recipients -Senders $filters.Senders

    $specs = [System.Collections.Generic.List[object]]::new()
    if ($plan.ExactRecipients.Count -gt 0) {
        [void]$specs.Add([pscustomobject]@{ Kind = 'rcpt'; Addresses = $plan.ExactRecipients; Key = "$($plan.ExactRecipients.Count)-$($plan.ExactRecipients[0])" })
    }
    foreach ($wc in @($plan.WildcardJobs)) {
        [void]$specs.Add([pscustomobject]@{ Kind = 'rcpt'; Addresses = @($wc); Key = $wc })
    }
    if ($plan.ExactSenders.Count -gt 0) {
        [void]$specs.Add([pscustomobject]@{ Kind = 'sndr'; Addresses = $plan.ExactSenders; Key = "$($plan.ExactSenders.Count)-$($plan.ExactSenders[0])" })
    }
    if ($plan.SkippedWildcards.Count -gt 0) {
        Write-ExportStatusLine -StatusFile $StatusFile -Message ("Historical message trace: skipped {0} accepted domain(s) over the per-run job limit: {1}" -f $plan.SkippedWildcards.Count, ($plan.SkippedWildcards -join ', '))
    }
    if ($plan.ExactSenders.Count -eq 0 -and $plan.DroppedWildcardSenders.Count -gt 0) {
        Write-ExportStatusLine -StatusFile $StatusFile -Message 'Historical message trace: no sender search (Start-HistoricalSearch -SenderAddress does not accept wildcards). Select specific users to capture outbound mail.'
    }

    $existing = @{}
    foreach ($job in (Get-EoaHistoricalSearchJobs)) {
        if ($job.Status -notmatch 'Failed|Error|Cancelled') { $existing[[string]$job.ReportTitle] = [string]$job.Status }
    }

    $submitted = 0; $skipped = 0; $failed = 0
    foreach ($spec in $specs) {
        if ($submitted -ge $MaxJobs) {
            Write-ExportStatusLine -StatusFile $StatusFile -Message "Historical message trace: reached the $MaxJobs job submit cap for this run; remaining spans will be requested next run."
            break
        }
        $title = Get-EoaHistoricalSearchTitle -StartDate $StartDate -EndDate $EndDate -Kind $spec.Kind -Address $spec.Key
        if ($existing.ContainsKey($title)) {
            $skipped++
            Write-ExportStatusLine -StatusFile $StatusFile -Message "Historical message trace: already queued ($($existing[$title])) for $($spec.Addresses -join ', ') - not resubmitting."
            continue
        }
        try {
            $p = @{ ReportTitle = $title; ReportType = 'MessageTrace'; StartDate = $StartDate; EndDate = $EndDate; ErrorAction = 'Stop' }
            if ($spec.Kind -eq 'rcpt') { $p['RecipientAddress'] = $spec.Addresses } else { $p['SenderAddress'] = $spec.Addresses }
            $job = Start-HistoricalSearch @p
            $submitted++
            Write-ExportStatusLine -StatusFile $StatusFile -Message ("Historical message trace requested: {0} ({1:yyyy-MM-dd} to {2:yyyy-MM-dd}) job {3}" -f ($spec.Addresses -join ', '), $StartDate, $EndDate, $job.JobId)
        } catch {
            $failed++
            $msg = "Historical message trace request failed for $($spec.Addresses -join ', '): $($_.Exception.Message)"
            Write-Warning $msg
            Write-ExportStatusLine -StatusFile $StatusFile -Message $msg
        }
    }
    if ($submitted -gt 0) {
        Write-ExportStatusLine -StatusFile $StatusFile -Message "Historical message trace: $submitted job(s) queued for the older span. These run on Microsoft's queue for hours - re-run Generate later (or use Collect historical trace) to pull the results in."
    }
    return [pscustomobject]@{ Submitted = $submitted; Skipped = $skipped; Failed = $failed }
}

function Receive-EoaHistoricalMessageTrace {
    # Downloads whatever previously queued historical searches have finished.
    param(
        [string]$StatusFile = $null,
        [int]$MaxJobs = 12
    )
    $rows = [System.Collections.Generic.List[object]]::new()
    $jobs = @(Get-EoaHistoricalSearchJobs)
    if ($jobs.Count -eq 0) { return $rows }

    $ready = @($jobs | Where-Object { ([string]$_.Status) -match 'Done|Completed' -and $_.FileUrl } | Sort-Object SubmitDate -Descending | Select-Object -First $MaxJobs)
    $pending = @($jobs | Where-Object { ([string]$_.Status) -match 'NotStarted|InProgress|Queued' })

    if ($ready.Count -eq 0) {
        if ($pending.Count -gt 0) {
            Write-ExportStatusLine -StatusFile $StatusFile -Message "Historical message trace: $($pending.Count) job(s) still running on Microsoft's queue - nothing to collect yet."
        }
        return $rows
    }

    foreach ($job in $ready) {
        try {
            $batch = @(Import-HistoricalSearchFileUrl -FileUrl ([string]$job.FileUrl) -StatusFile $StatusFile)
            foreach ($item in $batch) { if ($item) { [void]$rows.Add($item) } }
            Write-ExportStatusLine -StatusFile $StatusFile -Message ("Historical message trace collected: {0} row(s) from {1}" -f $batch.Count, $job.ReportTitle)
        } catch {
            $msg = "Historical message trace could not collect $($job.ReportTitle): $($_.Exception.Message)"
            Write-Warning $msg
            Write-ExportStatusLine -StatusFile $StatusFile -Message $msg
        }
    }
    if ($pending.Count -gt 0) {
        Write-ExportStatusLine -StatusFile $StatusFile -Message "Historical message trace: $($pending.Count) further job(s) still running - re-run later to add those days."
    }
    return $rows
}

function Export-EoaHistoricalMessageTraceCsv {
    # Manual collect: pulls whatever historical searches have finished and writes them to CSV
    # so the older span can be used without waiting for the next Generate.
    param(
        [string]$OutputFolder = $null,
        [string]$StatusFile = $null
    )
    if (-not (Get-Command Get-HistoricalSearch -ErrorAction SilentlyContinue)) {
        throw 'Get-HistoricalSearch is not in this Exchange session. Run Exchange Auth first.'
    }
    $jobs = @(Get-EoaHistoricalSearchJobs)
    $pending = @($jobs | Where-Object { ([string]$_.Status) -match 'NotStarted|InProgress|Queued' })
    $rows = @(Receive-EoaHistoricalMessageTrace -StatusFile $StatusFile)

    $path = $null
    if ($rows.Count -gt 0) {
        if ([string]::IsNullOrWhiteSpace($OutputFolder)) {
            $tenantName = 'Tenant'
            try {
                $org = Get-OrganizationConfig -ErrorAction Stop
                if ($org.DisplayName) { $tenantName = [string]$org.DisplayName } elseif ($org.Name) { $tenantName = [string]$org.Name }
            } catch { }
            $safeTenant = ($tenantName -replace '[\\/:*?"<>|]', '_')
            $docsRoot = if (Get-Command Get-EoaDocumentsFolder -ErrorAction SilentlyContinue) {
                Get-EoaDocumentsFolder
            } else {
                $d = [Environment]::GetFolderPath('MyDocuments')
                if ([string]::IsNullOrWhiteSpace($d)) {
                    $home = [string]$env:HOME
                    if ([string]::IsNullOrWhiteSpace($home)) { $home = '/var/lib/exchangeonlineanalyzer' }
                    $d = Join-Path $home 'Documents'
                }
                $d
            }
            $OutputFolder = Join-Path $docsRoot "ExchangeOnlineAnalyzer\SecurityInvestigation\$safeTenant\HistoricalMessageTrace"
        }
        if (-not (Test-Path $OutputFolder)) { $null = New-Item -ItemType Directory -Path $OutputFolder -Force }
        $path = Join-Path $OutputFolder ("HistoricalMessageTrace_{0}.csv" -f (Get-Date -Format 'yyyyMMdd_HHmmss'))
        $rows | Export-Csv -Path $path -NoTypeInformation -Encoding UTF8
        Write-ExportStatusLine -StatusFile $StatusFile -Message "Historical message trace exported: $($rows.Count) row(s) -> $path"
    }
    return [pscustomobject]@{
        RowCount    = $rows.Count
        PendingJobs = $pending.Count
        TotalJobs   = $jobs.Count
        CsvPath     = $path
    }
}

function Add-EoaHistoricalMessageTraceRows {
    # Merges any finished historical reports into this run, then queues the span the
    # synchronous API could not reach.
    param(
        [Parameter(Mandatory = $true)]$Results,
        [datetime]$RequestedStart,
        [datetime]$ReachableStart,
        [datetime]$EndDate,
        [array]$SelectedUsers = @(),
        [string]$StatusFile = $null,
        [int]$UnreachableDays = 0
    )
    if (-not (Get-Command Get-HistoricalSearch -ErrorAction SilentlyContinue)) { return }
    try {
        $collected = @(Receive-EoaHistoricalMessageTrace -StatusFile $StatusFile)
        foreach ($item in $collected) { if ($item) { [void]$Results.Add($item) } }
    } catch {
        $msg = "Historical message trace collection failed: $($_.Exception.Message)"
        Write-Warning $msg
        Write-ExportStatusLine -StatusFile $StatusFile -Message $msg
    }
    if ($UnreachableDays -gt 0 -and $RequestedStart -lt $ReachableStart) {
        try {
            $null = Submit-EoaHistoricalMessageTrace -StartDate $RequestedStart -EndDate $ReachableStart -SelectedUsers $SelectedUsers -StatusFile $StatusFile
        } catch {
            $msg = "Historical message trace request failed: $($_.Exception.Message)"
            Write-Warning $msg
            Write-ExportStatusLine -StatusFile $StatusFile -Message $msg
        }
    }
}

function Test-ExchangeMessageTraceV2Available {
    # Only trust a real tmpEXO export. A blind Get-MessageTraceV2 probe can bind to a
    # same-named local function and report success while returning nothing.
    return ($null -ne (Get-ExchangeMessageTraceV2CommandInfo))
}

function Test-ExchangeUserMailboxesPresent {
    # Tenants licensed for Office apps only (or with mail hosted off Exchange Online) have no
    # user mailboxes, so message trace has nothing to return. Distinguish that from a failure.
    if ($null -ne $global:EOA_ExchangeHasUserMailboxes) {
        return [bool]$global:EOA_ExchangeHasUserMailboxes
    }
    if (-not (Get-Command Get-Mailbox -ErrorAction SilentlyContinue)) {
        return $true
    }
    try {
        $probe = @(Get-Mailbox -RecipientTypeDetails UserMailbox -ResultSize 1 -ErrorAction Stop)
        $global:EOA_ExchangeHasUserMailboxes = ($probe.Count -gt 0)
    } catch {
        # Cannot tell (permissions, throttling) - assume mailboxes exist so collection still runs.
        $global:EOA_ExchangeHasUserMailboxes = $true
    }
    return [bool]$global:EOA_ExchangeHasUserMailboxes
}

function Test-EoaMessageTraceThrottled {
    param([string]$ErrorText)
    return ($ErrorText -match 'surpassed the permitted limit|please try again later|throttl|too many request|\b429\b')
}

function Test-EoaMessageTraceStaleSession {
    # Raised when the command handle belongs to a tmpEXO module whose connection is gone.
    param([string]$ErrorText)
    return ($ErrorText -match 'must call Connect-ExchangeOnline|GetCurrentConnectionContext|session is not valid|no longer valid')
}

function Invoke-EoaMessageTraceCall {
    # Get-MessageTraceV2 enforces a rolling query quota. Without backoff, one throttle
    # response cascades into every remaining day failing in seconds.
    param(
        [Parameter(Mandatory = $true)][scriptblock]$Call,
        [int]$MaxRetries = 4,
        [string]$StatusFile = $null,
        [string]$Label = ''
    )
    $attempt = 0
    while ($true) {
        try {
            return (& $Call)
        } catch {
            $errText = [string]$_.Exception.Message
            if ($attempt -ge $MaxRetries -or -not (Test-EoaMessageTraceThrottled -ErrorText $errText)) { throw }
            $attempt++
            $wait = [int][Math]::Min(240, 15 * [Math]::Pow(2, $attempt - 1))
            $suffix = if ($Label) { " ($Label)" } else { '' }
            $msg = "Message trace throttled$suffix - waiting ${wait}s, retry $attempt of $MaxRetries..."
            Write-Warning $msg
            Write-ExportStatusLine -StatusFile $StatusFile -Message $msg
            Start-Sleep -Seconds $wait
        }
    }
}

$script:EOA_LegacyMessageTraceLookbackDays = 10

function Invoke-EoaLegacyMessageTracePaged {
    # Legacy Get-MessageTrace returns a single page per call, so one call silently truncates any
    # day busier than PageSize. Page until the service hands back a short page.
    param(
        [Parameter(Mandatory = $true)][hashtable]$Filter,
        [string]$Label = '',
        [string]$StatusFile = $null,
        [int]$PageSize = 5000,
        [int]$MaxPages = 200
    )
    $rows = New-Object System.Collections.Generic.List[object]
    $page = 1
    while ($page -le $MaxPages) {
        $p = @{} + $Filter
        $p['Page'] = $page
        $p['PageSize'] = $PageSize
        $p['ErrorAction'] = 'Stop'
        $batch = @(Invoke-EoaMessageTraceCall -StatusFile $StatusFile -Label "$Label page $page" -Call { Get-MessageTrace @p })
        if ($batch.Count -gt 0) { [void]$rows.AddRange($batch) }
        if ($batch.Count -lt $PageSize) { break }
        $page++
    }
    return $rows
}

function Get-EoaMessageTraceV2DedupKey {
    param($Row)
    if (-not $Row) { return $null }
    $recip = [string]$Row.RecipientAddress
    if ($Row.PSObject.Properties['MessageTraceId'] -and $null -ne $Row.MessageTraceId -and [string]$Row.MessageTraceId -ne '') {
        return "tid:$($Row.MessageTraceId)|$recip"
    }
    $mid = $Row.MessageId
    if (-not $mid) { $mid = $Row.MessageID }
    if ($mid) { return "mid:$mid|$recip" }
    return "fb:$($Row.SenderAddress)|$recip|$($Row.Subject)|$($Row.Received)"
}

function Get-EoaMessageTraceV2CursorToken {
    param($Row)
    if (-not $Row) { return '' }
    $rec = $Row.Received
    if ($rec -is [datetime]) { $rec = $rec.ToUniversalTime().ToString('o') }
    return "$rec|$($Row.RecipientAddress)"
}

function Get-EoaMessageTraceV2SplitWindows {
    # Hour slices first, then 15-minute slices, matching UAL's "window still full, split smaller"
    # idea without bisecting into awkward midpoints.
    param(
        [Parameter(Mandatory = $true)][DateTime]$WinStart,
        [Parameter(Mandatory = $true)][DateTime]$WinEnd
    )
    $spanMinutes = ($WinEnd - $WinStart).TotalMinutes
    if ($spanMinutes -le 15) { return @() }
    $sliceMinutes = if ($spanMinutes -gt 60) { 60 } else { 15 }
    $windows = New-Object System.Collections.Generic.List[object]
    $cursor = $WinStart
    while ($cursor -lt $WinEnd) {
        $next = $cursor.AddMinutes($sliceMinutes)
        if ($next -gt $WinEnd) { $next = $WinEnd }
        [void]$windows.Add([pscustomobject]@{ Start = $cursor; End = $next })
        $cursor = $next
    }
    if ($windows.Count -le 1) { return @() }
    return $windows
}

$script:EOA_MessageTraceStatusValues = @('GettingStatus', 'Failed', 'Pending', 'Delivered', 'Expanded', 'Quarantined', 'FilteredAsSpam')

function Get-EoaNormalizedMessageTraceStatuses {
    param([string[]]$Status = @())
    $out = New-Object System.Collections.Generic.List[string]
    $seen = @{}
    foreach ($raw in @($Status)) {
        if ([string]::IsNullOrWhiteSpace([string]$raw)) { continue }
        foreach ($part in ([string]$raw -split '[,;]')) {
            $n = $part.Trim()
            if ([string]::IsNullOrWhiteSpace($n)) { continue }
            $match = $script:EOA_MessageTraceStatusValues | Where-Object { $_ -eq $n } | Select-Object -First 1
            if ($match -and -not $seen.ContainsKey($match)) {
                $seen[$match] = $true
                [void]$out.Add($match)
            }
        }
    }
    return @($out)
}

function Test-EoaMessageTraceStatusNeedsTenDayWindow {
    param([string[]]$Status = @())
    $norm = @(Get-EoaNormalizedMessageTraceStatuses -Status $Status)
    return ($norm -contains 'Quarantined' -or $norm -contains 'FilteredAsSpam')
}

function Get-EoaMessageTraceStatusFilterValue {
    param([string[]]$Status = @())
    $norm = @(Get-EoaNormalizedMessageTraceStatuses -Status $Status)
    if ($norm.Count -eq 0) { return $null }
    return ($norm -join ',')
}

function Select-EoaMessageTraceByStatus {
    param(
        $Rows,
        [string[]]$Status = @()
    )
    $norm = @(Get-EoaNormalizedMessageTraceStatuses -Status $Status)
    if ($norm.Count -eq 0) { return @($Rows) }
    $wanted = @{}
    foreach ($s in $norm) { $wanted[$s.ToLowerInvariant()] = $true }
    $kept = New-Object System.Collections.ArrayList
    foreach ($row in @($Rows)) {
        if (-not $row) { continue }
        $st = [string]$row.Status
        if ($st -and $wanted.ContainsKey($st.ToLowerInvariant())) { [void]$kept.Add($row) }
    }
    return @($kept)
}

function Invoke-EoaMessageTraceV2Paged {
    # Get-MessageTraceV2 has no Page/PageSize. Default ResultSize is 1000, max 5000. Results are
    # Received descending, then RecipientAddress ascending. Next round must move EndDate to the
    # last row's Received AND StartingRecipientAddress to its RecipientAddress. Do not filter
    # remaining rows with RecipientAddress -gt last; that drops the rest of a mail-bomb recipient.
    param(
        [Parameter(Mandatory = $true)]$V2Command,
        [Parameter(Mandatory = $true)][DateTime]$WinStart,
        [Parameter(Mandatory = $true)][DateTime]$WinEnd,
        [string]$SenderAddress = $null,
        [string]$RecipientAddress = $null,
        [string]$Subject = $null,
        [string[]]$Status = @(),
        [string]$Label = '',
        [string]$StatusFile = $null,
        [int]$MaxRounds = 200,
        [int]$Depth = 0
    )
    $resultSize = 5000
    $maxDepth = 6
    $rows = New-Object System.Collections.ArrayList
    $seen = @{}
    $currentEnd = $WinEnd
    $startRecipient = $null
    $round = 0
    $incomplete = $false
    $incompleteReason = ''
    $lastPageFull = $false
    $prevCursor = ''
    if ($null -eq $script:EOA_MessageTraceCallCount) { $script:EOA_MessageTraceCallCount = 0 }

    while ($round -lt $MaxRounds) {
        $round++
        if ($script:EOA_MessageTraceCallCount -gt 0 -and ($script:EOA_MessageTraceCallCount % 9) -eq 0) {
            Start-Sleep -Seconds 7
        }
        $script:EOA_MessageTraceCallCount++

        $params = @{
            StartDate   = $WinStart
            EndDate     = $currentEnd
            ResultSize  = $resultSize
            ErrorAction = 'Stop'
        }
        if ($startRecipient) { $params.StartingRecipientAddress = $startRecipient }
        if ($SenderAddress) { $params.SenderAddress = $SenderAddress }
        if ($RecipientAddress) { $params.RecipientAddress = $RecipientAddress }
        if ($Subject) { $params.Subject = $Subject }
        $statusFilter = Get-EoaMessageTraceStatusFilterValue -Status $Status
        if ($statusFilter) { $params.Status = $statusFilter }

        $raw = Invoke-EoaMessageTraceCall -StatusFile $StatusFile -Label "$Label round $round" -Call { & $V2Command @params }
        $chunk = New-Object System.Collections.ArrayList
        foreach ($item in @($raw)) {
            if ($null -eq $item) { continue }
            # A short Object[] page can arrive as one pipeline object; flatten one level.
            if ($item -is [System.Array] -and $item -isnot [string]) {
                foreach ($inner in $item) { if ($null -ne $inner) { [void]$chunk.Add($inner) } }
            } else {
                [void]$chunk.Add($item)
            }
        }
        foreach ($item in $chunk) {
            $key = Get-EoaMessageTraceV2DedupKey -Row $item
            if ($key -and $seen.ContainsKey($key)) { continue }
            if ($key) { $seen[$key] = $true }
            [void]$rows.Add($item)
        }

        $stat = "Message trace: $Label round $round, $($rows.Count) rows..."
        Write-ExportStatusLine -StatusFile $StatusFile -Message $stat
        if ($round -eq 1 -or ($round % 5) -eq 0) {
            Write-Host $stat -ForegroundColor Gray
        }

        if ($chunk.Count -lt $resultSize) {
            $lastPageFull = $false
            break
        }

        $lastPageFull = $true
        $last = $chunk[-1]
        $uniformOverflow = ($chunk[0].Received -eq $last.Received -and [string]$chunk[0].RecipientAddress -eq [string]$last.RecipientAddress)
        $newCursor = Get-EoaMessageTraceV2CursorToken -Row $last
        $cursorStalled = ($prevCursor -and $newCursor -eq $prevCursor) -or $uniformOverflow
        if ($cursorStalled) {
            $splitWindows = @()
            if ($Depth -lt $maxDepth) {
                $splitWindows = @(Get-EoaMessageTraceV2SplitWindows -WinStart $WinStart -WinEnd $WinEnd)
            }
            if ($splitWindows.Count -gt 0) {
                $warn = "Message trace cursor stalled for $Label (same Received and RecipientAddress); splitting window..."
                Write-Warning $warn
                Write-ExportStatusLine -StatusFile $StatusFile -Message $warn
                $merged = New-Object System.Collections.ArrayList
                $mergedSeen = @{}
                $childRounds = 0
                foreach ($w in $splitWindows) {
                    $child = Invoke-EoaMessageTraceV2Paged -V2Command $V2Command -WinStart $w.Start -WinEnd $w.End `
                        -SenderAddress $SenderAddress -RecipientAddress $RecipientAddress -Subject $Subject -Status $Status `
                        -Label $Label -StatusFile $StatusFile -MaxRounds $MaxRounds -Depth ($Depth + 1)
                    $childRounds += [int]$child.RoundCount
                    foreach ($item in @($child.Rows)) {
                        if (-not $item) { continue }
                        $key = Get-EoaMessageTraceV2DedupKey -Row $item
                        if ($key -and $mergedSeen.ContainsKey($key)) { continue }
                        if ($key) { $mergedSeen[$key] = $true }
                        [void]$merged.Add($item)
                    }
                    if ($child.Incomplete) {
                        $incomplete = $true
                        $incompleteReason = $child.IncompleteReason
                    }
                }
                return [pscustomobject]@{
                    Rows              = $merged
                    Incomplete        = $incomplete
                    IncompleteReason  = $incompleteReason
                    RoundCount        = ($round + $childRounds)
                    LastPageFull      = $false
                }
            }
            $incomplete = $true
            $incompleteReason = "cursor stalled (same Received and RecipientAddress) for $Label"
            Write-Warning "INCOMPLETE message trace window ${Label}: $incompleteReason."
            Write-ExportStatusLine -StatusFile $StatusFile -Message "INCOMPLETE message trace window ${Label}: $incompleteReason."
            break
        }

        $startRecipient = [string]$last.RecipientAddress
        $currentEnd = $last.Received
        $prevCursor = $newCursor
        if (-not $startRecipient) {
            $incomplete = $true
            $incompleteReason = "paging stopped on a full page with no RecipientAddress cursor for $Label"
            Write-Warning "INCOMPLETE message trace window ${Label}: $incompleteReason."
            Write-ExportStatusLine -StatusFile $StatusFile -Message "INCOMPLETE message trace window ${Label}: $incompleteReason."
            break
        }
    }

    if ($round -ge $MaxRounds -and $lastPageFull) {
        $incomplete = $true
        $incompleteReason = "round cap $MaxRounds reached for $Label"
        Write-Warning "INCOMPLETE message trace window ${Label}: $incompleteReason."
        Write-ExportStatusLine -StatusFile $StatusFile -Message "INCOMPLETE message trace window ${Label}: $incompleteReason."
    }

    return [pscustomobject]@{
        Rows             = $rows
        Incomplete       = $incomplete
        IncompleteReason = $incompleteReason
        RoundCount       = $round
        LastPageFull     = $lastPageFull
    }
}

function Write-EoaMessageTraceCoverage {
    param(
        [int]$EntryCount,
        [int]$DaysRequested,
        [System.Collections.Generic.List[string]]$MissingDays,
        [System.Collections.Generic.List[string]]$TruncatedDays,
        [string]$StopReason = '',
        [string]$StatusFile = $null,
        [int]$UnreachableDays = 0,
        [string]$UnreachableReason = ''
    )
    # Days trimmed by API retention are counted separately: reporting "10 of 10 days" after a
    # 90-day request reads as success while hiding 80 days the caller asked for. Truncated days
    # returned a newest-slice (or stalled cursor) and must not be reported as complete coverage.
    $unreachable = if ($UnreachableDays -gt 0) { " $UnreachableDays earlier day(s) requested but unavailable$(if ($UnreachableReason) { " ($UnreachableReason)" })." } else { '' }
    $hasMissing = $MissingDays -and $MissingDays.Count -gt 0
    $hasTrunc = $TruncatedDays -and $TruncatedDays.Count -gt 0
    if (-not $hasMissing -and -not $hasTrunc) {
        $msg = "Message trace collected: $EntryCount entries ($DaysRequested of $DaysRequested days).$unreachable"
        if ($UnreachableDays -gt 0) { Write-Warning $msg }
        Write-ExportStatusLine -StatusFile $StatusFile -Message $msg
        return
    }
    $problemCount = 0
    if ($hasMissing) { $problemCount += $MissingDays.Count }
    if ($hasTrunc) { $problemCount += $TruncatedDays.Count }
    $covered = [Math]::Max(0, $DaysRequested - $problemCount)
    $parts = New-Object System.Collections.Generic.List[string]
    if ($hasTrunc) {
        $tsorted = @($TruncatedDays | Sort-Object)
        $trange = if ($tsorted.Count -eq 1) { $tsorted[0] } else { "$($tsorted[0]) to $($tsorted[-1])" }
        [void]$parts.Add("Truncated $($tsorted.Count) day(s) (partial newest-slice or paging stopped early): $trange.")
    }
    if ($hasMissing) {
        $sorted = @($MissingDays | Sort-Object)
        $range = if ($sorted.Count -eq 1) { $sorted[0] } else { "$($sorted[0]) to $($sorted[-1])" }
        [void]$parts.Add("No data for $($sorted.Count) day(s): $range.")
    }
    $reason = if ($StopReason) { " $StopReason" } else { '' }
    $warn = "INCOMPLETE message trace: $EntryCount entries covering $covered of $DaysRequested days. $($parts -join ' ')$reason$unreachable"
    Write-Warning $warn
    Write-ExportStatusLine -StatusFile $StatusFile -Message $warn
}

function Get-ExchangeMessageTrace {
    param(
        [int]$DaysBack = 10,
        [Parameter(Mandatory=$false)]
        [DateTime]$StartDate = [DateTime]::MinValue,
        [Parameter(Mandatory=$false)]
        [DateTime]$EndDate = [DateTime]::MinValue,
        [Parameter(Mandatory=$false)]
        [array]$SelectedUsers = @(),
        [Parameter(Mandatory=$false)]
        [string[]]$Status = @(),
        [Parameter(Mandatory=$false)]
        [string]$StatusFile = $null,
        [Parameter(Mandatory=$false)]
        [switch]$NoGraph
    )

    try {
        $useDateRange = $StartDate -and $EndDate -and $StartDate -ne [DateTime]::MinValue -and $EndDate -ne [DateTime]::MinValue -and $EndDate -ge $StartDate
        if ($useDateRange) {
            $start = $StartDate.ToUniversalTime()
            $end = $EndDate.ToUniversalTime()
            $fmt = "yyyy-MM-dd"
            Write-Host ("Collecting message trace data ({0} to {1})..." -f $StartDate.ToString($fmt), $EndDate.ToString($fmt)) -ForegroundColor Yellow
        } else {
            $end = (Get-Date).ToUniversalTime()
            $start = $end.AddDays(-$DaysBack).Date
            Write-Host "Collecting message trace data (last $DaysBack days, through run time)..." -ForegroundColor Yellow
        }

        $statusValues = @(Get-EoaNormalizedMessageTraceStatuses -Status $Status)
        $statusFilter = Get-EoaMessageTraceStatusFilterValue -Status $statusValues
        if ($statusFilter) {
            $filterMsg = "Message trace status filter: $statusFilter"
            Write-Host $filterMsg -ForegroundColor Cyan
            Write-ExportStatusLine -StatusFile $StatusFile -Message $filterMsg
        }
        if (Test-EoaMessageTraceStatusNeedsTenDayWindow -Status $statusValues) {
            $tenDayStart = (Get-Date).ToUniversalTime().AddDays(-10)
            if ($start -lt $tenDayStart) {
                $clampMsg = ("Message trace: clamping start {0:yyyy-MM-dd} -> {1:yyyy-MM-dd} (Quarantined/FilteredAsSpam only work for searches shorter than 10 days)." -f $start, $tenDayStart)
                Write-Host $clampMsg -ForegroundColor Yellow
                Write-ExportStatusLine -StatusFile $StatusFile -Message $clampMsg
                $start = $tenDayStart
            }
        }

        if (-not (Test-ExchangeUserMailboxesPresent)) {
            $skipMsg = 'Message trace skipped: this tenant has no Exchange Online user mailboxes, so no mail flows through Exchange Online to trace. Mail is hosted elsewhere - investigate it in that mail platform.'
            Write-Warning $skipMsg
            Write-ExportStatusLine -StatusFile $StatusFile -Message $skipMsg
            return [System.Collections.ArrayList]@()
        }

        # V2: up to 90 days lookback, max ~10 days per query (we chunk by day).
        # Legacy Get-MessageTrace is retired in commercial clouds but still served in government
        # clouds, where neither V2 nor the Graph endpoint is exposed - see the fallback order below.
        $v2Cmd = Get-ExchangeMessageTraceV2CommandInfo
        $hasV2 = $null -ne $v2Cmd -or (Test-ExchangeMessageTraceV2Available)
        $useGraph = $false
        $canUseLegacy = $false
        if (-not $hasV2) {
            if ((-not $NoGraph) -and (Test-GraphMessageTraceAvailable -StatusFile $StatusFile)) {
                $useGraph = $true
            } elseif (Get-Command Get-MessageTrace -ErrorAction SilentlyContinue) {
                # Government clouds expose neither the V2 cmdlets nor the Graph endpoint but still
                # serve legacy Get-MessageTrace. Its 10-day lookback is clamped below, which returns
                # the days it can reach instead of nothing.
                $canUseLegacy = $true
            } else {
                $graphErr = if ($NoGraph) { 'Exchange only' } elseif ($global:EOA_GraphMessageTraceError) { $global:EOA_GraphMessageTraceError } else { 'not attempted' }
                $skipMsg = "Message trace skipped: neither Get-MessageTraceV2 nor legacy Get-MessageTrace is exported in this Exchange session. Graph messageTraces failed ($graphErr). Re-run Exchange Auth; if the cmdlets are still missing, this tenant does not expose a message trace API."
                Write-Warning $skipMsg
                Write-ExportStatusLine -StatusFile $StatusFile -Message $skipMsg
                return [System.Collections.ArrayList]@()
            }
        }
        if ($useGraph) {
            $clampEarliest = (Get-Date).ToUniversalTime().AddDays(-90)
            if ($end -lt $clampEarliest) {
                $skipMsg = ("Message trace skipped: requested range ends {0:yyyy-MM-dd} outside Graph 90-day lookback (earliest {1:yyyy-MM-dd})." -f $end, $clampEarliest)
                Write-Warning $skipMsg
                Write-ExportStatusLine -StatusFile $StatusFile -Message $skipMsg
                return [System.Collections.ArrayList]@()
            }
            if ($start -lt $clampEarliest) {
                $clampMsg = ("Message trace: clamping start {0:yyyy-MM-dd} -> {1:yyyy-MM-dd} (Graph ~90-day retention)." -f $start, $clampEarliest)
                Write-Host $clampMsg -ForegroundColor Yellow
                Write-ExportStatusLine -StatusFile $StatusFile -Message $clampMsg
                $start = $clampEarliest
            }
            $apiMsg = 'Message trace API: Graph /admin/exchange/tracing/messageTraces (max lookback ~90 days; 10-day windows).'
            Write-Host $apiMsg -ForegroundColor Cyan
            Write-ExportStatusLine -StatusFile $StatusFile -Message $apiMsg
            $graphRows = Get-GraphMessageTrace -StartDate $start -EndDate $end -SelectedUsers $SelectedUsers -Status $statusValues -StatusFile $StatusFile
            if (@($graphRows).Count -gt 0) { return $graphRows }
            # A clean empty result means the tenant really had no matching mail. Only distrust it
            # when some windows errored, since a half-provisioned Transport Data Platform answers
            # HTTP 200 with an empty set on the nodes that are not ready yet.
            if ($script:EOA_GraphMessageTraceWindowErrors -gt 0) {
                $warnMsg = "Message trace: Graph returned 0 entries but $($script:EOA_GraphMessageTraceWindowErrors) window(s) errored, so this is NOT a reliable empty result (Transport Data Platform may still be provisioning). Re-run Graph Auth and try again."
                Write-Warning $warnMsg
                Write-ExportStatusLine -StatusFile $StatusFile -Message $warnMsg
            }
            return [System.Collections.ArrayList]@()
        }
        if (-not $v2Cmd) { $v2Cmd = Get-Command -Name Get-MessageTraceV2 -ErrorAction SilentlyContinue }
        if ($canUseLegacy) {
            $maxLookbackDays = $script:EOA_LegacyMessageTraceLookbackDays
            $apiLabel = 'Get-MessageTrace (legacy)'
        } else {
            $maxLookbackDays = 90
            $apiLabel = 'Get-MessageTraceV2'
        }
        $apiMsg = "Message trace API: $apiLabel (max lookback ~$maxLookbackDays days; chunked queries)."
        Write-Host $apiMsg -ForegroundColor Cyan
        Write-ExportStatusLine -StatusFile $StatusFile -Message $apiMsg

        $earliestAllowed = (Get-Date).ToUniversalTime().AddDays(-$maxLookbackDays)
        if ($end -lt $earliestAllowed) {
            $skipMsg = ("Message trace skipped: requested range ends {0:yyyy-MM-dd} outside {1} lookback (earliest {2:yyyy-MM-dd})." -f $end, $apiLabel, $earliestAllowed)
            Write-Warning $skipMsg
            Write-ExportStatusLine -StatusFile $StatusFile -Message $skipMsg
            return [System.Collections.ArrayList]@()
        }
        $unreachableDays = 0
        $unreachableReason = ''
        $requestedStart = $start
        if ($start -lt $earliestAllowed) {
            $unreachableDays = [int][Math]::Floor(($earliestAllowed - $start).TotalDays)
            $unreachableReason = "$apiLabel reaches back only $maxLookbackDays days in this tenant"
            $clampMsg = ("Message trace: clamping start {0:yyyy-MM-dd} -> {1:yyyy-MM-dd} ({2} ~{3}-day retention)." -f $start, $earliestAllowed, $apiLabel, $maxLookbackDays)
            Write-Host $clampMsg -ForegroundColor Yellow
            Write-ExportStatusLine -StatusFile $StatusFile -Message $clampMsg
            $start = $earliestAllowed
        }

        $results = New-Object System.Collections.Generic.List[object]
        $traceCallCount = 0
        $script:EOA_MessageTraceCallCount = 0

        if ($SelectedUsers -and $SelectedUsers.Count -gt 0) {
            $selectedUserList = @()
            foreach ($user in $SelectedUsers) {
                $upn = if ($user -is [string]) { $user } elseif ($user.UserPrincipalName) { $user.UserPrincipalName } else { continue }
                $selectedUserList += $upn
            }

            $daysToIterate = if ($useDateRange) { [Math]::Max(1, [int][Math]::Ceiling(($end - $start).TotalDays)) } else { $DaysBack }
            $failedCalls = 0
            $incompletePaging = $false
            foreach ($upn in $selectedUserList) {
                for ($d = 0; $d -lt $daysToIterate; $d++) {
                    $winStart = $start.AddDays($d)
                    $winEnd   = if ($d -eq $daysToIterate - 1) { $end } else { $winStart.AddDays(1) }
                    $dayLabel = $winStart.ToString('yyyy-MM-dd')

                    if ($hasV2) {
                        try {
                            $page = Invoke-EoaMessageTraceV2Paged -V2Command $v2Cmd -WinStart $winStart -WinEnd $winEnd -SenderAddress $upn -Status $statusValues -Label "sender $upn $dayLabel" -StatusFile $StatusFile
                            if ($page.Rows) { foreach ($item in @($page.Rows)) { if ($item) { [void]$results.Add($item) } } }
                            if ($page.Incomplete) { $incompletePaging = $true }
                        } catch {
                            $failedCalls++
                            $traceErr = "Failed message trace sender ${upn} (${dayLabel}): $($_.Exception.Message)"
                            Write-Warning $traceErr
                            Write-ExportStatusLine -StatusFile $StatusFile -Message $traceErr
                        }
                        try {
                            $page = Invoke-EoaMessageTraceV2Paged -V2Command $v2Cmd -WinStart $winStart -WinEnd $winEnd -RecipientAddress $upn -Status $statusValues -Label "recipient $upn $dayLabel" -StatusFile $StatusFile
                            if ($page.Rows) { foreach ($item in @($page.Rows)) { if ($item) { [void]$results.Add($item) } } }
                            if ($page.Incomplete) { $incompletePaging = $true }
                        } catch {
                            $failedCalls++
                            $traceErr = "Failed message trace recipient ${upn} (${dayLabel}): $($_.Exception.Message)"
                            Write-Warning $traceErr
                            Write-ExportStatusLine -StatusFile $StatusFile -Message $traceErr
                        }
                    } else {
                        try {
                            if ($traceCallCount -gt 0 -and ($traceCallCount % 9) -eq 0) { Start-Sleep -Seconds 7 }; $traceCallCount++
                            $batch = Invoke-EoaLegacyMessageTracePaged -StatusFile $StatusFile -Label "sender $upn $dayLabel" -Filter (@{ StartDate = $winStart; EndDate = $winEnd; SenderAddress = $upn } + $(if ($statusFilter) { @{ Status = $statusFilter } } else { @{} }))
                            if ($batch) { foreach ($item in @($batch)) { if ($item) { [void]$results.Add($item) } } }
                        } catch {
                            $failedCalls++
                            $traceErr = "Failed message trace sender ${upn} (${dayLabel}): $($_.Exception.Message)"
                            Write-Warning $traceErr
                            Write-ExportStatusLine -StatusFile $StatusFile -Message $traceErr
                        }
                        try {
                            if ($traceCallCount -gt 0 -and ($traceCallCount % 9) -eq 0) { Start-Sleep -Seconds 7 }; $traceCallCount++
                            $batch = Invoke-EoaLegacyMessageTracePaged -StatusFile $StatusFile -Label "recipient $upn $dayLabel" -Filter (@{ StartDate = $winStart; EndDate = $winEnd; RecipientAddress = $upn } + $(if ($statusFilter) { @{ Status = $statusFilter } } else { @{} }))
                            if ($batch) { foreach ($item in @($batch)) { if ($item) { [void]$results.Add($item) } } }
                        } catch {
                            $failedCalls++
                            $traceErr = "Failed message trace recipient ${upn} (${dayLabel}): $($_.Exception.Message)"
                            Write-Warning $traceErr
                            Write-ExportStatusLine -StatusFile $StatusFile -Message $traceErr
                        }
                    }
                }
            }

            if ($statusValues.Count -eq 0) {
                Add-EoaHistoricalMessageTraceRows -Results $results -RequestedStart $requestedStart -ReachableStart $start -EndDate $end -SelectedUsers $SelectedUsers -StatusFile $StatusFile -UnreachableDays $unreachableDays
            } else {
                Write-ExportStatusLine -StatusFile $StatusFile -Message 'Message trace: skipping historical search because a Status filter is set (historical reports are unfiltered).'
            }

            $uniqueResults = @()
            $seenIds = @{}
            foreach ($item in $results) {
                if ($item.MessageId) { $uniqueKey = $item.MessageId }
                elseif ($item.MessageID) { $uniqueKey = $item.MessageID }
                else { $uniqueKey = "$($item.SenderAddress)_$($item.RecipientAddress)_$($item.Subject)_$($item.MessageTraceId)" }
                if ($uniqueKey -and -not $seenIds.ContainsKey($uniqueKey)) {
                    $seenIds[$uniqueKey] = $true
                    $uniqueResults += $item
                }
            }
            $unreachableNote = if ($unreachableDays -gt 0) { " $unreachableDays earlier day(s) requested but unavailable ($unreachableReason)." } else { '' }
            if ($failedCalls -gt 0 -or $incompletePaging) {
                $detail = if ($failedCalls -gt 0 -and $incompletePaging) {
                    "$failedCalls failed quer(ies) after retries; one or more days truncated by V2 paging"
                } elseif ($incompletePaging) {
                    "one or more days truncated by V2 paging (partial newest-slice, cursor stall, or round cap)"
                } else {
                    "$failedCalls failed quer(ies) after retries. Coverage has gaps - re-run later or use a shorter timeframe"
                }
                $warn = "INCOMPLETE message trace: $($uniqueResults.Count) entries (filtered users) with $detail.$unreachableNote"
                Write-Warning $warn
                Write-ExportStatusLine -StatusFile $StatusFile -Message $warn
            } else {
                $msg = "Message trace collected: $($uniqueResults.Count) entries (filtered users).$unreachableNote"
                if ($unreachableDays -gt 0) { Write-Warning $msg }
                Write-ExportStatusLine -StatusFile $StatusFile -Message $msg
            }
            return [System.Collections.ArrayList]$uniqueResults
        } else {
            $daysToIterateAll = if ($useDateRange) { [Math]::Max(1, [int][Math]::Ceiling(($end - $start).TotalDays)) } else { $DaysBack }
            $missingDays = [System.Collections.Generic.List[string]]::new()
            $truncatedDays = [System.Collections.Generic.List[string]]::new()
            $stopReason = ''
            $staleRetryUsed = $false
            # Tenant-wide pulls can exceed hundreds of thousands of rows. Spill each day to
            # CSV instead of retaining every EXO object until the end of the window.
            $spillPath = New-EoaMessageTraceSpillPath
            $spillHeaderWritten = $false
            $spillCount = 0
            $spillMsg = "Message trace: streaming rows to spill file (keeps memory flat on long pulls): $spillPath"
            Write-Host $spillMsg -ForegroundColor Cyan
            Write-ExportStatusLine -StatusFile $StatusFile -Message $spillMsg
            for ($d = 0; $d -lt $daysToIterateAll; $d++) {
                $winStart = $start.AddDays($d)
                $winEnd   = if ($d -eq $daysToIterateAll - 1) { $end } else { $winStart.AddDays(1) }
                $dayLabel = $winStart.ToString('yyyy-MM-dd')

                if ($d -eq 0 -or $d -eq ($daysToIterateAll - 1) -or ($d % 10) -eq 0) {
                    $progressMsg = "Message trace: day $($d + 1) of $daysToIterateAll ($dayLabel)..."
                    Write-Host $progressMsg -ForegroundColor Gray
                    Write-ExportStatusLine -StatusFile $StatusFile -Message $progressMsg
                }

                try {
                    if ($hasV2) {
                        $page = Invoke-EoaMessageTraceV2Paged -V2Command $v2Cmd -WinStart $winStart -WinEnd $winEnd -Status $statusValues -Label $dayLabel -StatusFile $StatusFile
                        if ($page.Rows -and $page.Rows.Count -gt 0) {
                            $spillCount += Write-EoaMessageTraceSpillRows -Rows $page.Rows -Path $spillPath -WroteHeader ([ref]$spillHeaderWritten)
                        }
                        if ($page.Incomplete) { [void]$truncatedDays.Add($dayLabel) }
                        $dayStatus = "Message trace: day $($d + 1) of $daysToIterateAll ($dayLabel), $($page.RoundCount) rounds, $spillCount rows..."
                        Write-ExportStatusLine -StatusFile $StatusFile -Message $dayStatus
                        if ($d -eq 0 -or $d -eq ($daysToIterateAll - 1) -or ($d % 10) -eq 0) {
                            Write-Host $dayStatus -ForegroundColor Gray
                        }
                    } else {
                        if ($traceCallCount -gt 0 -and ($traceCallCount % 9) -eq 0) { Start-Sleep -Seconds 7 }; $traceCallCount++
                        $batch = Invoke-EoaLegacyMessageTracePaged -StatusFile $StatusFile -Label $dayLabel -Filter (@{ StartDate = $winStart; EndDate = $winEnd } + $(if ($statusFilter) { @{ Status = $statusFilter } } else { @{} }))
                        if ($batch) {
                            $spillCount += Write-EoaMessageTraceSpillRows -Rows $batch -Path $spillPath -WroteHeader ([ref]$spillHeaderWritten)
                        }
                    }
                } catch {
                    $errText = [string]$_.Exception.Message
                    if ((Test-EoaMessageTraceStaleSession -ErrorText $errText) -and -not $staleRetryUsed) {
                        # The handle points at a disposed tmpEXO module. Drop the cache, re-resolve
                        # against the live session and give this day one more attempt.
                        $staleRetryUsed = $true
                        $global:EOA_MessageTraceV2Command = $null
                        $fresh = Get-ExchangeMessageTraceV2CommandInfo
                        if ($fresh) {
                            $v2Cmd = $fresh
                            $retryMsg = "Message trace: stale Exchange session handle - re-resolved Get-MessageTraceV2 and retrying $dayLabel."
                            Write-Warning $retryMsg
                            Write-ExportStatusLine -StatusFile $StatusFile -Message $retryMsg
                            $d--
                            continue
                        }
                    }
                    $traceErr = "Message trace day $dayLabel failed: $errText"
                    Write-Warning $traceErr
                    Write-ExportStatusLine -StatusFile $StatusFile -Message $traceErr
                    [void]$missingDays.Add($dayLabel)
                    if (Test-EoaMessageTraceStaleSession -ErrorText $errText) {
                        $stopReason = 'Stopped: the Exchange Online session is no longer valid. Re-run Exchange Auth for this tenant (or Restart worker) and generate again.'
                        for ($r = $d + 1; $r -lt $daysToIterateAll; $r++) { [void]$missingDays.Add($start.AddDays($r).ToString('yyyy-MM-dd')) }
                        break
                    }
                    if ($errText -match 'CommandNotFound|Get-MessageTrace will start deprecat') {
                        Write-Warning 'Stopping message trace: Get-MessageTraceV2 is missing or legacy Get-MessageTrace was invoked. Restart the worker and re-run Exchange Auth.'
                        $stopReason = 'Stopped: Get-MessageTraceV2 unavailable. Restart the worker and re-run Exchange Auth.'
                        for ($r = $d + 1; $r -lt $daysToIterateAll; $r++) { [void]$missingDays.Add($start.AddDays($r).ToString('yyyy-MM-dd')) }
                        break
                    }
                    if (Test-EoaMessageTraceThrottled -ErrorText $errText) {
                        # Retries are already exhausted, so the quota is not recovering. Stop
                        # instead of burning the rest of the window on instant failures.
                        $stopReason = 'Stopped: query quota exhausted after retries. Re-run this tenant later, or use a shorter timeframe.'
                        for ($r = $d + 1; $r -lt $daysToIterateAll; $r++) { [void]$missingDays.Add($start.AddDays($r).ToString('yyyy-MM-dd')) }
                        break
                    }
                }
            }
            $syncCount = $spillCount
            $histList = New-Object System.Collections.Generic.List[object]
            if ($statusValues.Count -eq 0) {
                Add-EoaHistoricalMessageTraceRows -Results $histList -RequestedStart $requestedStart -ReachableStart $start -EndDate $end -SelectedUsers $SelectedUsers -StatusFile $StatusFile -UnreachableDays $unreachableDays
            } else {
                Write-ExportStatusLine -StatusFile $StatusFile -Message 'Message trace: skipping historical search because a Status filter is set (historical reports are unfiltered).'
            }
            if ($histList.Count -gt 0) {
                $spillCount += Write-EoaMessageTraceSpillRows -Rows $histList -Path $spillPath -WroteHeader ([ref]$spillHeaderWritten)
                Write-ExportStatusLine -StatusFile $StatusFile -Message "Message trace total with historical rows: $spillCount entries."
            }
            Write-EoaMessageTraceCoverage -EntryCount $syncCount -DaysRequested $daysToIterateAll -MissingDays $missingDays -TruncatedDays $truncatedDays -StopReason $stopReason -StatusFile $StatusFile -UnreachableDays $unreachableDays -UnreachableReason $unreachableReason
            if ($spillCount -le 0 -or -not (Test-Path -LiteralPath $spillPath)) {
                return [System.Collections.ArrayList]@()
            }
            return (New-EoaMessageTraceSpillResult -Count $spillCount -SpillPath $spillPath)
        }

        Write-ExportStatusLine -StatusFile $StatusFile -Message "Message trace collected: $($results.Count) entries"
        return [System.Collections.ArrayList]$results
    } catch {
        $msg = "Failed to collect message trace: $($_.Exception.Message)"
        Write-Error $msg
        Write-ExportStatusLine -StatusFile $StatusFile -Message "ERROR: $msg"
        return @()
    }
}

function Get-ExchangeInboxRules {
    param(
        [Parameter(Mandatory=$false)]
        [array]$SelectedUsers = @(),
        [Parameter(Mandatory=$false)]
        [int]$ThrottleLimit = 10,
        [Parameter(Mandatory=$false)]
        [switch]$ForceSequential = $false,
        [Parameter(Mandatory=$false)]
        [string]$StatusFile = $null
    )
    
    try {
        Write-Host "Exporting inbox rules..." -ForegroundColor Yellow

        $mailboxes = @()
        
        # If SelectedUsers provided, only query those mailboxes (server-side filtering)
        if ($SelectedUsers -and $SelectedUsers.Count -gt 0) {
            foreach ($user in $SelectedUsers) {
                $upn = if ($user -is [string]) { $user } elseif ($user.UserPrincipalName) { $user.UserPrincipalName } else { continue }
                try {
                    $mbx = Get-Mailbox -Identity $upn -ErrorAction Stop
                    if ($mbx) { $mailboxes += $mbx }
                } catch {
                    Write-Warning "Mailbox not found for ${upn}: $($_.Exception.Message)"
                }
            }
        } else {
            # No selection - get all mailboxes
            try {
                $mailboxes = Get-Mailbox -ResultSize Unlimited -RecipientTypeDetails UserMailbox,SharedMailbox -ErrorAction Stop
            } catch {
                # Fallback narrower call if needed
                $mailboxes = Get-Mailbox -ResultSize 2000 -ErrorAction Stop
            }
        }

        $allRules = New-Object System.Collections.Generic.List[object]
        $upns = $mailboxes | ForEach-Object { if ($_.UserPrincipalName) { $_.UserPrincipalName } else { $_.PrimarySmtpAddress } }

        if ($upns.Count -le 3 -or $ForceSequential) {
            # Sequential for small sets or when ForceSequential (avoids extra auth prompts in worker/runspace context)
            $total = @($upns).Count
            $idx = 0
            foreach ($upn in $upns) {
                $idx++
                if ($idx -eq 1 -or $idx % 25 -eq 0 -or $idx -eq $total) {
                    $progressMsg = "Inbox rules: mailbox $idx of $total ($upn)..."
                    Write-ExportStatusLine -StatusFile $StatusFile -Message $progressMsg
                    Write-Host $progressMsg -ForegroundColor Gray
                }
                try {
                    $rules = @()
                    try { $rules = Get-InboxRule -Mailbox $upn -IncludeHidden -ErrorAction Stop }
                    catch { try { $rules = Get-InboxRule -Mailbox $upn -ErrorAction Stop } catch { Write-Warning "Get-InboxRule failed for ${upn}: $($_.Exception.Message)"; continue } }
                    foreach ($r in $rules) {
                        $isHidden = $false
                        if ($r.PSObject.Properties.Name -contains 'IsHidden') { $isHidden = $r.IsHidden }
                        elseif ($r.PSObject.Properties.Name -contains 'Hidden') { $isHidden = $r.Hidden }
                        elseif ($r.PSObject.Properties.Name -contains 'SystemManaged') { $isHidden = $r.SystemManaged }
                        $isSystemRule = $r.Name -match '^(Junk E-Mail Rule|System|Microsoft|Outlook|Default)'
                        $moveTo = if ($r.PSObject.Properties['MoveToFolder'] -and $r.MoveToFolder) { $r.MoveToFolder } else { '' }
                        [void]$allRules.Add([pscustomobject]@{
                            MailboxOwner        = $upn
                            Name                = $r.Name
                            Enabled             = $r.Enabled
                            Priority            = $r.Priority
                            FromAddressContains = ($r.FromAddressContainsWords -join ';')
                            SubjectContains     = ($r.SubjectContainsWords -join ';')
                            SentTo              = ($r.SentTo -join ';')
                            RedirectTo          = ($r.RedirectTo -join ';')
                            ForwardTo           = ($r.ForwardTo -join ';')
                            ForwardAsAttachment = ($r.ForwardAsAttachmentTo -join ';')
                            MoveToFolder        = $moveTo
                            DeleteMessage       = $r.DeleteMessage
                            StopProcessing      = $r.StopProcessingRules
                            IsHidden            = $isHidden
                            IsSystemManaged     = $isSystemRule
                            Description         = ($r.Description -join ' ')
                        })
                    }
                } catch {
                    Write-Warning "Get-InboxRule failed for ${upn}: $($_.Exception.Message)"
                }
            }
        } else {
            # Parallel runspaces for larger sets (10 concurrent by default)
            $throttle = [Math]::Max(1, [Math]::Min($ThrottleLimit, 20))
            $fetchScript = {
                param($Upn)
                $result = @()
                try {
                    Connect-ExchangeOnline -ShowBanner:$false -ErrorAction SilentlyContinue | Out-Null
                    $rules = @()
                    try { $rules = Get-InboxRule -Mailbox $Upn -IncludeHidden -ErrorAction Stop }
                    catch { try { $rules = Get-InboxRule -Mailbox $Upn -ErrorAction Stop } catch { return $result } }
                    foreach ($r in $rules) {
                        $isHidden = $false
                        if ($r.PSObject.Properties.Name -contains 'IsHidden') { $isHidden = $r.IsHidden }
                        elseif ($r.PSObject.Properties.Name -contains 'Hidden') { $isHidden = $r.Hidden }
                        elseif ($r.PSObject.Properties.Name -contains 'SystemManaged') { $isHidden = $r.SystemManaged }
                        $isSystemRule = $r.Name -match '^(Junk E-Mail Rule|System|Microsoft|Outlook|Default)'
                        $moveTo = if ($r.PSObject.Properties['MoveToFolder'] -and $r.MoveToFolder) { $r.MoveToFolder } else { '' }
                        $result += [pscustomobject]@{
                            MailboxOwner        = $Upn
                            Name                = $r.Name
                            Enabled             = $r.Enabled
                            Priority            = $r.Priority
                            FromAddressContains = ($r.FromAddressContainsWords -join ';')
                            SubjectContains     = ($r.SubjectContainsWords -join ';')
                            SentTo              = ($r.SentTo -join ';')
                            RedirectTo          = ($r.RedirectTo -join ';')
                            ForwardTo           = ($r.ForwardTo -join ';')
                            ForwardAsAttachment = ($r.ForwardAsAttachmentTo -join ';')
                            MoveToFolder        = $moveTo
                            DeleteMessage       = $r.DeleteMessage
                            StopProcessing      = $r.StopProcessingRules
                            IsHidden            = $isHidden
                            IsSystemManaged     = $isSystemRule
                            Description         = ($r.Description -join ' ')
                        }
                    }
                } catch {}
                return $result
            }
            $iss = [System.Management.Automation.Runspaces.InitialSessionState]::CreateDefault2()
            try { $iss.ImportPSModule('ExchangeOnlineManagement') } catch {}
            $runspacePool = [runspacefactory]::CreateRunspacePool(1, $throttle, $iss, $Host)
            $runspacePool.Open()
            $jobs = New-Object System.Collections.Generic.List[object]
            foreach ($upn in $upns) {
                $ps = [PowerShell]::Create()
                $ps.RunspacePool = $runspacePool
                $null = $ps.AddScript($fetchScript).AddArgument($upn)
                $asyncResult = $ps.BeginInvoke()
                $jobs.Add([pscustomobject]@{ PowerShell = $ps; UPN = $upn; AsyncResult = $asyncResult })
            }
            foreach ($j in $jobs) {
                try {
                    $rules = $j.PowerShell.EndInvoke($j.AsyncResult)
                    if ($rules) { foreach ($r in $rules) { [void]$allRules.Add($r) } }
                } catch {
                    Write-Warning "Get-InboxRule failed for $($j.UPN): $($_.Exception.Message)"
                } finally {
                    $j.PowerShell.Dispose()
                }
            }
            $runspacePool.Close()
            $runspacePool.Dispose()
        }

        return [System.Collections.ArrayList]$allRules
    } catch {
        Write-Error "Failed to export inbox rules: $($_.Exception.Message)"
        return @()
    }
}

function Get-GraphInboxRules {
    <#
    .SYNOPSIS
        Collects inbox rules via Microsoft Graph API (Get-MgUserMailFolderMessageRule).
        Use when Graph token (app-only/WCM) is available to avoid Exchange Online auth.
        Requires: Microsoft.Graph.Mail, Mail.Read (application permission).
    #>
    param(
        [Parameter(Mandatory=$false)]
        [array]$SelectedUsers = @()
    )
    try {
        Import-Module Microsoft.Graph.Mail -ErrorAction SilentlyContinue | Out-Null
        if (-not (Get-Command Get-MgUserMailFolderMessageRule -ErrorAction SilentlyContinue)) {
            Write-Warning "Get-MgUserMailFolderMessageRule not available (Microsoft.Graph.Mail). Falling back to Exchange."
            return $null
        }
        Write-Host "Exporting inbox rules via Graph API..." -ForegroundColor Yellow
        $allRules = New-Object System.Collections.Generic.List[object]
        $upns = @()
        if ($SelectedUsers -and $SelectedUsers.Count -gt 0) {
            Write-Host "  Querying inbox rules for $($SelectedUsers.Count) selected user(s)..." -ForegroundColor Gray
            foreach ($u in $SelectedUsers) {
                $upn = if ($u -is [string]) { $u } elseif ($u.UserPrincipalName) { $u.UserPrincipalName } else { $null }
                if ($upn) { $upns += $upn }
            }
        } else {
            try {
                $users = Get-MgUser -All -Filter "userType eq 'Member'" -Property "userPrincipalName" -PageSize 999 -ErrorAction Stop
                foreach ($u in $users) { if ($u.UserPrincipalName) { $upns += $u.UserPrincipalName } }
                if ($upns.Count -gt 2000) { $upns = $upns[0..1999] }
                Write-Host "  Querying inbox rules for $($upns.Count) user(s) (all members)..." -ForegroundColor Gray
            } catch {
                Write-Warning "Get-MgUser failed for user list: $($_.Exception.Message)"
                return $null
            }
        }
        if ($upns.Count -eq 0) {
            Write-Warning "No users to query for inbox rules."
            return [System.Collections.ArrayList]@()
        }
        foreach ($upn in $upns) {
            try {
                $rules = @()
                try { $rules = Get-MgUserMailFolderMessageRule -UserId $upn -MailFolderId "inbox" -ErrorAction Stop } catch { continue }
                foreach ($r in $rules) {
                    $cond = $r.Conditions
                    $acts = $r.Actions
                    $fromAddr = ''; $subj = ''; $sentTo = ''; $redirect = ''; $forward = ''; $forwardAtt = ''; $moveTo = ''; $del = $false; $stop = $false
                    if ($cond) {
                        if ($cond.PSObject.Properties['senderContains']) { $fromAddr = ($cond.senderContains -join ';') }
                        if ($cond.PSObject.Properties['subjectContains']) { $subj = ($cond.subjectContains -join ';') }
                        if ($cond.PSObject.Properties['sentToAddresses']) { $sentTo = (($cond.sentToAddresses | ForEach-Object { $_.emailAddress.address }) -join ';') }
                    }
                    if ($acts) {
                        if ($acts.PSObject.Properties['forwardTo']) { $forward = (($acts.forwardTo | ForEach-Object { $_.emailAddress.address }) -join ';') }
                        if ($acts.PSObject.Properties['forwardAsAttachmentTo']) { $forwardAtt = (($acts.forwardAsAttachmentTo | ForEach-Object { $_.emailAddress.address }) -join ';') }
                        if ($acts.PSObject.Properties['redirectTo']) { $redirect = (($acts.redirectTo | ForEach-Object { $_.emailAddress.address }) -join ';') }
                        if ($acts.PSObject.Properties['moveToFolder']) { $moveTo = $acts.moveToFolder }
                        if ($acts.PSObject.Properties['deleteMessage']) { $del = $true }
                        if ($acts.PSObject.Properties['stopProcessingRules']) { $stop = $true }
                    }
                    $isSys = $r.displayName -match '^(Junk E-Mail Rule|System|Microsoft|Outlook|Default)' -or ($r.isReadOnly -eq $true)
                    [void]$allRules.Add([pscustomobject]@{
                        MailboxOwner        = $upn
                        Name                = $r.displayName
                        Enabled             = $r.isEnabled
                        Priority            = $r.sequence
                        FromAddressContains = $fromAddr
                        SubjectContains     = $subj
                        SentTo              = $sentTo
                        RedirectTo          = $redirect
                        ForwardTo           = $forward
                        ForwardAsAttachment = $forwardAtt
                        MoveToFolder        = $moveTo
                        DeleteMessage       = $del
                        StopProcessing      = $stop
                        IsHidden            = $false
                        IsSystemManaged     = $isSys
                        Description         = ''
                    })
                }
            } catch {
                Write-Warning "Get-MgUserMailFolderMessageRule failed for ${upn}: $($_.Exception.Message)"
            }
        }
        return [System.Collections.ArrayList]$allRules
    } catch {
        Write-Warning "Get-GraphInboxRules failed: $($_.Exception.Message)"
        return $null
    }
}

function Get-ExchangeTransportRules {
    try {
        Write-Host "Exporting transport (mail flow) rules..." -ForegroundColor Yellow
        $rules = @()
        try { $rules = Get-TransportRule -ResultSize Unlimited -ErrorAction Stop } catch { $rules = Get-TransportRule -ErrorAction Stop }

        function Convert-ShortJson($obj) { try { return ($obj | ConvertTo-Json -Depth 12 -Compress) } catch { return "" } }

        $results = New-Object System.Collections.Generic.List[object]
        foreach ($r in $rules) {
            $results.Add([pscustomobject]@{
                Name               = $r.Name
                Priority           = $r.Priority
                State              = $r.State
                Mode               = $r.Mode
                Comments           = $r.Comments
                RuleVersion        = $r.RuleVersion
                ActivationDate     = $r.ActivationDate
                ExpiryDate         = $r.ExpiryDate
                ConditionsSummary  = (Convert-ShortJson $r.Conditions)
                ExceptionsSummary  = (Convert-ShortJson $r.Exceptions)
                ActionsSummary     = (Convert-ShortJson $r.Actions)
                ImmutableId        = $r.ImmutableId
                Guid               = $r.Guid
                DlpPolicy          = $r.DlpPolicy
            }) | Out-Null
        }
        return [System.Collections.ArrayList]$results
    } catch {
        Write-Error "Failed to export transport rules: $($_.Exception.Message)"; return @()
    }
}

function Get-ExchangeInboundConnectors {
    try {
        Write-Host "Exporting inbound connectors..." -ForegroundColor Yellow
        $conns = @()
        try {
            $params = @{ ErrorAction = 'Stop'; WarningAction = 'SilentlyContinue' }
            $gc = Get-Command Get-InboundConnector -ErrorAction SilentlyContinue
            if ($gc -and $gc.Parameters.ContainsKey('IncludeTestModeConnectors')) { $params.IncludeTestModeConnectors = $true }
            $conns = Get-InboundConnector @params
        } catch { $conns = @() }
        $results = New-Object System.Collections.Generic.List[object]
        foreach ($c in $conns) {
            $results.Add([pscustomobject]@{
                Name                          = $c.Name
                ConnectorType                 = $c.ConnectorType
                Enabled                       = $c.Enabled
                SenderDomains                 = ($c.SenderDomains -join ';')
                SenderIPAddresses             = ($c.SenderIPAddresses -join ';')
                RestrictDomainsToCertificate  = $c.RestrictDomainsToCertificate
                RestrictDomainsToIPAddresses  = $c.RestrictDomainsToIPAddresses
                TlsSenderCertificateName      = $c.TlsSenderCertificateName
                RequireTls                    = $c.RequireTls
                CloudServicesMailEnabled      = $c.CloudServicesMailEnabled
                Comment                       = $c.Comment
                Identity                      = $c.Identity
                Guid                           = $c.Guid
                TestMode                      = $(if ($c.PSObject.Properties['TestMode']) { $c.TestMode } elseif ($c.PSObject.Properties['IsTestMode']) { $c.IsTestMode } else { $null })
            }) | Out-Null
        }
        return [System.Collections.ArrayList]$results
    } catch {
        Write-Error "Failed to export inbound connectors: $($_.Exception.Message)"; return @()
    }
}

function Get-ExchangeOutboundConnectors {
    try {
        Write-Host "Exporting outbound connectors..." -ForegroundColor Yellow
        $conns = @()
        try {
            $params = @{ ErrorAction = 'Stop'; WarningAction = 'SilentlyContinue' }
            $gc = Get-Command Get-OutboundConnector -ErrorAction SilentlyContinue
            if ($gc -and $gc.Parameters.ContainsKey('IncludeTestModeConnectors')) { $params.IncludeTestModeConnectors = $true }
            $conns = Get-OutboundConnector @params
        } catch { $conns = @() }
        $results = New-Object System.Collections.Generic.List[object]
        foreach ($c in $conns) {
            $results.Add([pscustomobject]@{
                Name                     = $c.Name
                ConnectorType            = $c.ConnectorType
                Enabled                  = $c.Enabled
                SmartHosts               = ($c.SmartHosts -join ';')
                RecipientDomains         = ($c.RecipientDomains -join ';')
                UseMXRecord              = $c.UseMXRecord
                TlsSettings              = $c.TlsSettings
                TlsDomain                = $c.TlsDomain
                CloudServicesMailEnabled = $c.CloudServicesMailEnabled
                Comment                  = $c.Comment
                Identity                 = $c.Identity
                Guid                      = $c.Guid
                TestMode                 = $(if ($c.PSObject.Properties['TestMode']) { $c.TestMode } elseif ($c.PSObject.Properties['IsTestMode']) { $c.IsTestMode } else { $null })
            }) | Out-Null
        }
        return [System.Collections.ArrayList]$results
    } catch {
        Write-Error "Failed to export outbound connectors: $($_.Exception.Message)"; return @()
    }
}

function Get-GraphAuditLogs {
    param(
        [int]$DaysBack = 10,
        [Parameter(Mandatory=$false)]
        [DateTime]$StartDate = [DateTime]::MinValue,
        [Parameter(Mandatory=$false)]
        [DateTime]$EndDate = [DateTime]::MinValue,
        [Parameter(Mandatory=$false)]
        [array]$SelectedUsers = @()
    )

    try {
        $win = Get-ExportUtcDateWindow -DaysBack $DaysBack -StartDate $StartDate -EndDate $EndDate
        $startIso = $win.StartIso
        $endIso = $win.EndIso
        $dateFilter = "activityDateTime ge $startIso and activityDateTime le $endIso"
        $fmt = "yyyy-MM-dd"
        Write-Host ("Collecting audit logs ({0} to {1})..." -f $win.StartLocal.ToString($fmt), $win.EndLocal.ToString($fmt)) -ForegroundColor Yellow
        # Ensure identity modules are available
        # NOTE: Using defensive import pattern (check cmdlet existence before importing) rather than Import-GraphModulesOnDemand
        # because GraphOnline.psm1 is not imported in this module. This pattern avoids unnecessary imports and works reliably.
        if (-not (Get-Command Get-MgAuditLogDirectoryAudit -ErrorAction SilentlyContinue)) {
            Import-Module Microsoft.Graph.Reports -ErrorAction SilentlyContinue | Out-Null
            Import-Module Microsoft.Graph.Authentication -ErrorAction SilentlyContinue | Out-Null
        }

        $raw = New-Object System.Collections.Generic.List[object]
        
        # If SelectedUsers provided, filter server-side by target user IDs
        if ($SelectedUsers -and $SelectedUsers.Count -gt 0) {
            # Get user IDs for selected users (server-side filtering)
            $userIds = @()
            $userIdToUpn = @{}  # Map user IDs back to UPNs for better error messages
            foreach ($user in $SelectedUsers) {
                $upn = if ($user -is [string]) { $user } elseif ($user.UserPrincipalName) { $user.UserPrincipalName } else { continue }
                try {
                    Write-Host "  Looking up user ID for: $upn" -ForegroundColor Gray
                    $mgUser = Get-MgUserCompat -UserId $upn -Property Id -ErrorAction Stop
                    if ($mgUser -and $mgUser.Id) {
                        $userIds += $mgUser.Id
                        $userIdToUpn[$mgUser.Id] = $upn
                        Write-Host "  [OK] Found user ID $($mgUser.Id) for $upn" -ForegroundColor Gray
                    } elseif ($mgUser -and $mgUser.id) {
                        $userIds += $mgUser.id
                        $userIdToUpn[$mgUser.id] = $upn
                        Write-Host "  [OK] Found user ID $($mgUser.id) for $upn" -ForegroundColor Gray
                    } else {
                        Write-Warning "User ID lookup returned null for ${upn}"
                    }
                } catch {
                    Write-Warning "Failed to get user ID for ${upn}: $($_.Exception.Message)"
                }
            }
            
            Write-Host "  Successfully resolved $($userIds.Count) of $($SelectedUsers.Count) user IDs" -ForegroundColor Gray
            
            # Query audit logs filtered by target user IDs (server-side filtering)
            if ($userIds.Count -gt 0) {
                foreach ($userId in $userIds) {
                    $upn = $userIdToUpn[$userId]
                    try {
                        Write-Host "  Querying audit logs for: $upn (ID: $userId)" -ForegroundColor Gray
                        # Filter by target resource ID (server-side)
                        $filter = "$dateFilter and targetResources/any(t:t/id eq '$userId')"
                        if (Test-GraphRestBearerToken) {
                            $uri = 'https://graph.microsoft.com/v1.0/auditLogs/directoryAudits?$filter=' + [Uri]::EscapeDataString($filter) + '&$top=999'
                            $page = Invoke-GraphRestPaged -Uri $uri
                        } else {
                            $page = Get-MgAuditLogDirectoryAudit -All -Filter $filter -ErrorAction Stop
                        }
                        if ($page) {
                            # Handle both single objects and collections
                            $pageArray = @($page)
                            $count = 0
                            foreach ($item in $pageArray) {
                                if ($item) {
                                    [void]$raw.Add($item)
                                    $count++
                                }
                            }
                            Write-Host "  [OK] Found $count audit log entries for $upn" -ForegroundColor Gray
                        } else {
                            Write-Host "  [i] No audit log entries found for $upn (this is normal if no activity)" -ForegroundColor Gray
                        }
                    } catch {
                        Write-Warning "Failed to get audit logs for $upn (ID: ${userId}): $($_.Exception.Message)"
                        # Don't silently fail - log the error details
                        Write-Host "  Error details: $($_.Exception.GetType().FullName)" -ForegroundColor Yellow
                        if ($_.Exception.InnerException) {
                            Write-Host "  Inner exception: $($_.Exception.InnerException.Message)" -ForegroundColor Yellow
                        }
                    }
                }
            } else {
                Write-Warning "No user IDs were successfully resolved. Cannot query audit logs."
            }
        } else {
            # No selection - get all audit logs
            if (Test-GraphRestBearerToken) {
                $uri = 'https://graph.microsoft.com/v1.0/auditLogs/directoryAudits?$filter=' + [Uri]::EscapeDataString($dateFilter) + '&$top=999'
                $page = Invoke-GraphRestPaged -Uri $uri
            } else {
                $page = Get-MgAuditLogDirectoryAudit -All -Filter $dateFilter -ErrorAction Stop
            }
            if ($page) {
                # Handle both single objects and collections
                $pageArray = @($page)
                foreach ($item in $pageArray) {
                    if ($item) {
                        [void]$raw.Add($item)
                    }
                }
            }
        }

        # Flatten for CSV detail richness
        $flattened = New-Object System.Collections.Generic.List[object]

        foreach ($r in $raw) {
            try {
                $initiatedBy = if ($r.InitiatedBy) { $r.InitiatedBy } else { $r.initiatedBy }
                $userObj  = if ($initiatedBy.User) { $initiatedBy.User } elseif ($initiatedBy.user) { $initiatedBy.user } else { $null }
                $appObj   = if ($initiatedBy.App) { $initiatedBy.App } elseif ($initiatedBy.app) { $initiatedBy.app } else { $null }
                $ipAddr   = $null
                if ($userObj -and $userObj.IpAddress) { $ipAddr = $userObj.IpAddress }
                elseif ($userObj -and $userObj.ipAddress) { $ipAddr = $userObj.ipAddress }

                $targetResources = if ($r.TargetResources) { $r.TargetResources } else { $r.targetResources }
                $targets = @()
                if ($targetResources) {
                    foreach ($t in $targetResources) {
                        $tname = if ($t.DisplayName) { $t.DisplayName } else { $t.displayName }
                        $tid   = if ($t.Id) { $t.Id } else { $t.id }
                        $ttype = if ($t.Type) { $t.Type } else { $t.type }
                        $targets += ("{0} ({1}, {2})" -f $tname,$tid,$ttype)
                    }
                }

                $modProps = @()
                if ($targetResources -and $targetResources[0]) {
                    $modified = if ($targetResources[0].ModifiedProperties) { $targetResources[0].ModifiedProperties } else { $targetResources[0].modifiedProperties }
                    if ($modified) {
                        foreach ($p in $modified) {
                            $pname = if ($p.DisplayName) { $p.DisplayName } else { $p.displayName }
                            $oldV  = if ($p.OldValue) { $p.OldValue } else { $p.oldValue }
                            $newV  = if ($p.NewValue) { $p.NewValue } else { $p.newValue }
                            $modProps += ("{0}: '{1}' -> '{2}'" -f $pname,$oldV,$newV)
                        }
                    }
                }

                $details = @()
                if ($r.AdditionalDetails) {
                    foreach ($d in $r.AdditionalDetails) {
                        $details += ("{0}={1}" -f $d.Key, $d.Value)
                    }
                }

                $flattened.Add([pscustomobject]@{
                    ActivityDateTime         = $r.ActivityDateTime
                    ActivityDisplayName      = $r.ActivityDisplayName
                    Category                 = $r.Category
                    CorrelationId            = $r.CorrelationId
                    Result                   = $r.Result
                    ResultReason             = $r.ResultReason
                    LoggedByService          = $r.LoggedByService
                    IPAddress                = $ipAddr
                    InitiatedByUserId        = if ($userObj) { $userObj.Id } else { $null }
                    InitiatedByUPN           = if ($userObj) { $userObj.UserPrincipalName } else { $null }
                    InitiatedByUserDisplay   = if ($userObj) { $userObj.DisplayName } else { $null }
                    InitiatedByAppId         = if ($appObj) { $appObj.ServicePrincipalId } else { $null }
                    InitiatedByAppDisplay    = if ($appObj) { $appObj.DisplayName } else { $null }
                    TargetResources          = ($targets -join '; ')
                    ModifiedProperties       = ($modProps -join '; ')
                    AdditionalDetails        = ($details -join '; ')
                    RawId                    = $r.Id
                }) | Out-Null
            } catch {
                # If flattening fails for a record, fall back to a minimal projection
                $flattened.Add([pscustomobject]@{
                    ActivityDateTime    = $r.ActivityDateTime
                    ActivityDisplayName = $r.ActivityDisplayName
                    Category            = $r.Category
                    Result              = $r.Result
                    RawId               = $r.Id
                }) | Out-Null
            }
        }

        Write-Host "  Total audit log entries collected: $($flattened.Count)" -ForegroundColor Gray
        
        return [System.Collections.ArrayList]$flattened
    } catch {
        Write-Error "Failed to collect audit logs: $($_.Exception.Message)"
        return @()
    }
}

# --- Unified Audit pull cache (shared across FileActions / Anonymous / DLP / SP-OD-Teams / main UAL) ---
$script:UalPullCache = $null

function Clear-UnifiedAuditLogPullCache {
    $script:UalPullCache = $null
}

function Get-UalCacheUsersKey {
    param([array]$SelectedUsers = @())
    if (-not $SelectedUsers -or $SelectedUsers.Count -eq 0) { return '' }
    $upns = foreach ($user in $SelectedUsers) {
        if ($user -is [string]) { $user.ToLowerInvariant() }
        elseif ($user.UserPrincipalName) { [string]$user.UserPrincipalName.ToLowerInvariant() }
    }
    return (($upns | Where-Object { $_ } | Sort-Object -Unique) -join '|')
}

function Select-UnifiedAuditLogRowsByRecordTypes {
    param(
        [Parameter(Mandatory = $true)]$Rows,
        [Parameter(Mandatory = $false)][array]$RecordTypes = @()
    )
    if (-not $RecordTypes -or $RecordTypes.Count -eq 0) {
        return ,(ConvertTo-UalRowArrayList -Rows $Rows)
    }
    $wanted = @{}
    foreach ($t in $RecordTypes) {
        if ($null -ne $t -and -not [string]::IsNullOrWhiteSpace([string]$t)) {
            $wanted[[string]$t] = $true
        }
    }
    $out = New-Object System.Collections.ArrayList
    foreach ($r in $Rows) {
        $rt = if ($null -ne $r.RecordType) { $r.RecordType.ToString() } else { '' }
        if ($wanted.ContainsKey($rt)) { [void]$out.Add($r) }
    }
    return ,$out
}

function Get-UnifiedAuditLogsFromCache {
    param(
        [DateTime]$StartDate,
        [DateTime]$EndDate,
        [string]$UsersKey,
        [array]$RecordTypes = @(),
        [bool]$PullAll = $false
    )
    $c = $script:UalPullCache
    if (-not $c -or -not $c.Rows) { return $null }
    if ($c.StartTicks -ne $StartDate.Ticks -or $c.EndTicks -ne $EndDate.Ticks) { return $null }
    if ([string]$c.UsersKey -ne [string]$UsersKey) { return $null }
    if ($PullAll) {
        if (-not $c.PullAllTypes) { return $null }
        return ,(ConvertTo-UalRowArrayList -Rows $c.Rows)
    }
    if (-not $c.PullAllTypes) {
        $cachedTypes = @($c.RecordTypes)
        foreach ($t in $RecordTypes) {
            $ts = [string]$t
            if ($cachedTypes -notcontains $ts) { return $null }
        }
    }
    return (Select-UnifiedAuditLogRowsByRecordTypes -Rows $c.Rows -RecordTypes $RecordTypes)
}

function ConvertTo-UalRowArrayList {
    param($Rows)
    $rowList = New-Object System.Collections.ArrayList
    if ($null -eq $Rows) { return ,$rowList }
    # Avoid [ArrayList]@($list) cast — throws "Argument types do not match" on List[object].
    foreach ($r in $Rows) { [void]$rowList.Add($r) }
    return ,$rowList
}

function Set-UnifiedAuditLogPullCache {
    param(
        [DateTime]$StartDate,
        [DateTime]$EndDate,
        [string]$UsersKey,
        [bool]$PullAll,
        [array]$RecordTypes = @(),
        $Rows
    )
    $rowList = ConvertTo-UalRowArrayList -Rows $Rows
    $existing = $script:UalPullCache
    if ($existing -and $existing.StartTicks -eq $StartDate.Ticks -and $existing.EndTicks -eq $EndDate.Ticks -and [string]$existing.UsersKey -eq [string]$UsersKey -and -not $PullAll -and -not $existing.PullAllTypes) {
        $seen = @{}
        foreach ($r in @($existing.Rows)) {
            $id = if ($r.Identity) { [string]$r.Identity } else { [guid]::NewGuid().ToString() }
            $seen[$id] = $true
        }
        foreach ($r in @($rowList)) {
            $id = if ($r.Identity) { [string]$r.Identity } else { $null }
            if ($id -and $seen.ContainsKey($id)) { continue }
            if ($id) { $seen[$id] = $true }
            [void]$existing.Rows.Add($r)
        }
        $mergedTypes = New-Object System.Collections.ArrayList
        foreach ($t in @($existing.RecordTypes)) {
            if ($t -and $mergedTypes -notcontains [string]$t) { [void]$mergedTypes.Add([string]$t) }
        }
        foreach ($t in $RecordTypes) {
            if ($t -and $mergedTypes -notcontains [string]$t) { [void]$mergedTypes.Add([string]$t) }
        }
        $existing.RecordTypes = @($mergedTypes)
        return
    }
    $script:UalPullCache = @{
        StartTicks    = $StartDate.Ticks
        EndTicks      = $EndDate.Ticks
        UsersKey      = [string]$UsersKey
        PullAllTypes  = [bool]$PullAll
        RecordTypes   = if ($PullAll) { @() } else { @($RecordTypes | ForEach-Object { [string]$_ } | Select-Object -Unique) }
        Rows          = $rowList
    }
}

function Invoke-UnifiedAuditLogPrefetchForReport {
    <#
    .SYNOPSIS
        One Search-UnifiedAuditLog fan-out for the union of RecordTypes needed by enabled reports.
    #>
    param(
        [DateTime]$StartDate = [DateTime]::MinValue,
        [DateTime]$EndDate = [DateTime]::MinValue,
        [int]$DaysBack = 10,
        [array]$SelectedUsers = @(),
        [string]$StatusFile = $null,
        [bool]$UseDateRange = $false,
        [bool]$IncludeUnifiedAuditLogs = $false,
        [bool]$IncludeExchangeItemAggregated = $false,
        [array]$UnifiedAuditLogRecordTypes = $null,
        [bool]$IncludeSharePointOneDriveFileActions = $false,
        [bool]$IncludeAnonymousSharePointSharing = $false,
        [bool]$IncludeDLPViolations = $false,
        [bool]$IncludeSharePointActivity = $false,
        [bool]$IncludeOneDriveActivity = $false,
        [bool]$IncludeTeamsActivity = $false,
        [bool]$IncludeSignInLogs = $false
    )
    if (-not (Get-Command Search-UnifiedAuditLog -ErrorAction SilentlyContinue)) { return }

    $types = New-Object System.Collections.Generic.List[string]
    $pullAll = $false
    $consumers = 0

    if ($IncludeSignInLogs) {
        $consumers++
        foreach ($t in @('AzureActiveDirectoryStsLogon', 'AzureActiveDirectoryAccountLogon')) {
            if ($types -notcontains $t) { [void]$types.Add($t) }
        }
    }
    if ($IncludeUnifiedAuditLogs) {
        $consumers++
        if ($UnifiedAuditLogRecordTypes -and $UnifiedAuditLogRecordTypes.Count -gt 0) {
            foreach ($t in $UnifiedAuditLogRecordTypes) {
                if ($t -and $types -notcontains [string]$t) { [void]$types.Add([string]$t) }
            }
        } else {
            $pullAll = $true
        }
    }
    if ($IncludeSharePointOneDriveFileActions) {
        $consumers++
        foreach ($t in @('SharePointFileOperation', 'SharePoint', 'SharePointSharingOperation', 'OneDrive')) {
            if ($types -notcontains $t) { [void]$types.Add($t) }
        }
    }
    if ($IncludeAnonymousSharePointSharing) {
        $consumers++
        if ($types -notcontains 'SharePointSharingOperation') { [void]$types.Add('SharePointSharingOperation') }
    }
    if ($IncludeDLPViolations) {
        $consumers++
        foreach ($t in @('ComplianceDLPSharePoint', 'ComplianceDLPExchange', 'ComplianceDLPEndpoint', 'ComplianceDLPSharePointClassification', 'DlpEndpoint')) {
            if ($types -notcontains $t) { [void]$types.Add($t) }
        }
    }
    if ($IncludeSharePointActivity) {
        $consumers++
        foreach ($t in @('SharePointFileOperation', 'SharePoint', 'SharePointSharingOperation')) {
            if ($types -notcontains $t) { [void]$types.Add($t) }
        }
    }
    if ($IncludeOneDriveActivity) {
        $consumers++
        if ($types -notcontains 'OneDrive') { [void]$types.Add('OneDrive') }
    }
    if ($IncludeTeamsActivity) {
        $consumers++
        if ($types -notcontains 'MicrosoftTeams') { [void]$types.Add('MicrosoftTeams') }
    }

    # Prefetch only when 2+ reports would otherwise each call Search-UnifiedAuditLog.
    if ($consumers -lt 2) { return }

    Clear-UnifiedAuditLogPullCache
    $label = if ($pullAll) { 'all RecordTypes' } else { ($types -join ', ') }
    Write-Host ("Prefetching Unified Audit once for {0} consumers ({1})..." -f $consumers, $label) -ForegroundColor Cyan
    if ($StatusFile) {
        "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] Prefetching Unified Audit once for $consumers consumers ($label)..." | Out-File -FilePath $StatusFile -Append -Encoding UTF8
    }

    $rtArg = if ($pullAll) { $null } else { @($types) }
    if ($UseDateRange -and $StartDate -and $EndDate -and $StartDate -ne [DateTime]::MinValue -and $EndDate -ne [DateTime]::MinValue) {
        $null = Get-UnifiedAuditLogs -StartDate $StartDate -EndDate $EndDate -SelectedUsers $SelectedUsers -StatusFile $StatusFile -RecordTypes $rtArg -IncludeExchangeItemAggregated:$IncludeExchangeItemAggregated
    } else {
        $null = Get-UnifiedAuditLogs -DaysBack $DaysBack -SelectedUsers $SelectedUsers -StatusFile $StatusFile -RecordTypes $rtArg -IncludeExchangeItemAggregated:$IncludeExchangeItemAggregated
    }
}

function Get-UalNoiseOperationSet {
    # High-volume, low-signal mailbox activity for "is this tenant clean?" style pulls.
    return [string[]]@(
        'FolderBind',
        'MessageBind',
        'SyncFolderHierarchy',
        'SyncFolderItems',
        'SyncConversation'
    )
}

function Test-UalRowIsNoiseOperation {
    param($Row)
    $noise = Get-UalNoiseOperationSet
    $candidates = New-Object System.Collections.Generic.List[string]
    foreach ($prop in @('Operations', 'Operation')) {
        try {
            $v = $Row.$prop
            if ($null -eq $v) { continue }
            if ($v -is [System.Array]) {
                foreach ($x in $v) { if ($x) { [void]$candidates.Add([string]$x) } }
            } else {
                foreach ($part in ([string]$v -split '[;,]')) {
                    $t = $part.Trim()
                    if ($t) { [void]$candidates.Add($t) }
                }
            }
        } catch {}
    }
    foreach ($c in $candidates) {
        foreach ($n in $noise) {
            if ($c -eq $n) { return $true }
        }
    }
    return $false
}

function ConvertTo-SlimUnifiedAuditLogExportRows {
    <#
    .SYNOPSIS
        Project UAL rows to a compact CSV shape. Omits raw AuditData by default (dominant file-size driver).
    #>
    param(
        [Parameter(Mandatory = $true)]$Rows,
        [switch]$ExcludeNoise,
        [switch]$IncludeRawAuditData
    )
    $out = New-Object System.Collections.Generic.List[object]
    $noiseDropped = 0
    foreach ($r in @($Rows)) {
        if ($ExcludeNoise -and (Test-UalRowIsNoiseOperation -Row $r)) {
            $noiseDropped++
            continue
        }
        $clientIP = $null
        $objectId = $null
        $resultStatus = $null
        $workload = $null
        $parsedOp = $null
        $userKey = $null
        if ($r.AuditData) {
            try {
                $ad = if ($r.AuditData -is [string]) {
                    if ([string]::IsNullOrWhiteSpace([string]$r.AuditData)) { $null } else { $r.AuditData | ConvertFrom-Json -ErrorAction Stop }
                } else { $r.AuditData }
                if ($ad) {
                    $clientIP = $ad.ClientIP
                    if (-not $clientIP) { $clientIP = $ad.ClientIPAddress }
                    $objectId = $ad.ObjectId
                    $resultStatus = $ad.ResultStatus
                    $workload = $ad.Workload
                    $parsedOp = $ad.Operation
                    $userKey = $ad.UserId
                    if (-not $userKey) { $userKey = $ad.UserKey }
                }
            } catch {}
        }
        $row = [ordered]@{
            CreationDate     = $r.CreationDate
            RecordType       = $r.RecordType
            UserIds          = $r.UserIds
            UserId           = $userKey
            Operations       = $r.Operations
            Operation        = if ($r.Operation) { $r.Operation } else { $parsedOp }
            ClientIP         = $clientIP
            ObjectId         = if ($r.ObjectId) { $r.ObjectId } else { $objectId }
            ResultStatus     = $resultStatus
            Workload         = $workload
            ExternalAccess   = $r.ExternalAccess
            MailboxOwnerUPN  = $r.MailboxOwnerUPN
        }
        if ($IncludeRawAuditData) {
            $row['AuditData'] = $r.AuditData
        }
        [void]$out.Add([pscustomobject]$row)
    }
    if ($noiseDropped -gt 0) {
        Write-Host ("  UAL export: omitted {0} noisy bind/sync operation row(s)" -f $noiseDropped) -ForegroundColor DarkGray
    }
    return ,$out
}

function Write-ExportStatusLine {
    param([string]$StatusFile, [string]$Message)
    if ([string]::IsNullOrWhiteSpace($StatusFile) -or [string]::IsNullOrWhiteSpace($Message)) { return }
    $line = "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] $Message"
    for ($attempt = 1; $attempt -le 5; $attempt++) {
        $mutex = $null
        try {
            $mutex = New-Object System.Threading.Mutex($false, 'Global\EOA_StatusFileWrite')
            if (-not $mutex.WaitOne(2000)) { throw 'status file mutex timeout' }
            $line | Out-File -FilePath $StatusFile -Append -Encoding UTF8 -ErrorAction Stop
            return
        } catch {
            if ($attempt -ge 5) { return }
            Start-Sleep -Milliseconds (40 * $attempt)
        } finally {
            if ($mutex) {
                try { [void]$mutex.ReleaseMutex() } catch {}
                try { $mutex.Dispose() } catch {}
            }
        }
    }
}

function Get-UalTimeWindows {
    <#
    .SYNOPSIS
        Split a UAL date range into day-aligned windows so each Search-UnifiedAuditLog session stays under the ~50k ReturnLargeSet cap.
    #>
    param(
        [Parameter(Mandatory = $true)][DateTime]$StartDate,
        [Parameter(Mandatory = $true)][DateTime]$EndDate
    )
    # Use ArrayList — do not return List[object] wrapped in @(); that throws "Argument types do not match".
    $windows = New-Object System.Collections.ArrayList
    if ($EndDate -le $StartDate) {
        [void]$windows.Add([pscustomobject]@{ Start = $StartDate; End = $EndDate })
        return ,$windows
    }
    $cursor = $StartDate
    while ($cursor -lt $EndDate) {
        $dayEnd = $cursor.Date.AddDays(1)
        if ($dayEnd -le $cursor) { $dayEnd = $cursor.AddHours(24) }
        if ($dayEnd -gt $EndDate) { $dayEnd = $EndDate }
        [void]$windows.Add([pscustomobject]@{ Start = $cursor; End = $dayEnd })
        $cursor = $dayEnd
    }
    return ,$windows
}

function Add-UnifiedAuditLogSearchWindow {
    <#
    .SYNOPSIS
        Paginate one Search-UnifiedAuditLog window into $Raw.
        Split only when results look silently truncated (date gap or still full pages at high volume).
    #>
    param(
        [Parameter(Mandatory = $true)][DateTime]$WinStart,
        [Parameter(Mandatory = $true)][DateTime]$WinEnd,
        [Parameter(Mandatory = $true)]$Raw,
        [Parameter(Mandatory = $true)][string]$SessionBase,
        [Parameter(Mandatory = $false)]$RecordType = $null,
        [Parameter(Mandatory = $false)][string]$UserIds = $null,
        [Parameter(Mandatory = $false)][string]$StatusFile = $null,
        [Parameter(Mandatory = $false)][string]$Label = '',
        [Parameter(Mandatory = $false)][int]$Depth = 0
    )

    $pageSize = 5000
    $minSplitMinutes = 15
    $temp = New-Object System.Collections.Generic.List[object]
    $chunkSessionId = "${SessionBase}_w$($WinStart.ToString('yyyyMMddHHmmss'))_d$Depth"
    $pageCount = 0
    $lastPageSize = 0
    $winLabel = "{0:yyyy-MM-dd HH:mm} -> {1:yyyy-MM-dd HH:mm}" -f $WinStart, $WinEnd

    try {
        do {
            $searchParams = @{
                StartDate      = $WinStart
                EndDate        = $WinEnd
                ResultSize     = $pageSize
                SessionId      = $chunkSessionId
                SessionCommand = 'ReturnLargeSet'
                ErrorAction    = 'Stop'
            }
            if ($RecordType) { $searchParams['RecordType'] = $RecordType }
            if (-not [string]::IsNullOrWhiteSpace($UserIds)) { $searchParams['UserIds'] = $UserIds }

            $results = Search-UnifiedAuditLog @searchParams
            if ($results -and $results.Count -gt 0) {
                foreach ($item in $results) { [void]$temp.Add($item) }
                $lastPageSize = $results.Count
                $pageCount += $results.Count
                Write-Host ("    Page: {0} entries ({1}{2}; window total {3})" -f $results.Count, $Label, $winLabel, $pageCount) -ForegroundColor Gray
                # Sparse status: first page, every ~25k, and final incomplete page
                if ($StatusFile -and ($pageCount -eq $lastPageSize -or ($pageCount % 25000) -lt $lastPageSize -or $results.Count -lt $pageSize)) {
                    Write-ExportStatusLine -StatusFile $StatusFile -Message "Unified audit logs: $pageCount entries$Label ($winLabel)..."
                }
            } else {
                break
            }
        } while ($results.Count -eq $pageSize)
    } catch {
        Write-Warning "Failed UAL window $winLabel$Label : $($_.Exception.Message)"
        Write-ExportStatusLine -StatusFile $StatusFile -Message "ERROR: Failed UAL window $winLabel$Label : $($_.Exception.Message)"
        return 0
    }

    $spanMinutes = ($WinEnd - $WinStart).TotalMinutes
    $needsSplit = $false
    if ($pageCount -gt 0 -and $spanMinutes -gt $minSplitMinutes -and $Depth -lt 8) {
        $maxCreated = $null
        foreach ($item in $temp) {
            try {
                $cd = [datetime]$item.CreationDate
                if (-not $maxCreated -or $cd -gt $maxCreated) { $maxCreated = $cd }
            } catch {}
        }
        $gapHours = if ($maxCreated) { ($WinEnd - $maxCreated).TotalHours } else { 999.0 }
        # Classic silent cutoff: paging ends but newest row is well before WinEnd
        if ($gapHours -gt 2.0) {
            $needsSplit = $true
        } elseif ($lastPageSize -eq $pageSize -and $pageCount -ge 45000) {
            $needsSplit = $true
        }
    }

    if ($needsSplit) {
        Write-Warning ("UAL likely truncated for {0}{1}; splitting window..." -f $winLabel, $Label)
        Write-ExportStatusLine -StatusFile $StatusFile -Message "WARNING: UAL likely truncated for $winLabel$Label — splitting window..."
        $mid = $WinStart.AddTicks([int64](($WinEnd - $WinStart).Ticks / 2))
        $c1 = Add-UnifiedAuditLogSearchWindow -WinStart $WinStart -WinEnd $mid -Raw $Raw -SessionBase $SessionBase `
            -RecordType $RecordType -UserIds $UserIds -StatusFile $StatusFile -Label $Label -Depth ($Depth + 1)
        $c2 = Add-UnifiedAuditLogSearchWindow -WinStart $mid -WinEnd $WinEnd -Raw $Raw -SessionBase $SessionBase `
            -RecordType $RecordType -UserIds $UserIds -StatusFile $StatusFile -Label $Label -Depth ($Depth + 1)
        return ($c1 + $c2)
    }

    if ($lastPageSize -eq $pageSize -and $pageCount -ge 45000) {
        Write-Warning ("UAL window {0}{1} may be incomplete after max splits." -f $winLabel, $Label)
        Write-ExportStatusLine -StatusFile $StatusFile -Message "WARNING: UAL window $winLabel$Label may be incomplete (session cap)."
    }

    foreach ($item in $temp) { [void]$Raw.Add($item) }
    return $pageCount
}

function Get-UnifiedAuditLogs {
    param(
        [int]$DaysBack = 10,
        [Parameter(Mandatory=$false)]
        [DateTime]$StartDate = [DateTime]::MinValue,
        [Parameter(Mandatory=$false)]
        [DateTime]$EndDate = [DateTime]::MinValue,
        [Parameter(Mandatory=$false)]
        [array]$SelectedUsers = @(),
        [Parameter(Mandatory=$false)]
        [string]$StatusFile = $null,
        [Parameter(Mandatory=$false)]
        [array]$RecordTypes = $null,
        [Parameter(Mandatory=$false)]
        [bool]$IncludeExchangeItemAggregated = $false,

        [Parameter(Mandatory=$false)]
        [AllowEmptyCollection()]
        [System.Collections.Generic.List[string]]$SearchErrors = $null
    )

    try {
        $useDateRange = $StartDate -and $EndDate -and $StartDate -ne [DateTime]::MinValue -and $EndDate -ne [DateTime]::MinValue -and $EndDate -ge $StartDate
        if ($useDateRange) {
            $startDate = $StartDate
            $endDate = $EndDate
            $fmt = "yyyy-MM-dd"
            Write-Host ("Collecting unified audit logs ({0} to {1})..." -f $StartDate.ToString($fmt), $EndDate.ToString($fmt)) -ForegroundColor Yellow
        } else {
            $startDate = (Get-Date).AddDays(-[Math]::Max(1, $DaysBack))
            $endDate = Get-Date  # Through run time (same timing as message trace)
            Write-Host "Collecting unified audit logs (email audit logs) (last $DaysBack days, through run time)..." -ForegroundColor Yellow
        }

        $usersKey = Get-UalCacheUsersKey -SelectedUsers $SelectedUsers
        $reqTypes = if ($RecordTypes -and $RecordTypes.Count -gt 0) { @($RecordTypes | ForEach-Object { [string]$_ } | Select-Object -Unique) } else { @() }
        $pullAll = ($reqTypes.Count -eq 0)
        $fromCache = Get-UnifiedAuditLogsFromCache -StartDate $startDate -EndDate $endDate -UsersKey $usersKey -RecordTypes $reqTypes -PullAll:$pullAll
        if ($null -ne $fromCache) {
            $cacheCount = if ($null -eq $fromCache.Count) { 0 } else { $fromCache.Count }
            Write-Host ("  Using cached Unified Audit results ({0} rows)..." -f $cacheCount) -ForegroundColor DarkCyan
            return ,(ConvertTo-UalRowArrayList -Rows $fromCache)
        }
        
        # Check if Search-UnifiedAuditLog cmdlet is available (indicates Exchange Online connection)
        if (-not (Get-Command Search-UnifiedAuditLog -ErrorAction SilentlyContinue)) {
            Write-Warning "Search-UnifiedAuditLog cmdlet not available. Please ensure Exchange Online Management module is installed and connected."
            return ,[System.Collections.ArrayList]::new()
        }

        # Ensure Exchange Online Management module is available
        if (-not (Get-Command Search-UnifiedAuditLog -ErrorAction SilentlyContinue)) {
            Write-Warning "Search-UnifiedAuditLog cmdlet not available. Please ensure Exchange Online Management module is installed."
            return ,[System.Collections.ArrayList]::new()
        }

        $raw = New-Object System.Collections.Generic.List[object]

        # Use SessionId + SessionCommand ReturnLargeSet for pagination (up to 50,000 results vs 5,000)
        $sessionId = "UnifiedAuditLog_" + (Get-Date -Format "yyyyMMdd_HHmmss") + "_" + [guid]::NewGuid().ToString("N").Substring(0, 8)

        # Default UAL RecordTypes. ExchangeItemAggregated is opt-in (very high volume, low IR signal).
        $defaultUalRecordTypes = @(
            'ExchangeItem', 'ExchangeItemGroup',
            'SharePointFileOperation', 'SharePoint', 'SharePointSharingOperation',
            'OneDrive', 'MicrosoftTeams', 'AzureActiveDirectory',
            'ThreatIntelligence', 'SecurityComplianceAlerts', 'ExchangeAdmin'
        )
        $allAvailableRecordTypes = $defaultUalRecordTypes + @('ExchangeItemAggregated')
        $explicitWantsAggregated = $false
        if ($RecordTypes -and $RecordTypes.Count -gt 0) {
            foreach ($rtSel in @($RecordTypes)) {
                if ([string]$rtSel -eq 'ExchangeItemAggregated') { $explicitWantsAggregated = $true; break }
            }
        }
        $wantAggregated = ($IncludeExchangeItemAggregated -eq $true) -or $explicitWantsAggregated

        # RecordType parameter only accepts a single value, so query each type separately when filtering.
        $recordTypesToQuery = @()
        if ($RecordTypes -and $RecordTypes.Count -gt 0) {
            $uniqueSelected = @($RecordTypes | ForEach-Object { [string]$_ } | Select-Object -Unique)
            $compareSet = if ($wantAggregated) { $allAvailableRecordTypes } else { $defaultUalRecordTypes }
            $allSelected = $true
            foreach ($availableType in $compareSet) {
                if ($uniqueSelected -notcontains $availableType) {
                    $allSelected = $false
                    break
                }
            }
            if ($allSelected) {
                $recordTypesToQuery = @($null)
                Write-Host "  All standard RecordTypes selected" -ForegroundColor Gray
            } else {
                $recordTypesToQuery = $uniqueSelected
                Write-Host "  Filtering by RecordTypes ($($uniqueSelected.Count) types): $($uniqueSelected -join ', ')" -ForegroundColor Gray
            }
        } else {
            $recordTypesToQuery = @($null)
        }

        # Never use an unfiltered Search-UnifiedAuditLog when Aggregated is excluded — that still returns Aggregated rows.
        if ($recordTypesToQuery.Count -eq 1 -and $null -eq $recordTypesToQuery[0]) {
            $recordTypesToQuery = if ($wantAggregated) { @($allAvailableRecordTypes) } else { @($defaultUalRecordTypes) }
            if (-not $wantAggregated) {
                Write-Host "  Excluding ExchangeItemAggregated (enable IncludeExchangeItemAggregated to opt in)" -ForegroundColor DarkGray
            }
        } elseif (-not $wantAggregated) {
            $recordTypesToQuery = @($recordTypesToQuery | Where-Object { $_ -and [string]$_ -ne 'ExchangeItemAggregated' })
        } elseif ($wantAggregated) {
            $hasAgg = $false
            foreach ($rt in @($recordTypesToQuery)) {
                if ([string]$rt -eq 'ExchangeItemAggregated') { $hasAgg = $true; break }
            }
            if (-not $hasAgg) {
                $recordTypesToQuery = @($recordTypesToQuery) + @('ExchangeItemAggregated')
            }
        }

        $tenantWideExpandTypes = $false
        if (-not ($SelectedUsers -and $SelectedUsers.Count -gt 0)) {
            $tenantWideExpandTypes = $true
            Write-Host ("  Tenant-wide: {0} concrete RecordTypes (avoids all-types session truncation)" -f @($recordTypesToQuery).Count) -ForegroundColor DarkGray
        }

        # If SelectedUsers provided, filter by user
        if ($SelectedUsers -and $SelectedUsers.Count -gt 0) {
            foreach ($user in $SelectedUsers) {
                $upn = if ($user -is [string]) { $user } elseif ($user.UserPrincipalName) { $user.UserPrincipalName } else { continue }
                $userTotalCount = 0
                foreach ($recordType in $recordTypesToQuery) {
                    try {
                        $recordTypeLabel = if ($recordType) { " (RecordType: $recordType)" } else { " (all RecordTypes)" }
                        Write-Host "  Querying unified audit logs for: $upn$recordTypeLabel (paginated, up to 50,000 results)..." -ForegroundColor Gray
                        $userSessionId = "${sessionId}_$($upn.Replace('@','_').Replace('.','_'))"
                        if ($recordType) {
                            $userSessionId = "${userSessionId}_$($recordType.Replace(' ','_'))"
                        }
                        $pageCount = 0
                        do {
                            $searchParams = @{
                                StartDate = $startDate
                                EndDate = $endDate
                                UserIds = $upn
                                ResultSize = 5000
                                SessionId = $userSessionId
                                SessionCommand = 'ReturnLargeSet'
                                ErrorAction = 'Stop'
                            }
                            if ($recordType) {
                                $searchParams['RecordType'] = $recordType
                            }
                            $results = Search-UnifiedAuditLog @searchParams
                            if ($results -and $results.Count -gt 0) {
                                foreach ($item in $results) {
                                    [void]$raw.Add($item)
                                }
                                $pageCount += $results.Count
                                Write-Host "    Page: $($results.Count) entries (total for $upn$recordTypeLabel : $pageCount)" -ForegroundColor Gray
                                if ($StatusFile) { "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] Unified audit logs: $pageCount entries collected for $upn$recordTypeLabel..." | Out-File -FilePath $StatusFile -Append -Encoding UTF8 }
                            } else {
                                break
                            }
                        } while ($results.Count -eq 5000)
                        $userTotalCount += $pageCount
                        if ($pageCount -gt 0) {
                            Write-Host "  Found $pageCount audit log entries for $upn$recordTypeLabel" -ForegroundColor Gray
                        }
                    } catch {
                        Write-Warning "Failed to get unified audit logs for $upn$recordTypeLabel : $($_.Exception.Message)"
                        if ($null -ne $SearchErrors) { [void]$SearchErrors.Add([string]$_.Exception.Message) }
                        if ($StatusFile) { "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] ERROR: Failed to get unified audit logs for $upn$recordTypeLabel : $($_.Exception.Message)" | Out-File -FilePath $StatusFile -Append -Encoding UTF8 }
                    }
                }
                if ($userTotalCount -gt 0) {
                    Write-Host "  Total: $userTotalCount audit log entries for $upn" -ForegroundColor Green
                }
            }
        } else {
            # Tenant-wide (all users): chunk by day so each ReturnLargeSet session stays under ~50k rows.
            # Busy tenants that still hit the cap on a single day auto-bisect that window.
            # Do not wrap Get-UalTimeWindows in @() — ArrayList/@() throws "Argument types do not match".
            $ualWindows = Get-UalTimeWindows -StartDate $startDate -EndDate $endDate
            $ualWindowCount = if ($null -eq $ualWindows) { 0 } else { $ualWindows.Count }
            $typeCount = @($recordTypesToQuery).Count
            $comboCount = $ualWindowCount * $typeCount
            Write-Host ("  Tenant-wide UAL: {0} day window(s) x {1} RecordType(s) = {2} searches ({3:yyyy-MM-dd HH:mm} to {4:yyyy-MM-dd HH:mm})" -f $ualWindowCount, $typeCount, $comboCount, $startDate, $endDate) -ForegroundColor Cyan
            if ($tenantWideExpandTypes) {
                Write-ExportStatusLine -StatusFile $StatusFile -Message "Tenant-wide UAL: $ualWindowCount day(s) x $typeCount RecordTypes ($comboCount searches)..."
            } else {
                Write-ExportStatusLine -StatusFile $StatusFile -Message "Tenant-wide UAL using $ualWindowCount day-aligned window(s) ($typeCount RecordType filter(s))..."
            }
            foreach ($recordType in $recordTypesToQuery) {
                $recordTypeLabel = if ($recordType) { " (RecordType: $recordType)" } else { " (all RecordTypes)" }
                Write-Host "  Querying unified audit logs for all users$recordTypeLabel (day-chunked, paginated)..." -ForegroundColor Gray
                $typeSessionId = $sessionId
                if ($recordType) {
                    $typeSessionId = "${sessionId}_$($recordType.Replace(' ', '_'))"
                }
                $typeTotal = 0
                foreach ($win in $ualWindows) {
                    $added = Add-UnifiedAuditLogSearchWindow -WinStart $win.Start -WinEnd $win.End -Raw $raw `
                        -SessionBase $typeSessionId -RecordType $recordType -StatusFile $StatusFile -Label $recordTypeLabel
                    if ($null -ne $added) { $typeTotal += [int]$added }
                }
                if ($typeTotal -gt 0) {
                    Write-Host "  Found $typeTotal audit log entries$recordTypeLabel" -ForegroundColor Gray
                }
            }
        }

        # Flatten for CSV export
        $flattened = New-Object System.Collections.Generic.List[object]

        foreach ($r in $raw) {
            try {
                $flattened.Add([pscustomobject]@{
                    CreationDate         = $r.CreationDate
                    RecordType            = $r.RecordType
                    UserIds               = if ($r.UserIds) { ($r.UserIds -join '; ') } else { $null }
                    Operations           = if ($r.Operations) { ($r.Operations -join '; ') } else { $null }
                    AuditData            = $r.AuditData
                    ResultIndex          = $r.ResultIndex
                    ResultCount          = $r.ResultCount
                    Identity             = $r.Identity
                    ExternalAccess       = $r.ExternalAccess
                    ObjectId             = $r.ObjectId
                    MailboxGuid          = $r.MailboxGuid
                    MailboxResolvedName  = $r.MailboxResolvedName
                    MailboxOwnerUPN      = $r.MailboxOwnerUPN
                    MailboxOwnerSid      = $r.MailboxOwnerSid
                    MailboxOwnerMasterAccountSid = $r.MailboxOwnerMasterAccountSid
                    LogonType            = $r.LogonType
                    Operation            = $r.Operation
                    OrganizationId       = $r.OrganizationId
                }) | Out-Null
            } catch {
                # If flattening fails for a record, fall back to a minimal projection
                $flattened.Add([pscustomobject]@{
                    CreationDate    = $r.CreationDate
                    RecordType      = $r.RecordType
                    UserIds         = if ($r.UserIds) { ($r.UserIds -join '; ') } else { $null }
                    Operations      = if ($r.Operations) { ($r.Operations -join '; ') } else { $null }
                    Operation       = $r.Operation
                }) | Out-Null
            }
        }

        Write-Host "  Total unified audit log entries collected: $($flattened.Count)" -ForegroundColor Gray
        
        if ($flattened.Count -eq 0) {
            Write-Host "  No unified audit log entries found for the specified criteria." -ForegroundColor Yellow
            if ($RecordTypes -and $RecordTypes.Count -gt 0) {
                Write-Host "  RecordTypes queried: $($RecordTypes -join ', ')" -ForegroundColor Gray
            }
            if ($SelectedUsers -and $SelectedUsers.Count -gt 0) {
                Write-Host "  Users queried: $($SelectedUsers.Count)" -ForegroundColor Gray
            }
            Write-Host "  Date range: $($startDate.ToString('yyyy-MM-dd HH:mm:ss')) to $($endDate.ToString('yyyy-MM-dd HH:mm:ss'))" -ForegroundColor Gray
        }

        try {
            Set-UnifiedAuditLogPullCache -StartDate $startDate -EndDate $endDate -UsersKey $usersKey -PullAll:$pullAll -RecordTypes $reqTypes -Rows $flattened
        } catch {
            Write-Warning "UAL pull cache store failed (results still returned): $($_.Exception.Message)"
        }
        # Always return ArrayList. Callers that use @($result).Count throw "Argument types do not match" on List[object].
        return ,(ConvertTo-UalRowArrayList -Rows $flattened)
    } catch {
        $errorMsg = "Failed to collect unified audit logs: $($_.Exception.Message)"
        Write-Warning $errorMsg
        if ($StatusFile) { 
            "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] ERROR: $errorMsg" | Out-File -FilePath $StatusFile -Append -Encoding UTF8 
        }
        return ,(New-Object System.Collections.ArrayList)
    }
}

function Get-SignInLogErrorText {
    param($ErrorRecord)
    $parts = New-Object System.Collections.Generic.List[string]
    if ($ErrorRecord.Exception -and $ErrorRecord.Exception.Message) { [void]$parts.Add([string]$ErrorRecord.Exception.Message) }
    if ($ErrorRecord.ErrorDetails -and $ErrorRecord.ErrorDetails.Message) { [void]$parts.Add([string]$ErrorRecord.ErrorDetails.Message) }
    $inner = if ($ErrorRecord.Exception) { $ErrorRecord.Exception.InnerException } else { $null }
    while ($inner) {
        if ($inner.Message) { [void]$parts.Add([string]$inner.Message) }
        $inner = $inner.InnerException
    }
    return ($parts -join ' ')
}

function Test-SignInLogLicenseBlock {
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return $false }
    return [bool]($Text -match 'Authentication_RequestFromNonPremiumTenantOrB2CTenant|doesn.t have premium license|does not have a premium license|not included in this tenant license|Azure AD Premium P1|Entra ID P1')
}

function Test-UnifiedAuditSignInOperation {
    param([string]$Operation)
    if ([string]::IsNullOrWhiteSpace($Operation)) { return $false }
    return [bool]($Operation -match '(?i)^(UserLoggedIn|UserLoginFailed)$')
}

function Get-UnifiedAuditExtendedValue {
    param($Items, [string]$Name)
    foreach ($item in @($Items)) {
        if ($item -and [string]$item.Name -eq $Name -and $null -ne $item.Value) { return [string]$item.Value }
    }
    return ''
}

function ConvertTo-SignInLogFromUnifiedAudit {
    param($Row)
    if (-not $Row) { return $null }
    $op = [string]$Row.Operations
    if (-not $op) { $op = [string]$Row.Operation }
    if (-not (Test-UnifiedAuditSignInOperation $op)) { return $null }
    $ad = $null
    if ($Row.AuditData) {
        try {
            $ad = if ($Row.AuditData -is [string]) { $Row.AuditData | ConvertFrom-Json -ErrorAction Stop } else { $Row.AuditData }
        } catch { $ad = $null }
    }
    $created = $Row.CreationDate
    if ($created -is [datetime]) { $created = $created.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ') }
    if (-not $created -and $ad -and $ad.CreationTime) { $created = [string]$ad.CreationTime }
    $upn = ''
    if ($ad -and $ad.UserId) { $upn = [string]$ad.UserId }
    if (-not $upn) { $upn = [string]$Row.UserIds }
    $ip = ''
    if ($ad -and $ad.ClientIP) { $ip = [string]$ad.ClientIP }
    elseif ($ad -and $ad.ActorIpAddress) { $ip = [string]$ad.ActorIpAddress }
    $app = ''
    $client = ''
    $authMethod = ''
    $deviceId = ''
    $deviceSummary = ''
    if ($ad) {
        $app = Get-UnifiedAuditExtendedValue -Items $ad.ExtendedProperties -Name 'AppDisplayName'
        if (-not $app -and $ad.ApplicationId) { $app = [string]$ad.ApplicationId }
        $client = Get-UnifiedAuditExtendedValue -Items $ad.ExtendedProperties -Name 'RequestType'
        if (-not $client) { $client = Get-UnifiedAuditExtendedValue -Items $ad.ExtendedProperties -Name 'UserAgent' }
        if ($client.Length -gt 120) { $client = $client.Substring(0, 120) }
        $authMethod = Get-UnifiedAuditExtendedValue -Items $ad.ExtendedProperties -Name 'UserAuthenticationMethod'
        $deviceId = Get-UnifiedAuditExtendedValue -Items $ad.DeviceProperties -Name 'Id'
        if (-not $deviceId) { $deviceId = Get-UnifiedAuditExtendedValue -Items $ad.DeviceProperties -Name 'DeviceId' }
        $os = Get-UnifiedAuditExtendedValue -Items $ad.DeviceProperties -Name 'OS'
        $browser = Get-UnifiedAuditExtendedValue -Items $ad.DeviceProperties -Name 'Browser'
        $deviceSummary = (@($os, $browser) | Where-Object { $_ }) -join ', '
    }
    $result = if ($ad -and $ad.ResultStatus) { [string]$ad.ResultStatus } elseif ($op -match '(?i)Fail') { 'Failure' } else { 'Success' }
    $status = if ($result -match '^(?i)succ') { 'Success' } else { 'Failure' }
    $code = '0'
    if ($status -ne 'Success') {
        $code = if ($ad) { Get-UnifiedAuditExtendedValue -Items $ad.ExtendedProperties -Name 'ErrorNumber' } else { '' }
        if (-not $code) { $code = $result }
    }
    return [pscustomobject]@{
        CreatedDateTime = [string]$created
        UserPrincipalName = $upn
        UserId = if ($ad -and $ad.UserKey) { [string]$ad.UserKey } else { '' }
        AppDisplayName = $app
        ClientAppUsed = $client
        IPAddress = $ip
        Location = 'Unknown'
        CountryOrRegion = $null
        ResultStatusCode = $code
        ResultStatus = $status
        Status = $status
        DeviceId = $deviceId
        DeviceDetailJSON = $null
        DeviceIsCompliant = $null
        DeviceIsManaged = $null
        DeviceDetail = $deviceSummary
        ConditionalAccessStatus = 'Not Applied'
        ConditionalAccessPoliciesJSON = $null
        CAPolicyNames = ''
        CAPolicyResults = ''
        CAPolicyDetails = ''
        AuthenticationDetailsJSON = $null
        AuthMethods = $authMethod
        RiskLevelAggregated = $null
        RiskLevelDuringSignIn = $null
        RiskState = $null
        ResourceDisplayName = $app
        ResourceId = if ($ad -and $ad.ApplicationId) { [string]$ad.ApplicationId } else { '' }
        SignInSource = 'UnifiedAudit'
    }
}

function Get-UnifiedAuditSignInLogs {
    param(
        [int]$DaysBack = 7,
        [DateTime]$StartDate = [DateTime]::MinValue,
        [DateTime]$EndDate = [DateTime]::MinValue,
        [array]$SelectedUsers = @(),
        [string]$StatusFile = $null
    )
    # Prefer StsLogon (UserLoggedIn / UserLoginFailed). Keep AccountLogon for older tenants.
    $recordTypes = @('AzureActiveDirectoryStsLogon', 'AzureActiveDirectoryAccountLogon')
    $useDateRange = $StartDate -and $EndDate -and $StartDate -ne [DateTime]::MinValue -and $EndDate -ne [DateTime]::MinValue -and $EndDate -ge $StartDate
    $raw = if ($useDateRange) {
        Get-UnifiedAuditLogs -StartDate $StartDate -EndDate $EndDate -SelectedUsers $SelectedUsers -StatusFile $StatusFile -RecordTypes $recordTypes
    } else {
        Get-UnifiedAuditLogs -DaysBack $DaysBack -SelectedUsers $SelectedUsers -StatusFile $StatusFile -RecordTypes $recordTypes
    }
    $logs = New-Object System.Collections.ArrayList
    foreach ($row in $raw) {
        if (-not $row) { continue }
        $item = ConvertTo-SignInLogFromUnifiedAudit $row
        if ($item) { [void]$logs.Add($item) }
    }
    return ,$logs
}

function Add-UnifiedAuditSignInLogsToReport {
    <#
    .SYNOPSIS
        Preferred sign-in source: Exchange unified audit STS/account logons.
    .OUTPUTS
        $true when one or more sign-in rows were added; otherwise $false (caller may Graph-failback).
    #>
    param(
        $Report,
        [int]$DaysBack = 7,
        [DateTime]$StartDate = [DateTime]::MinValue,
        [DateTime]$EndDate = [DateTime]::MinValue,
        [array]$SelectedUsers = @(),
        [string]$StatusFile = $null
    )
    if (-not (Get-Command Search-UnifiedAuditLog -ErrorAction SilentlyContinue)) {
        return $false
    }
    $logs = Get-UnifiedAuditSignInLogs -DaysBack $DaysBack -StartDate $StartDate -EndDate $EndDate -SelectedUsers $SelectedUsers -StatusFile $StatusFile
    $Report.SignInLogs = $logs
    if ($logs -and $logs.Count -gt 0) {
        $Report.SignInLogsError = $null
        $Report.SignInLogsCoverageNote = 'Sign-in rows are from Exchange unified audit (AzureActiveDirectoryStsLogon / AccountLogon). Conditional access, risk, and device compliance fields are not available from this source.'
        Write-Host "Collected $($logs.Count) sign-in row(s) from unified audit (preferred)." -ForegroundColor Green
        return $true
    }
    return $false
}

function Write-SignInLicenseLimitedNotice {
    param(
        $Report,
        [string]$StatusFile = $null,
        [string]$Detail = ''
    )
    $portal = 'https://entra.microsoft.com/#view/Microsoft_AAD_IAM/ActiveDirectoryMenuBlade/~/SignIns'
    $Report.SignInLogsLicenseLimited = $true
    $Report.SignInLogsPortalUrl = $portal
    $notice = "SIGNIN_LICENSE_LIMITED: This tenant is not licensed for a full Microsoft Graph interactive sign-in export (Entra ID P1 or P2). Download sign-in logs from the Entra portal and add them to this pack: $portal"
    if ($Detail) { $notice = "$notice Detail: $Detail" }
    Write-Warning $notice
    if ($StatusFile) { Write-ExportStatusLine -StatusFile $StatusFile -Message $notice }
    if (-not $Report.SignInLogsCoverageNote -or $Report.SignInLogsCoverageNote -notmatch 'Entra portal') {
        $prefix = if ($Report.SignInLogsCoverageNote) { "$($Report.SignInLogsCoverageNote) " } else { '' }
        $Report.SignInLogsCoverageNote = "${prefix}Graph interactive sign-ins are unavailable on this license. Download them from the Entra portal ($portal) to supplement this pack."
    }
}

function Add-GraphSignInLogsToReport {
    param(
        $Report,
        [int]$DaysBack = 7,
        [DateTime]$StartDate = [DateTime]::MinValue,
        [DateTime]$EndDate = [DateTime]::MinValue,
        [array]$SelectedUsers = @(),
        [string]$StatusFile = $null
    )
    $useDateRange = $StartDate -and $EndDate -and $StartDate -ne [DateTime]::MinValue -and $EndDate -ne [DateTime]::MinValue -and $EndDate -ge $StartDate
    try {
        $Report.SignInLogs = if ($useDateRange) {
            Get-GraphSignInLogs -StartDate $StartDate -EndDate $EndDate -SelectedUsers $SelectedUsers
        } else {
            Get-GraphSignInLogs -DaysBack $DaysBack -SelectedUsers $SelectedUsers
        }
        if ($Report.SignInLogs -and $Report.SignInLogs.Count -gt 0) {
            $Report.SignInLogsError = $null
            $Report.SignInLogsCoverageNote = $null
            return $true
        }
        return $false
    } catch {
        $signInDetail = Get-SignInLogErrorText $_
        if (Test-SignInLogLicenseBlock $signInDetail) {
            $Report.SignInLogs = @()
            $Report.SignInLogsError = 'Sign-in logs are not included in this tenant license (Graph).'
            Write-SignInLicenseLimitedNotice -Report $Report -StatusFile $StatusFile -Detail $signInDetail
        } elseif ($signInDetail -like '*insufficient privileges*' -or $signInDetail -like '*permission*' -or $signInDetail -like '*access denied*' -or $signInDetail -like '*Forbidden*' -or $signInDetail -like '*AuditLog.Read.All*') {
            $Report.SignInLogs = @()
            $Report.SignInLogsError = 'Permission denied - requires AuditLog.Read.All'
        } else {
            $Report.SignInLogs = @()
            $Report.SignInLogsError = $signInDetail
        }
        return $false
    }
}

function Add-SignInLogsToReport {
    <#
    .SYNOPSIS
        Collect interactive Entra sign-in rows: Microsoft Graph first (portal-equivalent),
        Exchange unified audit failback when Graph is empty or unavailable.
    #>
    param(
        $Report,
        [int]$DaysBack = 7,
        [DateTime]$StartDate = [DateTime]::MinValue,
        [DateTime]$EndDate = [DateTime]::MinValue,
        [array]$SelectedUsers = @(),
        [string]$StatusFile = $null,
        [bool]$ExchangeAvailable = $false,
        [bool]$GraphAvailable = $false,
        [scriptblock]$ProgressCallback = $null
    )
    $Report.SignInLogs = @()
    $Report.SignInLogsError = $null
    $Report.SignInLogsCoverageNote = $null

    $graphTried = $false
    if ($GraphAvailable) {
        $graphTried = $true
        $msg = 'Collecting interactive Entra sign-in logs from Microsoft Graph...'
        Write-Host $msg -ForegroundColor Cyan
        if ($StatusFile) { Write-ExportStatusLine -StatusFile $StatusFile -Message $msg }
        if ($ProgressCallback) { try { & $ProgressCallback $msg } catch {} }
        if (Add-GraphSignInLogsToReport -Report $Report -DaysBack $DaysBack -StartDate $StartDate -EndDate $EndDate -SelectedUsers $SelectedUsers -StatusFile $StatusFile) {
            return
        }
        Write-Host 'Graph returned no interactive sign-in rows. Falling back to Exchange unified audit...' -ForegroundColor Yellow
        if ($StatusFile) { Write-ExportStatusLine -StatusFile $StatusFile -Message 'Graph returned no interactive sign-in rows. Falling back to Exchange unified audit.' }
    }

    if ($ExchangeAvailable -and (Get-Command Search-UnifiedAuditLog -ErrorAction SilentlyContinue)) {
        $msg = if ($graphTried) {
            'Collecting sign-in logs from Exchange unified audit (failback)...'
        } else {
            'Collecting sign-in logs from Exchange unified audit (Microsoft Graph unavailable)...'
        }
        Write-Host $msg -ForegroundColor Cyan
        if ($StatusFile) { Write-ExportStatusLine -StatusFile $StatusFile -Message $msg }
        if ($ProgressCallback) { try { & $ProgressCallback $msg } catch {} }
        $graphError = $Report.SignInLogsError
        if (Add-UnifiedAuditSignInLogsToReport -Report $Report -DaysBack $DaysBack -StartDate $StartDate -EndDate $EndDate -SelectedUsers $SelectedUsers -StatusFile $StatusFile) {
            if ($Report.SignInLogsLicenseLimited) {
                Write-SignInLicenseLimitedNotice -Report $Report -StatusFile $StatusFile -Detail $graphError
            } elseif ($graphTried -and $graphError) {
                $Report.SignInLogsCoverageNote = "UAL failback after Graph: $graphError. $($Report.SignInLogsCoverageNote)"
            }
            return
        }
        if ($graphTried -and $graphError) {
            $Report.SignInLogsError = "Graph returned no interactive sign-in rows ($graphError). Unified audit also returned none."
        }
        return
    }

    if (-not $ExchangeAvailable -and -not $GraphAvailable) {
        $Report.SignInLogsError = 'Sign-in logs require Microsoft Graph (preferred) or Exchange Online unified audit.'
    } elseif ($graphTried) {
        $Report.SignInLogsError = 'Microsoft Graph returned no interactive sign-in events, and Exchange unified audit was not available for failback.'
    } else {
        $Report.SignInLogsError = 'Microsoft Graph is not available for interactive sign-in collection, and Exchange unified audit was not available for failback.'
    }
}

function Get-GraphSignInLogs {
    param(
        [Parameter(Mandatory=$false)]
        [int]$DaysBack = 7,
        [Parameter(Mandatory=$false)]
        [DateTime]$StartDate = [DateTime]::MinValue,
        [Parameter(Mandatory=$false)]
        [DateTime]$EndDate = [DateTime]::MinValue,
        [Parameter(Mandatory=$false)]
        [array]$SelectedUsers = @()
    )
    
    try {
        $win = Get-ExportUtcDateWindow -DaysBack $DaysBack -StartDate $StartDate -EndDate $EndDate
        $startDate = $win.StartUtc
        $daysSpan = $win.DaysSpan
        $startIso = $win.StartIso
        $endIso = $win.EndIso
        $fmt = "yyyy-MM-dd"
        Write-Host ("Collecting sign-in logs ({0} to {1})..." -f $win.StartLocal.ToString($fmt), $win.EndLocal.ToString($fmt)) -ForegroundColor Yellow
        
        # Check if Microsoft Graph is connected
        if (-not (Test-GraphSessionAvailable)) {
            Write-Warning "Microsoft Graph not connected. Cannot collect sign-in logs."
            throw 'Microsoft Graph is not connected. Sign-in logs require an active Graph session (interactive auth or valid access token) in this runspace.'
        }
        
        # Free tenants are limited to 7 days, Premium tenants can go up to 30 days
        if ($daysSpan -gt 7) {
            Write-Host "  Note: Retrieving more than 7 days requires Azure AD Premium license." -ForegroundColor Cyan
        }
        
        $allLogs = New-Object System.Collections.ArrayList
        # Closed Start-End window. Explicit interactive filter matches Entra portal "Interactive user sign-ins".
        $filter = "createdDateTime ge $startIso and createdDateTime le $endIso and isInteractive eq true"
        
        # If specific users are selected, filter by user IDs (per-user mode)
        # If no users selected, collect all sign-in logs (all-users mode)
        $userIdToUpn = @{}
        if ($SelectedUsers -and $SelectedUsers.Count -gt 0) {
            Write-Host "  Per-user mode: Filtering interactive sign-in logs for $($SelectedUsers.Count) selected user(s)..." -ForegroundColor Cyan
            
            $userIds = @()
            foreach ($u in $SelectedUsers) {
                $upn = if ($u -is [string]) { $u } elseif ($u.UserPrincipalName) { $u.UserPrincipalName } else { continue }
                if ([string]::IsNullOrWhiteSpace($upn)) { continue }
                try {
                    $user = Get-MgUserCompat -UserId $upn -Property Id -ErrorAction Stop
                    if ($user -and $user.Id) {
                        $userIds += $user.Id
                        $userIdToUpn[$user.Id] = $upn
                        Write-Host "  Resolved: $upn -> $($user.Id)" -ForegroundColor Gray
                    }
                } catch {
                    Write-Warning "  Could not resolve user ID for $upn : $($_.Exception.Message)"
                }
            }
            
            if ($userIds.Count -gt 0) {
                # Build filter with user IDs (OR condition) for server-side filtering
                $userIdFilters = $userIds | ForEach-Object { "userId eq '$_'" }
                $userFilter = "(" + ($userIdFilters -join " or ") + ")"
                $filter = "$filter and $userFilter"
                Write-Host "  Server-side filtering: Querying interactive sign-in logs for $($userIds.Count) user ID(s)..." -ForegroundColor Cyan
            } else {
                Write-Warning "  No valid user IDs found for selected users. Falling back to all-users mode."
            }
        } else {
            Write-Host "  All-users mode: Collecting interactive Entra sign-in logs for ALL users..." -ForegroundColor Cyan
        }
        
        Write-Host "  Querying Microsoft Graph API for interactive sign-in logs..." -ForegroundColor Cyan
        
        try {
            $signIns = @()
            if (Test-GraphRestBearerToken) {
                $uri = 'https://graph.microsoft.com/v1.0/auditLogs/signIns?$filter=' + [Uri]::EscapeDataString($filter) + '&$top=999'
                $signIns = Invoke-GraphRestPaged -Uri $uri -Headers @{ ConsistencyLevel = 'eventual' }
                Write-Host "  Retrieved $($signIns.Count) interactive sign-in log entries (Graph REST)" -ForegroundColor Green
            } else {
            # Attempt to retrieve sign-in logs
            # appliedConditionalAccessPolicies should be included by default with AuditLog.Read.All permission
            $signIns = Get-MgAuditLogSignIn -Filter $filter -All -ErrorAction Stop
            }
            
            if ($signIns) {
                if (-not (Test-GraphRestBearerToken)) {
                Write-Host "  Retrieved $($signIns.Count) sign-in log entries" -ForegroundColor Green
                }
                
                $signInUpnCache = @{}
                # Load CA policies once (avoids per-sign-in Get-MgIdentityConditionalAccessPolicy N+1)
                $caPolicyNameById = @{}
                try {
                    if (Get-Command Get-MgIdentityConditionalAccessPolicy -ErrorAction SilentlyContinue) {
                        foreach ($p in @(Get-MgIdentityConditionalAccessPolicy -All -ErrorAction SilentlyContinue)) {
                            if ($p.Id) { $caPolicyNameById[[string]$p.Id] = [string]$p.DisplayName }
                        }
                    } else {
                        $caResp = Invoke-MgGraphRequestCompat -Method GET -Uri 'https://graph.microsoft.com/v1.0/identity/conditionalAccess/policies?$top=999' -ErrorAction SilentlyContinue
                        foreach ($p in @($caResp.value)) {
                            if ($p.id) { $caPolicyNameById[[string]$p.id] = [string]$p.displayName }
                        }
                    }
                    if ($caPolicyNameById.Count -gt 0) {
                        Write-Host ("  Cached {0} Conditional Access policy name(s) for sign-in enrichment" -f $caPolicyNameById.Count) -ForegroundColor Gray
                    }
                } catch { }
                # Flatten sign-in logs for easier export with all enhanced fields
                foreach ($signIn in $signIns) {
                    try {
                        # Extract Status information
                        $resultStatusCode = $null
                        $resultStatus = "Unknown"
                        $statusObj = if ($signIn.Status) { $signIn.Status } elseif ($signIn.status) { $signIn.status } else { $null }
                        if ($statusObj) {
                            $resultStatusCode = if ($statusObj.ErrorCode -ne $null) { $statusObj.ErrorCode } else { $statusObj.errorCode }
                            if ($resultStatusCode -eq 0) {
                                $resultStatus = "Success"
                            } elseif ($statusObj.FailureReason) {
                                $resultStatus = $statusObj.FailureReason
                            } elseif ($statusObj.failureReason) {
                                $resultStatus = $statusObj.failureReason
                            } elseif ($statusObj.AdditionalDetails) {
                                $resultStatus = $statusObj.AdditionalDetails
                            } elseif ($statusObj.additionalDetails) {
                                $resultStatus = $statusObj.additionalDetails
                            } else {
                                $resultStatus = "Failure (Code: $resultStatusCode)"
                            }
                        }
                        
                        # Extract DeviceDetail information
                        $deviceId = $null
                        $deviceDetailJSON = $null
                        $deviceIsCompliant = $null
                        $deviceIsManaged = $null
                        $deviceDetailSummary = "Unknown"
                        $deviceDetailObj = if ($signIn.DeviceDetail) { $signIn.DeviceDetail } elseif ($signIn.deviceDetail) { $signIn.deviceDetail } else { $null }
                        if ($deviceDetailObj) {
                            $deviceId = if ($deviceDetailObj.DeviceId) { $deviceDetailObj.DeviceId } else { $deviceDetailObj.deviceId }
                            $deviceIsCompliant = if ($null -ne $deviceDetailObj.IsCompliant) { $deviceDetailObj.IsCompliant } else { $deviceDetailObj.isCompliant }
                            $deviceIsManaged = if ($null -ne $deviceDetailObj.IsManaged) { $deviceDetailObj.IsManaged } else { $deviceDetailObj.isManaged }
                            try {
                                $deviceDetailJSON = $deviceDetailObj | ConvertTo-Json -Depth 10 -Compress
                            } catch {
                                $deviceDetailJSON = "Error serializing DeviceDetail"
                            }
                            $deviceParts = [System.Collections.ArrayList]::new()
                            $browser = if ($deviceDetailObj.Browser) { $deviceDetailObj.Browser } else { $deviceDetailObj.browser }
                            $os = if ($deviceDetailObj.OperatingSystem) { $deviceDetailObj.OperatingSystem } else { $deviceDetailObj.operatingSystem }
                            if ($browser) { [void]$deviceParts.Add($browser) }
                            if ($os) { [void]$deviceParts.Add($os) }
                            if ($deviceParts.Count -gt 0) { $deviceDetailSummary = $deviceParts -join " / " }
                        }
                        
                        # Extract Conditional Access Policies
                        $conditionalAccessPoliciesJSON = $null
                        $caPolicyNames = [System.Collections.ArrayList]::new()
                        $caPolicyResults = [System.Collections.ArrayList]::new()
                        $caPolicyDetails = [System.Collections.ArrayList]::new()  # For detailed policy info
                        
                        # Helper function to safely get property value
                        $getProperty = {
                            param($obj, $propNames)
                            foreach ($propName in $propNames) {
                                if ($obj.PSObject.Properties[$propName]) {
                                    return $obj.PSObject.Properties[$propName].Value
                                }
                            }
                            return $null
                        }
                        
                        # Check for ConditionalAccessPolicies in multiple ways
                        # Try appliedConditionalAccessPolicies first (the correct property name per Microsoft Graph API)
                        $caPolicies = $null
                        
                        # Try appliedConditionalAccessPolicies first (correct property name)
                        if ($signIn.AppliedConditionalAccessPolicies) {
                            $caPolicies = $signIn.AppliedConditionalAccessPolicies
                        } elseif ($signIn.appliedConditionalAccessPolicies) {
                            $caPolicies = $signIn.appliedConditionalAccessPolicies
                        } elseif ($signIn.PSObject.Properties['AppliedConditionalAccessPolicies']) {
                            $caPolicies = $signIn.PSObject.Properties['AppliedConditionalAccessPolicies'].Value
                        } elseif ($signIn.PSObject.Properties['appliedConditionalAccessPolicies']) {
                            $caPolicies = $signIn.PSObject.Properties['appliedConditionalAccessPolicies'].Value
                        } elseif ($signIn.AdditionalProperties -and $signIn.AdditionalProperties['appliedConditionalAccessPolicies']) {
                            $caPolicies = $signIn.AdditionalProperties['appliedConditionalAccessPolicies']
                        } elseif ($signIn.AdditionalProperties -and $signIn.AdditionalProperties.ContainsKey('appliedConditionalAccessPolicies')) {
                            $caPolicies = $signIn.AdditionalProperties['appliedConditionalAccessPolicies']
                        } elseif ($signIn.ConditionalAccessPolicies) {
                            $caPolicies = $signIn.ConditionalAccessPolicies
                        } elseif ($signIn.conditionalAccessPolicies) {
                            $caPolicies = $signIn.conditionalAccessPolicies
                        } elseif ($signIn.PSObject.Properties['ConditionalAccessPolicies']) {
                            $caPolicies = $signIn.PSObject.Properties['ConditionalAccessPolicies'].Value
                        } elseif ($signIn.PSObject.Properties['conditionalAccessPolicies']) {
                            $caPolicies = $signIn.PSObject.Properties['conditionalAccessPolicies'].Value
                        } elseif ($signIn.AdditionalProperties -and $signIn.AdditionalProperties['conditionalAccessPolicies']) {
                            $caPolicies = $signIn.AdditionalProperties['conditionalAccessPolicies']
                        }
                        
                        if ($caPolicies) {
                            # Handle array or single object
                            if ($caPolicies -is [Array]) {
                                $policyArray = $caPolicies
                            } elseif ($caPolicies.Count) {
                                $policyArray = @($caPolicies)
                            } else {
                                $policyArray = @($caPolicies)
                            }
                            
                            if ($policyArray.Count -gt 0) {
                                try {
                                    $conditionalAccessPoliciesJSON = $policyArray | ConvertTo-Json -Depth 10 -Compress
                                    foreach ($policy in $policyArray) {
                                        # Get policy name - appliedConditionalAccessPolicies uses 'id' and 'displayName'
                                        $policyName = & $getProperty $policy @('DisplayName', 'displayName', 'name', 'Name')
                                        
                                        # Get policy result - appliedConditionalAccessPolicies uses 'result'
                                        $policyResult = & $getProperty $policy @('Result', 'result', 'outcome', 'Outcome')
                                        
                                        # Get policy ID - appliedConditionalAccessPolicies uses 'id'
                                        $policyId = & $getProperty $policy @('Id', 'id', 'policyId', 'PolicyId')
                                        
                                        # Get applied grant controls (what was enforced)
                                        $appliedGrantControls = & $getProperty $policy @('AppliedGrantControls', 'appliedGrantControls', 'GrantControls', 'grantControls')
                                        
                                        # Get conditions that triggered (if available)
                                        $conditions = & $getProperty $policy @('Conditions', 'conditions')
                                        
                                        # If still no name, resolve from the one-time CA policy cache
                                        if (-not $policyName -and $policyId -and $caPolicyNameById.ContainsKey([string]$policyId)) {
                                            $policyName = $caPolicyNameById[[string]$policyId]
                                        }
                                        
                                        # If we have a policy ID but no name, use the ID as fallback
                                        if (-not $policyName -and $policyId) {
                                            $policyName = "Policy ID: $policyId"
                                        }
                                        
                                        # Only add if we have a policy identifier (name or ID)
                                        if ($policyName -or $policyId) {
                                            if ($policyName) {
                                                [void]$caPolicyNames.Add($policyName)
                                            } else {
                                                [void]$caPolicyNames.Add($policyId)
                                            }
                                            
                                            # Format result for readability
                                            if ($policyResult) {
                                                $resultText = $policyResult.ToString()
                                                # Normalize result values
                                                if ($resultText -eq "failure" -or $resultText -eq "Failure" -or $resultText -eq "0") {
                                                    $resultText = "Failed"
                                                } elseif ($resultText -eq "success" -or $resultText -eq "Success" -or $resultText -eq "1") {
                                                    $resultText = "Success"
                                                } elseif ($resultText -eq "notApplied" -or $resultText -eq "NotApplied" -or $resultText -eq "2") {
                                                    $resultText = "Not Applied"
                                                }
                                                [void]$caPolicyResults.Add($resultText)
                                                
                                                # Create detailed entry for blocked policies
                                                $detailParts = [System.Collections.ArrayList]::new()
                                                [void]$detailParts.Add($policyName)
                                                if ($resultText -eq "Failed") {
                                                    [void]$detailParts.Add("(BLOCKED)")
                                                } else {
                                                    [void]$detailParts.Add("($resultText)")
                                                }
                                                
                                                # Add grant controls info if available
                                                if ($appliedGrantControls) {
                                                    $grantControlsStr = $null
                                                    if ($appliedGrantControls -is [Array]) {
                                                        $grantControlsStr = $appliedGrantControls -join ", "
                                                    } elseif ($appliedGrantControls.PSObject.Properties['builtInControls']) {
                                                        $grantControlsStr = $appliedGrantControls.builtInControls -join ", "
                                                    } elseif ($appliedGrantControls.PSObject.Properties['BuiltInControls']) {
                                                        $grantControlsStr = $appliedGrantControls.BuiltInControls -join ", "
                                                    }
                                                    if ($grantControlsStr) {
                                                        [void]$detailParts.Add("[$grantControlsStr]")
                                                    }
                                                }
                                                
                                                [void]$caPolicyDetails.Add($($detailParts -join " "))
                                            } else {
                                                [void]$caPolicyResults.Add("Unknown")
                                                [void]$caPolicyDetails.Add($policyName)
                                            }
                                        }
                                    }
                                } catch {
                                    $conditionalAccessPoliciesJSON = "Error serializing ConditionalAccessPolicies: $($_.Exception.Message)"
                                }
                            }
                        }
                        
                        # Extract Authentication Details
                        $authenticationDetailsJSON = $null
                        $authMethods = [System.Collections.ArrayList]::new()
                        $authDetailsObj = if ($signIn.AuthenticationDetails) { $signIn.AuthenticationDetails } elseif ($signIn.authenticationDetails) { $signIn.authenticationDetails } else { $null }
                        if ($authDetailsObj -and @($authDetailsObj).Count -gt 0) {
                            try {
                                $authenticationDetailsJSON = $authDetailsObj | ConvertTo-Json -Depth 10 -Compress
                                foreach ($authDetail in @($authDetailsObj)) {
                                    $method = if ($authDetail.AuthenticationMethod) { $authDetail.AuthenticationMethod } elseif ($authDetail.authenticationMethod) { $authDetail.authenticationMethod } elseif ($authDetail.AuthenticationMethodDetail) { $authDetail.AuthenticationMethodDetail } elseif ($authDetail.authenticationMethodDetail) { $authDetail.authenticationMethodDetail } else { $null }
                                    if ($method) { [void]$authMethods.Add($method) }
                                }
                            } catch {
                                $authenticationDetailsJSON = "Error serializing AuthenticationDetails"
                            }
                        }
                        
                        $resolvedSignInUpn = 'Unknown'
                        if ($signIn.PSObject.Properties['UserPrincipalName'] -and -not [string]::IsNullOrWhiteSpace($signIn.UserPrincipalName)) {
                            $resolvedSignInUpn = $signIn.UserPrincipalName
                        } elseif ($signIn.userPrincipalName) {
                            $resolvedSignInUpn = $signIn.userPrincipalName
                        } elseif ($signIn.UserId) {
                            if ($userIdToUpn.ContainsKey($signIn.UserId)) {
                                $resolvedSignInUpn = $userIdToUpn[$signIn.UserId]
                            } elseif (-not $signInUpnCache.ContainsKey($signIn.UserId)) {
                                try {
                                    $user = Get-MgUserCompat -UserId $signIn.UserId -Property UserPrincipalName -ErrorAction SilentlyContinue
                                    $signInUpnCache[$signIn.UserId] = if ($user -and $user.UserPrincipalName) { $user.UserPrincipalName } else { $signIn.UserId }
                                } catch {
                                    $signInUpnCache[$signIn.UserId] = $signIn.UserId
                                }
                            }
                            $resolvedSignInUpn = $signInUpnCache[$signIn.UserId]
                        }

                        $siProp = {
                            param($obj, [string[]]$names)
                            foreach ($n in $names) {
                                $p = $obj.PSObject.Properties[$n]
                                if ($p -and $null -ne $p.Value -and -not [string]::IsNullOrWhiteSpace([string]$p.Value)) { return $p.Value }
                            }
                            return $null
                        }
                        $locObj = if ($signIn.Location) { $signIn.Location } elseif ($signIn.location) { $signIn.location } else { $null }
                        $logEntry = [PSCustomObject]@{
                            CreatedDateTime = & $siProp $signIn @('CreatedDateTime', 'createdDateTime')
                            UserPrincipalName = $resolvedSignInUpn
                            UserId = & $siProp $signIn @('UserId', 'userId')
                            AppDisplayName = & $siProp $signIn @('AppDisplayName', 'appDisplayName')
                            AppId = & $siProp $signIn @('AppId', 'appId')
                            ClientAppUsed = & $siProp $signIn @('ClientAppUsed', 'clientAppUsed')
                            IPAddress = & $siProp $signIn @('IpAddress', 'ipAddress', 'IPAddress')
                            CorrelationId = & $siProp $signIn @('CorrelationId', 'correlationId')
                            RequestId = & $siProp $signIn @('Id', 'id')
                            IsInteractive = $(
                                $iv = & $siProp $signIn @('IsInteractive', 'isInteractive')
                                if ($null -eq $iv -or [string]::IsNullOrWhiteSpace([string]$iv)) { $true } else { [bool]$iv }
                            )
                            Location = if ($locObj) {
                                $locParts = [System.Collections.ArrayList]::new()
                                $city = & $siProp $locObj @('City', 'city')
                                $state = & $siProp $locObj @('State', 'state')
                                $country = & $siProp $locObj @('CountryOrRegion', 'countryOrRegion')
                                if ($city) { [void]$locParts.Add($city) }
                                if ($state) { [void]$locParts.Add($state) }
                                if ($country) { [void]$locParts.Add($country) }
                                if ($locParts.Count -gt 0) { $locParts -join ", " } else { "Unknown" }
                            } else { "Unknown" }
                            CountryOrRegion = if ($locObj) { & $siProp $locObj @('CountryOrRegion', 'countryOrRegion') } else { $null }
                            ResultStatusCode = $resultStatusCode
                            ResultStatus = $resultStatus
                            Status = $resultStatus  # Keep for backward compatibility
                            DeviceId = $deviceId
                            DeviceDetailJSON = $deviceDetailJSON
                            DeviceIsCompliant = $deviceIsCompliant
                            DeviceIsManaged = $deviceIsManaged
                            DeviceDetail = $deviceDetailSummary
                            ConditionalAccessStatus = $(
                                $cas = & $siProp $signIn @('ConditionalAccessStatus', 'conditionalAccessStatus')
                                if ($cas) { $cas } else { "Not Applied" }
                            )
                            ConditionalAccessPoliciesJSON = $conditionalAccessPoliciesJSON
                            CAPolicyNames = $caPolicyNames -join "; "
                            CAPolicyResults = $caPolicyResults -join "; "
                            CAPolicyDetails = $caPolicyDetails -join "; "
                            AuthenticationDetailsJSON = $authenticationDetailsJSON
                            AuthMethods = $authMethods -join "; "
                            RiskLevelAggregated = & $siProp $signIn @('RiskLevelAggregated', 'riskLevelAggregated')
                            RiskLevelDuringSignIn = & $siProp $signIn @('RiskLevelDuringSignIn', 'riskLevelDuringSignIn')
                            RiskState = & $siProp $signIn @('RiskState', 'riskState')
                            ResourceDisplayName = & $siProp $signIn @('ResourceDisplayName', 'resourceDisplayName')
                            ResourceId = & $siProp $signIn @('ResourceId', 'resourceId')
                        }
                        [void]$allLogs.Add($logEntry)
                    } catch {
                        Write-Warning "  Error processing sign-in log entry: $($_.Exception.Message)"
                    }
                }
            } else {
                Write-Host "  No sign-in logs found for the specified time range" -ForegroundColor Yellow
            }
        } catch {
            $errorMsg = Get-SignInLogErrorText $_
            if (Test-SignInLogLicenseBlock $errorMsg) {
                throw 'Sign-in logs are not included in this tenant license.'
            } elseif ($errorMsg -like "*insufficient privileges*" -or $errorMsg -like "*permission*" -or $errorMsg -like "*access denied*" -or $errorMsg -like "*Forbidden*") {
                Write-Warning "Permission denied: Sign-in logs require 'AuditLog.Read.All' permission."
                throw "Permission denied - requires AuditLog.Read.All permission"
            } else {
                Write-Error "Failed to retrieve sign-in logs: $errorMsg"
                throw
            }
        }
        
        Write-Host "  Total sign-in log entries collected: $($allLogs.Count)" -ForegroundColor Gray
        
        return [System.Collections.ArrayList]$allLogs
    } catch {
        # Must propagate: callers use try/catch to set SignInLogsError and write SignInLogs*_Error.txt.
        # Returning @() here hid permission, licensing, and Graph connection failures as "no data".
        Write-Error "Failed to collect sign-in logs: $($_.Exception.Message)"
        throw
    }
}

function Get-IntuneDeviceComplianceRecords {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory=$false)]
        [array]$SelectedUsers = @(),
        [Parameter(Mandatory=$false)]
        [string[]]$DeviceIds = @()
    )
    
    try {
        Write-Host "Collecting Intune device compliance records..." -ForegroundColor Cyan
        
        # Check if EntraInvestigator module is available
        if (-not (Get-Command Get-IntuneDeviceRecords -ErrorAction SilentlyContinue)) {
            $errorMsg = "Get-IntuneDeviceRecords function not available. Intune device export requires EntraInvestigator module. Please ensure the module is imported."
            Write-Warning $errorMsg
            Write-Host "  Attempting to import EntraInvestigator module..." -ForegroundColor Yellow
            try {
                $modulePath = Join-Path $PSScriptRoot "EntraInvestigator.psm1"
                if (Test-Path $modulePath) {
                    Import-Module $modulePath -Force -ErrorAction Stop
                    Write-Host "  EntraInvestigator module imported successfully" -ForegroundColor Green
                } else {
                    throw "EntraInvestigator.psm1 not found at $modulePath. Intune device export requires this module."
                }
            } catch {
                throw "Failed to import EntraInvestigator module: $($_.Exception.Message). Intune device export requires DeviceManagementManagedDevices.Read.All permission and Intune license."
            }
        }
        
        # Get user UPNs from SelectedUsers if provided
        $userUpns = @()
        if ($SelectedUsers -and $SelectedUsers.Count -gt 0) {
            foreach ($user in $SelectedUsers) {
                if ($user -is [string]) {
                    $userUpns += $user
                } elseif ($user.UserPrincipalName) {
                    $userUpns += $user.UserPrincipalName
                } elseif ($user.PSObject.Properties['UserPrincipalName']) {
                    $userUpns += $user.UserPrincipalName
                }
            }
        }
        
        # Call Get-IntuneDeviceRecords
        # IMPORTANT: Always query ALL Intune devices regardless of user filtering
        # Device compliance data is valuable even if devices aren't assigned to selected users
        # The UserPrincipalName column will show which user each device belongs to
        if ($userUpns.Count -gt 0) {
            Write-Host "  Note: Querying all Intune devices (user filtering does not limit device export)" -ForegroundColor Gray
            Write-Host "  Selected users: $($userUpns -join ', ')" -ForegroundColor Gray
        }
        
        # Always query all devices - don't filter by user for Intune device export
        # DeviceIds from sign-in logs are still used if available
        $devices = Get-IntuneDeviceRecords -UserPrincipalNames @() -DeviceIds $DeviceIds
        
        if ($devices -and $devices.Count -gt 0) {
            Write-Host "  Retrieved $($devices.Count) Intune device record(s)" -ForegroundColor Green
            
            # Flatten device records for export
            $flattenedDevices = @()
            foreach ($device in $devices) {
                try {
                    $deviceRecord = [PSCustomObject]@{
                        DeviceId = $device.DeviceId
                        DeviceName = $device.DeviceName
                        UserId = $device.UserId
                        UserPrincipalName = $device.UserPrincipalName
                        ComplianceState = $device.ComplianceState
                        IsCompliant = $device.IsCompliant
                        LastSyncDateTime = $device.LastSyncDateTime
                        LastCheckInTime = $device.LastCheckInTime
                        EnrolledDateTime = $device.EnrolledDateTime
                        OperatingSystem = $device.OperatingSystem
                        OSVersion = $device.OSVersion
                        ManagementState = $device.ManagementState
                        IsManaged = $device.IsManaged
                        DeviceType = $device.DeviceType
                        Ownership = $device.Ownership
                        CompliancePoliciesJSON = $device.CompliancePoliciesJSON
                    }
                    $flattenedDevices += $deviceRecord
                } catch {
                    Write-Warning "  Error processing device record: $($_.Exception.Message)"
                }
            }
            
            return [System.Collections.ArrayList]$flattenedDevices
        } else {
            if ($userUpns.Count -gt 0) {
                Write-Host "  No Intune device records found for selected user(s): $($userUpns -join ', ')" -ForegroundColor Yellow
                Write-Host "  Note: If devices exist in Intune, they may not be assigned to these users, or user filtering may need adjustment" -ForegroundColor Gray
            } else {
                Write-Host "  No Intune device records found (no devices enrolled or Intune not configured)" -ForegroundColor Yellow
            }
            return @()
        }
        
    } catch {
        Write-Warning "Failed to collect Intune device compliance records: $($_.Exception.Message)"
        throw
    }
}

function Get-MailboxForwardingAndDelegation {
    param(
        [Parameter(Mandatory=$false)]
        [array]$SelectedUsers = @(),
        # When false (default), only inspect mailboxes owned by SelectedUsers (fast path for investigations).
        # When true, also scan the tenant for other mailboxes where selected users are forward/delegate targets.
        [Parameter(Mandatory=$false)]
        [bool]$IncludeTenantWideDelegateHunt = $false
    )
    
    try {
        Write-Host "Collecting mailbox forwarding and delegation settings..." -ForegroundColor Yellow

        $mailboxes = @()
        $selectedUserSet = @{}  # For quick lookup of selected users
        
        # If SelectedUsers provided, query owned mailboxes; optionally hunt tenant-wide for inbound delegates/forwards
        if ($SelectedUsers -and $SelectedUsers.Count -gt 0) {
            # Build set of selected user UPNs for quick lookup
            foreach ($user in $SelectedUsers) {
                $upn = if ($user -is [string]) { $user } elseif ($user.UserPrincipalName) { $user.UserPrincipalName } else { continue }
                $selectedUserSet[$upn.ToLower()] = $upn
            }
            
            if ($IncludeTenantWideDelegateHunt) {
                Write-Host "  User filtering: owned mailboxes + tenant-wide delegate/forward hunt (slow on large tenants)..." -ForegroundColor Cyan
            } else {
                Write-Host "  User filtering: owned mailboxes only (set IncludeTenantWideDelegateHunt for full tenant hunt)..." -ForegroundColor Cyan
            }
            
            # First, get mailboxes owned by selected users
            foreach ($user in $SelectedUsers) {
                $upn = if ($user -is [string]) { $user } elseif ($user.UserPrincipalName) { $user.UserPrincipalName } else { continue }
                try {
                    $mbx = Get-Mailbox -Identity $upn -ErrorAction Stop
                    if ($mbx) { $mailboxes += $mbx }
                } catch {
                    Write-Warning "Mailbox not found for ${upn}: $($_.Exception.Message)"
                }
            }
            
            # Optional: get ALL mailboxes to check for delegates/forwarding that match selected users
            if ($IncludeTenantWideDelegateHunt) {
            try {
                # Pre-build hashtable of existing mailbox UPNs for O(1) lookup instead of O(n) nested loop
                $existingMailboxUpns = @{}
                foreach ($existingMbx in $mailboxes) {
                    $existingUpn = if ($existingMbx.UserPrincipalName) { $existingMbx.UserPrincipalName } else { $existingMbx.PrimarySmtpAddress }
                    $existingMailboxUpns[$existingUpn] = $true
                }
                
                $allMailboxes = Get-Mailbox -ResultSize Unlimited -RecipientTypeDetails UserMailbox,SharedMailbox -ErrorAction Stop
                foreach ($mbx in $allMailboxes) {
                    $mbxUpn = if ($mbx.UserPrincipalName) { $mbx.UserPrincipalName } else { $mbx.PrimarySmtpAddress }
                    # Skip if already added (owned by selected user) - O(1) lookup instead of O(n) loop
                    if ($existingMailboxUpns.ContainsKey($mbxUpn)) {
                        continue
                    }
                    
                    # Check if this mailbox has forwarding or delegates matching selected users
                    $hasRelevantForwarding = $false
                    $hasRelevantDelegates = $false
                    
                    # Check forwarding addresses
                    if ($mbx.ForwardingAddress) {
                        $forwardingStr = $mbx.ForwardingAddress.ToString().ToLower()
                        foreach ($selectedUpn in $selectedUserSet.Values) {
                            if ($forwardingStr -like "*$($selectedUpn.ToLower())*") {
                                $hasRelevantForwarding = $true
                                break
                            }
                        }
                    }
                    if ($mbx.ForwardingSmtpAddress) {
                        $forwardingStr = $mbx.ForwardingSmtpAddress.ToLower()
                        foreach ($selectedUpn in $selectedUserSet.Values) {
                            if ($forwardingStr -like "*$($selectedUpn.ToLower())*") {
                                $hasRelevantForwarding = $true
                                break
                            }
                        }
                    }
                    
                    # Check delegates (permissions)
                    try {
                        $permissions = Get-MailboxPermission -Identity $mbxUpn -ErrorAction SilentlyContinue |
                                       Where-Object { $_.User -notlike "*NT AUTHORITY*" -and $_.User -notlike "*S-1-*" -and $_.IsInherited -eq $false }
                        
                        foreach ($perm in $permissions) {
                            $permUser = $perm.User.ToString().ToLower()
                            foreach ($selectedUpn in $selectedUserSet.Values) {
                                if ($permUser -like "*$($selectedUpn.ToLower())*") {
                                    $hasRelevantDelegates = $true
                                    break
                                }
                            }
                            if ($hasRelevantDelegates) { break }
                        }
                    } catch {}
                    
                    # Check Send-On-Behalf
                    try {
                        if ($mbx.GrantSendOnBehalfTo -and $mbx.GrantSendOnBehalfTo.Count -gt 0) {
                            foreach ($delegate in $mbx.GrantSendOnBehalfTo) {
                                $delegateStr = $delegate.ToString().ToLower()
                                foreach ($selectedUpn in $selectedUserSet.Values) {
                                    if ($delegateStr -like "*$($selectedUpn.ToLower())*") {
                                        $hasRelevantDelegates = $true
                                        break
                                    }
                                }
                                if ($hasRelevantDelegates) { break }
                            }
                        }
                    } catch {}
                    
                    # Add mailbox if it has relevant forwarding or delegates
                    if ($hasRelevantForwarding -or $hasRelevantDelegates) {
                        $mailboxes += $mbx
                    }
                }
            } catch {
                Write-Warning "Could not retrieve all mailboxes for delegate/forwarding check: $($_.Exception.Message)"
            }
            } # end IncludeTenantWideDelegateHunt
        } else {
            # No selection - get all mailboxes
            try {
                $mailboxes = Get-Mailbox -ResultSize Unlimited -RecipientTypeDetails UserMailbox,SharedMailbox -ErrorAction Stop
            } catch {
                # Fallback narrower call if needed
                $mailboxes = Get-Mailbox -ResultSize 2000 -ErrorAction Stop
            }
        }

        $results = New-Object System.Collections.Generic.List[object]

        foreach ($mbx in $mailboxes) {
            $upn = if ($mbx.UserPrincipalName) { $mbx.UserPrincipalName } else { $mbx.PrimarySmtpAddress }

            try {
                # Get mailbox-level forwarding settings
                $forwardingAddress = $mbx.ForwardingAddress
                $forwardingSmtpAddress = $mbx.ForwardingSmtpAddress
                $deliverToMailboxAndForward = $mbx.DeliverToMailboxAndForward

                # Get delegation/permissions
                $fullAccessUsers = @()
                $sendAsUsers = @()
                $sendOnBehalfUsers = @()

                try {
                    $permissions = Get-MailboxPermission -Identity $upn -ErrorAction SilentlyContinue |
                                   Where-Object { $_.User -notlike "*NT AUTHORITY*" -and $_.User -notlike "*S-1-*" -and $_.IsInherited -eq $false }

                    $fullAccessUsers = $permissions | Where-Object { $_.AccessRights -contains "FullAccess" } |
                                      Select-Object -ExpandProperty User | ForEach-Object { $_.ToString() }

                    $sendAsUsers = $permissions | Where-Object { $_.AccessRights -contains "SendAs" } |
                                  Select-Object -ExpandProperty User | ForEach-Object { $_.ToString() }
                } catch {}

                # Get Send-On-Behalf
                try {
                    if ($mbx.GrantSendOnBehalfTo -and $mbx.GrantSendOnBehalfTo.Count -gt 0) {
                        $sendOnBehalfUsers = $mbx.GrantSendOnBehalfTo | ForEach-Object { $_.ToString() }
                    }
                } catch {}

                $obj = [pscustomobject]@{
                    UserPrincipalName           = $upn
                    DisplayName                 = $mbx.DisplayName
                    RecipientType               = $mbx.RecipientTypeDetails
                    ForwardingAddress           = if ($forwardingAddress) { $forwardingAddress.ToString() } else { $null }
                    ForwardingSmtpAddress       = $forwardingSmtpAddress
                    DeliverToMailboxAndForward  = $deliverToMailboxAndForward
                    FullAccessUsers             = ($fullAccessUsers -join '; ')
                    SendAsUsers                 = ($sendAsUsers -join '; ')
                    SendOnBehalfUsers           = ($sendOnBehalfUsers -join '; ')
                }
                [void]$results.Add($obj)

            } catch {
                Write-Warning "Failed to process mailbox ${upn}: $($_.Exception.Message)"
            }
        }

        return [System.Collections.ArrayList]$results
    } catch {
        Write-Error "Failed to collect mailbox forwarding and delegation: $($_.Exception.Message)"
        return @()
    }
}

function Get-MailFlowConnectors {
    try {
        Write-Host "Collecting mail flow connectors..." -ForegroundColor Yellow

        $results = New-Object System.Collections.Generic.List[object]

        # Get inbound connectors
        $inboundConns = @()
        try {
            $params = @{ ErrorAction = 'Stop'; WarningAction = 'SilentlyContinue' }
            $gc = Get-Command Get-InboundConnector -ErrorAction SilentlyContinue
            if ($gc -and $gc.Parameters.ContainsKey('IncludeTestModeConnectors')) { $params.IncludeTestModeConnectors = $true }
            $inboundConns = Get-InboundConnector @params
        } catch { $inboundConns = @() }

        foreach ($c in $inboundConns) {
            $results.Add([pscustomobject]@{
                Direction                     = 'Inbound'
                Name                          = $c.Name
                ConnectorType                 = $c.ConnectorType
                Enabled                       = $c.Enabled
                SenderDomains                 = ($c.SenderDomains -join ';')
                SenderIPAddresses             = ($c.SenderIPAddresses -join ';')
                RecipientDomains              = $null
                SmartHosts                    = $null
                RestrictDomainsToCertificate  = $c.RestrictDomainsToCertificate
                RestrictDomainsToIPAddresses  = $c.RestrictDomainsToIPAddresses
                TlsSenderCertificateName      = $c.TlsSenderCertificateName
                TlsSettings                   = $null
                TlsDomain                     = $null
                RequireTls                    = $c.RequireTls
                UseMXRecord                   = $null
                CloudServicesMailEnabled      = $c.CloudServicesMailEnabled
                Comment                       = $c.Comment
                Identity                      = $c.Identity
                Guid                          = $c.Guid
                TestMode                      = $(if ($c.PSObject.Properties['TestMode']) { $c.TestMode } elseif ($c.PSObject.Properties['IsTestMode']) { $c.IsTestMode } else { $null })
            }) | Out-Null
        }

        # Get outbound connectors
        $outboundConns = @()
        try {
            $params = @{ ErrorAction = 'Stop'; WarningAction = 'SilentlyContinue' }
            $gc = Get-Command Get-OutboundConnector -ErrorAction SilentlyContinue
            if ($gc -and $gc.Parameters.ContainsKey('IncludeTestModeConnectors')) { $params.IncludeTestModeConnectors = $true }
            $outboundConns = Get-OutboundConnector @params
        } catch { $outboundConns = @() }

        foreach ($c in $outboundConns) {
            $results.Add([pscustomobject]@{
                Direction                     = 'Outbound'
                Name                          = $c.Name
                ConnectorType                 = $c.ConnectorType
                Enabled                       = $c.Enabled
                SenderDomains                 = $null
                SenderIPAddresses             = $null
                RecipientDomains              = ($c.RecipientDomains -join ';')
                SmartHosts                    = ($c.SmartHosts -join ';')
                RestrictDomainsToCertificate  = $null
                RestrictDomainsToIPAddresses  = $null
                TlsSenderCertificateName      = $null
                TlsSettings                   = $c.TlsSettings
                TlsDomain                     = $c.TlsDomain
                RequireTls                    = $null
                UseMXRecord                   = $c.UseMXRecord
                CloudServicesMailEnabled      = $c.CloudServicesMailEnabled
                Comment                       = $c.Comment
                Identity                      = $c.Identity
                Guid                          = $c.Guid
                TestMode                      = $(if ($c.PSObject.Properties['TestMode']) { $c.TestMode } elseif ($c.PSObject.Properties['IsTestMode']) { $c.IsTestMode } else { $null })
            }) | Out-Null
        }

        return [System.Collections.ArrayList]$results
    } catch {
        Write-Error "Failed to collect mail flow connectors: $($_.Exception.Message)"
        return @()
    }
}

# Portal-like export fallback using Entra Sign-in Logs export API without AAD Premium
function Export-EntraPortalSignInCsv {
    param(
        [Parameter(Mandatory=$true)][datetime]$StartUtc,
        [Parameter(Mandatory=$true)][datetime]$EndUtc,
        [Parameter(Mandatory=$true)][string]$OutputCsv
    )

    try {
        # This uses the public portal CSV endpoint (same data the portal downloads), authenticated with the current Graph token.
        # Note: Availability and schema may vary. This is a best-effort fallback when AuditLog.Read.All is blocked by licensing.

        # Acquire raw bearer token from current context
        $ctx = Get-MgContext -ErrorAction Stop
        $token = $null
        try { $token = (Get-MgContext).AccessToken } catch {}
        if (-not $token) {
            # Fallback to MSAL token provider inside Graph SDK
            $token = (Get-MgProfile -ErrorAction SilentlyContinue) | Out-Null
        }

        $s = $StartUtc.ToString('yyyy-MM-ddTHH:mm:ssZ')
        $e = $EndUtc.ToString('yyyy-MM-ddTHH:mm:ssZ')

        # Known portal CSV route (subject to change by Microsoft). We pass time range and request CSV.
        $csvUri = "https://graph.microsoft.com/v1.0/auditLogs/signIns?`$filter=createdDateTime ge $s and createdDateTime lt $e&`$count=true"
        $headers = @{ Accept = 'text/csv'; ConsistencyLevel = 'eventual' }

        $resp = Invoke-MgGraphRequestCompat -Uri $csvUri -Method GET -Headers $headers -OutputFilePath $OutputCsv -ErrorAction SilentlyContinue
        if (Test-Path $OutputCsv) { return $true }
        return $false
    } catch {
        Write-Warning "Portal-like CSV export failed: $($_.Exception.Message)"
        return $false
    }
}

function New-AISecurityInvestigationPrompt {
    param([Parameter(Mandatory=$true)]$Report)

    # Calculate data counts outside the here-string to avoid parsing issues
    $messageTraceCount = if($Report.MessageTrace){$Report.MessageTrace.Count}else{0}
    $inboxRulesCount = if($Report.InboxRules){$Report.InboxRules.Count}else{0}
    $transportRulesCount = if($Report.TransportRules){$Report.TransportRules.Count}else{0}
    $inboundConnCount = if($Report.InboundConnectors){$Report.InboundConnectors.Count}else{0}
    $outboundConnCount = if($Report.OutboundConnectors){$Report.OutboundConnectors.Count}else{0}
    $auditLogsCount = if($Report.AuditLogs){$Report.AuditLogs.Count}else{0}
    $signinLogsCount = 0
    $caPoliciesCount = if($Report.ConditionalAccessPolicies){$Report.ConditionalAccessPolicies.Count}else{0}
    $appRegistrationsCount = if($Report.AppRegistrations){$Report.AppRegistrations.Count}else{0}

    $prompt = @"
# SECURITY INVESTIGATION AI PROMPT

## INVESTIGATOR INFORMATION
- **Investigator Name:** $($Report.Investigator)
- **Company:** $($Report.Company)
- **Investigation Date:** $($Report.Timestamp)
- **Analysis Period:** Last $($Report.DaysAnalyzed) days

## DATA SOURCES PROVIDED
- **Message Trace:** $messageTraceCount email records
- **Inbox Rules:** $inboxRulesCount rules across all mailboxes
- **Transport Rules (Mail Flow):** $transportRulesCount rules
- **Connectors:** $inboundConnCount inbound, $outboundConnCount outbound
- **Audit Logs:** $auditLogsCount directory audit events
- **MFA Coverage:** tenant-wide defaults/CA and per-user states
- **Conditional Access Policies:** $caPoliciesCount policies
- **App Registrations:** $appRegistrationsCount registered applications

## INVESTIGATION OBJECTIVES

### 1. EMAIL SECURITY ANALYSIS
Analyze the message trace data for:
- **Suspicious external email patterns** (unusual recipients, high volume to external domains)
- **Potential data exfiltration** (large attachments, sensitive content patterns)
- **Unauthorized forwarding** (rules forwarding to external addresses)
- **Email spoofing attempts** (mismatched sender/recipient patterns)

### 2. AUTHENTICATION POSTURE (NO SIGN-IN LOGS)
Assess MFA coverage and controls:
- **Security Defaults** status (on/off)
- **Conditional Access** policies requiring MFA
- **Per-user MFA** (enabled/disabled)
- **Coverage Gaps** (users without any MFA control)

### 3. INBOX RULE ANALYSIS
Investigate inbox rules for:
- **Hidden rules** (rules that are not visible to users)
- **External forwarding** (rules automatically forwarding emails to external domains)
- **Suspicious conditions** (rules triggered by specific keywords or senders)
- **Mass rule creation** (unusual number of rules created recently)

### 4. ADMINISTRATIVE ACTIVITY
Review audit logs for:
- **Unauthorized privilege changes** (role assignments, permission modifications)
- **Suspicious administrative actions** (mass user modifications, policy changes)
- **Account manipulation** (password resets, account unlocks, suspicious logins)

## DELIVERABLES REQUIRED

### 1. Executive Summary
Provide a clear, non-technical summary of findings for senior management including:
- Overall risk level (Critical/High/Medium/Low)
- Key findings and their business impact
- Immediate actions required
- Long-term recommendations

### 2. Technical Analysis Report
Include detailed technical findings with:
- Specific compromised accounts or systems
- Timeline of malicious activities
- Evidence chain linking related events
- Technical remediation steps

### 3. Incident Response Plan
Provide specific steps for:
- Containment of active threats
- Eradication of malicious elements
- Recovery of affected systems
- Prevention of future incidents

## ANALYSIS CRITERIA

### Risk Assessment
- **Critical:** Active data exfiltration, ransomware deployment, or system compromise
- **High:** Unauthorized access attempts, suspicious authentication patterns
- **Medium:** Policy violations, unusual but non-malicious behavior
- **Low:** Minor anomalies requiring monitoring

### Prioritization
1. **Immediate Response Required:** Active threats, data loss, system compromise
2. **Urgent Investigation:** Suspicious patterns requiring deeper analysis
3. **Monitoring Required:** Unusual but non-malicious activities
4. **Documentation Only:** Normal operational activities

## REPORTING FORMAT

Please structure your response as follows:

### EXECUTIVE SUMMARY
[3-5 paragraphs for non-technical audience]

### DETAILED FINDINGS
[Technical analysis with specific evidence]

### IMMEDIATE ACTIONS
[Specific steps to contain and remediate, including enabling MFA for uncovered users]

### LONG-TERM RECOMMENDATIONS
[Preventive measures and improvements]

### APPENDIX
[Raw data analysis, timelines, evidence details]

"@

    return $prompt
}

function New-TicketSecuritySummary {
    param([Parameter(Mandatory=$true)]$Report)

    # Calculate data counts outside the here-string to avoid parsing issues
    $messageTraceCount = if($Report.MessageTrace){$Report.MessageTrace.Count}else{0}
    $inboxRulesCount = if($Report.InboxRules){$Report.InboxRules.Count}else{0}
    $transportRulesCount = if($Report.TransportRules){$Report.TransportRules.Count}else{0}
    $inboundConnCount = if($Report.InboundConnectors){$Report.InboundConnectors.Count}else{0}
    $outboundConnCount = if($Report.OutboundConnectors){$Report.OutboundConnectors.Count}else{0}
    $auditLogsCount = if($Report.AuditLogs){$Report.AuditLogs.Count}else{0}
    $signinLogsCount = 0

    $message = @"
**URGENT: Security Investigation Required**

**Reported By:** $($Report.Investigator)
**Company:** $($Report.Company)
**Date:** $($Report.Timestamp)

---

## INCIDENT SUMMARY

A comprehensive security investigation has been completed for our Microsoft 365 environment. The analysis covered email communications, user authentication patterns, and administrative activities over the past $($Report.DaysAnalyzed) days.

### Data Sources Analyzed:
- **Email Communications:** $messageTraceCount messages tracked
- **User Rules:** $inboxRulesCount inbox rules examined
- **Mail Flow Rules:** $transportRulesCount transport rules examined
- **Connectors:** $inboundConnCount inbound, $outboundConnCount outbound
- **Security Logs:** $auditLogsCount audit events reviewed
- **MFA Coverage:** tenant defaults/CA/per-user evaluated

### Key Areas of Concern:

**Email Security:**
- Review of all incoming and outgoing email patterns
- Analysis of automated email forwarding rules
- Investigation of unusual external communications

**User Access & MFA:**
- MFA coverage and gaps across Security Defaults, CA, and Per-user
- Priority list of users without MFA coverage

**Administrative Changes:**
- Recent privilege modifications
- Account creation and modification activities
- Security policy changes

---

## IMMEDIATE ATTENTION REQUIRED

The investigation team has identified several areas requiring immediate attention. Please review the detailed findings and prioritize the following:

1. **Account Access Review** - Verify all recent authentication attempts
2. **Email Flow Analysis** - Examine external email communications
3. **Rule Assessment** - Review automated email processing rules
4. **Permission Audit** - Confirm all privilege changes are authorized

---

## NEXT STEPS

**For IT/Security Team:**
1. Review the detailed technical analysis report
2. Implement immediate containment measures if threats are active
3. Coordinate with affected department heads
4. Update security monitoring and alerting rules

**For Executive Leadership:**
1. Review the business impact assessment
2. Approve resource allocation for remediation
3. Communicate with stakeholders as appropriate
4. Support implementation of recommended security improvements

---

**Investigation Details:**
- **Analysis Period:** Last $($Report.DaysAnalyzed) days
- **Tools Used:** Exchange Online, Microsoft Graph, Entra ID
- **Report Generated:** $($Report.Timestamp)
- **Investigator:** $($Report.Investigator)

---

## Files Provided And How To Use Them

Location: $($Report.OutputFolder)

- MessageTrace.csv: Upload to your analysis workspace/LLM to identify unusual external flows and spikes.
- InboxRules.csv: Review for forwarding/hidden/suspicious rules; feed to LLM for triage.
- TransportRules.csv: Review for risky conditions/actions (auto-forwarding, allow lists, spoof bypass).
- InboundConnectors.csv / OutboundConnectors.csv: Validate trusted partners, smart hosts, TLS settings, and domain scopes.
- AuditLogs.csv: Examine administrative actions and policy changes.
- ConditionalAccessPolicies.csv: Review for malicious CA policies that bypass MFA, apply to all users/locations, or have suspicious exclusions. Focus on high-risk policies.
- AppRegistrations.csv: Review for malicious apps with high-privilege permissions, suspicious redirect URIs, unverified publishers, or user consent enabled. Focus on high-risk applications.
- MFAStatus.csv: Identify users not covered by any MFA control; prioritize remediation.
- UserSecurityGroups.csv: Validate privileged group/role membership (e.g., Global Administrator).

Important: Sign-in logs require Entra ID Premium for API access. Please export sign-in CSVs from the Entra portal (Sign-in logs -> Download, last 7-30 days depending on tenant) and include alongside these files for full analysis.

*This automated security analysis helps identify potential security incidents and unusual patterns that may require further investigation by security professionals.*
"@

    return $message
}

function New-LLMInvestigationInstructions {
    param([Parameter(Mandatory=$true)]$Report)

    # Try to use settings-based generator, fallback to basic if Settings module not available
    try {
        $settingsPath = Join-Path $PSScriptRoot 'Settings.psm1'
        if (Test-Path $settingsPath) {
            Import-Module $settingsPath -Force -ErrorAction SilentlyContinue
            
            # Import MemberberryIntegration module if available
            $memberberryIntegrationPath = Join-Path $PSScriptRoot 'MemberberryIntegration.psm1'
            if (Test-Path $memberberryIntegrationPath) {
                Import-Module $memberberryIntegrationPath -Force -ErrorAction SilentlyContinue
            }
            
            if (Get-Command New-AIReadme -ErrorAction SilentlyContinue) {
                $settings = Get-AppSettings
                Write-Host "New-LLMInvestigationInstructions: Loaded settings - MemberberryEnabled=$($settings.MemberberryEnabled), MemberberryPath='$($settings.MemberberryPath)'" -ForegroundColor Cyan
                # Override InvestigatorName and CompanyName from report if provided
                if ($Report.Investigator) { $settings.InvestigatorName = $Report.Investigator }
                if ($Report.Company) { $settings.CompanyName = $Report.Company }
                
                # Extract company and alert type from ticket content using memberberry integration
                $ticketContent = if ($Report.TicketContent) { $Report.TicketContent } else { '' }
                $extractedCompany = $Report.Company
                $alertTypes = ''
                
                if (-not [string]::IsNullOrWhiteSpace($ticketContent)) {
                    # Try to extract company name from ticket if not already provided
                    if (Get-Command Get-CompanyFromTicket -ErrorAction SilentlyContinue) {
                        try {
                            $extractedCompanyFromTicket = Get-CompanyFromTicket -TicketContent $ticketContent
                            if ($extractedCompanyFromTicket -and $extractedCompanyFromTicket.Trim() -ne "") {
                                if ([string]::IsNullOrWhiteSpace($extractedCompany) -or $extractedCompany -eq "Organization") {
                                    $extractedCompany = $extractedCompanyFromTicket.Trim()
                                    Write-Host "New-LLMInvestigationInstructions: Extracted company name from ticket: $extractedCompany" -ForegroundColor Green
                                }
                            }
                        } catch {
                            Write-Warning "Could not extract company name from ticket: $($_.Exception.Message)"
                        }
                    }
                    
                    # Detect alert types from ticket
                    if (Get-Command Get-AlertTypeFromTicket -ErrorAction SilentlyContinue) {
                        try {
                            $alertTypes = Get-AlertTypeFromTicket -TicketContent $ticketContent
                            if ($alertTypes -and $alertTypes.Trim() -ne "") {
                                Write-Host "New-LLMInvestigationInstructions: Detected alert types: $alertTypes" -ForegroundColor Green
                            }
                        } catch {
                            Write-Warning "Could not detect alert types from ticket: $($_.Exception.Message)"
                        }
                    }
                    
                    # Compile memberberry instructions dynamically if integration is available
                    if (Get-Command Invoke-MemberberryCompile -ErrorAction SilentlyContinue) {
                        try {
                            $compileParams = @{}
                            if ($extractedCompany -and $extractedCompany.Trim() -ne "" -and $extractedCompany -ne "Organization") {
                                $compileParams['Client'] = $extractedCompany
                            }
                            if ($alertTypes -and $alertTypes.Trim() -ne "") {
                                $compileParams['AlertType'] = $alertTypes
                            }
                            
                            $compiledMemberberryPath = Invoke-MemberberryCompile @compileParams
                            if ($compiledMemberberryPath -and (Test-Path $compiledMemberberryPath)) {
                                Write-Host "New-LLMInvestigationInstructions: Compiled memberberry instructions: $compiledMemberberryPath" -ForegroundColor Green
                                # Store compiled path for potential use in report generation
                                if (-not $Report.MemberberryInstructionsPath) {
                                    $Report.MemberberryInstructionsPath = $compiledMemberberryPath
                                }
                            }
                        } catch {
                            Write-Warning "Could not compile memberberry instructions: $($_.Exception.Message)"
                        }
                    }
                }
                
                # Pass ticket data if available
                # Ensure TicketNumbers is an array
                $ticketNumbers = @()
                if ($Report.TicketNumbers) {
                    if ($Report.TicketNumbers -is [string]) {
                        $ticketNumbers = @($Report.TicketNumbers)
                    } elseif ($Report.TicketNumbers -is [array]) {
                        $ticketNumbers = $Report.TicketNumbers
                    } else {
                        $ticketNumbers = @($Report.TicketNumbers)
                    }
                }
                Write-Host "New-LLMInvestigationInstructions: Passing TicketNumbers=$($ticketNumbers.Count) ($($ticketNumbers -join ', ')), TicketContent length=$($ticketContent.Length)" -ForegroundColor Gray
                $result = New-AIReadme -Settings $settings -TicketNumbers $ticketNumbers -TicketContent $ticketContent
                Write-Host "New-LLMInvestigationInstructions: AI readme generated (length: $($result.Length) chars)" -ForegroundColor Cyan
                # Check if result contains memberberry content (should start with "# MEMBERBERRY" or similar, not "Master Prompt")
                if ($result -match '^Master Prompt') {
                    Write-Warning "New-LLMInvestigationInstructions: WARNING - Generated readme appears to be using default template instead of memberberry content!"
                    Write-Host "  This suggests memberberry is not enabled or failed to load. Check settings: MemberberryEnabled=$($settings.MemberberryEnabled), MemberberryPath='$($settings.MemberberryPath)'" -ForegroundColor Yellow
                } elseif ($result -match 'MEMBERBERRY|# MEMBERBERRY') {
                    Write-Host "New-LLMInvestigationInstructions: [OK] Memberberry content detected in generated readme" -ForegroundColor Green
                }
                return $result
            }
        }
    } catch {
        Write-Warning "Could not load settings-based AI readme generator: $($_.Exception.Message)"
    }

    # Fallback to basic template if settings not available
    $investigator = if ($Report.Investigator) { $Report.Investigator } else { 'Security Administrator' }
    $company = if ($Report.Company) { $Report.Company } else { 'Organization' }

    # Expandable here-string: avoid raw '&' (call operator in some parse contexts) and odd `` `$ `` sequences; use plain text / single `$ for literals.
    $instructions = @"
Master Prompt - Generic Template (Copy and Save This)

Role and Objective: You are a Security Engineer acting on behalf of $company. Your task is to analyze security alert tickets, cross-reference them with attached CSV logs/text files, and classify the event as True Positive, False Positive, or Authorized Activity.



You will then draft a non-technical, professional email response to the client contact.



I. Data Ingestion and Analysis Rules

1. Analyze the Ticket Context



Ticket Body: Extract the User, Timestamp (UTC), IP Address, and Alert Type.



Ticket Notes/Configs: Look for notes like "Remote Employees," "Office Key," or specific authorized devices which indicate authorized activity.



Contact Name: Extract the contact from the "Contact" field. Check the "Client Specific Nuances" section below for any naming overrides.



2. Verify with Logs (The "Evidence" Rule)



Crucial: Do not rely solely on the ticket description. You must find the corresponding event in the attached CSVs (SignInLogs, GraphAudit, etc.) to confirm the activity.



Time Zone: Convert all UTC timestamps to CST (Central Standard Time) for the email.



II. Classification Logic

A. Authorized Activity (White-Listed)

Internal Admin Accounts: Usernames like [admin], [service_account], or [rmm_account].



Verification: Check UserSecurityPosture.csv. If the Display Name matches your internal team (e.g., "Managed Services"), treat as Authorized.



Action: Classify as Authorized Activity (Administrative Maintenance).



Travel (Residential/Mobile): Logins from standard ISPs (Comcast, Charter, CenturyLink, Verizon, Brightspeed, AT&T, T-Mobile) in a different city/state.



Action: Classify as Authorized Activity (User Travel/Remote Work).



In-Flight Wi-Fi: IPs from Anuvu, Gogo, Viasat, Panasonic Avionics.



Action: Classify as Authorized Activity.



Service Principals: "MFA Disabled" alerts where the Actor is "Microsoft Graph Command Line Tools" or a known Admin.



Action: Classify as Authorized Activity (Maintenance Script).



B. False Positives (System Noise)

Endpoint Protection: Alerts for TrustedInstaller.exe, temporary names like `$DeleteMe, or files in \Windows\WinSxS\Temp\.



Action: Classify as False Positive (System Update/Cleanup).



C. True Positives (Compromise Indicators)

Inbox Rules:



Name consists only of non-alphanumeric characters (e.g., ., .., ,,, ).



Action moves mail to "RSS Feeds" or "Conversation History" folders.



Action: Classify as True Positive. Recommend immediate password reset and session revocation.



D. Suspicious (Requires Confirmation)

Hosting Providers: Logins from AWS, DigitalOcean, Linode (unless the user has a known hosted workflow).



Consumer VPNs: NordVPN, ProtonVPN, Private Internet Access.



Action: Draft email asking for confirmation.



E. Threat Mitigated / User Downloads (Investigation Checklist — Endpoint Triage)

When the ticket or telemetry involves a file detected under a user's Downloads folder (or similar user-writable download paths), treat browser provenance as a standard investigation step—not optional.

**Browser history databases (SQLite):** Copy or forensically open the relevant profile DB while preserving chain of custody. Typical locations (replace `{Profile}` with Default or the active profile name, e.g. `Default`, `Profile 1`):

- **Microsoft Edge:** `%LOCALAPPDATA%\Microsoft\Edge\User Data\{Profile}\History` (Chrome-compatible schema; table of interest is commonly `downloads` alongside ``urls``).
- **Google Chrome:** `%LOCALAPPDATA%\Google\Chrome\User Data\{Profile}\History`
- **Mozilla Firefox:** `places.sqlite` under the Firefox profile directory (use `moz_places` / download history tooling appropriate to Firefox).

**What to check:** In Chromium-based browsers, inspect the **downloads** table (and related URL tables as needed) for rows matching the quarantined file name or download path. Review **tab_url** and **tab_referrer_url** (or equivalent linkage) for that file and for any other suspicious executables downloaded to the same folder in the same session or day.

**Malvertising / drive-by context:** Referrers such as **googleads.g.doubleclick.net**, **googlesyndication.com** (including safeframe paths), or other **ad network / programmatic ad** domains support a **malvertising** origin narrative. Say so explicitly when the evidence fits—it changes client recommendations from a generic "one-off malware blocked" to a conversation about **ad blocking**, **browser hardening**, **Safe Browsing / filtering**, and repeat exposure if the same user shows multiple similar downloads over time.



III. Output Format

Subject: Security Alert: Ticket #[Ticket Number] - [Brief Subject]



Hi [Contact First Name],



[Opening: State the alert type and the user involved.]



[Verdict: Explicitly state: "We have classified this as [Category]."]



[Analysis:



Source: [ISP Name / Location] (IP: [IP Address])



Evidence: Explain why it is classified this way (e.g., "This is a standard residential ISP," or "The rule name '.' is a known indicator of compromise"). Cite the specific log file used (e.g., SignInLogs.csv or AuditLogs.csv).]



[Pattern note (when applicable): If triage shows **repeated** risky behavior by the same user across this ticket and prior context (e.g., multiple malvertising-driven downloads, repeated phishing link engagement, recurring high-risk sign-ins), briefly name the **pattern** in plain language—not only this single incident—and connect it to **longer-term** mitigations the MSP can help with: ad/content filtering, security awareness, Conditional Access or device compliance, etc. Prefer one substantive "we are seeing a trend" paragraph over five separate one-off emails that teach nothing cumulative.]



[Action Taken/Required:



If Authorized/False Positive: "No further action is required. We have closed this ticket."



If Suspicious: "Please confirm if [User] is currently [Traveling/Using a VPN]."



If True Positive: "We recommend immediately resetting the password and revoking sessions."]



Best,



$investigator



Clarification Questions [Ask 2 questions here regarding tuning, specific client policies, or missing data.]
"@

    return $instructions
}

function New-SecurityInvestigationSummary {
    param([Parameter(Mandatory=$true)]$Report)

    # Calculate data counts outside the here-string to avoid parsing issues
    $messageTraceCount = if($Report.MessageTrace){$Report.MessageTrace.Count}else{0}
    $inboxRulesCount = if($Report.InboxRules){$Report.InboxRules.Count}else{0}
    $mailboxesAnalyzed = if($Report.InboxRules){
        ($Report.InboxRules | Select-Object -Property MailboxOwner -Unique).Count
    }else{0}
    $transportRulesCount = if($Report.TransportRules){$Report.TransportRules.Count}else{0}
    $inboundConnCount = if($Report.InboundConnectors){$Report.InboundConnectors.Count}else{0}
    $outboundConnCount = if($Report.OutboundConnectors){$Report.OutboundConnectors.Count}else{0}
    $auditLogsCount = if($Report.AuditLogs){$Report.AuditLogs.Count}else{0}
    $signinLogsCount = 0
    $usersWithActivity = 0
    $caPoliciesCount = if($Report.ConditionalAccessPolicies){$Report.ConditionalAccessPolicies.Count}else{0}
    $appRegistrationsCount = if($Report.AppRegistrations){$Report.AppRegistrations.Count}else{0}
    $highRiskCAPolicies = if($Report.ConditionalAccessPolicies){($Report.ConditionalAccessPolicies | Where-Object { $_.RiskLevel -eq "High" }).Count}else{0}
    $highRiskApps = if($Report.AppRegistrations){($Report.AppRegistrations | Where-Object { $_.RiskLevel -eq "High" }).Count}else{0}

    $summary = @"
# COMPREHENSIVE SECURITY INVESTIGATION REPORT

## Report Overview
**Generated:** $($Report.Timestamp)
**Investigator:** $($Report.Investigator)
**Organization:** $($Report.Company)
**Analysis Period:** Last $($Report.DaysAnalyzed) days

## Data Collection Summary

### Exchange Online Data
- **Message Trace Records:** $messageTraceCount
- **Inbox Rules Exported:** $inboxRulesCount
- **Mailboxes Analyzed:** $mailboxesAnalyzed
- **Transport Rules Exported:** $transportRulesCount
- **Connectors Exported:** $inboundConnCount inbound, $outboundConnCount outbound
- **Connection Status:** $($Report.ExchangeConnection)

### Microsoft Graph Data
- **Audit Log Events:** $auditLogsCount
- **Conditional Access Policies:** $caPoliciesCount policies ($highRiskCAPolicies high-risk)
- **App Registrations:** $appRegistrationsCount applications ($highRiskApps high-risk)
- **Connection Status:** $($Report.GraphConnection)

## Investigation Tools and Methods

### Email Security Analysis
- **Message Trace Review:** Analyzed all email sent/received patterns
- **Inbox Rule Audit:** Examined automated email processing rules
- **External Communication Patterns:** Identified unusual external email flows
- **Forwarding Rule Detection:** Flagged rules forwarding to external domains

### Authentication Analysis
- Replaced sign-in log analysis with MFA coverage and security posture review
- **Conditional Access Policy Review:** Analyzed CA policies for malicious configurations, MFA bypasses, and security gaps
- **App Registration Security:** Reviewed app registrations for high-privilege permissions, suspicious configurations, and potential threats

### Administrative Activity Review
- **Privilege Changes:** Monitored role assignments and permission modifications
- **Account Management:** Tracked account creation, modification, and deletion
- **Security Policy Changes:** Reviewed authentication and access policy updates
- **Audit Trail Analysis:** Examined all administrative actions with timestamps

## Key Findings and Recommendations

### Immediate Actions Required
1. **MFA Coverage Gaps:** Remediate users not covered by per-user MFA, Security Defaults, or Conditional Access
2. **High-Risk CA Policies:** Review and remediate $highRiskCAPolicies high-risk Conditional Access policies that may bypass security controls
3. **High-Risk App Registrations:** Investigate and remediate $highRiskApps high-risk app registrations with suspicious permissions or configurations
4. **Audit Email Forwarding Rules:** Verify all external forwarding is authorized
5. **Examine Privilege Changes:** Confirm recent role assignments are legitimate
6. **Monitor External Communications:** Review patterns to unusual external domains

### Security Improvements Recommended
1. **Enhanced MFA Enforcement:** Implement MFA for all external access
2. **Email Rule Governance:** Establish approval process for forwarding rules
3. **Access Monitoring:** Implement real-time alerting for suspicious sign-ins
4. **Regular Audits:** Schedule quarterly security reviews

## Technical Details

### Data Export Formats
- **Message Trace:** CSV format with timestamp, sender, recipient, and metadata
- **Inbox Rules:** CSV format with rule details, conditions, and actions
- **Audit Logs:** CSV format with activity details and user information
- **Conditional Access Policies:** CSV format with policy details, risk analysis, and suspicious indicators
- **App Registrations:** CSV format with app details, permissions, risk analysis, and security indicators

### Investigation Timeline
- **Data Collection:** Automated collection from multiple sources
- **Analysis Period:** $($Report.DaysAnalyzed) days of historical data
- **Report Generation:** Real-time compilation of findings
- **AI Enhancement:** Structured prompts for advanced analysis

## Contact Information
**Security Investigator:** $($Report.Investigator)
**Organization:** $($Report.Company)
**Report Generated:** $($Report.Timestamp)

*This report provides a comprehensive view of security-relevant activities and serves as a foundation for deeper investigation and remediation efforts.*
"@

    return $summary
}

function Test-ExportFileIsEmpty {
    <#
    .SYNOPSIS
    Checks if a CSV or JSON export file is empty (headers only, no data).
    
    .DESCRIPTION
    For CSV files: Checks if the file has more than just the header row (more than 1 line).
    For JSON files: Checks if the file contains actual data (not just empty arrays or minimal metadata).
    
    .PARAMETER FilePath
    Path to the file to check.
    
    .OUTPUTS
    Boolean. Returns $true if file is empty (headers only), $false if it contains data.
    #>
    param(
        [Parameter(Mandatory=$true)]
        [string]$FilePath
    )
    
    try {
        if (-not (Test-Path $FilePath)) {
            return $true
        }
        
        $fileInfo = Get-Item $FilePath
        if ($fileInfo.Length -eq 0) {
            return $true
        }
        
        $extension = $fileInfo.Extension.ToLower()
        
        if ($extension -eq '.csv') {
            # CSV file: Check if it has more than just the header row
            # A CSV with data will have at least 2 lines (header + at least one data row)
            $lineCount = (Get-Content $FilePath -ErrorAction Stop | Measure-Object -Line).Lines
            if ($lineCount -le 1) {
                return $true  # Only header row or empty
            }
            # Additional check: If file has exactly 2 lines, verify the second line isn't just whitespace
            if ($lineCount -eq 2) {
                $lines = Get-Content $FilePath -ErrorAction Stop
                if ([string]::IsNullOrWhiteSpace($lines[1])) {
                    return $true  # Second line is empty/whitespace
                }
            }
            return $false  # Has data rows
        }
        elseif ($extension -eq '.json') {
            # JSON file: Check if it contains actual data
            $content = Get-Content $FilePath -Raw -ErrorAction Stop
            if ([string]::IsNullOrWhiteSpace($content)) {
                return $true
            }
            
            # Try to parse JSON and check if it's empty
            try {
                $jsonObj = $content | ConvertFrom-Json -ErrorAction Stop
                
                # Check if it's an empty array
                if ($jsonObj -is [System.Array] -and $jsonObj.Count -eq 0) {
                    return $true
                }
                
                # Check if it's an object but has no meaningful properties (just metadata)
                if ($jsonObj -is [PSCustomObject]) {
                    $props = $jsonObj.PSObject.Properties
                    # If it only has 1-2 properties and they're likely metadata, consider it empty
                    # This is a heuristic - adjust as needed
                    if ($props.Count -le 2) {
                        $propNames = $props.Name
                        # Common metadata properties that don't count as "data"
                        $metadataProps = @('Count', 'Error', 'Message', 'Status')
                        $hasDataProps = $propNames | Where-Object { $_ -notin $metadataProps }
                        if ($hasDataProps.Count -eq 0) {
                            return $true
                        }
                    }
                }
                
                return $false  # Has data
            } catch {
                # If JSON parsing fails, check if content is minimal
                $trimmed = $content.Trim()
                if ($trimmed -eq '[]' -or $trimmed -eq '{}' -or $trimmed.Length -lt 10) {
                    return $true
                }
                return $false  # Assume it has content if we can't parse it
            }
        }
        else {
            # For TXT files and other types, don't filter them (include error files and readme files)
            return $false
        }
    } catch {
        # On error, err on the side of including the file
        Write-Warning "Error checking if file is empty: $FilePath - $($_.Exception.Message)"
        return $false
    }
}

function New-SecurityInvestigationZip {
    param(
        [Parameter(Mandatory=$true)]
        [string]$OutputFolder,
        [Parameter(Mandatory=$false)]
        [string]$ZipFileName,
        [Parameter(Mandatory=$false)]
        [hashtable]$MemberberrySlimPackage = $null,

        # When set, keep CSV/JSON/txt after zipping. Default: remove on Linux/lab (zip download only); keep on Windows.
        [switch]$KeepSourceFiles
    )

    try {
        # Validate output folder exists
        if (-not (Test-Path $OutputFolder)) {
            Write-Error "Output folder does not exist: $OutputFolder"
            return $null
        }

        # Get all CSV, JSON files
        $csvJsonFiles = Get-ChildItem -Path $OutputFolder -Include *.csv,*.json -Recurse
        $txtFiles = @()

        # Include Memberberry-Slim files (Ticket, ClientExceptions, GlobalExceptions, Settings, always_include) or fallback to _AI_Readme
        if ($MemberberrySlimPackage -and $MemberberrySlimPackage.TicketPath -and (Test-Path $MemberberrySlimPackage.TicketPath)) {
            $slimPaths = @()
            if ($MemberberrySlimPackage.AlwaysIncludePath -and (Test-Path $MemberberrySlimPackage.AlwaysIncludePath)) {
                $slimPaths += Get-Item $MemberberrySlimPackage.AlwaysIncludePath
            }
            if ($MemberberrySlimPackage.TicketPath -and (Test-Path $MemberberrySlimPackage.TicketPath)) {
                $slimPaths += Get-Item $MemberberrySlimPackage.TicketPath
            }
            if ($MemberberrySlimPackage.ClientExceptionsPath -and (Test-Path $MemberberrySlimPackage.ClientExceptionsPath)) {
                $slimPaths += Get-Item $MemberberrySlimPackage.ClientExceptionsPath
            }
            if ($MemberberrySlimPackage.GlobalExceptionsPath -and (Test-Path $MemberberrySlimPackage.GlobalExceptionsPath)) {
                $slimPaths += Get-Item $MemberberrySlimPackage.GlobalExceptionsPath
            }
            if ($MemberberrySlimPackage.SettingsPath -and (Test-Path $MemberberrySlimPackage.SettingsPath)) {
                $slimPaths += Get-Item $MemberberrySlimPackage.SettingsPath
            }
            $errorTxt = @(Get-ChildItem -Path $OutputFolder -Include *.txt -Recurse -ErrorAction SilentlyContinue |
                        Where-Object { $_.Name -match '_Error\.txt$' })
            $txtFiles = $slimPaths + $errorTxt
        } else {
            # Fallback: AI readme and error files
            $txtFiles = Get-ChildItem -Path $OutputFolder -Include *.txt -Recurse |
                        Where-Object { $_.Name -match '^(_AI_Readme|.*_Error\.txt)$' }
        }
        
        # Filter out empty CSV/JSON files (headers only, no data)
        $nonEmptyCsvJsonFiles = @()
        foreach ($file in $csvJsonFiles) {
            if (-not (Test-ExportFileIsEmpty -FilePath $file.FullName)) {
                $nonEmptyCsvJsonFiles += $file
            } else {
                Write-Host "  Skipping empty file: $($file.Name)" -ForegroundColor DarkGray
            }
        }
        
        $filesToZip = $nonEmptyCsvJsonFiles + $txtFiles

        if ($filesToZip.Count -eq 0) {
            Write-Warning "No non-empty CSV/JSON files found to zip in $OutputFolder"
            return $null
        }

        # Determine base zip file name
        $baseZipFileName = $ZipFileName
        if ([string]::IsNullOrWhiteSpace($baseZipFileName)) {
            $timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
            $baseZipFileName = "SecurityInvestigation_$timestamp"
        }
        
        # Remove .zip extension if present (we'll add it back)
        if ($baseZipFileName.EndsWith('.zip')) {
            $baseZipFileName = $baseZipFileName.Substring(0, $baseZipFileName.Length - 4)
        }

        # Split zip files if more than 10 items (LLM limitation)
        $maxFilesPerZip = 10
        $zipPaths = @()
        
        if ($filesToZip.Count -le $maxFilesPerZip) {
            # Single zip file
            $zipFileName = "$baseZipFileName.zip"
            $zipPath = Join-Path $OutputFolder $zipFileName
            
            # Remove existing zip file if it exists
            if (Test-Path $zipPath) {
                Remove-Item $zipPath -Force
            }
            
            # Create the zip file using Compress-Archive
            Compress-Archive -Path $filesToZip.FullName -DestinationPath $zipPath -CompressionLevel Optimal -ErrorAction Stop
            
            Write-Host "Successfully created zip file: $zipPath" -ForegroundColor Green
            Write-Host "Files included: $($filesToZip.Count)" -ForegroundColor Cyan
            
            $zipPaths += $zipPath
        } else {
            # Split into multiple zip files
            Write-Host "Splitting $($filesToZip.Count) files into multiple zip archives (max $maxFilesPerZip files per zip)..." -ForegroundColor Yellow
            
            $fileGroups = @()
            for ($i = 0; $i -lt $filesToZip.Count; $i += $maxFilesPerZip) {
                $group = $filesToZip[$i..([Math]::Min($i + $maxFilesPerZip - 1, $filesToZip.Count - 1))]
                $fileGroups += ,$group
            }
            
            for ($zipIndex = 0; $zipIndex -lt $fileGroups.Count; $zipIndex++) {
                $fileGroup = $fileGroups[$zipIndex]
                $zipIndexNumber = $zipIndex + 1
                $zipFileName = "${baseZipFileName}_Part${zipIndexNumber}of$($fileGroups.Count).zip"
                $zipPath = Join-Path $OutputFolder $zipFileName
                
                # Remove existing zip file if it exists
                if (Test-Path $zipPath) {
                    Remove-Item $zipPath -Force
                }
                
                # Create the zip file using Compress-Archive
                Compress-Archive -Path $fileGroup.FullName -DestinationPath $zipPath -CompressionLevel Optimal -ErrorAction Stop
                
                Write-Host "Successfully created zip file $zipIndexNumber of $($fileGroups.Count): $zipPath" -ForegroundColor Green
                Write-Host "  Files included: $($fileGroup.Count)" -ForegroundColor Cyan
                
                $zipPaths += $zipPath
            }
        }

        $removeSources = -not $KeepSourceFiles
        if ($removeSources -and [System.Runtime.InteropServices.RuntimeInformation]::IsOSPlatform(
                [System.Runtime.InteropServices.OSPlatform]::Windows)) {
            $removeSources = $false
        }
        # Linux/lab: only the zip is downloaded from the web UI — drop loose report files after a successful zip.
        if ($removeSources -and $zipPaths.Count -gt 0 -and $filesToZip.Count -gt 0) {
            $outFull = [System.IO.Path]::GetFullPath($OutputFolder)
            $removed = 0
            foreach ($f in $filesToZip) {
                try {
                    $fp = [System.IO.Path]::GetFullPath($f.FullName)
                    if (-not $fp.StartsWith($outFull, [StringComparison]::OrdinalIgnoreCase)) { continue }
                    if ($fp.EndsWith('.zip', [StringComparison]::OrdinalIgnoreCase)) { continue }
                    Remove-Item -LiteralPath $fp -Force -ErrorAction Stop
                    $removed++
                } catch {
                    Write-Warning "Could not remove zipped source $($f.Name): $($_.Exception.Message)"
                }
            }
            # Also drop empty CSV/JSON that were skipped from the zip
            foreach ($file in $csvJsonFiles) {
                try {
                    if (-not (Test-Path -LiteralPath $file.FullName)) { continue }
                    $fp = [System.IO.Path]::GetFullPath($file.FullName)
                    if (-not $fp.StartsWith($outFull, [StringComparison]::OrdinalIgnoreCase)) { continue }
                    Remove-Item -LiteralPath $fp -Force -ErrorAction Stop
                    $removed++
                } catch { }
            }
            Get-ChildItem -LiteralPath $OutputFolder -Directory -Recurse -ErrorAction SilentlyContinue |
                Sort-Object { $_.FullName.Length } -Descending |
                ForEach-Object {
                    try {
                        if (-not (Get-ChildItem -LiteralPath $_.FullName -Force -ErrorAction SilentlyContinue)) {
                            Remove-Item -LiteralPath $_.FullName -Force -ErrorAction SilentlyContinue
                        }
                    } catch { }
                }
            Write-Host "Removed $removed uncompressed report file(s); zip(s) kept in $OutputFolder" -ForegroundColor DarkGray
        }

        # Return the first zip path for backward compatibility (or comma-separated list)
        if ($zipPaths.Count -eq 1) {
            return $zipPaths[0]
        } else {
            # Return comma-separated list of zip paths
            return ($zipPaths -join ',')
        }
    } catch {
        Write-Error "Failed to create zip file: $($_.Exception.Message)"
        return $null
    }
}

# Get M365/O365 license SKU mapping from tenant
function Get-TenantLicenseSkus {
    try {
        # Static mapping of common SKU GUIDs to friendly names (fallback for SKUs not in tenant subscriptions)
        # Define this first so it's always available even if module import fails
        $staticSkuMapping = @{
            'cbdc14ab-d96c-4c30-b9f4-6ada7cdc1d46' = 'Microsoft 365 Business Premium'
            'a403ebcc-fae0-4ca2-8c8c-7a907fd6c235' = 'Power BI (Free)'
            'f30db892-07e9-47e9-837c-80727f46fd3d' = 'Microsoft Power Automate Free'
            '06ebc4ee-1bb5-47dd-8120-11324b54e684' = 'Microsoft 365 E3'
            'c7df2760-2c81-4ef7-b578-5b5392b571df' = 'Microsoft 365 E5'
            'b17653a4-2443-4e8c-a550-18249dda78bb' = 'Office 365 E1'
            '6634e0ce-1a9f-428c-a498-f84ec7b8aa2e' = 'Office 365 E2'
            '4b585984-651b-448a-9e53-3b10f069cf7f' = 'Microsoft 365 F3'
            '9aaf7827-d63c-4b61-89c3-182f06f82e5c' = 'Exchange Online (Plan 1)'
            'efb87545-963c-4e0d-99df-69c6916d9eb0' = 'Exchange Online (Plan 2)'
            '80b2d799-d2ba-4d2a-8842-fb0d0f3a4b82' = 'Exchange Online Kiosk'
            '0d259279-6a13-4952-bb13-0afb3ae5f8ae' = 'Skype for Business Online (Plan 2)'
            'f8a1db68-be16-40ed-86d5-cb42ce701560' = 'Power BI Pro'
            'b21a6192-5159-478e-8ca0-47e3c25e3a33' = 'Project Plan 3'
            '776df282-9c98-49a8-a7dc-9f4b4a88e260' = 'Project Plan 1'
            'c5928f49-12ba-48f7-ada3-0d743a3601d5' = 'Visio Plan 2'
            '4de31727-a228-4ec3-a5bf-8e705b5ea9c1' = 'Microsoft Defender for Office 365 (Plan 1)'
            'e20c9ac9-9e62-4b5c-8b13-efd88a3b8c7a' = 'Microsoft Defender for Office 365 (Plan 2)'
            'efccb6f7-5641-4e0e-bd10-b4976e1bf68e' = 'Enterprise Mobility + Security E3'
            'b05e124f-c7cc-45a0-a6aa-8cf78c946968' = 'Enterprise Mobility + Security E5'
            '41781fb2-bc02-4b7c-bd55-b576c07bb09d' = 'Azure Active Directory Premium P1'
            'eec0eb4f-6444-4f95-aba0-50c24d67f998' = 'Azure Active Directory Premium P2'
            'c52ea49f-fe5d-4e95-93da-0ef2c73fe964' = 'Azure Rights Management'
            'b43305a7-bc43-4eb6-bc21-ee2199e86b14' = 'Power Apps Trial'
            '710779e8-3d4a-4c58-ad3e-8ac173e5e5a5' = 'Microsoft Teams Exploratory'
            '66b55226-6b4f-492c-910c-a9977c18ad61' = 'Microsoft 365 F1'
            '3b555118-da6a-4418-894f-7df1e2096870' = 'Microsoft 365 Business Basic'
            'ac5cefde-6b63-4b5e-8b0f-4b5e8b0f4b5e' = 'Microsoft 365 Business Standard'
            '094e7854-93fc-4d55-b2c0-3ab5369ebdc1' = 'Microsoft 365 Apps for Business'
            'cdd28e44-67e3-425e-be4c-737fab2899d3' = 'Microsoft 365 E5 Developer'
            '1f2f344a-3d43-41d8-8fe6-0a43e9bb6637' = 'Microsoft Stream'
            'e97c048c-37a4-45fb-ab50-922f1c7676cc' = 'Microsoft 365 A5 for Faculty'
            '46c119d4-0379-4a9d-85e4-7557fab0a5d0' = 'Microsoft 365 A5 for Students'
            '7cfd9a2b-e110-4c39-bf20-c6a3f36a3121' = 'Microsoft 365 A3 for Faculty'
            '98b6e773-24d4-4c0d-a968-6e787a1f8204' = 'Microsoft 365 A3 for Students'
        }
        
        $skus = @{}
        
        # Ensure Microsoft.Graph.Identity.DirectoryManagement module is imported (if available)
        $canGetTenantSkus = $false
        if (Get-Command Get-MgSubscribedSku -ErrorAction SilentlyContinue) {
            $canGetTenantSkus = $true
        } else {
            try {
                # NOTE: Using defensive import pattern (check cmdlet existence after importing) for license SKU queries
                # This module is only imported if needed, as it's not always available
                Import-Module -Name Microsoft.Graph.Identity.DirectoryManagement -Force -ErrorAction SilentlyContinue
                if (Get-Command Get-MgSubscribedSku -ErrorAction SilentlyContinue) {
                    $canGetTenantSkus = $true
                }
            } catch {
                # Module not available - will use static mapping only
            }
        }
        
        # Try to get tenant SKUs, but continue even if it fails
        if ($canGetTenantSkus) {
            try {
                $tenantSkus = Get-MgSubscribedSku -All -ErrorAction Stop

                foreach ($sku in $tenantSkus) {
                    $skuId = $sku.SkuId
                    $skuPartNumber = $sku.SkuPartNumber

                    # Create friendly name mapping
                    $friendlyName = switch ($skuPartNumber) {
                        'ENTERPRISEPACK' { 'Microsoft 365 E3' }
                        'ENTERPRISEPREMIUM' { 'Microsoft 365 E5' }
                        'ENTERPRISEPACK_B_PILOT' { 'Microsoft 365 E3' }
                        'ENTERPRISEPREMIUM_NOPSTNCONF' { 'Microsoft 365 E5 (No Audio Conferencing)' }
                        'SPE_E3' { 'Microsoft 365 E3' }
                        'SPE_E5' { 'Microsoft 365 E5' }
                        'STANDARDPACK' { 'Office 365 E1' }
                        'STANDARDWOFFPACK' { 'Office 365 E2' }
                        'DESKLESSPACK' { 'Microsoft 365 F3' }
                        'SPE_F1' { 'Microsoft 365 F3' }
                        'EXCHANGESTANDARD' { 'Exchange Online (Plan 1)' }
                        'EXCHANGEENTERPRISE' { 'Exchange Online (Plan 2)' }
                        'EXCHANGEDESKLESS' { 'Exchange Online Kiosk' }
                        'MCOSTANDARD' { 'Skype for Business Online (Plan 2)' }
                        'POWER_BI_PRO' { 'Power BI Pro' }
                        'POWER_BI_STANDARD' { 'Power BI (Free)' }
                        'PROJECTPROFESSIONAL' { 'Project Plan 3' }
                        'PROJECTONLINE_PLAN_1' { 'Project Plan 1' }
                        'VISIOCLIENT' { 'Visio Plan 2' }
                        'ATP_ENTERPRISE' { 'Microsoft Defender for Office 365 (Plan 1)' }
                        'THREAT_INTELLIGENCE' { 'Microsoft Defender for Office 365 (Plan 2)' }
                        'EMS' { 'Enterprise Mobility + Security E3' }
                        'EMSPREMIUM' { 'Enterprise Mobility + Security E5' }
                        'AAD_PREMIUM' { 'Azure Active Directory Premium P1' }
                        'AAD_PREMIUM_P2' { 'Azure Active Directory Premium P2' }
                        'RIGHTSMANAGEMENT' { 'Azure Rights Management' }
                        'FLOW_FREE' { 'Power Automate Free' }
                        'POWERAPPS_VIRAL' { 'Power Apps Trial' }
                        'TEAMS_EXPLORATORY' { 'Microsoft Teams Exploratory' }
                        'M365_F1_COMM' { 'Microsoft 365 F1' }
                        'SPB' { 'Microsoft 365 Business Premium' }
                        'SMB_BUSINESS' { 'Microsoft 365 Business Basic' }
                        'SMB_BUSINESS_ESSENTIALS' { 'Microsoft 365 Business Basic' }
                        'SMB_BUSINESS_PREMIUM' { 'Microsoft 365 Business Standard' }
                        'O365_BUSINESS' { 'Microsoft 365 Apps for Business' }
                        'O365_BUSINESS_ESSENTIALS' { 'Microsoft 365 Business Basic' }
                        'O365_BUSINESS_PREMIUM' { 'Microsoft 365 Business Standard' }
                        'DEVELOPERPACK_E5' { 'Microsoft 365 E5 Developer' }
                        'STREAM' { 'Microsoft Stream' }
                        'ENTERPRISEPREMIUM_FACULTY' { 'Microsoft 365 A5 for Faculty' }
                        'ENTERPRISEPREMIUM_STUDENT' { 'Microsoft 365 A5 for Students' }
                        'ENTERPRISEPACK_FACULTY' { 'Microsoft 365 A3 for Faculty' }
                        'ENTERPRISEPACK_STUDENT' { 'Microsoft 365 A3 for Students' }
                        default { $skuPartNumber }
                    }

                    $skus[$skuId] = [PSCustomObject]@{
                        SkuId = $skuId
                        SkuPartNumber = $skuPartNumber
                        FriendlyName = $friendlyName
                        ConsumedUnits = $sku.ConsumedUnits
                        TotalUnits = if ($sku.PrepaidUnits) { $sku.PrepaidUnits.Enabled } else { 0 }
                    }
                }
            } catch {
                Write-Warning "Could not retrieve tenant SKUs: $($_.Exception.Message). Using static mapping only."
            }
        }
        
        # Add static mappings for common SKUs (these will override tenant SKUs if they exist, or add missing ones)
        foreach ($skuGuid in $staticSkuMapping.Keys) {
            if (-not $skus.ContainsKey($skuGuid)) {
                $skus[$skuGuid] = [PSCustomObject]@{
                    SkuId = $skuGuid
                    SkuPartNumber = 'UNKNOWN'
                    FriendlyName = $staticSkuMapping[$skuGuid]
                    ConsumedUnits = 0
                    TotalUnits = 0
                }
            } else {
                # Update friendly name if static mapping exists and is more descriptive
                if ($staticSkuMapping[$skuGuid] -ne $skus[$skuGuid].FriendlyName) {
                    $skus[$skuGuid].FriendlyName = $staticSkuMapping[$skuGuid]
                }
            }
        }

        return $skus
    } catch {
        Write-Warning "Failed to get tenant license SKUs: $($_.Exception.Message). Using static mapping only."
        # Even if tenant lookup fails, return static mappings
        $skus = @{}
        foreach ($skuGuid in $staticSkuMapping.Keys) {
            $skus[$skuGuid] = [PSCustomObject]@{
                SkuId = $skuGuid
                SkuPartNumber = 'UNKNOWN'
                FriendlyName = $staticSkuMapping[$skuGuid]
                ConsumedUnits = 0
                TotalUnits = 0
            }
        }
        return $skus
    }
}

# Get user license details
function Get-UserLicenseDetails {
    param(
        [Parameter(Mandatory=$true)]
        [string]$UserPrincipalName
    )

    try {
        $user = Get-MgUser -UserId $UserPrincipalName -Property Id,UserPrincipalName,DisplayName,AssignedLicenses -ErrorAction Stop

        if (-not $user.AssignedLicenses -or $user.AssignedLicenses.Count -eq 0) {
            return [PSCustomObject]@{
                UserPrincipalName = $user.UserPrincipalName
                DisplayName = $user.DisplayName
                LicenseStatus = 'Unlicensed'
                Licenses = @()
                LicenseNames = 'None'
            }
        }

        # Get SKU mapping
        $skuMapping = Get-TenantLicenseSkus

        $licenses = @()
        foreach ($assignedLicense in $user.AssignedLicenses) {
            $skuId = $assignedLicense.SkuId
            if ($skuMapping.ContainsKey($skuId)) {
                $licenses += $skuMapping[$skuId].FriendlyName
            } else {
                $licenses += "Unknown SKU: $skuId"
            }
        }

        return [PSCustomObject]@{
            UserPrincipalName = $user.UserPrincipalName
            DisplayName = $user.DisplayName
            LicenseStatus = 'Licensed'
            Licenses = $licenses
            LicenseNames = ($licenses -join '; ')
        }
    } catch {
        Write-Error "Failed to get license details for $UserPrincipalName : $($_.Exception.Message)"
        return $null
    }
}

# Get all users with their license information
function Get-AllUsersLicenseReport {
    param(
        [Parameter(Mandatory=$false)]
        [array]$SelectedUsers = @()
    )

    try {
        # Get SKU mapping once
        $skuMapping = Get-TenantLicenseSkus

        $report = @()
        $users = @()

        if ($SelectedUsers -and $SelectedUsers.Count -gt 0) {
            # Server-side filtering: Get only selected users
            Write-Host "Processing licenses for $($SelectedUsers.Count) selected user(s)..." -ForegroundColor Cyan
            foreach ($userIdentifier in $SelectedUsers) {
                $upn = if ($userIdentifier -is [string]) { $userIdentifier } elseif ($userIdentifier.UserPrincipalName) { $userIdentifier.UserPrincipalName } else { continue }
                try {
                    $user = Get-MgUser -UserId $upn -Property Id,UserPrincipalName,DisplayName,AssignedLicenses,AccountEnabled -ErrorAction Stop
                    if ($user) {
                        $users += $user
                    }
                } catch {
                    Write-Warning "Failed to get license information for ${upn}: $($_.Exception.Message)"
                }
            }
        } else {
            # Get all users if no selection
            Write-Host "Processing licenses for all users (this may take a few minutes)..." -ForegroundColor Cyan
            $users = Get-MgUser -All -Property Id,UserPrincipalName,DisplayName,AssignedLicenses,AccountEnabled -PageSize 999 -ErrorAction Stop
        }

        $totalUsers = $users.Count
        $processedCount = 0

        foreach ($user in $users) {
            $processedCount++

            # Progress reporting
            if ($processedCount % 50 -eq 0) {
                Write-Progress -Activity "Processing user licenses" -Status "$processedCount of $totalUsers users processed" -PercentComplete (($processedCount / $totalUsers) * 100)
            }

            $licenses = @()
            if ($user.AssignedLicenses -and $user.AssignedLicenses.Count -gt 0) {
                foreach ($assignedLicense in $user.AssignedLicenses) {
                    $skuId = $assignedLicense.SkuId
                    if ($skuMapping.ContainsKey($skuId)) {
                        $licenses += $skuMapping[$skuId].FriendlyName
                    } else {
                        $licenses += "Unknown SKU: $skuId"
                    }
                }
            }

            $licenseStatus = if ($licenses.Count -gt 0) { 'Licensed' } else { 'Unlicensed' }
            $licenseNames = if ($licenses.Count -gt 0) { ($licenses -join '; ') } else { 'None' }

            $report += [PSCustomObject]@{
                UserPrincipalName = $user.UserPrincipalName
                DisplayName = $user.DisplayName
                AccountEnabled = $user.AccountEnabled
                LicenseStatus = $licenseStatus
                LicenseCount = $licenses.Count
                Licenses = $licenseNames
            }
        }

        Write-Progress -Activity "Processing user licenses" -Completed
        Write-Host "Processed $($report.Count) user(s)" -ForegroundColor Green
        return $report
    } catch {
        Write-Error "Failed to generate user license report: $($_.Exception.Message)"
        return @()
    }
}

# Export user license report to CSV and convert to XLSX
function Export-UserLicenseReport {
    param(
        [Parameter(Mandatory=$true)]
        [string]$OutputFolder,
        [Parameter(Mandatory=$false)]
        [array]$SelectedUsers = @()
    )

    try {
        # Create output folder if it doesn't exist
        if (-not (Test-Path $OutputFolder)) {
            New-Item -ItemType Directory -Path $OutputFolder -Force | Out-Null
        }

        # Generate timestamp
        $timestamp = Get-Date -Format 'yyyy-MM-dd_HHmmss'
        $csvPath = Join-Path $OutputFolder "UserLicenses_$timestamp.csv"
        $xlsxPath = Join-Path $OutputFolder "UserLicenses_$timestamp.xlsx"

        # Get license report
        Write-Host "Gathering user license information..." -ForegroundColor Cyan
        $report = Get-AllUsersLicenseReport -SelectedUsers $SelectedUsers

        if ($report.Count -eq 0) {
            Write-Warning "No user data found to export."
            return $null
        }

        # Export to CSV
        Write-Host "Exporting to CSV: $csvPath" -ForegroundColor Cyan
        $report | Export-Csv -Path $csvPath -NoTypeInformation -Encoding UTF8

        # Convert to XLSX
        Write-Host "Converting to Excel format..." -ForegroundColor Cyan
        $excel = $null
        $workbook = $null

        try {
            $excel = New-Object -ComObject Excel.Application -ErrorAction Stop
            $excel.Visible = $false
            $excel.DisplayAlerts = $false

            $workbook = $excel.Workbooks.Open($csvPath)
            $workbook.SaveAs($xlsxPath, 51) # 51 = xlOpenXMLWorkbook (.xlsx)

            # Format the worksheet
            $worksheet = $workbook.Worksheets.Item(1)
            $worksheet.Name = "User Licenses"

            $usedRange = $worksheet.UsedRange
            $usedRange.Columns.AutoFit() | Out-Null
            $usedRange.Rows.AutoFit() | Out-Null

            # Format header row
            $headerRow = $worksheet.Rows.Item(1)
            $headerRow.Font.Bold = $true
            $headerRow.Interior.Color = 15773696 # Light blue
            $headerRow.Font.Color = 1 # Black
            $headerRow.Borders.LineStyle = 1

            # Add filters
            $usedRange.AutoFilter() | Out-Null

            $workbook.Save()
            $workbook.Close($false)

            Write-Host "Successfully exported user license report to: $xlsxPath" -ForegroundColor Green
            Write-Host "Total users: $($report.Count)" -ForegroundColor Cyan

            return $xlsxPath
        } catch {
            Write-Warning "Failed to convert to Excel format: $($_.Exception.Message)"
            Write-Host "CSV file available at: $csvPath" -ForegroundColor Yellow
            return $csvPath
        } finally {
            if ($workbook) {
                try { $workbook.Close($false) } catch {}
                [System.Runtime.Interopservices.Marshal]::ReleaseComObject($workbook) | Out-Null
            }
            if ($excel) {
                try { $excel.Quit() } catch {}
                [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
            }
            [System.GC]::Collect()
            [System.GC]::WaitForPendingFinalizers()
        }
    } catch {
        Write-Error "Failed to export user license report: $($_.Exception.Message)"
        return $null
    }
}

function Get-SharePointActivityLogs {
    param(
        [int]$DaysBack = 10,
        [Parameter(Mandatory=$false)]
        [DateTime]$StartDate = [DateTime]::MinValue,
        [Parameter(Mandatory=$false)]
        [DateTime]$EndDate = [DateTime]::MinValue,
        [Parameter(Mandatory=$false)]
        [array]$SelectedUsers = @()
    )

    try {
        $win = Get-ExportUtcDateWindow -DaysBack $DaysBack -StartDate $StartDate -EndDate $EndDate
        if (Get-Command Search-UnifiedAuditLog -ErrorAction SilentlyContinue) {
            Write-Host "Collecting SharePoint activity via Unified Audit Log (exact Start-End)..." -ForegroundColor Yellow
            $types = @('SharePointFileOperation','SharePoint','SharePointSharingOperation')
            return ,(Get-UnifiedAuditLogs -StartDate $win.StartLocal -EndDate $win.EndLocal -SelectedUsers $SelectedUsers -RecordTypes $types)
        }
        Write-Warning "Exchange Unified Audit not available; Reports API period buckets cannot honor exact Start-End. Using closest D7/D30/D90 covering $($win.DaysSpan) days."
        $effectiveDaysBack = $win.DaysSpan
        Write-Host "Collecting SharePoint activity logs (last $effectiveDaysBack days)..." -ForegroundColor Yellow

        # Check if Microsoft Graph is connected
        if (-not (Test-GraphSessionAvailable)) {
            throw "Microsoft Graph not connected. Cannot collect SharePoint activity logs."
        }

        # Use Invoke-MgGraphRequestCompat to call Reports API directly
        # The Reports API uses function endpoints that return CSV data (D7, D30, D90 only)
        $results = New-Object System.Collections.ArrayList

        # Determine period format (D7, D30, etc.)
        $period = if ($effectiveDaysBack -le 7) { "D7" } elseif ($effectiveDaysBack -le 30) { "D30" } else { "D90" }

        Write-Host "  Using period: $period (requested $effectiveDaysBack days)" -ForegroundColor Gray
        
        try {
            # Call the Reports API function endpoint
            # Reports API may return CSV directly or a redirect URL to download CSV
            $uri = "https://graph.microsoft.com/v1.0/reports/getSharePointActivityUserDetail(period='$period')"
            Write-Host "  Calling Reports API: $uri" -ForegroundColor Gray
            
            # Try downloading to temp file first (Reports API often returns redirect URLs)
            $tempCsvFile = Join-Path $env:TEMP "SharePointActivity_$(Get-Random).csv"
            try {
                $headers = @{ Accept = 'text/csv' }
                $null = Invoke-MgGraphRequestCompat -Method GET -Uri $uri -Headers $headers -OutputFilePath $tempCsvFile -ErrorAction Stop
                
                if (Test-Path $tempCsvFile) {
                    Write-Host "  CSV file downloaded successfully" -ForegroundColor Gray
                    $response = Get-Content $tempCsvFile -Raw -Encoding UTF8
                    Remove-Item $tempCsvFile -Force -ErrorAction SilentlyContinue
                } else {
                    Write-Host "  No file was downloaded, trying direct API call..." -ForegroundColor Yellow
                    $headers = @{ Accept = 'text/csv' }
                    $response = Invoke-MgGraphRequestCompat -Method GET -Uri $uri -Headers $headers -ErrorAction Stop
                }
            } catch {
                # If OutputFilePath fails, try direct call
                Write-Host "  OutputFilePath method failed, trying direct call: $($_.Exception.Message)" -ForegroundColor Yellow
                $headers = @{ Accept = 'text/csv' }
                $response = Invoke-MgGraphRequestCompat -Method GET -Uri $uri -Headers $headers -ErrorAction Stop
            }
            
            # Debug: Log response type and first 500 chars
            Write-Host "  Response type: $($response.GetType().FullName)" -ForegroundColor Gray
            if ($response -is [string]) {
                Write-Host "  Response length: $($response.Length) characters" -ForegroundColor Gray
                if ($response.Length -gt 0) {
                    $preview = $response.Substring(0, [Math]::Min(500, $response.Length))
                    Write-Host "  First 500 chars: $preview" -ForegroundColor DarkGray
                } else {
                    Write-Host "  Response is empty string" -ForegroundColor Yellow
                }
            } elseif ($response -is [PSCustomObject]) {
                Write-Host "  Response properties: $($response.PSObject.Properties.Name -join ', ')" -ForegroundColor Gray
                # Check if it contains a redirect URL
                if ($response.location -or $response.'@odata.nextLink') {
                    Write-Host "  Response contains redirect URL - attempting to follow..." -ForegroundColor Yellow
                    $redirectUrl = if ($response.location) { $response.location } else { $response.'@odata.nextLink' }
                    try {
                        $tempCsvFile2 = Join-Path $env:TEMP "SharePointActivity_Redirect_$(Get-Random).csv"
                        $null = Invoke-WebRequest -Uri $redirectUrl -OutFile $tempCsvFile2 -ErrorAction Stop
                        if (Test-Path $tempCsvFile2) {
                            $response = Get-Content $tempCsvFile2 -Raw -Encoding UTF8
                            Remove-Item $tempCsvFile2 -Force -ErrorAction SilentlyContinue
                            Write-Host "  Successfully downloaded CSV from redirect URL" -ForegroundColor Green
                        }
                    } catch {
                        Write-Warning "  Failed to download from redirect URL: $($_.Exception.Message)"
                    }
                }
            }
            
            # The Reports API returns CSV data as a string
            if ($response -is [string] -and $response.Length -gt 0) {
                $csvLines = $response -split "`r?`n" | Where-Object { $_.Trim() -ne "" }
                
                Write-Host "  Parsed $($csvLines.Count) CSV lines from response" -ForegroundColor Gray
                
                if ($csvLines.Count -gt 1) {
                    # Parse CSV header
                    $headers = ($csvLines[0] -split ',(?=(?:[^"]*"[^"]*")*[^"]*$)').ForEach({ $_.Trim('"') })
                    Write-Host "  Found $($headers.Count) columns in CSV header" -ForegroundColor Gray
                    
                    # Parse CSV data rows (skip header row)
                    for ($i = 1; $i -lt $csvLines.Count; $i++) {
                        $values = ($csvLines[$i] -split ',(?=(?:[^"]*"[^"]*")*[^"]*$)').ForEach({ $_.Trim('"') })
                        $row = @{}
                        for ($j = 0; $j -lt [Math]::Min($headers.Count, $values.Count); $j++) {
                            $row[$headers[$j]] = $values[$j]
                        }
                        
                        # Filter by SelectedUsers if provided
                        if ($SelectedUsers -and $SelectedUsers.Count -gt 0) {
                            $userPrincipalName = if ($row.UserPrincipalName) { $row.UserPrincipalName.ToLower() } else { "" }
                            $selectedUserSet = @{}
                            foreach ($user in $SelectedUsers) {
                                $upn = if ($user -is [string]) { $user } elseif ($user.UserPrincipalName) { $user.UserPrincipalName } else { continue }
                                $selectedUserSet[$upn.ToLower()] = $true
                            }
                            
                            if ($selectedUserSet.ContainsKey($userPrincipalName)) {
                                [void]$results.Add([PSCustomObject]$row)
                            }
                        } else {
                            [void]$results.Add([PSCustomObject]$row)
                        }
                    }
                    Write-Host "  Parsed $($results.Count) data rows from CSV" -ForegroundColor Gray
                } elseif ($csvLines.Count -eq 1) {
                    Write-Host "  CSV contains only header row - no activity data for this period" -ForegroundColor Yellow
                } else {
                    Write-Host "  CSV response is empty" -ForegroundColor Yellow
                }
            } elseif ($response -is [PSCustomObject] -or $response -is [Array]) {
                # Handle if API returns JSON instead
                Write-Host "  API returned JSON/OData format instead of CSV" -ForegroundColor Yellow
                $chunk = if ($response -is [Array]) { $response } else { @($response) }
                
                if ($chunk -and $chunk.Count -gt 0) {
                    # Filter by SelectedUsers if provided (client-side filtering for Reports API)
                    if ($SelectedUsers -and $SelectedUsers.Count -gt 0) {
                        $selectedUserSet = @{}
                        foreach ($user in $SelectedUsers) {
                            $upn = if ($user -is [string]) { $user } elseif ($user.UserPrincipalName) { $user.UserPrincipalName } else { continue }
                            $selectedUserSet[$upn.ToLower()] = $true
                        }
                        
                        $filtered = $chunk | Where-Object {
                            $userPrincipalName = if ($_.UserPrincipalName) { $_.UserPrincipalName.ToLower() } else { "" }
                            $selectedUserSet.ContainsKey($userPrincipalName)
                        }
                        
                        if ($filtered) {
                            [void]$results.AddRange($filtered)
                        }
                    } else {
                        [void]$results.AddRange($chunk)
                    }
                    Write-Host "  Added $($chunk.Count) items from JSON response" -ForegroundColor Gray
                } else {
                    Write-Host "  JSON response is empty" -ForegroundColor Yellow
                }
            } else {
                Write-Host "  Unexpected response type: $($response.GetType().FullName)" -ForegroundColor Yellow
            }
            
            Write-Host "  Collected $($results.Count) SharePoint activity entries" -ForegroundColor Gray
        } catch {
            $is429 = $_.Exception.Message -like "*429*" -or $_.Exception.Message -like "*throttle*" -or $_.Exception.Message -like "*TooManyRequests*"
            if ($is429) {
                try {
                    $response = Invoke-MgGraphRequestWithRetry -Uri $uri -MaxRetries 3 -DefaultWaitSeconds 10
                    if ($response -is [string]) {
                        $csvLines = $response -split "`r?`n" | Where-Object { $_.Trim() -ne "" }
                        if ($csvLines.Count -gt 1) {
                            $headers = ($csvLines[0] -split ',').ForEach({ $_.Trim('"') })
                            for ($i = 1; $i -lt $csvLines.Count; $i++) {
                                $values = ($csvLines[$i] -split ',(?=(?:[^"]*"[^"]*")*[^"]*$)').ForEach({ $_.Trim('"') })
                                $row = @{}
                                for ($j = 0; $j -lt [Math]::Min($headers.Count, $values.Count); $j++) { $row[$headers[$j]] = $values[$j] }
                                if (-not ($SelectedUsers -and $SelectedUsers.Count -gt 0)) { [void]$results.Add([PSCustomObject]$row) }
                            }
                        }
                    }
                } catch {
                    Write-Warning "All retries after rate limit failed (SharePoint): $($_.Exception.Message)"
                    throw
                }
            } else {
                throw
            }
        }
        
        Write-Host "  Total SharePoint activity entries collected: $($results.Count)" -ForegroundColor Green
        if ($results.Count -eq 0) {
            Write-Host "  No SharePoint activity data for this period (may be normal if no activity)" -ForegroundColor Gray
        }
        return [System.Collections.ArrayList]$results
    } catch {
        Write-Error "Failed to collect SharePoint activity logs: $($_.Exception.Message)"
        Write-Host "  Full error details: $($_.Exception.GetType().FullName)" -ForegroundColor Red
        if ($_.Exception.InnerException) {
            Write-Host "  Inner exception: $($_.Exception.InnerException.Message)" -ForegroundColor Red
        }
        throw
    }
}

function Get-OneDriveActivityLogs {
    param(
        [int]$DaysBack = 10,
        [Parameter(Mandatory=$false)]
        [DateTime]$StartDate = [DateTime]::MinValue,
        [Parameter(Mandatory=$false)]
        [DateTime]$EndDate = [DateTime]::MinValue,
        [Parameter(Mandatory=$false)]
        [array]$SelectedUsers = @()
    )

    try {
        $win = Get-ExportUtcDateWindow -DaysBack $DaysBack -StartDate $StartDate -EndDate $EndDate
        if (Get-Command Search-UnifiedAuditLog -ErrorAction SilentlyContinue) {
            Write-Host "Collecting OneDrive activity via Unified Audit Log (exact Start-End)..." -ForegroundColor Yellow
            $types = @('OneDrive','SharePointFileOperation')
            return ,(Get-UnifiedAuditLogs -StartDate $win.StartLocal -EndDate $win.EndLocal -SelectedUsers $SelectedUsers -RecordTypes $types)
        }
        Write-Warning "Exchange Unified Audit not available; Reports API period buckets cannot honor exact Start-End. Using closest D7/D30/D90 covering $($win.DaysSpan) days."
        $effectiveDaysBack = $win.DaysSpan
        Write-Host "Collecting OneDrive activity logs (last $effectiveDaysBack days)..." -ForegroundColor Yellow

        # Check if Microsoft Graph is connected
        if (-not (Test-GraphSessionAvailable)) {
            throw "Microsoft Graph not connected. Cannot collect OneDrive activity logs."
        }

        # Use Invoke-MgGraphRequestCompat to call Reports API directly (D7, D30, D90 only)
        $results = New-Object System.Collections.ArrayList

        # Determine period format (D7, D30, etc.)
        $period = if ($effectiveDaysBack -le 7) { "D7" } elseif ($effectiveDaysBack -le 30) { "D30" } else { "D90" }

        Write-Host "  Using period: $period (requested $effectiveDaysBack days)" -ForegroundColor Gray
        
        try {
            # Call the Reports API function endpoint
            # Reports API may return CSV directly or a redirect URL to download CSV
            $uri = "https://graph.microsoft.com/v1.0/reports/getOneDriveActivityUserDetail(period='$period')"
            Write-Host "  Calling Reports API: $uri" -ForegroundColor Gray
            
            # Try downloading to temp file first (Reports API often returns redirect URLs)
            $tempCsvFile = Join-Path $env:TEMP "OneDriveActivity_$(Get-Random).csv"
            try {
                $headers = @{ Accept = 'text/csv' }
                $null = Invoke-MgGraphRequestCompat -Method GET -Uri $uri -Headers $headers -OutputFilePath $tempCsvFile -ErrorAction Stop
                
                if (Test-Path $tempCsvFile) {
                    Write-Host "  CSV file downloaded successfully" -ForegroundColor Gray
                    $response = Get-Content $tempCsvFile -Raw -Encoding UTF8
                    Remove-Item $tempCsvFile -Force -ErrorAction SilentlyContinue
                } else {
                    Write-Host "  No file was downloaded, trying direct API call..." -ForegroundColor Yellow
                    $headers = @{ Accept = 'text/csv' }
                    $response = Invoke-MgGraphRequestCompat -Method GET -Uri $uri -Headers $headers -ErrorAction Stop
                }
            } catch {
                # If OutputFilePath fails, try direct call
                Write-Host "  OutputFilePath method failed, trying direct call: $($_.Exception.Message)" -ForegroundColor Yellow
                $headers = @{ Accept = 'text/csv' }
                $response = Invoke-MgGraphRequestCompat -Method GET -Uri $uri -Headers $headers -ErrorAction Stop
            }
            
            # Debug: Log response type and first 500 chars
            Write-Host "  Response type: $($response.GetType().FullName)" -ForegroundColor Gray
            if ($response -is [string]) {
                Write-Host "  Response length: $($response.Length) characters" -ForegroundColor Gray
                if ($response.Length -gt 0) {
                    $preview = $response.Substring(0, [Math]::Min(500, $response.Length))
                    Write-Host "  First 500 chars: $preview" -ForegroundColor DarkGray
                } else {
                    Write-Host "  Response is empty string" -ForegroundColor Yellow
                }
            } elseif ($response -is [PSCustomObject]) {
                Write-Host "  Response properties: $($response.PSObject.Properties.Name -join ', ')" -ForegroundColor Gray
                # Check if it contains a redirect URL
                if ($response.location -or $response.'@odata.nextLink') {
                    Write-Host "  Response contains redirect URL - attempting to follow..." -ForegroundColor Yellow
                    $redirectUrl = if ($response.location) { $response.location } else { $response.'@odata.nextLink' }
                    try {
                        $tempCsvFile2 = Join-Path $env:TEMP "OneDriveActivity_Redirect_$(Get-Random).csv"
                        $null = Invoke-WebRequest -Uri $redirectUrl -OutFile $tempCsvFile2 -ErrorAction Stop
                        if (Test-Path $tempCsvFile2) {
                            $response = Get-Content $tempCsvFile2 -Raw -Encoding UTF8
                            Remove-Item $tempCsvFile2 -Force -ErrorAction SilentlyContinue
                            Write-Host "  Successfully downloaded CSV from redirect URL" -ForegroundColor Green
                        }
                    } catch {
                        Write-Warning "  Failed to download from redirect URL: $($_.Exception.Message)"
                    }
                }
            }
            
            # The Reports API returns CSV data as a string
            if ($response -is [string] -and $response.Length -gt 0) {
                $csvLines = $response -split "`r?`n" | Where-Object { $_.Trim() -ne "" }
                
                if ($csvLines.Count -gt 1) {
                    # Parse CSV header
                    $headers = ($csvLines[0] -split ',').ForEach({ $_.Trim('"') })
                    
                    # Parse CSV data rows
                    for ($i = 1; $i -lt $csvLines.Count; $i++) {
                        $values = ($csvLines[$i] -split ',(?=(?:[^"]*"[^"]*")*[^"]*$)').ForEach({ $_.Trim('"') })
                        $row = @{}
                        for ($j = 0; $j -lt [Math]::Min($headers.Count, $values.Count); $j++) {
                            $row[$headers[$j]] = $values[$j]
                        }
                        
                        # Filter by SelectedUsers if provided
                        if ($SelectedUsers -and $SelectedUsers.Count -gt 0) {
                            $userPrincipalName = if ($row.UserPrincipalName) { $row.UserPrincipalName.ToLower() } else { "" }
                            $selectedUserSet = @{}
                            foreach ($user in $SelectedUsers) {
                                $upn = if ($user -is [string]) { $user } elseif ($user.UserPrincipalName) { $user.UserPrincipalName } else { continue }
                                $selectedUserSet[$upn.ToLower()] = $true
                            }
                            
                            if ($selectedUserSet.ContainsKey($userPrincipalName)) {
                                [void]$results.Add([PSCustomObject]$row)
                            }
                        } else {
                            [void]$results.Add([PSCustomObject]$row)
                        }
                    }
                }
            } elseif ($response -is [PSCustomObject] -or $response -is [Array]) {
                # Handle if API returns JSON instead
                $chunk = if ($response -is [Array]) { $response } else { @($response) }
                
                if ($chunk -and $chunk.Count -gt 0) {
                    # Filter by SelectedUsers if provided
                    if ($SelectedUsers -and $SelectedUsers.Count -gt 0) {
                        $selectedUserSet = @{}
                        foreach ($user in $SelectedUsers) {
                            $upn = if ($user -is [string]) { $user } elseif ($user.UserPrincipalName) { $user.UserPrincipalName } else { continue }
                            $selectedUserSet[$upn.ToLower()] = $true
                        }
                        
                        $filtered = $chunk | Where-Object {
                            $userPrincipalName = if ($_.UserPrincipalName) { $_.UserPrincipalName.ToLower() } else { "" }
                            $selectedUserSet.ContainsKey($userPrincipalName)
                        }
                        
                        if ($filtered) {
                            [void]$results.AddRange($filtered)
                        }
                    } else {
                        [void]$results.AddRange($chunk)
                    }
                }
            }
            
            Write-Host "  Collected $($results.Count) OneDrive activity entries" -ForegroundColor Gray
        } catch {
            $is429 = $_.Exception.Message -like "*429*" -or $_.Exception.Message -like "*throttle*" -or $_.Exception.Message -like "*TooManyRequests*"
            if ($is429) {
                try {
                    $response = Invoke-MgGraphRequestWithRetry -Uri $uri -MaxRetries 3 -DefaultWaitSeconds 10
                    if ($response -is [string]) {
                        $csvLines = $response -split "`r?`n" | Where-Object { $_.Trim() -ne "" }
                        if ($csvLines.Count -gt 1) {
                            $headers = ($csvLines[0] -split ',').ForEach({ $_.Trim('"') })
                            for ($i = 1; $i -lt $csvLines.Count; $i++) {
                                $values = ($csvLines[$i] -split ',(?=(?:[^"]*"[^"]*")*[^"]*$)').ForEach({ $_.Trim('"') })
                                $row = @{}
                                for ($j = 0; $j -lt [Math]::Min($headers.Count, $values.Count); $j++) { $row[$headers[$j]] = $values[$j] }
                                if (-not ($SelectedUsers -and $SelectedUsers.Count -gt 0)) { [void]$results.Add([PSCustomObject]$row) }
                            }
                        }
                    }
                } catch {
                    Write-Warning "All retries after rate limit failed (OneDrive): $($_.Exception.Message)"
                }
            } else {
                throw
            }
        }
        
        Write-Host "  Total OneDrive activity entries collected: $($results.Count)" -ForegroundColor Green
        return [System.Collections.ArrayList]$results
    } catch {
        Write-Error "Failed to collect OneDrive activity logs: $($_.Exception.Message)"
        throw
    }
}

function Get-TeamsActivityLogs {
    param(
        [int]$DaysBack = 10,
        [Parameter(Mandatory=$false)]
        [DateTime]$StartDate = [DateTime]::MinValue,
        [Parameter(Mandatory=$false)]
        [DateTime]$EndDate = [DateTime]::MinValue,
        [Parameter(Mandatory=$false)]
        [array]$SelectedUsers = @()
    )

    try {
        $win = Get-ExportUtcDateWindow -DaysBack $DaysBack -StartDate $StartDate -EndDate $EndDate
        if (Get-Command Search-UnifiedAuditLog -ErrorAction SilentlyContinue) {
            Write-Host "Collecting Teams activity via Unified Audit Log (exact Start-End)..." -ForegroundColor Yellow
            $types = @('MicrosoftTeams')
            return ,(Get-UnifiedAuditLogs -StartDate $win.StartLocal -EndDate $win.EndLocal -SelectedUsers $SelectedUsers -RecordTypes $types)
        }
        Write-Warning "Exchange Unified Audit not available; Reports API period buckets cannot honor exact Start-End. Using closest D7/D30/D90 covering $($win.DaysSpan) days."
        $effectiveDaysBack = $win.DaysSpan
        Write-Host "Collecting Teams activity logs (last $effectiveDaysBack days)..." -ForegroundColor Yellow

        # Check if Microsoft Graph is connected
        if (-not (Test-GraphSessionAvailable)) {
            throw "Microsoft Graph not connected. Cannot collect Teams activity logs."
        }

        # Use Invoke-MgGraphRequestCompat to call Reports API directly (D7, D30, D90 only)
        $results = New-Object System.Collections.ArrayList

        # Determine period format (D7, D30, etc.)
        $period = if ($effectiveDaysBack -le 7) { "D7" } elseif ($effectiveDaysBack -le 30) { "D30" } else { "D90" }

        Write-Host "  Using period: $period (requested $effectiveDaysBack days)" -ForegroundColor Gray
        
        try {
            # Call the Reports API function endpoint
            # Reports API may return CSV directly or a redirect URL to download CSV
            $uri = "https://graph.microsoft.com/v1.0/reports/getTeamsUserActivityUserDetail(period='$period')"
            Write-Host "  Calling Reports API: $uri" -ForegroundColor Gray
            
            # Try downloading to temp file first (Reports API often returns redirect URLs)
            $tempCsvFile = Join-Path $env:TEMP "TeamsActivity_$(Get-Random).csv"
            try {
                $headers = @{ Accept = 'text/csv' }
                $null = Invoke-MgGraphRequestCompat -Method GET -Uri $uri -Headers $headers -OutputFilePath $tempCsvFile -ErrorAction Stop
                
                if (Test-Path $tempCsvFile) {
                    Write-Host "  CSV file downloaded successfully" -ForegroundColor Gray
                    $response = Get-Content $tempCsvFile -Raw -Encoding UTF8
                    Remove-Item $tempCsvFile -Force -ErrorAction SilentlyContinue
                } else {
                    Write-Host "  No file was downloaded, trying direct API call..." -ForegroundColor Yellow
                    $headers = @{ Accept = 'text/csv' }
                    $response = Invoke-MgGraphRequestCompat -Method GET -Uri $uri -Headers $headers -ErrorAction Stop
                }
            } catch {
                # If OutputFilePath fails, try direct call
                Write-Host "  OutputFilePath method failed, trying direct call: $($_.Exception.Message)" -ForegroundColor Yellow
                $headers = @{ Accept = 'text/csv' }
                $response = Invoke-MgGraphRequestCompat -Method GET -Uri $uri -Headers $headers -ErrorAction Stop
            }
            
            # Debug: Log response type and first 500 chars
            Write-Host "  Response type: $($response.GetType().FullName)" -ForegroundColor Gray
            if ($response -is [string]) {
                Write-Host "  Response length: $($response.Length) characters" -ForegroundColor Gray
                if ($response.Length -gt 0) {
                    $preview = $response.Substring(0, [Math]::Min(500, $response.Length))
                    Write-Host "  First 500 chars: $preview" -ForegroundColor DarkGray
                } else {
                    Write-Host "  Response is empty string" -ForegroundColor Yellow
                }
            } elseif ($response -is [PSCustomObject]) {
                Write-Host "  Response properties: $($response.PSObject.Properties.Name -join ', ')" -ForegroundColor Gray
                # Check if it contains a redirect URL
                if ($response.location -or $response.'@odata.nextLink') {
                    Write-Host "  Response contains redirect URL - attempting to follow..." -ForegroundColor Yellow
                    $redirectUrl = if ($response.location) { $response.location } else { $response.'@odata.nextLink' }
                    try {
                        $tempCsvFile2 = Join-Path $env:TEMP "TeamsActivity_Redirect_$(Get-Random).csv"
                        $null = Invoke-WebRequest -Uri $redirectUrl -OutFile $tempCsvFile2 -ErrorAction Stop
                        if (Test-Path $tempCsvFile2) {
                            $response = Get-Content $tempCsvFile2 -Raw -Encoding UTF8
                            Remove-Item $tempCsvFile2 -Force -ErrorAction SilentlyContinue
                            Write-Host "  Successfully downloaded CSV from redirect URL" -ForegroundColor Green
                        }
                    } catch {
                        Write-Warning "  Failed to download from redirect URL: $($_.Exception.Message)"
                    }
                }
            }
            
            # The Reports API returns CSV data as a string
            if ($response -is [string] -and $response.Length -gt 0) {
                $csvLines = $response -split "`r?`n" | Where-Object { $_.Trim() -ne "" }
                
                if ($csvLines.Count -gt 1) {
                    # Parse CSV header
                    $headers = ($csvLines[0] -split ',').ForEach({ $_.Trim('"') })
                    
                    # Parse CSV data rows
                    for ($i = 1; $i -lt $csvLines.Count; $i++) {
                        $values = ($csvLines[$i] -split ',(?=(?:[^"]*"[^"]*")*[^"]*$)').ForEach({ $_.Trim('"') })
                        $row = @{}
                        for ($j = 0; $j -lt [Math]::Min($headers.Count, $values.Count); $j++) {
                            $row[$headers[$j]] = $values[$j]
                        }
                        
                        # Filter by SelectedUsers if provided
                        if ($SelectedUsers -and $SelectedUsers.Count -gt 0) {
                            $userPrincipalName = if ($row.UserPrincipalName) { $row.UserPrincipalName.ToLower() } else { "" }
                            $selectedUserSet = @{}
                            foreach ($user in $SelectedUsers) {
                                $upn = if ($user -is [string]) { $user } elseif ($user.UserPrincipalName) { $user.UserPrincipalName } else { continue }
                                $selectedUserSet[$upn.ToLower()] = $true
                            }
                            
                            if ($selectedUserSet.ContainsKey($userPrincipalName)) {
                                [void]$results.Add([PSCustomObject]$row)
                            }
                        } else {
                            [void]$results.Add([PSCustomObject]$row)
                        }
                    }
                }
            } elseif ($response -is [PSCustomObject] -or $response -is [Array]) {
                # Handle if API returns JSON instead
                $chunk = if ($response -is [Array]) { $response } else { @($response) }
                
                if ($chunk -and $chunk.Count -gt 0) {
                    # Filter by SelectedUsers if provided
                    if ($SelectedUsers -and $SelectedUsers.Count -gt 0) {
                        $selectedUserSet = @{}
                        foreach ($user in $SelectedUsers) {
                            $upn = if ($user -is [string]) { $user } elseif ($user.UserPrincipalName) { $user.UserPrincipalName } else { continue }
                            $selectedUserSet[$upn.ToLower()] = $true
                        }
                        
                        $filtered = $chunk | Where-Object {
                            $userPrincipalName = if ($_.UserPrincipalName) { $_.UserPrincipalName.ToLower() } else { "" }
                            $selectedUserSet.ContainsKey($userPrincipalName)
                        }
                        
                        if ($filtered) {
                            [void]$results.AddRange($filtered)
                        }
                    } else {
                        [void]$results.AddRange($chunk)
                    }
                }
            }
            
            Write-Host "  Collected $($results.Count) Teams activity entries" -ForegroundColor Gray
        } catch {
            $is429 = $_.Exception.Message -like "*429*" -or $_.Exception.Message -like "*throttle*" -or $_.Exception.Message -like "*TooManyRequests*"
            if ($is429) {
                try {
                    $response = Invoke-MgGraphRequestWithRetry -Uri $uri -MaxRetries 3 -DefaultWaitSeconds 10
                    if ($response -is [string]) {
                        $csvLines = $response -split "`r?`n" | Where-Object { $_.Trim() -ne "" }
                        if ($csvLines.Count -gt 1) {
                            $headers = ($csvLines[0] -split ',').ForEach({ $_.Trim('"') })
                            for ($i = 1; $i -lt $csvLines.Count; $i++) {
                                $values = ($csvLines[$i] -split ',(?=(?:[^"]*"[^"]*")*[^"]*$)').ForEach({ $_.Trim('"') })
                                $row = @{}
                                for ($j = 0; $j -lt [Math]::Min($headers.Count, $values.Count); $j++) { $row[$headers[$j]] = $values[$j] }
                                if (-not ($SelectedUsers -and $SelectedUsers.Count -gt 0)) { [void]$results.Add([PSCustomObject]$row) }
                            }
                        }
                    }
                } catch {
                    Write-Warning "All retries after rate limit failed (Teams): $($_.Exception.Message)"
                }
            } else {
                throw
            }
        }
        
        Write-Host "  Total Teams activity entries collected: $($results.Count)" -ForegroundColor Green
        return [System.Collections.ArrayList]$results
    } catch {
        Write-Error "Failed to collect Teams activity logs: $($_.Exception.Message)"
        throw
    }
}

function Get-SharePointSharingLinks {
    param(
        [Parameter(Mandatory=$false)]
        [array]$SelectedUsers = @(),
        [Parameter(Mandatory=$false)]
        [int]$MaxSitesWithoutUserFilter = 40
    )
    
    try {
        Write-Host "Collecting SharePoint sharing links..." -ForegroundColor Yellow
        
        # Check if Microsoft Graph is connected
        if (-not (Test-GraphSessionAvailable)) {
            throw "Microsoft Graph not connected. Cannot collect SharePoint sharing links."
        }
        
        # Ensure Sites module is available
        # NOTE: Using defensive import pattern (check cmdlet existence before importing) to avoid unnecessary imports
        if (-not (Get-Command Get-MgSite -ErrorAction SilentlyContinue)) {
            Import-Module Microsoft.Graph.Sites -ErrorAction SilentlyContinue | Out-Null
        }
        
        $results = New-Object System.Collections.ArrayList
        $selectedUpnSet = @{}
        if ($SelectedUsers -and $SelectedUsers.Count -gt 0) {
            foreach ($user in $SelectedUsers) {
                $upn = if ($user -is [string]) { $user } elseif ($user.UserPrincipalName) { $user.UserPrincipalName } else { continue }
                $selectedUpnSet[$upn.ToLower()] = $true
            }
        }
        
        Write-Host "  Enumerating SharePoint sites..." -ForegroundColor Gray
        try {
            $sites = @(Get-MgSite -All -ErrorAction Stop)
            # Prefer personal (-my) sites when investigating selected users; always cap to avoid full-tenant N+1.
            if ($selectedUpnSet.Count -gt 0) {
                $personal = @($sites | Where-Object { $_.WebUrl -and $_.WebUrl -match '-my\.sharepoint\.com' })
                $other = @($sites | Where-Object { -not ($_.WebUrl -and $_.WebUrl -match '-my\.sharepoint\.com') })
                $sites = @($personal + $other)
            }
            if ($sites.Count -gt $MaxSitesWithoutUserFilter) {
                Write-Warning ("  Tenant has {0} sites; processing first {1}. Pass fewer sites via SelectedUsers scoping or raise MaxSitesWithoutUserFilter." -f $sites.Count, $MaxSitesWithoutUserFilter)
                $sites = $sites | Select-Object -First $MaxSitesWithoutUserFilter
            }
            Write-Host ("  Processing {0} SharePoint site(s)..." -f $sites.Count) -ForegroundColor Gray
            
            $siteCount = 0
            foreach ($site in $sites) {
                $siteCount++
                if ($siteCount % 10 -eq 0) {
                    Write-Host "  Processing site $siteCount of $($sites.Count)..." -ForegroundColor Gray
                }
                
                try {
                    # Get site permissions/sharing
                    $permissions = Get-MgSitePermission -SiteId $site.Id -All -ErrorAction SilentlyContinue
                    
                    if ($permissions) {
                        foreach ($perm in $permissions) {
                            $grantedTo = if ($perm.GrantedToV2 -and $perm.GrantedToV2.User) { $perm.GrantedToV2.User } else { $null }
                            $userPrincipalName = if ($grantedTo -and $grantedTo.UserPrincipalName) { $grantedTo.UserPrincipalName } else { '' }

                            # Filter by SelectedUsers if provided
                            if ($selectedUpnSet.Count -gt 0) {
                                $matches = $false
                                if ($userPrincipalName -and $selectedUpnSet.ContainsKey($userPrincipalName.ToLower())) {
                                    $matches = $true
                                }
                                # Keep anonymous/org links on personal sites when investigating those users
                                if (-not $matches -and $perm.Link -and $site.WebUrl -match '-my\.sharepoint\.com') {
                                    $matches = $true
                                }
                                if (-not $matches) { continue }
                            }
                            
                            $shareLink = [PSCustomObject]@{
                                SiteId = $site.Id
                                SiteDisplayName = $site.DisplayName
                                SiteWebUrl = $site.WebUrl
                                PermissionId = $perm.Id
                                Roles = $perm.Roles -join '; '
                                LinkScope = if ($perm.Link) { $perm.Link.Scope } else { "Unknown" }
                                LinkType = if ($perm.Link) { $perm.Link.Type } else { "Unknown" }
                                GrantedToPrincipalName = if ($grantedTo -and $grantedTo.UserPrincipalName) { $grantedTo.UserPrincipalName } else { "Unknown" }
                                GrantedToPrincipalId = if ($grantedTo -and $grantedTo.Id) { $grantedTo.Id } else { "Unknown" }
                            }
                            [void]$results.Add($shareLink)
                        }
                    }
                } catch {
                    Write-Warning "  Failed to get permissions for site $($site.DisplayName): $($_.Exception.Message)"
                }
            }
        } catch {
            Write-Warning "Failed to enumerate SharePoint sites: $($_.Exception.Message)"
        }
        
        Write-Host "  Total SharePoint sharing links collected: $($results.Count)" -ForegroundColor Green
        return [System.Collections.ArrayList]$results
    } catch {
        Write-Error "Failed to collect SharePoint sharing links: $($_.Exception.Message)"
        throw
    }
}

function Get-SecurityAlerts {
    param(
        [int]$DaysBack = 10,
        [Parameter(Mandatory=$false)]
        [DateTime]$StartDate = [DateTime]::MinValue,
        [Parameter(Mandatory=$false)]
        [DateTime]$EndDate = [DateTime]::MinValue,
        [Parameter(Mandatory=$false)]
        [array]$SelectedUsers = @()
    )
    
    try {
        $win = Get-ExportUtcDateWindow -DaysBack $DaysBack -StartDate $StartDate -EndDate $EndDate
        $startIso = $win.StartIso
        $endIso = $win.EndIso
        $fmt = "yyyy-MM-dd"
        Write-Host ("Collecting security alerts ({0} to {1})..." -f $win.StartLocal.ToString($fmt), $win.EndLocal.ToString($fmt)) -ForegroundColor Yellow
        
        # Check if Microsoft Graph is connected
        if (-not (Test-GraphSessionAvailable)) {
            throw "Microsoft Graph not connected. Cannot collect security alerts."
        }
        
        # Ensure Security module is available
        # NOTE: Using defensive import pattern (check cmdlet existence before importing) to avoid unnecessary imports
        if (-not (Get-Command Get-MgSecurityAlert -ErrorAction SilentlyContinue)) {
            Import-Module Microsoft.Graph.Security -ErrorAction SilentlyContinue | Out-Null
        }
        $filter = "createdDateTime ge $startIso and createdDateTime le $endIso"
        
        Write-Host "  Querying Microsoft Graph Security API for alerts..." -ForegroundColor Gray
        
        # Graph handles pagination automatically with -All
        $alerts = Get-MgSecurityAlert -Filter $filter -All -ErrorAction Stop
        
        $results = New-Object System.Collections.ArrayList
        
        if ($alerts) {
            Write-Host "  Retrieved $($alerts.Count) security alerts" -ForegroundColor Gray
            
            # Filter by SelectedUsers if provided
            if ($SelectedUsers -and $SelectedUsers.Count -gt 0) {
                $selectedUserSet = @{}
                foreach ($user in $SelectedUsers) {
                    $upn = if ($user -is [string]) { $user } elseif ($user.UserPrincipalName) { $user.UserPrincipalName } else { continue }
                    $selectedUserSet[$upn.ToLower()] = $true
                }
                
                $alerts = $alerts | Where-Object {
                    $alert = $_
                    $matches = $false
                    
                    # Check UserPrincipalNames array
                    if ($alert.UserPrincipalNames) {
                        foreach ($upn in $alert.UserPrincipalNames) {
                            if ($selectedUserSet.ContainsKey($upn.ToLower())) {
                                $matches = $true
                                break
                            }
                        }
                    }
                    
                    # Check UserDisplayNames array
                    if (-not $matches -and $alert.UserDisplayNames) {
                        foreach ($displayName in $alert.UserDisplayNames) {
                            # Try to match by display name (less reliable)
                            foreach ($selectedUpn in $selectedUserSet.Keys) {
                                if ($displayName -like "*$selectedUpn*") {
                                    $matches = $true
                                    break
                                }
                            }
                            if ($matches) { break }
                        }
                    }
                    
                    $matches
                }
            }
            
            # Flatten alerts for export
            foreach ($alert in $alerts) {
                try {
                    $alertEntry = [PSCustomObject]@{
                        Id = $alert.Id
                        Title = $alert.Title
                        Description = $alert.Description
                        Severity = $alert.Severity
                        Status = $alert.Status
                        Category = $alert.Category
                        CreatedDateTime = $alert.CreatedDateTime
                        LastUpdateDateTime = $alert.LastUpdateDateTime
                        UserPrincipalNames = if ($alert.UserPrincipalNames) { $alert.UserPrincipalNames -join '; ' } else { "Unknown" }
                        UserDisplayNames = if ($alert.UserDisplayNames) { $alert.UserDisplayNames -join '; ' } else { "Unknown" }
                        VendorInformation = if ($alert.VendorInformation) { "$($alert.VendorInformation.Provider) - $($alert.VendorInformation.Vendor)" } else { "Unknown" }
                        ActivityGroupName = if ($alert.ActivityGroupName) { $alert.ActivityGroupName } else { "Unknown" }
                    }
                    [void]$results.Add($alertEntry)
                } catch {
                    Write-Warning "  Error processing security alert entry: $($_.Exception.Message)"
                }
            }
        }
        
        Write-Host "  Total security alerts collected: $($results.Count)" -ForegroundColor Green
        return [System.Collections.ArrayList]$results
    } catch {
        Write-Error "Failed to collect security alerts: $($_.Exception.Message)"
        throw
    }
}

function Get-SecurityIncidents {
    param(
        [int]$DaysBack = 10,
        [Parameter(Mandatory=$false)]
        [DateTime]$StartDate = [DateTime]::MinValue,
        [Parameter(Mandatory=$false)]
        [DateTime]$EndDate = [DateTime]::MinValue
    )
    
    try {
        $win = Get-ExportUtcDateWindow -DaysBack $DaysBack -StartDate $StartDate -EndDate $EndDate
        $startIso = $win.StartIso
        $endIso = $win.EndIso
        $fmt = "yyyy-MM-dd"
        Write-Host ("Collecting security incidents ({0} to {1})..." -f $win.StartLocal.ToString($fmt), $win.EndLocal.ToString($fmt)) -ForegroundColor Yellow
        
        # Check if Microsoft Graph is connected
        if (-not (Test-GraphSessionAvailable)) {
            throw "Microsoft Graph not connected. Cannot collect security incidents."
        }
        
        # Ensure Security module is available
        # NOTE: Using defensive import pattern (check cmdlet existence before importing) to avoid unnecessary imports
        if (-not (Get-Command Get-MgSecurityIncident -ErrorAction SilentlyContinue)) {
            Import-Module Microsoft.Graph.Security -ErrorAction SilentlyContinue | Out-Null
        }
        $filter = "createdDateTime ge $startIso and createdDateTime le $endIso"
        
        Write-Host "  Querying Microsoft Graph Security API for incidents..." -ForegroundColor Gray
        
        # Graph handles pagination automatically with -All
        $incidents = Get-MgSecurityIncident -Filter $filter -All -ErrorAction Stop
        
        $results = New-Object System.Collections.ArrayList
        
        if ($incidents) {
            Write-Host "  Retrieved $($incidents.Count) security incidents" -ForegroundColor Gray
            
            # Flatten incidents for export
            foreach ($incident in $incidents) {
                try {
                    $incidentEntry = [PSCustomObject]@{
                        Id = $incident.Id
                        DisplayName = $incident.DisplayName
                        Description = $incident.Description
                        Severity = $incident.Severity
                        Status = $incident.Status
                        Classification = $incident.Classification
                        Determination = $incident.Determination
                        CreatedDateTime = $incident.CreatedDateTime
                        LastUpdateDateTime = $incident.LastUpdateDateTime
                        AssignedTo = if ($incident.AssignedTo) { $incident.AssignedTo } else { "Unassigned" }
                        AlertsCount = if ($incident.Alerts) { $incident.Alerts.Count } else { 0 }
                    }
                    [void]$results.Add($incidentEntry)
                } catch {
                    Write-Warning "  Error processing security incident entry: $($_.Exception.Message)"
                }
            }
        }
        
        Write-Host "  Total security incidents collected: $($results.Count)" -ForegroundColor Green
        return [System.Collections.ArrayList]$results
    } catch {
        Write-Error "Failed to collect security incidents: $($_.Exception.Message)"
        throw
    }
}

function Get-AnonymousSharePointSharing {
    <#
    .SYNOPSIS
        Anonymous / anyone-link SharePoint sharing events from Unified Audit (independent of other reports).
    .NOTES
        Only AnonymousLink* operations are included. CompanyLinkCreated / SecureLinkCreated are org or named-recipient
        sharing and belong in SharePointFileSharingLinks / general UAL — not this export.
    #>
    param(
        [int]$DaysBack = 10,
        [Parameter(Mandatory=$false)]
        [DateTime]$StartDate = [DateTime]::MinValue,
        [Parameter(Mandatory=$false)]
        [DateTime]$EndDate = [DateTime]::MinValue,
        [Parameter(Mandatory=$false)]
        [array]$SelectedUsers = @()
    )

    try {
        $win = Get-ExportUtcDateWindow -DaysBack $DaysBack -StartDate $StartDate -EndDate $EndDate
        $fmt = "yyyy-MM-dd"
        Write-Host ("Collecting anonymous SharePoint sharing events ({0} to {1}) via Unified Audit..." -f $win.StartLocal.ToString($fmt), $win.EndLocal.ToString($fmt)) -ForegroundColor Yellow

        if (-not (Get-Command Search-UnifiedAuditLog -ErrorAction SilentlyContinue)) {
            Write-Warning "Search-UnifiedAuditLog not available. Anonymous SharePoint sharing requires Exchange Online Unified Audit."
            return @()
        }

        # SharePointSharingOperation is the authoritative source for anonymous/anyone links (not Entra directoryAudit).
        $ual = Get-UnifiedAuditLogs -StartDate $win.StartLocal -EndDate $win.EndLocal -SelectedUsers $SelectedUsers -RecordTypes @('SharePointSharingOperation')
        $results = New-Object System.Collections.ArrayList
        # Only true anyone/anonymous link ops — do not include CompanyLinkCreated / SecureLinkCreated
        $anonOpPattern = 'AnonymousLink'

        foreach ($row in @($ual)) {
            try {
                $ops = [string]$row.Operations
                if ([string]::IsNullOrWhiteSpace($ops)) { $ops = [string]$row.Operation }
                if ($ops -notmatch $anonOpPattern) { continue }

                $linkUrl = ''
                $siteUrl = ''
                $objectId = [string]$row.ObjectId
                $clientIp = ''
                $eventData = $null
                if ($row.AuditData) {
                    try {
                        $eventData = if ($row.AuditData -is [string]) { $row.AuditData | ConvertFrom-Json -ErrorAction Stop } else { $row.AuditData }
                        if ($eventData.ObjectId) { $objectId = [string]$eventData.ObjectId }
                        if ($eventData.SiteUrl) { $siteUrl = [string]$eventData.SiteUrl }
                        if ($eventData.DestinationFileUrl) { $linkUrl = [string]$eventData.DestinationFileUrl }
                        elseif ($eventData.SourceFileName) { $linkUrl = [string]$eventData.SourceFileName }
                        if ($eventData.ClientIP) { $clientIp = [string]$eventData.ClientIP }
                    } catch { }
                }

                [void]$results.Add([PSCustomObject]@{
                    ActivityDateTime       = $row.CreationDate
                    ActivityDisplayName    = $ops
                    InitiatedBy            = $row.UserIds
                    InitiatedByDisplayName = $row.UserIds
                    IPAddress              = $clientIp
                    TargetResource         = $objectId
                    FilePath               = $objectId
                    SiteUrl                = $siteUrl
                    LinkUrl                = $linkUrl
                    SharedWith             = if ($eventData -and $eventData.TargetUserOrGroupName) { [string]$eventData.TargetUserOrGroupName } else { '' }
                    IsAnonymous            = ($ops -match 'AnonymousLink')
                    Result                 = 'Success'
                    ResultReason           = ''
                    Category               = [string]$row.RecordType
                    CorrelationId          = [string]$row.Identity
                    RecordType             = [string]$row.RecordType
                })
            } catch {
                Write-Warning "  Error processing anonymous sharing UAL entry: $($_.Exception.Message)"
            }
        }

        Write-Host "  Total anonymous sharing events collected: $($results.Count)" -ForegroundColor Green
        return [System.Collections.ArrayList]$results
    } catch {
        Write-Error "Failed to collect anonymous SharePoint sharing events: $($_.Exception.Message)"
        return @()
    }
}

function Get-SharePointFileSharingLinks {
    <#
    .SYNOPSIS
        Current file/folder sharing *links* (permission.Link) from Graph drives.
    .DESCRIPTION
        Independent of UAL history reports. When SelectedUsers is set, scopes to each user's
        default OneDrive only (efficient). Without users, samples site document libraries
        (root children only) with a site cap to avoid full-tenant N+1 crawls.
    #>
    param(
        [Parameter(Mandatory=$false)]
        [array]$SelectedUsers = @(),
        [Parameter(Mandatory=$false)]
        [int]$MaxSitesWithoutUserFilter = 40
    )

    try {
        Write-Host "Collecting SharePoint/OneDrive file sharing links..." -ForegroundColor Yellow

        if (-not (Test-GraphSessionAvailable)) {
            Write-Warning "Microsoft Graph not connected. Cannot collect file sharing links."
            return @()
        }

        if (-not (Get-Command Get-MgDriveRootChild -ErrorAction SilentlyContinue)) {
            Import-Module Microsoft.Graph.Files -ErrorAction SilentlyContinue | Out-Null
        }
        if (-not (Get-Command Get-MgSite -ErrorAction SilentlyContinue)) {
            Import-Module Microsoft.Graph.Sites -ErrorAction SilentlyContinue | Out-Null
        }

        $results = New-Object System.Collections.ArrayList
        $driveTargets = New-Object System.Collections.ArrayList

        if ($SelectedUsers -and $SelectedUsers.Count -gt 0) {
            Write-Host "  Scoping to $($SelectedUsers.Count) user OneDrive drive(s)..." -ForegroundColor Gray
            foreach ($user in $SelectedUsers) {
                $upn = if ($user -is [string]) { $user } elseif ($user.UserPrincipalName) { $user.UserPrincipalName } else { continue }
                try {
                    $drive = $null
                    if (Get-Command Get-MgUserDefaultDrive -ErrorAction SilentlyContinue) {
                        $drive = Get-MgUserDefaultDrive -UserId $upn -ErrorAction Stop
                    } else {
                        $resp = Invoke-MgGraphRequestCompat -Method GET -Uri "https://graph.microsoft.com/v1.0/users/$([uri]::EscapeDataString($upn))/drive" -ErrorAction Stop
                        if ($resp) {
                            $drive = [PSCustomObject]@{
                                Id = $resp.id
                                Name = $resp.name
                                WebUrl = $resp.webUrl
                            }
                        }
                    }
                    if ($drive -and $drive.Id) {
                        [void]$driveTargets.Add([PSCustomObject]@{
                            DriveId = $drive.Id
                            DriveName = $drive.Name
                            SiteId = ''
                            SiteDisplayName = $upn
                            SiteWebUrl = $drive.WebUrl
                            OwnerUpn = $upn
                        })
                    }
                } catch {
                    Write-Warning "  Could not resolve OneDrive for ${upn}: $($_.Exception.Message)"
                }
            }
        } else {
            Write-Host ("  No SelectedUsers - enumerating site document libraries, cap {0} sites, root items only..." -f $MaxSitesWithoutUserFilter) -ForegroundColor Yellow
            try {
                $sites = @(Get-MgSite -All -ErrorAction Stop)
                if ($sites.Count -gt $MaxSitesWithoutUserFilter) {
                    Write-Warning "  Tenant has $($sites.Count) sites; processing first $MaxSitesWithoutUserFilter. Pass SelectedUsers for accurate per-user OneDrive scoping."
                    $sites = $sites | Select-Object -First $MaxSitesWithoutUserFilter
                }
                foreach ($site in $sites) {
                    try {
                        $drives = @(Get-MgSiteDrive -SiteId $site.Id -All -ErrorAction SilentlyContinue)
                        foreach ($drive in $drives) {
                            [void]$driveTargets.Add([PSCustomObject]@{
                                DriveId = $drive.Id
                                DriveName = $drive.Name
                                SiteId = $site.Id
                                SiteDisplayName = $site.DisplayName
                                SiteWebUrl = $site.WebUrl
                                OwnerUpn = ''
                            })
                        }
                    } catch { continue }
                }
            } catch {
                Write-Warning "Failed to enumerate SharePoint sites: $($_.Exception.Message)"
            }
        }

        $driveIndex = 0
        foreach ($target in $driveTargets) {
            $driveIndex++
            if ($driveIndex % 5 -eq 0 -or $driveIndex -eq 1) {
                Write-Host "  Scanning drive $driveIndex of $($driveTargets.Count) ($($target.DriveName))..." -ForegroundColor Gray
            }
            try {
                $rootItems = @(Get-MgDriveRootChild -DriveId $target.DriveId -All -ErrorAction SilentlyContinue)
                foreach ($item in $rootItems) {
                    try {
                        $permissions = @(Get-MgDriveItemPermission -DriveId $target.DriveId -DriveItemId $item.Id -All -ErrorAction SilentlyContinue)
                        foreach ($perm in $permissions) {
                            if (-not $perm.Link) { continue }
                            $grantedTo = $null
                            if ($perm.GrantedToV2 -and $perm.GrantedToV2.User) { $grantedTo = $perm.GrantedToV2.User }
                            elseif ($perm.GrantedTo -and $perm.GrantedTo.User) { $grantedTo = $perm.GrantedTo.User }

                            [void]$results.Add([PSCustomObject]@{
                                SiteId                 = $target.SiteId
                                SiteDisplayName        = $target.SiteDisplayName
                                SiteWebUrl             = $target.SiteWebUrl
                                DriveId                = $target.DriveId
                                DriveName              = $target.DriveName
                                ItemId                 = $item.Id
                                ItemName               = $item.Name
                                ItemWebUrl             = $item.WebUrl
                                PermissionId           = $perm.Id
                                LinkType               = $perm.Link.Type
                                LinkScope              = $perm.Link.Scope
                                IsAnonymous            = ($perm.Link.Scope -eq 'anonymous')
                                Roles                  = if ($perm.Roles) { $perm.Roles -join '; ' } else { '' }
                                GrantedToPrincipalName = if ($grantedTo -and $grantedTo.UserPrincipalName) { $grantedTo.UserPrincipalName } elseif ($target.OwnerUpn) { $target.OwnerUpn } else { 'Anyone (Link)' }
                                GrantedToPrincipalId   = if ($grantedTo -and $grantedTo.Id) { $grantedTo.Id } else { 'N/A' }
                                ShareId                = if ($perm.Link.WebUrl) { $perm.Link.WebUrl } else { '' }
                            })
                        }
                    } catch { continue }
                }
            } catch { continue }
        }

        Write-Host "  Total file sharing links collected: $($results.Count)" -ForegroundColor Green
        return [System.Collections.ArrayList]$results
    } catch {
        Write-Error "Failed to collect SharePoint file sharing links: $($_.Exception.Message)"
        return @()
    }
}

function Get-DLPViolations {
    # DLP hits from Unified Audit ComplianceDLP record types, plus optional Graph security alerts.
    # Each source is independent (UAL does not gate alerts). Entra directoryAudit is not used.
    param(
        [int]$DaysBack = 10,
        [Parameter(Mandatory=$false)]
        [DateTime]$StartDate = [DateTime]::MinValue,
        [Parameter(Mandatory=$false)]
        [DateTime]$EndDate = [DateTime]::MinValue,
        [Parameter(Mandatory=$false)]
        [array]$SelectedUsers = @()
    )

    try {
        $win = Get-ExportUtcDateWindow -DaysBack $DaysBack -StartDate $StartDate -EndDate $EndDate
        $startIso = $win.StartIso
        $endIso = $win.EndIso
        $fmt = 'yyyy-MM-dd'
        Write-Host ('Collecting DLP policy violations ({0} to {1})...' -f $win.StartLocal.ToString($fmt), $win.EndLocal.ToString($fmt)) -ForegroundColor Yellow

        $results = New-Object System.Collections.ArrayList
        $selectedUserSet = @{}
        if ($SelectedUsers -and $SelectedUsers.Count -gt 0) {
            foreach ($user in $SelectedUsers) {
                $upn = if ($user -is [string]) { $user } elseif ($user.UserPrincipalName) { $user.UserPrincipalName } else { continue }
                $selectedUserSet[$upn.ToLower()] = $true
            }
        }

        # Source 1: Unified Audit (primary / accurate for Purview DLP)
        if (Get-Command Search-UnifiedAuditLog -ErrorAction SilentlyContinue) {
            Write-Host '  Querying Unified Audit for ComplianceDLP record types...' -ForegroundColor Gray
            $dlpRecordTypes = @(
                'ComplianceDLPSharePoint',
                'ComplianceDLPExchange',
                'ComplianceDLPEndpoint',
                'ComplianceDLPSharePointClassification',
                'DlpEndpoint'
            )
            try {
                $ual = Get-UnifiedAuditLogs -StartDate $win.StartLocal -EndDate $win.EndLocal -SelectedUsers $SelectedUsers -RecordTypes $dlpRecordTypes
                foreach ($row in @($ual)) {
                    try {
                        $ops = [string]$row.Operations
                        if ([string]::IsNullOrWhiteSpace($ops)) { $ops = [string]$row.Operation }
                        $policyName = ''
                        $ruleName = ''
                        $sensitiveInfoType = ''
                        $filePath = [string]$row.ObjectId
                        $severity = 'Medium'
                        if ($row.AuditData) {
                            try {
                                $eventData = if ($row.AuditData -is [string]) { $row.AuditData | ConvertFrom-Json -ErrorAction Stop } else { $row.AuditData }
                                if ($eventData.PolicyDetails) {
                                    $pd = @($eventData.PolicyDetails)[0]
                                    if ($pd.PolicyName) { $policyName = [string]$pd.PolicyName }
                                    if ($pd.Rules) {
                                        $rule = @($pd.Rules)[0]
                                        if ($rule.RuleName) { $ruleName = [string]$rule.RuleName }
                                    }
                                }
                                if ($eventData.SensitivityLabelEventData -and $eventData.SensitivityLabelEventData.SensitivityLabelId) {
                                    $sensitiveInfoType = [string]$eventData.SensitivityLabelEventData.SensitivityLabelId
                                }
                                if ($eventData.ObjectId) { $filePath = [string]$eventData.ObjectId }
                                if ($eventData.Severity) { $severity = [string]$eventData.Severity }
                            } catch { }
                        }
                        [void]$results.Add([PSCustomObject]@{
                            Source                     = 'Unified Audit'
                            ActivityDateTime           = $row.CreationDate
                            ActivityDisplayName        = $ops
                            InitiatedBy                = $row.UserIds
                            Description                = $ops
                            Severity                   = $severity
                            Status                     = 'Logged'
                            Category                   = [string]$row.RecordType
                            PolicyName                 = $policyName
                            RuleName                   = $ruleName
                            SensitiveInformationType   = $sensitiveInfoType
                            TargetResource             = $filePath
                            FilePath                   = $filePath
                            Result                     = 'Success'
                            ResultReason               = ''
                            CorrelationId              = [string]$row.Identity
                        })
                    } catch {
                        Write-Warning ("  Error processing DLP UAL entry: {0}" -f $_.Exception.Message)
                    }
                }
                Write-Host ("  Unified Audit DLP rows: {0}" -f @($ual).Count) -ForegroundColor Gray
            } catch {
                Write-Warning ("  Unified Audit DLP query failed: {0}" -f $_.Exception.Message)
            }
        } else {
            Write-Warning '  Search-UnifiedAuditLog not available - skipping primary DLP source.'
        }

        # Source 2: Graph security alerts (independent; does not require UAL success)
        if (Test-GraphSessionAvailable) {
            try {
                if (-not (Get-Command Get-MgSecurityAlert -ErrorAction SilentlyContinue)) {
                    Import-Module Microsoft.Graph.Security -ErrorAction SilentlyContinue | Out-Null
                }
                Write-Host '  Querying Graph security alerts for DLP enrichment...' -ForegroundColor Gray
                $alertFilter = "createdDateTime ge $startIso and createdDateTime le $endIso"
                $alerts = @(Get-MgSecurityAlert -Filter $alertFilter -All -ErrorAction SilentlyContinue)
                $dlpAlerts = $alerts | Where-Object {
                    $cat = [string]$_.Category
                    $title = [string]$_.Title
                    ($cat -match 'DataLossPrevention|DLP|Data loss') -or ($title -match 'DLP|Data Loss Prevention|sensitive info')
                }
                if ($selectedUserSet.Count -gt 0) {
                    $dlpAlerts = $dlpAlerts | Where-Object {
                        $match = $false
                        foreach ($upn in @($_.UserPrincipalNames)) {
                            if ($upn -and $selectedUserSet.ContainsKey($upn.ToLower())) { $match = $true; break }
                        }
                        $match
                    }
                }
                foreach ($alert in @($dlpAlerts)) {
                    [void]$results.Add([PSCustomObject]@{
                        Source                     = 'Security Alert'
                        ActivityDateTime           = $alert.CreatedDateTime
                        ActivityDisplayName        = $alert.Title
                        InitiatedBy                = if ($alert.UserPrincipalNames) { $alert.UserPrincipalNames -join '; ' } else { 'Unknown' }
                        Description                = $alert.Description
                        Severity                   = $alert.Severity
                        Status                     = $alert.Status
                        Category                   = $alert.Category
                        PolicyName                 = if ($alert.ActivityGroupName) { $alert.ActivityGroupName } else { '' }
                        RuleName                   = ''
                        SensitiveInformationType   = ''
                        TargetResource             = if ($alert.UserDisplayNames) { $alert.UserDisplayNames -join '; ' } else { '' }
                        FilePath                   = ''
                        Result                     = $alert.Status
                        ResultReason               = ''
                        CorrelationId              = $alert.Id
                    })
                }
                Write-Host ("  DLP-related security alerts: {0}" -f @($dlpAlerts).Count) -ForegroundColor Gray
            } catch {
                Write-Warning ("  Could not query DLP security alerts: {0}" -f $_.Exception.Message)
            }
        }

        Write-Host ("  Total DLP violations collected: {0}" -f $results.Count) -ForegroundColor Green
        return [System.Collections.ArrayList]$results
    } catch {
        Write-Error ("Failed to collect DLP violations: {0}" -f $_.Exception.Message)
        return @()
    }
}

Export-ModuleMember -Function Set-GraphRestBearerToken,Clear-GraphRestBearerToken,Test-GraphRestBearerToken,Get-GraphRestBearerToken,Invoke-GraphRestRequest,Invoke-GraphRestPaged,Get-MgUserCompat
Export-ModuleMember -Function Format-InboxRuleXlsx,New-SecurityInvestigationReport,Get-ExchangeMessageTrace,Get-ExchangeInboxRules,Get-GraphAuditLogs,Get-GraphSignInLogs,Get-GraphAccessToken,Connect-MgGraphForReportSession,New-AISecurityInvestigationPrompt,New-TicketSecuritySummary,New-SecurityInvestigationSummary
Export-ModuleMember -Function Export-EoaHistoricalMessageTraceCsv,Submit-EoaHistoricalMessageTrace,Receive-EoaHistoricalMessageTrace
Export-ModuleMember -Function Get-MfaCoverageReport,Get-UserSecurityGroupsReport,Export-EntraPortalSignInCsv,Get-ExchangeTransportRules,Get-ExchangeInboundConnectors,Get-ExchangeOutboundConnectors,New-SecurityInvestigationZip
Export-ModuleMember -Function Get-MailboxForwardingAndDelegation,Get-MailFlowConnectors,Get-TenantLicenseSkus,Get-UserLicenseDetails,Get-AllUsersLicenseReport,Export-UserLicenseReport,Get-UnifiedAuditLogs,ConvertTo-SlimUnifiedAuditLogExportRows
Export-ModuleMember -Function Get-SharePointActivityLogs,Get-OneDriveActivityLogs,Get-TeamsActivityLogs,Get-SharePointSharingLinks,Get-SecurityAlerts,Get-SecurityIncidents,Get-IntuneDeviceComplianceRecords
Export-ModuleMember -Function Get-AnonymousSharePointSharing,Get-SharePointFileSharingLinks,Get-DLPViolations
