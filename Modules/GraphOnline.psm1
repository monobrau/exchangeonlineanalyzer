function Test-GraphModules {
    foreach ($moduleInfo in $script:requiredGraphModules) {
        if (-not (Get-Module -ListAvailable -Name $moduleInfo.Name)) {
            Write-Warning ('Required Graph module ' + $moduleInfo.Name + ' is missing.')
            return $false
        }
    }
    Write-Host 'All required Microsoft Graph modules are available.' -ForegroundColor Green
    return $true
}

function Install-GraphModules {
    param($statusLabel)
    Write-Host 'Attempting to install required Microsoft Graph modules...' -ForegroundColor Yellow
    if ($statusLabel) { $statusLabel.Text = 'Installing Graph modules...' }
    $allInstalled = $true
    foreach ($moduleInfo in $script:requiredGraphModules) {
        if (-not (Get-Module -ListAvailable -Name $moduleInfo.Name)) {
            Write-Host ('Installing module: ' + $moduleInfo.Name + '...')
            try {
                Install-Module -Name $moduleInfo.Name -Scope CurrentUser -Repository PSGallery -Force -AllowClobber -ErrorAction Stop
                Write-Host ('Module ' + $moduleInfo.Name + ' installed successfully.') -ForegroundColor Green
            } catch {
                $ex = $_.Exception
                Write-Error ('Failed to install module ' + $moduleInfo.Name + '. Please install it manually: Install-Module ' + $moduleInfo.Name + ' -Scope CurrentUser. Error: ' + $ex.Message)
                if ($statusLabel) { $statusLabel.Text = ('Error installing ' + $moduleInfo.Name + '. See console.') }
                $allInstalled = $false
            }
        }
    }
    if ($allInstalled) {
        Write-Host "All required Graph modules checked/installed. Please restart the script if prompted or if new modules were installed." -ForegroundColor Green
        if ($statusLabel) { $statusLabel.Text = 'Graph modules installed/checked. Restart script if needed.' }
        return $true
    } else {
        return $false
    }
}

function Fix-GraphModuleConflicts {
    param([System.Windows.Forms.Label]$statusLabel)
    Write-Host 'Attempting to fix Microsoft Graph module version conflicts...' -ForegroundColor Yellow
    if ($statusLabel) { $statusLabel.Text = 'Fixing Graph module conflicts...' }

    try {
        # Disconnect any existing connections
        Disconnect-MgGraph -ErrorAction SilentlyContinue

        # Uninstall all Microsoft Graph modules (no wildcard with -Name)
        Write-Host 'Unloading Microsoft Graph modules from session...' -ForegroundColor Cyan
        Get-Module -Name 'Microsoft.Graph*' -All | Remove-Module -Force -ErrorAction SilentlyContinue

        Write-Host 'Uninstalling all installed Microsoft Graph modules...' -ForegroundColor Cyan
        $installed = @()
        try {
            $installed = Get-InstalledModule -Name 'Microsoft.Graph*' -AllVersions -ErrorAction SilentlyContinue
        } catch { $installed = @() }
        if (-not $installed -or $installed.Count -eq 0) {
            # Fallback to list-available
            $available = Get-Module -ListAvailable -Name 'Microsoft.Graph*'
            $installed = $available | Sort-Object -Property Name, Version -Unique | ForEach-Object { @{ Name=$_.Name; Version=$_.Version } }
        }
        foreach ($m in $installed) {
            try {
                $name = if ($m -is [Microsoft.PowerShell.Commands.PSRepositoryItemInfo]) { $m.Name } elseif ($m.PSObject.Properties['Name']) { $m.Name } else { $m['Name'] }
                $ver  = if ($m -is [Microsoft.PowerShell.Commands.PSRepositoryItemInfo]) { $m.Version } elseif ($m.PSObject.Properties['Version']) { $m.Version } else { $m['Version'] }
                if ($name) {
                    if ($ver) { Uninstall-Module -Name $name -RequiredVersion $ver -Force -ErrorAction SilentlyContinue }
                    else { Uninstall-Module -Name $name -AllVersions -Force -ErrorAction SilentlyContinue }
                }
            } catch {
                Write-Warning ('Failed to uninstall module ' + $name + ' ' + $ver + ': ' + $_.Exception.Message)
            }
        }

        # Clear any cached modules
        Get-Module -Name 'Microsoft.Graph*' -ListAvailable | ForEach-Object {
            try {
                Remove-Item -Path $_.ModuleBase -Recurse -Force -ErrorAction SilentlyContinue
            } catch {
                Write-Warning ('Could not remove module directory: ' + $_.ModuleBase)
            }
        }

        # Clear MSAL cache (if available)
        try {
            # Check if TokenCacheHelper class exists before using it
            if ([Microsoft.Identity.Client.TokenCacheHelper] -as [type]) {
                $msalCache = [Microsoft.Identity.Client.TokenCacheHelper]::GetCacheFilePath()
                if ($msalCache -and (Test-Path $msalCache)) {
                    Remove-Item $msalCache -Force -ErrorAction SilentlyContinue
                    Write-Host 'Cleared MSAL token cache' -ForegroundColor Cyan
                }
            }
        } catch {
            # Ignore errors clearing MSAL cache - method may not be available
        }

        # Reinstall using umbrella to ensure consistent versions
        Write-Host 'Installing Microsoft.Graph umbrella module for consistent versions...' -ForegroundColor Cyan
        try {
            Install-Module -Name Microsoft.Graph -Scope CurrentUser -Repository PSGallery -Force -AllowClobber -ErrorAction Stop
            Write-Host 'Microsoft.Graph installed successfully' -ForegroundColor Green
        } catch {
            Write-Error ('Failed to install Microsoft.Graph umbrella: ' + $_.Exception.Message)
            return $false
        }

        Write-Host 'Microsoft Graph module conflicts fixed! Please restart PowerShell and try connecting again.' -ForegroundColor Green
        if ($statusLabel) { $statusLabel.Text = 'Graph module conflicts fixed. Restart PowerShell.' }

        return $true

    } catch {
        Write-Error ('Failed to fix Microsoft Graph module conflicts: ' + $_.Exception.Message)
        if ($statusLabel) { $statusLabel.Text = 'Error fixing Graph modules. See console.' }
        return $false
    }
}

function Connect-GraphService {
    param(
        [Parameter(Mandatory=$false)]
        [System.Windows.Forms.ToolStripStatusLabel]$statusLabel,
        [Parameter(Mandatory=$false)]
        [System.Windows.Forms.Form]$mainForm
    )
    try {
        if ($statusLabel) { $statusLabel.Text = 'Connecting to Microsoft Graph...' }
        if ($mainForm) { $mainForm.Cursor = [System.Windows.Forms.Cursors]::WaitCursor }

        # Use global script variables for scopes
        $scopes = $script:graphScopes
        if (-not $scopes) {
            # Include scopes required for audit and sign-in logs
            $scopes = @(
                'User.Read.All',
                'Directory.Read.All',
                'AuditLog.Read.All',
                'SecurityEvents.Read.All'
            )
        }

        # Clear any existing connections and cached tokens
        Disconnect-MgGraph -ErrorAction SilentlyContinue

        # Clear authentication context and token cache more thoroughly
        try {
            $graphSession = [Microsoft.Graph.PowerShell.Authentication.GraphSession]::Instance
            if ($graphSession -and $graphSession.AuthContext) {
                $graphSession.AuthContext.ClearTokenCache()
            }
        } catch {
            # Ignore errors clearing token cache
        }

        # Also try to clear any MSAL cache
        try {
            $msalCache = [Microsoft.Identity.Client.TokenCacheHelper]::GetCacheFilePath()
            if ($msalCache -and (Test-Path $msalCache)) {
                Remove-Item $msalCache -Force -ErrorAction SilentlyContinue
            }
        } catch {
            # Ignore errors clearing MSAL cache - method may not be available
        }

        # Disable broker/WAM so Connect-MgGraph uses the system browser instead of an embedded popup
        $env:AZURE_IDENTITY_DISABLE_BROKER = 'true'
        $env:MSAL_DISABLE_BROKER = '1'
        $env:MSAL_EXPERIMENTAL_DISABLE_BROKER = '1'

        # Ensure the cache directory is empty before starting a new auth flow
        if ($env:MSAL_CACHE_DIR) {
            try {
                if (-not (Test-Path $env:MSAL_CACHE_DIR)) {
                    New-Item -ItemType Directory -Path $env:MSAL_CACHE_DIR -Force -ErrorAction SilentlyContinue | Out-Null
                }
                Get-ChildItem -Path $env:MSAL_CACHE_DIR -ErrorAction SilentlyContinue | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue
            } catch {
                # Ignore cache cleanup errors to avoid blocking auth
            }
        }

        # Connect to Graph with improved error handling
        # With broker disabled above, this will use interactive browser auth and automatically open the browser
        try {
            $global:graphConnection = Connect-MgGraph -Scopes $scopes -NoWelcome -ErrorAction Stop
        } catch {
            $msg = $_.Exception.Message
            # Retry if there was a parameter issue
            if ($msg -match 'parameter name|matches parameter name') {
                try {
                    $global:graphConnection = Connect-MgGraph -Scopes $scopes -NoWelcome -ErrorAction Stop
                } catch {
                    throw
                }
            }
            elseif ($msg -match 'Method not found|Could not load type|BaseAbstractApplicationBuilder.*WithLogging') {
                Write-Warning 'Graph module conflict detected. Attempting automatic repair...'
                if ($statusLabel) { $statusLabel.Text = 'Fixing Graph modules...' }
                $fixOk = $false
                try { $fixOk = Fix-GraphModuleConflicts -statusLabel $statusLabel } catch {}
                if ($fixOk) {
                    Write-Host 'Retrying Graph connection after repair...' -ForegroundColor Yellow
                    try {
                        $global:graphConnection = Connect-MgGraph -Scopes $scopes -ForceRefresh -ErrorAction Stop
                    } catch {
                        try { $global:graphConnection = Connect-MgGraph -Scopes $scopes -ErrorAction Stop } catch { throw }
                    }
                }
                # Never use device code auth - let error surface if interactive auth (WAM/browser) fails
                if (-not $global:graphConnection) {
                    throw [System.InvalidOperationException]::new('Graph connection failed after module repair. Interactive authentication (WAM or browser) is required; device code is not used.')
                }
            } else {
                throw
            }
        }

        # Note: Modules will be imported on-demand when functions are called, not here
        # This improves connection speed and reduces unnecessary module loading
        Write-Host 'Microsoft Graph connected. Modules will be imported as needed.' -ForegroundColor Green

        $global:graphConnectionAttempted = $true
        if ($statusLabel) { $statusLabel.Text = 'Connected to Microsoft Graph. Modules will load as needed.' }
        return $true
    } catch {
        $ex = $_.Exception
        $errorMessage = $ex.Message

        # Check if this is a module version conflict
        if ($errorMessage -match 'Method not found|Could not load type|Assembly.*not found') {
            $nl = [Environment]::NewLine
            $fixMessage = 'This appears to be a Microsoft Graph module version conflict.' + $nl + $nl +
                         'To fix this issue, please run:' + $nl + $nl +
                         '1. Uninstall-Module Microsoft.Graph* -AllVersions -Force' + $nl +
                         '2. Install-Module Microsoft.Graph.Authentication -Scope CurrentUser -Force' + $nl +
                         '3. Install-Module Microsoft.Graph.Users -Scope CurrentUser -Force' + $nl +
                         '4. Install-Module Microsoft.Graph.Identity.SignIns -Scope CurrentUser -Force' + $nl +
                         '5. Install-Module Microsoft.Graph.Reports -Scope CurrentUser -Force' + $nl +
                         '6. Restart PowerShell and try again'

            $msg = 'MODULE VERSION CONFLICT DETECTED' + [Environment]::NewLine + [Environment]::NewLine + $fixMessage
            [System.Windows.Forms.MessageBox]::Show($msg, 'Microsoft Graph Connection Error', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
        } else {
            [System.Windows.Forms.MessageBox]::Show('Connect-GraphService ERROR: ' + $ex.Message, 'DEBUG: GraphOnline', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
        }

        if ($statusLabel) { $statusLabel.Text = 'Microsoft Graph connection failed.' }
        Write-Error ('Microsoft Graph connection failed: ' + $ex.Message)
        return $false
    } finally {
        if ($mainForm) { $mainForm.Cursor = [System.Windows.Forms.Cursors]::Default }
    }
}

# Function to import Graph modules on-demand when needed
function Import-GraphModulesOnDemand {
    param(
        [string[]]$ModuleNames
    )
    
    $imported = @()
    $failed = @()
    
    foreach ($moduleName in $ModuleNames) {
        # Check if module is already imported
        if (Get-Module -Name $moduleName -ErrorAction SilentlyContinue) {
            continue  # Already imported, skip
        }
        
        try {
            # Check if module is available
            if (Get-Module -ListAvailable -Name $moduleName -ErrorAction SilentlyContinue) {
                Import-Module $moduleName -ErrorAction Stop -Force
                $imported += $moduleName
                Write-Verbose ('Imported module: ' + $moduleName)
            } else {
                Write-Warning ('Module ' + $moduleName + ' not available. It may need to be installed.')
                $failed += $moduleName
            }
        } catch {
            Write-Warning ('Failed to import module ' + $moduleName + ': ' + $_.Exception.Message)
            $failed += $moduleName
        }
    }
    
    return @{
        Imported = $imported
        Failed = $failed
    }
}

# Function to ensure required Graph cmdlets are available (imports modules if needed)
function Ensure-GraphCmdletsAvailable {
    param(
        [string[]]$CmdletNames
    )
    
    $missingCmdlets = @()
    $modulesToImport = @()
    
    # Check which cmdlets are missing and determine which modules are needed
    foreach ($cmdletName in $CmdletNames) {
        if (-not (Get-Command $cmdletName -ErrorAction SilentlyContinue)) {
            $missingCmdlets += $cmdletName
            
            # Map cmdlets to their modules
            switch -Wildcard ($cmdletName) {
                'Get-MgUser' { $modulesToImport += 'Microsoft.Graph.Users' }
                'Update-MgUser' { $modulesToImport += 'Microsoft.Graph.Users' }
                'Revoke-MgUserSignInSession' { $modulesToImport += 'Microsoft.Graph.Users.Actions' }
                'Get-MgContext' { $modulesToImport += 'Microsoft.Graph.Authentication' }
                'Get-MgAuditLog*' { $modulesToImport += 'Microsoft.Graph.Reports' }
                'Get-MgAuditLogSignIn' { $modulesToImport += 'Microsoft.Graph.Reports' }
                'Get-MgAuditLogDirectoryAudit' { $modulesToImport += 'Microsoft.Graph.Reports' }
            }
        }
    }
    
    # Remove duplicates
    $modulesToImport = $modulesToImport | Select-Object -Unique
    
    # Import modules if needed
    if ($modulesToImport.Count -gt 0) {
        $result = Import-GraphModulesOnDemand -ModuleNames $modulesToImport
        if ($result.Failed.Count -gt 0) {
            $failedList = $result.Failed -join ', '
            Write-Warning ('Some modules failed to import: ' + $failedList)
        }
    }
    
    # Check again for missing cmdlets
    $stillMissing = @()
    foreach ($cmdletName in $CmdletNames) {
        if (-not (Get-Command $cmdletName -ErrorAction SilentlyContinue)) {
            $stillMissing += $cmdletName
        }
    }
    
    return @{
        AllAvailable = ($stillMissing.Count -eq 0)
        Missing = $stillMissing
    }
}

function Test-EOARunningOnWindows {
    return [System.Runtime.InteropServices.RuntimeInformation]::IsOSPlatform([System.Runtime.InteropServices.OSPlatform]::Windows)
}

function Test-MgGraphBrowserAuthFailure {
    param([string]$Message)
    if ([string]::IsNullOrWhiteSpace($Message)) { return $false }
    return [bool]($Message -match 'InteractiveBrowserCredential|BrowserAuthentication|WAM|WebAccountManager|WithBroker|BrokerOptions|unable to open|cannot open|no display|DISPLAY|Headless|Authentication_UIRequired|User canceled|user_canceled|timeout|Timed out|MSAL\.Desktop|platform does not support')
}

function Get-EOAPowerShellExecutable {
    foreach ($name in @('pwsh', 'pwsh.exe', 'powershell', 'powershell.exe')) {
        $cmd = Get-Command $name -ErrorAction SilentlyContinue
        if ($cmd -and -not [string]::IsNullOrWhiteSpace($cmd.Source)) {
            return [string]$cmd.Source
        }
    }
    try {
        $self = (Get-Process -Id $PID -ErrorAction Stop).Path
        if ($self) { return [string]$self }
    } catch { }
    throw 'Could not locate pwsh/powershell for isolated Graph sign-in.'
}

function Connect-MgGraphDelegatedAuth {
    <#
    .SYNOPSIS
        Delegated Graph sign-in: browser/WAM on Windows when possible; device-code (web token) otherwise / on failure.
    .NOTES
        Lab/Linux runners and remote UIs cannot complete an interactive browser on the server.
        Device code prints https://microsoft.com/devicelogin + a code to the host (worker log).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string[]]$Scopes,
        [string]$TenantId,
        [string]$LoginHint,
        [switch]$PreferDeviceCode,
        [scriptblock]$StatusCallback
    )

    $onWindows = Test-EOARunningOnWindows
    $useDevice = $PreferDeviceCode -or (-not $onWindows)
    $env:AZURE_IDENTITY_DISABLE_BROKER = 'true'
    $env:MSAL_DISABLE_BROKER = '1'
    $env:MSAL_EXPERIMENTAL_DISABLE_BROKER = '1'
    $env:MSAL_FORCE_WAM = '0'

    $params = @{
        Scopes       = $Scopes
        ContextScope = 'Process'
        NoWelcome    = $true
        ErrorAction  = 'Stop'
    }
    # common rejects this scope set with AADSTS70011. organizations, or the known tenant, accepts it.
    if ($TenantId) { $params.TenantId = $TenantId }
    else { $params.Audience = 'organizations' }
    if ($LoginHint -and $LoginHint -match '@') {
        $graphCmd = Get-Command Connect-MgGraph -ErrorAction SilentlyContinue
        if ($graphCmd -and ($graphCmd.Parameters.Keys -contains 'LoginHint')) {
            $params.LoginHint = $LoginHint.Trim()
        }
    }

    $writeStatus = {
        param([string]$Msg)
        Write-Host $Msg -ForegroundColor Yellow
        if ($StatusCallback) { try { & $StatusCallback $Msg } catch {} }
    }

    if (-not $useDevice) {
        try {
            & $writeStatus 'Sign in to Microsoft Graph in the browser/popup that opens...'
            Connect-MgGraph @params
            return
        } catch {
            $msg = $_.Exception.Message
            if (-not (Test-MgGraphBrowserAuthFailure $msg)) { throw }
            & $writeStatus "Interactive browser/WAM Graph auth failed ($msg). Falling back to device code (https://microsoft.com/devicelogin)..."
            $useDevice = $true
        }
    }

    if ($useDevice) {
        $connectCmd = Get-Command Connect-MgGraph -ErrorAction Stop
        if (-not ($connectCmd.Parameters.Keys -contains 'UseDeviceCode')) {
            throw 'Connect-MgGraph does not support -UseDeviceCode on this Microsoft.Graph.Authentication version. Upgrade the module or use WCM app-only Graph Auth.'
        }
        & $writeStatus 'Device code Graph auth: open https://microsoft.com/devicelogin and enter the code shown in this worker log.'
        $params.UseDeviceCode = $true
        Connect-MgGraph @params
    }
}

function Connect-MgGraphInteractiveIsolated {
    <#
    .SYNOPSIS
        Interactive Connect-MgGraph in a fresh pwsh process (no ExchangeOnlineManagement loaded).
    .NOTES
        Use after EXO auth in the same worker. In-process InteractiveBrowserCredential hits
        MSAL WithLogging(IIdentityLogger, Boolean) when EXO's assemblies loaded first.
        Returns token/tenant/domains for the existing WCM-style REST path (no Connect-MgGraph -AccessToken).
        On Linux / PreferDeviceCode, the child uses device-code (web token) auth.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string[]]$Scopes,
        [string]$TenantId,
        [string]$LoginHint,
        [switch]$PreferDeviceCode
    )

    $stamp = Get-Date -Format 'yyyyMMdd_HHmmssfff'
    $workDir = Join-Path ([System.IO.Path]::GetTempPath()) "EOA_GraphInteractive_$stamp"
    New-Item -ItemType Directory -Path $workDir -Force | Out-Null
    $resultFile = Join-Path $workDir 'result.json'
    $scopesFile = Join-Path $workDir 'scopes.json'
    $childScript = Join-Path $workDir 'connect.ps1'
    $useDevice = $PreferDeviceCode -or (-not (Test-EOARunningOnWindows))
    @($Scopes) | ConvertTo-Json | Set-Content -LiteralPath $scopesFile -Encoding UTF8

    @'
param(
    [Parameter(Mandatory = $true)][string]$ScopesFile,
    [Parameter(Mandatory = $true)][string]$ResultFile,
    [string]$TenantId,
    [string]$LoginHint,
    [switch]$PreferDeviceCode
)
$ErrorActionPreference = 'Stop'
$result = @{ ok = $false; error = $null; token = $null; tenantId = $null; displayName = $null; domains = @() }
try {
    $env:AZURE_IDENTITY_DISABLE_BROKER = 'true'
    $env:MSAL_DISABLE_BROKER = '1'
    $env:MSAL_EXPERIMENTAL_DISABLE_BROKER = '1'
    $env:MSAL_FORCE_WAM = '0'
    $cache = Join-Path ([System.IO.Path]::GetTempPath()) ("EOA_GraphIsoCache_" + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $cache -Force | Out-Null
    $env:MSAL_CACHE_DIR = $cache
    $env:IDENTITY_SERVICE_CACHE_DIR = $cache

    Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
    $scopes = @(Get-Content -LiteralPath $ScopesFile -Raw | ConvertFrom-Json)
    $onWindows = [System.Runtime.InteropServices.RuntimeInformation]::IsOSPlatform([System.Runtime.InteropServices.OSPlatform]::Windows)
    $useDevice = $PreferDeviceCode -or (-not $onWindows)
    $params = @{
        Scopes       = $scopes
        ContextScope = 'Process'
        NoWelcome    = $true
        ErrorAction  = 'Stop'
    }
    if ($TenantId) { $params.TenantId = $TenantId }
    else { $params.Audience = 'organizations' }
    if ($LoginHint -and $LoginHint -match '@') {
        $graphCmd = Get-Command Connect-MgGraph -ErrorAction SilentlyContinue
        if ($graphCmd -and ($graphCmd.Parameters.Keys -contains 'LoginHint')) {
            $params.LoginHint = $LoginHint.Trim()
            Write-Host "Graph sign-in account: $($LoginHint.Trim())" -ForegroundColor Cyan
        }
    }
    if ($useDevice) {
        Write-Host 'Device code Graph auth: open https://microsoft.com/devicelogin and enter the code below.' -ForegroundColor Yellow
        $params.UseDeviceCode = $true
        Connect-MgGraph @params
    } else {
        Write-Host 'Sign in to Microsoft Graph in the browser/popup that opens...' -ForegroundColor Yellow
        try {
            Connect-MgGraph @params
        } catch {
            $msg = $_.Exception.Message
            if ($msg -match 'InteractiveBrowserCredential|BrowserAuthentication|WAM|WebAccountManager|WithBroker|BrokerOptions|no display|DISPLAY|Headless|User canceled|user_canceled') {
                Write-Host "Interactive browser/WAM failed ($msg). Falling back to device code..." -ForegroundColor Cyan
                $params.UseDeviceCode = $true
                Connect-MgGraph @params
            } else {
                throw
            }
        }
    }
    $ctx = Get-MgContext -ErrorAction Stop
    $result.tenantId = [string]$ctx.TenantId

    $token = $null
    if ($ctx.PSObject.Properties['AccessToken'] -and $ctx.AccessToken) {
        $token = [string]$ctx.AccessToken
    }
    if (-not $token) {
        try {
            $resp = Invoke-MgGraphRequest -Uri 'https://graph.microsoft.com/v1.0/organization' -Method GET -OutputType HttpResponseMessage -ErrorAction Stop
            if ($resp -and $resp.RequestMessage -and $resp.RequestMessage.Headers -and $resp.RequestMessage.Headers.Authorization) {
                $token = [string]$resp.RequestMessage.Headers.Authorization.Parameter
            }
        } catch { }
    }
    if (-not $token) {
        try {
            $gs = [Microsoft.Graph.PowerShell.Authentication.GraphSession]::Instance
            $ac = $gs.AuthContext
            if ($ac.PSObject.Properties['AccessToken'] -and $ac.AccessToken) {
                $token = [string]$ac.AccessToken
            }
        } catch { }
    }
    if ([string]::IsNullOrWhiteSpace($token)) {
        throw 'Signed in but could not extract a Graph access token from this SDK version.'
    }
    $result.token = $token
    $headers = @{ Authorization = "Bearer $token"; Accept = 'application/json' }
    $org = Invoke-RestMethod -Uri 'https://graph.microsoft.com/v1.0/organization' -Headers $headers -ErrorAction Stop
    if ($org.value -and $org.value[0].displayName) {
        $result.displayName = [string]$org.value[0].displayName
    }
    $dom = Invoke-RestMethod -Uri 'https://graph.microsoft.com/v1.0/domains' -Headers $headers -ErrorAction Stop
    if ($dom.value) {
        $result.domains = @($dom.value | Where-Object { $_.isVerified -eq $true } | ForEach-Object { [string]$_.id })
    }
    $result.ok = $true
    Write-Host 'Graph sign-in succeeded.' -ForegroundColor Green
} catch {
    $result.error = $_.Exception.Message
    Write-Host ("Graph sign-in failed: " + $result.error) -ForegroundColor Red
    Start-Sleep -Seconds 8
} finally {
    ($result | ConvertTo-Json -Compress -Depth 4) | Set-Content -LiteralPath $ResultFile -Encoding UTF8
    try { Disconnect-MgGraph -ErrorAction SilentlyContinue } catch { }
}
if (-not $result.ok) { exit 1 }
'@ | Set-Content -LiteralPath $childScript -Encoding UTF8

    $psExe = Get-EOAPowerShellExecutable
    $argList = @(
        '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $childScript,
        '-ScopesFile', $scopesFile, '-ResultFile', $resultFile
    )
    if ($TenantId) { $argList += @('-TenantId', $TenantId) }
    if ($LoginHint) { $argList += @('-LoginHint', $LoginHint.Trim()) }
    if ($useDevice) { $argList += '-PreferDeviceCode' }

    $onWindows = Test-EOARunningOnWindows
    if ($useDevice) {
        Write-Host 'Starting isolated Graph device-code sign-in (watch this worker log for the code)...' -ForegroundColor Cyan
    } else {
        Write-Host 'A new PowerShell process will open for Graph browser sign-in (keeps EXO MSAL out of that process).' -ForegroundColor Cyan
    }

    $startParams = @{
        FilePath     = $psExe
        ArgumentList = $argList
        PassThru     = $true
    }
    $childOut = $null
    $childErr = $null
    if ($onWindows -and -not $useDevice) {
        $startParams.WindowStyle = 'Normal'
        $startParams.Wait = $true
        $proc = Start-Process @startParams
    } else {
        # Linux / device-code: stream child stdout live into this host (web-runner worker log).
        $childOut = Join-Path $workDir 'child.out'
        $childErr = Join-Path $workDir 'child.err'
        $startParams.RedirectStandardOutput = $childOut
        $startParams.RedirectStandardError = $childErr
        $startParams.NoNewWindow = $true
        $proc = Start-Process @startParams
        $outPos = 0
        $errPos = 0
        $deadline = (Get-Date).AddMinutes(15)
        while (-not $proc.HasExited) {
            if ((Get-Date) -gt $deadline) {
                try { Stop-Process -Id $proc.Id -Force -ErrorAction SilentlyContinue } catch { }
                throw 'Isolated Graph sign-in timed out after 15 minutes waiting for device code / browser completion.'
            }
            foreach ($pair in @(
                    @{ Path = $childOut; Pos = [ref]$outPos },
                    @{ Path = $childErr; Pos = [ref]$errPos }
                )) {
                if (-not $pair.Path -or -not (Test-Path -LiteralPath $pair.Path)) { continue }
                try {
                    $bytes = [IO.File]::ReadAllBytes($pair.Path)
                    if ($bytes.Length -gt $pair.Pos.Value) {
                        $chunk = [Text.Encoding]::UTF8.GetString($bytes, $pair.Pos.Value, $bytes.Length - $pair.Pos.Value)
                        $pair.Pos.Value = $bytes.Length
                        if ($chunk) {
                            Write-Host $chunk -NoNewline
                            if ($chunk -match '(?i)code|devicelogin|enter') {
                                # Also nudge status consumers that watch StatusFile lines.
                                Write-Host ''
                            }
                        }
                    }
                } catch { }
            }
            Start-Sleep -Milliseconds 400
            try { $proc.Refresh() } catch { }
        }
        # Final flush after exit
        foreach ($pair in @(
                @{ Path = $childOut; Pos = [ref]$outPos },
                @{ Path = $childErr; Pos = [ref]$errPos }
            )) {
            if (-not $pair.Path -or -not (Test-Path -LiteralPath $pair.Path)) { continue }
            try {
                $bytes = [IO.File]::ReadAllBytes($pair.Path)
                if ($bytes.Length -gt $pair.Pos.Value) {
                    Write-Host ([Text.Encoding]::UTF8.GetString($bytes, $pair.Pos.Value, $bytes.Length - $pair.Pos.Value)) -NoNewline
                }
            } catch { }
        }
        Write-Host ''
    }

    if (-not (Test-Path -LiteralPath $resultFile)) {
        throw "Isolated Graph sign-in produced no result (exit $($proc.ExitCode))."
    }
    $parsed = Get-Content -LiteralPath $resultFile -Raw -Encoding UTF8 | ConvertFrom-Json
    try { Remove-Item -LiteralPath $workDir -Recurse -Force -ErrorAction SilentlyContinue } catch { }
    if (-not $parsed.ok) {
        $err = if ($parsed.error) { [string]$parsed.error } else { "exit $($proc.ExitCode)" }
        throw "Isolated Graph sign-in failed: $err"
    }
    if ([string]::IsNullOrWhiteSpace([string]$parsed.token)) {
        throw 'Isolated Graph sign-in returned no access token.'
    }
    return $parsed
}

Export-ModuleMember -Function Test-GraphModules,Install-GraphModules,Fix-GraphModuleConflicts,Connect-GraphService,Import-GraphModulesOnDemand,Ensure-GraphCmdletsAvailable,Test-EOARunningOnWindows,Test-MgGraphBrowserAuthFailure,Connect-MgGraphDelegatedAuth,Connect-MgGraphInteractiveIsolated,Get-EOAPowerShellExecutable 