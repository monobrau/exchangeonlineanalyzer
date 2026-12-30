# Reconnect Keeper Commander on the server from the hunter page.
# KeeperSsoLogin.py runs the login in the background and writes each prompt to state.json.
# The page polls the state and sends answers, which land in answer.json for the helper to read
# and delete. Nothing here waits on Keeper, so the single-threaded web runner never blocks.
# Tokens, codes, and passwords are only ever written to answer.json, never returned or logged.

$script:KeeperVaultSigninFinal = @('done', 'error', 'cancelled')
$script:KeeperVaultSigninActions = @('token', 'password', 'use_password', 'push', 'code', 'resume')

function Get-KeeperVaultSigninPaths {
    param([string]$Root = '')
    if (-not $Root) { $Root = [string]$env:XOA_KEEPER_SIGNIN_DIR }
    if (-not $Root) { $Root = Join-Path ([System.IO.Path]::GetTempPath()) 'xoa-keeper-signin' }
    $projectRoot = Split-Path $PSScriptRoot -Parent
    $runner = Join-Path $projectRoot 'web-runner'
    [pscustomobject]@{
        Dir    = $Root
        State  = Join-Path $Root 'state.json'
        Answer = Join-Path $Root 'answer.json'
        Pid    = Join-Path $Root 'pid.txt'
        Script = Join-Path $PSScriptRoot 'KeeperSsoLogin.py'
        Index  = Join-Path $runner 'keeper-vault.index.json'
        Status = Join-Path $runner 'keeper-vault.status.json'
        Stamp  = Join-Path ([System.IO.Path]::GetTempPath()) 'xoa-keeper-refresh-failed.stamp'
    }
}

function Read-KeeperVaultSigninState {
    param([Parameter(Mandatory = $true)]$Paths)
    if (-not (Test-Path -LiteralPath $Paths.State)) { return $null }
    try {
        return Get-Content -LiteralPath $Paths.State -Raw -Encoding UTF8 -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
    } catch {
        return $null
    }
}

function Get-KeeperVaultSigninPid {
    param([Parameter(Mandatory = $true)]$Paths, $State)
    $id = 0
    if ($State -and $State.PSObject.Properties['pid']) { [void][int]::TryParse([string]$State.pid, [ref]$id) }
    if ($id -le 0 -and (Test-Path -LiteralPath $Paths.Pid)) {
        try { [void][int]::TryParse((Get-Content -LiteralPath $Paths.Pid -Raw).Trim(), [ref]$id) } catch { }
    }
    return $id
}

function Test-KeeperVaultSigninProcess {
    param([int]$ProcessId)
    if ($ProcessId -le 0) { return $false }
    $proc = Get-Process -Id $ProcessId -ErrorAction SilentlyContinue
    if (-not $proc) { return $false }
    return ([string]$proc.ProcessName -match '(?i)^(py|python)')
}

function Test-KeeperVaultSigninActive {
    param([Parameter(Mandatory = $true)]$Paths, $State)
    if (-not $State) { $State = Read-KeeperVaultSigninState -Paths $Paths }
    if (-not $State) { return $false }
    if ($script:KeeperVaultSigninFinal -contains [string]$State.step) { return $false }
    $id = Get-KeeperVaultSigninPid -Paths $Paths -State $State
    if (Test-KeeperVaultSigninProcess -ProcessId $id) { return $true }
    # Just started and the helper has not written its pid yet.
    if ($id -le 0 -and [string]$State.step -eq 'starting') {
        try {
            $age = (Get-Date) - (Get-Item -LiteralPath $Paths.State).LastWriteTime
            return ($age.TotalSeconds -lt 60)
        } catch { return $false }
    }
    return $false
}

function Write-KeeperVaultSigninFile {
    param([string]$Path, [hashtable]$Payload)
    $tmp = "$Path.$([guid]::NewGuid().ToString('N')).tmp"
    $json = $Payload | ConvertTo-Json -Depth 6 -Compress
    [System.IO.File]::WriteAllText($tmp, $json, [System.Text.UTF8Encoding]::new($false))
    if (-not $IsWindows) {
        try { [System.IO.File]::SetUnixFileMode($tmp, [System.IO.UnixFileMode]'UserRead, UserWrite') } catch { }
    }
    Move-Item -LiteralPath $tmp -Destination $Path -Force
}

function Get-KeeperVaultIndexInfo {
    param([Parameter(Mandatory = $true)]$Paths)
    $info = [ordered]@{ savedAtUtc = ''; count = 0; refreshFailed = '' }
    if (Test-Path -LiteralPath $Paths.Index) {
        $info.savedAtUtc = (Get-Item -LiteralPath $Paths.Index).LastWriteTimeUtc.ToString('yyyy-MM-ddTHH:mm:ssZ')
    }
    if (Test-Path -LiteralPath $Paths.Status) {
        try {
            $status = Get-Content -LiteralPath $Paths.Status -Raw -Encoding UTF8 | ConvertFrom-Json
            $info.count = [int]$status.count
        } catch { }
    }
    if (Test-Path -LiteralPath $Paths.Stamp) {
        $last = ''
        try { $last = (Get-Content -LiteralPath $Paths.Stamp -Raw).Trim() } catch { }
        $info.refreshFailed = if ($last -eq 'keeper-not-signed-in') { 'keeper-not-signed-in' } else { 'keeper-sync-failed' }
    }
    return $info
}

function Get-KeeperVaultSigninView {
    param([Parameter(Mandatory = $true)]$Paths)
    $state = Read-KeeperVaultSigninState -Paths $Paths
    $active = Test-KeeperVaultSigninActive -Paths $Paths -State $state
    $view = [ordered]@{
        ok     = $true
        active = [bool]$active
        step   = 'idle'
        vault  = Get-KeeperVaultIndexInfo -Paths $Paths
    }
    if (-not $state) { return $view }
    $step = [string]$state.step
    if (-not $active -and $script:KeeperVaultSigninFinal -notcontains $step) {
        $view.step = 'error'
        $view.message = 'The Keeper sign-in stopped before it finished. Click Reconnect Keeper vault to start again.'
        return $view
    }
    $view.step = $step
    foreach ($name in @('message', 'note', 'ssoUrl', 'user', 'nonce')) {
        if ($state.PSObject.Properties[$name] -and $state.$name) { $view[$name] = [string]$state.$name }
    }
    foreach ($name in @('startedUtc', 'updatedUtc')) {
        if (-not ($state.PSObject.Properties[$name] -and $state.$name)) { continue }
        $when = $state.$name
        $view[$name] = if ($when -is [datetime]) { $when.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ') } else { [string]$when }
    }
    if ($state.PSObject.Properties['cloud']) { $view.cloud = [bool]$state.cloud }
    if ($view.Contains('ssoUrl') -and $view.ssoUrl -notmatch '^https://') { $view.Remove('ssoUrl') }
    if ($state.PSObject.Properties['options'] -and $state.options) {
        $view.options = @($state.options | ForEach-Object {
            [ordered]@{ id = [string]$_.id; label = [string]$_.label; kind = [string]$_.kind }
        })
    }
    if ($state.PSObject.Properties['result'] -and $state.result) {
        $r = $state.result
        $result = [ordered]@{}
        foreach ($name in @('persistentLogin', 'restricted', 'resumedInNewProcess')) {
            if ($r.PSObject.Properties[$name]) { $result[$name] = [bool]$r.$name }
        }
        foreach ($name in @('timeoutDays', 'adminCapDays', 'count')) {
            if ($r.PSObject.Properties[$name] -and $null -ne $r.$name) { $result[$name] = [double]$r.$name }
        }
        foreach ($name in @('indexMode', 'stayError')) {
            if ($r.PSObject.Properties[$name] -and $r.$name) { $result[$name] = [string]$r.$name }
        }
        if ($r.PSObject.Properties['changed']) { $result.changed = @($r.changed | ForEach-Object { [string]$_ }) }
        $view.result = $result
    }
    return $view
}

function Start-KeeperVaultSignin {
    param(
        [Parameter(Mandatory = $true)]$Paths,
        [bool]$StayLoggedIn = $true,
        [switch]$Restart,
        [scriptblock]$Launcher
    )
    $state = Read-KeeperVaultSigninState -Paths $Paths
    if (Test-KeeperVaultSigninActive -Paths $Paths -State $state) {
        if (-not $Restart) { return Get-KeeperVaultSigninView -Paths $Paths }
        Stop-KeeperVaultSignin -Paths $Paths -Force | Out-Null
    }
    if (-not (Test-Path -LiteralPath $Paths.Script)) { throw 'The Keeper sign-in helper is missing on this server.' }
    if (-not (Test-Path -LiteralPath $Paths.Dir)) { New-Item -ItemType Directory -Path $Paths.Dir -Force | Out-Null }
    if (-not $IsWindows) {
        try { [System.IO.File]::SetUnixFileMode($Paths.Dir, [System.IO.UnixFileMode]'UserRead, UserWrite, UserExecute') } catch { }
    }
    Remove-Item -LiteralPath $Paths.Answer, $Paths.Pid -Force -ErrorAction SilentlyContinue
    $nonce = [guid]::NewGuid().ToString('N')
    Write-KeeperVaultSigninFile -Path $Paths.State -Payload @{
        nonce = $nonce; pid = 0; step = 'starting'; message = 'Starting Keeper Commander.'
        startedUtc = (Get-Date).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
    }
    $argv = @('-u', $Paths.Script, '--state-dir', $Paths.Dir, '--nonce', $nonce,
        '--index', $Paths.Index, '--status', $Paths.Status, '--stamp', $Paths.Stamp)
    if ($StayLoggedIn) { $argv += '--stay' }
    if ($Launcher) {
        $procId = & $Launcher $argv
    } else {
        $py = Get-Command python3, python, py -ErrorAction SilentlyContinue | Select-Object -First 1
        if (-not $py) { throw 'Python was not found on this server.' }
        $quoted = @($argv | ForEach-Object { '"' + ([string]$_ -replace '"', '\"') + '"' })
        $start = @{
            FilePath               = $py.Source
            ArgumentList           = $quoted
            WorkingDirectory       = (Get-Location).ProviderPath
            RedirectStandardOutput = (Join-Path $Paths.Dir 'helper.out')
            RedirectStandardError  = (Join-Path $Paths.Dir 'helper.err')
            PassThru               = $true
        }
        if ($IsWindows) { $start.WindowStyle = 'Hidden' }
        $proc = Start-Process @start
        $procId = $proc.Id
    }
    Set-Content -LiteralPath $Paths.Pid -Value ([string]$procId) -Encoding ascii
    return Get-KeeperVaultSigninView -Paths $Paths
}

function Send-KeeperVaultSigninAnswer {
    param(
        [Parameter(Mandatory = $true)]$Paths,
        [string]$Nonce,
        [string]$Action,
        [string]$Channel = '',
        [string]$Value = ''
    )
    $state = Read-KeeperVaultSigninState -Paths $Paths
    if (-not $state -or -not (Test-KeeperVaultSigninActive -Paths $Paths -State $state) -or [string]$state.nonce -ne $Nonce) {
        throw 'This Keeper sign-in has ended. Click Reconnect Keeper vault to start again.'
    }
    if ($script:KeeperVaultSigninActions -notcontains $Action) { throw 'Unknown Keeper sign-in answer.' }
    if ($Channel -and $Channel -notmatch '^[a-z0-9_]{1,40}$') { throw 'Unknown Keeper sign-in option.' }
    if ($Value.Length -gt 16384) { throw 'That answer is too long.' }
    if (@('token', 'password', 'code') -contains $Action -and -not $Value.Trim()) { throw 'Paste or type the answer first.' }
    Write-KeeperVaultSigninFile -Path $Paths.Answer -Payload @{ nonce = $Nonce; action = $Action; channel = $Channel; value = $Value }
    $Value = $null
    return Get-KeeperVaultSigninView -Paths $Paths
}

function Stop-KeeperVaultSignin {
    param([Parameter(Mandatory = $true)]$Paths, [switch]$Force)
    $state = Read-KeeperVaultSigninState -Paths $Paths
    if (-not $state) { return Get-KeeperVaultSigninView -Paths $Paths }
    $id = Get-KeeperVaultSigninPid -Paths $Paths -State $state
    if ((Test-KeeperVaultSigninProcess -ProcessId $id) -and -not $Force) {
        Write-KeeperVaultSigninFile -Path $Paths.Answer -Payload @{ nonce = [string]$state.nonce; action = 'cancel' }
        return Get-KeeperVaultSigninView -Paths $Paths
    }
    if (Test-KeeperVaultSigninProcess -ProcessId $id) { Stop-Process -Id $id -Force -ErrorAction SilentlyContinue }
    Remove-Item -LiteralPath $Paths.Answer -Force -ErrorAction SilentlyContinue
    if ($script:KeeperVaultSigninFinal -notcontains [string]$state.step) {
        Write-KeeperVaultSigninFile -Path $Paths.State -Payload @{
            nonce = [string]$state.nonce; pid = 0; step = 'cancelled'; message = 'Keeper sign-in cancelled.'
            updatedUtc = (Get-Date).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
        }
    }
    return Get-KeeperVaultSigninView -Paths $Paths
}

# One entry point for the page. The request is JSON: {"action":"status"|"start"|"answer"|"cancel", ...}.
function Invoke-KeeperVaultSigninRequest {
    param([string]$RequestJson = '', $Paths, [scriptblock]$Launcher)
    if (-not $Paths) { $Paths = Get-KeeperVaultSigninPaths }
    $request = $null
    if ($RequestJson) {
        try { $request = $RequestJson | ConvertFrom-Json -ErrorAction Stop } catch { throw 'Bad Keeper sign-in request.' }
    }
    $action = if ($request -and $request.action) { [string]$request.action } else { 'status' }
    switch ($action) {
        'status' { return Get-KeeperVaultSigninView -Paths $Paths }
        'start' {
            $stay = $true
            if ($request.PSObject.Properties['stayLoggedIn']) { $stay = [bool]$request.stayLoggedIn }
            return Start-KeeperVaultSignin -Paths $Paths -StayLoggedIn $stay -Restart:([bool]$request.restart) -Launcher $Launcher
        }
        'answer' {
            return Send-KeeperVaultSigninAnswer -Paths $Paths -Nonce ([string]$request.nonce) -Action ([string]$request.kind) `
                -Channel ([string]$request.channel) -Value ([string]$request.value)
        }
        'cancel' { return Stop-KeeperVaultSignin -Paths $Paths }
        default { throw 'Unknown Keeper sign-in request.' }
    }
}

Export-ModuleMember -Function Invoke-KeeperVaultSigninRequest, Get-KeeperVaultSigninPaths, Test-KeeperVaultSigninActive, Read-KeeperVaultSigninState
