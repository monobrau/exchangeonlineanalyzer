#Requires -Modules Pester

Describe 'Reconnect Keeper vault (server-side Commander sign-in)' {
    BeforeAll {
        $root = Split-Path $PSCommandPath -Parent | Split-Path -Parent
        Import-Module (Join-Path $root 'Modules\KeeperVaultSignin.psm1') -Force
        Import-Module (Join-Path $root 'Modules\KeeperClientLogin.psm1') -Force
        $script:py = Get-Command python3, python, py -ErrorAction SilentlyContinue |
            Where-Object { $_.Source -notmatch 'WindowsApps' } | Select-Object -First 1
        function New-TestPaths {
            $dir = Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))
            [pscustomobject]@{
                Dir    = $dir
                State  = Join-Path $dir 'state.json'
                Answer = Join-Path $dir 'answer.json'
                Pid    = Join-Path $dir 'pid.txt'
                Script = Join-Path $root 'Modules\KeeperSsoLogin.py'
                Index  = Join-Path $TestDrive 'keeper-vault.index.json'
                Status = Join-Path $TestDrive 'keeper-vault.status.json'
                Stamp  = Join-Path $TestDrive 'refresh-failed.stamp'
            }
        }
        # Stands in for the helper: a python process that just waits.
        $script:sleeper = {
            param($argv)
            $p = Start-Process -FilePath $script:py.Source -ArgumentList @('-c', '"import time; time.sleep(60)"') -PassThru -WindowStyle Hidden
            $p.Id
        }
    }
    AfterEach {
        Get-ChildItem $TestDrive -Recurse -Filter pid.txt -ErrorAction SilentlyContinue | ForEach-Object {
            $id = [int](Get-Content $_.FullName -Raw)
            Stop-Process -Id $id -Force -ErrorAction SilentlyContinue
        }
    }

    It 'reports idle and a signed-out Commander when nothing is running' {
        $paths = New-TestPaths
        '{"records":[]}' | Set-Content -LiteralPath $paths.Index
        '{"ok": true, "error": "", "count": 12}' | Set-Content -LiteralPath $paths.Status
        'keeper-not-signed-in' | Set-Content -LiteralPath $paths.Stamp
        $view = Invoke-KeeperVaultSigninRequest -Paths $paths -RequestJson '{"action":"status"}'
        $view.step | Should -Be 'idle'
        $view.active | Should -BeFalse
        $view.vault.count | Should -Be 12
        $view.vault.refreshFailed | Should -Be 'keeper-not-signed-in'
    }

    It 'only returns known fields and https SSO links from the helper state' {
        $paths = New-TestPaths
        New-Item -ItemType Directory -Path $paths.Dir | Out-Null
        @{ nonce = 'n1'; pid = 0; step = 'done'; message = 'ok'; ssoUrl = 'http://evil.example/'; secret = 'leak'
            result = @{ count = 3; persistentLogin = $true; extra = 'leak' } } | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $paths.State
        $view = Invoke-KeeperVaultSigninRequest -Paths $paths -RequestJson '{"action":"status"}'
        ($view | ConvertTo-Json -Depth 6) | Should -Not -Match 'leak'
        $view.Contains('ssoUrl') | Should -BeFalse
        $view.result.count | Should -Be 3
    }

    It 'returns times as UTC ISO text' {
        $paths = New-TestPaths
        New-Item -ItemType Directory -Path $paths.Dir | Out-Null
        '{"nonce":"n1","pid":0,"step":"done","startedUtc":"2026-12-09T04:23:09Z"}' | Set-Content -LiteralPath $paths.State
        $view = Invoke-KeeperVaultSigninRequest -Paths $paths -RequestJson '{"action":"status"}'
        $view.startedUtc | Should -Be '2026-12-09T04:23:09Z'
    }

    It 'calls a sign-in whose helper died an error' {
        $paths = New-TestPaths
        New-Item -ItemType Directory -Path $paths.Dir | Out-Null
        @{ nonce = 'n1'; pid = 999999; step = 'sso' } | ConvertTo-Json | Set-Content -LiteralPath $paths.State
        $view = Invoke-KeeperVaultSigninRequest -Paths $paths -RequestJson '{"action":"status"}'
        $view.step | Should -Be 'error'
        $view.active | Should -BeFalse
    }

    It 'starts one helper, hands answers over in answer.json, and never echoes them' {
        if (-not $script:py) { Set-ItResult -Skipped -Because 'python is not installed'; return }
        $paths = New-TestPaths
        $view = Invoke-KeeperVaultSigninRequest -Paths $paths -Launcher $script:sleeper -RequestJson '{"action":"start"}'
        $view.active | Should -BeTrue
        $view.step | Should -Be 'starting'
        $nonce = $view.nonce
        $nonce | Should -Match '^[0-9a-f]{32}$'
        $firstPid = (Get-Content $paths.Pid -Raw).Trim()

        $again = Invoke-KeeperVaultSigninRequest -Paths $paths -Launcher $script:sleeper -RequestJson '{"action":"start"}'
        $again.nonce | Should -Be $nonce
        (Get-Content $paths.Pid -Raw).Trim() | Should -Be $firstPid

        { Invoke-KeeperVaultSigninRequest -Paths $paths -RequestJson (@{ action = 'answer'; nonce = 'other'; kind = 'token'; value = 'tok-1234567890' } | ConvertTo-Json) } |
            Should -Throw '*has ended*'
        { Invoke-KeeperVaultSigninRequest -Paths $paths -RequestJson (@{ action = 'answer'; nonce = $nonce; kind = 'shell'; value = 'x' } | ConvertTo-Json) } |
            Should -Throw '*Unknown*'

        $answered = Invoke-KeeperVaultSigninRequest -Paths $paths -RequestJson (@{ action = 'answer'; nonce = $nonce; kind = 'token'; value = 'tok-1234567890' } | ConvertTo-Json)
        ($answered | ConvertTo-Json -Depth 6) | Should -Not -Match 'tok-1234567890'
        $handed = Get-Content $paths.Answer -Raw | ConvertFrom-Json
        $handed.value | Should -Be 'tok-1234567890'
        $handed.action | Should -Be 'token'

        $cancel = Invoke-KeeperVaultSigninRequest -Paths $paths -RequestJson '{"action":"cancel"}'
        (Get-Content $paths.Answer -Raw | ConvertFrom-Json).action | Should -Be 'cancel'
        $cancel.active | Should -BeTrue
    }

    It 'rides the existing /api/keeper/login route through the reserved client name' {
        $env:XOA_KEEPER_SIGNIN_DIR = Join-Path $TestDrive 'route'
        try {
            $view = Resolve-KeeperClientLogin -ClientName '::keeper-vault-signin' -TicketText '{"action":"status"}'
            $view.ok | Should -BeTrue
            $view.step | Should -Be 'idle'
        } finally {
            Remove-Item Env:XOA_KEEPER_SIGNIN_DIR -ErrorAction SilentlyContinue
        }
    }

    It 'keeps lookups off Commander while the sign-in runs' {
        $dir = Join-Path $TestDrive 'busy'
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
        @{ nonce = 'n1'; pid = $PID; step = 'sso' } | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $dir 'state.json')
        $env:XOA_KEEPER_SIGNIN_DIR = $dir
        try {
            $idx = Join-Path $TestDrive 'busy-index.json'
            '{"records":[]}' | Set-Content -LiteralPath $idx
            (Get-Item -LiteralPath $idx).LastWriteTime = (Get-Date).AddDays(-2)
            Mock -ModuleName KeeperClientLogin Get-KeeperPython { throw 'should not run' }
            { InModuleScope KeeperClientLogin -Parameters @{ i = $idx; f = (Join-Path $TestDrive 'no.stamp') } { param($i, $f) Update-KeeperVaultIndex -IndexPath $i -StatusPath "$i.st" -FailureStampPath $f } } |
                Should -Throw 'keeper-signin-in-progress'
            Test-Path (Join-Path $TestDrive 'no.stamp') | Should -BeFalse
        } finally {
            Remove-Item Env:XOA_KEEPER_SIGNIN_DIR -ErrorAction SilentlyContinue
        }
    }

    It 'drives the helper prompts with fake Commander steps' {
        if (-not $script:py) { Set-ItResult -Skipped -Because 'python is not installed'; return }
        & $script:py.Source -c 'import keepercommander' 2>$null
        if ($LASTEXITCODE -ne 0) { Set-ItResult -Skipped -Because 'keepercommander is not installed'; return }
        $out = & $script:py.Source (Join-Path $PSScriptRoot 'KeeperSsoLoginUi.py') 2>&1
        $LASTEXITCODE | Should -Be 0 -Because ($out -join "`n")
    }
}
