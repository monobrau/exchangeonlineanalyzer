#Requires -Modules Pester

Describe 'Keeper vault index refresh fallback' {
    BeforeAll {
        $keeperPath = Join-Path (Split-Path $PSCommandPath -Parent | Split-Path -Parent) 'Modules\KeeperClientLogin.psm1'
        Import-Module $keeperPath -Force
    }
    BeforeEach {
        $script:idx = Join-Path $TestDrive 'keeper-vault.index.json'
        $script:st = Join-Path $TestDrive 'keeper-vault.status.json'
        $rows = @(
            @{ uid = 'rr1'; title = 'M365 rradmin'; folder = 'Contoso'; login = 'rradmin@contoso.com' }
        )
        @{ records = $rows } | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $script:idx -Encoding UTF8
        (Get-Item -LiteralPath $script:idx).LastWriteTime = (Get-Date).AddDays(-7)
    }

    It 'uses the saved index when the refresh fails' {
        Mock -ModuleName KeeperClientLogin Update-KeeperVaultIndex { throw 'keeper-not-signed-in' }
        $d = Resolve-KeeperClientLogin -ClientName 'Contoso' -IndexPath $script:idx -StatusPath $script:st -SettingsPath (Join-Path $TestDrive 'none.json')
        $d.status | Should -Not -Be 'unavailable'
        $d.stale | Should -Be $true
        $d.reason | Should -Match 'saved Keeper vault index'
    }

    It 'is still unavailable when the refresh fails and there is no saved index' {
        Mock -ModuleName KeeperClientLogin Update-KeeperVaultIndex { throw 'keeper-not-signed-in' }
        Remove-Item -LiteralPath $script:idx -Force
        $d = Resolve-KeeperClientLogin -ClientName 'Contoso' -IndexPath $script:idx -StatusPath $script:st -SettingsPath (Join-Path $TestDrive 'none.json')
        $d.status | Should -Be 'unavailable'
        $d.reason | Should -Match 'not signed in'
    }
}