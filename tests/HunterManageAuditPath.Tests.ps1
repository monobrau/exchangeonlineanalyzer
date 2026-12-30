BeforeAll {
    $script:CwModule = (Resolve-Path (Join-Path $PSScriptRoot '..\Modules\ConnectWiseManage.psm1')).Path
}

Describe 'Hunter Manage audit log path' {
    It 'uses ~/.local/share when APPDATA is not set (Linux runner)' {
        $child = @'
$env:APPDATA = $null
$env:XDG_DATA_HOME = $null
$m = Import-Module '__MODULE__' -Force -PassThru
& $m { Get-ConnectWiseManageHunterAuditPath }
'@
        $child = $child.Replace('__MODULE__', $script:CwModule)
        $out = & pwsh -NoProfile -Command $child 2>&1
        $expected = Join-Path (Join-Path (Join-Path $HOME '.local') 'share') (Join-Path 'ExchangeOnlineAnalyzer' 'hunter-manage-log.jsonl')
        [string](@($out) | Select-Object -Last 1) | Should -Be $expected
    }

    It 'keeps the APPDATA location on Windows' -Skip:($IsWindows -eq $false) {
        $m = Import-Module $script:CwModule -Force -PassThru
        & $m { Get-ConnectWiseManageHunterAuditPath } | Should -Be (Join-Path $env:APPDATA 'ExchangeOnlineAnalyzer\hunter-manage-log.jsonl')
    }

    It 'honors an explicit path' {
        $m = Import-Module $script:CwModule -Force -PassThru
        $explicit = Join-Path $TestDrive 'audit.jsonl'
        & $m { param($p) Get-ConnectWiseManageHunterAuditPath -Path $p } $explicit | Should -Be $explicit
    }
}
