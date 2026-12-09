#Requires -Version 5.1
#Requires -Modules Pester

$modulePath = Join-Path (Split-Path $PSScriptRoot -Parent) 'Modules\MultiAccountHunter.psm1'
Import-Module $modulePath -Force

Describe 'Multi-account hunter all-accounts user list' {
    BeforeAll {
        # Stand-ins for the web runner's BulkRunnerSession commands (not imported by the module).
        function global:Send-BulkRunnerCommand {
            param($Session, [int]$ClientNumber, [string]$Command, [int]$TimeoutSeconds = 60, [switch]$NoWait)
            $global:SentCommands.Add($Command)
            return $null
        }
        function global:Sync-BulkRunnerTenantResponseFromFile {
            param($Session, [int]$ClientNumber)
            $global:PollCount++
            if ($global:PollCount -le $global:StartedPolls) { return 'REMEDIATE_STARTED' }
            return $global:FinalResponse
        }
    }
    AfterAll {
        Remove-Item function:global:Send-BulkRunnerCommand -ErrorAction SilentlyContinue
        Remove-Item function:global:Sync-BulkRunnerTenantResponseFromFile -ErrorAction SilentlyContinue
    }
    BeforeEach {
        $global:SentCommands = New-Object System.Collections.Generic.List[string]
        $global:PollCount = 0
        $global:StartedPolls = 1
        $global:FinalResponse = $null
        $script:session = [pscustomobject]@{ Tenants = @{ '1' = @{} } }
    }

    It 'sends the worker command REMEDIATE_HUNTER_USERS and returns the enabled users' {
        $global:FinalResponse = 'REMEDIATE_HUNTER_USERS:{"UserCount":3,"Users":["a@contoso.com","b@contoso.com","c@contoso.com"]}'
        $r = @(Get-MultiAccountHunterUserList -Mode 'all' -Session $script:session -ClientNumber 1 -MaxUsers 100)
        $global:SentCommands[0] | Should -Be 'REMEDIATE_HUNTER_USERS'
        $r.Count | Should -Be 3
        $r[1] | Should -Be 'b@contoso.com'
    }

    It 'keeps polling past the REMEDIATE_STARTED response' {
        $global:StartedPolls = 3
        $global:FinalResponse = 'REMEDIATE_HUNTER_USERS:{"UserCount":1,"Users":["only@contoso.com"]}'
        $r = @(Get-MultiAccountHunterUserList -Mode 'all' -Session $script:session -ClientNumber 1 -MaxUsers 100)
        $global:PollCount | Should -BeGreaterOrEqual 4
        $r | Should -Be @('only@contoso.com')
    }

    It 'handles a single user serialized as a string' {
        $global:FinalResponse = 'REMEDIATE_HUNTER_USERS:{"UserCount":1,"Users":"solo@contoso.com"}'
        $r = @(Get-MultiAccountHunterUserList -Mode 'all' -Session $script:session -ClientNumber 1 -MaxUsers 100)
        $r.Count | Should -Be 1
    }

    It 'reports the worker failure reason' {
        $global:FinalResponse = 'REMEDIATE_FAILED:Graph authentication not completed. Sign in to Graph for this tenant, then retry.'
        { Get-MultiAccountHunterUserList -Mode 'all' -Session $script:session -ClientNumber 1 -MaxUsers 100 } |
            Should -Throw -ExpectedMessage '*Graph authentication not completed*'
    }

    It 'applies the MaxUsers limit' {
        $global:FinalResponse = 'REMEDIATE_HUNTER_USERS:{"UserCount":3,"Users":["a@contoso.com","b@contoso.com","c@contoso.com"]}'
        $r = @(Get-MultiAccountHunterUserList -Mode 'all' -Session $script:session -ClientNumber 1 -MaxUsers 2 -WarningAction SilentlyContinue)
        $r.Count | Should -Be 2
    }

    It 'parses and de-duplicates the response payload' {
        $r = @(ConvertFrom-MultiAccountHunterUserListResponse -Response 'REMEDIATE_HUNTER_USERS:{"Users":["A@contoso.com","a@contoso.com","",null,"b@contoso.com"]}')
        $r.Count | Should -Be 2
    }
}