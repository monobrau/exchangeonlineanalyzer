#Requires -Modules Pester
$script:remPath = Join-Path (Split-Path $PSScriptRoot -Parent) 'Modules\Remediation.psm1'

Describe 'REMEDIATE_HUNTER_USERS worker command' {
    BeforeAll {
        $remPath = Join-Path (Split-Path $PSCommandPath -Parent | Split-Path -Parent) 'Modules\Remediation.psm1'
        Import-Module $remPath -Force
    }

    It 'lists enabled users and skips disabled ones' {
        InModuleScope Remediation {
            function Get-GraphRestBearerToken { 'token' }
            function Invoke-GraphRestPaged {
                param([string]$Uri, [hashtable]$Headers = @{}, [int]$Maximum = 0)
                @(
                    [pscustomobject]@{ userPrincipalName = 'a@contoso.com'; accountEnabled = $true },
                    [pscustomobject]@{ userPrincipalName = 'disabled@contoso.com'; accountEnabled = $false },
                    [pscustomobject]@{ userPrincipalName = 'b@contoso.com'; accountEnabled = $true }
                )
            }
            $r = Invoke-RemediationWorkerCommand -Command 'REMEDIATE_HUNTER_USERS' -ClientNumber 1 -GraphAuthenticated $true -ExchangeAuthenticated $false
            $r | Should -Match '^REMEDIATE_HUNTER_USERS:'
            $doc = ($r -replace '^REMEDIATE_HUNTER_USERS:', '') | ConvertFrom-Json
            $doc.UserCount | Should -Be 2
            @($doc.Users) | Should -Be @('a@contoso.com', 'b@contoso.com')
        }
    }

    It 'flattens the comma-protected ArrayList that Invoke-GraphRestPaged returns' {
        InModuleScope Remediation {
            function Get-GraphRestBearerToken { 'token' }
            function Invoke-GraphRestPaged {
                param([string]$Uri, [hashtable]$Headers = @{}, [int]$Maximum = 0)
                $all = [System.Collections.ArrayList]::new()
                [void]$all.Add([pscustomobject]@{ userPrincipalName = 'a@contoso.com'; accountEnabled = $true })
                [void]$all.Add([pscustomobject]@{ userPrincipalName = 'b@contoso.com'; accountEnabled = $true })
                [void]$all.Add([pscustomobject]@{ userPrincipalName = 'c@contoso.com'; accountEnabled = $true })
                return ,$all
            }
            $r = Invoke-RemediationWorkerCommand -Command 'REMEDIATE_HUNTER_USERS' -ClientNumber 1 -GraphAuthenticated $true -ExchangeAuthenticated $false
            $doc = ($r -replace '^REMEDIATE_HUNTER_USERS:', '') | ConvertFrom-Json
            $doc.UserCount | Should -Be 3
            @($doc.Users) | Should -Be @('a@contoso.com', 'b@contoso.com', 'c@contoso.com')
        }
    }
    It 'fails clearly when Graph is not signed in' {
        $r = Invoke-RemediationWorkerCommand -Command 'REMEDIATE_HUNTER_USERS' -ClientNumber 1 -GraphAuthenticated $false -ExchangeAuthenticated $false
        $r | Should -Match '^REMEDIATE_FAILED:Graph authentication not completed'
    }

    It 'returns a failure when Graph errors' {
        InModuleScope Remediation {
            function Get-GraphRestBearerToken { 'token' }
            function Invoke-GraphRestPaged { param([string]$Uri, [hashtable]$Headers = @{}, [int]$Maximum = 0) throw 'Insufficient privileges' }
            $r = Invoke-RemediationWorkerCommand -Command 'REMEDIATE_HUNTER_USERS' -ClientNumber 1 -GraphAuthenticated $true -ExchangeAuthenticated $false
            $r | Should -Match '^REMEDIATE_FAILED:Graph user list failed: Insufficient privileges'
        }
    }
}