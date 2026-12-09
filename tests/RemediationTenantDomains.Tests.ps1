#Requires -Modules Pester

Describe 'REMEDIATE_TENANT_DOMAINS worker command' {
    BeforeAll {
        $remPath = Join-Path (Split-Path $PSCommandPath -Parent | Split-Path -Parent) 'Modules\Remediation.psm1'
        Import-Module $remPath -Force
    }

    It 'merges Exchange accepted domains with verified Graph domains' {
        InModuleScope Remediation {
            function Get-AcceptedDomain { param([string]$ErrorAction) @([pscustomobject]@{ DomainName = 'Contoso.com' }, [pscustomobject]@{ DomainName = 'contoso-alias.com' }) }
            function Get-GraphRestBearerToken { 'token' }
            function Restore-RemediationGraphToken { }
            function Invoke-GraphRestPaged {
                param([string]$Uri, [hashtable]$Headers = @{}, [int]$Maximum = 0)
                $all = [System.Collections.ArrayList]::new()
                [void]$all.Add([pscustomobject]@{ id = 'contoso.com'; isVerified = $true })
                [void]$all.Add([pscustomobject]@{ id = 'contoso.onmicrosoft.com'; isVerified = $true })
                [void]$all.Add([pscustomobject]@{ id = 'pending.example'; isVerified = $false })
                return ,$all
            }
            $r = Invoke-RemediationWorkerCommand -Command 'REMEDIATE_TENANT_DOMAINS' -ClientNumber 1 -GraphAuthenticated $true -ExchangeAuthenticated $true
            $r | Should -Match '^REMEDIATE_TENANT_DOMAINS:'
            $doc = ($r -replace '^REMEDIATE_TENANT_DOMAINS:', '') | ConvertFrom-Json
            @($doc.Domains) | Should -Be @('contoso.com', 'contoso-alias.com', 'contoso.onmicrosoft.com')
            @($doc.Sources) | Should -Be @('exchange', 'graph')
        }
    }

    It 'works with Exchange only' {
        InModuleScope Remediation {
            function Get-AcceptedDomain { param([string]$ErrorAction) @([pscustomobject]@{ DomainName = 'fabrikam.com' }) }
            $r = Invoke-RemediationWorkerCommand -Command 'REMEDIATE_TENANT_DOMAINS' -ClientNumber 2 -GraphAuthenticated $false -ExchangeAuthenticated $true
            $doc = ($r -replace '^REMEDIATE_TENANT_DOMAINS:', '') | ConvertFrom-Json
            @($doc.Domains) | Should -Be @('fabrikam.com')
            @($doc.Sources) | Should -Be @('exchange')
        }
    }

    It 'fails clearly with no sign-in' {
        $r = Invoke-RemediationWorkerCommand -Command 'REMEDIATE_TENANT_DOMAINS' -ClientNumber 3 -GraphAuthenticated $false -ExchangeAuthenticated $false
        $r | Should -Match '^REMEDIATE_FAILED:Tenant domains need Exchange or Graph sign-in'
    }

    It 'reports the error when every source fails' {
        InModuleScope Remediation {
            function Get-AcceptedDomain { param([string]$ErrorAction) throw 'session expired' }
            $r = Invoke-RemediationWorkerCommand -Command 'REMEDIATE_TENANT_DOMAINS' -ClientNumber 4 -GraphAuthenticated $false -ExchangeAuthenticated $true
            $r | Should -Match '^REMEDIATE_FAILED:Tenant domains could not be read\. exchange: session expired'
        }
    }
}
