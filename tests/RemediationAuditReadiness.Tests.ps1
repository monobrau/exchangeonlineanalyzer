#Requires -Version 5.1
#Requires -Modules Pester

$modulePath = Join-Path (Split-Path $PSScriptRoot -Parent) 'Modules\Remediation.psm1'
Import-Module $modulePath -Force

Describe 'Unified audit readiness on a planned pull' {
    BeforeAll {
        InModuleScope Remediation {
            foreach ($name in 'Get-AdminAuditLogConfig', 'Set-AdminAuditLogConfig', 'Enable-OrganizationCustomization', 'Search-UnifiedAuditLog', 'Get-UnifiedAuditLogs', 'Get-InboxRule') {
                if (-not (Get-Command $name -ErrorAction SilentlyContinue)) {
                    . ([scriptblock]::Create("function script:$name { param([bool]`$UnifiedAuditLogIngestionEnabled, `$StartDate, `$EndDate, `$SelectedUsers, `$RecordTypes, `$IncludeExchangeItemAggregated, `$SearchErrors, `$Mailbox, [switch]`$IncludeHidden) }"))
                }
            }
        }
    }

    It 'makes no change when unified audit logging is already on' {
        InModuleScope Remediation {
            Mock Get-AdminAuditLogConfig { [pscustomobject]@{ UnifiedAuditLogIngestionEnabled = $true } }
            Mock Set-AdminAuditLogConfig { throw 'should not run' }
            $ready = Invoke-RemediationAuditReadiness -EnableIfOff
            $ready.State.Enabled | Should -BeTrue
            $ready.State.TurnedOn | Should -BeFalse
            @($ready.Changes).Count | Should -Be 0
            Should -Invoke Set-AdminAuditLogConfig -Times 0
        }
    }

    It 'turns logging on, retries after organization customization, and records each tenant change' {
        InModuleScope Remediation {
            $script:auditOn = $false
            $script:setTries = 0
            Mock Get-AdminAuditLogConfig { [pscustomobject]@{ UnifiedAuditLogIngestionEnabled = $script:auditOn } }
            Mock Set-AdminAuditLogConfig {
                $script:setTries++
                if ($script:setTries -eq 1) { throw 'The command you tried to run is not currently allowed in your organization. To run this command, you first need to run the command: Enable-OrganizationCustomization.' }
                $script:auditOn = $true
            }
            Mock Enable-OrganizationCustomization { }
            $ready = Invoke-RemediationAuditReadiness -EnableIfOff
            $ready.State.Enabled | Should -BeTrue
            $ready.State.TurnedOn | Should -BeTrue
            $ready.State.Reason | Should -Match '^Turned on unified audit logging for this tenant at .+\. It can take up to 60 minutes to start, and earlier activity was not recorded\.$'
            @($ready.Changes).command | Should -Be @('Enable-OrganizationCustomization', 'Set-AdminAuditLogConfig -UnifiedAuditLogIngestionEnabled $true')
            @($ready.Changes | Where-Object { -not $_.time }).Count | Should -Be 0
        }
    }

    It 'records the reason when turning logging on fails, and the pull continues' {
        InModuleScope Remediation {
            Mock Get-AdminAuditLogConfig { [pscustomobject]@{ UnifiedAuditLogIngestionEnabled = $false } }
            Mock Set-AdminAuditLogConfig { throw "The term 'Set-AdminAuditLogConfig' requires the Organization Management role. Ask admin@contoso.com." }
            Mock Search-UnifiedAuditLog { }
            Mock Get-UnifiedAuditLogs { , [System.Collections.ArrayList]::new() }
            Mock Get-InboxRule { [pscustomobject]@{ Name = 'Move to RSS'; Enabled = $true; Hidden = $false; Description = 'Moves mail'; DeleteMessage = $false } }
            $reply = Get-RemediationBecAudit -Command 'REMEDIATE_BEC_AUDIT|USER:user@contoso.com|START:2026-11-28T00:00:00Z|END:2026-11-29T00:00:00Z|LOGS:ualsignins,rules|ENABLEAUDIT' -GraphAuthenticated $false -ExchangeAuthenticated $true
            $reply | Should -BeLike 'REMEDIATE_BEC:*'
            $data = $reply.Substring('REMEDIATE_BEC:'.Length) | ConvertFrom-Json
            @($data.TenantChanges).Count | Should -Be 0
            $data.AuditState.Enabled | Should -BeFalse
            $data.AuditState.Reason | Should -Match 'Turning it on failed: .*Organization Management role'
            ($data.PullNotes -join "`n") | Should -Match 'Unified audit sign-in events: none\. Unified audit logging is off in this tenant'
            ($data.PullNotes -join "`n") | Should -Not -Match 'licen'
            @($data.InboxRules).Count | Should -Be 1
            $data.UalSignInsSearched | Should -BeTrue
        }
    }

    It 'explains an empty search when auditing is on, and names a missing audit role' {
        InModuleScope Remediation {
            Get-RemediationUalEmptyReason -AuditState ([pscustomobject]@{ Enabled = $true; CanSearch = $true; TurnedOn = $false }) -What 'sign-in events' |
                Should -Match 'Auditing is on; new events can take 30 minutes to 24 hours to appear'
            Get-RemediationUalEmptyReason -AuditState ([pscustomobject]@{ Enabled = $true; CanSearch = $false }) -What 'sign-in events' |
                Should -Match 'View-Only Audit Logs or Audit Logs role'
            Test-RemediationSignInNonPremium 'Authentication_RequestFromNonPremiumTenantOrB2CTenant: Neither tenant is B2C or tenant doesn''t have premium license' | Should -BeTrue
            Test-RemediationSignInNonPremium 'Request timed out' | Should -BeFalse
        }
    }
}
