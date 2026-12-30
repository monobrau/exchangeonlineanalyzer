#Requires -Modules Pester

Describe 'Multi-account report revision' {
    BeforeAll {
        $root = Split-Path $PSCommandPath -Parent | Split-Path -Parent
        Import-Module (Join-Path $root 'Modules\MultiAccountHunter.psm1') -Force
        $script:prior = @(
            'MULTI-ACCOUNT THREAT HUNTER REPORT'
            ''
            'Summary: 3 accounts reviewed. One account has a hidden inbox rule that forwards to an external address.'
            ''
            'Investigation Parameters:'
            '- Mode: all'
            '- Accounts reviewed: 3'
        ) -join "`n"
    }
    BeforeEach {
        $script:multi = Join-Path $TestDrive 'multi-hunter-settings.json'
        $script:ai = Join-Path $TestDrive 'ai-review.settings.json'
        Remove-Item -LiteralPath $script:multi, $script:ai -Force -ErrorAction SilentlyContinue
    }

    It 'uses the AI review settings and returns the rewritten report' {
        @{ provider = 'hatz'; model = 'anthropic.claude-sonnet-5'; apiKey = 'test-key' } | ConvertTo-Json | Set-Content -LiteralPath $script:ai
        InModuleScope MultiAccountHunter -Parameters @{ prior = $script:prior; multi = $script:multi; ai = $script:ai } {
            param($prior, $multi, $ai)
            $script:captured = $null
            Mock Invoke-RestMethod {
                $script:captured = $Body
                [pscustomobject]@{ choices = @([pscustomobject]@{ message = [pscustomobject]@{ content = "MULTI-ACCOUNT THREAT HUNTER REPORT`n`nShort summary: one suspicious forwarding rule." } }) }
            }
            $r = Invoke-MultiAccountReportRevision -PriorReport $prior -Revision 'Make it shorter.' -Instructions 'Focus on inbox rules' -Mode all -Days 7 -SettingsPath $multi -AiReviewSettingsPath $ai
            $r.Revised | Should -Be $true
            $r.Source | Should -Be 'ai-review.settings.json'
            $r.Report | Should -Match '^MULTI-ACCOUNT THREAT HUNTER REPORT'
            $r.AnalysisNote | Should -Match 'settings from ai-review.settings.json'
            $body = $script:captured | ConvertFrom-Json
            $sys = ($body.messages | Where-Object { $_.role -eq 'system' }).content
            $usr = ($body.messages | Where-Object { $_.role -eq 'user' }).content
            $sys | Should -Match 'multi-account report format'
            $sys | Should -Match 'Do not add "Triage analysis" headings'
            $usr | Should -Match 'Scope: All accounts in the tenant'
            $usr | Should -Match 'Make it shorter.'
            $usr | Should -Match 'Focus on inbox rules'
        }
    }

    It 'prefers multi-hunter-settings.json over the AI review settings' {
        @{ LlmProvider = 'claude'; LlmModel = 'claude-sonnet-5'; LlmApiKey = 'multi-key' } | ConvertTo-Json | Set-Content -LiteralPath $script:multi
        @{ provider = 'hatz'; model = 'anthropic.claude-sonnet-5'; apiKey = 'ai-key' } | ConvertTo-Json | Set-Content -LiteralPath $script:ai
        InModuleScope MultiAccountHunter -Parameters @{ prior = $script:prior; multi = $script:multi; ai = $script:ai } {
            param($prior, $multi, $ai)
            Mock Invoke-RestMethod { [pscustomobject]@{ content = @([pscustomobject]@{ type = 'text'; text = 'MULTI-ACCOUNT THREAT HUNTER REPORT revised' }) } }
            $r = Invoke-MultiAccountReportRevision -PriorReport $prior -Revision 'x' -SettingsPath $multi -AiReviewSettingsPath $ai
            $r.Source | Should -Be 'multi-hunter-settings.json'
            $r.Provider | Should -Be 'claude'
        }
    }

    It 'falls back to the unchanged report when no LLM is configured' {
        InModuleScope MultiAccountHunter -Parameters @{ prior = $script:prior; multi = $script:multi; ai = $script:ai } {
            param($prior, $multi, $ai)
            Mock Invoke-RestMethod { throw 'should not be called' }
            $r = Invoke-MultiAccountReportRevision -PriorReport $prior -Revision 'x' -SettingsPath $multi -AiReviewSettingsPath $ai
            $r.Revised | Should -Be $false
            $r.Source | Should -Be 'none'
            $r.Report | Should -Be $prior
            $r.AnalysisNote | Should -Match 'rule-based'
            Should -Invoke Invoke-RestMethod -Times 0
        }
    }

    It 'returns the prior report when the LLM call fails' {
        @{ provider = 'hatz'; model = 'anthropic.claude-sonnet-5'; apiKey = 'test-key' } | ConvertTo-Json | Set-Content -LiteralPath $script:ai
        InModuleScope MultiAccountHunter -Parameters @{ prior = $script:prior; multi = $script:multi; ai = $script:ai } {
            param($prior, $multi, $ai)
            Mock Invoke-RestMethod { throw 'boom' }
            $r = Invoke-MultiAccountReportRevision -PriorReport $prior -Revision 'x' -SettingsPath $multi -AiReviewSettingsPath $ai -WarningAction SilentlyContinue
            $r.Revised | Should -Be $false
            $r.Report | Should -Be $prior
            $r.Error | Should -Match 'boom'
        }
    }

    It 'uses a default revision for Review again when none is typed' {
        @{ provider = 'hatz'; model = 'anthropic.claude-sonnet-5'; apiKey = 'test-key' } | ConvertTo-Json | Set-Content -LiteralPath $script:ai
        InModuleScope MultiAccountHunter -Parameters @{ prior = $script:prior; multi = $script:multi; ai = $script:ai } {
            param($prior, $multi, $ai)
            $script:captured = $null
            Mock Invoke-RestMethod { $script:captured = $Body; [pscustomobject]@{ choices = @([pscustomobject]@{ message = [pscustomobject]@{ content = 'MULTI-ACCOUNT THREAT HUNTER REPORT ok' } }) } }
            $null = Invoke-MultiAccountReportRevision -PriorReport $prior -Revision '' -Mode specific -Users @('a@example.com', 'b@example.com') -SettingsPath $multi -AiReviewSettingsPath $ai
            $usr = (($script:captured | ConvertFrom-Json).messages | Where-Object { $_.role -eq 'user' }).content
            $usr | Should -Match 'Review the previous report again'
            $usr | Should -Match 'Specific accounts \(2 selected\)'
        }
    }

    It 'requires a prior report' {
        { Invoke-MultiAccountReportRevision -PriorReport '' -Revision 'x' } | Should -Throw -ExpectedMessage '*before revising*'
    }

    It 'exposes the new route in the web runner without requiring a session' {
        $runner = Get-Content -LiteralPath (Join-Path (Split-Path $PSCommandPath -Parent | Split-Path -Parent) 'web-runner\Start-BulkWebRunner.ps1') -Raw
        $i = $runner.IndexOf("if (`$Path -eq '/api/multi-hunter/revise' -and `$Method -eq 'POST')")
        $i | Should -BeGreaterThan 0
        $block = $runner.Substring($i, 1800)
        $block | Should -Match 'Invoke-MultiAccountReportRevision'
        $block | Should -Not -Match 'BulkSession'
    }

    It 'points the hunter page multi-account revise at the new route' {
        $js = Get-Content -LiteralPath (Join-Path (Split-Path $PSCommandPath -Parent | Split-Path -Parent) 'web-runner\www\hunter.js') -Raw
        $s = $js.IndexOf('async function reviseMultiReview(revision) {')
        $e = $js.IndexOf('async function reviseReview() {', $s)
        $fn = $js.Substring($s, $e - $s)
        $fn | Should -Match '/api/multi-hunter/revise'
        $fn | Should -Not -Match 'bec-review'
    }
}