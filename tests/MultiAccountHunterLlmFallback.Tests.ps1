#Requires -Version 5.1
#Requires -Modules Pester

$modulePath = Join-Path (Split-Path $PSScriptRoot -Parent) 'Modules\MultiAccountHunter.psm1'
Import-Module $modulePath -Force

Describe 'Multi-account hunter LLM settings fallback' {
    BeforeEach {
        $script:multiPath = Join-Path $TestDrive 'multi-hunter-settings.json'
        $script:aiPath = Join-Path $TestDrive 'ai-review.settings.json'
        Remove-Item -LiteralPath $script:multiPath, $script:aiPath -Force -ErrorAction SilentlyContinue
    }

    It 'uses the AI review settings when no multi-hunter settings exist' {
        @{ provider = 'hatz'; model = 'anthropic.claude-sonnet-5'; apiKey = 'test-ai-key' } | ConvertTo-Json | Set-Content -LiteralPath $script:aiPath
        $c = Resolve-MultiAccountHunterLlmConfig -SettingsPath $script:multiPath -AiReviewSettingsPath $script:aiPath
        $c.Configured | Should -Be $true
        $c.Source | Should -Be 'ai-review.settings.json'
        $c.Provider | Should -Be 'hatz'
        $c.Model | Should -Be 'anthropic.claude-sonnet-5'
        $c.ApiKey | Should -Be 'test-ai-key'
    }

    It 'prefers explicit multi-hunter settings over the AI review settings' {
        @{ LlmProvider = 'claude'; LlmModel = 'claude-sonnet-5'; LlmApiKey = 'test-multi-key' } | ConvertTo-Json | Set-Content -LiteralPath $script:multiPath
        @{ provider = 'hatz'; model = 'anthropic.claude-sonnet-5'; apiKey = 'test-ai-key' } | ConvertTo-Json | Set-Content -LiteralPath $script:aiPath
        $c = Resolve-MultiAccountHunterLlmConfig -SettingsPath $script:multiPath -AiReviewSettingsPath $script:aiPath
        $c.Source | Should -Be 'multi-hunter-settings.json'
        $c.Provider | Should -Be 'claude'
        $c.ApiKey | Should -Be 'test-multi-key'
    }

    It 'falls back to the AI review settings when multi-hunter settings have a provider but no key' {
        @{ LlmProvider = 'chatgpt'; LlmApiKey = '' } | ConvertTo-Json | Set-Content -LiteralPath $script:multiPath
        @{ provider = 'hatz'; model = 'anthropic.claude-sonnet-5'; apiKey = 'test-ai-key' } | ConvertTo-Json | Set-Content -LiteralPath $script:aiPath
        $c = Resolve-MultiAccountHunterLlmConfig -SettingsPath $script:multiPath -AiReviewSettingsPath $script:aiPath
        $c.Source | Should -Be 'ai-review.settings.json'
        $c.Provider | Should -Be 'hatz'
    }

    It 'fills in the default model for the provider when the AI review settings have none' {
        @{ provider = 'claude'; model = ''; apiKey = 'test-ai-key' } | ConvertTo-Json | Set-Content -LiteralPath $script:aiPath
        $c = Resolve-MultiAccountHunterLlmConfig -SettingsPath $script:multiPath -AiReviewSettingsPath $script:aiPath
        $c.Model | Should -Be 'claude-sonnet-5'
    }

    It 'reports no LLM when neither file has a usable provider and key' {
        @{ provider = 'off'; model = ''; apiKey = '' } | ConvertTo-Json | Set-Content -LiteralPath $script:aiPath
        $c = Resolve-MultiAccountHunterLlmConfig -SettingsPath $script:multiPath -AiReviewSettingsPath $script:aiPath
        $c.Configured | Should -Be $false
        $c.Source | Should -Be 'none'
    }

    It 'returns the analysis text with source and provider metadata' {
        @{ provider = 'hatz'; model = 'anthropic.claude-sonnet-5'; apiKey = 'test-ai-key' } | ConvertTo-Json | Set-Content -LiteralPath $script:aiPath
        Mock -ModuleName MultiAccountHunter Invoke-RestMethod {
            return [pscustomobject]@{ choices = @([pscustomobject]@{ message = [pscustomobject]@{ content = 'Synthetic analysis.' } }) }
        }
        $summary = [pscustomobject]@{ Mode = 'all'; TotalCount = 1; WindowDays = 7; Accounts = @() }
        $r = Invoke-MultiAccountLlmAnalysis -Summary $summary -Instructions 'Review for signs of compromise' -SettingsPath $script:multiPath -AiReviewSettingsPath $script:aiPath
        $r.Text | Should -Be 'Synthetic analysis.'
        $r.Source | Should -Be 'ai-review.settings.json'
        $r.Provider | Should -Be 'hatz'
        $r.Endpoint | Should -Match 'hatz'
        Should -Invoke -ModuleName MultiAccountHunter Invoke-RestMethod -Times 1
    }

    It 'returns empty text and source none when no LLM is configured' {
        $summary = [pscustomobject]@{ Mode = 'all'; TotalCount = 1; WindowDays = 7; Accounts = @() }
        $r = Invoke-MultiAccountLlmAnalysis -Summary $summary -Instructions 'x' -SettingsPath $script:multiPath -AiReviewSettingsPath $script:aiPath
        $r.Text | Should -Be ''
        $r.Source | Should -Be 'none'
    }
}