#Requires -Version 5.1
#Requires -Modules Pester

$script:modulePath = Join-Path (Split-Path $PSScriptRoot -Parent) 'Modules\Remediation.psm1'
Import-Module $script:modulePath -Force

Describe 'Unified audit sign-in review' {
    It 'keeps one or more sign-in rows without calling ToArray on each row' {
        $rows = @(
            [pscustomobject]@{ Created = '2026-11-30T12:00:00Z'; UserIds = 'mike@contoso.com'; Operations = 'UserLoggedIn' }
            [pscustomobject]@{ Created = '2026-11-30T13:00:00Z'; UserIds = 'mike@contoso.com'; Operations = 'UserLoggedIn' }
        )
        $picked = Select-RemediationUalSignInReviewSet -Rows $rows
        $review = @($picked.Shown)
        $review.Count | Should -Be 2
        $review[0].User | Should -Be 'mike@contoso.com'
        $source = Get-Content -LiteralPath (Join-Path (Split-Path $PSScriptRoot -Parent) 'Modules\Remediation.psm1') -Raw
        $source | Should -Not -Match 'pickedSignIns\.Shown\.ToArray\('
    }
}
