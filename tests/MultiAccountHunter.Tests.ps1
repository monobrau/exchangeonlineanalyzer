#Requires -Version 5.1
#Requires -Modules Pester

$modulePath = Join-Path (Split-Path $PSScriptRoot -Parent) 'Modules\MultiAccountHunter.psm1'
Import-Module $modulePath -Force

Describe 'Multi-account threat hunter' {
    It 'returns specific users when mode is specific' {
        $mockSession = [pscustomobject]@{ Tenants = @{} }
        $users = @('user1@test.com', 'user2@test.com', 'user3@test.com')
        $result = Get-MultiAccountHunterUserList -Mode 'specific' -Users $users -Session $mockSession -ClientNumber 1
        $result.Count | Should -Be 3
        $result[0] | Should -Be 'user1@test.com'
        $result[1] | Should -Be 'user2@test.com'
        $result[2] | Should -Be 'user3@test.com'
    }

    It 'filters out empty strings from user list' {
        $mockSession = [pscustomobject]@{ Tenants = @{} }
        $users = @('user1@test.com', '', 'user2@test.com', $null)
        $result = Get-MultiAccountHunterUserList -Mode 'specific' -Users $users -Session $mockSession -ClientNumber 1
        $result.Count | Should -Be 2
        $result | Should -Contain 'user1@test.com'
        $result | Should -Contain 'user2@test.com'
    }

    It 'converts pull results to audit summary' {
        $mockResults = @{
            'user1@test.com' = @{
                Lists = 'REMEDIATE_HUNTER_PACK:{"Lists":{"Rules":[{"Name":"TestRule","Hidden":true}],"Users":[{"UserPrincipalName":"user1@test.com","Forwards":[]}]},"Graph":{"Methods":[],"Grants":[]}}'
                Audit = 'REMEDIATE_BEC:{"SignIns":[],"MessageTrace":[],"Alerts":[],"MfaPosture":"Enabled"}'
                Error = $null
            }
            'user2@test.com' = @{
                Lists = $null
                Audit = $null
                Error = 'Connection timeout'
            }
        }

        $summary = ConvertTo-MultiAccountAuditSummary -Results $mockResults -Instructions 'Test investigation' -Days 7
        $summary.TotalCount | Should -Be 2
        $summary.SuccessCount | Should -Be 1
        $summary.ErrorCount | Should -Be 1
        $summary.WindowDays | Should -Be 7
        $summary.Instructions | Should -Be 'Test investigation'

        $user1 = $summary.Accounts | Where-Object { $_.UserPrincipalName -eq 'user1@test.com' }
        $user1.Status | Should -Be 'Success'
        $user1.Rules.Count | Should -Be 1
        $user1.Rules[0].Name | Should -Be 'TestRule'
        $user1.Rules[0].Hidden | Should -Be $true

        $user2 = $summary.Accounts | Where-Object { $_.UserPrincipalName -eq 'user2@test.com' }
        $user2.Status | Should -Be 'Error'
        $user2.Error | Should -Be 'Connection timeout'
    }

    It 'exports summary and findings to files' {
        $mockSummary = [pscustomobject]@{
            Accounts     = @(
                [pscustomobject]@{
                    UserPrincipalName = 'user1@test.com'
                    Status            = 'Success'
                    Rules             = @(
                        [pscustomobject]@{ Name = 'SuspiciousRule'; Hidden = $true; RedirectTo = 'evil@bad.com'; DeleteMessage = $false; ForwardTo = ''; ForwardAsAttachmentTo = '' }
                    )
                    Forwards          = @([pscustomobject]@{ Address = 'forward@external.com'; Field = 'Smtp' })
                    SignIns           = @()
                    MessageTrace      = @()
                    Alerts            = @()
                }
                [pscustomobject]@{
                    UserPrincipalName = 'user2@test.com'
                    Status            = 'Success'
                    Rules             = @()
                    Forwards          = @()
                    SignIns           = @([pscustomobject]@{ RiskLevelDuringSignIn = 'high' })
                    MessageTrace      = @()
                    Alerts            = @()
                }
            )
            Instructions = 'Test'
            WindowDays   = 7
            TotalCount   = 2
            SuccessCount = 2
            ErrorCount   = 0
        }

        $result = Export-MultiAccountHunterReport -Summary $mockSummary -OutputFolder $TestDrive -TicketNumber '12345'
        
        Test-Path -LiteralPath $result.SummaryFile | Should -Be $true
        $result.FindingsFile | Should -Not -BeNullOrEmpty
        Test-Path -LiteralPath $result.FindingsFile | Should -Be $true
        $result.FindingCount | Should -BeGreaterThan 0

        $summaryContent = Get-Content -LiteralPath $result.SummaryFile -Raw | ConvertFrom-Json
        $summaryContent.TotalCount | Should -Be 2
        $summaryContent.Instructions | Should -Be 'Test'

        $findings = Import-Csv -LiteralPath $result.FindingsFile
        $findings.Count | Should -BeGreaterThan 0
        $findings | Where-Object { $_.Category -eq 'SuspiciousRule' } | Should -Not -BeNullOrEmpty
        $findings | Where-Object { $_.Category -eq 'Forwarding' } | Should -Not -BeNullOrEmpty
        $findings | Where-Object { $_.Category -eq 'RiskySignIn' } | Should -Not -BeNullOrEmpty
    }

    It 'handles accounts with no findings' {
        $mockSummary = [pscustomobject]@{
            Accounts     = @(
                [pscustomobject]@{
                    UserPrincipalName = 'clean@test.com'
                    Status            = 'Success'
                    Rules             = @()
                    Forwards          = @()
                    SignIns           = @()
                    MessageTrace      = @()
                    Alerts            = @()
                }
            )
            Instructions = 'Test'
            WindowDays   = 7
            TotalCount   = 1
            SuccessCount = 1
            ErrorCount   = 0
        }

        $result = Export-MultiAccountHunterReport -Summary $mockSummary -OutputFolder $TestDrive
        Test-Path -LiteralPath $result.SummaryFile | Should -Be $true
        $result.FindingsFile | Should -BeNullOrEmpty
        $result.FindingCount | Should -Be 0
    }

    It 'identifies suspicious rules correctly' {
        $mockSummary = [pscustomobject]@{
            Accounts     = @(
                [pscustomobject]@{
                    UserPrincipalName = 'test@test.com'
                    Status            = 'Success'
                    Rules             = @(
                        [pscustomobject]@{ Name = 'Hidden'; Hidden = $true; RedirectTo = ''; ForwardTo = ''; ForwardAsAttachmentTo = ''; DeleteMessage = $false }
                        [pscustomobject]@{ Name = 'Forward'; Hidden = $false; RedirectTo = ''; ForwardTo = 'ext@bad.com'; ForwardAsAttachmentTo = ''; DeleteMessage = $false }
                        [pscustomobject]@{ Name = 'Delete'; Hidden = $false; RedirectTo = ''; ForwardTo = ''; ForwardAsAttachmentTo = ''; DeleteMessage = $true }
                        [pscustomobject]@{ Name = 'Normal'; Hidden = $false; RedirectTo = ''; ForwardTo = ''; ForwardAsAttachmentTo = ''; DeleteMessage = $false }
                    )
                    Forwards          = @()
                    SignIns           = @()
                    MessageTrace      = @()
                    Alerts            = @()
                }
            )
            Instructions = 'Test'
            WindowDays   = 7
            TotalCount   = 1
            SuccessCount = 1
            ErrorCount   = 0
        }

        $result = Export-MultiAccountHunterReport -Summary $mockSummary -OutputFolder $TestDrive
        $result.FindingCount | Should -Be 3
        
        $findings = Import-Csv -LiteralPath $result.FindingsFile
        $findings.Count | Should -Be 3
        ($findings | Where-Object { $_.Detail -match 'Hidden.*True' }).Count | Should -BeGreaterOrEqual 1
        ($findings | Where-Object { $_.Detail -match 'ForwardTo.*ext@bad.com' }).Count | Should -BeGreaterOrEqual 1
        ($findings | Where-Object { $_.Detail -match 'DeleteMessage.*True' }).Count | Should -BeGreaterOrEqual 1
    }
}
