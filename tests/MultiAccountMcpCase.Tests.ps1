BeforeAll {
    $root = Split-Path $PSScriptRoot -Parent
    Import-Module (Join-Path $root 'Modules\McpLogCase.psm1') -Force
    $script:Mah = Import-Module (Join-Path $root 'Modules\MultiAccountHunter.psm1') -Force -PassThru
}

Describe 'MCP case names' {
    It 'keeps the single-user style Client_Ticket_123 by default' {
        Get-McpLogCaseName -Client 'Contoso Ltd' -Ticket '#123' | Should -Be 'Contoso_Ltd_Ticket_123'
    }
    It 'uses Client_ticket for multi-account hunts with a ticket' {
        Get-McpLogCaseName -Client 'Contoso Ltd' -Ticket '123' -Style 'plain' | Should -Be 'Contoso_Ltd_123'
    }
    It 'uses Client_hunt-<timestamp> for multi-account hunts without a ticket' {
        $stamp = Get-Date '2026-12-08 16:05:09'
        Get-McpLogCaseName -Client 'Contoso Ltd' -Ticket '' -Style 'plain' -Timestamp $stamp | Should -Be 'Contoso_Ltd_hunt-20261208-160509'
    }
    It 'builds the settings path from separate path parts' {
        $p = Get-McpLogSettingsPath
        (Split-Path (Split-Path $p -Parent) -Leaf) | Should -Be 'web-runner'
        (Split-Path $p -Leaf) | Should -Be 'mcp-log.settings.json'
    }
}

Describe 'Multi-account hunt MCP case' {
    BeforeEach {
        $script:DataRoot = Join-Path $TestDrive ('mcp-' + [guid]::NewGuid().ToString('n'))
        New-Item -ItemType Directory -Path $script:DataRoot | Out-Null
        $script:Settings = [pscustomobject]@{ url = ''; token = ''; host = ''; remotePath = ''; dataRoot = $script:DataRoot }
        $script:Summary = [pscustomobject]@{
            Accounts = @(
                [pscustomobject]@{
                    UserPrincipalName = 'ann@contoso.com'; Status = 'Success'; Error = $null
                    Rules = @([pscustomobject]@{ Name = 'x'; Hidden = $true })
                    Forwards = @()
                    SignIns = @([pscustomobject]@{ CreatedDateTime = '2026-12-08T10:00:00Z'; IPAddress = '192.0.2.10' })
                    MessageTrace = @(); Alerts = @(); OAuth = @(); AuthMethods = @()
                }
                [pscustomobject]@{
                    UserPrincipalName = 'bob@contoso.com'; Status = 'Error'; Error = 'failed'
                    Rules = @(); Forwards = @(); SignIns = @(); MessageTrace = @(); Alerts = @()
                }
            )
        }
    }

    It 'writes an overview CSV and one CSV per pulled source' {
        $folder = Join-Path $TestDrive 'stage'
        $files = @(& $script:Mah { param($s, $f) Export-MultiAccountMcpCaseFiles -Summary $s -Folder $f -TicketNumber '123' } $script:Summary $folder)
        $names = @($files | ForEach-Object { Split-Path $_ -Leaf })
        $names | Should -Contain 'MultiAccountSummary.csv'
        $names | Should -Contain 'SignInLogs.csv'
        $names | Should -Contain 'InboxRules.csv'
        $names | Should -Not -Contain 'MessageTrace.csv'
        $overview = @(Import-Csv (Join-Path $folder 'MultiAccountSummary.csv'))
        $overview.Count | Should -Be 2
        $overview[0].SignIns | Should -Be '1'
        $signins = @(Import-Csv (Join-Path $folder 'SignInLogs.csv'))
        $signins[0].User | Should -Be 'ann@contoso.com'
        $signins[0].IPAddress | Should -Be '192.0.2.10'
    }

    It 'copies the hunt into a Client_ticket case' {
        $sent = Send-MultiAccountHunterMcpCase -Summary $script:Summary -Client 'Contoso Ltd' -TicketNumber '123' -Settings $script:Settings
        $sent.Copied | Should -BeTrue
        $sent.Case | Should -Be 'Contoso_Ltd_123'
        Test-Path (Join-Path (Join-Path $script:DataRoot 'Contoso_Ltd_123') 'MultiAccountSummary.csv') | Should -BeTrue
        (Get-Content (Join-Path (Join-Path $script:DataRoot 'Contoso_Ltd_123') 'ticket.txt')).Trim() | Should -Be '123'
    }

    It 'copies a no-ticket hunt into a Client_hunt-timestamp case' {
        $stamp = Get-Date '2026-12-08 16:05:09'
        $sent = Send-MultiAccountHunterMcpCase -Summary $script:Summary -Client 'Contoso Ltd' -TicketNumber '' -Timestamp $stamp -Settings $script:Settings
        $sent.Case | Should -Be 'Contoso_Ltd_hunt-20261208-160509'
    }

    It 'falls back to the accounts email domain when no client is given' {
        $sent = Send-MultiAccountHunterMcpCase -Summary $script:Summary -Client '' -TicketNumber '77' -Settings $script:Settings
        $sent.Case | Should -Be 'contoso.com_77'
    }

    It 'strips the app registration suffix from a client label' {
        & $script:Mah { ConvertTo-MultiAccountMcpClientName -Client 'Contoso Ltd (0b8f1c2d-3e4f-4a5b-8c6d-7e8f9a0b1c2d) (ESR)' } | Should -Be 'Contoso Ltd'
    }
}
