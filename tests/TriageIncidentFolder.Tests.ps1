#Requires -Modules Pester

$root = Split-Path $PSScriptRoot -Parent
Import-Module (Join-Path $root 'Modules\EmailTriage.psm1') -Force

Describe 'Client incident folder' {
    It 'writes a ticket folder under Network Documentation\incidents' {
        $docs = Join-Path $TestDrive 'Client Documentation - General'
        New-Item -ItemType Directory -Path $docs | Out-Null
        $env:EOA_CLIENT_DOCUMENTATION_ROOT = $docs
        try {
            $folder = Save-TriageClientIncidentLogs -CompanyName 'American Power & Communications Group' -Ticket '1917444' -Data ([pscustomobject]@{
                    MessageTrace = @([pscustomobject]@{ Sender = 'a@contoso.com'; Subject = 'Invoice' })
                    Forwards     = @()
                    PullNotes    = @('Exchange Online signed in.')
                })
            $folder | Should -Be (Join-Path $docs 'American Power & Communications Group\Network Documentation\incidents\1917444')
            Test-Path -LiteralPath (Join-Path $folder 'MessageTrace.csv') | Should -BeTrue
            Test-Path -LiteralPath (Join-Path $folder 'MailboxForwarding.csv') | Should -BeFalse
            (Get-Content -LiteralPath (Join-Path $folder 'PullNotes.txt') -Raw) | Should -Match 'Exchange Online signed in'
            (Import-Csv -LiteralPath (Join-Path $folder 'MessageTrace.csv')).Subject | Should -Be 'Invoice'
        }
        finally {
            Remove-Item Env:EOA_CLIENT_DOCUMENTATION_ROOT -ErrorAction SilentlyContinue
        }
    }

    It 'copies a ticket folder onto a local mount when ssh is not set' {
        $docs = Join-Path $TestDrive 'missing-docs'
        $mount = Join-Path $TestDrive 'mount'
        New-Item -ItemType Directory -Path $mount | Out-Null
        $settings = Join-Path $TestDrive 'incident-sync.settings.json'
        @{ sshHost = ''; identityFile = ''; remoteRoot = $mount; rcloneRemote = '' } | ConvertTo-Json | Set-Content -LiteralPath $settings -Encoding utf8
        $env:EOA_CLIENT_DOCUMENTATION_ROOT = $docs
        $env:EOA_INCIDENT_SYNC_SETTINGS = $settings
        try {
            $folder = Save-TriageClientIncidentLogs -CompanyName 'American Power & Communications Group' -Ticket '1917444' -Data ([pscustomobject]@{
                    MessageTrace = @([pscustomobject]@{ Subject = 'Invoice' })
                })
            $expected = Join-Path $mount 'American Power & Communications Group\Network Documentation\incidents\1917444'
            $folder | Should -Be $expected
            (Import-Csv -LiteralPath (Join-Path $expected 'MessageTrace.csv')).Subject | Should -Be 'Invoice'
        }
        finally {
            Remove-Item Env:EOA_CLIENT_DOCUMENTATION_ROOT -ErrorAction SilentlyContinue
            Remove-Item Env:EOA_INCIDENT_SYNC_SETTINGS -ErrorAction SilentlyContinue
        }
    }

    It 'does not create a folder when the documentation root is missing' {
        $env:EOA_CLIENT_DOCUMENTATION_ROOT = Join-Path $TestDrive 'missing-docs'
        try {
            Save-TriageClientIncidentLogs -CompanyName 'Contoso' -Ticket '1' -Data ([pscustomobject]@{ MessageTrace = @([pscustomobject]@{ Subject = 'x' }) }) | Should -Be ''
        }
        finally {
            Remove-Item Env:EOA_CLIENT_DOCUMENTATION_ROOT -ErrorAction SilentlyContinue
        }
    }
}
