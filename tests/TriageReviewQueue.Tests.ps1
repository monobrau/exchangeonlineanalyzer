#Requires -Version 5.1
#Requires -Modules Pester

$modulePath = Join-Path (Split-Path $PSScriptRoot -Parent) 'Modules\TriageReviewQueue.psm1'
Import-Module $modulePath -Force

Describe 'Ticket watcher review queue' {
    BeforeAll {
        $script:catalog = @(
            [pscustomobject]@{ Key = 'IncludeSignInLogs'; Label = 'Interactive sign-in logs (Graph)' }
            [pscustomobject]@{ Key = 'IncludeAuditLogs'; Label = 'Directory audit logs' }
            [pscustomobject]@{ Key = 'IncludeInboxRules'; Label = 'Inbox rules' }
        )
        function New-QueueFolder {
            param([string]$Name)
            $folder = Join-Path $TestDrive $Name
            New-Item -ItemType Directory -Path $folder | Out-Null
            [ordered]@{
                ticketId = '101'; summary = 'Office 365 Impossible Travel'; company = 'Contoso'; status = 'Dispatch'
                checkedAt = '2026-11-29T10:00:00.0000000-06:00'; outcome = 'pulled'; reason = ''; mailbox = 'user@contoso.com'
                keeper = [ordered]@{ status = 'selected'; source = 'hatz'; kind = 'global-admin'; title = 'Microsoft 365 Admin'; hasTotp = $true; reason = 'Hatz matched.'; recordUid = 'uid-secret'; login = 'admin@contoso.com' }
                plan = [ordered]@{ days = 1; logs = @('IncludeSignInLogs', 'IncludeAuditLogs'); note = 'Check sign-ins.' }
                pull = [ordered]@{ mcpCase = 'Contoso_Ticket_101'; mcpSources = @('SignInLogs'); skippedLogs = @('IncludeAuditLogs'); signIns = 5; pullNotes = @('Copied 1 log file(s).') }
                review = [ordered]@{ verdict = 'ask the client'; repullDays = 7; repullLogs = @('IncludeAuditLogs'); text = 'VERDICT: ask the client' }
            } | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $folder '101.json')
            [ordered]@{
                ticketId = '102'; summary = 'Office 365 Anomalous Login'; company = 'Fabrikam'; status = 'Dispatch'
                checkedAt = '2026-11-29T11:00:00.0000000-06:00'; outcome = 'needs-person'; reason = 'Keeper returned choose, so a person picks the account.'; mailbox = 'user@fabrikam.com'
                keeper = [ordered]@{ status = 'choose'; source = ''; kind = ''; title = ''; hasTotp = $false; reason = '' }
                plan = $null; pull = $null; review = $null
            } | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $folder '102.json')
            '{ "not": "a result" }' | Set-Content -LiteralPath (Join-Path $folder 'notes.json')
            return $folder
        }
    }

    It 'lists results without a saved state as pending review, newest first, including items left for a person' {
        $folder = New-QueueFolder 'q1'
        $queue = Get-TriageReviewQueue -Folder $folder -State 'pending'
        @($queue.items).Count | Should -Be 2
        $queue.items[0].ticketId | Should -Be '102'
        $queue.items[0].outcome | Should -Be 'needs-person'
        $queue.items[1].ticketId | Should -Be '101'
        $queue.counts.pending | Should -Be 2
        $queue.counts.reviewed | Should -Be 0
    }

    It 'marks an item reviewed with who, when, and a note, and only writes the local state file' {
        $folder = New-QueueFolder 'q2'
        $before = Get-Content -LiteralPath (Join-Path $folder '101.json') -Raw
        $item = Set-TriageReviewState -Folder $folder -TicketId '101' -State 'reviewed' -Note 'Looks fine.' -By 'tech1'
        $item.queue.state | Should -Be 'reviewed'
        $item.queue.changedBy | Should -Be 'tech1'
        $item.queue.note | Should -Be 'Looks fine.'
        $item.queue.changedAt | Should -Not -BeNullOrEmpty
        (Get-Content -LiteralPath (Join-Path $folder '101.json') -Raw) | Should -Be $before
        Test-Path (Join-Path $folder 'ReviewQueue\101.json') | Should -BeTrue
        $queue = Get-TriageReviewQueue -Folder $folder -State 'reviewed'
        @($queue.items).ticketId | Should -Be @('101')
        $queue.counts.pending | Should -Be 1
    }

    It 'dismisses and reopens an item and keeps the history' {
        $folder = New-QueueFolder 'q3'
        [void](Set-TriageReviewState -Folder $folder -TicketId '102' -State 'dismissed' -By 'tech1')
        (Get-TriageReviewQueue -Folder $folder -State 'dismissed').items[0].ticketId | Should -Be '102'
        $item = Set-TriageReviewState -Folder $folder -TicketId '102' -State 'pending' -Note 'Reopened.' -By 'tech2'
        $item.queue.state | Should -Be 'pending'
        @($item.queue.history).state | Should -Be @('dismissed', 'pending')
        (Get-TriageReviewQueue -Folder $folder).counts.pending | Should -Be 2
    }

    It 'treats a newer result for the same ticket as pending again' {
        $folder = New-QueueFolder 'q4'
        [void](Set-TriageReviewState -Folder $folder -TicketId '101' -State 'reviewed' -By 'tech1')
        $path = Join-Path $folder '101.json'
        $json = Get-Content -LiteralPath $path -Raw | ConvertFrom-Json
        $json.checkedAt = '2026-11-30T09:00:00.0000000-06:00'
        $json | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $path
        (Get-TriageReviewItem -Folder $folder -TicketId '101').queue.state | Should -Be 'pending'
    }

    It 'splits logs into downloaded, skipped, and not collected and leaves out Keeper uid and login' {
        $folder = New-QueueFolder 'q5'
        $item = Get-TriageReviewItem -Folder $folder -TicketId '101' -Catalog $script:catalog
        @($item.logs.downloaded).key | Should -Be @('IncludeSignInLogs')
        @($item.logs.skipped).key | Should -Be @('IncludeAuditLogs')
        @($item.logs.notCollected).key | Should -Be @('IncludeInboxRules')
        $item.logs.downloaded[0].label | Should -Be 'Interactive sign-in logs (Graph)'
        $item.logs.estimated | Should -BeTrue
        $item.pull.mcpCase | Should -Be 'Contoso_Ticket_101'
        $item.review.text | Should -Be 'VERDICT: ask the client'
        ($item | ConvertTo-Json -Depth 8) | Should -Not -Match 'uid-secret|admin@contoso.com'
        $left = Get-TriageReviewItem -Folder $folder -TicketId '102' -Catalog $script:catalog
        @($left.logs.downloaded).Count | Should -Be 0
        @($left.logs.notCollected).Count | Should -Be 3
    }

    It 'leaves Exchange logs out of Downloaded when the Exchange sign-in failed and gives the reason' {
        $folder = New-QueueFolder 'q8'
        $path = Join-Path $folder '101.json'
        $json = Get-Content -LiteralPath $path -Raw | ConvertFrom-Json
        $json.plan.logs = @('IncludeSignInLogs', 'IncludeInboxRules', 'IncludeAuditLogs')
        $json.pull | Add-Member -NotePropertyName collectedLogs -NotePropertyValue @('signins')
        $json.pull | Add-Member -NotePropertyName planStatus -NotePropertyValue @(
            [pscustomobject]@{ key = 'IncludeSignInLogs'; status = 'collected'; reason = '' },
            [pscustomobject]@{ key = 'IncludeInboxRules'; status = 'not-collected'; reason = 'Exchange Online sign-in failed: AADSTS65001: consent missing' },
            [pscustomobject]@{ key = 'IncludeAuditLogs'; status = 'skipped'; reason = 'The audit command cannot select this log.' }
        )
        $json.pull | Add-Member -NotePropertyName exchangeSignIn -NotePropertyValue ([pscustomobject]@{ ok = $false; error = 'AADSTS65001: consent missing' })
        $json | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $path
        $item = Get-TriageReviewItem -Folder $folder -TicketId '101' -Catalog $script:catalog
        $item.logs.estimated | Should -BeFalse
        @($item.logs.downloaded).key | Should -Be @('IncludeSignInLogs')
        @($item.logs.plannedNotCollected).key | Should -Be @('IncludeInboxRules')
        $item.logs.plannedNotCollected[0].label | Should -Be 'Inbox rules'
        $item.logs.plannedNotCollected[0].reason | Should -Be 'Exchange Online sign-in failed: AADSTS65001: consent missing'
        @($item.logs.skipped).key | Should -Be @('IncludeAuditLogs')
        @($item.logs.notCollected).Count | Should -Be 0
        $item.pull.exchangeSignIn.ok | Should -BeFalse
    }

    It 'shows the sign-in source, licensing, audit reason, and tenant changes' {
        $folder = New-QueueFolder 'q7'
        $path = Join-Path $folder '101.json'
        $json = Get-Content -LiteralPath $path -Raw | ConvertFrom-Json
        $json.pull | Add-Member -NotePropertyName signInSources -NotePropertyValue @('unified audit log')
        $json.pull | Add-Member -NotePropertyName graphSignInsLicensed -NotePropertyValue $false
        $json.pull | Add-Member -NotePropertyName ualSignIns -NotePropertyValue 3
        $json.pull | Add-Member -NotePropertyName exchangeSignIn -NotePropertyValue ([pscustomobject]@{ ok = $true; error = '' })
        $json.pull | Add-Member -NotePropertyName auditState -NotePropertyValue ([pscustomobject]@{ Enabled = $true; Reason = 'Turned on unified audit logging for this tenant at 2026-11-29 4:00 PM.' })
        $json | Add-Member -NotePropertyName tenantChanges -NotePropertyValue @([pscustomobject]@{ time = '2026-11-29T16:00:00-06:00'; command = 'Set-AdminAuditLogConfig -UnifiedAuditLogIngestionEnabled $true' })
        $json | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $path
        $item = Get-TriageReviewItem -Folder $folder -TicketId '101' -Catalog $script:catalog
        $item.pull.signInSources | Should -Be @('unified audit log')
        $item.pull.graphSignInsLicensed | Should -BeFalse
        $item.pull.auditReason | Should -Match '^Turned on unified audit logging'
        @($item.tenantChanges).command | Should -Be @('Set-AdminAuditLogConfig -UnifiedAuditLogIngestionEnabled $true')
        @((Get-TriageReviewItem -Folder $folder -TicketId '102').tenantChanges).Count | Should -Be 0
    }

    It 'stores an Entra portal sign-in CSV on the review and leaves the watcher result unchanged' {
        $folder = New-QueueFolder 'q9'
        $before = Get-Content -LiteralPath (Join-Path $folder '101.json') -Raw
        $csv = @"
Date (UTC),Request ID,User,Username,Application,Status,IP address,Location
2026-11-27T22:10:00Z,req-1,Alex,user@contoso.com,Office 365,Success,203.0.113.10,"Ashburn, Virginia, US"
2026-11-27T22:42:00Z,req-2,Alex,user@contoso.com,Office 365,Failure,198.51.100.8,"Mohali, Punjab, IN"
"@
        $saved = Import-TriageReviewEntraSignIns -Folder $folder -TicketId '101' -Csv $csv -FileName 'SignIns.csv'
        $saved.count | Should -Be 2
        $saved.fileName | Should -Be 'SignIns.csv'
        $saved.rows[0].user | Should -Be 'user@contoso.com'
        $saved.rows[0].app | Should -Be 'Office 365'
        $saved.rows[0].ip | Should -Be '203.0.113.10'
        $saved.rows[0].location | Should -Be 'Ashburn, Virginia, US'
        $saved.rows[0].status | Should -Be 'Success'
        $saved.rows[1].status | Should -Be 'Failure'
        $item = Get-TriageReviewItem -Folder $folder -TicketId '101' -Catalog $script:catalog
        $item.manualSignIns.count | Should -Be 2
        $item.manualSignIns.rows[0].user | Should -Be 'user@contoso.com'
        (Get-Content -LiteralPath (Join-Path $folder '101.json') -Raw) | Should -Be $before
        Test-Path (Join-Path $folder 'ReviewQueue\101-entra-signins.csv') | Should -BeTrue
        $again = @"
Date (UTC),Username,Application,Status,IP address,Location
2026-11-28T01:00:00Z,user@contoso.com,Office 365,Success,203.0.113.20,"Austin, Texas, US"
"@
        $replaced = Import-TriageReviewEntraSignIns -Folder $folder -TicketId '101' -Csv $again -FileName 'later.csv'
        $replaced.count | Should -Be 1
        $replaced.fileName | Should -Be 'later.csv'
        (Get-TriageReviewItem -Folder $folder -TicketId '101').manualSignIns.rows[0].ip | Should -Be '203.0.113.20'
    }

    It 'rejects a file that is not an Entra sign-in export' {
        $folder = New-QueueFolder 'q10'
        { Import-TriageReviewEntraSignIns -Folder $folder -TicketId '101' -Csv "Name,Email`nAlex,alex@contoso.com" -FileName 'people.csv' } | Should -Throw '*Entra sign-in*'
        Test-Path (Join-Path $folder 'ReviewQueue\101-entra-signins.csv') | Should -BeFalse
    }

    It 'rejects ticket numbers that are not digits and unknown states' {
        $folder = New-QueueFolder 'q6'
        { Get-TriageReviewItem -Folder $folder -TicketId '..\101' } | Should -Throw '*digits only*'
        { Set-TriageReviewState -Folder $folder -TicketId '101/../102' -State 'reviewed' } | Should -Throw '*digits only*'
        { Set-TriageReviewState -Folder $folder -TicketId '101' -State 'posted' } | Should -Throw '*pending, reviewed, or dismissed*'
        { Set-TriageReviewState -Folder $folder -TicketId '999' -State 'reviewed' } | Should -Throw '*No watcher result*'
        { Get-TriageReviewQueue -Folder $folder -State 'bogus' } | Should -Throw
        Test-Path (Join-Path $folder 'ReviewQueue') | Should -BeFalse
    }
}
