#Requires -Version 5.1
#Requires -Modules Pester

$modulePath = Join-Path (Split-Path $PSScriptRoot -Parent) 'Modules\TriageWatcher.psm1'
Import-Module $modulePath -Force

Describe 'Ticket watcher' {
    BeforeAll {
        function New-WatcherSteps {
            param([object[]]$Queue, [hashtable]$Tickets, [hashtable]$Keeper, [scriptblock]$Allow = { $true })
            $calls = [ordered]@{ Pull = New-Object System.Collections.Generic.List[object]; Review = 0; Keeper = 0 }
            $steps = @{
                Queue     = { $Queue }.GetNewClosure()
                Ticket    = { param($id) $Tickets[$id] }.GetNewClosure()
                Keeper    = { param($client, $text) $calls.Keeper++; $Keeper[$client] }.GetNewClosure()
                Plan      = { param($text) [pscustomobject]@{ days = 7; logs = @('IncludeSignInLogs', 'IncludeAuditLogs'); note = 'Check sign-ins.' } }
                Pull      = { param($req) [void]$calls.Pull.Add($req); [pscustomobject]@{ McpCase = 'Contoso_Ticket_101'; mcpSources = @('SignInLogs'); skippedLogs = @('IncludeAuditLogs'); SignIns = @(1, 2); PullNotes = @('Copied 1 log file(s).') } }.GetNewClosure()
                Review    = { param($facts) $calls.Review++; [pscustomobject]@{ verdict = 'ask the client'; repullDays = 0; repullLogs = @(); text = 'VERDICT: ask the client' } }.GetNewClosure()
                BeginPull = $Allow
                EndPull   = { }
            }
            return @{ Steps = $steps; Calls = $calls }
        }
        $script:selected = [ordered]@{ status = 'selected'; source = 'hatz'; kind = 'global-admin'; title = 'Microsoft 365 Admin'; hasTotp = $true; login = 'admin@contoso.com'; recordUid = 'uid-secret' }
        $script:choose = [ordered]@{ status = 'choose'; source = ''; kind = ''; title = ''; hasTotp = $false; login = ''; recordUid = '' }
    }

    It 'takes every unowned New or Dispatch ticket, including spam and endpoint alerts' {
        Test-TriageWatcherTicket -Row ([pscustomobject]@{ status = 'Dispatch'; summary = '[1] Barracuda XDR - Microsoft Office 365 Impossible Travel'; type = 'Incident' }) | Should -Be ''
        Test-TriageWatcherTicket -Row ([pscustomobject]@{ status = 'New - Save 1st to send user Ticket Information'; summary = 'Suspicious inbox rule on mailbox'; type = 'Incident' }) | Should -Be ''
        Test-TriageWatcherTicket -Row ([pscustomobject]@{ status = 'Dispatch'; summary = 'Release email from spam quarantine'; type = 'Request' }) | Should -Be ''
        Test-TriageWatcherTicket -Row ([pscustomobject]@{ status = 'In Progress'; summary = 'Microsoft 365 brute force'; type = 'Incident' }) | Should -Be 'not New or Dispatch'
        Test-TriageWatcherTicket -Row ([pscustomobject]@{ status = 'Scheduled - Appointment'; summary = 'Microsoft 365 brute force'; type = 'Incident' }) | Should -Be 'not New or Dispatch'
        Test-TriageWatcherTicket -Row ([pscustomobject]@{ status = 'Scheduled - Internal'; summary = 'Microsoft 365 brute force'; type = 'Incident' }) | Should -Be 'not New or Dispatch'
        Test-TriageWatcherTicket -Row ([pscustomobject]@{ status = 'New'; summary = 'Microsoft 365 brute force'; type = 'Incident' }) | Should -Be 'not New or Dispatch'
        Test-TriageWatcherTicket -Row ([pscustomobject]@{ status = 'New - Save 1st'; summary = 'Suspicious inbox rule on mailbox'; type = 'Incident' }) | Should -Be 'not New or Dispatch'
        Test-TriageWatcherTicket -Row ([pscustomobject]@{ status = 'Renewed'; summary = 'Microsoft 365 brute force'; type = 'Incident' }) | Should -Be 'not New or Dispatch'
        Test-TriageWatcherTicket -Row ([pscustomobject]@{ status = 'Quick Fix'; summary = 'Microsoft 365 brute force'; type = 'Incident' }) | Should -Be 'not New or Dispatch'
        Test-TriageWatcherTicket -Row ([pscustomobject]@{ status = 'Dispatch'; summary = 'SentinelOne threat on LAPTOP-1'; type = 'Incident' }) | Should -Be ''
    }

    It 'reads the labeled mailbox and ignores SOC vendor addresses' {
        $text = "Impacted user user@contoso.com`nUser Email: user@contoso.com`nReported by: soc@barracuda.com`nIdentity: user5@example.com"
        @(Get-TriageWatcherMailboxes -Text $text) | Should -Be @('user@contoso.com')
    }

    It 'pulls only when Keeper selects one TOTP account and leaves choose for a person' {
        $folder = Join-Path $TestDrive 'watch1'
        New-Item -ItemType Directory -Path $folder | Out-Null
        '{}' | Set-Content -LiteralPath (Join-Path $folder '104.json')
        $queue = @(
            [pscustomobject]@{ id = '101'; status = 'Dispatch'; summary = 'Microsoft Office 365 Impossible Travel'; company = 'Contoso'; type = 'Incident' }
            [pscustomobject]@{ id = '102'; status = 'Dispatch'; summary = 'Microsoft Office 365 Anomalous Login'; company = 'Fabrikam'; type = 'Incident' }
            [pscustomobject]@{ id = '103'; status = 'Dispatch'; summary = 'Spam filter release request'; company = 'Contoso'; type = 'Request' }
            [pscustomobject]@{ id = '104'; status = 'Dispatch'; summary = 'Office 365 brute force'; company = 'Contoso'; type = 'Incident' }
        )
        $tickets = @{
            '101' = [pscustomobject]@{ TicketContent = 'Impacted user user@contoso.com'; CompanyName = 'Contoso' }
            '102' = [pscustomobject]@{ TicketContent = 'Impacted user user@fabrikam.com'; CompanyName = 'Fabrikam' }
        }
        $made = New-WatcherSteps -Queue $queue -Tickets $tickets -Keeper @{ 'Contoso' = $script:selected; 'Fabrikam' = $script:choose }
        $cycle = Invoke-TriageWatcherCycle -Folder $folder -Steps $made.Steps -MaxTickets 5
        $cycle.Results.Count | Should -Be 3
        $made.Calls.Pull.Count | Should -Be 1
        $made.Calls.Pull[0].mailbox | Should -Be 'user@contoso.com'
        $made.Calls.Pull[0].ticket | Should -Be '101'
        $made.Calls.Review | Should -Be 2
        $pulled = Get-Content -LiteralPath (Join-Path $folder '101.json') -Raw | ConvertFrom-Json
        $pulled.outcome | Should -Be 'pulled'
        $pulled.pull.mcpCase | Should -Be 'Contoso_Ticket_101'
        $pulled.review.verdict | Should -Be 'Next steps'
        (Get-Content -LiteralPath (Join-Path $folder '101.json') -Raw) | Should -Not -Match 'uid-secret|admin@contoso.com'
        (Get-Content -LiteralPath (Join-Path $folder '102.json') -Raw | ConvertFrom-Json).outcome | Should -Be 'needs-person'
        $spam = Get-Content -LiteralPath (Join-Path $folder '103.json') -Raw | ConvertFrom-Json
        $spam.outcome | Should -Be 'general'
        $spam.review.text | Should -Match '(?m)^Triage analysis\s*$'
        $spam.review.text | Should -Match '(?m)^Next steps\s*$'
        $spam.pull | Should -BeNullOrEmpty
    }

    It 'records tickets the log MCP already has without signing in' {
        $folder = Join-Path $TestDrive 'watch2'
        New-Item -ItemType Directory -Path $folder | Out-Null
        $queue = @([pscustomobject]@{ id = '201'; status = 'Dispatch'; summary = 'Office 365 Impossible Travel'; company = 'Contoso'; type = 'Incident' })
        $made = New-WatcherSteps -Queue $queue -Tickets @{} -Keeper @{}
        $made.Steps.AlreadyPulled = { param($id) $id -eq '201' }
        [void](Invoke-TriageWatcherCycle -Folder $folder -Steps $made.Steps)
        $made.Calls.Keeper | Should -Be 0
        (Get-Content -LiteralPath (Join-Path $folder '201.json') -Raw | ConvertFrom-Json).outcome | Should -Be 'already-pulled'
    }

    It 'leaves lists the planned pull did not download out of the review facts' {
        $pulled = [pscustomobject]@{
            McpCase = 'Contoso_Ticket_401'; mcpSources = @('SignInLogs'); collectedLogs = @('signins', 'apps')
            Apps = @(); Alerts = @(); Dlp = @(); Files = @(); Sharing = @(); Blasts = @(); PullNotes = @('Sign-ins pulled.')
        }
        $facts = New-TriageWatcherReviewFacts -Mailbox 'user@contoso.com' -TicketId '401' -TicketText 'Impacted user user@contoso.com' -Company 'Contoso' -Days 1 -Note '' -Pulled $pulled
        foreach ($key in 'rules', 'forwards', 'delegates', 'authMethods', 'devices', 'intune', 'oauth', 'roles', 'transport', 'connectors', 'alerts', 'dlp', 'files', 'sharing', 'blasts', 'mfaPosture', 'securityGroups', 'conditionalAccessPolicies', 'directoryAudits') {
            $facts.Contains($key) | Should -BeFalse -Because "$key was not downloaded"
        }
        $facts.Contains('apps') | Should -BeTrue
        @($facts.apps).Count | Should -Be 0
    }

    It 'sends collected security posture, conditional access, and directory audit into the review facts' {
        $pulled = [pscustomobject]@{
            collectedLogs = @('signins')
            MfaPosture = [pscustomobject]@{ perUser = 'True'; securityDefaults = 'False'; caRequiresMfa = 'True'; covered = 'True' }
            SecurityGroups = @()
            ConditionalAccessPolicies = @([pscustomobject]@{ displayName = 'Require MFA'; state = 'enabled' })
            DirectoryAuditsError = 'Failed to collect audit logs: access denied'
            PullNotes = @('Graph signed in with the Keeper account after Exchange Online.')
        }
        $facts = New-TriageWatcherReviewFacts -Mailbox 'user@contoso.com' -TicketId '401' -TicketText 'Impacted user user@contoso.com' -Company 'Contoso' -Days 1 -Note '' -Pulled $pulled
        $facts.mfaPosture.covered | Should -Be 'True'
        @($facts.securityGroups).Count | Should -Be 0
        $facts.conditionalAccessPolicies[0].displayName | Should -Be 'Require MFA'
        $facts.Contains('directoryAudits') | Should -BeFalse
        $facts.directoryAuditsError | Should -Be 'Failed to collect audit logs: access denied'
    }

    It 'records tenant changes and sign-in sources, and sends pulled inbox rules and forwarding as collected lists' {
        $folder = Join-Path $TestDrive 'watch5'
        New-Item -ItemType Directory -Path $folder | Out-Null
        $queue = @([pscustomobject]@{ id = '501'; status = 'Dispatch'; summary = 'Office 365 Impossible Travel'; company = 'Contoso'; type = 'Incident' })
        $tickets = @{ '501' = [pscustomobject]@{ TicketContent = 'Impacted user user@contoso.com'; CompanyName = 'Contoso' } }
        $made = New-WatcherSteps -Queue $queue -Tickets $tickets -Keeper @{ 'Contoso' = $script:selected }
        $script:reviewFacts = $null
        $made.Steps.Pull = {
            param($req)
            [pscustomobject]@{
                McpCase = 'Contoso_Ticket_501'; mcpSources = @('SignInLogs'); collectedLogs = @('ualsignins', 'rules', 'forwarding')
                planStatus = @([pscustomobject]@{ key = 'IncludeSignInLogs'; status = 'collected'; reason = '' }, [pscustomobject]@{ key = 'IncludeAuditLogs'; status = 'skipped'; reason = 'The audit command cannot select this log.' })
                graphSignIn = [pscustomobject]@{ attempted = $true; ok = $false; error = 'Graph sign-in timed out.' }
                InboxRules = @(); Forwards = @([pscustomobject]@{ Address = 'x@evil.test'; Field = 'Smtp' })
                signInSources = @('unified audit log'); signInNote = 'Sign-in source: the unified audit log (3 events).'; ualSignInCount = 3; graphSignInCount = 0
                exchangeSignIn = [pscustomobject]@{ ok = $true; error = '' }
                AuditState = [pscustomobject]@{ Enabled = $true; Reason = 'Turned on unified audit logging for this tenant at 2026-11-29 4:00 PM.' }
                tenantChanges = @([pscustomobject]@{ time = '2026-11-29T16:00:00-06:00'; command = 'Set-AdminAuditLogConfig -UnifiedAuditLogIngestionEnabled $true' })
                PullNotes = @('Exchange Online signed in with the Keeper account before Graph.')
            }
        }
        $made.Steps.Review = { param($facts) $script:reviewFacts = $facts; [pscustomobject]@{ verdict = 'ask the client'; text = 'VERDICT: ask the client' } }
        [void](Invoke-TriageWatcherCycle -Folder $folder -Steps $made.Steps)
        $saved = Get-Content -LiteralPath (Join-Path $folder '501.json') -Raw | ConvertFrom-Json
        @($saved.tenantChanges).command | Should -Be @('Set-AdminAuditLogConfig -UnifiedAuditLogIngestionEnabled $true')
        $saved.pull.signInSources | Should -Be @('unified audit log')
        $saved.pull.collectedLogs | Should -Be @('ualsignins', 'rules', 'forwarding')
        @($saved.pull.planStatus | ForEach-Object { '{0}={1}' -f $_.key, $_.status }) | Should -Be @('IncludeSignInLogs=collected', 'IncludeAuditLogs=skipped')
        $saved.pull.exchangeSignIn.ok | Should -BeTrue
        $saved.pull.graphSignIn.error | Should -Be 'Graph sign-in timed out.'
        $saved.pull.auditState.Reason | Should -Match '^Turned on unified audit logging'
        $script:reviewFacts.Contains('rules') | Should -BeTrue
        @($script:reviewFacts.rules).Count | Should -Be 0
        @($script:reviewFacts.forwards).Count | Should -Be 1
        $script:reviewFacts.forwards[0].Address | Should -Be 'x@evil.test'
        $script:reviewFacts.Contains('delegates') | Should -BeFalse
    }

    It 'waits while another planned pull runs and stops before a sign-in' {
        $folder = Join-Path $TestDrive 'watch3'
        New-Item -ItemType Directory -Path $folder | Out-Null
        $queue = @([pscustomobject]@{ id = '301'; status = 'Dispatch'; summary = 'Office 365 Impossible Travel'; company = 'Contoso'; type = 'Incident' })
        $tickets = @{ '301' = [pscustomobject]@{ TicketContent = 'Impacted user user@contoso.com'; CompanyName = 'Contoso' } }
        $busy = New-WatcherSteps -Queue $queue -Tickets $tickets -Keeper @{ 'Contoso' = $script:selected } -Allow { $false }
        (Invoke-TriageWatcherCycle -Folder $folder -Steps $busy.Steps).Waiting | Should -BeTrue
        $busy.Calls.Keeper | Should -Be 0
        $stop = New-WatcherSteps -Queue $queue -Tickets $tickets -Keeper @{ 'Contoso' = $script:selected }
        $script:stopNow = $false
        $stop.Steps.Plan = { param($text) $script:stopNow = $true; [pscustomobject]@{ days = 1; logs = @('IncludeSignInLogs'); note = '' } }
        [void](Invoke-TriageWatcherCycle -Folder $folder -Steps $stop.Steps -ShouldStop { $script:stopNow })
        $stop.Calls.Pull.Count | Should -Be 0
        Test-Path (Join-Path $folder '301.json') | Should -BeFalse
    }

    It 'classifies SIEM O365 integration health and not an impossible-travel or sign-in block summary' {
        $health = 'SIEM: O365: No successful authentication in 24 hours has been triggered for Peckerman, Klein & Va'
        Test-TriageWatcherIntegrationHealth -Text $health | Should -BeTrue
        Test-TriageWatcherIntegrationHealth -Text 'SIEM: O365 connector stopped sending logs' | Should -BeTrue
        Test-TriageWatcherIntegrationHealth -Text 'SIEM: Office 365 logging silent after the SOC migration' | Should -BeTrue
        Test-TriageWatcherIntegrationHealth -Text 'SIEM: O365 no events received from the tenant' | Should -BeTrue
        Test-TriageWatcherIntegrationHealth -Text 'SIEM: Microsoft Office 365 Impossible Travel' | Should -BeFalse
        Test-TriageWatcherIntegrationHealth -Text 'Barracuda XDR - Microsoft Office 365 Conditional Access Policy Block from New Geolocation' | Should -BeFalse
    }

    It 'queues an integration-health ticket for a person and scans the next impossible-travel ticket' {
        $folder = Join-Path $TestDrive 'watch-integration'
        New-Item -ItemType Directory -Path $folder | Out-Null
        $queue = @(
            [pscustomobject]@{ id = '1000106'; status = 'Dispatch'; summary = 'SIEM: O365: No successful authentication in 24 hours has been triggered for Peckerman, Klein & Va'; company = 'Contoso Client 3'; type = 'Incident'; owner = '' }
            [pscustomobject]@{ id = '1000108'; status = 'Dispatch'; summary = 'Barracuda XDR - Microsoft Office 365 Impossible Travel'; company = 'Proseware'; type = 'Incident'; owner = '' }
        )
        $tickets = @{ '1000108' = [pscustomobject]@{ TicketContent = 'Impacted user user@proseware.test'; CompanyName = 'Proseware' } }
        $made = New-WatcherSteps -Queue $queue -Tickets $tickets -Keeper @{ 'Proseware' = $script:selected }
        $reads = New-Object System.Collections.Generic.List[string]
        $made.Steps.Ticket = { param($id) [void]$reads.Add([string]$id); $tickets[$id] }.GetNewClosure()
        [void](Invoke-TriageWatcherCycle -Folder $folder -Steps $made.Steps -MaxTickets 2)
        $made.Calls.Pull.Count | Should -Be 1
        $made.Calls.Pull[0].ticket | Should -Be '1000108'
        $made.Calls.Keeper | Should -Be 1
        $made.Calls.Review | Should -Be 1
        @($reads) | Should -Contain '1000108'
        $queued = Get-Content -LiteralPath (Join-Path $folder '1000106.json') -Raw | ConvertFrom-Json
        $queued.outcome | Should -Be 'needs-person'
        $queued.reason | Should -Match 'integration check'
        $queued.reason | Should -Match 'expired secret'
        $queued.company | Should -Be 'Contoso Client 3'
        $queued.ticketId | Should -Be '1000106'
        $queued.keeper | Should -BeNullOrEmpty
        $queued.pull | Should -BeNullOrEmpty
        $queued.review.text | Should -Match '(?m)^Triage analysis\s*$'
        $queued.review.text | Should -Match '(?m)^Next steps\s*$'
        $queued.review.text | Should -Match 'expired secret'
    }

    It 'corrects an integration alert that was queued as a missing mailbox and still takes the next ticket' {
        $folder = Join-Path $TestDrive 'watch-repair'
        New-Item -ItemType Directory -Path $folder | Out-Null
        $checked = '2026-11-30T00:40:29.7517260+00:00'
        [pscustomobject]@{
            ticketId  = '1000106'
            outcome   = 'needs-person'
            reason    = 'The alert names 0 mailboxes, so a person picks the mailbox.'
            summary   = 'SIEM: O365: No successful authentication in 24 hours has been triggered for Peckerman, Klein & Va'
            company   = 'Contoso Client 3'
            checkedAt = $checked
        } | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $folder '1000106.json') -Encoding utf8
        $queue = @(
            [pscustomobject]@{ id = '1000106'; status = 'Dispatch'; summary = 'SIEM: O365: No successful authentication in 24 hours has been triggered for Peckerman, Klein & Va'; company = 'Contoso Client 3'; type = 'Incident'; owner = '' }
            [pscustomobject]@{ id = '1000110'; status = 'Dispatch'; summary = 'Office 365 Impossible Travel'; company = 'Contoso'; type = 'Incident'; owner = '' }
        )
        $tickets = @{ '1000110' = [pscustomobject]@{ TicketContent = 'Impacted user user@contoso.com'; CompanyName = 'Contoso' } }
        $made = New-WatcherSteps -Queue $queue -Tickets $tickets -Keeper @{ 'Contoso' = $script:selected }
        [void](Invoke-TriageWatcherCycle -Folder $folder -Steps $made.Steps -MaxTickets 2)
        $made.Calls.Pull.Count | Should -Be 1
        $made.Calls.Pull[0].ticket | Should -Be '1000110'
        $raw = Get-Content -LiteralPath (Join-Path $folder '1000106.json') -Raw
        $raw | Should -Match 'integration check'
        $raw | Should -Match ([regex]::Escape($checked))
        $raw | Should -Not -Match 'names 0 mailboxes'
    }

    It 'skips ticket 1000109 when a watcher result exists and selects the next New or Dispatch ticket' {
        $folder = Join-Path $TestDrive 'watch-next'
        New-Item -ItemType Directory -Path $folder | Out-Null
        [pscustomobject]@{ ticketId = '1000109'; outcome = 'pulled'; reason = ''; summary = 'Conditional Access Policy Block'; company = 'Contoso Building Services, Inc.' } | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $folder '1000109.json') -Encoding utf8
        $queue = @(
            [pscustomobject]@{ id = '1000109'; status = 'Dispatch'; summary = 'Microsoft Office 365 Conditional Access Policy Block from New Geolocation'; company = 'Contoso Building Services, Inc.'; type = 'Incident'; owner = '' }
            [pscustomobject]@{ id = '1000111'; status = 'New - Save 1st to send user Ticket Information'; summary = 'Microsoft Office 365 Impossible Travel'; company = 'Contoso'; type = 'Incident'; owner = '' }
        )
        $tickets = @{ '1000111' = [pscustomobject]@{ TicketContent = 'Impacted user user@contoso.com'; CompanyName = 'Contoso' } }
        $made = New-WatcherSteps -Queue $queue -Tickets $tickets -Keeper @{ 'Contoso' = $script:selected }
        [void](Invoke-TriageWatcherCycle -Folder $folder -Steps $made.Steps -MaxTickets 2)
        $made.Calls.Pull.Count | Should -Be 1
        $made.Calls.Pull[0].ticket | Should -Be '1000111'
        $made.Calls.Keeper | Should -Be 1
    }

    It 'skips a ticket with a review-queue record in any state' {
        $folder = Join-Path $TestDrive 'watch-queue'
        New-Item -ItemType Directory -Path (Join-Path $folder 'ReviewQueue') | Out-Null
        '{"state":"dismissed"}' | Set-Content -LiteralPath (Join-Path $folder 'ReviewQueue\404.json') -Encoding utf8
        $queue = @(
            [pscustomobject]@{ id = '404'; status = 'Dispatch'; summary = 'Office 365 Impossible Travel'; company = 'Contoso'; type = 'Incident'; owner = '' }
            [pscustomobject]@{ id = '405'; status = 'Dispatch'; summary = 'Office 365 Impossible Travel'; company = 'Contoso'; type = 'Incident'; owner = '' }
        )
        $tickets = @{ '405' = [pscustomobject]@{ TicketContent = 'Impacted user user@contoso.com'; CompanyName = 'Contoso' } }
        $made = New-WatcherSteps -Queue $queue -Tickets $tickets -Keeper @{ 'Contoso' = $script:selected }
        [void](Invoke-TriageWatcherCycle -Folder $folder -Steps $made.Steps)
        $made.Calls.Pull.Count | Should -Be 1
        $made.Calls.Pull[0].ticket | Should -Be '405'
        Test-Path (Join-Path $folder '404.json') | Should -BeFalse
    }

    It 'skips a Dispatch Microsoft 365 ticket with an owner and scans the same ticket with no owner' {
        Test-TriageWatcherHasOwner -Row ([pscustomobject]@{ owner = '' }) | Should -BeFalse
        Test-TriageWatcherHasOwner -Row ([pscustomobject]@{ owner = 'No owner' }) | Should -BeFalse
        Test-TriageWatcherHasOwner -Row ([pscustomobject]@{ owner = [pscustomobject]@{ id = 0; identifier = ''; name = '' } }) | Should -BeFalse
        Test-TriageWatcherHasOwner -Row ([pscustomobject]@{ owner = 'jsmith' }) | Should -BeTrue
        Test-TriageWatcherHasOwner -Row ([pscustomobject]@{ owner = [pscustomobject]@{ id = 15; identifier = ''; name = '' } }) | Should -BeTrue
        Test-TriageWatcherHasOwner -Row ([pscustomobject]@{ owner = [pscustomobject]@{ id = 0; identifier = 'jsmith'; name = '' } }) | Should -BeTrue
        Test-TriageWatcherHasOwner -Row ([pscustomobject]@{ owner = [pscustomobject]@{ id = 0; identifier = ''; name = 'Jane Doe' } }) | Should -BeTrue
        $folder = Join-Path $TestDrive 'watch-owner'
        New-Item -ItemType Directory -Path $folder | Out-Null
        $owned = [pscustomobject]@{ id = '701'; status = 'Dispatch'; summary = 'Microsoft Office 365 Impossible Travel'; company = 'Contoso'; type = 'Incident'; owner = 'jsmith' }
        $open = [pscustomobject]@{ id = '702'; status = 'Dispatch'; summary = 'Microsoft Office 365 Impossible Travel'; company = 'Contoso'; type = 'Incident'; owner = '' }
        $tickets = @{
            '701' = [pscustomobject]@{ TicketContent = 'Impacted user user@contoso.com'; CompanyName = 'Contoso' }
            '702' = [pscustomobject]@{ TicketContent = 'Impacted user user@contoso.com'; CompanyName = 'Contoso' }
        }
        $made = New-WatcherSteps -Queue @($owned, $open) -Tickets $tickets -Keeper @{ 'Contoso' = $script:selected }
        [void](Invoke-TriageWatcherCycle -Folder $folder -Steps $made.Steps -MaxTickets 2)
        $made.Calls.Pull.Count | Should -Be 1
        $made.Calls.Pull[0].ticket | Should -Be '702'
        Test-Path (Join-Path $folder '701.json') | Should -BeFalse
        (Get-Content -LiteralPath (Join-Path $folder '702.json') -Raw | ConvertFrom-Json).outcome | Should -Be 'pulled'
    }

    It 'does not queue an owned integration alert' {
        $folder = Join-Path $TestDrive 'watch-owned-siem'
        New-Item -ItemType Directory -Path $folder | Out-Null
        $queue = @([pscustomobject]@{ id = '1000107'; status = 'Dispatch'; summary = 'SIEM: O365: No successful authentication in 24 hours has been triggered for Contoso'; company = 'Contoso'; type = 'Incident'; owner = 'jsmith' })
        $made = New-WatcherSteps -Queue $queue -Tickets @{} -Keeper @{}
        [void](Invoke-TriageWatcherCycle -Folder $folder -Steps $made.Steps)
        $made.Calls.Pull.Count | Should -Be 0
        $made.Calls.Keeper | Should -Be 0
        Test-Path (Join-Path $folder '1000107.json') | Should -BeFalse
    }

    It 'gives a malware ticket with no mailbox a general investigation and scans one that names a mailbox' {
        $folder = Join-Path $TestDrive 'watch-malware'
        New-Item -ItemType Directory -Path $folder | Out-Null
        $queue = @(
            [pscustomobject]@{ id = '801'; status = 'Dispatch'; summary = 'SentinelOne threat on LAPTOP-1'; company = 'Contoso'; type = 'Incident'; owner = '' }
            [pscustomobject]@{ id = '802'; status = 'Dispatch'; summary = 'SentinelOne ransomware alert'; company = 'Contoso'; type = 'Incident'; owner = '' }
        )
        $tickets = @{
            '801' = [pscustomobject]@{ TicketContent = 'Threat on LAPTOP-1. No user mailbox listed.'; CompanyName = 'Contoso' }
            '802' = [pscustomobject]@{ TicketContent = 'Impacted user user@contoso.com'; CompanyName = 'Contoso' }
        }
        $made = New-WatcherSteps -Queue $queue -Tickets $tickets -Keeper @{ 'Contoso' = $script:selected }
        [void](Invoke-TriageWatcherCycle -Folder $folder -Steps $made.Steps -MaxTickets 1)
        $made.Calls.Pull.Count | Should -Be 1
        $made.Calls.Pull[0].ticket | Should -Be '802'
        $endpoint = Get-Content -LiteralPath (Join-Path $folder '801.json') -Raw | ConvertFrom-Json
        $endpoint.outcome | Should -Be 'general'
        $endpoint.review.text | Should -Match '(?m)^Triage analysis\s*$'
        $endpoint.review.text | Should -Match '(?m)^Next steps\s*$'
        $endpoint.pull | Should -BeNullOrEmpty
        (Get-Content -LiteralPath (Join-Path $folder '802.json') -Raw | ConvertFrom-Json).outcome | Should -Be 'pulled'
    }

    It 'writes a general investigation as triage analysis then next steps and does not sign in' {
        $folder = Join-Path $TestDrive 'watch-general'
        New-Item -ItemType Directory -Path $folder | Out-Null
        $analysis = "Triage analysis`r`nThe ticket is a vulnerability notice. The text supports a missing patch. It does not support a mailbox compromise.`r`n`r`nNext steps`r`nPatch the listed product and confirm the scanner is current."
        $queue = @(
            [pscustomobject]@{ id = '601'; status = 'Dispatch'; summary = 'Backup job failed overnight'; company = 'Contoso'; type = 'Request'; owner = '' }
            [pscustomobject]@{ id = '602'; status = 'Dispatch'; summary = 'Release email from spam quarantine'; company = 'Contoso'; type = 'Request'; owner = '' }
            [pscustomobject]@{ id = '603'; status = 'Dispatch'; summary = 'SentinelOne threat on LAPTOP-1'; company = 'Contoso'; type = 'Incident'; owner = '' }
            [pscustomobject]@{ id = '604'; status = 'Dispatch'; summary = 'Microsoft 365 anomalous login'; company = 'Contoso'; type = 'Incident'; owner = '' }
            [pscustomobject]@{ id = '605'; status = 'Dispatch'; summary = 'Microsoft 365 anomalous login'; company = 'Contoso'; type = 'Incident'; owner = 'jsmith' }
        )
        $tickets = @{
            '601' = [pscustomobject]@{ TicketContent = 'Scanner found missing updates on SERVER1.'; CompanyName = 'Contoso' }
            '602' = [pscustomobject]@{ TicketContent = 'Please release this message from quarantine.'; CompanyName = 'Contoso' }
            '603' = [pscustomobject]@{ TicketContent = 'Threat on LAPTOP-1. No user mailbox listed.'; CompanyName = 'Contoso' }
            '604' = [pscustomobject]@{ TicketContent = 'Impacted user user@contoso.com'; CompanyName = 'Contoso' }
            '605' = [pscustomobject]@{ TicketContent = 'Impacted user user@contoso.com'; CompanyName = 'Contoso' }
        }
        $made = New-WatcherSteps -Queue $queue -Tickets $tickets -Keeper @{ 'Contoso' = $script:selected }
        $made.Steps.Review = {
            param($facts)
            $made.Calls.Review++
            if ($facts.generalInvestigation) {
                return [pscustomobject]@{ verdict = 'ask the client'; repullDays = 0; repullLogs = @(); text = $analysis }
            }
            return [pscustomobject]@{ verdict = 'ask the client'; repullDays = 0; repullLogs = @(); text = 'VERDICT: ask the client' }
        }.GetNewClosure()
        [void](Invoke-TriageWatcherCycle -Folder $folder -Steps $made.Steps)
        $made.Calls.Pull.Count | Should -Be 1
        $made.Calls.Pull[0].ticket | Should -Be '604'
        $made.Calls.Keeper | Should -Be 1
        Test-Path (Join-Path $folder '605.json') | Should -BeFalse
        foreach ($id in @('601', '602', '603')) {
            $saved = Get-Content -LiteralPath (Join-Path $folder "$id.json") -Raw | ConvertFrom-Json
            $saved.outcome | Should -Be 'general'
            $saved.pull | Should -BeNullOrEmpty
            $saved.keeper | Should -BeNullOrEmpty
            $saved.review.text | Should -Match '(?m)^Triage analysis\s*$'
            $saved.review.text | Should -Match '(?m)^Next steps\s*$'
            $saved.review.text | Should -Match 'missing patch|release this message|LAPTOP-1|Patch the listed product'
            $saved.review.text | Should -Not -Match 'no M365 account to scan'
        }
        (Get-Content -LiteralPath (Join-Path $folder '604.json') -Raw | ConvertFrom-Json).outcome | Should -Be 'pulled'
    }

    It 'keeps pulling eligible tickets after the old two-ticket cap' {
        $folder = Join-Path $TestDrive 'watch-drain'
        New-Item -ItemType Directory -Path $folder | Out-Null
        $queue = @(
            [pscustomobject]@{ id = '901'; status = 'Dispatch'; summary = 'Office 365 Impossible Travel'; company = 'Contoso'; type = 'Incident'; owner = '' }
            [pscustomobject]@{ id = '902'; status = 'Dispatch'; summary = 'Office 365 Anomalous Login'; company = 'Contoso'; type = 'Incident'; owner = '' }
            [pscustomobject]@{ id = '903'; status = 'New - Save 1st to send user Ticket Information'; summary = 'Suspicious inbox rule on mailbox'; company = 'Contoso'; type = 'Incident'; owner = '' }
        )
        $tickets = @{
            '901' = [pscustomobject]@{ TicketContent = 'Impacted user a@contoso.com'; CompanyName = 'Contoso' }
            '902' = [pscustomobject]@{ TicketContent = 'Impacted user b@contoso.com'; CompanyName = 'Contoso' }
            '903' = [pscustomobject]@{ TicketContent = 'Impacted user c@contoso.com'; CompanyName = 'Contoso' }
        }
        $made = New-WatcherSteps -Queue $queue -Tickets $tickets -Keeper @{ 'Contoso' = $script:selected }
        $cycle = Invoke-TriageWatcherCycle -Folder $folder -Steps $made.Steps -MaxTickets 2
        $made.Calls.Pull.Count | Should -Be 3
        @($made.Calls.Pull | ForEach-Object { $_.ticket }) | Should -Be @('901', '902', '903')
        $cycle.Results.Count | Should -Be 3
    }

    It 'pulls logs for a suspected phishing mailbox and writes a general investigation when no mailbox is named' {
        Test-TriageWatcherM365Threat -Text 'Dispatch suspected phishing email' | Should -BeTrue
        Test-TriageWatcherM365Threat -Text 'spearphishing spoof of the payroll mailbox' | Should -BeTrue
        Test-TriageWatcherM365Threat -Text 'user reported a suspicious message' | Should -BeTrue
        Test-TriageWatcherM365Threat -Text 'Release email from spam quarantine' | Should -BeFalse
        $folder = Join-Path $TestDrive 'watch-phish'
        New-Item -ItemType Directory -Path $folder | Out-Null
        $queue = @(
            [pscustomobject]@{ id = '701'; status = 'Dispatch'; summary = 'suspected phishing email'; company = 'Contoso'; type = 'Incident'; owner = '' }
            [pscustomobject]@{ id = '702'; status = 'Dispatch'; summary = 'suspected phishing email'; company = 'Contoso'; type = 'Incident'; owner = '' }
        )
        $tickets = @{
            '701' = [pscustomobject]@{ TicketContent = 'Impacted user user@contoso.com reported a suspected phishing email.'; CompanyName = 'Contoso' }
            '702' = [pscustomobject]@{ TicketContent = 'A user reported a suspected phishing email. No mailbox is named.'; CompanyName = 'Contoso' }
        }
        $made = New-WatcherSteps -Queue $queue -Tickets $tickets -Keeper @{ 'Contoso' = $script:selected }
        $general = New-Object System.Collections.Generic.List[string]
        $made.Steps.Plan = {
            param($text)
            [pscustomobject]@{ days = 3; logs = @('IncludeMessageTrace', 'IncludeInboxRules', 'IncludeMailboxForwarding'); note = 'Mail report.' }
        }
        $made.Steps.Review = {
            param($facts)
            $made.Calls.Review++
            if ($facts.generalInvestigation) {
                [void]$general.Add([string]$facts.ticketNumber)
                return [pscustomobject]@{ verdict = 'ask the client'; repullDays = 0; repullLogs = @(); text = "Triage analysis`r`nThe ticket is a phishing report. The text supports a suspicious message. It does not name a mailbox.`r`n`r`nNext steps`r`nAsk which mailbox received the message, then investigate that account." }
            }
            return [pscustomobject]@{ verdict = 'ask the client'; repullDays = 0; repullLogs = @(); text = 'VERDICT: ask the client' }
        }.GetNewClosure()
        [void](Invoke-TriageWatcherCycle -Folder $folder -Steps $made.Steps)
        $made.Calls.Pull.Count | Should -Be 1
        $made.Calls.Pull[0].ticket | Should -Be '701'
        $made.Calls.Pull[0].mailbox | Should -Be 'user@contoso.com'
        @($made.Calls.Pull[0].logs) | Should -Be @('IncludeMessageTrace', 'IncludeInboxRules', 'IncludeMailboxForwarding')
        $made.Calls.Keeper | Should -Be 1
        @($general) | Should -Be @('702')
        (Get-Content -LiteralPath (Join-Path $folder '701.json') -Raw | ConvertFrom-Json).outcome | Should -Be 'pulled'
        $plain = Get-Content -LiteralPath (Join-Path $folder '702.json') -Raw | ConvertFrom-Json
        $plain.outcome | Should -Be 'general'
        $plain.pull | Should -BeNullOrEmpty
        $plain.keeper | Should -BeNullOrEmpty
        $plain.review.text | Should -Match '(?m)^Triage analysis\s*$'
        $plain.review.text | Should -Match '(?m)^Next steps\s*$'
        $plain.review.text | Should -Not -Match 'no M365 account to scan'
    }

    It 'does not sign in to Exchange or Graph for a non-M365 ticket, and skips sign-in when the plan has no Microsoft 365 log' {
        $folder = Join-Path $TestDrive 'watch-nosignin'
        New-Item -ItemType Directory -Path $folder | Out-Null
        $queue = @(
            [pscustomobject]@{ id = '8011'; status = 'Dispatch'; summary = 'Backup job failed overnight'; company = 'Contoso'; type = 'Request'; owner = '' }
            [pscustomobject]@{ id = '8012'; status = 'Dispatch'; summary = 'suspected phishing email'; company = 'Contoso'; type = 'Incident'; owner = '' }
        )
        $tickets = @{
            '8011' = [pscustomobject]@{ TicketContent = 'Scanner found missing updates on SERVER1.'; CompanyName = 'Contoso' }
            '8012' = [pscustomobject]@{ TicketContent = 'Impacted user user@contoso.com reported a suspected phishing email.'; CompanyName = 'Contoso' }
        }
        $made = New-WatcherSteps -Queue $queue -Tickets $tickets -Keeper @{ 'Contoso' = $script:selected }
        $made.Steps.Plan = {
            param($text)
            if ($text -match 'phish') { return [pscustomobject]@{ days = 2; logs = @('IncludeTeamsActivity'); note = 'Not an Exchange or Graph log.' } }
            return [pscustomobject]@{ days = 1; logs = @('IncludeSignInLogs'); note = 'Sign-ins.' }
        }
        $notes = New-Object System.Collections.Generic.List[string]
        [void](Invoke-TriageWatcherCycle -Folder $folder -Steps $made.Steps -OnStatus { param($text) [void]$notes.Add([string]$text) })
        $made.Calls.Pull.Count | Should -Be 0
        $made.Calls.Keeper | Should -Be 0
        ($notes -join "`n") | Should -Not -Match 'Signing in|Exchange Online|Graph'
        foreach ($id in @('8011', '8012')) {
            $saved = Get-Content -LiteralPath (Join-Path $folder "$id.json") -Raw | ConvertFrom-Json
            $saved.outcome | Should -Be 'general'
            $saved.pull | Should -BeNullOrEmpty
            $saved.keeper | Should -BeNullOrEmpty
            $saved.review.text | Should -Match '(?m)^Triage analysis\s*$'
            $saved.review.text | Should -Match '(?m)^Next steps\s*$'
        }
    }

    It 'ends a finished review with one conclusion label and does not sign in for a non-M365 ticket' {
        $labels = @('False positive', 'True positive', 'Authorized activity', 'Next steps')
        $folder = Join-Path $TestDrive 'watch-conclusion'
        New-Item -ItemType Directory -Path $folder | Out-Null
        $queue = @(
            [pscustomobject]@{ id = '910'; status = 'Dispatch'; summary = 'Backup job failed overnight'; company = 'Contoso'; type = 'Request'; owner = '' }
            [pscustomobject]@{ id = '911'; status = 'Dispatch'; summary = 'suspected phishing email'; company = 'Contoso'; type = 'Incident'; owner = '' }
        )
        $tickets = @{
            '910' = [pscustomobject]@{ TicketContent = 'Scanner found missing updates on SERVER1.'; CompanyName = 'Contoso' }
            '911' = [pscustomobject]@{ TicketContent = 'Impacted user user@contoso.com reported a suspected phishing email.'; CompanyName = 'Contoso' }
        }
        $made = New-WatcherSteps -Queue $queue -Tickets $tickets -Keeper @{ 'Contoso' = $script:selected }
        $made.Steps.Plan = { param($text) [pscustomobject]@{ days = 2; logs = @('IncludeMessageTrace', 'IncludeInboxRules'); note = 'Mail report.' } }
        $made.Steps.Review = {
            param($facts)
            $made.Calls.Review++
            if ($facts.generalInvestigation) {
                return [pscustomobject]@{ verdict = 'false positive'; text = "Triage analysis`r`nThe ticket is a vulnerability notice. The text supports a missing patch. It does not support suspicious mailbox activity.`r`n`r`nFalse positive`r`nThe detection does not describe real suspicious activity." }
            }
            return [pscustomobject]@{ verdict = 'ask the client'; text = 'VERDICT: ask the client' }
        }.GetNewClosure()
        $notes = New-Object System.Collections.Generic.List[string]
        [void](Invoke-TriageWatcherCycle -Folder $folder -Steps $made.Steps -OnStatus { param($text) [void]$notes.Add([string]$text) })
        $vuln = Get-Content -LiteralPath (Join-Path $folder '910.json') -Raw | ConvertFrom-Json
        $vuln.outcome | Should -Be 'general'
        $vuln.pull | Should -BeNullOrEmpty
        $vuln.keeper | Should -BeNullOrEmpty
        $vuln.review.verdict | Should -Be 'False positive'
        $vuln.review.text | Should -Match '(?m)^Triage analysis\s*$'
        @($labels | Where-Object { $vuln.review.text -match ('(?m)^' + [regex]::Escape($_) + '\s*$') }).Count | Should -Be 1
        $made.Calls.Pull.Count | Should -Be 1
        $made.Calls.Pull[0].ticket | Should -Be '911'
        $made.Calls.Keeper | Should -Be 1
        ($notes -join "`n") | Should -Not -Match 'Signing in to Exchange|Signing in to Graph'
        $phish = Get-Content -LiteralPath (Join-Path $folder '911.json') -Raw | ConvertFrom-Json
        $phish.outcome | Should -Be 'pulled'
        $phish.review.verdict | Should -Be 'Next steps'
        $phish.review.text | Should -Match '(?m)^Triage analysis\s*$'
        @($labels | Where-Object { $phish.review.text -match ('(?m)^' + [regex]::Escape($_) + '\s*$') }).Count | Should -Be 1
    }

    It 'pulls Microsoft 365 logs for a Dispatch suspicious-files ticket instead of a text-only review' {
        $folder = Join-Path $TestDrive 'watch-suspicious-files'
        New-Item -ItemType Directory -Path $folder | Out-Null
        $queue = @(
            [pscustomobject]@{ id = '1000103'; status = 'Dispatch'; summary = 'Barracuda XDR - Suspicious Files in Pictures or Videos Folder'; company = 'Contoso'; type = 'Incident'; owner = '' }
            [pscustomobject]@{ id = '1000104'; status = 'Dispatch'; summary = 'Barracuda XDR - Suspicious Files in Pictures or Videos Folder'; company = 'Contoso'; type = 'Incident'; owner = '' }
        )
        $tickets = @{
            '1000103' = [pscustomobject]@{ TicketContent = "User: CONTOSO\user`r`nFile path: C:\Users\user\Pictures\clip.mp4`r`nThe mailbox for this Windows user is user@contoso.test"; CompanyName = 'Contoso' }
            '1000104' = [pscustomobject]@{ TicketContent = 'Suspicious files were reported in the pictures or videos folder. No user and no mailbox are named.'; CompanyName = 'Contoso' }
        }
        $made = New-WatcherSteps -Queue $queue -Tickets $tickets -Keeper @{ 'Contoso' = $script:selected }
        [void](Invoke-TriageWatcherCycle -Folder $folder -Steps $made.Steps)
        $made.Calls.Pull.Count | Should -Be 1
        $made.Calls.Pull[0].ticket | Should -Be '1000103'
        $made.Calls.Pull[0].mailbox | Should -Be 'user@contoso.test'
        $made.Calls.Keeper | Should -Be 1
        $pulled = Get-Content -LiteralPath (Join-Path $folder '1000103.json') -Raw | ConvertFrom-Json
        $pulled.outcome | Should -Be 'pulled'
        $pulled.pull | Should -Not -BeNullOrEmpty
        $plain = Get-Content -LiteralPath (Join-Path $folder '1000104.json') -Raw | ConvertFrom-Json
        $plain.outcome | Should -Be 'general'
        $plain.pull | Should -BeNullOrEmpty
        $plain.keeper | Should -BeNullOrEmpty
        $plain.review.text | Should -Match '(?m)^Triage analysis\s*$'
        $plain.review.text | Should -Match '(?m)^Next steps\s*$'
        $plain.review.text | Should -Match 'No account was named'
        $plain.review.text | Should -Not -Match 'no M365 account to scan'
    }

    It 'links a duplicate ransomware pair and only recommends a different alert for the same company' {
        $folder = Join-Path $TestDrive 'watch-link'
        New-Item -ItemType Directory -Path $folder | Out-Null
        $queue = @(
            [pscustomobject]@{ id = '100'; status = 'Dispatch'; summary = 'SentinelOne ransomware alert on FWKS-BDR01'; company = 'Contoso'; type = 'Incident'; owner = '' }
            [pscustomobject]@{ id = '101'; status = 'Dispatch'; summary = 'SentinelOne ransomware alert on FWKS-BDR01'; company = 'Contoso'; type = 'Incident'; owner = '' }
            [pscustomobject]@{ id = '200'; status = 'Dispatch'; summary = 'Backup job failed overnight'; company = 'Contoso'; type = 'Request'; owner = '' }
            [pscustomobject]@{ id = '201'; status = 'Dispatch'; summary = 'Microsoft 365 brute force'; company = 'Contoso'; type = 'Incident'; owner = '' }
        )
        $tickets = @{
            '100' = [pscustomobject]@{ TicketContent = 'Threat on FWKS-BDR01. No user mailbox listed.'; CompanyName = 'Contoso' }
            '101' = [pscustomobject]@{ TicketContent = 'Threat on FWKS-BDR01. No user mailbox listed.'; CompanyName = 'Contoso' }
            '200' = [pscustomobject]@{ TicketContent = 'Scanner found missing updates on SERVER1.'; CompanyName = 'Contoso' }
            '201' = [pscustomobject]@{ TicketContent = 'Many authentication failures. No mailbox is named.'; CompanyName = 'Contoso' }
        }
        $made = New-WatcherSteps -Queue $queue -Tickets $tickets -Keeper @{ 'Contoso' = $script:selected }
        [void](Invoke-TriageWatcherCycle -Folder $folder -Steps $made.Steps)
        $made.Calls.Pull.Count | Should -Be 0
        $made.Calls.Keeper | Should -Be 0
        $first = Get-Content -LiteralPath (Join-Path $folder '100.json') -Raw | ConvertFrom-Json
        $second = Get-Content -LiteralPath (Join-Path $folder '101.json') -Raw | ConvertFrom-Json
        $first.review.text | Should -Match 'Linked tickets:'
        $first.review.text | Should -Match '\b101\b'
        $first.review.text | Should -Match 'Merge the duplicates into 100'
        $first.relations.manageLink | Should -Be 'unavailable'
        $second.review.text | Should -Match 'Linked tickets:'
        $second.review.text | Should -Match 'Merge the duplicates into 100'
        $other = Get-Content -LiteralPath (Join-Path $folder '200.json') -Raw | ConvertFrom-Json
        $brute = Get-Content -LiteralPath (Join-Path $folder '201.json') -Raw | ConvertFrom-Json
        $other.review.text | Should -Match 'Recommended only:'
        $other.review.text | Should -Not -Match 'Linked tickets:'
        $other.review.text | Should -Not -Match 'Merge the duplicates'
        $brute.review.text | Should -Match 'Recommended only:'
        $brute.review.text | Should -Not -Match 'Linked tickets:'
        $brute.review.text | Should -Not -Match 'Merge the duplicates'
        @($other.relations.linked).Count | Should -Be 0
        @($brute.relations.recommended).Count | Should -BeGreaterThan 0
    }

    It 'does not process a Dispatch vendor security questionnaire and still processes a Dispatch ransomware ticket' {
        $folder = Join-Path $TestDrive 'watch-vendor-compliance'
        New-Item -ItemType Directory -Path $folder | Out-Null
        $read = New-Object System.Collections.Generic.List[string]
        $reviewed = New-Object System.Collections.Generic.List[string]
        $queue = @(
            [pscustomobject]@{ id = '1000101'; status = 'Dispatch'; summary = 'Update Vendor Security Questionnaire and SOC 2 Documentation for EBS'; company = 'Contoso'; type = 'Request'; owner = '' }
            [pscustomobject]@{ id = '772'; status = 'Dispatch'; summary = 'Compliance Discussion'; company = 'Fabrikam'; type = 'Request'; owner = '' }
            [pscustomobject]@{ id = '773'; status = 'Dispatch'; summary = 'Policy follow-up'; company = 'Fabrikam'; type = 'Request'; owner = '' }
            [pscustomobject]@{ id = '770'; status = 'Dispatch'; summary = 'SentinelOne ransomware alert on HOST-1'; company = 'Contoso'; type = 'Incident'; owner = '' }
            [pscustomobject]@{ id = '771'; status = 'Dispatch'; summary = 'Huntress alert: device compliance failure on HOST-2'; company = 'Contoso'; type = 'Incident'; owner = '' }
            [pscustomobject]@{ id = '774'; status = 'Dispatch'; summary = 'suspected phishing email mentioning compliance training'; company = 'Fabrikam'; type = 'Incident'; owner = '' }
            [pscustomobject]@{ id = '775'; status = 'Dispatch'; summary = 'Microsoft 365 impossible travel and a compliance notice'; company = 'Contoso'; type = 'Incident'; owner = '' }
        )
        $tickets = @{
            '1000101' = [pscustomobject]@{ TicketContent = 'Please send the completed vendor questionnaire.'; CompanyName = 'Contoso' }
            '772'     = [pscustomobject]@{ TicketContent = 'Meet the client to talk through the program.'; CompanyName = 'Fabrikam' }
            '773'     = [pscustomobject]@{ TicketContent = 'Schedule a compliance meeting to review the written policy.'; CompanyName = 'Fabrikam' }
            '770'     = [pscustomobject]@{ TicketContent = 'Impacted user user@contoso.com'; CompanyName = 'Contoso' }
            '771'     = [pscustomobject]@{ TicketContent = 'Huntress reported a device compliance failure. No mailbox is named.'; CompanyName = 'Contoso' }
            '774'     = [pscustomobject]@{ TicketContent = 'Impacted user user@fabrikam.com. The notice mentions compliance training.'; CompanyName = 'Fabrikam' }
            '775'     = [pscustomobject]@{ TicketContent = 'Impacted user user2@contoso.com. The alert text includes the word compliance.'; CompanyName = 'Contoso' }
        }
        $made = New-WatcherSteps -Queue $queue -Tickets $tickets -Keeper @{ 'Contoso' = $script:selected; 'Fabrikam' = $script:selected }
        $made.Steps.Ticket = { param($id) [void]$read.Add([string]$id); $tickets[[string]$id] }.GetNewClosure()
        $made.Steps.Review = {
            param($facts)
            $made.Calls.Review++
            [void]$reviewed.Add([string]$facts['ticketNumber'])
            [pscustomobject]@{ verdict = 'ask the client'; repullDays = 0; repullLogs = @(); text = 'VERDICT: ask the client' }
        }.GetNewClosure()
        $cycle = Invoke-TriageWatcherCycle -Folder $folder -Steps $made.Steps
        $processed = @($cycle.Results | ForEach-Object { $_.ticketId })
        $processed | Should -Not -Contain '1000101'
        $processed | Should -Not -Contain '772'
        $processed | Should -Not -Contain '773'
        $processed | Should -Contain '770'
        $processed | Should -Contain '771'
        $processed | Should -Contain '774'
        $processed | Should -Contain '775'
        @($read) | Should -Not -Contain '1000101'
        @($read) | Should -Not -Contain '772'
        @($reviewed) | Should -Not -Contain '1000101'
        @($reviewed) | Should -Not -Contain '772'
        @($reviewed) | Should -Not -Contain '773'
        Test-Path (Join-Path $folder '1000101.json') | Should -BeFalse
        Test-Path (Join-Path $folder '772.json') | Should -BeFalse
        Test-Path (Join-Path $folder '773.json') | Should -BeFalse
        Test-Path (Join-Path $folder 'ReviewQueue\1000101.json') | Should -BeFalse
        @($made.Calls.Pull | ForEach-Object { [string]$_.ticket }) | Should -Be @('770', '774', '775')
        $ransomware = Get-Content -LiteralPath (Join-Path $folder '770.json') -Raw | ConvertFrom-Json
        $ransomware.outcome | Should -Be 'pulled'
        $ransomware.review.text | Should -Not -Match '1000101|772|773'
        $huntress = Get-Content -LiteralPath (Join-Path $folder '771.json') -Raw | ConvertFrom-Json
        $huntress.outcome | Should -Be 'general'
        $huntress.pull | Should -BeNullOrEmpty
        $phish = Get-Content -LiteralPath (Join-Path $folder '774.json') -Raw | ConvertFrom-Json
        $phish.outcome | Should -Be 'pulled'
        $signin = Get-Content -LiteralPath (Join-Path $folder '775.json') -Raw | ConvertFrom-Json
        $signin.outcome | Should -Be 'pulled'
    }

    It 'skips vulnerability scan reports and vulnerability remediation without a review, and still investigates phishing' {
        $folder = Join-Path $TestDrive 'watch-vuln-skip'
        New-Item -ItemType Directory -Path $folder | Out-Null
        $read = New-Object System.Collections.Generic.List[string]
        $queue = @(
            [pscustomobject]@{ id = '301'; status = 'Dispatch'; summary = 'R-Vulnerability Scan & Report'; company = 'Contoso'; type = 'Request'; owner = '' }
            [pscustomobject]@{ id = '302'; status = 'Dispatch'; summary = 'Vulnerability Remediation - Windows Server - Updates Required'; company = 'Contoso'; type = 'Request'; owner = '' }
            [pscustomobject]@{ id = '303'; status = 'Dispatch'; summary = 'Weekly maintenance'; company = 'Contoso'; type = 'Vulnerability Remediation'; owner = '' }
            [pscustomobject]@{ id = '304'; status = 'Dispatch'; summary = 'Vulnerability: Email DNS records need an update'; company = 'Contoso'; type = 'Request'; owner = '' }
            [pscustomobject]@{ id = '305'; status = 'Dispatch'; summary = 'Huntress alert mentions a vulnerability CVE-2024-1234'; company = 'Contoso'; type = 'Incident'; owner = '' }
            [pscustomobject]@{ id = '306'; status = 'Dispatch'; summary = 'suspected phishing email'; company = 'Contoso'; type = 'Incident'; owner = '' }
        )
        $tickets = @{
            '305' = [pscustomobject]@{ TicketContent = 'Huntress reported a suspicious file and a CVE. No mailbox is named.'; CompanyName = 'Contoso' }
            '306' = [pscustomobject]@{ TicketContent = 'Impacted user user@contoso.com reported a suspected phishing email.'; CompanyName = 'Contoso' }
        }
        $made = New-WatcherSteps -Queue $queue -Tickets $tickets -Keeper @{ 'Contoso' = $script:selected }
        $made.Steps.Ticket = { param($id) [void]$read.Add([string]$id); $tickets[$id] }.GetNewClosure()
        [void](Invoke-TriageWatcherCycle -Folder $folder -Steps $made.Steps)
        foreach ($id in @('301', '302', '303', '304')) {
            Test-Path (Join-Path $folder "$id.json") | Should -BeFalse
            Test-Path (Join-Path $folder "ReviewQueue\$id.json") | Should -BeFalse
            @($read) | Should -Not -Contain $id
        }
        $made.Calls.Pull.Count | Should -Be 1
        $made.Calls.Pull[0].ticket | Should -Be '306'
        $made.Calls.Pull[0].mailbox | Should -Be 'user@contoso.com'
        $made.Calls.Keeper | Should -Be 1
        $huntress = Get-Content -LiteralPath (Join-Path $folder '305.json') -Raw | ConvertFrom-Json
        $huntress.outcome | Should -Be 'general'
        $huntress.pull | Should -BeNullOrEmpty
        (Get-Content -LiteralPath (Join-Path $folder '306.json') -Raw | ConvertFrom-Json).outcome | Should -Be 'pulled'
    }

    It 'uses one unlabeled customer address on an M365 threat and skips SOC addresses' {
        Get-TriageWatcherSingleCustomerAddress -Text 'Brute force against user14@example.com reported by soc@barracuda.com' | Should -Be 'user14@example.com'
        Get-TriageWatcherSingleCustomerAddress -Text 'user14@example.com and user22@example.com' | Should -Be ''
        $folder = Join-Path $TestDrive 'watch-unlabeled'
        New-Item -ItemType Directory -Path $folder | Out-Null
        $queue = @([pscustomobject]@{ id = '401'; status = 'Dispatch'; summary = 'Microsoft 365 brute force'; company = 'Litware'; type = 'Incident'; owner = '' })
        $tickets = @{ '401' = [pscustomobject]@{ TicketContent = 'The alert names user14@example.com and soc@barracuda.com.'; CompanyName = 'Litware' } }
        $made = New-WatcherSteps -Queue $queue -Tickets $tickets -Keeper @{ 'Litware' = $script:selected }
        [void](Invoke-TriageWatcherCycle -Folder $folder -Steps $made.Steps)
        $made.Calls.Pull.Count | Should -Be 1
        $made.Calls.Pull[0].mailbox | Should -Be 'user14@example.com'
    }

    It 'leaves a password-change page for a person and does not review it' {
        Test-TriageWatcherPasswordChangePage -Text 'You must update your password before you can continue.' | Should -BeTrue
        Test-TriageWatcherPasswordChangePage -Text 'inputs password:currentpasswd password:newpasswd password:confirmnewpasswd' | Should -BeTrue
        $folder = Join-Path $TestDrive 'watch-password'
        New-Item -ItemType Directory -Path $folder | Out-Null
        $queue = @([pscustomobject]@{ id = '1000105'; status = 'Dispatch'; summary = 'Microsoft 365 anomalous login'; company = 'Northwind Traders'; type = 'Incident'; owner = '' })
        $tickets = @{ '1000105' = [pscustomobject]@{ TicketContent = 'Impacted user user31@example.com'; CompanyName = 'Northwind Traders' } }
        $made = New-WatcherSteps -Queue $queue -Tickets $tickets -Keeper @{ 'Northwind Traders' = $script:selected }
        $made.Steps.Pull = { param($req) [void]$made.Calls.Pull.Add($req); [pscustomobject]@{ PullNotes = @('Microsoft stopped on: You must update your password.') } }.GetNewClosure()
        [void](Invoke-TriageWatcherCycle -Folder $folder -Steps $made.Steps)
        $made.Calls.Review | Should -Be 0
        $saved = Get-Content -LiteralPath (Join-Path $folder '1000105.json') -Raw | ConvertFrom-Json
        $saved.outcome | Should -Be 'needs-person'
        $saved.reason | Should -Match 'password was not changed'
        $again = New-WatcherSteps -Queue $queue -Tickets $tickets -Keeper @{ 'Northwind Traders' = $script:selected }
        [void](Invoke-TriageWatcherCycle -Folder $folder -Steps $again.Steps)
        $again.Calls.Pull.Count | Should -Be 0
    }

    It 'leaves a password-change page for a person when the sign-in error is only on the plan status' {
        $text = Get-TriageWatcherPullProblemText -Pulled ([pscustomobject]@{
                PullNotes  = @('Exchange Online signed in with the Keeper account.')
                planStatus = @([pscustomobject]@{ key = 'IncludeInboxRules'; status = 'not-collected'; reason = 'Sign in to your account inputs password:currentpasswd password:newpasswd' })
            })
        Test-TriageWatcherPasswordChangePage -Text $text | Should -BeTrue
        $folder = Join-Path $TestDrive 'watch-password-plan'
        New-Item -ItemType Directory -Path $folder | Out-Null
        $queue = @([pscustomobject]@{ id = '1000105'; status = 'Dispatch'; summary = 'Microsoft 365 anomalous login'; company = 'Northwind Traders'; type = 'Incident'; owner = '' })
        $tickets = @{ '1000105' = [pscustomobject]@{ TicketContent = 'Impacted user user31@example.com'; CompanyName = 'Northwind Traders' } }
        $made = New-WatcherSteps -Queue $queue -Tickets $tickets -Keeper @{ 'Northwind Traders' = $script:selected }
        $made.Steps.Pull = {
            param($req)
            [void]$made.Calls.Pull.Add($req)
            [pscustomobject]@{
                PullNotes  = @('Graph signed in did not finish.')
                planStatus = @([pscustomobject]@{ key = 'IncludeMfaCoverage'; status = 'not-collected'; reason = 'inputs password:currentpasswd password:newpasswd' })
            }
        }.GetNewClosure()
        [void](Invoke-TriageWatcherCycle -Folder $folder -Steps $made.Steps)
        $made.Calls.Review | Should -Be 0
        $saved = Get-Content -LiteralPath (Join-Path $folder '1000105.json') -Raw | ConvertFrom-Json
        $saved.outcome | Should -Be 'needs-person'
    }

    It 'tries a failed ticket again on the next pass' {
        $folder = Join-Path $TestDrive 'watch-failed-retry'
        New-Item -ItemType Directory -Path $folder | Out-Null
        '{"outcome":"failed","reason":"Cannot bind argument to parameter Credentials because it is null."}' | Set-Content -LiteralPath (Join-Path $folder '1000116.json')
        Test-TriageWatcherFailedResult -Path (Join-Path $folder '1000116.json') | Should -BeTrue
        $queue = @([pscustomobject]@{ id = '1000116'; status = 'Dispatch'; summary = 'Microsoft 365 anomalous login'; company = 'Contoso'; type = 'Incident'; owner = '' })
        $tickets = @{ '1000116' = [pscustomobject]@{ TicketContent = 'Impacted user user@contoso.com'; CompanyName = 'Contoso' } }
        $made = New-WatcherSteps -Queue $queue -Tickets $tickets -Keeper @{ 'Contoso' = $script:selected }
        [void](Invoke-TriageWatcherCycle -Folder $folder -Steps $made.Steps)
        $made.Calls.Pull.Count | Should -Be 1
    }

    It 'reviews a finished ticket once when its file is older than this deploy' {
        $folder = Join-Path $TestDrive 'watch-rerun'
        New-Item -ItemType Directory -Path $folder | Out-Null
        $queue = @([pscustomobject]@{ id = '501'; status = 'Dispatch'; summary = 'Microsoft 365 impossible travel'; company = 'Contoso'; type = 'Incident'; owner = '' })
        $tickets = @{ '501' = [pscustomobject]@{ TicketContent = 'Impacted user user@contoso.com'; CompanyName = 'Contoso' } }
        '{"outcome":"pulled","checkedAt":"2020-01-01T00:00:00Z"}' | Set-Content -LiteralPath (Join-Path $folder '501.json')
        (Get-Item -LiteralPath (Join-Path $folder '501.json')).LastWriteTimeUtc = [datetime]::Parse('2020-01-01Z')
        $made = New-WatcherSteps -Queue $queue -Tickets $tickets -Keeper @{ 'Contoso' = $script:selected }
        [void](Invoke-TriageWatcherCycle -Folder $folder -Steps $made.Steps)
        $made.Calls.Pull.Count | Should -Be 0
        [void](Invoke-TriageWatcherCycle -Folder $folder -Steps $made.Steps -RerunBefore ([datetime]::Parse('2026-11-30T12:00:00Z')))
        $made.Calls.Pull.Count | Should -Be 1
    }

    It 'stores an app improvement as a product recommendation and does not pull for it' {
        $parsed = @(ConvertFrom-TriageWatcherRecommendations -Text "Next steps`r`nAsk the client.`r`nAPP IMPROVEMENT: Show the alert-window sign-in rows.`r`nRECOMMEND: human | Ask the client where they were.")
        @($parsed | Where-Object { $_.kind -eq 'product' }).Count | Should -Be 1
        @($parsed | Where-Object { $_.kind -eq 'human' }).Count | Should -Be 1
        $folder = Join-Path $TestDrive 'watch-improve'
        New-Item -ItemType Directory -Path $folder | Out-Null
        $queue = @([pscustomobject]@{ id = '601'; status = 'Dispatch'; summary = 'Microsoft 365 impossible travel'; company = 'Contoso'; type = 'Incident'; owner = '' })
        $tickets = @{ '601' = [pscustomobject]@{ TicketContent = 'Impacted user user@contoso.com'; CompanyName = 'Contoso' } }
        $made = New-WatcherSteps -Queue $queue -Tickets $tickets -Keeper @{ 'Contoso' = $script:selected }
        $made.Steps.Review = { param($facts) $made.Calls.Review++; [pscustomobject]@{ verdict = 'Next steps'; text = "Triage analysis`r`nThe sign-ins are in the pack.`r`n`r`nNext steps`r`nAsk the client.`r`nAPP IMPROVEMENT: Show the alert-window sign-in rows." } }.GetNewClosure()
        [void](Invoke-TriageWatcherCycle -Folder $folder -Steps $made.Steps)
        $made.Calls.Pull.Count | Should -Be 1
        $saved = Get-Content -LiteralPath (Join-Path $folder '601.json') -Raw | ConvertFrom-Json
        $saved.review.text | Should -Not -Match 'APP IMPROVEMENT'
        @($saved.recommendations | Where-Object { $_.kind -eq 'product' }).text | Should -Be 'Show the alert-window sign-in rows.'
    }

    It 'lets a named In Progress ticket with an owner into the pull and leaves an unnamed one alone' {
        $row = [pscustomobject]@{ id = '1000114'; status = 'In Progress'; summary = 'Office 365 Impossible Travel'; company = 'Contoso Power'; type = 'Incident'; owner = 'someone' }
        Test-TriageWatcherTicket -Row $row | Should -Be 'not New or Dispatch'
        Test-TriageWatcherHasOwner -Row $row | Should -BeTrue
        Test-TriageWatcherNamedTicket -Row $row -NamedIds @('1000114') | Should -BeTrue
        Test-TriageWatcherNamedTicket -Row $row -NamedIds @() | Should -BeFalse
        $other = [pscustomobject]@{ id = '9'; status = 'Scheduled - Internal'; summary = 'Office 365 Impossible Travel'; company = 'Contoso Power'; type = 'Incident'; owner = '' }
        Test-TriageWatcherNamedTicket -Row $other -NamedIds @('9') | Should -BeFalse
    }

    It 'admits the named ticket in the same pass without waiting for the first ticket to finish' {
        $folder = Join-Path $TestDrive 'watch-overlap'
        New-Item -ItemType Directory -Path $folder | Out-Null
        $queue = @(
            [pscustomobject]@{ id = '1000113'; status = 'Dispatch'; summary = 'Office 365 Impossible Travel'; company = 'Contoso'; type = 'Incident'; owner = '' }
            [pscustomobject]@{ id = '1000114'; status = 'In Progress'; summary = 'Office 365 Impossible Travel'; company = 'Contoso Power'; type = 'Incident'; owner = 'someone' }
        )
        $tickets = @{
            '1000113' = [pscustomobject]@{ TicketContent = 'Impacted user one@contoso.com'; CompanyName = 'Contoso' }
            '1000114' = [pscustomobject]@{ TicketContent = 'Impacted user user19@example.com'; CompanyName = 'Contoso Power' }
        }
        $made = New-WatcherSteps -Queue $queue -Tickets $tickets -Keeper @{ 'Contoso' = $script:selected; 'Contoso Power' = $script:selected }
        $started = New-Object System.Collections.Generic.List[string]
        $made.Steps.NamedTicketIds = { @('1000114') }
        $made.Steps.StartTicket = { param($Work) [void]$started.Add([string]$Work.TicketId) }
        $cycle = Invoke-TriageWatcherCycle -Folder $folder -Steps $made.Steps
        @($started) | Should -Be @('1000113', '1000114')
        $made.Calls.Pull.Count | Should -Be 0
        $cycle.Waiting | Should -BeFalse
    }
}
