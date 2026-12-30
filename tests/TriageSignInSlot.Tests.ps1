#Requires -Version 5.1
#Requires -Modules Pester

$modulePath = Join-Path (Split-Path $PSScriptRoot -Parent) 'Modules\TriageSignInSlot.psm1'
Import-Module $modulePath -Force

Describe 'Sign-in slot' {
    It 'blocks a second ceremony while the first owns the browser and allows it while the first is downloading' {
        $slot = New-TriageSignInSlot
        Enter-TriageSignInSlot -Slot $slot -TicketId '1000113' -Company 'Contoso'
        Test-TriageSignInBusy -Slot $slot | Should -BeTrue
        (Test-TriageOtherWorkAllowsSignIn -Slot $slot -TicketId '1000114') | Should -BeFalse
        Exit-TriageSignInSlot -Slot $slot -TicketId '1000113'
        Set-TriageInvestigationPhase -Slot $slot -TicketId '1000113' -Company 'Contoso' -Phase 'downloading' -Detail 'Downloading Exchange Online logs.'
        Test-TriageSignInBusy -Slot $slot | Should -BeFalse
        (Test-TriageOtherWorkAllowsSignIn -Slot $slot -TicketId '1000114') | Should -BeTrue
        Enter-TriageSignInSlot -Slot $slot -TicketId '1000114' -Company 'Contoso Power'
        $slot.OwnerTicket | Should -Be '1000114'
    }

    It 'lists both tickets and does not decide from the words Signing in' {
        $slot = New-TriageSignInSlot
        Set-TriageInvestigationPhase -Slot $slot -TicketId '1000113' -Company 'Contoso' -Phase 'downloading' -Detail 'Downloading Exchange Online logs.'
        Enter-TriageSignInSlot -Slot $slot -TicketId '1000114' -Company 'Contoso Power'
        $board = @(Get-TriageInvestigationBoard -Slot $slot)
        $board.Count | Should -Be 2
        ($board | Where-Object { $_.ticketId -eq '1000113' }).phase | Should -Be 'downloading'
        ($board | Where-Object { $_.ticketId -eq '1000114' }).phase | Should -Be 'signing-in'
        # Admission looks at OwnerTicket. A status line is not an argument to this function.
        (Test-TriageOtherWorkAllowsSignIn -Slot $slot -TicketId '1000115') | Should -BeFalse
        Exit-TriageSignInSlot -Slot $slot -TicketId '1000114'
        (Test-TriageOtherWorkAllowsSignIn -Slot $slot -TicketId '1000115') | Should -BeTrue
        ($board | Where-Object { $_.phase -eq 'downloading' }).detail | Should -Be 'Downloading Exchange Online logs.'
    }

    It 'lets the second ticket take the browser while the first ticket is waiting in its download' {
        # Pester 6 runs It blocks in a session that does not keep the file-level $modulePath.
        $modulePath = Join-Path (Split-Path $PSScriptRoot -Parent) 'Modules\TriageSignInSlot.psm1'
        $slot = New-TriageSignInSlot
        $downloading = New-Object System.Threading.ManualResetEventSlim $false
        $release = New-Object System.Threading.ManualResetEventSlim $false
        $entered = New-Object System.Threading.ManualResetEventSlim $false
        $first = [powershell]::Create()
        $firstRs = [runspacefactory]::CreateRunspace()
        $firstRs.Open()
        $first.Runspace = $firstRs
        [void]$first.AddScript({
                param($ModulePath, $Slot, $Downloading, $Release)
                Import-Module $ModulePath -Force
                Enter-TriageSignInSlot -Slot $Slot -TicketId '1000113' -Company 'Contoso'
                Exit-TriageSignInSlot -Slot $Slot -TicketId '1000113'
                Set-TriageInvestigationPhase -Slot $Slot -TicketId '1000113' -Company 'Contoso' -Phase 'downloading' -Detail 'Downloading Exchange Online logs.'
                $Downloading.Set()
                [void]$Release.Wait(10000)
            }).AddArgument($modulePath).AddArgument($slot).AddArgument($downloading).AddArgument($release)
        $firstHandle = $first.BeginInvoke()
        try {
            $downloading.Wait(10000) | Should -BeTrue
            (Test-TriageOtherWorkAllowsSignIn -Slot $slot -TicketId '1000114') | Should -BeTrue
            $second = [powershell]::Create()
            $secondRs = [runspacefactory]::CreateRunspace()
            $secondRs.Open()
            $second.Runspace = $secondRs
            [void]$second.AddScript({
                    param($ModulePath, $Slot, $Entered)
                    Import-Module $ModulePath -Force
                    Enter-TriageSignInSlot -Slot $Slot -TicketId '1000114' -Company 'Contoso Power'
                    if ([string]$Slot.OwnerTicket -eq '1000114') { $Entered.Set() }
                    Exit-TriageSignInSlot -Slot $Slot -TicketId '1000114'
                }).AddArgument($modulePath).AddArgument($slot).AddArgument($entered)
            $secondHandle = $second.BeginInvoke()
            try {
                $entered.Wait(10000) | Should -BeTrue
            }
            finally {
                $second.EndInvoke($secondHandle)
                $second.Dispose()
                $secondRs.Dispose()
            }
        }
        finally {
            $release.Set()
            $first.EndInvoke($firstHandle)
            $first.Dispose()
            $firstRs.Dispose()
        }
    }

    It 'keeps the company when a later phase update leaves company blank and frees a finished ticket' {
        $slot = New-TriageSignInSlot
        Set-TriageInvestigationPhase -Slot $slot -TicketId '1000113' -Company 'Contoso' -Phase 'reading' -Detail 'Reading the ticket.'
        Set-TriageInvestigationPhase -Slot $slot -TicketId '1000113' -Company '' -Phase 'reviewing' -Detail 'Running the review.'
        (Get-TriageInvestigationBoard -Slot $slot)[0].company | Should -Be 'Contoso'
        (Get-TriageInvestigationBoard -Slot $slot)[0].phase | Should -Be 'reviewing'
        Test-TriageInvestigationRoom -Slot $slot | Should -BeTrue
        Set-TriageInvestigationPhase -Slot $slot -TicketId '1000114' -Company 'Contoso Power' -Phase 'downloading' -Detail 'Downloading Graph logs.'
        Test-TriageInvestigationRoom -Slot $slot | Should -BeFalse
        Complete-TriageInvestigation -Slot $slot -TicketId '1000113'
        Test-TriageInvestigationRoom -Slot $slot | Should -BeTrue
        @(Get-TriageInvestigationBoard -Slot $slot).ticketId | Should -Be @('1000114')
    }

    It 'says a second ticket may sign in when the only other row is downloading or reviewing' {
        $slot = New-TriageSignInSlot
        Set-TriageInvestigationPhase -Slot $slot -TicketId '1000113' -Company 'Contoso' -Phase 'reviewing' -Detail 'Running the review.'
        (Test-TriageOtherWorkAllowsSignIn -Slot $slot -TicketId '1000114') | Should -BeTrue
        Enter-TriageSignInSlot -Slot $slot -TicketId '1000113' -Company 'Contoso'
        (Test-TriageOtherWorkAllowsSignIn -Slot $slot -TicketId '1000114') | Should -BeFalse
        $board = @(Get-TriageInvestigationBoard -Slot $slot)
        @($board | ForEach-Object { $_.ticketId }) | Should -Be @('1000113')
        Exit-TriageSignInSlot -Slot $slot -TicketId '1000113'
    }

    It 'rejects a phase that is not on the board list' {
        $slot = New-TriageSignInSlot
        { Set-TriageInvestigationPhase -Slot $slot -TicketId '1' -Company 'Contoso' -Phase 'Signing in' -Detail 'x' } | Should -Throw
    }
}
