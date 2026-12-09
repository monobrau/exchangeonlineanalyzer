#Requires -Modules Pester

$root = Split-Path $PSScriptRoot -Parent
Import-Module (Join-Path $root 'Modules\EmailTriage.psm1') -Force
Import-Module (Join-Path $root 'Modules\ConnectWiseManage.psm1') -Force

Describe 'Client note' {
    It 'builds the Manage ticket URL from the configured API host and the ticket id' {
        $url = Get-ConnectWiseManageTicketWebUrl -ApiUrl 'https://na.example.test/v2025_1/apis/3.0' -TicketId '1917047'
        $url | Should -Be 'https://na.example.test/v2025_1/services/system_io/Service/fv_sr100_request.rails?service_recid=1917047'
        Get-ConnectWiseManageTicketWebUrl -ApiUrl 'https://na.example.test/v2025_1/apis/3.0' -TicketId '' | Should -Be ''
    }

    It 'uses a contact first name and does not invent one from an email address' {
        Get-TriageClientFirstName -Contact 'Jane Public' | Should -Be 'Jane'
        Get-TriageClientFirstName -Contact 'info@contoso.com' | Should -Be ''
        Get-TriageClientFirstName -Contact '' | Should -Be ''
    }

    It 'keeps a greeting, blank line, paragraphs, and the close as real line breaks' {
        $draft = "Good morning, Pat, I reviewed the activity and marked it as a false positive.<br>The unified audit was quiet."
        $text = ConvertTo-TriageClientQuestionText -Text $draft -Kind 'email-false-positive' -Greeting 'Good morning' -FirstName 'Jane' -CloserName 'Avery Case'
        $text.Contains('\n') | Should -BeFalse
        $text | Should -Not -Match '<br'
        $text | Should -Not -Match "`n`n`n"
        ($text -split "`n", 2)[0] | Should -Be 'Good morning, Jane,'
        ($text -split "`n")[1] | Should -Be ''
        $text | Should -Match "(?s)`n`nAvery Case$"
        $flat = "Good morning,`r`nWere you traveling?"
        Test-TriageClientNoteNeedsBreaks -Note $flat | Should -BeTrue
        Test-TriageClientNoteNeedsBreaks -Note "Good morning,`n`nWere you traveling?" | Should -BeFalse
        Test-TriageClientNoteNeedsBreaks -Note 'No questions for the client.' | Should -BeFalse
    }

    It 'rewrites a saved greeting that omits the contact first name' {
        Test-TriageClientNoteNeedsName -Note "Good morning,`r`nWere you traveling?" -Contact 'Seth Public' | Should -BeTrue
        Test-TriageClientNoteNeedsName -Note "Good morning, Seth,`r`nWere you traveling?" -Contact 'Seth Public' | Should -BeFalse
        Test-TriageClientNoteNeedsName -Note 'No questions for the client.' -Contact 'Seth Public' | Should -BeFalse
        Test-TriageClientNoteNeedsName -Note 'Good morning,' -Contact 'info@contoso.com' | Should -BeFalse
        Test-TriageClientNoteNeedsName -Note '' -Contact 'Seth Public' | Should -BeTrue
    }

    It 'greets by Central time' {
        $morning = [datetime]::new(2026, 11, 30, 15, 0, 0, [DateTimeKind]::Utc)
        $afternoon = [datetime]::new(2026, 11, 30, 20, 0, 0, [DateTimeKind]::Utc)
        $evening = [datetime]::new(2026, 12, 1, 1, 0, 0, [DateTimeKind]::Utc)
        Get-TriageCentralGreeting -Now $morning | Should -Be 'Good morning'
        Get-TriageCentralGreeting -Now $afternoon | Should -Be 'Good afternoon'
        Get-TriageCentralGreeting -Now $evening | Should -Be 'Good evening'
    }

    It 'treats a clean false positive as an email and an uncertain one as questions' {
        $clean = "Triage analysis`r`nThe backup copy is the whole alert.`r`n`r`nFalse positive`r`nNo further action."
        Get-TriageClientBlockKind -Review $clean | Should -Be 'email-false-positive'
        $ask = "Triage analysis`r`nThe evidence is incomplete.`r`n`r`nFalse positive`r`nAsk the client if they were traveling."
        Get-TriageClientBlockKind -Review $ask | Should -Be 'questions'
        $truePositive = "Triage analysis`r`nThe activity is real.`r`n`r`nTrue positive`r`nA person should follow up."
        Get-TriageClientBlockKind -Review $truePositive | Should -Be 'none'
        $authorized = "Triage analysis`r`nThe user was on a planned trip.`r`n`r`nAuthorized activity`r`nNo further action."
        Get-TriageClientBlockKind -Review $authorized | Should -Be 'email-authorized'
    }

    It 'strips jargon, keeps the email without a question mark, and uses the closer setting' {
        $draft = "Good morning, Pat,`r`nI reviewed the activity on the backup alert and marked it as a false positive. The unified audit was quiet.`r`nThanks,`r`nAvery Case"
        $text = ConvertTo-TriageClientQuestionText -Text $draft -Kind 'email-false-positive' -Greeting 'Good afternoon' -FirstName 'Jane' -CloserName 'Avery Case'
        $text | Should -Match 'Good afternoon'
        $text | Should -Match 'Jane'
        $text | Should -Match 'reviewed the activity'
        $text | Should -Match 'marked it as a false positive'
        $text | Should -Match 'Avery Case'
        $text | Should -Not -Match 'unified audit'
        $text | Should -Not -Match 'Pat'
        ConvertTo-TriageClientQuestionText -Text 'Good morning,' -Kind 'questions' -Greeting 'Good morning' | Should -Be 'No questions for the client.'
        $none = ConvertTo-TriageClientQuestionText -Text "Good morning, Pat,`r`nWere you traveling?" -Kind 'questions' -Greeting 'Good morning' -FirstName '' -CloserName ''
        $none | Should -Match 'Good morning,'
        $none | Should -Not -Match 'Pat'
        $none | Should -Not -Match 'Avery Case'
    }

    It 'reads closerName from the settings file and omits it when the file is missing' {
        $folder = Join-Path $TestDrive 'note-settings'
        New-Item -ItemType Directory -Path $folder | Out-Null
        Get-TriageClientNoteSettings -Path (Join-Path $folder 'missing.json') | Select-Object -ExpandProperty closerName | Should -Be ''
        @{ closerName = 'Avery Case' } | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $folder 'client-note.settings.json') -Encoding utf8
        Get-TriageClientNoteSettings -Path (Join-Path $folder 'client-note.settings.json') | Select-Object -ExpandProperty closerName | Should -Be 'Avery Case'
        $brief = New-TriageClientQuestionBrief -Company 'Contoso' -Summary 'Impossible travel' -Ticket "Contact: Jane Public`r`nThe user signed in from two cities." -TicketNumber '1917047' -Greeting 'Good morning' -CloserName ''
        $brief | Should -Match 'Company: Contoso'
        $brief | Should -Match 'Contact first name: Jane'
        $brief | Should -Match 'two cities'
        (Get-TriageClientQuestionSystemPrompt -Kind 'questions' -Greeting 'Good morning' -FirstName '' -CloserName '') | Should -Match 'Do not add a sign-off'
        (Get-TriageClientQuestionSystemPrompt -Kind 'questions' -Greeting 'Good morning' -FirstName 'Mike' -CloserName 'Chris Knospe') | Should -Match 'Do not say you will keep working'
    }

    It 'numbers the client questions and drops a promise to keep working' {
        $draft = "Good afternoon, Mike,`r`nWe disabled the account while we continue the review.`r`nCould you forward the original message?`r`nDo you recognize the sender address?`r`nWe'll keep working on this and will follow up as soon as we have more to share.`r`nChris Knospe"
        $text = ConvertTo-TriageClientQuestionText -Text $draft -Kind 'questions' -Greeting 'Good afternoon' -FirstName 'Mike' -CloserName 'Chris Knospe'
        $text | Should -Match 'while we continue the review'
        $text | Should -Not -Match 'keep working'
        $text | Should -Not -Match 'follow up'
        $text | Should -Match '(?m)^1\. Could you forward the original message\?'
        $text | Should -Match '(?m)^2\. Do you recognize the sender address\?'
        $text | Should -Match "(?s)`n`nChris Knospe$"
        (Get-TriageClientNoteStyle -TicketNumber '1') | Should -Not -Be (Get-TriageClientNoteStyle -TicketNumber '2')
    }
}
