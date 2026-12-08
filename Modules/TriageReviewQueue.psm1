# Local review queue for ticket watcher results.
# State changes only write files on this PC. Nothing here reads or writes Manage.

$script:ReviewStates = @('pending', 'reviewed', 'dismissed')

function ConvertTo-TriageReviewTicketId {
    param([string]$TicketId)
    $id = ([string]$TicketId).Trim()
    if ($id -notmatch '^\d{1,12}$') { throw 'The ticket number must be digits only.' }
    return $id
}

function ConvertTo-TriageReviewTime {
    param($Value)
    if ($Value -is [datetime]) { return $Value.ToString('o') }
    if ($Value -is [datetimeoffset]) { return $Value.ToString('o') }
    return [string]$Value
}

function Get-TriageReviewSortTime {
    param([string]$Value)
    $parsed = [datetimeoffset]::MinValue
    if ([datetimeoffset]::TryParse($Value, [ref]$parsed)) { return $parsed.UtcDateTime }
    return [datetime]::MinValue
}

function ConvertTo-TriageReviewList {
    param($Value)
    $out = New-Object System.Collections.Generic.List[string]
    if ($null -eq $Value) { return $out.ToArray() }
    if ($Value -is [string]) { $Value = , $Value }
    foreach ($item in $Value) {
        $text = ([string]$item).Trim()
        if ($text) { [void]$out.Add($text) }
    }
    return $out.ToArray()
}

function Read-TriageReviewJson {
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) { return $null }
    try { return (Get-Content -LiteralPath $Path -Raw -Encoding utf8 | ConvertFrom-Json) } catch { return $null }
}

function Get-TriageReviewStatePath {
    param([string]$Folder, [string]$TicketId)
    return (Join-Path (Join-Path $Folder 'ReviewQueue') ('{0}.json' -f $TicketId))
}

# A saved state only applies to the result it was made for. A newer result for the same ticket is pending again.
function Get-TriageReviewState {
    param(
        [Parameter(Mandatory)][string]$Folder,
        [Parameter(Mandatory)][string]$TicketId,
        [string]$CheckedAt = ''
    )
    $id = ConvertTo-TriageReviewTicketId $TicketId
    $saved = Read-TriageReviewJson -Path (Get-TriageReviewStatePath -Folder $Folder -TicketId $id)
    $state = [ordered]@{ state = 'pending'; changedBy = ''; changedAt = ''; note = ''; history = @() }
    if (-not $saved) { return [pscustomobject]$state }
    if ((ConvertTo-TriageReviewTime $saved.resultCheckedAt) -ne $CheckedAt) { return [pscustomobject]$state }
    if ([string]$saved.state -in $script:ReviewStates) { $state.state = [string]$saved.state }
    $state.changedBy = [string]$saved.changedBy
    $state.changedAt = ConvertTo-TriageReviewTime $saved.changedAt
    $state.note = [string]$saved.note
    $history = New-Object System.Collections.Generic.List[object]
    foreach ($entry in @($saved.history)) {
        if ($null -eq $entry) { continue }
        [void]$history.Add([pscustomobject]@{
                state     = [string]$entry.state
                changedBy = [string]$entry.changedBy
                changedAt = (ConvertTo-TriageReviewTime $entry.changedAt)
                note      = [string]$entry.note
            })
    }
    $state.history = $history.ToArray()
    return [pscustomobject]$state
}

function Get-TriageReviewRelationRows {
    param($Items)
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($item in @($Items)) {
        if ($null -eq $item) { continue }
        $id = ''
        $why = ''
        if ($item -is [string]) { $id = $item }
        else {
            $id = [string]$item.ticketId
            $why = [string]$item.why
        }
        $id = $id -replace '\D', ''
        if (-not $id) { continue }
        [void]$out.Add([pscustomobject]@{ ticketId = $id; why = $why })
    }
    return $out.ToArray()
}

function New-TriageReviewSummary {
    param([string]$Folder, [string]$TicketId, $Result)
    $checkedAt = ConvertTo-TriageReviewTime $Result.checkedAt
    $queue = Get-TriageReviewState -Folder $Folder -TicketId $TicketId -CheckedAt $checkedAt
    return [pscustomobject]@{
        ticketId    = $TicketId
        summary     = [string]$Result.summary
        company     = [string]$Result.company
        mailbox     = [string]$Result.mailbox
        outcome     = [string]$Result.outcome
        reason      = [string]$Result.reason
        checkedAt   = $checkedAt
        verdict     = $(if ($Result.review) { [string]$Result.review.verdict } else { '' })
        mcpCase     = $(if ($Result.pull) { [string]$Result.pull.mcpCase } else { '' })
        keeperTitle = $(if ($Result.keeper) { [string]$Result.keeper.title } else { '' })
        state       = $queue.state
        changedBy   = $queue.changedBy
        changedAt   = $queue.changedAt
        note        = $queue.note
        linkedTickets      = @(Get-TriageReviewRelationRows $(if ($Result.relations) { $Result.relations.linked }) | ForEach-Object { $_.ticketId })
        recommendedTickets = @(Get-TriageReviewRelationRows $(if ($Result.relations) { $Result.relations.recommended }) | ForEach-Object { $_.ticketId })
        mergeInto          = $(if ($Result.relations) { [string]$Result.relations.mergeInto } else { '' })
        recommendationCount = @(@($Result.recommendations) | Where-Object { $_ -and $_.kind -in @('product', 'pull') }).Count
    }
}

function Get-TriageAppRecommendationPath {
    param([string]$Folder)
    return (Join-Path $Folder 'AppRecommendations.json')
}

function Get-TriageAppRecommendations {
    param([Parameter(Mandatory)][string]$Folder)
    $path = Get-TriageAppRecommendationPath $Folder
    if (-not (Test-Path -LiteralPath $path)) { return @() }
    try {
        $doc = Get-Content -LiteralPath $path -Raw -Encoding utf8 | ConvertFrom-Json
        if ($doc -and $doc.PSObject.Properties['items']) { return @($doc.items) }
    } catch { }
    return @()
}

function Add-TriageAppRecommendations {
    param(
        [Parameter(Mandatory)][string]$Folder,
        [Parameter(Mandatory)][string]$TicketId,
        $Items
    )
    $all = New-Object System.Collections.Generic.List[object]
    $seen = @{}
    foreach ($item in @($Items)) {
        if (-not $item) { continue }
        $kind = [string]$item.kind
        if ($kind -notin @('product', 'pull')) { continue }
        $text = ([string]$item.text).Trim()
        if (-not $text) { continue }
        $key = ('{0}|{1}' -f $TicketId, $text).ToLowerInvariant()
        if ($seen.ContainsKey($key)) { continue }
        $seen[$key] = $true
        $at = [string]$item.at
        if (-not $at) { $at = (Get-Date).ToString('o') }
        [void]$all.Add([pscustomobject]@{ ticketId = $TicketId; at = $at; kind = $kind; text = $text })
    }
    foreach ($old in @(Get-TriageAppRecommendations -Folder $Folder)) {
        if (-not $old) { continue }
        $key = ('{0}|{1}' -f [string]$old.ticketId, [string]$old.text).ToLowerInvariant()
        if ($seen.ContainsKey($key)) { continue }
        $seen[$key] = $true
        [void]$all.Add($old)
        if ($all.Count -ge 100) { break }
    }
    while ($all.Count -gt 100) { $all.RemoveAt($all.Count - 1) }
    $path = Get-TriageAppRecommendationPath $Folder
    @{ items = @($all.ToArray()) } | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $path -Encoding utf8
    return @($all.ToArray())
}

function Get-TriageReviewQueue {
    param(
        [Parameter(Mandatory)][string]$Folder,
        [string]$State = 'all'
    )
    $State = ([string]$State).Trim().ToLowerInvariant()
    if (-not $State) { $State = 'all' }
    if ($State -ne 'all' -and $State -notin $script:ReviewStates) { throw 'The state must be pending, reviewed, dismissed, or all.' }
    $all = New-Object System.Collections.Generic.List[object]
    if (Test-Path -LiteralPath $Folder) {
        foreach ($file in @(Get-ChildItem -LiteralPath $Folder -Filter '*.json' -File)) {
            if ($file.BaseName -notmatch '^\d{1,12}$') { continue }
            $result = Read-TriageReviewJson -Path $file.FullName
            if (-not $result) { continue }
            [void]$all.Add((New-TriageReviewSummary -Folder $Folder -TicketId $file.BaseName -Result $result))
        }
    }
    $counts = [ordered]@{ pending = 0; reviewed = 0; dismissed = 0; all = $all.Count }
    foreach ($item in $all) { $counts[$item.state]++ }
    $items = @($all | Where-Object { $State -eq 'all' -or $_.state -eq $State } |
            Sort-Object -Property @{ Expression = { Get-TriageReviewSortTime $_.checkedAt }; Descending = $true }, @{ Expression = { [long]$_.ticketId }; Descending = $true })
    return [pscustomobject]@{ items = $items; counts = [pscustomobject]$counts; appRecommendations = @(Get-TriageAppRecommendations -Folder $Folder) }
}

# Downloaded and skipped come from the planned pull. Every other catalog log was not collected for this ticket.
function Get-TriageReviewLogGroups {
    param($Result, [object[]]$Catalog)
    $labels = [ordered]@{}
    foreach ($entry in @($Catalog)) {
        if ($null -eq $entry -or -not [string]$entry.Key) { continue }
        $labels[[string]$entry.Key] = $(if ([string]$entry.Label) { [string]$entry.Label } else { [string]$entry.Key })
    }
    $planned = @(ConvertTo-TriageReviewList $(if ($Result.plan) { $Result.plan.logs }))
    $skipped = @()
    $downloaded = @()
    $missed = New-Object System.Collections.Generic.List[object]
    $estimated = $false
    $status = @()
    if ($Result.pull -and $Result.pull.PSObject.Properties['planStatus']) {
        $status = @($Result.pull.planStatus | Where-Object { $_ -and [string]$_.key })
    }
    if ($status.Count) {
        # The pull reports per planned key what came back, so a failed Exchange sign-in is not shown as downloaded.
        $downloaded = @($status | Where-Object { [string]$_.status -eq 'collected' } | ForEach-Object { [string]$_.key })
        $skipped = @($status | Where-Object { [string]$_.status -eq 'skipped' } | ForEach-Object { [string]$_.key })
        foreach ($entry in @($status | Where-Object { [string]$_.status -eq 'not-collected' })) { [void]$missed.Add($entry) }
    }
    elseif ($Result.pull) {
        $skipped = @(ConvertTo-TriageReviewList $Result.pull.skippedLogs)
        $downloaded = @($planned | Where-Object { $skipped -notcontains $_ })
        $estimated = $true
    }
    $missedKeys = @($missed | ForEach-Object { [string]$_.key })
    $known = New-Object System.Collections.Generic.List[string]
    foreach ($key in $labels.Keys) { [void]$known.Add($key) }
    foreach ($key in $planned + $skipped) { if (-not $known.Contains($key)) { [void]$known.Add($key) } }
    $notCollected = @($known | Where-Object { $downloaded -notcontains $_ -and $skipped -notcontains $_ -and $missedKeys -notcontains $_ })
    $label = { param($Key) [pscustomobject]@{ key = $Key; label = $(if ($labels.Contains($Key)) { $labels[$Key] } else { $Key }) } }
    return [pscustomobject]@{
        downloaded   = @($downloaded | ForEach-Object { & $label $_ })
        estimated    = $estimated
        skipped      = @($skipped | ForEach-Object { & $label $_ })
        plannedNotCollected = @($missed | ForEach-Object { $item = & $label ([string]$_.key); $item | Add-Member -NotePropertyName reason -NotePropertyValue ([string]$_.reason) -PassThru })
        notCollected = @($notCollected | ForEach-Object { & $label $_ })
    }
}

function Save-TriageReviewClientNote {
    param(
        [Parameter(Mandatory)][string]$Folder,
        [Parameter(Mandatory)][string]$TicketId,
        [string]$ClientQuestions,
        [string]$TicketText = '',
        [string]$Contact = ''
    )
    $path = Join-Path $Folder ('{0}.json' -f $TicketId)
    $result = Read-TriageReviewJson -Path $path
    if (-not $result) { return }
    $result | Add-Member -NotePropertyName clientQuestions -NotePropertyValue $ClientQuestions -Force
    if ($TicketText.Trim() -and -not ($result.PSObject.Properties['ticketText'] -and [string]$result.ticketText)) {
        $result | Add-Member -NotePropertyName ticketText -NotePropertyValue $TicketText -Force
    }
    if ($Contact.Trim() -and -not ($result.PSObject.Properties['contact'] -and [string]$result.contact)) {
        $result | Add-Member -NotePropertyName contact -NotePropertyValue $Contact -Force
    }
    $result | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $path -Encoding utf8
}

function Get-TriageReviewItem {
    param(
        [Parameter(Mandatory)][string]$Folder,
        [Parameter(Mandatory)][string]$TicketId,
        [object[]]$Catalog = @(),
        [string]$AiSettingsPath = '',
        [switch]$EnsureQuestions
    )
    $id = ConvertTo-TriageReviewTicketId $TicketId
    $result = Read-TriageReviewJson -Path (Join-Path $Folder ('{0}.json' -f $id))
    if (-not $result) { throw ('No watcher result was found for ticket {0}.' -f $id) }
    $checkedAt = ConvertTo-TriageReviewTime $result.checkedAt
    $keeper = $null
    if ($result.keeper) {
        $keeper = [pscustomobject]@{
            status  = [string]$result.keeper.status
            source  = [string]$result.keeper.source
            kind    = [string]$result.keeper.kind
            title   = [string]$result.keeper.title
            hasTotp = [bool]$result.keeper.hasTotp
            reason  = [string]$result.keeper.reason
        }
    }
    $plan = $null
    if ($result.plan) {
        $plan = [pscustomobject]@{ days = $result.plan.days; logs = @(ConvertTo-TriageReviewList $result.plan.logs); note = [string]$result.plan.note }
    }
    $pull = $null
    if ($result.pull) {
        $pull = [pscustomobject]@{
            mcpCase     = [string]$result.pull.mcpCase
            mcpSources  = @(ConvertTo-TriageReviewList $result.pull.mcpSources)
            skippedLogs = @(ConvertTo-TriageReviewList $result.pull.skippedLogs)
            signIns     = $result.pull.signIns
            pullNotes   = @(ConvertTo-TriageReviewList $result.pull.pullNotes)
            signInSources = @(ConvertTo-TriageReviewList $result.pull.signInSources)
            signInNote  = [string]$result.pull.signInNote
            ualSignIns  = $result.pull.ualSignIns
            graphSignIns = $result.pull.graphSignIns
            graphSignInsLicensed = $result.pull.graphSignInsLicensed
            exchangeSignIn = $result.pull.exchangeSignIn
            graphSignIn = $result.pull.graphSignIn
            auditReason = $(if ($result.pull.auditState) { [string]$result.pull.auditState.Reason } else { '' })
        }
    }
    $tenantChanges = @(foreach ($change in @($result.tenantChanges)) {
            if ($change -and [string]$change.command) { [pscustomobject]@{ time = [string]$change.time; command = [string]$change.command } }
        })
    $review = $null
    if ($result.review) {
        $review = [pscustomobject]@{
            verdict    = [string]$result.review.verdict
            repullDays = $result.review.repullDays
            repullLogs = @(ConvertTo-TriageReviewList $result.review.repullLogs)
            text       = [string]$result.review.text
        }
    }
    $labels = [ordered]@{}
    foreach ($entry in @($Catalog)) { if ($entry -and [string]$entry.Key) { $labels[[string]$entry.Key] = [string]$entry.Label } }
    $relations = $null
    if ($result.relations) {
        $relations = [pscustomobject]@{
            linked           = @(Get-TriageReviewRelationRows $result.relations.linked)
            recommended      = @(Get-TriageReviewRelationRows $result.relations.recommended)
            mergeInto        = [string]$result.relations.mergeInto
            manageLink       = [string]$result.relations.manageLink
            manageLinkReason = [string]$result.relations.manageLinkReason
        }
    }
    $item = [pscustomobject]@{
        ticketId  = $id
        summary   = [string]$result.summary
        company   = [string]$result.company
        status    = [string]$result.status
        checkedAt = $checkedAt
        outcome   = [string]$result.outcome
        reason    = [string]$result.reason
        mailbox   = [string]$result.mailbox
        keeper    = $keeper
        plan      = $plan
        pull      = $pull
        tenantChanges = $tenantChanges
        logs      = (Get-TriageReviewLogGroups -Result $result -Catalog $Catalog)
        logLabels = [pscustomobject]$labels
        review    = $review
        relations = $relations
        queue     = (Get-TriageReviewState -Folder $Folder -TicketId $id -CheckedAt $checkedAt)
        manualSignIns = (Get-TriageReviewEntraSignIns -Folder $Folder -TicketId $id)
        clientQuestions = ''
        clientNoteError = ''
        manageUrl = ''
    }
    $clientQuestions = ''
    $clientNoteError = ''
    $hasSavedNote = [bool]$result.PSObject.Properties['clientQuestions']
    if ($hasSavedNote) { $clientQuestions = [string]$result.clientQuestions }
    $opening = ''
    if ($hasSavedNote) { $opening = [string]([regex]::Split($clientQuestions.Trim(), "`r?`n") | Select-Object -First 1) }
    $namelessGreeting = $hasSavedNote -and $opening -match '^(?i)Good (morning|afternoon|evening)\b' -and $opening -notmatch '^(?i)Good (morning|afternoon|evening),\s+[A-Z][A-Za-z''-]+\b'
    # A saved note opens from the result file. Manage and the client-note model run only when the note is missing, or the greeting has no contact name.
    if ($EnsureQuestions -and $AiSettingsPath -and ((-not $hasSavedNote) -or $namelessGreeting)) {
        $ticketText = ''
        $contact = ''
        if ($result.PSObject.Properties['ticketText']) { $ticketText = [string]$result.ticketText }
        if ($result.PSObject.Properties['contact']) { $contact = [string]$result.contact }
        if (-not $contact.Trim() -or (-not $hasSavedNote -and -not $ticketText.Trim())) {
            try {
                Import-Module (Join-Path $PSScriptRoot 'Settings.psm1') -Force -ErrorAction SilentlyContinue
                Import-Module (Join-Path $PSScriptRoot 'ConnectWiseManage.psm1') -Force -ErrorAction SilentlyContinue
                $settings = $null
                if (Get-Command Get-AppSettings -ErrorAction SilentlyContinue) { $settings = Get-AppSettings }
                # Settings imported here stay in this module. The ticket GET only sees them when the object is passed in.
                $fetched = Get-ConnectWiseManageServiceTicketText -TicketId $id -Settings $settings
                if (-not $ticketText.Trim()) { $ticketText = [string]$fetched.TicketContent }
                if (-not $contact.Trim()) { $contact = [string]$fetched.ContactName }
            } catch { }
        }
        if (-not (Get-Command Invoke-TriageClientQuestions -ErrorAction SilentlyContinue)) {
            Import-Module (Join-Path $PSScriptRoot 'EmailTriage.psm1') -ErrorAction SilentlyContinue
        }
        $rewrite = (-not $hasSavedNote) -or (Test-TriageClientNoteNeedsName -Note $clientQuestions -Contact $contact)
        if ($rewrite) {
            try {
                $reviewText = if ($review) { [string]$review.text } else { '' }
                $verdict = if ($review) { [string]$review.verdict } else { '' }
                $clientQuestions = [string](Invoke-TriageClientQuestions -SettingsPath $AiSettingsPath -Company ([string]$result.company) -Summary ([string]$result.summary) -Mailbox ([string]$result.mailbox) -Ticket $ticketText -Review $reviewText -Contact $contact -TicketNumber $id -Verdict $verdict)
                if ($clientQuestions.Trim()) {
                    Save-TriageReviewClientNote -Folder $Folder -TicketId $id -ClientQuestions $clientQuestions -TicketText $ticketText -Contact $contact
                }
            } catch {
                $why = [string]$_.Exception.Message
                $why = $why -replace '(?i)sk-ant-[A-Za-z0-9_\-]+', 'sk-ant-…'
                $why = $why -replace '(?i)sk-[A-Za-z0-9_\-]{8,}', 'sk-…'
                if ($why.Length -gt 300) { $why = $why.Substring(0, 300) }
                $clientNoteError = $why
                $clientQuestions = ''
            }
        }
        elseif ($contact.Trim() -and -not ($result.PSObject.Properties['contact'] -and [string]$result.contact) -and $clientQuestions.Trim()) {
            Save-TriageReviewClientNote -Folder $Folder -TicketId $id -ClientQuestions $clientQuestions -TicketText $ticketText -Contact $contact
        }
    }
    $manageUrl = ''
    try {
        Import-Module (Join-Path $PSScriptRoot 'Settings.psm1') -Force -ErrorAction SilentlyContinue
        Import-Module (Join-Path $PSScriptRoot 'ConnectWiseManage.psm1') -Force -ErrorAction SilentlyContinue
        $apiUrl = ''
        if (Get-Command Get-AppSettings -ErrorAction SilentlyContinue) {
            $apiUrl = [string](Get-AppSettings).ManageApiUrl
        }
        if ($apiUrl.Trim() -and (Get-Command Get-ConnectWiseManageTicketWebUrl -ErrorAction SilentlyContinue)) {
            $manageUrl = Get-ConnectWiseManageTicketWebUrl -ApiUrl $apiUrl -TicketId $id
        }
    } catch { $manageUrl = '' }
    $item.clientQuestions = $clientQuestions
    $item.clientNoteError = $clientNoteError
    $item.manageUrl = $manageUrl
    return $item
}

function Set-TriageReviewState {
    param(
        [Parameter(Mandatory)][string]$Folder,
        [Parameter(Mandatory)][string]$TicketId,
        [Parameter(Mandatory)][string]$State,
        [string]$Note = '',
        [string]$By = '',
        [object[]]$Catalog = @()
    )
    $id = ConvertTo-TriageReviewTicketId $TicketId
    $State = ([string]$State).Trim().ToLowerInvariant()
    if ($State -notin $script:ReviewStates) { throw 'The state must be pending, reviewed, or dismissed.' }
    $result = Read-TriageReviewJson -Path (Join-Path $Folder ('{0}.json' -f $id))
    if (-not $result) { throw ('No watcher result was found for ticket {0}.' -f $id) }
    if (-not $By) { $By = [string]$env:USERNAME }
    $Note = ([string]$Note).Trim()
    if ($Note.Length -gt 2000) { $Note = $Note.Substring(0, 2000) }
    $checkedAt = ConvertTo-TriageReviewTime $result.checkedAt
    $current = Get-TriageReviewState -Folder $Folder -TicketId $id -CheckedAt $checkedAt
    $history = New-Object System.Collections.Generic.List[object]
    foreach ($entry in @($current.history)) { [void]$history.Add($entry) }
    $record = [ordered]@{
        ticketId        = $id
        resultCheckedAt = $checkedAt
        state           = $State
        changedBy       = $By
        changedAt       = (Get-Date).ToString('o')
        note            = $Note
    }
    [void]$history.Add([pscustomobject]@{ state = $State; changedBy = $By; changedAt = $record.changedAt; note = $Note })
    while ($history.Count -gt 20) { $history.RemoveAt(0) }
    $record.history = $history.ToArray()
    $path = Get-TriageReviewStatePath -Folder $Folder -TicketId $id
    $dir = Split-Path -Parent $path
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    [pscustomobject]$record | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $path -Encoding utf8
    return (Get-TriageReviewItem -Folder $Folder -TicketId $id -Catalog $Catalog)
}

function Split-TriageCsvHeader {
    param([string]$Line)
    $names = New-Object System.Collections.Generic.List[string]
    $cur = New-Object System.Text.StringBuilder
    $quoted = $false
    for ($i = 0; $i -lt $Line.Length; $i++) {
        $ch = $Line[$i]
        if ($quoted) {
            if ($ch -eq '"') {
                if (($i + 1) -lt $Line.Length -and $Line[$i + 1] -eq '"') {
                    [void]$cur.Append('"')
                    $i++
                    continue
                }
                $quoted = $false
                continue
            }
            [void]$cur.Append($ch)
            continue
        }
        if ($ch -eq '"') { $quoted = $true; continue }
        if ($ch -eq ',') {
            [void]$names.Add($cur.ToString())
            [void]$cur.Clear()
            continue
        }
        [void]$cur.Append($ch)
    }
    [void]$names.Add($cur.ToString())
    return @($names.ToArray())
}

function Repair-TriageCsvHeaders {
    param([string]$Text)
    $text = $Text.TrimStart([char]0xFEFF).Trim()
    if (-not $text) { return '' }
    $break = [regex]::Match($text, '\r?\n')
    if ($break.Success) {
        $header = $text.Substring(0, $break.Index)
        $rest = $text.Substring($break.Index + $break.Length)
    }
    else {
        $header = $text
        $rest = ''
    }
    $seen = @{}
    $unique = New-Object System.Collections.Generic.List[string]
    foreach ($name in @(Split-TriageCsvHeader -Line $header)) {
        $base = $name
        $n = 2
        while ($seen.ContainsKey($base)) {
            $base = '{0} {1}' -f $name, $n
            $n++
        }
        $seen[$base] = $true
        $escaped = $base.Replace('"', '""')
        if ($escaped -match '[,"\r\n]') { $escaped = '"' + $escaped + '"' }
        [void]$unique.Add($escaped)
    }
    $rebuilt = $unique -join ','
    if ($rest) { return $rebuilt + "`r`n" + $rest }
    return $rebuilt
}

function Get-TriageEntraColumnMap {
    param($Row)
    $map = @{}
    foreach ($name in @($Row.PSObject.Properties.Name)) {
        $key = (([string]$name).ToLowerInvariant() -replace '[^a-z0-9]', '')
        if ($key -and -not $map.ContainsKey($key)) { $map[$key] = [string]$name }
    }
    return $map
}

function Get-TriageEntraField {
    param($Row, $Map, [string[]]$Keys)
    foreach ($key in $Keys) {
        if (-not $Map.ContainsKey($key)) { continue }
        $value = ([string]$Row.($Map[$key])).Trim()
        if ($value) { return $value }
    }
    return ''
}

function Get-TriageReviewEntraSignInPath {
    param([string]$Folder, [string]$TicketId, [string]$Extension)
    return (Join-Path (Join-Path $Folder 'ReviewQueue') ('{0}-entra-signins.{1}' -f $TicketId, $Extension))
}

function Get-TriageReviewEntraSignIns {
    param([string]$Folder, [string]$TicketId)
    $path = Get-TriageReviewEntraSignInPath -Folder $Folder -TicketId $TicketId -Extension 'json'
    if (-not (Test-Path -LiteralPath $path)) { return $null }
    try {
        $saved = Get-Content -LiteralPath $path -Raw -Encoding utf8 | ConvertFrom-Json
        if ($saved -and $saved.PSObject.Properties['rows']) {
            $saved.rows = @($saved.rows)
        }
        return $saved
    } catch { return $null }
}

function Import-TriageReviewEntraSignIns {
    param(
        [Parameter(Mandatory)][string]$Folder,
        [Parameter(Mandatory)][string]$TicketId,
        [Parameter(Mandatory)][AllowEmptyString()][string]$Csv,
        [string]$FileName = ''
    )
    $id = ConvertTo-TriageReviewTicketId $TicketId
    if (-not (Test-Path -LiteralPath (Join-Path $Folder ('{0}.json' -f $id)))) {
        throw ('No watcher result was found for ticket {0}.' -f $id)
    }
    if ($Csv.Length -gt 8000000) {
        throw 'The CSV is larger than 8 MB. Download a shorter Entra sign-in window and upload that file.'
    }
    $parsedText = Repair-TriageCsvHeaders -Text $Csv
    $table = @()
    if ($parsedText.Trim()) {
        $table = @($parsedText | ConvertFrom-Csv)
    }
    $rows = New-Object System.Collections.Generic.List[object]
    $recognized = $false
    foreach ($record in $table) {
        if (-not $record) { continue }
        $map = Get-TriageEntraColumnMap -Row $record
        $userKey = @($map.Keys | Where-Object { $_ -in @('username', 'userprincipalname', 'user') })
        $whenKey = @($map.Keys | Where-Object { $_ -in @('dateutc', 'date', 'createddatetime') })
        if ($userKey.Count -and $whenKey.Count) { $recognized = $true }
        if (-not $recognized) { continue }
        $user = Get-TriageEntraField -Row $record -Map $map -Keys @('username', 'userprincipalname', 'user')
        $created = Get-TriageEntraField -Row $record -Map $map -Keys @('dateutc', 'date', 'createddatetime')
        $app = Get-TriageEntraField -Row $record -Map $map -Keys @('application', 'appdisplayname')
        $ip = Get-TriageEntraField -Row $record -Map $map -Keys @('ipaddress')
        $location = Get-TriageEntraField -Row $record -Map $map -Keys @('location')
        $status = Get-TriageEntraField -Row $record -Map $map -Keys @('status')
        $errorCode = Get-TriageEntraField -Row $record -Map $map -Keys @('signinerrorcode', 'errorcode')
        if (-not $status -and $errorCode -eq '0') { $status = 'Success' }
        elseif (-not $status -and $errorCode) { $status = "Failure ($errorCode)" }
        elseif ($status -eq 'Failure' -and $errorCode -and $errorCode -ne '0') { $status = "Failure ($errorCode)" }
        if (-not ($user -or $created -or $ip -or $app)) { continue }
        [void]$rows.Add([pscustomobject]@{
            created  = $created
            user     = $user
            app      = $app
            ip       = $ip
            location = $location
            status   = $status
        })
    }
    if (-not $recognized -or $rows.Count -eq 0) {
        throw 'This file is not an Entra sign-in log. Download the sign-in logs from the Entra portal as a CSV.'
    }
    $safeName = [System.IO.Path]::GetFileName(([string]$FileName).Trim())
    $safeName = $safeName -replace '[^\w.\- ]', ''
    if (-not $safeName -or $safeName -eq '.' -or $safeName -eq '..') { $safeName = 'entra-signins.csv' }
    if ($safeName.Length -gt 80) { $safeName = $safeName.Substring(0, 80) }
    $dir = Join-Path $Folder 'ReviewQueue'
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    $csvPath = Get-TriageReviewEntraSignInPath -Folder $Folder -TicketId $id -Extension 'csv'
    $jsonPath = Get-TriageReviewEntraSignInPath -Folder $Folder -TicketId $id -Extension 'json'
    Set-Content -LiteralPath $csvPath -Value $Csv -Encoding utf8
    $summary = [pscustomobject]@{
        fileName   = $safeName
        uploadedAt = (Get-Date).ToString('o')
        count      = $rows.Count
        rows       = @($rows | Select-Object -First 40)
    }
    $summary | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $jsonPath -Encoding utf8
    return $summary
}

Export-ModuleMember -Function ConvertTo-TriageReviewTicketId, Get-TriageReviewState, Get-TriageReviewQueue, Get-TriageReviewItem, Set-TriageReviewState, Get-TriageAppRecommendations, Add-TriageAppRecommendations, Import-TriageReviewEntraSignIns
