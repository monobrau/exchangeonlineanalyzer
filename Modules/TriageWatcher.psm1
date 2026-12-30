# Watches the Security board and runs the Keeper planned log pull for new Microsoft 365 or email tickets.
# Manage is read only here: tickets are listed and read, never claimed, assigned, moved, or posted to.

# Security board statuses from Manage. Full-string match only.
$script:WatcherStatuses = @(
    'New - Save 1st to send user Ticket Information',
    'Dispatch'
)
$script:WatcherM365 = '(?i)microsoft 365|office ?365|\bo365\b|\bm365\b|\bentra\b|azure ?ad|exchange|outlook|sharepoint|onedrive|mailbox|e-?mail|phish|inbox rule|mail ?forward|\bbec\b|impossible travel'
$script:WatcherSpam = '(?i)spam|quarantin|\bjunk\b|safe ?sender|allow ?list|block ?list|whitelist|blacklist|release (request|message|email)'
$script:WatcherMalware = '(?i)sentinel\s*one|\bransomware\b|\bmalware\b|\bedr\b'
$script:WatcherIntegrationContext = '(?i)\bsiem\b|\bo365\b|office\s*365|microsoft\s*365|\bm365\b'
$script:WatcherUserIncident = '(?i)impossible travel|anomalous (?:login|sign-?in)|conditional access|sign-?in block|blocked sign-?in|new geolocation'
$script:WatcherIntegrationHealth = '(?i)no successful authentication(?: in \d+\s*hours)?|no events?(?:\s+(?!received\b)\w+){0,6}\s+received|expired (?:client )?secret|expired key|(?:integration|monitoring) degrad|connector\s+(?:stopped|silent|offline)|logging(?:\s+is)?\s+silent|logs?\s+(?:are\s+)?silent|no logs?\s+received|ingestion\s+stopped|disable logging|soc migration'
$script:WatcherM365Threat = '(?i)anomalous (?:login|sign-?in)|brute force|impossible travel|conditional access|\bitdr\b|unexpected (?:vpn|country)|inbox rule|mail ?forward|phish|spoof|impersonat|business email compromise|\bbec\b|suspicious sign-?in|suspicious (?:e-?mail|message|mail)|malicious (?:e-?mail|message|link)'
$script:WatcherEndpoint = '(?i)sentinel\s*one|huntress|\bransomware\b|\bmalware\b|\bedr\b|suspicious file'
$script:WatcherAnalysisHeading = 'Triage analysis'
$script:WatcherConclusions = @('False positive', 'True positive', 'Authorized activity', 'Next steps')
# Vendor questionnaires, SOC 2 documentation requests, and compliance discussions or meetings.
# A bare "compliance" word is not this class, so a Huntress, ransomware, phishing, or sign-in alert stays in the pass.
$script:WatcherVendorOrCompliance = '(?i)\bvendor(?:\s+security)?\s+questionnaires?\b|\bsoc\s*2\s+documentation\b|\bcompliance\s+(?:discussions?|meetings?)\b'
$script:IntegrationReason = 'This is an integration check. A person should look for an expired secret, a broken connector, or logging that should be turned off after a SOC migration.'
$script:WatcherSocDomains = '(^|\.)(perchsecurity\.com|connectwise\.com|connectwise\.net|myconnectwise\.net|barracuda\.com|barracudanetworks\.com|barracudamsp\.com|huntress\.io|huntress\.com)$'

function Get-TriageWatcherFolder {
    param([string]$Root = '')
    if ([string]::IsNullOrWhiteSpace($Root)) {
        $docs = [Environment]::GetFolderPath('MyDocuments')
        if ([string]::IsNullOrWhiteSpace($docs)) {
            $homeDir = [string]$env:HOME
            if ([string]::IsNullOrWhiteSpace($homeDir)) { $homeDir = '/var/lib/exchangeonlineanalyzer' }
            $docs = Join-Path $homeDir 'Documents'
        }
        $Root = Join-Path (Join-Path (Join-Path $docs 'ExchangeOnlineAnalyzer') 'SecurityInvestigation') 'TicketWatcher'
    }
    if (-not (Test-Path -LiteralPath $Root)) { New-Item -ItemType Directory -Path $Root -Force | Out-Null }
    return $Root
}

function Get-TriageWatcherValue {
    param($Obj, [string[]]$Names)
    if ($null -eq $Obj) { return $null }
    foreach ($name in $Names) {
        if ($Obj -is [System.Collections.IDictionary]) {
            if ($Obj.Contains($name)) { return $Obj[$name] }
            continue
        }
        $prop = $Obj.PSObject.Properties[$name]
        if ($prop) { return $prop.Value }
    }
    return $null
}

function Test-TriageWatcherTicket {
    param($Row)
    $statusName = ([string](Get-TriageWatcherValue $Row @('status'))).Trim()
    $allowed = $false
    foreach ($name in $script:WatcherStatuses) {
        if ([string]::Equals($statusName, $name, [StringComparison]::Ordinal)) { $allowed = $true; break }
    }
    if (-not $allowed) { return 'not New or Dispatch' }
    return ''
}

function Test-TriageWatcherVendorOrCompliance {
    param([string]$Text)
    return [bool]([string]$Text -match $script:WatcherVendorOrCompliance)
}

function Get-TriageWatcherNamedText {
    param($Value)
    if ($null -eq $Value) { return '' }
    if ($Value -is [string] -or $Value -is [ValueType]) { return ([string]$Value).Trim() }
    return ([string](Get-TriageWatcherValue $Value @('name', 'Name'))).Trim()
}

# R-Vulnerability Scan & Report is the summary the Security board already hides.
# Vulnerability remediation is the patching class, not an incident that merely mentions a CVE.
function Test-TriageWatcherVulnerabilityWork {
    param($Row)
    foreach ($name in @('summary', 'type', 'subType', 'subtype', 'item', 'itemName')) {
        $text = Get-TriageWatcherNamedText (Get-TriageWatcherValue $Row @($name))
        if (-not $text) { continue }
        if ([string]::Equals($text, 'R-Vulnerability Scan & Report', [StringComparison]::OrdinalIgnoreCase)) { return $true }
        if ($text -match '(?i)^vulnerability remediation\b') { return $true }
        if ($text -match '(?i)^vulnerability:\s*.*\b(?:updat(?:e|es|ing)|patches|patching|windows server|windows 10|microsoft 365 apps|email dns|visual c\+\+)') { return $true }
    }
    return $false
}

function Remove-TriageWatcherBoardTicket {
    param($Board, [string]$TicketId)
    $id = ([string]$TicketId -replace '\D', '')
    if (-not $id -or $null -eq $Board) { return }
    for ($i = $Board.Count - 1; $i -ge 0; $i--) {
        $oid = ([string](Get-TriageWatcherValue $Board[$i] @('id')) -replace '\D', '')
        if ($oid -eq $id) { $Board.RemoveAt($i) }
    }
}

function Test-TriageWatcherOwnerText {
    param([string]$Value)
    $text = ([string]$Value).Trim()
    if (-not $text) { return $false }
    if ($text -eq '0') { return $false }
    if ([string]::Equals($text, 'No owner', [StringComparison]::OrdinalIgnoreCase)) { return $false }
    return $true
}

# Queue rows store ConnectWise owner.identifier in owner. A blank identifier, a missing owner, or id 0 is unowned.
function Test-TriageWatcherHasOwner {
    param($Row)
    foreach ($name in @('ownerId', 'OwnerId', 'ownerIdentifier', 'OwnerIdentifier', 'ownerName', 'OwnerName')) {
        $value = Get-TriageWatcherValue $Row @($name)
        if ($null -ne $value -and (Test-TriageWatcherOwnerText ([string]$value))) { return $true }
    }
    $owner = Get-TriageWatcherValue $Row @('owner', 'Owner')
    if ($null -eq $owner) { return $false }
    if ($owner -is [string] -or $owner -is [ValueType]) {
        return (Test-TriageWatcherOwnerText ([string]$owner))
    }
    foreach ($name in @('id', 'Id', 'identifier', 'Identifier', 'name', 'Name')) {
        $value = Get-TriageWatcherValue $owner @($name)
        if ($null -ne $value -and (Test-TriageWatcherOwnerText ([string]$value))) { return $true }
    }
    return $false
}

function Test-TriageWatcherNamedTicket {
    param($Row, [string[]]$NamedIds)
    $id = ([string](Get-TriageWatcherValue $Row @('id')) -replace '\D', '')
    if (-not $id) { return $false }
    $named = $false
    foreach ($item in @($NamedIds)) {
        if (([string]$item -replace '\D', '') -eq $id) { $named = $true; break }
    }
    if (-not $named) { return $false }
    $status = ([string](Get-TriageWatcherValue $Row @('status'))).Trim()
    if ($status -eq 'In Progress') { return $true }
    return (Test-TriageWatcherTicket -Row $Row) -eq ''
}

function Test-TriageWatcherIntegrationHealth {
    param([string]$Text)
    $text = [string]$Text
    if ($text -match $script:WatcherUserIncident) { return $false }
    return [bool]($text -match $script:WatcherIntegrationHealth)
}

function Test-TriageWatcherM365Threat {
    param([string]$Text)
    return [bool]([string]$Text -match $script:WatcherM365Threat)
}

function Test-TriageWatcherEndpointAlert {
    param([string]$Text)
    return [bool]([string]$Text -match $script:WatcherEndpoint)
}

function Test-TriageWatcherSuspiciousFiles {
    param([string]$Text)
    return [bool]([string]$Text -match '(?i)suspicious files|pictures or videos folder|barracuda[^\r\n]{0,80}suspicious file')
}

function Get-TriageWatcherHosts {
    param([string]$Text)
    $found = New-Object System.Collections.Generic.List[string]
    foreach ($match in [regex]::Matches([string]$Text, '\b([A-Za-z]{2,}[A-Za-z0-9]*-[A-Za-z0-9-]{1,})\b')) {
        $name = $match.Groups[1].Value
        if ($name -notmatch '\d') { continue }
        $key = $name.ToLowerInvariant()
        if (-not $found.Contains($key)) { [void]$found.Add($key) }
    }
    return $found.ToArray()
}

function Get-TriageWatcherAlertFamily {
    param([string]$Text)
    $text = [string]$Text
    if ($text -match '(?i)suspicious files|pictures or videos folder') { return 'suspicious-files' }
    if ($text -match '(?i)\bransomware\b') { return 'ransomware' }
    if ($text -match '(?i)distributed brute force|\bbrute force\b') { return 'brute-force' }
    if ($text -match '(?i)anomalous (?:login|sign-?in)') { return 'anomalous-login' }
    if ($text -match '(?i)impossible travel') { return 'impossible-travel' }
    if ($text -match '(?i)conditional access') { return 'conditional-access' }
    if ($text -match '(?i)unexpected (?:vpn|country)|\bitdr\b') { return 'itdr-location' }
    if ($text -match '(?i)\bphish') { return 'phishing' }
    if ($text -match '(?i)spoof') { return 'spoofing' }
    if ($text -match '(?i)impersonat') { return 'impersonation' }
    if ($text -match '(?i)suspicious (?:e-?mail|message|mail)') { return 'suspicious-email' }
    if ($text -match '(?i)\bcwmdrs\b|connectwise\s*mdr') { return 'cwmdr' }
    if ($text -match '(?i)huntress') { return 'huntress' }
    if ($text -match '(?i)sentinel\s*one') { return 'sentinelone' }
    if ($text -match '(?i)\bmalware\b') { return 'malware' }
    if ($text -match '(?i)\bedr\b') { return 'edr' }
    if (Test-TriageWatcherIntegrationHealth -Text $text) { return 'integration-health' }
    return ''
}

function Get-TriageWatcherAlertSignature {
    param([string]$Summary, [string]$Detail)
    $summary = [string]$Summary
    $detail = if ([string]$Detail) { [string]$Detail } else { $summary }
    $family = Get-TriageWatcherAlertFamily -Text $summary
    if (-not $family) { $family = Get-TriageWatcherAlertFamily -Text $detail }
    $hostScoped = @('ransomware', 'cwmdr', 'huntress', 'sentinelone', 'malware', 'edr')
    if ($family -and ($hostScoped -contains $family)) {
        $hosts = @(Get-TriageWatcherHosts -Text $detail)
        if (-not $hosts.Count) { $hosts = @(Get-TriageWatcherHosts -Text $summary) }
        if ($hosts.Count) { return ('{0}|{1}' -f $family, $hosts[0]) }
        return $family
    }
    if ($family) { return $family }
    $slug = ($summary -replace '(?i)^\s*\[\d+\]\s*', '' -replace '\s+', ' ').Trim().ToLowerInvariant()
    if ($slug.Length -gt 80) { $slug = $slug.Substring(0, 80).Trim() }
    if (-not $slug) { return '' }
    return ('general|{0}' -f $slug)
}

function Get-TriageWatcherSignatureLabel {
    param([string]$Signature)
    $signature = [string]$Signature
    $names = @{
        'suspicious-files'   = 'Suspicious Files in Pictures or Videos Folder'
        'brute-force'        = 'brute force'
        'anomalous-login'    = 'anomalous login'
        'impossible-travel'  = 'impossible travel'
        'conditional-access' = 'conditional access'
        'itdr-location'      = 'ITDR unexpected location'
        'phishing'           = 'phishing'
        'spoofing'           = 'spoofing'
        'impersonation'      = 'impersonation'
        'suspicious-email'   = 'suspicious email'
        'integration-health' = 'integration health'
        'ransomware'         = 'ransomware'
        'cwmdr'              = 'ConnectWise MDR'
        'huntress'           = 'Huntress'
        'sentinelone'        = 'SentinelOne'
        'malware'            = 'malware'
        'edr'                = 'EDR'
    }
    if ($signature -match '^([^|]+)\|(.+)$') {
        $family = $Matches[1]
        $base = if ($names.ContainsKey($family)) { $names[$family] } else { $family }
        return ('{0} on {1}' -f $base, $Matches[2])
    }
    if ($signature -like 'general|*') { return $signature.Substring(8) }
    if ($names.ContainsKey($signature)) { return $names[$signature] }
    return $signature
}

function Get-TriageWatcherWindowsUsers {
    param([string]$Text)
    $found = New-Object System.Collections.Generic.List[string]
    $skip = '^(?i)(public|default|default user|all users|defaultaccount|system|localservice|networkservice)$'
    foreach ($match in [regex]::Matches([string]$Text, '(?i)\b([A-Za-z][A-Za-z0-9._-]{0,15})\\([A-Za-z][A-Za-z0-9._-]{1,20})\b')) {
        $domain = $match.Groups[1].Value
        $user = $match.Groups[2].Value
        if ($domain.Length -eq 1) { continue }
        if ($user.EndsWith('$')) { continue }
        if ($user -match $skip) { continue }
        $key = ('{0}\{1}' -f $domain, $user).ToLowerInvariant()
        if (-not $found.Contains($key)) { [void]$found.Add($key) }
    }
    foreach ($match in [regex]::Matches([string]$Text, '(?i)(?:windows user|user name|username|sam account name)\s*[:=]\s*([A-Za-z][A-Za-z0-9._\\-]{1,40})')) {
        $user = $match.Groups[1].Value.Trim().TrimEnd('.', ',', ';')
        if ($user -match $skip) { continue }
        $key = $user.ToLowerInvariant()
        if (-not $found.Contains($key)) { [void]$found.Add($key) }
    }
    foreach ($match in [regex]::Matches([string]$Text, '(?i)[A-Za-z]:\\Users\\([^\\]+)')) {
        $user = $match.Groups[1].Value.Trim()
        if ($user -match $skip) { continue }
        if ($user -match '[^A-Za-z0-9._-]') { continue }
        $key = $user.ToLowerInvariant()
        if (-not $found.Contains($key)) { [void]$found.Add($key) }
    }
    return $found.ToArray()
}

function Get-TriageWatcherSuspiciousFileAccounts {
    param([string]$Text)
    $found = New-Object System.Collections.Generic.List[string]
    foreach ($addr in @(Get-TriageWatcherMailboxes -Text $Text)) {
        if (-not $found.Contains($addr)) { [void]$found.Add($addr) }
    }
    $emails = New-Object System.Collections.Generic.List[string]
    foreach ($match in [regex]::Matches([string]$Text, '(?i)\b[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}\b')) {
        $addr = $match.Value.ToLowerInvariant()
        if ($addr.Split('@')[1] -match $script:WatcherSocDomains) { continue }
        if (-not $emails.Contains($addr)) { [void]$emails.Add($addr) }
    }
    foreach ($user in @(Get-TriageWatcherWindowsUsers -Text $Text)) {
        $sam = $user.Split('\')[-1].ToLowerInvariant()
        if ($sam -match '@') {
            if (($sam.Split('@')[1] -notmatch $script:WatcherSocDomains) -and -not $found.Contains($sam)) { [void]$found.Add($sam) }
            continue
        }
        foreach ($addr in $emails) {
            if (($addr.Split('@')[0] -eq $sam) -and -not $found.Contains($addr)) { [void]$found.Add($addr) }
        }
    }
    return $found.ToArray()
}

function New-TriageWatcherRelations {
    param(
        [string]$TicketId,
        [string]$Company,
        [string]$Summary,
        [string]$Detail,
        [object[]]$Board
    )
    $linked = New-Object System.Collections.Generic.List[object]
    $recommended = New-Object System.Collections.Generic.List[object]
    $mine = Get-TriageWatcherAlertSignature -Summary $Summary -Detail $Detail
    $myLabel = Get-TriageWatcherSignatureLabel -Signature $mine
    $companyKey = ([string]$Company).Trim().ToLowerInvariant()
    foreach ($other in @($Board)) {
        $oid = ([string](Get-TriageWatcherValue $other @('id', 'ticketId')) -replace '\D', '')
        if (-not $oid -or $oid -eq $TicketId) { continue }
        $ocompany = ([string](Get-TriageWatcherValue $other @('company'))).Trim()
        if (-not $companyKey -or $companyKey -ne $ocompany.ToLowerInvariant()) { continue }
        $osummary = [string](Get-TriageWatcherValue $other @('summary'))
        $odetail = [string](Get-TriageWatcherValue $other @('text', 'detail'))
        if (-not $odetail) { $odetail = $osummary }
        if (Test-TriageWatcherVendorOrCompliance -Text ('{0} {1}' -f $osummary, $odetail)) { continue }
        if (Test-TriageWatcherVulnerabilityWork -Row $other) { continue }
        $osig = Get-TriageWatcherAlertSignature -Summary $osummary -Detail $odetail
        if ($mine -and $osig -eq $mine) {
            [void]$linked.Add([pscustomobject]@{
                    ticketId = $oid
                    why      = ('They share {0} and the same alert, {1}.' -f $Company.Trim(), $myLabel)
                })
        }
        else {
            $otherLabel = Get-TriageWatcherSignatureLabel -Signature $osig
            [void]$recommended.Add([pscustomobject]@{
                    ticketId = $oid
                    why      = ('Same company, but the alerts differ ({0} and {1}). This is a recommendation, not a link.' -f $myLabel, $otherLabel)
                })
        }
    }
    $mergeInto = ''
    $manageLink = ''
    $manageLinkReason = ''
    if ($linked.Count) {
        $ids = New-Object System.Collections.Generic.List[string]
        [void]$ids.Add($TicketId)
        foreach ($item in $linked) { [void]$ids.Add([string]$item.ticketId) }
        $mergeInto = [string](@($ids) | Sort-Object { [long]$_ } | Select-Object -First 1)
        $manageLink = 'unavailable'
        $manageLinkReason = 'Manage can read a parent ticket, but this app has no non-destructive link or group call. The tickets are linked in this review only.'
    }
    return [pscustomobject]@{
        linked            = $linked.ToArray()
        recommended       = $recommended.ToArray()
        mergeInto         = $mergeInto
        manageLink        = $manageLink
        manageLinkReason  = $manageLinkReason
    }
}

function Add-TriageWatcherRelationText {
    param([string]$Text, $Relations)
    $linked = @(Get-TriageWatcherValue $Relations @('linked'))
    $recommended = @(Get-TriageWatcherValue $Relations @('recommended'))
    $bits = New-Object System.Collections.Generic.List[string]
    if ($linked.Count -and $linked[0]) {
        $ids = (@($linked | ForEach-Object { [string](Get-TriageWatcherValue $_ @('ticketId')) } | Where-Object { $_ }) -join ', ')
        $why = [string](Get-TriageWatcherValue $linked[0] @('why'))
        $limit = [string](Get-TriageWatcherValue $Relations @('manageLinkReason'))
        [void]$bits.Add(('Linked tickets: {0}. {1} {2}' -f $ids, $why, $limit).Trim())
    }
    if ($recommended.Count -and $recommended[0]) {
        $ids = (@($recommended | ForEach-Object { [string](Get-TriageWatcherValue $_ @('ticketId')) } | Where-Object { $_ }) -join ', ')
        [void]$bits.Add(('Recommended only: {0}. Same company, but the alerts differ. This is a recommendation, not a link.' -f $ids))
    }
    $analysis = ($bits -join ' ').Trim()
    $merge = ''
    $mergeInto = [string](Get-TriageWatcherValue $Relations @('mergeInto'))
    if ($mergeInto) { $merge = ('Merge the duplicates into {0}, the oldest open ticket, and keep that ticket.' -f $mergeInto) }
    if (-not $analysis -and -not $merge) { return [string]$Text }
    $text = [string]$Text
    if (-not $text.Trim()) {
        $detail = if ($merge) { $merge } else { 'A person can compare these tickets. This check does not merge them.' }
        return (Format-TriageWatcherInvestigation -Analysis $analysis -Conclusion 'Next steps' -Detail $detail)
    }
    $inserted = $false
    if ($analysis) {
        foreach ($label in $script:WatcherConclusions) {
            $pattern = '(?m)^' + [regex]::Escape($label) + '\s*$'
            $found = [regex]::Match($text, $pattern)
            if ($found.Success) {
                $text = $text.Substring(0, $found.Index) + $analysis + "`r`n`r`n" + $text.Substring($found.Index)
                $inserted = $true
                break
            }
        }
        if (-not $inserted) { $text = $text.Trim() + "`r`n`r`n" + $analysis }
    }
    if ($merge) { $text = $text.TrimEnd() + "`r`n" + $merge }
    return $text
}

function Set-TriageWatcherResultRelations {
    param($Result, [object[]]$Board)
    if ($null -eq $Result) { return $null }
    $id = ([string](Get-TriageWatcherValue $Result @('ticketId')) -replace '\D', '')
    $summary = [string](Get-TriageWatcherValue $Result @('summary'))
    $company = [string](Get-TriageWatcherValue $Result @('company'))
    $detail = $summary
    foreach ($item in @($Board)) {
        $oid = ([string](Get-TriageWatcherValue $item @('id')) -replace '\D', '')
        if ($oid -eq $id) {
            $boardText = [string](Get-TriageWatcherValue $item @('text'))
            if ($boardText) { $detail = $boardText }
            break
        }
    }
    $relations = New-TriageWatcherRelations -TicketId $id -Company $company -Summary $summary -Detail $detail -Board $Board
    $linkedCount = @(@(Get-TriageWatcherValue $relations @('linked')) | Where-Object { $_ }).Count
    $recommendedCount = @(@(Get-TriageWatcherValue $relations @('recommended')) | Where-Object { $_ }).Count
    if ($linkedCount -or $recommendedCount) {
        $review = Get-TriageWatcherValue $Result @('review')
        $text = if ($review) { [string](Get-TriageWatcherValue $review @('text')) } else { '' }
        $updated = Add-TriageWatcherRelationText -Text $text -Relations $relations
        if ($review) {
            if ($review -is [System.Collections.IDictionary]) { $review['text'] = $updated }
            else { $review.text = $updated }
        }
        else {
            $review = [pscustomobject]@{ verdict = 'Next steps'; repullDays = 0; repullLogs = @(); text = $updated }
            if ($Result -is [System.Collections.IDictionary]) { $Result['review'] = $review }
            else { $Result | Add-Member -NotePropertyName review -NotePropertyValue $review -Force }
        }
    }
    if ($Result -is [System.Collections.IDictionary]) { $Result['relations'] = $relations }
    else { $Result | Add-Member -NotePropertyName relations -NotePropertyValue $relations -Force }
    return $Result
}

function Test-TriageWatcherPlanNeedsMicrosoft {
    param($Logs)
    $known = @{
        IncludeMessageTrace = $true; IncludeUnifiedAuditLogs = $true; IncludeSignInLogs = $true
        IncludeSecurityAlerts = $true; IncludeDLPViolations = $true; IncludeSharePointActivity = $true
        IncludeSharePointSharing = $true; IncludeAnonymousSharePointSharing = $true
        IncludeSharePointFileSharingLinks = $true; IncludeOneDriveActivity = $true
        IncludeSharePointOneDriveFileActions = $true; IncludeAppRegistrations = $true
        IncludeInboxRules = $true; IncludeMailboxForwarding = $true; IncludeMfaCoverage = $true
        IncludeConditionalAccessPolicies = $true; IncludeAuditLogs = $true
        trace = $true; ual = $true; sharing = $true; files = $true; dlp = $true; alerts = $true
        signins = $true; apps = $true; rules = $true; forwarding = $true; ualsignins = $true
    }
    foreach ($log in @(ConvertTo-TriageWatcherList $Logs)) {
        if ($known.ContainsKey($log)) { return $true }
    }
    return $false
}

function Get-TriageWatcherConclusionLabel {
    param([string]$Text, [string]$Verdict)
    $best = ''
    $bestAt = [int]::MaxValue
    foreach ($label in $script:WatcherConclusions) {
        $found = [regex]::Match([string]$Text, ('(?m)^' + [regex]::Escape($label) + '\s*$'))
        if ($found.Success -and $found.Index -lt $bestAt) {
            $best = $label
            $bestAt = $found.Index
        }
    }
    if ($best) { return $best }
    $source = '{0} {1}' -f $Verdict, ([regex]::Match([string]$Text, '(?im)^\s*VERDICT:\s*.+$').Value)
    if ($source -match '(?i)false positive') { return 'False positive' }
    if ($source -match '(?i)true positive') { return 'True positive' }
    if ($source -match '(?i)authorized activity') { return 'Authorized activity' }
    return 'Next steps'
}

function Format-TriageWatcherInvestigation {
    param(
        [string]$Analysis,
        [string]$Conclusion = 'Next steps',
        [string]$Detail = '',
        [string]$NextSteps = ''
    )
    if ($NextSteps -and -not $Detail) { $Detail = $NextSteps }
    if ($script:WatcherConclusions -notcontains $Conclusion) { $Conclusion = 'Next steps' }
    $analysis = ([string]$Analysis).Trim()
    $detail = ([string]$Detail).Trim()
    if (-not $analysis) { $analysis = 'The ticket text did not produce an analysis.' }
    if (-not $detail) {
        $detail = if ($Conclusion -eq 'Next steps') { 'A person should read the ticket and fill in the next steps.' } else { 'The investigation reached this conclusion from the evidence above.' }
    }
    return ("{0}`r`n{1}`r`n`r`n{2}`r`n{3}" -f $script:WatcherAnalysisHeading, $analysis, $Conclusion, $detail)
}

function Test-TriageWatcherInvestigationText {
    param([string]$Text)
    $text = [string]$Text
    $analysis = '(?m)^' + [regex]::Escape($script:WatcherAnalysisHeading) + '\s*$'
    if ($text -notmatch $analysis) { return $false }
    $count = 0
    foreach ($label in $script:WatcherConclusions) {
        $count += [regex]::Matches($text, ('(?m)^' + [regex]::Escape($label) + '\s*$')).Count
    }
    return ($count -eq 1)
}

function ConvertTo-TriageWatcherFinishedNote {
    param([string]$Text, [string]$Verdict, [string]$FallbackDetail)
    $text = ([string]$Text).Trim()
    if (Test-TriageWatcherInvestigationText $text) {
        return [pscustomobject]@{ Text = $text; Label = (Get-TriageWatcherConclusionLabel -Text $text -Verdict '') }
    }
    $label = Get-TriageWatcherConclusionLabel -Text $text -Verdict $Verdict
    $analysis = [regex]::Replace($text, '(?im)^\s*VERDICT:\s*.+\s*$', '').Trim()
    if (-not $analysis) { $analysis = 'The review did not separate an analysis.' }
    $detail = [string]$FallbackDetail
    if (-not $detail.Trim()) {
        $detail = if ($label -eq 'Next steps') { 'A person should read the ticket and fill in the next steps.' } else { 'The investigation reached this conclusion from the evidence in the analysis.' }
    }
    return [pscustomobject]@{
        Text  = (Format-TriageWatcherInvestigation -Analysis $analysis -Conclusion $label -Detail $detail)
        Label = $label
    }
}

function ConvertTo-TriageWatcherRedactedText {
    param([string]$Text)
    $text = [string]$Text
    $text = [regex]::Replace($text, '(?i)\bsk-[A-Za-z0-9_-]{6,}\b', '[redacted]')
    $text = [regex]::Replace($text, '(?i)bearer\s+\S+', 'bearer [redacted]')
    $text = [regex]::Replace($text, '(?i)(api[_-]?key|token|password|secret)\s*[:=]\s*\S+', '$1 [redacted]')
    $text = [regex]::Replace($text, '(?i)[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}', '[redacted]')
    $text = $text.Trim()
    if ($text.Length -gt 500) { $text = $text.Substring(0, 500).Trim() }
    if (-not $text) { $text = 'The review did not run.' }
    return $text
}

function New-TriageWatcherGeneralRecord {
    param($Row, [string]$Company, [string]$Text, [string]$Verdict, [string]$Reason)
    $id = ([string](Get-TriageWatcherValue $Row @('id')) -replace '\D', '')
    [pscustomobject]@{
        ticketId      = $id
        summary       = [string](Get-TriageWatcherValue $Row @('summary'))
        company       = $Company
        status        = [string](Get-TriageWatcherValue $Row @('status'))
        checkedAt     = (Get-Date).ToString('o')
        outcome       = 'general'
        reason        = $(if ($Reason) { $Reason } else { 'General investigation' })
        mailbox       = ''
        keeper        = $null
        plan          = $null
        pull          = $null
        review        = [pscustomobject]@{ verdict = $Verdict; repullDays = 0; repullLogs = @(); text = $Text }
        tenantChanges = @()
    }
}

function Invoke-TriageWatcherGeneral {
    param($Row, $Ticket, $Steps, $OnStatus)
    $id = ([string](Get-TriageWatcherValue $Row @('id')) -replace '\D', '')
    $summary = [string](Get-TriageWatcherValue $Row @('summary'))
    $content = [string](Get-TriageWatcherValue $Ticket @('TicketContent', 'ticketContent'))
    if (-not $content.Trim()) { $content = $summary }
    $company = [string](Get-TriageWatcherValue $Ticket @('CompanyName', 'companyName'))
    if (-not $company) { $company = [string](Get-TriageWatcherValue $Row @('company')) }
    if ($OnStatus) { & $OnStatus ('Ticket {0}: general investigation.' -f $id) }
    $fallbackSteps = 'A person should read the ticket and fill in the next steps.'
    try {
        $facts = [ordered]@{
            generalInvestigation = $true
            ticketNumber         = $id
            ticket               = $content
            summary              = $summary
            company              = $company
            mailbox              = ''
            useMcpLogs           = $false
        }
        $inventoryContact = [string](Get-TriageWatcherValue $Ticket @('ContactName', 'contactName'))
        if ($Steps -and ($Steps -is [System.Collections.IDictionary]) -and $Steps.Contains('Inventory')) {
            try { $facts.inventoryNote = [string](& $Steps.Inventory $company ('{0} {1}' -f $summary, $content) $inventoryContact) } catch { $facts.inventoryNote = 'Looked up in Liongard and not found.' }
        }
        $review = & $Steps.Review $facts
        $body = [string](Get-TriageWatcherValue $review @('text'))
        $verdict = [string](Get-TriageWatcherValue $review @('verdict'))
        $finished = ConvertTo-TriageWatcherFinishedNote -Text $body -Verdict $verdict -FallbackDetail $fallbackSteps
        $made = New-TriageWatcherGeneralRecord -Row $Row -Company $company -Text $finished.Text -Verdict $finished.Label -Reason 'General investigation'
        $contact = [string](Get-TriageWatcherValue $Ticket @('ContactName', 'contactName'))
        return (Set-TriageWatcherClientNote -Record $made -TicketText $content -Contact $contact -Steps $Steps -TicketId $id)
    }
    catch {
        $why = ConvertTo-TriageWatcherRedactedText $_.Exception.Message
        $body = Format-TriageWatcherInvestigation -Analysis $summary -Conclusion 'Next steps' -Detail $why
        $made = New-TriageWatcherGeneralRecord -Row $Row -Company $company -Text $body -Verdict 'Next steps' -Reason $why
        return (Set-TriageWatcherClientNote -Record $made -TicketText $content -Contact '' -Steps $Steps -TicketId $id)
    }
}

function Repair-TriageWatcherIntegrationResult {
    param(
        [string]$Path,
        [string]$TicketId,
        [string]$Summary,
        [string]$Company
    )
    if (-not (Test-Path -LiteralPath $Path)) { return $null }
    $raw = Get-Content -LiteralPath $Path -Raw -Encoding utf8
    if ($raw -notmatch '"outcome"\s*:\s*"needs-person"') { return $null }
    $pattern = '("reason"\s*:\s*")([^"]*names \d+ mailboxes[^"]*)(")'
    if ($raw -notmatch $pattern) { return $null }
    $updated = [regex]::Replace($raw, $pattern, ('$1' + $script:IntegrationReason + '$3'), 1)
    Set-Content -LiteralPath $Path -Value $updated -Encoding utf8
    $checked = ''
    if ($updated -match '"checkedAt"\s*:\s*"([^"]*)"') { $checked = $Matches[1] }
    return [pscustomobject]@{
        ticketId  = $TicketId
        summary   = $Summary
        company   = $Company
        outcome   = 'needs-person'
        reason    = $script:IntegrationReason
        verdict   = ''
        mcpCase   = ''
        checkedAt = $checked
    }
}

function Get-TriageWatcherMailboxes {
    param([string]$Text)
    $found = New-Object System.Collections.Generic.List[string]
    $pattern = '(?i)(?:identity|user(?:\s*principal\s*name)?|upn|mailbox|affected\s+user|impacted\s+user|user\s+email|username)\**\s*(?:[:=]\s*)?\**\s*([a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,})'
    foreach ($match in [regex]::Matches([string]$Text, $pattern)) {
        $addr = $match.Groups[1].Value.ToLowerInvariant()
        if ($addr.Split('@')[1] -match $script:WatcherSocDomains) { continue }
        if (-not $found.Contains($addr)) { [void]$found.Add($addr) }
    }
    return $found.ToArray()
}

function Get-TriageWatcherSingleCustomerAddress {
    param([string]$Text)
    $found = New-Object System.Collections.Generic.List[string]
    foreach ($match in [regex]::Matches([string]$Text, '(?i)(?<![A-Za-z0-9._%+-])([a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,})\b')) {
        $addr = $match.Groups[1].Value.ToLowerInvariant()
        if ($addr.Split('@')[1] -match $script:WatcherSocDomains) { continue }
        if (-not $found.Contains($addr)) { [void]$found.Add($addr) }
    }
    if ($found.Count -eq 1) { return $found[0] }
    return ''
}

function Test-TriageWatcherPasswordChangePage {
    param([string]$Text)
    return [bool]([string]$Text -match '(?i)update your password|you must update your password|password change is required|change your password|must change (your |the )?password|currentpasswd|newpasswd|confirmnewpasswd')
}

function Get-TriageWatcherPullProblemText {
    param($Pulled)
    $parts = New-Object System.Collections.Generic.List[string]
    [void]$parts.Add((@(ConvertTo-TriageWatcherList (Get-TriageWatcherValue $Pulled @('PullNotes', 'pullNotes'))) -join ' '))
    foreach ($name in @('exchangeSignIn', 'graphSignIn')) {
        $side = Get-TriageWatcherValue $Pulled @($name)
        $err = [string](Get-TriageWatcherValue $side @('error', 'Error'))
        if ($err.Trim()) { [void]$parts.Add($err) }
    }
    $status = Get-TriageWatcherValue $Pulled @('planStatus')
    if ($status -is [string]) {
        if ($status.Trim()) { [void]$parts.Add($status) }
    }
    else {
        foreach ($entry in @($status)) {
            $why = [string](Get-TriageWatcherValue $entry @('reason'))
            if ($why.Trim()) { [void]$parts.Add($why) }
        }
    }
    return ($parts -join ' ')
}

function Test-TriageWatcherFailedResult {
    param([string]$Path)
    if (-not $Path -or -not (Test-Path -LiteralPath $Path)) { return $false }
    try {
        $saved = Get-Content -LiteralPath $Path -Raw -Encoding utf8 | ConvertFrom-Json
    }
    catch { return $false }
    $item = $saved
    if ($saved -is [System.Array]) { $item = $saved[-1] }
    return ([string](Get-TriageWatcherValue $item @('outcome')) -eq 'failed')
}

function Set-TriageWatcherClientNote {
    param($Record, [string]$TicketText, [string]$Contact, $Steps, [string]$TicketId)
    $text = [string]$TicketText
    if ($text.Length -gt 8000) { $text = $text.Substring(0, 8000) }
    $isDict = $Record -is [System.Collections.IDictionary]
    if ($isDict) {
        $Record.ticketText = $text
        $Record.contact = [string]$Contact
    }
    else {
        $Record | Add-Member -NotePropertyName ticketText -NotePropertyValue $text -Force
        $Record | Add-Member -NotePropertyName contact -NotePropertyValue ([string]$Contact) -Force
    }
    if (-not $Steps -or -not ($Steps -is [System.Collections.IDictionary]) -or -not $Steps.Contains('Questions')) { return $Record }
    $review = if ($isDict) { $Record.review } else { $Record.review }
    if (-not $review) { return $Record }
    try {
        $questions = [string](& $Steps.Questions ([ordered]@{
            company  = $(if ($isDict) { [string]$Record.company } else { [string]$Record.company })
            summary  = $(if ($isDict) { [string]$Record.summary } else { [string]$Record.summary })
            mailbox  = $(if ($isDict) { [string]$Record.mailbox } else { [string]$Record.mailbox })
            ticket   = $text
            review   = [string](Get-TriageWatcherValue $review @('text'))
            contact  = [string]$Contact
            ticketId = [string]$TicketId
            verdict  = [string](Get-TriageWatcherValue $review @('verdict'))
        }))
        if ($questions.Trim()) {
            if ($isDict) { $Record.clientQuestions = $questions.Trim() }
            else { $Record | Add-Member -NotePropertyName clientQuestions -NotePropertyValue $questions.Trim() -Force }
        }
    } catch { }
    return $Record
}

function ConvertTo-TriageWatcherList {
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

function Get-TriageWorkstationNames {
    param([string]$Text)
    $found = New-Object System.Collections.Generic.List[string]
    $patterns = @(
        '(?i)(?<![A-Za-z0-9])([A-Za-z][A-Za-z0-9]{0,14}(?:-[A-Za-z0-9]{1,14}){1,6})(?![A-Za-z0-9])',
        '(?i)(?<![A-Za-z0-9-])([A-Za-z]{3,}[A-Za-z]*\d[A-Za-z0-9]{0,10})(?![A-Za-z0-9-])'
    )
    foreach ($pattern in $patterns) {
        foreach ($match in [regex]::Matches([string]$Text, $pattern)) {
            $name = $match.Groups[1].Value
            if ($name -match '^(?i)cve-') { continue }
            if (-not $found.Contains($name)) { [void]$found.Add($name) }
            if ($found.Count -ge 5) { return @($found.ToArray()) }
        }
    }
    return @($found.ToArray())
}

function Get-TriageInventoryPersonName {
    param($Identity, [string]$Fallback = '')
    if ($Identity) {
        $display = [string](Get-TriageWatcherValue $Identity @('DisplayName', 'displayName'))
        if ($display.Trim()) { return $display.Trim() }
        $full = ('{0} {1}' -f [string](Get-TriageWatcherValue $Identity @('FirstName', 'firstName')), [string](Get-TriageWatcherValue $Identity @('LastName', 'lastName'))).Trim()
        if ($full) { return $full }
        $user = [string](Get-TriageWatcherValue $Identity @('Username', 'username'))
        if ($user.Trim()) { return $user.Trim() }
    }
    return ([string]$Fallback).Trim()
}

function Resolve-TriageWorkstationLookup {
    param(
        [string]$Text,
        [string]$Contact = '',
        [object[]]$Devices = @(),
        [object[]]$Identities = @()
    )
    $hosts = @(Get-TriageWorkstationNames -Text $Text)
    $miss = 'Looked up in Liongard and not found.'
    $people = @($Identities)
    if ($hosts.Count) {
        $lines = New-Object System.Collections.Generic.List[string]
        foreach ($computerName in $hosts) {
            $deviceMatches = @($Devices | Where-Object {
                $name = [string](Get-TriageWatcherValue $_ @('Hostname', 'hostname'))
                $name -and ($name.ToLowerInvariant() -eq $computerName.ToLowerInvariant())
            })
            if (-not $deviceMatches.Count) {
                [void]$lines.Add(('Computer {0}: {1}' -f $computerName, $miss))
                continue
            }
            foreach ($device in $deviceMatches) {
                $shown = [string](Get-TriageWatcherValue $device @('Hostname', 'hostname'))
                $login = [string](Get-TriageWatcherValue $device @('LastLoginUser', 'lastLoginUser'))
                $identity = $null
                if ($login.Trim()) {
                    $identity = @($people | Where-Object {
                        $user = [string](Get-TriageWatcherValue $_ @('Username', 'username'))
                        $display = [string](Get-TriageWatcherValue $_ @('DisplayName', 'displayName'))
                        ($user -and $user.ToLowerInvariant() -eq $login.ToLowerInvariant()) -or ($display -and $display.ToLowerInvariant() -eq $login.ToLowerInvariant())
                    } | Select-Object -First 1)
                    if ($identity.Count) { $identity = $identity[0] } else { $identity = $null }
                }
                $person = Get-TriageInventoryPersonName -Identity $identity -Fallback $login
                if ($person) {
                    [void]$lines.Add(('Computer {0}, person {1}.' -f $shown, $person))
                }
                else {
                    [void]$lines.Add(('Computer {0}. The user was looked up in Liongard and not found.' -f $shown))
                }
            }
        }
        return ('Liongard: {0}' -f ($lines -join ' '))
    }
    $who = ([string]$Contact).Trim()
    if (-not $who -or $who -match '@') { return "Liongard: $miss" }
    $identMatches = @($people | Where-Object {
        $display = [string](Get-TriageWatcherValue $_ @('DisplayName', 'displayName'))
        $full = ('{0} {1}' -f [string](Get-TriageWatcherValue $_ @('FirstName', 'firstName')), [string](Get-TriageWatcherValue $_ @('LastName', 'lastName'))).Trim()
        ($display -and $display.ToLowerInvariant() -eq $who.ToLowerInvariant()) -or ($full -and $full.ToLowerInvariant() -eq $who.ToLowerInvariant())
    })
    if (-not $identMatches.Count) { return "Liongard: person ${who}: $miss" }
    $lines = New-Object System.Collections.Generic.List[string]
    foreach ($identity in $identMatches) {
        $person = Get-TriageInventoryPersonName -Identity $identity
        $user = [string](Get-TriageWatcherValue $identity @('Username', 'username'))
        $deviceMatches = @($Devices | Where-Object {
            $login = [string](Get-TriageWatcherValue $_ @('LastLoginUser', 'lastLoginUser'))
            $login -and (($user -and $login.ToLowerInvariant() -eq $user.ToLowerInvariant()) -or ($person -and $login.ToLowerInvariant() -eq $person.ToLowerInvariant()))
        })
        if (-not $deviceMatches.Count) {
            [void]$lines.Add(('Person {0}. The computer was looked up in Liongard and not found.' -f $person))
            continue
        }
        foreach ($device in $deviceMatches) {
            $shown = [string](Get-TriageWatcherValue $device @('Hostname', 'hostname'))
            [void]$lines.Add(('Person {0}, computer {1}.' -f $person, $shown))
        }
    }
    return ('Liongard: {0}' -f ($lines -join ' '))
}

function Get-TriageLiongardWorkstationNote {
    param(
        [string]$Company,
        [string]$Text,
        [string]$Contact = ''
    )
    $miss = 'Looked up in Liongard and not found.'
    try {
        Import-Module (Join-Path $PSScriptRoot 'Liongard.psm1') -Force -ErrorAction Stop
        $envMatch = Find-LiongardEnvironmentByCompanyName -CompanyName $Company
        if (-not $envMatch) { return "Liongard: $miss" }
        $envId = [int]$envMatch.environmentId
        $hosts = @(Get-TriageWorkstationNames -Text $Text)
        $devices = New-Object System.Collections.Generic.List[object]
        $identities = New-Object System.Collections.Generic.List[object]
        if ($hosts.Count) {
            foreach ($computerName in $hosts) {
                foreach ($row in @(Get-LiongardDeviceProfiles -EnvironmentId $envId -Hostname $computerName)) {
                    if ($row) { [void]$devices.Add($row) }
                }
            }
            $logins = @($devices | ForEach-Object { [string](Get-TriageWatcherValue $_ @('LastLoginUser', 'lastLoginUser')) } | Where-Object { $_.Trim() } | Select-Object -Unique)
            foreach ($login in $logins) {
                foreach ($row in @(Get-LiongardIdentities -EnvironmentId $envId -FilterBy 'Username' -Value $login)) {
                    if ($row) { [void]$identities.Add($row) }
                }
            }
        }
        else {
            $who = ([string]$Contact).Trim()
            if ($who -and $who -notmatch '@') {
                foreach ($row in @(Get-LiongardIdentities -EnvironmentId $envId -FilterBy 'DisplayName' -Value $who)) {
                    if ($row) { [void]$identities.Add($row) }
                }
                foreach ($identity in @($identities)) {
                    $user = [string](Get-TriageWatcherValue $identity @('Username', 'username'))
                    if (-not $user.Trim()) { continue }
                    foreach ($row in @(Get-LiongardDeviceProfiles -EnvironmentId $envId -LastLoginUser $user)) {
                        if ($row) { [void]$devices.Add($row) }
                    }
                }
            }
        }
        return (Resolve-TriageWorkstationLookup -Text $Text -Contact $Contact -Devices @($devices.ToArray()) -Identities @($identities.ToArray()))
    }
    catch {
        return "Liongard: $miss"
    }
}

function New-TriageWatcherReviewFacts {
    param(
        [string]$Mailbox,
        [string]$TicketId,
        [string]$TicketText,
        [string]$Company,
        [int]$Days,
        [string]$Note,
        $Pulled,
        [object[]]$InventoryDevices,
        [object[]]$InventoryIdentities
    )
    $now = Get-Date
    # The watcher pulls no mailbox or Graph lists, so the review brief writes those as not collected.
    $facts = [ordered]@{
        mailbox      = $Mailbox
        ticketNumber = $TicketId
        ticket       = $TicketText
        company      = $Company
        pullNotes    = @(ConvertTo-TriageWatcherList (Get-TriageWatcherValue $Pulled @('PullNotes', 'pullNotes')))
        windowDays   = $Days
        useMcpLogs   = $true
        logPlanNote  = $Note
        mcpSources   = @(ConvertTo-TriageWatcherList (Get-TriageWatcherValue $Pulled @('mcpSources', 'McpSources')))
        windowNote   = ('This pull is {0} days, ending {1} Central. Log times below are Central.' -f $Days, $now.ToString('yyyy-MM-dd hh:mm tt'))
    }
    $case = [string](Get-TriageWatcherValue $Pulled @('McpCase', 'mcpCase'))
    if ($case) { $facts.mcpCase = $case }
    else { $facts.useMcpLogs = $false }
    $facts.ualSignInCount = Get-TriageWatcherValue $Pulled @('UalSignInCount', 'ualSignInCount')
    foreach ($name in @('MessageTrace', 'Ual', 'UalSignIns', 'SignIns', 'Dlp', 'Files', 'Sharing', 'Alerts', 'Apps', 'InboxRules', 'Forwards')) {
        $value = Get-TriageWatcherValue $Pulled @($name)
        if ($null -eq $value) { continue }
        $key = $name.Substring(0, 1).ToLowerInvariant() + $name.Substring(1)
        $facts[$key] = $value
    }
    $collected = @(ConvertTo-TriageWatcherList (Get-TriageWatcherValue $Pulled @('collectedLogs', 'CollectedLogs')))
    foreach ($pair in @(@('dlp', 'Dlp', 'dlp'), @('files', 'Files', 'files'), @('sharing', 'Sharing', 'sharing'), @('alerts', 'Alerts', 'alerts'), @('blasts', 'Blasts', 'trace'), @('apps', 'Apps', 'apps'), @('rules', 'InboxRules', 'rules'), @('forwards', 'Forwards', 'forwarding'))) {
        if ($collected -notcontains $pair[2]) { continue }
        $rows = New-Object System.Collections.Generic.List[object]
        foreach ($item in (Get-TriageWatcherValue $Pulled @($pair[1], $pair[0]))) {
            if ($null -ne $item) { [void]$rows.Add($item) }
        }
        $facts[$pair[0]] = $rows.ToArray()
    }
    foreach ($pair in @(
            @('mfaPosture', 'MfaPosture', 'mfaPosture'),
            @('conditionalAccessPolicies', 'ConditionalAccessPolicies', 'conditionalAccessPolicies'),
            @('directoryAudits', 'DirectoryAudits', 'directoryAudits'),
            @('securityGroups', 'SecurityGroups', 'securityGroups')
        )) {
        $value = $null
        $found = $false
        foreach ($name in @($pair[1], $pair[2])) {
            if ($Pulled -is [System.Collections.IDictionary]) {
                if ($Pulled.Contains($name)) { $value = $Pulled[$name]; $found = $true; break }
            }
            elseif ($Pulled.PSObject.Properties[$name]) {
                $value = $Pulled.PSObject.Properties[$name].Value
                $found = $true
                break
            }
        }
        if ($found -and $null -ne $value) { $facts[$pair[0]] = $value }
    }
    foreach ($pair in @(
            @('mfaPostureError', 'MfaPostureError', 'mfaPostureError'),
            @('conditionalAccessError', 'ConditionalAccessError', 'conditionalAccessError'),
            @('directoryAuditsError', 'DirectoryAuditsError', 'directoryAuditsError'),
            @('securityGroupsError', 'SecurityGroupsError', 'securityGroupsError')
        )) {
        $text = [string](Get-TriageWatcherValue $Pulled @($pair[1], $pair[2]))
        if ($text.Trim()) { $facts[$pair[0]] = $text.Trim() }
    }
    if ($PSBoundParameters.ContainsKey('InventoryDevices')) {
        $facts.inventoryNote = Resolve-TriageWorkstationLookup -Text $TicketText -Contact '' -Devices $InventoryDevices -Identities $InventoryIdentities
    }
    return $facts
}

function Get-TriageWatcherRepullKeys {
    param([string]$Text, [string[]]$RepullLogs, [string[]]$Collected, [bool]$BlockSignIns)
    $map = [ordered]@{
        IncludeMessageTrace = '(?i)message trace'
        IncludeAuditLogs = '(?i)directory audit'
        IncludeDLPViolations = '(?i)\bdlp\b'
        IncludeSharePointActivity = '(?i)sharepoint activity'
        IncludeOneDriveActivity = '(?i)onedrive activity'
        IncludeSharePointSharing = '(?i)sharing links'
        IncludeAnonymousSharePointSharing = '(?i)anonymous sharing'
        IncludeSharePointFileSharingLinks = '(?i)file sharing links'
        IncludeSharePointOneDriveFileActions = '(?i)file actions'
        IncludeSecurityAlerts = '(?i)security alerts'
        IncludeAppRegistrations = '(?i)app registrations'
        IncludeInboxRules = '(?i)inbox rules'
        IncludeMailboxForwarding = '(?i)mailbox forwarding'
        IncludeUnifiedAuditLogs = '(?i)unified audit(?! sign-in)'
        IncludeMfaCoverage = '(?i)mfa coverage'
        IncludeConditionalAccessPolicies = '(?i)conditional access polic'
        IncludeSignInLogs = '(?i)graph sign-in|interactive sign-in'
    }
    $have = @{
        IncludeMessageTrace = 'trace'; IncludeAuditLogs = 'directoryAudits'; IncludeDLPViolations = 'dlp'
        IncludeSharePointActivity = 'sharing'; IncludeOneDriveActivity = 'files'; IncludeSharePointSharing = 'sharing'
        IncludeAnonymousSharePointSharing = 'sharing'; IncludeSharePointFileSharingLinks = 'sharing'
        IncludeSharePointOneDriveFileActions = 'files'; IncludeSecurityAlerts = 'alerts'; IncludeAppRegistrations = 'apps'
        IncludeInboxRules = 'rules'; IncludeMailboxForwarding = 'forwarding'; IncludeUnifiedAuditLogs = 'ual'
        IncludeMfaCoverage = 'mfaPosture'; IncludeConditionalAccessPolicies = 'conditionalAccessPolicies'
        IncludeSignInLogs = 'signins'
    }
    $got = @{}
    foreach ($name in @($Collected)) { if ($name) { $got[[string]$name] = $true } }
    $out = New-Object System.Collections.Generic.List[string]
    foreach ($key in @($map.Keys)) {
        $asked = [bool]($Text -match $map[$key])
        foreach ($item in @($RepullLogs)) { if ([string]$item -eq $key) { $asked = $true } }
        if (-not $asked) { continue }
        if ($key -eq 'IncludeSignInLogs' -and $BlockSignIns) { continue }
        $short = [string]$have[$key]
        if ($short -and $got.ContainsKey($short)) { continue }
        if (-not $out.Contains($key)) { [void]$out.Add($key) }
    }
    return @($out.ToArray())
}

function Remove-TriageWatcherDownloadRequests {
    param([string]$Text)
    $kept = New-Object System.Collections.Generic.List[string]
    foreach ($line in ([string]$Text -split "`r?`n")) {
        if ($line -match '(?i)\b(pull|download|collect)\b' -and $line -match '(?i)message trace|directory audit|\bdlp\b|sharepoint|onedrive|sharing link|file action|security alert|app registration|inbox rule|mailbox forwarding|unified audit|mfa coverage|conditional access') { continue }
        [void]$kept.Add($line)
    }
    return (($kept -join "`r`n").Trim())
}

function ConvertFrom-TriageWatcherRecommendations {
    param([string]$Text)
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($line in ([string]$Text -split "`r?`n")) {
        if ($line -match '^(?i)\s*RECOMMEND:\s*(pull|product|human)\s*\|\s*(.+)$') {
            [void]$out.Add([pscustomobject]@{ kind = $Matches[1].ToLowerInvariant(); text = $Matches[2].Trim() })
        }
        elseif ($line -match '^(?i)\s*APP IMPROVEMENT:\s*(.+)$') {
            [void]$out.Add([pscustomobject]@{ kind = 'product'; text = $Matches[1].Trim() })
        }
    }
    return @($out.ToArray())
}

function Get-TriageWatcherCount {
    param($Pulled, [string[]]$Names)
    $value = Get-TriageWatcherValue $Pulled $Names
    if ($null -eq $value) { return 0 }
    if ($value -is [string]) { return 1 }
    if ($value -is [System.Collections.ICollection]) { return $value.Count }
    return 1
}

function Invoke-TriageWatcherTicket {
    param(
        [Parameter(Mandatory)]$Row,
        [Parameter(Mandatory)][hashtable]$Steps,
        [string]$Mailbox = '',
        $Plan = $null,
        [scriptblock]$OnStatus,
        [scriptblock]$ShouldStop
    )
    $id = [string](Get-TriageWatcherValue $Row @('id'))
    $record = [ordered]@{
        ticketId  = $id
        summary   = [string](Get-TriageWatcherValue $Row @('summary'))
        company   = [string](Get-TriageWatcherValue $Row @('company'))
        status    = [string](Get-TriageWatcherValue $Row @('status'))
        checkedAt = (Get-Date).ToString('o')
        outcome   = ''
        reason    = ''
        mailbox   = ''
        keeper    = $null
        plan      = $null
        pull      = $null
        review    = $null
        tenantChanges = @()
    }
    $say = { param($Text) if ($OnStatus) { & $OnStatus ('Ticket {0}: {1}' -f $id, $Text) } }
    $leave = {
        param($Reason)
        $record.outcome = 'needs-person'
        $record.reason = $Reason
        [pscustomobject]$record
    }
    $stopped = {
        $record.outcome = 'stopped'
        $record.reason = 'The watcher was stopped before the sign-in.'
        [pscustomobject]$record
    }
    try {
        & $say 'reading the ticket.'
        $ticket = & $Steps.Ticket $id
        $content = [string](Get-TriageWatcherValue $ticket @('TicketContent', 'ticketContent'))
        $clipped = $content
        if ($clipped.Length -gt 8000) { $clipped = $clipped.Substring(0, 8000) }
        $record.ticketText = $clipped
        $record.contact = [string](Get-TriageWatcherValue $ticket @('ContactName', 'contactName'))
        $company = [string](Get-TriageWatcherValue $ticket @('CompanyName', 'companyName'))
        if (-not $company) { $company = $record.company }
        $record.company = $company
        if ($Mailbox) {
            $record.mailbox = $Mailbox.ToLowerInvariant()
        }
        else {
            $boxes = @(Get-TriageWatcherMailboxes -Text $content)
            if (-not $content.Trim()) { return (& $leave 'The ticket text was empty.') }
            if ($boxes.Count -ne 1) {
                return (& $leave ('The alert names {0} mailboxes, so a person picks the mailbox.' -f $boxes.Count))
            }
            $record.mailbox = $boxes[0]
        }
        $mailbox = $record.mailbox

        if ($ShouldStop -and (& $ShouldStop)) { return (& $stopped) }
        if ($null -eq $Plan) {
            & $say 'asking for the log plan.'
            $Plan = & $Steps.Plan $content
        }
        $logs = @(ConvertTo-TriageWatcherList (Get-TriageWatcherValue $Plan @('logs', 'Logs')))
        $days = 1
        $rawDays = [string](Get-TriageWatcherValue $Plan @('days', 'Days'))
        if ($rawDays -match '^\d+$') { $days = [Math]::Max(1, [Math]::Min(90, [int]$rawDays)) }
        $note = [string](Get-TriageWatcherValue $Plan @('note', 'Note'))
        $record.plan = [ordered]@{ days = $days; logs = $logs; note = $note }
        if (-not (Test-TriageWatcherPlanNeedsMicrosoft -Logs $logs)) {
            $record.outcome = 'use-general'
            $record.reason = 'The log plan did not name a Microsoft 365 or Entra log.'
            return [pscustomobject]$record
        }

        if ($ShouldStop -and (& $ShouldStop)) { return (& $stopped) }
        & $say 'choosing the Keeper account.'
        $keeperText = $content
        if ($mailbox) { $keeperText = $mailbox + "`n" + $keeperText }
        if ($keeperText.Length -gt 2500) { $keeperText = $keeperText.Substring(0, 2500) }
        $keeper = & $Steps.Keeper $company $keeperText
        $kStatus = [string](Get-TriageWatcherValue $keeper @('status'))
        $kTitle = [string](Get-TriageWatcherValue $keeper @('title'))
        $kKind = [string](Get-TriageWatcherValue $keeper @('kind'))
        $kTotp = [bool](Get-TriageWatcherValue $keeper @('hasTotp'))
        $kLogin = ([string](Get-TriageWatcherValue $keeper @('login'))).Trim()
        $record.keeper = [ordered]@{
            status  = $kStatus
            source  = [string](Get-TriageWatcherValue $keeper @('source'))
            kind    = $kKind
            title   = $kTitle
            hasTotp = $kTotp
            reason  = [string](Get-TriageWatcherValue $keeper @('reason'))
        }
        if ($kStatus -ne 'selected') { return (& $leave ('Keeper returned {0}, so a person picks the account.' -f $kStatus)) }
        if (-not $kTotp) { return (& $leave 'The Keeper account has no authenticator code, so a person signs in.') }
        if ($kKind -eq 'break-glass' -or $kTitle -match '(?i)break[\s-]*glass') { return (& $leave 'Keeper picked a break-glass account, so a person decides.') }
        if ($kLogin -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') { return (& $leave 'The Keeper account has no Microsoft email, so a person signs in.') }

        if ($ShouldStop -and (& $ShouldStop)) { return (& $stopped) }
        & $say 'signing in with Keeper and pulling the planned logs.'
        $pulled = & $Steps.Pull ([ordered]@{
                mailbox   = $mailbox
                days      = $days
                logs      = $logs
                note      = $note
                recordUid = [string](Get-TriageWatcherValue $keeper @('recordUid'))
                login     = $kLogin
                client    = $company
                ticket    = $id
                tenantId  = ''
            })
        $record.pull = [ordered]@{
            mcpCase     = [string](Get-TriageWatcherValue $pulled @('McpCase', 'mcpCase'))
            mcpSources  = @(ConvertTo-TriageWatcherList (Get-TriageWatcherValue $pulled @('mcpSources', 'McpSources')))
            skippedLogs = @(ConvertTo-TriageWatcherList (Get-TriageWatcherValue $pulled @('skippedLogs', 'SkippedLogs')))
            signIns     = (Get-TriageWatcherCount $pulled @('SignIns', 'signIns'))
            pullNotes   = @(ConvertTo-TriageWatcherList (Get-TriageWatcherValue $pulled @('PullNotes', 'pullNotes')))
            collectedLogs = @(ConvertTo-TriageWatcherList (Get-TriageWatcherValue $pulled @('collectedLogs', 'CollectedLogs')))
            planStatus    = @(foreach ($entry in (Get-TriageWatcherValue $pulled @('planStatus'))) {
                    if ($entry) { [pscustomobject]@{ key = [string](Get-TriageWatcherValue $entry @('key')); status = [string](Get-TriageWatcherValue $entry @('status')); reason = [string](Get-TriageWatcherValue $entry @('reason')) } }
                })
            signInSources = @(ConvertTo-TriageWatcherList (Get-TriageWatcherValue $pulled @('signInSources')))
            signInNote    = [string](Get-TriageWatcherValue $pulled @('signInNote'))
            ualSignIns    = Get-TriageWatcherValue $pulled @('ualSignInCount')
            graphSignIns  = Get-TriageWatcherValue $pulled @('graphSignInCount')
            graphSignInsLicensed = Get-TriageWatcherValue $pulled @('graphSignInsLicensed')
            signInOrder   = @(ConvertTo-TriageWatcherList (Get-TriageWatcherValue $pulled @('signInOrder')))
            exchangeSignIn = Get-TriageWatcherValue $pulled @('exchangeSignIn')
            graphSignIn   = Get-TriageWatcherValue $pulled @('graphSignIn')
            auditState    = Get-TriageWatcherValue $pulled @('AuditState', 'auditState')
        }
        # Tenant changes stay a separate list so nobody misses them.
        $changes = Get-TriageWatcherValue $pulled @('tenantChanges', 'TenantChanges')
        $record.tenantChanges = @(foreach ($change in $changes) { if ($change) { [pscustomobject]@{ time = [string](Get-TriageWatcherValue $change @('time')); command = [string](Get-TriageWatcherValue $change @('command')) } } })
        $pullText = Get-TriageWatcherPullProblemText -Pulled $pulled
        if (Test-TriageWatcherPasswordChangePage -Text $pullText) {
            $record.outcome = 'needs-person'
            $record.reason = 'Microsoft asked for a password change. A person handles this ticket. The password was not changed.'
            return [pscustomobject]$record
        }
        $record.outcome = 'pulled'
    }
    catch {
        $message = $_.Exception.Message
        if (Test-TriageWatcherPasswordChangePage -Text $message) {
            $record.outcome = 'needs-person'
            $record.reason = 'Microsoft asked for a password change. A person handles this ticket. The password was not changed.'
            return [pscustomobject]$record
        }
        $record.outcome = 'failed'
        $record.reason = $message
        return [pscustomobject]$record
    }
    try {
        & $say 'running the review.'
        $facts = New-TriageWatcherReviewFacts -Mailbox $record.mailbox -TicketId $id -TicketText $content -Company $company -Days $days -Note $note -Pulled $pulled
        if ($Steps.Contains('Inventory')) {
            try { $facts.inventoryNote = [string](& $Steps.Inventory $company $content ([string]$record.contact)) } catch { $facts.inventoryNote = 'Looked up in Liongard and not found.' }
        }
        $review = & $Steps.Review $facts
        $finished = ConvertTo-TriageWatcherFinishedNote -Text ([string](Get-TriageWatcherValue $review @('text'))) -Verdict ([string](Get-TriageWatcherValue $review @('verdict'))) -FallbackDetail 'A person should read the pulled evidence and decide the next action.'
        $collected = @(ConvertTo-TriageWatcherList (Get-TriageWatcherValue $pulled @('collectedLogs', 'CollectedLogs')))
        $noteBlob = (@(ConvertTo-TriageWatcherList (Get-TriageWatcherValue $pulled @('PullNotes', 'pullNotes'))) -join ' ')
        $licensed = Get-TriageWatcherValue $pulled @('graphSignInsLicensed', 'SignInsNonPremium')
        $blockSignIns = ($licensed -eq $false) -or ($noteBlob -match '(?i)no Entra ID P1/P2|does not have it')
        $repullLogs = @(ConvertTo-TriageWatcherList (Get-TriageWatcherValue $review @('repullLogs')))
        $didRepull = $false
        $gap = @(Get-TriageWatcherRepullKeys -Text $finished.Text -RepullLogs $repullLogs -Collected $collected -BlockSignIns:$blockSignIns)
        if ($finished.Label -eq 'Next steps' -and $gap.Count) {
            $didRepull = $true
            & $say 'pulling the logs the review still needs.'
            $again = & $Steps.Pull ([ordered]@{
                    mailbox   = $mailbox
                    days      = $days
                    logs      = @($gap)
                    note      = $note
                    recordUid = [string](Get-TriageWatcherValue $keeper @('recordUid'))
                    login     = $kLogin
                    client    = $company
                    ticket    = $id
                    tenantId  = ''
                })
            $facts = New-TriageWatcherReviewFacts -Mailbox $record.mailbox -TicketId $id -TicketText $content -Company $company -Days $days -Note $note -Pulled $again
            if ($Steps.Contains('Inventory')) {
                try { $facts.inventoryNote = [string](& $Steps.Inventory $company $content ([string]$record.contact)) } catch { $facts.inventoryNote = 'Looked up in Liongard and not found.' }
            }
            $review = & $Steps.Review $facts
            $finished = ConvertTo-TriageWatcherFinishedNote -Text ([string](Get-TriageWatcherValue $review @('text'))) -Verdict ([string](Get-TriageWatcherValue $review @('verdict'))) -FallbackDetail 'A person should read the pulled evidence and decide the next action.'
            if ($finished.Label -eq 'Next steps') { $finished = [pscustomobject]@{ Text = (Remove-TriageWatcherDownloadRequests -Text $finished.Text); Label = 'Next steps' } }
            $repullLogs = @()
        }
        $recommendations = @(ConvertFrom-TriageWatcherRecommendations -Text $finished.Text | Where-Object { $_.kind -ne 'human' })
        if ($didRepull) {
            $recommendations = @($recommendations | Where-Object { $_.kind -ne 'pull' })
        }
        $keptLines = New-Object System.Collections.Generic.List[string]
        foreach ($line in ([string]$finished.Text -split "`r?`n")) {
            if ($line -match '^(?i)\s*APP IMPROVEMENT:') { continue }
            [void]$keptLines.Add($line)
        }
        $finishedText = (($keptLines -join "`r`n").Trim())
        $record.recommendations = @($recommendations)
        $record.review = [ordered]@{
            verdict    = $finished.Label
            repullDays = 0
            repullLogs = @($repullLogs)
            text       = $finishedText
        }
    }
    catch {
        $why = ConvertTo-TriageWatcherRedactedText $_.Exception.Message
        $record.reason = ('The logs were pulled but the review failed: {0}' -f $why)
        $record.review = [ordered]@{
            verdict    = 'Next steps'
            repullDays = 0
            repullLogs = @()
            text       = (Format-TriageWatcherInvestigation -Analysis $record.summary -Conclusion 'Next steps' -Detail $why)
        }
    }
    if ($record.review) { [void](Set-TriageWatcherClientNote -Record $record -TicketText $content -Contact ([string]$record.contact) -Steps $Steps -TicketId $id) }
    return [pscustomobject]$record
}

function Save-TriageWatcherResult {
    param(
        [Parameter(Mandatory)][string]$Folder,
        [Parameter(Mandatory)]$Result
    )
    $id = ([string]$Result.ticketId -replace '\D', '')
    if (-not $id) { return '' }
    $path = Join-Path $Folder ('{0}.json' -f $id)
    $Result | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $path -Encoding utf8
    $recs = @()
    if ($Result.PSObject.Properties['recommendations']) { $recs = @($Result.recommendations) }
    elseif ($Result.review -and $Result.review.text) {
        $recs = @(ConvertFrom-TriageWatcherRecommendations -Text ([string]$Result.review.text) | Where-Object { $_.kind -ne 'human' })
    }
    if ($recs.Count) {
        Import-Module (Join-Path $PSScriptRoot 'TriageReviewQueue.psm1') -Force
        [void](Add-TriageAppRecommendations -Folder $Folder -TicketId $id -Items $recs)
    }
    return $path
}

function New-TriageWatcherCycleItem {
    param($Result)
    [pscustomobject]@{
        ticketId  = [string](Get-TriageWatcherValue $Result @('ticketId'))
        summary   = [string](Get-TriageWatcherValue $Result @('summary'))
        company   = [string](Get-TriageWatcherValue $Result @('company'))
        outcome   = [string](Get-TriageWatcherValue $Result @('outcome'))
        reason    = [string](Get-TriageWatcherValue $Result @('reason'))
        verdict   = $(if ($Result.review) { [string](Get-TriageWatcherValue $Result.review @('verdict')) } else { '' })
        mcpCase   = $(if ($Result.pull) { [string](Get-TriageWatcherValue $Result.pull @('mcpCase', 'McpCase')) } else { '' })
        checkedAt = [string](Get-TriageWatcherValue $Result @('checkedAt'))
    }
}

function Invoke-TriageWatcherCycle {
    param(
        [Parameter(Mandatory)][string]$Folder,
        [Parameter(Mandatory)][hashtable]$Steps,
        [int]$MaxTickets = 0,
        [scriptblock]$OnStatus,
        [scriptblock]$ShouldStop,
        [datetime]$RerunBefore = ([datetime]::MinValue)
    )
    # MaxTickets is ignored. One pass walks every eligible ticket, one pull at a time, then the caller waits for the next poll.
    [void]$MaxTickets
    $rows = @(& $Steps.Queue)
    $results = New-Object System.Collections.Generic.List[object]
    $saved = New-Object System.Collections.Generic.List[object]
    $board = New-Object System.Collections.Generic.List[object]
    foreach ($row in $rows) {
        $bid = ([string](Get-TriageWatcherValue $row @('id')) -replace '\D', '')
        if (-not $bid) { continue }
        $bsummary = [string](Get-TriageWatcherValue $row @('summary'))
        [void]$board.Add([pscustomobject]@{
                id      = $bid
                company = [string](Get-TriageWatcherValue $row @('company'))
                summary = $bsummary
                status  = [string](Get-TriageWatcherValue $row @('status'))
                text    = ('{0} {1}' -f $bsummary, [string](Get-TriageWatcherValue $row @('type'))).Trim()
            })
    }
    $eligible = 0
    $waiting = $false
    $seenMailboxes = @{}
    foreach ($row in $rows) {
        if ($ShouldStop -and (& $ShouldStop)) { break }
        $id = ([string](Get-TriageWatcherValue $row @('id')) -replace '\D', '')
        if (-not $id) { continue }
        $summaryText = '{0} {1}' -f [string](Get-TriageWatcherValue $row @('summary')), [string](Get-TriageWatcherValue $row @('type'))
        $namedIds = @()
        if ($Steps.ContainsKey('NamedTicketIds')) { $namedIds = @(& $Steps.NamedTicketIds) }
        $named = Test-TriageWatcherNamedTicket -Row $row -NamedIds $namedIds
        if (-not $named) {
            if (Test-TriageWatcherTicket -Row $row) { continue }
            if (Test-TriageWatcherHasOwner -Row $row) { continue }
        }
        if ((Test-TriageWatcherVendorOrCompliance -Text $summaryText) -or (Test-TriageWatcherVulnerabilityWork -Row $row)) {
            Remove-TriageWatcherBoardTicket -Board $board -TicketId $id
            continue
        }
        $resultPath = Join-Path $Folder ('{0}.json' -f $id)
        $reviewPath = Join-Path (Join-Path $Folder 'ReviewQueue') ('{0}.json' -f $id)
        $hasResult = Test-Path -LiteralPath $resultPath
        $hasReview = Test-Path -LiteralPath $reviewPath
        $rerun = $false
        if ($RerunBefore -gt ([datetime]::MinValue).AddYears(1) -and ($hasResult -or $hasReview)) {
            $stampPath = if ($hasResult) { $resultPath } else { $reviewPath }
            $written = (Get-Item -LiteralPath $stampPath).LastWriteTimeUtc
            if ($written -lt $RerunBefore.ToUniversalTime()) { $rerun = $true }
        }
        $failedRetry = Test-TriageWatcherFailedResult -Path $resultPath
        if (($hasResult -or $hasReview) -and -not $rerun -and -not $failedRetry) {
            if ((Test-TriageWatcherIntegrationHealth -Text $summaryText) -and $hasResult) {
                $repaired = Repair-TriageWatcherIntegrationResult -Path $resultPath -TicketId $id -Summary ([string](Get-TriageWatcherValue $row @('summary'))) -Company ([string](Get-TriageWatcherValue $row @('company')))
                if ($repaired) {
                    if ($OnStatus) { & $OnStatus ('Ticket {0}: integration check, left for a person.' -f $id) }
                    [void]$results.Add($repaired)
                }
            }
            continue
        }
        $ticket = $null
        try { $ticket = & $Steps.Ticket $id } catch { $ticket = $null }
        $content = [string](Get-TriageWatcherValue $ticket @('TicketContent', 'ticketContent'))
        $rowSummary = [string](Get-TriageWatcherValue $row @('summary'))
        foreach ($item in $board) {
            if ($item.id -eq $id) {
                $item.text = ('{0} {1}' -f $rowSummary, $content).Trim()
                if (-not $item.company) { $item.company = [string](Get-TriageWatcherValue $ticket @('CompanyName', 'companyName')) }
                break
            }
        }
        $detail = '{0} {1}' -f $summaryText, $content
        if ((Test-TriageWatcherVendorOrCompliance -Text $detail) -or (Test-TriageWatcherVulnerabilityWork -Row $row)) {
            Remove-TriageWatcherBoardTicket -Board $board -TicketId $id
            continue
        }
        if (Test-TriageWatcherIntegrationHealth -Text $detail) {
            $company = [string](Get-TriageWatcherValue $ticket @('CompanyName', 'companyName'))
            if (-not $company) { $company = [string](Get-TriageWatcherValue $row @('company')) }
            $note = Format-TriageWatcherInvestigation -Analysis 'This is an integration-health alert, not a user compromise. The ticket text supports a logging or connector problem. It does not support a mailbox compromise from these words alone.' -NextSteps 'Check the integration. Look for an expired secret, a broken connector, or logging that should be turned off after a SOC migration.'
            $queued = [pscustomobject]@{
                ticketId  = $id
                summary   = [string](Get-TriageWatcherValue $row @('summary'))
                company   = $company
                status    = [string](Get-TriageWatcherValue $row @('status'))
                checkedAt = (Get-Date).ToString('o')
                outcome   = 'needs-person'
                reason    = $script:IntegrationReason
                mailbox   = ''
                keeper    = $null
                plan      = $null
                pull      = $null
                review    = [pscustomobject]@{ verdict = ''; repullDays = 0; repullLogs = @(); text = $note }
            }
            [void]$saved.Add($queued)
            if ($OnStatus) { & $OnStatus ('Ticket {0}: integration check, left for a person.' -f $id) }
            $eligible++
            [void]$results.Add((New-TriageWatcherCycleItem -Result $queued))
            continue
        }
        $threat = Test-TriageWatcherM365Threat -Text $detail
        $endpoint = Test-TriageWatcherEndpointAlert -Text $detail
        $suspiciousFiles = Test-TriageWatcherSuspiciousFiles -Text $detail
        $accountText = ('{0} {1}' -f $rowSummary, $content).Trim()
        if ($suspiciousFiles) { $boxes = @(Get-TriageWatcherSuspiciousFileAccounts -Text $accountText) }
        else { $boxes = @(Get-TriageWatcherMailboxes -Text $content) }
        if ($threat -and $boxes.Count -eq 0) {
            $one = Get-TriageWatcherSingleCustomerAddress -Text $content
            if ($one) { $boxes = @($one) }
        }
        if (($threat -or $endpoint -or $suspiciousFiles) -and $Steps.ContainsKey('AlreadyPulled') -and (& $Steps.AlreadyPulled $id)) {
            [void]$saved.Add([pscustomobject]@{
                    ticketId  = $id
                    summary   = $rowSummary
                    company   = [string](Get-TriageWatcherValue $row @('company'))
                    status    = [string](Get-TriageWatcherValue $row @('status'))
                    checkedAt = (Get-Date).ToString('o')
                    outcome   = 'already-pulled'
                    reason    = 'The M365 log MCP already has a case for this ticket.'
                })
            $eligible++
            continue
        }
        if ($suspiciousFiles -and $boxes.Count -eq 0) {
            $company = [string](Get-TriageWatcherValue $ticket @('CompanyName', 'companyName'))
            if (-not $company) { $company = [string](Get-TriageWatcherValue $row @('company')) }
            $note = Format-TriageWatcherInvestigation -Analysis 'This is a suspicious-files alert. The summary, description, and notes were checked for a mailbox, an Entra account, and a Windows user. No account was named.' -Conclusion 'Next steps' -Detail 'No account was named, so this check did not sign in to Exchange or Entra.'
            $general = New-TriageWatcherGeneralRecord -Row $row -Company $company -Text $note -Verdict 'Next steps' -Reason 'No account was named'
            [void]$saved.Add($general)
            if ($OnStatus) { & $OnStatus ('Ticket {0}: suspicious files, no account named.' -f $id) }
            $eligible++
            [void]$results.Add((New-TriageWatcherCycleItem -Result $general))
            continue
        }
        $needsPull = ($boxes.Count -gt 0) -and ($threat -or $endpoint -or $suspiciousFiles)
        if (-not $needsPull) {
            $general = Invoke-TriageWatcherGeneral -Row $row -Ticket $ticket -Steps $Steps -OnStatus $OnStatus
            [void]$saved.Add($general)
            $eligible++
            [void]$results.Add((New-TriageWatcherCycleItem -Result $general))
            continue
        }
        $eligible++
        $pending = @($boxes | Where-Object { -not $seenMailboxes.ContainsKey($_.ToLowerInvariant()) })
        if ($pending.Count -eq 0) {
            [void]$saved.Add([pscustomobject]@{
                    ticketId  = $id
                    summary   = [string](Get-TriageWatcherValue $row @('summary'))
                    company   = [string](Get-TriageWatcherValue $row @('company'))
                    status    = [string](Get-TriageWatcherValue $row @('status'))
                    checkedAt = (Get-Date).ToString('o')
                    outcome   = 'already-pulled'
                    reason    = 'This mailbox was already scanned in this pass.'
                })
            continue
        }
        $planned = $null
        try {
            if ($OnStatus) { & $OnStatus ('Ticket {0}: asking for the log plan.' -f $id) }
            $planned = & $Steps.Plan $content
        }
        catch {
            $general = Invoke-TriageWatcherGeneral -Row $row -Ticket $ticket -Steps $Steps -OnStatus $OnStatus
            [void]$saved.Add($general)
            [void]$results.Add((New-TriageWatcherCycleItem -Result $general))
            continue
        }
        if ($ShouldStop -and (& $ShouldStop)) { break }
        $plannedLogs = @(ConvertTo-TriageWatcherList (Get-TriageWatcherValue $planned @('logs', 'Logs')))
        if (-not (Test-TriageWatcherPlanNeedsMicrosoft -Logs $plannedLogs)) {
            $general = Invoke-TriageWatcherGeneral -Row $row -Ticket $ticket -Steps $Steps -OnStatus $OnStatus
            [void]$saved.Add($general)
            [void]$results.Add((New-TriageWatcherCycleItem -Result $general))
            continue
        }
        $result = $null
        $stopCycle = $false
        $usedGeneral = $false
        foreach ($box in $pending) {
            if ($ShouldStop -and (& $ShouldStop)) { $stopCycle = $true; break }
            if ($Steps.ContainsKey('StartTicket')) {
                $active = $false
                if ($Steps.ContainsKey('AlreadyActive')) { $active = [bool](& $Steps.AlreadyActive $id) }
                if ($active) { continue }
                $company = [string](Get-TriageWatcherValue $row @('company'))
                if (-not (& $Steps.BeginPull $id)) {
                    $waiting = $true
                    if ($Steps.ContainsKey('SetPhase')) { & $Steps.SetPhase $id $company 'waiting-for-signin' 'Two investigations are already running.' }
                    continue
                }
                & $Steps.StartTicket ([pscustomobject]@{
                        Row      = $row
                        Mailbox  = $box
                        Plan     = $planned
                        TicketId = $id
                        Company  = $company
                    })
                continue
            }
            if (-not (& $Steps.BeginPull)) { $waiting = $true; $stopCycle = $true; break }
            try {
                $result = Invoke-TriageWatcherTicket -Row $row -Steps $Steps -Mailbox $box -Plan $planned -OnStatus $OnStatus -ShouldStop $ShouldStop
            }
            finally {
                & $Steps.EndPull
            }
            if ($result.outcome -eq 'stopped') { $stopCycle = $true; break }
            if ($result.outcome -eq 'use-general') { $usedGeneral = $true; break }
            if ($result.outcome -eq 'pulled') { $seenMailboxes[$box.ToLowerInvariant()] = $true }
            else { break }
        }
        if ($stopCycle) { break }
        if ($usedGeneral) {
            $general = Invoke-TriageWatcherGeneral -Row $row -Ticket $ticket -Steps $Steps -OnStatus $OnStatus
            [void]$saved.Add($general)
            $eligible++
            [void]$results.Add((New-TriageWatcherCycleItem -Result $general))
            continue
        }
        if ($result) {
            [void]$saved.Add($result)
            [void]$results.Add((New-TriageWatcherCycleItem -Result $result))
        }
    }
    foreach ($done in $saved) {
        [void](Set-TriageWatcherResultRelations -Result $done -Board $board.ToArray())
        [void](Save-TriageWatcherResult -Folder $Folder -Result $done)
    }
    return [pscustomobject]@{
        Checked  = $rows.Count
        Eligible = $eligible
        Waiting  = $waiting
        Results  = $results.ToArray()
    }
}

Export-ModuleMember -Function Get-TriageWatcherFolder, Test-TriageWatcherTicket, Test-TriageWatcherHasOwner, Test-TriageWatcherNamedTicket, Test-TriageWatcherIntegrationHealth, Test-TriageWatcherM365Threat, Get-TriageWatcherMailboxes, Get-TriageWatcherSingleCustomerAddress, Test-TriageWatcherPasswordChangePage, Get-TriageWatcherPullProblemText, Test-TriageWatcherFailedResult, ConvertFrom-TriageWatcherRecommendations, New-TriageWatcherReviewFacts, Resolve-TriageWorkstationLookup, Invoke-TriageWatcherTicket, Save-TriageWatcherResult, Invoke-TriageWatcherCycle
