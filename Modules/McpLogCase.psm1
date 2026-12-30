# Copies a threat-check log pull into the M365 log MCP, then reads a short page back.

function Get-McpLogSettingsPath {
    $fromEnv = [string]$env:MCP_LOG_SETTINGS
    if (-not [string]::IsNullOrWhiteSpace($fromEnv)) { return $fromEnv }
    return (Join-Path (Join-Path (Split-Path $PSScriptRoot -Parent) 'web-runner') 'mcp-log.settings.json')
}

function Read-McpLogSettings {
    param([string]$Path = '')
    if ([string]::IsNullOrWhiteSpace($Path)) { $Path = Get-McpLogSettingsPath }
    if (-not (Test-Path -LiteralPath $Path)) { return $null }
    $doc = Get-Content -LiteralPath $Path -Raw -Encoding UTF8 | ConvertFrom-Json
    return [pscustomobject]@{
        url        = ([string]$doc.url).Trim()
        token      = ([string]$doc.token).Trim()
        host       = ([string]$doc.host).Trim()
        remotePath = ([string]$doc.remotePath).Trim()
        dataRoot   = ([string]$doc.dataRoot).Trim()
    }
}

function Get-McpLogCaseName {
    param(
        [string]$Client = '',
        [string]$Ticket = '',
        [ValidateSet('ticket-word', 'plain')]
        [string]$Style = 'ticket-word',
        [datetime]$Timestamp = (Get-Date)
    )
    $safe = ($Client -replace '[\\/:*?"<>|]', ' ').Trim() -replace '\s+', '_'
    $safe = ($safe -replace '[^A-Za-z0-9._-]', '').Trim('_')
    $digits = ($Ticket -replace '\D', '')
    # Style 'ticket-word' gives Client_Ticket_123 (single-user threat checks).
    # Style 'plain' gives Client_123, or Client_hunt-<yyyyMMdd-HHmmss> when there is no ticket (multi-account hunts).
    if ($Style -eq 'plain') {
        if (-not $safe) { return '' }
        if ($digits) { return ('{0}_{1}' -f $safe, $digits) }
        $stamp = if ($Timestamp) { $Timestamp } else { Get-Date }
        return ('{0}_hunt-{1}' -f $safe, $stamp.ToString('yyyyMMdd-HHmmss'))
    }
    if ($safe -and $digits) { return ('{0}_Ticket_{1}' -f $safe, $digits) }
    if ($safe) { return $safe }
    if ($digits) { return ('Ticket_{0}' -f $digits) }
    return ''
}

function Get-McpLogField {
    param($Row, [string[]]$Names)
    if ($null -eq $Row) { return '' }
    foreach ($name in $Names) {
        $prop = $Row.PSObject.Properties[$name]
        if ($prop -and $null -ne $prop.Value -and -not [string]::IsNullOrWhiteSpace([string]$prop.Value)) {
            $value = $prop.Value
            if ($value -is [System.Array]) { return (($value | ForEach-Object { [string]$_ }) -join '; ') }
            return [string]$value
        }
    }
    return ''
}

# Graph, message trace, and audit times are UTC. A time without a zone is read as UTC.
function Read-McpUtcTime {
    param([string]$Text)
    $trimmed = ([string]$Text).Trim()
    if (-not $trimmed) { return $null }
    $dto = [datetimeoffset]::MinValue
    $styles = [System.Globalization.DateTimeStyles]::AssumeUniversal
    if ([datetimeoffset]::TryParse($trimmed, [System.Globalization.CultureInfo]::InvariantCulture, $styles, [ref]$dto)) {
        return $dto.UtcDateTime
    }
    return $null
}

function Get-McpLogTime {
    param($Row, [string[]]$Names)
    if ($null -eq $Row) { return '' }
    foreach ($name in $Names) {
        $prop = $Row.PSObject.Properties[$name]
        if (-not $prop -or $null -eq $prop.Value -or [string]::IsNullOrWhiteSpace([string]$prop.Value)) { continue }
        $value = $prop.Value
        $utc = $null
        if ($value -is [datetimeoffset]) { $utc = $value.UtcDateTime }
        elseif ($value -is [datetime]) {
            $utc = if ($value.Kind -eq [DateTimeKind]::Local) { $value.ToUniversalTime() } else { $value }
        }
        else { $utc = Read-McpUtcTime ([string]$value) }
        if ($null -eq $utc) { return ([string]$value).Trim() }
        return $utc.ToString("yyyy-MM-ddTHH:mm:ss'Z'", [System.Globalization.CultureInfo]::InvariantCulture)
    }
    return ''
}

function Export-McpLogCsv {
    param(
        [Parameter(Mandatory)][string]$Folder,
        [Parameter(Mandatory)][string]$Name,
        $Rows = @()
    )
    $kept = New-Object System.Collections.Generic.List[object]
    foreach ($row in $Rows) {
        if ($row) { [void]$kept.Add($row) }
    }
    if ($kept.Count -lt 1) { return '' }
    if (-not (Test-Path -LiteralPath $Folder)) {
        New-Item -ItemType Directory -Path $Folder -Force | Out-Null
    }
    $path = Join-Path $Folder $Name
    $kept | Export-Csv -LiteralPath $path -NoTypeInformation -Encoding UTF8
    return $path
}

function ConvertTo-McpMessageTraceRows {
    param($Rows)
    if ($Rows -and $Rows.PSObject.Properties['SpillPath']) {
        $spill = [string]$Rows.SpillPath
        if ($spill -and (Test-Path -LiteralPath $spill)) { return ,@() }
    }
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($row in $Rows) {
        if (-not $row -or $row.PSObject.Properties['SpillPath']) { continue }
        [void]$out.Add([pscustomobject]@{
            Received         = (Get-McpLogTime $row @('Received', 'received'))
            SenderAddress    = (Get-McpLogField $row @('SenderAddress', 'Sender'))
            RecipientAddress = (Get-McpLogField $row @('RecipientAddress', 'Recipient'))
            Subject          = (Get-McpLogField $row @('Subject'))
            Status           = (Get-McpLogField $row @('Status'))
            FromIP           = (Get-McpLogField $row @('FromIP', 'FromIp'))
            Size             = (Get-McpLogField $row @('Size'))
        })
    }
    return $out.ToArray()
}

function ConvertTo-McpSignInRows {
    param($Rows)
    $out = New-Object System.Collections.Generic.List[object]
    # PowerShell 7.7 throws "Argument types do not match" for @($Rows) when $Rows is a List[object].
    foreach ($row in $Rows) {
        if (-not $row) { continue }
        $status = ''
        $reason = ''
        $details = ''
        $statusProp = $row.PSObject.Properties['Status']
        if ($statusProp -and $null -ne $statusProp.Value -and $statusProp.Value -isnot [string] -and $statusProp.Value -isnot [ValueType]) {
            # Graph returns status as an object. Flatten it so the CSV does not hold "@{errorCode=...}".
            $graphStatus = $statusProp.Value
            if ($graphStatus -is [System.Collections.IDictionary]) { $graphStatus = [pscustomobject]$graphStatus }
            $status = Get-McpLogField $graphStatus @('errorCode')
            $reason = Get-McpLogField $graphStatus @('failureReason')
            $details = Get-McpLogField $graphStatus @('additionalDetails')
        }
        else {
            $status = Get-McpLogField $row @('Status', 'Result')
        }
        $country = Get-McpLogField $row @('CountryOrRegion')
        if (-not $country -and $row.PSObject.Properties['location'] -and $row.location) {
            $country = [string]$row.location.countryOrRegion
        }
        [void]$out.Add([pscustomobject]@{
            CreatedDateTime = (Get-McpLogTime $row @('CreatedDateTime', 'createdDateTime', 'Created'))
            UserPrincipalName = (Get-McpLogField $row @('UserPrincipalName', 'userPrincipalName', 'User'))
            IPAddress       = (Get-McpLogField $row @('IPAddress', 'ipAddress', 'Ip'))
            AppDisplayName  = (Get-McpLogField $row @('AppDisplayName', 'appDisplayName', 'App'))
            Status          = $status
            FailureReason   = $reason
            AdditionalDetails = $details
            CountryOrRegion = $country
            ClientAppUsed   = (Get-McpLogField $row @('ClientAppUsed', 'clientAppUsed'))
            Operation       = ''
            Source          = 'Graph'
        })
    }
    return $out.ToArray()
}

# UserLoggedIn / UserLoginFailed rows from the unified audit log, with the sign-in columns the MCP indexes.
function ConvertTo-McpUalSignInRows {
    param($Rows)
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($row in $Rows) {
        if (-not $row) { continue }
        $event = $null
        $raw = $null
        if ($row.PSObject.Properties['AuditData']) { $raw = $row.AuditData }
        if ($raw -is [string]) { try { $event = $raw | ConvertFrom-Json -ErrorAction Stop } catch { $event = $null } }
        elseif ($raw) { $event = $raw }
        $extended = @{}
        foreach ($pair in @($event.ExtendedProperties) + @($event.DeviceProperties)) {
            if ($pair -and $pair.Name) { $extended[[string]$pair.Name] = [string]$pair.Value }
        }
        $when = Get-McpLogTime $event @('CreationTime')
        if (-not $when) { $when = Get-McpLogTime $row @('CreationDate') }
        $ip = Get-McpLogField $event @('ClientIP', 'ActorIpAddress')
        $client = @($extended['UserAgent'], $extended['OS'], $extended['BrowserType']) | Where-Object { $_ }
        [void]$out.Add([pscustomobject]@{
            CreatedDateTime   = $when
            UserPrincipalName = $(if ($event) { Get-McpLogField $event @('UserId') } else { Get-McpLogField $row @('UserIds') })
            IPAddress         = $ip
            AppDisplayName    = (Get-McpLogField $event @('ApplicationId', 'ObjectId'))
            Status            = (Get-McpLogField $event @('ErrorNumber', 'ResultStatus'))
            FailureReason     = (Get-McpLogField $event @('LogonError'))
            AdditionalDetails = $(if ($extended['ResultStatusDetail']) { $extended['ResultStatusDetail'] } else { Get-McpLogField $event @('ResultStatus') })
            CountryOrRegion   = ''
            ClientAppUsed     = ($client -join '; ')
            Operation         = $(if ($event) { Get-McpLogField $event @('Operation') } else { Get-McpLogField $row @('Operations') })
            Source            = 'UnifiedAuditLog'
        })
    }
    return $out.ToArray()
}

function ConvertTo-McpAuditRows {
    param($Rows)
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($row in $Rows) {
        if (-not $row) { continue }
        $audit = Get-McpLogField $row @('AuditData')
        if (-not $audit -and $row.PSObject.Properties['AuditData'] -and $row.AuditData -and $row.AuditData -isnot [string]) {
            try { $audit = ($row.AuditData | ConvertTo-Json -Compress -Depth 6) } catch { $audit = '' }
        }
        [void]$out.Add([pscustomobject]@{
            CreationDate = (Get-McpLogTime $row @('CreationDate', 'CreationTime', 'Created'))
            UserIds      = (Get-McpLogField $row @('UserIds', 'UserId', 'User'))
            Operations   = (Get-McpLogField $row @('Operations', 'Operation'))
            RecordType   = (Get-McpLogField $row @('RecordType'))
            ClientIP     = (Get-McpLogField $row @('ClientIP', 'ClientIp'))
            ResultStatus = (Get-McpLogField $row @('ResultStatus'))
            AuditData    = $audit
        })
    }
    return $out.ToArray()
}

function Copy-McpLogCaseFiles {
    param(
        [Parameter(Mandatory)][string]$Stage,
        [Parameter(Mandatory)][string]$Case,
        [Parameter(Mandatory)]$Settings
    )
    $files = @(Get-ChildItem -LiteralPath $Stage -File -ErrorAction SilentlyContinue)
    if (-not $files.Count) { return $false }
    if ($Settings.dataRoot) {
        $dest = Join-Path ([string]$Settings.dataRoot) $Case
        if (-not (Test-Path -LiteralPath $dest)) {
            New-Item -ItemType Directory -Path $dest -Force | Out-Null
        }
        foreach ($file in $files) {
            Copy-Item -LiteralPath $file.FullName -Destination (Join-Path $dest $file.Name) -Force
        }
        return $true
    }
    if ($Settings.host -and $Settings.remotePath) {
        $dest = ('{0}/{1}' -f ([string]$Settings.remotePath).TrimEnd('/'), $Case)
        # ssh/scp write to the success stream. Swallow it so the caller receives only this function's result.
        $null = & ssh -o BatchMode=yes $Settings.host "mkdir -p '$dest'" 2>&1
        if ($LASTEXITCODE -ne 0) { throw "Could not create the MCP case folder (ssh exit $LASTEXITCODE)." }
        $scpArgs = @('-o', 'BatchMode=yes')
        foreach ($file in $files) { $scpArgs += $file.FullName }
        $scpArgs += ('{0}:{1}/' -f $Settings.host, $dest)
        $null = & scp @scpArgs 2>&1
        if ($LASTEXITCODE -ne 0) { throw "Could not copy logs to the MCP (scp exit $LASTEXITCODE)." }
        return $true
    }
    return $false
}

function Send-McpLogDirectory {
    param(
        [Parameter(Mandatory)][string]$Folder,
        [string]$Client = '',
        [string]$Ticket = '',
        $Settings = $null,
        [ValidateSet('ticket-word', 'plain')]
        [string]$CaseStyle = 'ticket-word',
        [datetime]$Timestamp = (Get-Date)
    )
    if (-not (Test-Path -LiteralPath $Folder)) {
        return [pscustomobject]@{ Case = ''; Copied = $false; Message = '' }
    }
    $csv = @(Get-ChildItem -LiteralPath $Folder -File -Filter '*.csv' | Where-Object { $_.Name -notmatch '_curated' })
    if (-not $csv.Count) {
        return [pscustomobject]@{ Case = ''; Copied = $false; Message = '' }
    }
    $digits = @($Ticket -split '[^0-9]+' | Where-Object { $_ } | Select-Object -Unique)
    $first = if ($digits.Count) { [string]$digits[0] } else { '' }
    $case = Get-McpLogCaseName -Client $Client -Ticket $first -Style $CaseStyle -Timestamp $Timestamp
    if (-not $case) {
        return [pscustomobject]@{ Case = ''; Copied = $false; Message = '' }
    }
    if (-not $Settings) { $Settings = Read-McpLogSettings }
    if (-not $Settings -or (-not $Settings.dataRoot -and -not ($Settings.host -and $Settings.remotePath))) {
        return [pscustomobject]@{ Case = ''; Copied = $false; Message = 'Log MCP settings are not configured, so this export was not copied.' }
    }
    $stage = Join-Path ([IO.Path]::GetTempPath()) ('eoa-mcp-' + [guid]::NewGuid().ToString('n'))
    New-Item -ItemType Directory -Path $stage -Force | Out-Null
    try {
        if ($digits.Count) {
            Set-Content -LiteralPath (Join-Path $stage 'ticket.txt') -Value ($digits -join "`n") -Encoding ascii
        }
        foreach ($file in $csv) {
            Copy-Item -LiteralPath $file.FullName -Destination (Join-Path $stage $file.Name) -Force
        }
        $copied = Copy-McpLogCaseFiles -Stage $stage -Case $case -Settings $Settings
        if (-not $copied) {
            return [pscustomobject]@{ Case = ''; Copied = $false; Message = 'Log MCP settings have no data folder or host, so this export was not copied.' }
        }
        return [pscustomobject]@{
            Case    = $case
            Copied  = $true
            Message = ('Copied {0} export file(s) to MCP case {1}.' -f $csv.Count, $case)
        }
    }
    finally {
        Remove-Item -LiteralPath $stage -Recurse -Force -ErrorAction SilentlyContinue
    }
}

function Send-McpLogAudit {
    param(
        [string]$Client = '',
        [string]$Ticket = '',
        $MessageTrace = $null,
        $UnifiedAudit = $null,
        $SignIns = $null,
        $UalSignIns = $null,
        $Settings = $null
    )
    $case = Get-McpLogCaseName -Client $Client -Ticket $Ticket
    if (-not $case) {
        return [pscustomobject]@{ Case = ''; Copied = $false; Message = '' }
    }
    if (-not $Settings) { $Settings = Read-McpLogSettings }
    if (-not $Settings -or (-not $Settings.dataRoot -and -not ($Settings.host -and $Settings.remotePath))) {
        return [pscustomobject]@{ Case = ''; Copied = $false; Message = 'Log MCP settings are not configured, so this pull was not copied.' }
    }
    $stage = Join-Path ([IO.Path]::GetTempPath()) ('eoa-mcp-' + [guid]::NewGuid().ToString('n'))
    New-Item -ItemType Directory -Path $stage -Force | Out-Null
    try {
        $digits = ($Ticket -replace '\D', '')
        if ($digits) { Set-Content -LiteralPath (Join-Path $stage 'ticket.txt') -Value $digits -Encoding ascii }
        $spill = ''
        if ($MessageTrace -and $MessageTrace.PSObject.Properties['SpillPath']) {
            $candidate = [string]$MessageTrace.SpillPath
            if ($candidate -and (Test-Path -LiteralPath $candidate)) { $spill = $candidate }
        }
        if ($spill) {
            Copy-Item -LiteralPath $spill -Destination (Join-Path $stage 'MessageTrace.csv') -Force
        } else {
            [void](Export-McpLogCsv -Folder $stage -Name 'MessageTrace.csv' -Rows (ConvertTo-McpMessageTraceRows $MessageTrace))
        }
        [void](Export-McpLogCsv -Folder $stage -Name 'UnifiedAuditLogs.csv' -Rows (ConvertTo-McpAuditRows $UnifiedAudit))
        [void](Export-McpLogCsv -Folder $stage -Name 'SignInLogs.csv' -Rows (ConvertTo-McpSignInRows $SignIns))
        # The MCP reads every SignInLogs* file as one sign-in source; the Source column tells them apart.
        [void](Export-McpLogCsv -Folder $stage -Name 'SignInLogs_UnifiedAudit.csv' -Rows (ConvertTo-McpUalSignInRows $UalSignIns))
        $csvCount = @(Get-ChildItem -LiteralPath $stage -Filter '*.csv' -File).Count
        if ($csvCount -lt 1) {
            return [pscustomobject]@{ Case = ''; Copied = $false; Message = '' }
        }
        $copied = Copy-McpLogCaseFiles -Stage $stage -Case $case -Settings $Settings
        if (-not $copied) {
            return [pscustomobject]@{ Case = ''; Copied = $false; Message = 'Log MCP settings have no data folder or host, so this pull was not copied.' }
        }
        return [pscustomobject]@{
            Case    = $case
            Copied  = $true
            Message = ('Copied {0} log file(s) to MCP case {1}.' -f $csvCount, $case)
        }
    }
    finally {
        Remove-Item -LiteralPath $stage -Recurse -Force -ErrorAction SilentlyContinue
    }
}

function Invoke-McpLogTool {
    param(
        [Parameter(Mandatory)][string]$Url,
        [Parameter(Mandatory)][string]$Token,
        [Parameter(Mandatory)][string]$Name,
        $Arguments = @{}
    )
    $body = [ordered]@{
        jsonrpc = '2.0'
        id      = 1
        method  = 'tools/call'
        params  = [ordered]@{ name = $Name; arguments = $Arguments }
    } | ConvertTo-Json -Depth 8 -Compress
    $headers = @{
        Authorization = ('Bearer ' + $Token)
        Accept        = 'application/json, text/event-stream'
    }
    $response = Invoke-RestMethod -Method Post -Uri $Url -Headers $headers -Body $body -ContentType 'application/json' -TimeoutSec 120
    if ($response.error) { throw [string]$response.error.message }
    $text = ''
    $content = @($response.result.content)
    if ($content.Count -and $content[0].text) { $text = [string]$content[0].text }
    if (-not $text) { return $null }
    # PowerShell 7.5+ turns ISO strings into DateTime; keep the MCP's text so time filters match the case format.
    if ((Get-Command ConvertFrom-Json).Parameters.ContainsKey('DateKind')) { return ($text | ConvertFrom-Json -DateKind String) }
    return ($text | ConvertFrom-Json)
}

function Get-McpFactList {
    param($Obj, [string[]]$Names)
    if ($null -eq $Obj) { return @() }
    foreach ($name in $Names) {
        $value = $null
        if ($Obj -is [System.Collections.IDictionary]) {
            if ($Obj.Contains($name)) { $value = $Obj[$name] }
        }
        else {
            $prop = $Obj.PSObject.Properties[$name]
            if ($prop) { $value = $prop.Value }
        }
        if ($null -eq $value -or [string]::IsNullOrWhiteSpace([string]$value)) { continue }
        return @($value | ForEach-Object { [string]$_ } | Where-Object { $_.Trim() })
    }
    return @()
}

function Get-McpTicketTarget {
    param([string]$Ticket)
    $text = [string]$Ticket
    $ip = ''
    $ipMatch = [regex]::Match($text, '\b(?:(?:25[0-5]|2[0-4]\d|1?\d?\d)\.){3}(?:25[0-5]|2[0-4]\d|1?\d?\d)\b')
    if ($ipMatch.Success -and $ipMatch.Value -notmatch '^(127\.|0\.)') { $ip = $ipMatch.Value }
    return [pscustomobject]@{ Ip = $ip; Utc = (Read-McpTicketTime -Text $text) }
}

# Prefers a ticket time that names its zone, such as "November 29 2026, 06:39 PM UTC".
# A time without a zone is read as UTC, because Manage note headers are UTC.
function Read-McpTicketTime {
    param([string]$Text)
    $zone = '(?:\s*(?<zone>UTC|GMT|Z\b|[+-]\d{2}:?\d{2}))?'
    $clock = '\d{1,2}:\d{2}(?::\d{2})?(?:\s*[AaPp][Mm])?'
    $patterns = @(
        ('(?<t>\d{4}-\d{2}-\d{2}[T ]\d{2}:\d{2}(?::\d{2})?)' + $zone),
        ('(?<t>\b\d{1,2}/\d{1,2}/\d{4}\s+' + $clock + ')' + $zone),
        ('(?<t>\b(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?\s+\d{1,2},?\s+\d{4},?\s+' + $clock + ')' + $zone)
    )
    $found = New-Object System.Collections.Generic.List[object]
    foreach ($pattern in $patterns) {
        foreach ($m in [regex]::Matches([string]$Text, $pattern)) {
            $parsed = [datetime]::MinValue
            $clean = ($m.Groups['t'].Value -replace ',', ' ' -creplace '(?<=\d)T(?=\d)', ' ' -replace '\s+', ' ').Trim()
            $styles = [System.Globalization.DateTimeStyles]::AllowWhiteSpaces
            if (-not [datetime]::TryParse($clean, [System.Globalization.CultureInfo]::InvariantCulture, $styles, [ref]$parsed)) { continue }
            $offset = [timespan]::Zero
            $zoneText = $m.Groups['zone'].Value
            if ($zoneText -match '^([+-])(\d{2}):?(\d{2})$') {
                $offset = New-Object timespan ([int]$Matches[2]), ([int]$Matches[3]), 0
                if ($Matches[1] -eq '-') { $offset = $offset.Negate() }
            }
            $utc = ([datetimeoffset]::new([datetime]::SpecifyKind($parsed, [DateTimeKind]::Unspecified), $offset)).UtcDateTime
            [void]$found.Add([pscustomobject]@{ Index = $m.Index; Zoned = [bool]$zoneText; Utc = $utc })
        }
    }
    if (-not $found.Count) { return $null }
    $pick = $found | Sort-Object @{ Expression = { -not $_.Zoned } }, Index | Select-Object -First 1
    return $pick.Utc
}

# The MCP compares time filters as text. Write the bounds in the case's own time format,
# which sorts correctly as text: ISO UTC always, and the older MM/dd/yyyy HH:mm:ss only within one day.
function Get-McpTimeFilters {
    param([string]$Sample, [datetime]$From, [datetime]$To)
    $sampleText = ([string]$Sample).Trim()
    $format = ''
    if ($sampleText -match '^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}Z$') { $format = "yyyy-MM-ddTHH:mm:ss'Z'" }
    elseif ($sampleText -match '^\d{2}/\d{2}/\d{4} \d{2}:\d{2}:\d{2}$' -and $From.Date -eq $To.Date) { $format = 'MM/dd/yyyy HH:mm:ss' }
    if (-not $format) { return @() }
    $culture = [System.Globalization.CultureInfo]::InvariantCulture
    return @(
        @{ column = '_time'; op = 'gte'; value = $From.ToString($format, $culture) },
        @{ column = '_time'; op = 'lte'; value = $To.ToString($format, $culture) }
    )
}

function Test-McpSourceColumn {
    param($Opened, [string]$Source, [string]$Kind)
    $known = @{
        MessageTrace     = @{ Address = @('_address', 'SenderAddress', 'RecipientAddress'); Ip = @('_ip', 'FromIP', 'FromIp'); Time = @('_time', 'Received') }
        SignInLogs       = @{ Address = @('_address', 'UserPrincipalName'); Ip = @('_ip', 'IPAddress'); Time = @('_time', 'CreatedDateTime') }
        UnifiedAuditLogs = @{ Address = @('_address', 'UserIds', 'UserId'); Ip = @('_ip', 'ClientIP', 'ClientIp'); Time = @('_time', 'CreationDate', 'CreationTime') }
    }
    $names = @()
    if ($known.ContainsKey($Source) -and $known[$Source].ContainsKey($Kind)) { $names = @($known[$Source][$Kind]) }
    $listed = @()
    if ($Opened) {
        foreach ($propName in @('columns', 'Columns', 'schema', 'Schema')) {
            $prop = $Opened.PSObject.Properties[$propName]
            if ($prop -and $prop.Value) { $listed = @($prop.Value | ForEach-Object { [string]$_ }); break }
        }
    }
    if (-not $listed.Count) { return ($names.Count -gt 0) }
    foreach ($name in $names) {
        if ($listed -contains $name) { return $true }
    }
    return $false
}

function ConvertTo-McpFilterJson {
    param([object[]]$Filters)
    $rows = @($Filters | Where-Object { $_ })
    if (-not $rows.Count) { return '' }
    if ($rows.Count -eq 1) { return ('[{0}]' -f (ConvertTo-Json -InputObject $rows[0] -Compress)) }
    return (ConvertTo-Json -InputObject $rows -Compress)
}

function ConvertTo-McpLocalPageTimes {
    param($Page)
    $zones = New-Object System.Collections.Generic.List[string]
    if (-not $Page -or -not $Page.PSObject.Properties['rows']) { return $zones }
    $timeColumns = @('CreatedDateTime', 'Received', 'CreationDate', 'CreationTime', '_time')
    $tz = [TimeZoneInfo]::Local
    foreach ($row in $Page.rows) {
        if (-not $row) { continue }
        foreach ($prop in $row.PSObject.Properties) {
            if ($timeColumns -notcontains $prop.Name) { continue }
            $utc = Read-McpUtcTime ([string]$prop.Value)
            if ($null -eq $utc) { continue }
            $local = [TimeZoneInfo]::ConvertTimeFromUtc($utc, $tz)
            $prop.Value = $local.ToString('yyyy-MM-dd h:mm:ss tt', [System.Globalization.CultureInfo]::InvariantCulture)
            $zone = if ($tz.IsDaylightSavingTime($local)) { $tz.DaylightName } else { $tz.StandardName }
            if (-not $zones.Contains($zone)) { [void]$zones.Add($zone) }
        }
    }
    return $zones
}

# Older cases stored Graph sign-in status as "@{errorCode=...; failureReason=...; additionalDetails=...}".
function Repair-McpPageStatus {
    param($Page)
    if (-not $Page -or -not $Page.PSObject.Properties['rows']) { return }
    foreach ($row in $Page.rows) {
        if (-not $row) { continue }
        $prop = $row.PSObject.Properties['Status']
        if (-not $prop -or [string]$prop.Value -notmatch '^@\{(?<inner>.*)\}$') { continue }
        $inner = $Matches['inner']
        $keys = @([regex]::Matches($inner, '(?:^|;\s*)(?<key>errorCode|failureReason|additionalDetails)='))
        if (-not $keys.Count) { continue }
        $parts = @{}
        for ($i = 0; $i -lt $keys.Count; $i++) {
            $start = $keys[$i].Index + $keys[$i].Length
            $end = if ($i + 1 -lt $keys.Count) { $keys[$i + 1].Index } else { $inner.Length }
            $parts[$keys[$i].Groups['key'].Value] = $inner.Substring($start, $end - $start).Trim()
        }
        $prop.Value = [string]$parts['errorCode']
        foreach ($pair in @(@('failureReason', 'FailureReason'), @('additionalDetails', 'AdditionalDetails'))) {
            if (-not $parts.ContainsKey($pair[0]) -or $row.PSObject.Properties[$pair[1]]) { continue }
            $row | Add-Member -NotePropertyName $pair[1] -NotePropertyValue $parts[$pair[0]]
        }
    }
}

function Add-McpLogPageLine {
    param($Lines, [string]$Source, $Page, [string]$Label)
    $total = if ($Page -and $null -ne $Page.total) { [string]$Page.total } else { '0' }
    Repair-McpPageStatus -Page $Page
    $zones = @(ConvertTo-McpLocalPageTimes -Page $Page)
    $timeNote = if ($zones.Count) { (' Times are {0}, converted from UTC.' -f ($zones -join ' or ')) } else { '' }
    # Long values such as browser user agents would push most rows past the preview cap.
    if ($Page -and $Page.PSObject.Properties['rows']) {
        foreach ($row in $Page.rows) {
            if (-not $row) { continue }
            foreach ($prop in $row.PSObject.Properties) {
                if ($prop.Value -is [string] -and $prop.Value.Length -gt 120) { $prop.Value = $prop.Value.Substring(0, 117) + '...' }
            }
        }
    }
    $preview = ''
    if ($Page -and $Page.PSObject.Properties['rows']) {
        # The handle and column list repeat on every page; only the rows matter to the review.
        $preview = ([pscustomobject]@{ returned = $Page.returned; rows = @($Page.rows) } | ConvertTo-Json -Depth 5 -Compress)
    }
    elseif ($Page) { $preview = ($Page | ConvertTo-Json -Depth 5 -Compress) }
    if ($preview.Length -gt 2500) { $preview = $preview.Substring(0, 2500) }
    $which = if ($Label) { " ($Label)" } else { '' }
    [void]$Lines.Add(('{0}{1}: {2} row(s) in the case.{3} Page: {4}' -f $Source, $which, $total, $timeNote, $preview))
}

function Get-McpLogReviewNote {
    param($Facts)
    $useMcp = $false
    $case = ''
    $ticket = ''
    $company = ''
    $mailbox = ''
    $ticketText = ''
    $planned = @()
    if ($Facts) {
        $flag = [string](Get-McpFact $Facts @('useMcpLogs', 'UseMcpLogs'))
        $useMcp = $flag -match '^(?i)true$'
        $case = [string](Get-McpFact $Facts @('mcpCase', 'McpCase'))
        $ticket = [string](Get-McpFact $Facts @('ticketNumber', 'TicketNumber'))
        $company = [string](Get-McpFact $Facts @('company', 'Company'))
        $mailbox = [string](Get-McpFact $Facts @('mailbox', 'Mailbox'))
        $ticketText = [string](Get-McpFact $Facts @('ticket', 'Ticket'))
        $planned = @(Get-McpFactList $Facts @('mcpSources', 'McpSources'))
    }
    $plannedPull = $useMcp -or $planned.Count -gt 0
    $settings = Read-McpLogSettings
    if (-not $settings -or -not $settings.url -or -not $settings.token) {
        if ($plannedPull -or $case.Trim()) { return 'M365 log MCP settings are not configured, so these logs were not queried.' }
        return ''
    }
    $allowed = @('MessageTrace', 'SignInLogs', 'UnifiedAuditLogs')
    $sources = @($allowed)
    if ($plannedPull) {
        $sources = @($planned | Where-Object { $allowed -contains $_ } | Select-Object -Unique)
        if (-not $sources.Count) { return 'The log plan did not include message trace, unified audit, or sign-ins, so those MCP sources were not queried.' }
    }
    $query = $(if ($case) { $case } elseif ($ticket.Trim()) { ($ticket -replace '\D', '') } else { $company.Trim() })
    if (-not $query) {
        if ($plannedPull) { return 'M365 log MCP had no client or ticket to query, so these logs were not queried.' }
        return ''
    }
    try {
        $found = Invoke-McpLogTool -Url $settings.url -Token $settings.token -Name 'log_find' -Arguments @{ query = $query }
    }
    catch {
        return ('M365 log MCP query failed: {0}' -f $_.Exception.Message)
    }
    $matches = @($found.matches)
    if ($case) {
        $exact = @($matches | Where-Object { [string]$_.case -eq $case })
        if ($exact.Count -eq 1) { $matches = $exact }
    }
    if ($matches.Count -ne 1) {
        if ($matches.Count -gt 1) { return ('M365 log MCP matched {0} cases for {1}. Name the client or ticket.' -f $matches.Count, $query) }
        if ($plannedPull) { return 'M365 log MCP did not find the case for this client and ticket, so these logs were not queried.' }
        return ''
    }
    $chosen = [string]$matches[0].case
    $lines = New-Object System.Collections.Generic.List[string]
    [void]$lines.Add(('M365 log MCP case {0}. These pages were queried for {1}. Use them as the log rows.' -f $chosen, $(if ($mailbox) { $mailbox } else { 'this check' })))
    $fileNames = @($matches[0].files)
    if ($fileNames.Count) {
        [void]$lines.Add(('Case files: {0}' -f ($fileNames -join ', ')))
    }
    $present = @($matches[0].sources)
    $target = Get-McpTicketTarget -Ticket $ticketText
    foreach ($source in $sources) {
        if ($present.Count -and $present -notcontains $source) {
            [void]$lines.Add(('{0}: not in this case, so it was not queried.' -f $source))
            continue
        }
        $opened = $null
        $handle = ''
        try {
            $opened = Invoke-McpLogTool -Url $settings.url -Token $settings.token -Name 'log_open' -Arguments @{ case = $chosen; source = $source }
            if ($opened.error) {
                [void]$lines.Add(('{0}: {1}' -f $source, [string]$opened.message))
                continue
            }
            $handle = [string]$opened.handle
            $filters = New-Object System.Collections.Generic.List[object]
            $addressOk = (Test-McpSourceColumn -Opened $opened -Source $source -Kind 'Address')
            $ipOk = (Test-McpSourceColumn -Opened $opened -Source $source -Kind 'Ip')
            $timeOk = (Test-McpSourceColumn -Opened $opened -Source $source -Kind 'Time')
            if ($mailbox.Trim() -and $addressOk) {
                [void]$filters.Add(@{ column = '_address'; op = 'icontains'; value = $mailbox.Trim() })
            }
            $baseFilters = $filters.ToArray()
            $usedTime = $false
            if ($target.Utc -and $timeOk) {
                $probe = Invoke-McpLogTool -Url $settings.url -Token $settings.token -Name 'log_query' -Arguments @{ handle = $handle; limit = 1 }
                $sample = ''
                if ($probe -and @($probe.rows).Count -and $probe.rows[0].PSObject.Properties['_time']) { $sample = [string]$probe.rows[0]._time }
                $timeFilters = @(Get-McpTimeFilters -Sample $sample -From $target.Utc.AddHours(-3) -To $target.Utc.AddHours(1))
                foreach ($timeFilter in $timeFilters) { [void]$filters.Add($timeFilter) }
                $usedTime = $timeFilters.Count -gt 0
            }
            # The MCP's default sign-in columns leave out the flattened status and the source of each row.
            $projection = if ($source -eq 'SignInLogs') { 'CreatedDateTime,UserPrincipalName,IPAddress,AppDisplayName,Status,FailureReason,AdditionalDetails,CountryOrRegion,ClientAppUsed,Operation,Source' } else { '' }
            # Graph token refreshes outnumber unified audit sign-ins, so each sign-in source gets its own small page.
            $parts = @([pscustomobject]@{ Label = ''; Filter = $null; Limit = 15; BaseLimit = 15 })
            $listedColumns = @($opened.columns | ForEach-Object { [string]$_ })
            if ($source -eq 'SignInLogs' -and $listedColumns -contains 'Source') {
                $parts = @(
                    [pscustomobject]@{ Label = 'unified audit log'; Filter = @{ column = 'Source'; op = 'eq'; value = 'UnifiedAuditLog' }; Limit = 5; BaseLimit = 5 },
                    [pscustomobject]@{ Label = 'Graph'; Filter = @{ column = 'Source'; op = 'eq'; value = 'Graph' }; Limit = 5; BaseLimit = 5 }
                )
            }
            $join = { param([string[]]$Bits) (@($Bits | Where-Object { $_ }) -join ', ') }
            foreach ($part in $parts) {
                $partFilters = @($filters.ToArray()) + @($part.Filter | Where-Object { $_ })
                $partBase = @($baseFilters) + @($part.Filter | Where-Object { $_ })
                $queryArgs = @{ handle = $handle; limit = $part.Limit }
                if ($projection) { $queryArgs.columns = $projection }
                $filterJson = ConvertTo-McpFilterJson $partFilters
                if ($filterJson) { $queryArgs.filters = $filterJson }
                $page = Invoke-McpLogTool -Url $settings.url -Token $settings.token -Name 'log_query' -Arguments $queryArgs
                Add-McpLogPageLine -Lines $lines -Source $source -Page $page -Label (& $join @($part.Label, $(if ($usedTime) { 'from 3 hours before to 1 hour after the ticket time' })))
                $preview = if ($page) { [string]($page | ConvertTo-Json -Depth 4 -Compress) } else { '' }
                $second = $null
                $secondLabel = ''
                # The rest of the mailbox's rows are the baseline for what normal looks like.
                if ($usedTime) {
                    $secondArgs = @{ handle = $handle; limit = $part.BaseLimit }
                    if ($projection) { $secondArgs.columns = $projection }
                    $secondJson = ConvertTo-McpFilterJson $partBase
                    if ($secondJson) { $secondArgs.filters = $secondJson }
                    $second = Invoke-McpLogTool -Url $settings.url -Token $settings.token -Name 'log_query' -Arguments $secondArgs
                    $secondLabel = 'without the ticket time'
                }
                elseif ($target.Ip -and $ipOk -and $preview -notlike ('*{0}*' -f $target.Ip)) {
                    $ipArgs = @{
                        handle  = $handle
                        limit   = $part.BaseLimit
                        filters = (ConvertTo-McpFilterJson (@(@{ column = '_ip'; op = 'icontains'; value = $target.Ip }) + @($part.Filter | Where-Object { $_ })))
                    }
                    if ($projection) { $ipArgs.columns = $projection }
                    $second = Invoke-McpLogTool -Url $settings.url -Token $settings.token -Name 'log_query' -Arguments $ipArgs
                    $secondLabel = 'ticket IP'
                }
                if ($second) { Add-McpLogPageLine -Lines $lines -Source $source -Page $second -Label (& $join @($part.Label, $secondLabel)) }
            }
        }
        catch {
            [void]$lines.Add(('{0}: {1}' -f $source, $_.Exception.Message))
        }
        finally {
            if ($handle) {
                try { [void](Invoke-McpLogTool -Url $settings.url -Token $settings.token -Name 'log_close' -Arguments @{ handle = $handle }) } catch { }
            }
        }
    }
    return ($lines -join "`r`n")
}

function Get-McpFact {
    param($Obj, [string[]]$Names)
    if ($null -eq $Obj) { return '' }
    foreach ($name in $Names) {
        if ($Obj -is [System.Collections.IDictionary]) {
            if ($Obj.Contains($name) -and $Obj[$name]) { return [string]$Obj[$name] }
            continue
        }
        $prop = $Obj.PSObject.Properties[$name]
        if ($prop -and $prop.Value) { return [string]$prop.Value }
    }
    return ''
}

Export-ModuleMember -Function Get-McpLogCaseName, Read-McpLogSettings, Get-McpLogSettingsPath, Send-McpLogAudit, Send-McpLogDirectory, Get-McpLogReviewNote, Invoke-McpLogTool
