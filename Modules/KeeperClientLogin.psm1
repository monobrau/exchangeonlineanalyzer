# Microsoft 365 records live under each client folder in Keeper.
# A record matches when the client folder matches and the title or folder says 365, M365, O365, or Office 365.
# A login also matches when its email domain, or the name in front of onmicrosoft.com, is that client.
# The folder search also matches when the folder's own name is part of the client name.
# A ticket client does not need a Graph app. Its mailbox domain is searched the same way.
# A River Run 365 record is preferred. Otherwise the client's 365 admin record is the fallback.
# A record that already signed in successfully is reused. Several matches ask the user to choose.

$script:KeeperStopWords = @(
    'inc', 'llc', 'ltd', 'llp', 'co', 'company', 'corp', 'corporation',
    'the', 'and', 'of', 'plc', 'pc', 'group', 'ltda', 'gmbh'
)

function Get-KeeperNameKey {
    param([string]$Name)
    $text = ([string]$Name).ToLowerInvariant()
    $text = $text -replace '&', ' and '
    $text = $text -replace '[^a-z0-9]+', ' '
    return (($text -replace '\s+', ' ').Trim())
}

function Get-KeeperMatchKey {
    param([string]$Name)
    $tokens = @(Get-KeeperNameKey $Name).Split(' ') | Where-Object {
        $_ -and $script:KeeperStopWords -notcontains $_
    }
    $key = (($tokens | ForEach-Object { $_ }) -join ' ')
    # CBC is the Graph app name for Contoso Benefits Consulting.
    if ($key -eq 'cbc') { return (Get-KeeperMatchKey 'Contoso Benefits Consulting') }
    # Manage company Contoso Client 8, and Fabrikam and Northwind, use the Keeper folder Fabrikam & Northwind Law Office.
    if ($key -eq 'fabrikam northwind' -or $key -eq 'fabrikam law') { return (Get-KeeperMatchKey 'Fabrikam & Northwind Law Office') }
    return $key
}

function Get-KeeperFolderKey {
    param([string]$Name)
    $tokens = @(Get-KeeperMatchKey $Name).Split(' ') | Where-Object { $_ -and $_ -ne 'nm' -and $_ -ne 'oba' }
    return (($tokens | ForEach-Object { $_ }) -join ' ')
}

function Get-KeeperClientScore {
    param(
        [string]$Segment,
        [string]$ClientMatchKey
    )
    $segmentKey = Get-KeeperFolderKey $Segment
    if (-not $segmentKey -or -not $ClientMatchKey) { return 0 }
    if ($segmentKey -eq $ClientMatchKey) { return 100 }
    $clientTokens = @($ClientMatchKey.Split(' ') | Where-Object { $_ })
    $segmentTokens = @($segmentKey.Split(' ') | Where-Object { $_ })
    $long = @($clientTokens | Where-Object { $_.Length -ge 5 })
    if ($long.Count -eq 0) { return 0 }
    $missing = @($clientTokens | Where-Object { $segmentTokens -notcontains $_ })
    if ($missing.Count -eq 0) {
        $extra = @($segmentTokens | Where-Object { $clientTokens -notcontains $_ })
        if ($extra.Count -gt 1) { return 0 }
        return 85
    }
    return Get-KeeperNameSearchScore -SegmentTokens $segmentTokens -ClientTokens $clientTokens
}

function Get-KeeperNameSearchScore {
    param(
        [string[]]$SegmentTokens,
        [string[]]$ClientTokens
    )
    $folderLong = @($SegmentTokens | Where-Object { $_.Length -ge 5 })
    if ($folderLong.Count -eq 0) { return 0 }
    foreach ($token in $folderLong) {
        if ($ClientTokens -notcontains $token) { return 0 }
    }
    $shared = @($folderLong | Where-Object { $_.Length -ge 6 })
    if ($shared.Count -ge 2) { return 80 }
    return 0
}

function Test-Keeper365Text {
    param([string]$Text)
    $key = Get-KeeperNameKey $Text
    if (-not $key) { return $false }
    $tokens = @($key.Split(' ') | Where-Object { $_ })
    if ($tokens -contains '365' -or $tokens -contains 'm365' -or $tokens -contains 'o365' -or $tokens -contains 'office365') { return $true }
    return $false
}

function Get-KeeperTextKind {
    param([string]$Text)
    $key = Get-KeeperNameKey $Text
    if (-not $key) { return '' }
    $compact = $key -replace ' ', ''
    $tokens = @($key.Split(' ') | Where-Object { $_ })
    if ($key -match '(^| )break glass( |$)' -or $compact -match 'breakglass') { return 'break-glass' }
    if ($key -match '(^| )river run( |$)' -or $compact -match 'riverrun') { return 'river-run' }
    if ($tokens -contains 'rrc' -or $tokens -contains 'rradmin' -or $tokens -contains 'rrcadmin') { return 'river-run' }
    if ($compact -eq 'rradmin' -or $compact -eq 'rrcadmin') { return 'river-run' }
    if (($tokens -contains 'rr') -and ($tokens -contains 'admin')) { return 'river-run' }
    if ($key -match '(^| )global admin( |$)' -or $compact -eq 'globaladmin' -or $compact -eq 'globaladministrator') { return 'global-admin' }
    if ($key -match '(^| )tenant admin( |$)' -or $key -match '(^| )m365 admin( |$)' -or $key -match '(^| )office 365 admin( |$)' -or $key -match '(^| )o365 admin( |$)') { return 'global-admin' }
    $adminWord = ($tokens -contains 'admin') -or ($tokens -contains 'administrator') -or ($tokens -contains 'administration')
    if ($adminWord -and (Test-Keeper365Text $Text)) { return 'global-admin' }
    if ($tokens.Count -eq 1 -and $tokens[0] -eq 'ga') { return 'global-admin' }
    if (($tokens -contains 'ga') -and ($tokens -contains 'admin') -and ($tokens -notcontains 'rr')) { return 'global-admin' }
    return ''
}

function ConvertTo-KeeperLoginRecord {
    param($Row)
    $uid = ''
    $title = ''
    $folder = ''
    $login = ''
    if ($Row.PSObject.Properties['uid']) { $uid = [string]$Row.uid }
    elseif ($Row.PSObject.Properties['Uid']) { $uid = [string]$Row.Uid }
    if ($Row.PSObject.Properties['title']) { $title = [string]$Row.title }
    elseif ($Row.PSObject.Properties['Title']) { $title = [string]$Row.Title }
    if ($Row.PSObject.Properties['folder']) { $folder = [string]$Row.folder }
    elseif ($Row.PSObject.Properties['Folder']) { $folder = [string]$Row.Folder }
    if ($Row.PSObject.Properties['login']) { $login = [string]$Row.login }
    elseif ($Row.PSObject.Properties['Login']) { $login = [string]$Row.Login }
    $hasPassword = $true
    if ($Row.PSObject.Properties['hasPassword']) { $hasPassword = [bool]$Row.hasPassword }
    elseif ($Row.PSObject.Properties['HasPassword']) { $hasPassword = [bool]$Row.HasPassword }
    $hasTotp = $true
    if ($Row.PSObject.Properties['hasTotp']) { $hasTotp = [bool]$Row.hasTotp }
    elseif ($Row.PSObject.Properties['HasTotp']) { $hasTotp = [bool]$Row.HasTotp }
    [pscustomobject]@{
        Uid         = $uid.Trim()
        Title       = $title.Trim()
        Folder      = $folder.Trim()
        Login       = $login.Trim()
        HasPassword = $hasPassword
        HasTotp     = $hasTotp
    }
}

function Get-KeeperSegmentAliases {
    param([string]$Segment)
    # "Contoso Fabrication (formerly Fabrikam Fabrication)" matches either name.
    $names = New-Object System.Collections.Generic.List[string]
    $text = ([string]$Segment).Trim()
    if ($text) { [void]$names.Add($text) }
    $match = [regex]::Match($text, '(?i)^(?<current>.+?)\s*[\(\[]\s*formerly\s+(?<former>.+?)\s*[\)\]]\s*$')
    if (-not $match.Success) {
        $match = [regex]::Match($text, '(?i)^(?<current>.+?)\s+formerly\s+(?<former>.+?)\s*$')
    }
    if ($match.Success) {
        foreach ($part in @($match.Groups['current'].Value, $match.Groups['former'].Value)) {
            $partText = ([string]$part).Trim().Trim('(', ')', '[', ']')
            if ($partText -and -not $names.Contains($partText)) { [void]$names.Add($partText) }
        }
    }
    return @($names.ToArray())
}

function Get-KeeperEmailDomainStem {
    param([string]$Login)
    $text = ([string]$Login).Trim().ToLowerInvariant()
    if ($text -notmatch '@([a-z0-9][a-z0-9.-]*\.[a-z]{2,})$') { return '' }
    $domain = $Matches[1].Trim('.')
    if ($domain.EndsWith('.onmicrosoft.com')) {
        $label = $domain.Substring(0, $domain.Length - '.onmicrosoft.com'.Length)
        return ($label -replace '[^a-z0-9]', '')
    }
    $labels = @($domain.Split('.') | Where-Object { $_ })
    if ($labels.Count -lt 2) { return '' }
    $drop = 1
    if ($labels.Count -ge 3 -and $labels[-2] -eq 'co' -and $labels[-1] -in @('uk', 'au', 'nz')) { $drop = 2 }
    $hostLabels = @($labels[0..($labels.Count - 1 - $drop)])
    return (($hostLabels -join '') -replace '[^a-z0-9]', '')
}

function Get-KeeperClientDomainStems {
    param([string]$ClientMatchKey)
    $tokens = @(([string]$ClientMatchKey).Split(' ') | Where-Object { $_.Length -gt 2 })
    $tlds = @('com', 'net', 'org', 'us', 'info', 'biz', 'onmicrosoft', 'edu', 'gov')
    if ($tokens.Count -ge 2 -and $tlds -contains $tokens[-1]) {
        $tokens = @($tokens[0..($tokens.Count - 2)])
    }
    if ($tokens.Count -ge 2 -and $tokens[-1] -eq 'onmicrosoft') {
        $tokens = @($tokens[0..($tokens.Count - 2)])
    }
    $stems = New-Object System.Collections.Generic.List[string]
    $full = -join $tokens
    if ($full) { [void]$stems.Add($full) }
    if ($tokens.Count -ge 3) {
        for ($i = 0; $i -lt $tokens.Count; $i++) {
            $parts = New-Object System.Collections.Generic.List[string]
            for ($j = 0; $j -lt $tokens.Count; $j++) {
                if ($j -eq $i) { continue }
                [void]$parts.Add([string]$tokens[$j])
            }
            $stem = -join @($parts)
            if ($stem.Length -ge 8 -and -not $stems.Contains($stem)) { [void]$stems.Add($stem) }
        }
    }
    return @($stems.ToArray())
}

function Get-KeeperLoginDomainScore {
    param(
        [string]$Login,
        [string]$ClientMatchKey
    )
    $domain = Get-KeeperEmailDomainStem $Login
    if (-not $domain -or $domain.Length -lt 3) { return 0 }
    $stems = @(Get-KeeperClientDomainStems $ClientMatchKey)
    if ($stems.Count -eq 0) { return 0 }
    if ($stems -contains $domain) { return 90 }
    $full = [string]$stems[0]
    $shorter = [Math]::Min($full.Length, $domain.Length)
    if ($shorter -ge 8 -and ($full.StartsWith($domain) -or $domain.StartsWith($full))) { return 82 }
    return 0
}

function Get-KeeperTicketDomainNames {
    param([string]$TicketText)
    $skip = @(
        'outlook.com', 'hotmail.com', 'gmail.com', 'live.com', 'yahoo.com',
        'microsoft.com', 'onmicrosoft.com', 'office.com', 'office365.com',
        'microsoftonline.com', 'sharepoint.com', 'windows.net',
        'river-run.com', 'riverrun.com'
    )
    $found = New-Object System.Collections.Generic.List[string]
    foreach ($match in [regex]::Matches([string]$TicketText, '(?i)(?<![A-Za-z0-9._%+-])[A-Za-z0-9._%+-]+@([A-Za-z0-9](?:[A-Za-z0-9.-]*[A-Za-z0-9])?\.[A-Za-z]{2,})')) {
        $domain = $match.Groups[1].Value.Trim('.').ToLowerInvariant()
        if (-not $domain -or $skip -contains $domain) { continue }
        if (-not $found.Contains($domain)) { [void]$found.Add($domain) }
    }
    return @($found.ToArray())
}

function Get-KeeperRecordPlacement {
    param(
        $Record,
        [string]$ClientMatchKey
    )
    $bestScore = 0
    $bestSegment = ''
    $segments = New-Object System.Collections.Generic.List[string]
    foreach ($path in @(([string]$Record.Folder) -split '\s+\|\|\s+')) {
        foreach ($segment in @([regex]::Split([string]$path, '[\\/]+'))) {
            $name = ([string]$segment).Trim()
            if (-not $name) { continue }
            $segments.Add($name)
            foreach ($alias in @(Get-KeeperSegmentAliases $name)) {
                $score = Get-KeeperClientScore -Segment $alias -ClientMatchKey $ClientMatchKey
                if ($score -gt $bestScore) {
                    $bestScore = $score
                    $bestSegment = $alias
                }
            }
        }
    }
    if ($bestScore -lt 85) {
        $domainScore = Get-KeeperLoginDomainScore -Login $Record.Login -ClientMatchKey $ClientMatchKey
        if ($domainScore -gt $bestScore) {
            $bestScore = $domainScore
            $bestSegment = Get-KeeperEmailDomainStem $Record.Login
        }
    }
    if ($bestScore -lt 80) { return $null }
    if (-not [string]$Record.Login) { return $null }
    if ($Record.PSObject.Properties['HasPassword'] -and -not $Record.HasPassword) { return $null }
    if ($Record.PSObject.Properties['HasTotp'] -and -not $Record.HasTotp) { return $null }
    $leaves = New-Object System.Collections.Generic.List[string]
    foreach ($path in @(([string]$Record.Folder) -split '\s+\|\|\s+')) {
        $parts = @([regex]::Split([string]$path, '[\\/]+') | Where-Object { ([string]$_).Trim() })
        if ($parts.Count -gt 0) { $leaves.Add(([string]$parts[-1]).Trim()) }
    }
    $usableLeaves = @($leaves | Where-Object { (Get-KeeperMatchKey $_) -notmatch '(^| )users$' })
    if ($leaves.Count -gt 0 -and $usableLeaves.Count -eq 0) { return $null }
    $is365 = Test-Keeper365Text $Record.Title
    if (-not $is365) {
        foreach ($segment in $segments) {
            if (Test-Keeper365Text $segment) { $is365 = $true; break }
        }
    }
    if (-not $is365) { return $null }
    $kinds = New-Object System.Collections.Generic.List[string]
    $titleKind = Get-KeeperTextKind $Record.Title
    if ($titleKind) { $kinds.Add($titleKind) }
    foreach ($segment in $segments) {
        if (@(Get-KeeperSegmentAliases $segment) -contains $bestSegment) { continue }
        $segmentKind = Get-KeeperTextKind $segment
        if ($segmentKind) { $kinds.Add($segmentKind) }
    }
    $kind = ''
    if ($kinds -contains 'break-glass') { $kind = 'break-glass' }
    elseif ($kinds -contains 'river-run') { $kind = 'river-run' }
    elseif ($kinds -contains 'global-admin') { $kind = 'global-admin' }
    else { $kind = 'm365' }
    [pscustomobject]@{
        Uid       = $Record.Uid
        Title     = $Record.Title
        Folder    = $Record.Folder
        Login     = $Record.Login
        HasPassword = [bool]$Record.HasPassword
        HasTotp   = [bool]$Record.HasTotp
        Kind      = $kind
        Score     = $bestScore
        AnchorKey = (Get-KeeperFolderKey $bestSegment)
    }
}

function ConvertTo-KeeperChoice {
    param($Record)
    [ordered]@{
        recordUid = [string]$Record.Uid
        title     = [string]$Record.Title
        login     = [string]$Record.Login
        hasPassword = [bool]$Record.HasPassword
        hasTotp   = [bool]$Record.HasTotp
        kind      = [string]$Record.Kind
        folder    = [string]$Record.Folder
    }
}

function New-KeeperLoginDecision {
    param(
        [string]$Status,
        [string]$Source = '',
        [string]$Reason = '',
        $Record = $null,
        [object[]]$Choices = @()
    )
    $choiceList = @($Choices)
    [ordered]@{
        status    = $Status
        source    = $Source
        reason    = $Reason
        recordUid = if ($Record) { [string]$Record.Uid } else { '' }
        title     = if ($Record) { [string]$Record.Title } else { '' }
        login     = if ($Record) { [string]$Record.Login } else { '' }
        hasPassword = if ($Record) { [bool]$Record.HasPassword } else { $false }
        hasTotp   = if ($Record) { [bool]$Record.HasTotp } else { $false }
        kind      = if ($Record) { [string]$Record.Kind } else { '' }
        folder    = if ($Record) { [string]$Record.Folder } else { '' }
        choices   = @($choiceList)
    }
}

function Get-KeeperClientMatchKeys {
    param(
        [string]$ClientName,
        [string[]]$AliasNames = @()
    )
    $keys = New-Object System.Collections.Generic.List[string]
    foreach ($name in @($ClientName) + @($AliasNames)) {
        $key = Get-KeeperMatchKey ([string]$name)
        if ($key -and -not $keys.Contains($key)) { [void]$keys.Add($key) }
    }
    return @($keys.ToArray())
}

function Get-KeeperClientPool {
    param(
        [string]$ClientName,
        [string[]]$AliasNames = @(),
        [object[]]$Records = @()
    )
    $keys = @(Get-KeeperClientMatchKeys -ClientName $ClientName -AliasNames $AliasNames)
    if ($keys.Count -eq 0) { return $null }
    # Resolving a login scans the whole vault twice (saved choice, then the pick). On a slow host each
    # scan takes seconds and blocks the single-threaded runner, so reuse the result for the same records.
    $poolKey = ($keys -join '|')
    $cached = $script:KeeperPoolCache
    if ($cached -and $cached.Key -eq $poolKey -and [object]::ReferenceEquals($cached.Records, $Records)) {
        return $cached.Value
    }
    $placed = New-Object System.Collections.Generic.List[object]
    foreach ($row in @($Records)) {
        if (-not $row) { continue }
        $record = ConvertTo-KeeperLoginRecord $row
        if (-not $record.Uid) { continue }
        $placement = $null
        foreach ($key in $keys) {
            $candidate = Get-KeeperRecordPlacement -Record $record -ClientMatchKey $key
            if (-not $candidate) { continue }
            if (-not $placement -or $candidate.Score -gt $placement.Score) { $placement = $candidate }
        }
        if ($placement) { $placed.Add($placement) }
    }
    if ($placed.Count -eq 0) {
        $script:KeeperPoolCache = @{ Key = $poolKey; Records = $Records; Value = $null }
        return $null
    }
    $top = ($placed | Measure-Object -Property Score -Maximum).Maximum
    $pool = @($placed | Where-Object { $_.Score -eq $top })
    $anchorKeys = @($pool | ForEach-Object { $_.AnchorKey } | Select-Object -Unique)
    $result = [pscustomobject]@{
        Pool      = $pool
        FolderTie = ($anchorKeys.Count -gt 1)
    }
    $script:KeeperPoolCache = @{ Key = $poolKey; Records = $Records; Value = $result }
    return $result
}

function Select-KeeperClientLogin {
    [CmdletBinding()]
    param(
        [string]$ClientName,
        [string[]]$AliasNames = @(),
        [object[]]$Records = @(),
        [string]$PreferredUid = '',
        [string]$SelectedUid = ''
    )

    $found = Get-KeeperClientPool -ClientName $ClientName -AliasNames $AliasNames -Records $Records
    if (-not $found) {
        $why = if (-not (Get-KeeperClientMatchKeys -ClientName $ClientName -AliasNames $AliasNames)) {
            'No client name to match in Keeper.'
        } else {
            "No Microsoft 365 record was found under $ClientName in Keeper."
        }
        return New-KeeperLoginDecision -Status 'none' -Reason $why
    }
    $pool = @($found.Pool)
    $folderTie = [bool]$found.FolderTie

    if ($SelectedUid) {
        $picked = @($pool | Where-Object { $_.Uid -eq $SelectedUid } | Select-Object -First 1)
        if ($picked.Count -eq 1) {
            return New-KeeperLoginDecision -Status 'selected' -Source 'chosen' -Record $picked[0]
        }
        return New-KeeperLoginDecision -Status 'none' -Reason 'That Keeper record is not an admin login under this client.'
    }

    if ($PreferredUid) {
        $saved = @($pool | Where-Object { $_.Uid -eq $PreferredUid } | Select-Object -First 1)
        if ($saved.Count -eq 1) {
            return New-KeeperLoginDecision -Status 'selected' -Source 'remembered' -Record $saved[0]
        }
    }

    $rivers = @($pool | Where-Object { $_.Kind -eq 'river-run' })
    $admins = @($pool | Where-Object { $_.Kind -eq 'global-admin' })
    $generic = @($pool | Where-Object { $_.Kind -eq 'm365' })
    $glass = @($pool | Where-Object { $_.Kind -eq 'break-glass' })
    $choices = @($rivers + $admins + $generic + $glass | ForEach-Object { ConvertTo-KeeperChoice $_ })

    if ($folderTie -or $rivers.Count -gt 1 -or ($rivers.Count -eq 0 -and ($admins.Count + $generic.Count) -gt 1) -or ($rivers.Count -eq 0 -and $admins.Count -eq 0 -and $generic.Count -eq 0 -and $glass.Count -gt 0)) {
        if ($choices.Count -gt 12) {
            return New-KeeperLoginDecision -Status 'none' -Reason "Too many Keeper records match $ClientName. The sign-in window will open without a saved account." -Choices @($choices | Select-Object -First 12)
        }
        $reason = "Several Microsoft 365 records match $ClientName."
        if ($folderTie) { $reason = "More than one Keeper folder matches $ClientName." }
        elseif ($rivers.Count -gt 1) { $reason = "More than one River Run 365 record is under $ClientName." }
        elseif ($rivers.Count -eq 0 -and $admins.Count -gt 1) { $reason = "No River Run 365 record. More than one 365 admin record is under $ClientName." }
        elseif ($rivers.Count -eq 0 -and $admins.Count -eq 0 -and $generic.Count -gt 1) { $reason = "More than one Microsoft 365 record is under $ClientName." }
        elseif ($glass.Count -gt 0 -and $rivers.Count -eq 0 -and $admins.Count -eq 0 -and $generic.Count -eq 0) { $reason = "The only Microsoft 365 records under $ClientName are break-glass. Choose one to use it." }
        return New-KeeperLoginDecision -Status 'choose' -Reason $reason -Choices $choices
    }

    if ($rivers.Count -eq 1) {
        return New-KeeperLoginDecision -Status 'selected' -Source 'river-run' -Record $rivers[0]
    }
    if ($admins.Count -eq 1) {
        return New-KeeperLoginDecision -Status 'selected' -Source 'global-admin' -Record $admins[0]
    }
    if ($generic.Count -eq 1) {
        return New-KeeperLoginDecision -Status 'selected' -Source 'm365' -Record $generic[0]
    }
    return New-KeeperLoginDecision -Status 'none' -Reason "No Microsoft 365 record was found under $ClientName in Keeper."
}

function Get-KeeperLoginPaths {
    $projectRoot = Split-Path $PSScriptRoot -Parent
    $runner = Join-Path $projectRoot 'web-runner'
    [pscustomobject]@{
        Index    = Join-Path $runner 'keeper-vault.index.json'
        Status   = Join-Path $runner 'keeper-vault.status.json'
        Settings = Join-Path $runner 'keeper-login.settings.json'
        Script   = Join-Path $PSScriptRoot 'KeeperVaultIndex.py'
    }
}

function Get-KeeperPython {
    param([bool]$OnWindows = ($env:OS -eq 'Windows_NT'))
    $names = if ($OnWindows) { @('py') } else { @('py', 'python3', 'python') }
    foreach ($name in $names) {
        $cmd = Get-Command $name -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($cmd) { return $cmd }
    }
    return $null
}

# True while the hunter's Reconnect Keeper vault sign-in is running. Commander rotates its saved
# session on each login, so a second Commander process during the sign-in could undo it.
function Test-KeeperSigninBusy {
    param([string]$StatePath = '')
    if (-not $StatePath) {
        $root = [string]$env:XOA_KEEPER_SIGNIN_DIR
        if (-not $root) { $root = Join-Path ([System.IO.Path]::GetTempPath()) 'xoa-keeper-signin' }
        $StatePath = Join-Path $root 'state.json'
    }
    if (-not (Test-Path -LiteralPath $StatePath)) { return $false }
    try {
        $state = Get-Content -LiteralPath $StatePath -Raw -Encoding UTF8 -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
    } catch { return $false }
    if (@('done', 'error', 'cancelled') -contains [string]$state.step) { return $false }
    $age = (Get-Date) - (Get-Item -LiteralPath $StatePath).LastWriteTime
    if ($age.TotalMinutes -ge 30) { return $false }
    $id = 0
    [void][int]::TryParse([string]$state.pid, [ref]$id)
    if ($id -le 0) { return ($age.TotalSeconds -lt 60) }
    return [bool](Get-Process -Id $id -ErrorAction SilentlyContinue)
}

function Update-KeeperVaultIndex {
    param(
        [string]$IndexPath,
        [string]$StatusPath,
        [int]$MaxAgeMinutes = 30,
        # After a failed refresh, skip Keeper Commander for this many minutes. Each failed attempt blocks
        # the single-threaded runner for 20 s or more, so repeating it on every lookup stalls the hunter.
        [int]$RetryAfterFailureMinutes = 10,
        [string]$FailureStampPath = (Join-Path ([System.IO.Path]::GetTempPath()) 'xoa-keeper-refresh-failed.stamp')
    )
    if ((Test-Path -LiteralPath $IndexPath) -and $MaxAgeMinutes -gt 0) {
        $age = (Get-Date) - (Get-Item -LiteralPath $IndexPath).LastWriteTime
        if ($age.TotalMinutes -lt $MaxAgeMinutes) { return }
    }
    if ($RetryAfterFailureMinutes -gt 0 -and (Test-Path -LiteralPath $FailureStampPath)) {
        $sinceFailure = (Get-Date) - (Get-Item -LiteralPath $FailureStampPath).LastWriteTime
        if ($sinceFailure.TotalMinutes -ge 0 -and $sinceFailure.TotalMinutes -lt $RetryAfterFailureMinutes) {
            $last = ''
            try { $last = (Get-Content -LiteralPath $FailureStampPath -Raw -ErrorAction Stop).Trim() } catch { $last = '' }
            if ($last -ne 'keeper-not-signed-in') { $last = 'keeper-sync-failed' }
            throw $last
        }
    }
    if (Test-KeeperSigninBusy) { throw 'keeper-signin-in-progress' }
    $failure = ''
    try {
        $py = Get-KeeperPython
        if (-not $py) { throw 'keeper-sync-failed' }
        $paths = Get-KeeperLoginPaths
        $outLog = Join-Path ([System.IO.Path]::GetTempPath()) ("keeper-index-" + [guid]::NewGuid().ToString('N') + '.log')
        $errLog = "$outLog.err"
        try {
            & $py.Source -u $paths.Script --out $IndexPath --status $StatusPath 1> $outLog 2> $errLog
            if ($LASTEXITCODE -eq 2) { throw 'keeper-not-signed-in' }
            if ($LASTEXITCODE -ne 0) { throw 'keeper-sync-failed' }
        } finally {
            Remove-Item -LiteralPath $outLog, $errLog -Force -ErrorAction SilentlyContinue
        }
    } catch {
        $failure = [string]$_.Exception.Message
        try { Set-Content -LiteralPath $FailureStampPath -Value $failure -Encoding ascii -Force } catch { }
        throw
    }
    Remove-Item -LiteralPath $FailureStampPath -Force -ErrorAction SilentlyContinue
}

function Read-KeeperVaultRecords {
    param(
        [string]$IndexPath,
        [string]$StatusPath,
        [int]$MaxAgeMinutes = 30
    )
    $refreshError = ''
    try {
        Update-KeeperVaultIndex -IndexPath $IndexPath -StatusPath $StatusPath -MaxAgeMinutes $MaxAgeMinutes
    } catch {
        # Keeper Commander may need an interactive sign-in. Use the last saved index instead of failing.
        $refreshError = [string]$_.Exception.Message
    }
    if (-not (Test-Path -LiteralPath $IndexPath)) {
        if ($refreshError) { throw $refreshError }
        throw 'keeper-sync-failed'
    }
    $script:KeeperVaultIndexStale = [bool]$refreshError
    $script:KeeperVaultIndexRefreshError = $refreshError
    $payload = Get-Content -LiteralPath $IndexPath -Raw -Encoding UTF8 | ConvertFrom-Json
    $rows = @()
    if ($payload -and $payload.PSObject.Properties['records']) { $rows = @($payload.records) }
    return @($rows | ForEach-Object { ConvertTo-KeeperLoginRecord $_ })
}

function Read-KeeperLoginSettings {
    param([string]$SettingsPath)
    $map = @{}
    if (-not (Test-Path -LiteralPath $SettingsPath)) { return $map }
    try {
        $saved = Get-Content -LiteralPath $SettingsPath -Raw -Encoding UTF8 | ConvertFrom-Json
    } catch {
        return $map
    }
    if (-not $saved -or -not $saved.PSObject.Properties['clients'] -or -not $saved.clients) { return $map }
    foreach ($prop in @($saved.clients.PSObject.Properties)) {
        $map[$prop.Name] = $prop.Value
    }
    return $map
}

function Get-KeeperPreferredUid {
    param(
        [string]$ClientName,
        [string[]]$AliasNames = @(),
        [object[]]$Records,
        [hashtable]$Settings
    )
    $found = Get-KeeperClientPool -ClientName $ClientName -AliasNames $AliasNames -Records $Records
    if (-not $found) { return '' }
    $known = @{}
    foreach ($row in @($found.Pool)) { $known[[string]$row.Uid] = $true }
    $key = Get-KeeperMatchKey $ClientName
    $exact = $null
    if ($key -and $Settings.ContainsKey($key)) { $exact = $Settings[$key] }
    if ($exact -and $exact.recordUid -and $known.ContainsKey([string]$exact.recordUid)) {
        return [string]$exact.recordUid
    }
    $newestUid = ''
    $newestAt = [datetime]::MinValue
    foreach ($entry in @($Settings.Values)) {
        if (-not $entry -or -not $entry.recordUid) { continue }
        $uid = [string]$entry.recordUid
        if (-not $known.ContainsKey($uid)) { continue }
        $at = [datetime]::MinValue
        try { if ($entry.savedAt) { $at = [datetime]$entry.savedAt } } catch { }
        if (-not $newestUid -or $at -gt $newestAt) {
            $newestUid = $uid
            $newestAt = $at
        }
    }
    return $newestUid
}

function Resolve-KeeperCompanyAliasNames {
    param([string]$ClientName)
    $query = ([string]$ClientName).Trim()
    if (-not $query) { return @() }
    if (-not $script:KeeperCompanyAliasCache) { $script:KeeperCompanyAliasCache = @{} }
    $cacheKey = Get-KeeperMatchKey $query
    if (-not $cacheKey) { $cacheKey = $query.ToLowerInvariant() }
    if ($script:KeeperCompanyAliasCache.ContainsKey($cacheKey)) {
        return @($script:KeeperCompanyAliasCache[$cacheKey])
    }
    $aliases = @()
    try {
        if (-not (Get-Command Get-ConnectWiseManageCompanyAliases -ErrorAction SilentlyContinue)) {
            $modulePath = Join-Path $PSScriptRoot 'ConnectWiseManage.psm1'
            if (Test-Path -LiteralPath $modulePath) {
                Import-Module $modulePath -ErrorAction SilentlyContinue
            }
        }
        if (Get-Command Get-ConnectWiseManageCompanyAliases -ErrorAction SilentlyContinue) {
            $aliases = @(Get-ConnectWiseManageCompanyAliases -CompanyName $query | Where-Object { $_ })
        }
    } catch {
        $aliases = @()
    }
    $script:KeeperCompanyAliasCache[$cacheKey] = @($aliases)
    return @($aliases)
}

function Resolve-KeeperClientLogin {
    [CmdletBinding()]
    param(
        [string]$ClientName,
        [string[]]$AliasNames,
        [string]$SelectedUid = '',
        [string]$IndexPath,
        [string]$StatusPath,
        [string]$SettingsPath,
        [int]$MaxAgeMinutes = 30,
        [string]$TicketText = '',
        [string]$AiSettingsPath = '',
        [scriptblock]$HatzRequest,
        [switch]$AskHatz
    )
    # The hunter's Reconnect Keeper vault button rides this route (POST /api/keeper/login) so it works
    # without a web runner restart. The request JSON travels in the ticket field.
    if ($ClientName -eq '::keeper-vault-signin') {
        Import-Module (Join-Path $PSScriptRoot 'KeeperVaultSignin.psm1') -Force
        return Invoke-KeeperVaultSigninRequest -RequestJson $TicketText
    }
    $paths = Get-KeeperLoginPaths
    if (-not $IndexPath) { $IndexPath = $paths.Index }
    if (-not $StatusPath) { $StatusPath = $paths.Status }
    if (-not $SettingsPath) { $SettingsPath = $paths.Settings }
    try {
        $records = @(Read-KeeperVaultRecords -IndexPath $IndexPath -StatusPath $StatusPath -MaxAgeMinutes $MaxAgeMinutes)
    } catch {
        $code = [string]$_.Exception.Message
        $reason = 'Keeper vault could not be read. The sign-in window will open without a saved account.'
        if ($code -eq 'keeper-not-signed-in') {
            $reason = 'Keeper Commander is not signed in on this PC. Click Reconnect Keeper vault to sign it back in. The sign-in window will open without a saved account.'
        }
        return New-KeeperLoginDecision -Status 'unavailable' -Reason $reason
    }
    if (-not $PSBoundParameters.ContainsKey('AliasNames')) {
        $AliasNames = @(Resolve-KeeperCompanyAliasNames -ClientName $ClientName)
    }
    $aliasList = New-Object System.Collections.Generic.List[string]
    foreach ($name in @($AliasNames)) {
        $alias = ([string]$name).Trim()
        if ($alias -and -not $aliasList.Contains($alias)) { [void]$aliasList.Add($alias) }
    }
    foreach ($domain in @(Get-KeeperTicketDomainNames -TicketText $TicketText)) {
        if (-not $aliasList.Contains($domain)) { [void]$aliasList.Add($domain) }
    }
    $AliasNames = @($aliasList.ToArray())
    $preferred = ''
    if (-not $SelectedUid) {
        $settings = Read-KeeperLoginSettings -SettingsPath $SettingsPath
        $preferred = Get-KeeperPreferredUid -ClientName $ClientName -AliasNames $AliasNames -Records $records -Settings $settings
    }
    $decision = Select-KeeperClientLogin -ClientName $ClientName -AliasNames $AliasNames -Records $records -PreferredUid $preferred -SelectedUid $SelectedUid
    if ($script:KeeperVaultIndexStale -and $decision -is [System.Collections.IDictionary]) {
        $savedAt = ''
        try { $savedAt = (Get-Item -LiteralPath $IndexPath).LastWriteTime.ToString('yyyy-MM-dd HH:mm') } catch { }
        $staleNote = 'Using the saved Keeper vault index'
        if ($savedAt) { $staleNote += " from $savedAt" }
        $staleNote += '. Keeper Commander could not refresh it. Click Reconnect Keeper vault to sign it back in.'
        $decision['stale'] = $true
        if ([string]$decision['reason']) { $decision['reason'] = ([string]$decision['reason']).TrimEnd() + ' ' + $staleNote }
        else { $decision['reason'] = $staleNote }
    }

    if ($SelectedUid -or -not $AskHatz -or $decision.status -eq 'selected' -or $decision.status -eq 'unavailable') {
        return $decision
    }
    return Complete-KeeperLoginWithHatz -Decision $decision -ClientName $ClientName -TicketText $TicketText -Records $records -SettingsPath $AiSettingsPath -Request $HatzRequest
}

function Save-KeeperClientLoginPreference {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$ClientName,
        [Parameter(Mandatory = $true)][string]$RecordUid,
        [string[]]$AliasNames,
        [string]$IndexPath,
        [string]$StatusPath,
        [string]$SettingsPath
    )
    $paths = Get-KeeperLoginPaths
    if (-not $IndexPath) { $IndexPath = $paths.Index }
    if (-not $StatusPath) { $StatusPath = $paths.Status }
    if (-not $SettingsPath) { $SettingsPath = $paths.Settings }
    $records = @(Read-KeeperVaultRecords -IndexPath $IndexPath -StatusPath $StatusPath -MaxAgeMinutes 30)
    if (-not $PSBoundParameters.ContainsKey('AliasNames')) {
        $AliasNames = @(Resolve-KeeperCompanyAliasNames -ClientName $ClientName)
    }
    $decision = Select-KeeperClientLogin -ClientName $ClientName -AliasNames $AliasNames -Records $records -SelectedUid $RecordUid
    if ($decision.status -ne 'selected' -or $decision.recordUid -ne $RecordUid) {
        throw 'keeper-record-not-for-client'
    }
    $key = Get-KeeperMatchKey $ClientName
    if (-not $key) { throw 'keeper-record-not-for-client' }
    $settings = Read-KeeperLoginSettings -SettingsPath $SettingsPath
    $settings[$key] = [pscustomobject]@{
        recordUid = $RecordUid
        savedAt   = (Get-Date).ToUniversalTime().ToString('o')
    }
    $folder = Split-Path -Parent $SettingsPath
    if ($folder -and -not (Test-Path -LiteralPath $folder)) {
        New-Item -ItemType Directory -Path $folder -Force | Out-Null
    }
    @{ clients = $settings } | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $SettingsPath -Encoding UTF8
    return $decision
}

function New-KeeperSearchIndex {
    param([object[]]$Records = @())
    $items = New-Object System.Collections.Generic.List[object]
    $exact = @{}
    $byToken = @{}
    foreach ($row in @($Records)) {
        if (-not $row) { continue }
        $record = ConvertTo-KeeperLoginRecord $row
        if (-not $record.Uid) { continue }
        $segments = New-Object System.Collections.Generic.List[object]
        foreach ($path in @(([string]$record.Folder) -split '\s+\|\|\s+')) {
            foreach ($segment in @([regex]::Split([string]$path, '[\\/]+'))) {
                $name = ([string]$segment).Trim()
                if (-not $name) { continue }
                $key = Get-KeeperFolderKey $name
                if (-not $key) { continue }
                $tokens = @($key.Split(' ') | Where-Object { $_ })
                $segments.Add([pscustomobject]@{ Key = $key; Tokens = $tokens })
                $itemIndex = $items.Count
                if (-not $exact.ContainsKey($key)) { $exact[$key] = New-Object System.Collections.Generic.List[int] }
                $exact[$key].Add($itemIndex)
                foreach ($token in $tokens) {
                    if ($token.Length -lt 5) { continue }
                    if (-not $byToken.ContainsKey($token)) { $byToken[$token] = New-Object System.Collections.Generic.List[int] }
                    $byToken[$token].Add($itemIndex)
                }
            }
        }
        $items.Add([pscustomobject]@{ Record = $record; Segments = $segments })
    }
    [pscustomobject]@{ Items = $items; Exact = $exact; ByToken = $byToken }
}

function Get-KeeperSearchRecords {
    param(
        $Index,
        [string]$ClientName
    )
    $clientKey = Get-KeeperMatchKey $ClientName
    if (-not $clientKey -or -not $Index) { return @() }
    $ids = New-Object 'System.Collections.Generic.HashSet[int]'
    if ($Index.Exact.ContainsKey($clientKey)) {
        foreach ($id in $Index.Exact[$clientKey]) { [void]$ids.Add($id) }
    }
    $clientTokens = @($clientKey.Split(' ') | Where-Object { $_ })
    $long = @($clientTokens | Where-Object { $_.Length -ge 5 } | Sort-Object Length -Descending)
    if ($long.Count -gt 0 -and $Index.ByToken.ContainsKey($long[0])) {
        foreach ($id in $Index.ByToken[$long[0]]) {
            if ($ids.Contains($id)) { continue }
            foreach ($segment in $Index.Items[$id].Segments) {
                $missing = $false
                foreach ($token in $clientTokens) {
                    if ($segment.Tokens -notcontains $token) { $missing = $true; break }
                }
                if ($missing) { continue }
                $extra = 0
                foreach ($token in $segment.Tokens) {
                    if ($clientTokens -notcontains $token) { $extra++ }
                }
                if ($extra -le 1) { [void]$ids.Add($id); break }
            }
        }
    }
    foreach ($token in @($clientTokens | Where-Object { $_.Length -ge 6 })) {
        if (-not $Index.ByToken.ContainsKey($token)) { continue }
        foreach ($id in $Index.ByToken[$token]) {
            if ($ids.Contains($id)) { continue }
            foreach ($segment in $Index.Items[$id].Segments) {
                if ((Get-KeeperClientScore -Segment $segment.Key -ClientMatchKey $clientKey) -ge 80) {
                    [void]$ids.Add($id)
                    break
                }
            }
        }
    }
    for ($id = 0; $id -lt $Index.Items.Count; $id++) {
        if ($ids.Contains($id)) { continue }
        if ((Get-KeeperLoginDomainScore -Login $Index.Items[$id].Record.Login -ClientMatchKey $clientKey) -ge 82) {
            [void]$ids.Add($id)
        }
    }
    $records = foreach ($id in $ids) { $Index.Items[$id].Record }
    return @($records)
}

function Resolve-KeeperNamedLogins {
    param(
        [string[]]$ClientNames = @(),
        [object[]]$Records = @(),
        $Settings = @{}
    )
    $search = New-KeeperSearchIndex -Records $Records
    $rows = foreach ($name in @($ClientNames)) {
        $client = ([string]$name).Trim()
        if (-not $client) { continue }
        $candidates = @(Get-KeeperSearchRecords -Index $search -ClientName $client)
        $preferred = ''
        if ($Settings) {
            $preferred = Get-KeeperPreferredUid -ClientName $client -Records $candidates -Settings $Settings
        }
        $decision = Select-KeeperClientLogin -ClientName $client -Records $candidates -PreferredUid $preferred
        [ordered]@{
            client    = $client
            status    = [string]$decision.status
            source    = [string]$decision.source
            reason    = [string]$decision.reason
            recordUid = [string]$decision.recordUid
            title     = [string]$decision.title
            login     = [string]$decision.login
            hasPassword = [bool]$decision.hasPassword
            hasTotp   = [bool]$decision.hasTotp
            kind      = [string]$decision.kind
            choices   = @($decision.choices)
        }
    }
    return @($rows)
}

function Resolve-KeeperWcmLogins {
    param([string[]]$ClientNames = @())
    $paths = Get-KeeperLoginPaths
    $records = @(Read-KeeperVaultRecords -IndexPath $paths.Index -StatusPath $paths.Status -MaxAgeMinutes 30)
    $settings = Read-KeeperLoginSettings -SettingsPath $paths.Settings
    return Resolve-KeeperNamedLogins -ClientNames $ClientNames -Records $records -Settings $settings
}

function Get-KeeperRecordPasswords {
    param([string[]]$RecordUids = @())
    $paths = Get-KeeperLoginPaths
    $allowed = @{}
    if (Test-Path -LiteralPath $paths.Index) {
        $index = Get-Content -LiteralPath $paths.Index -Raw -Encoding UTF8 | ConvertFrom-Json
        foreach ($row in @($index.records)) {
            $uid = [string]$row.uid
            if ($uid) { $allowed[$uid] = $true }
        }
    }
    $wanted = @($RecordUids | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ -and $allowed.ContainsKey($_) } | Select-Object -Unique)
    if ($wanted.Count -eq 0) { return @() }
    if (Test-KeeperSigninBusy) { throw 'Keeper vault could not be read.' }
    $listFile = Join-Path ([System.IO.Path]::GetTempPath()) ("keeper-uids-" + [guid]::NewGuid().ToString('N') + '.txt')
    $py = Get-KeeperPython
    if (-not $py) { throw 'Keeper vault could not be read.' }
    try {
        Set-Content -LiteralPath $listFile -Value $wanted -Encoding utf8NoBOM
        $json = & $py.Source -u $paths.Script --passwords-file $listFile 2>$null
        if ($LASTEXITCODE -ne 0 -or -not $json) { throw 'Keeper vault could not be read.' }
        $parsed = $json | ConvertFrom-Json
        return @($parsed.records)
    } finally {
        Remove-Item -LiteralPath $listFile -Force -ErrorAction SilentlyContinue
    }
}

function Get-KeeperSigninMaterial {
    param([Parameter(Mandatory = $true)][string]$RecordUid)
    $paths = Get-KeeperLoginPaths
    $uid = $RecordUid.Trim()
    if (-not $uid) { throw 'Keeper vault could not be read.' }
    if (Test-KeeperSigninBusy) { throw 'Keeper vault could not be read.' }
    $listFile = Join-Path ([System.IO.Path]::GetTempPath()) ("keeper-uids-" + [guid]::NewGuid().ToString('N') + '.txt')
    $py = Get-KeeperPython
    if (-not $py) { throw 'Keeper vault could not be read.' }
    try {
        Set-Content -LiteralPath $listFile -Value $uid -Encoding utf8NoBOM
        $json = & $py.Source -u $paths.Script --signin-file $listFile 2>$null
        if ($LASTEXITCODE -ne 0 -or -not $json) { throw 'Keeper vault could not be read.' }
        $parsed = $json | ConvertFrom-Json
        $row = @($parsed.records | Where-Object { [string]$_.recordUid -eq $uid } | Select-Object -First 1)
        if ($row.Count -ne 1) { throw 'Keeper vault could not be read.' }
        return $row[0]
    } finally {
        Remove-Item -LiteralPath $listFile -Force -ErrorAction SilentlyContinue
    }
}

function Test-KeeperUsersLeaf {
    param([string]$Folder)
    $leaves = New-Object System.Collections.Generic.List[string]
    foreach ($path in @(([string]$Folder) -split '\s+\|\|\s+')) {
        $parts = @([regex]::Split([string]$path, '[\\/]+') | Where-Object { ([string]$_).Trim() })
        if ($parts.Count -gt 0) { $leaves.Add(([string]$parts[-1]).Trim()) }
    }
    if ($leaves.Count -eq 0) { return $false }
    $usable = @($leaves | Where-Object { (Get-KeeperMatchKey $_) -notmatch '(^| )users$' })
    return $usable.Count -eq 0
}

function Get-KeeperLooseCandidates {
    param(
        [string]$ClientName,
        [string]$TicketText,
        [object[]]$Records = @()
    )
    $ignore = @('microsoft', 'office', 'admin', 'river', 'account', 'login', 'global', 'break', 'glass', 'migration', 'temporary', 'users', 'user', 'password', 'ticket', 'company', 'client')
    $tokens = @(Get-KeeperMatchKey "$ClientName $TicketText").Split(' ') | Where-Object { $_ -and $_.Length -ge 4 -and $ignore -notcontains $_ }
    $tokens = @($tokens | Select-Object -Unique)
    $long = @($tokens | Where-Object { $_.Length -ge 5 })
    if ($long.Count -eq 0 -and $tokens.Count -lt 2) { return @() }
    $ranked = New-Object System.Collections.Generic.List[object]
    $found = New-Object System.Collections.Generic.List[object]
    foreach ($row in @($Records)) {
        if (-not $row) { continue }
        $record = ConvertTo-KeeperLoginRecord $row
        if (-not $record.Uid -or -not $record.Login -or -not $record.HasPassword -or -not $record.HasTotp) { continue }
        if (Test-KeeperUsersLeaf $record.Folder) { continue }
        $is365 = (Test-Keeper365Text $record.Title) -or (Test-Keeper365Text $record.Folder)
        if (-not $is365) { continue }
        $hay = Get-KeeperMatchKey "$($record.Title) $($record.Folder)"
        $hayTokens = @($hay.Split(' ') | Where-Object { $_ })
        $overlap = @($tokens | Where-Object { $hayTokens -contains $_ })
        $overlapLong = @($overlap | Where-Object { $_.Length -ge 5 })
        if ($overlapLong.Count -eq 0 -and $overlap.Count -lt 2) { continue }
        $kind = Get-KeeperTextKind $record.Title
        if (-not $kind) {
            foreach ($path in @(([string]$record.Folder) -split '\s+\|\|\s+')) {
                foreach ($segment in @([regex]::Split([string]$path, '[\\/]+'))) {
                    $kind = Get-KeeperTextKind $segment
                    if ($kind) { break }
                }
                if ($kind) { break }
            }
        }
        if (-not $kind) { $kind = 'm365' }
        $ranked.Add([pscustomobject]@{
            Score = $overlap.Count
            Choice = (ConvertTo-KeeperChoice ([pscustomobject]@{
                Uid = $record.Uid; Title = $record.Title; Folder = $record.Folder
                Login = $record.Login; HasPassword = $record.HasPassword; HasTotp = $record.HasTotp; Kind = $kind
            }))
        })
    }
    foreach ($item in @($ranked | Sort-Object Score -Descending | Select-Object -First 15)) {
        $found.Add($item.Choice)
    }
    return $found.ToArray()
}

function Get-KeeperHatzCandidates {
    param(
        $Decision,
        [string]$ClientName,
        [string]$TicketText,
        [object[]]$Records = @()
    )
    $listed = New-Object System.Collections.Generic.List[object]
    foreach ($choice in @($Decision.choices)) {
        if ($choice -and [string]$choice.recordUid -and [string]$choice.login) { $listed.Add($choice) }
        if ($listed.Count -ge 12) { break }
    }
    if ($listed.Count -gt 0) { return $listed.ToArray() }
    if ([string]$Decision.status -ne 'none') { return @() }
    return @(Get-KeeperLooseCandidates -ClientName $ClientName -TicketText $TicketText -Records $Records)
}

function ConvertFrom-KeeperHatzChoice {
    param(
        [string]$Reply,
        [object[]]$Candidates = @()
    )
    $allowed = @{}
    foreach ($candidate in @($Candidates)) {
        $uid = [string]$candidate.recordUid
        if ($uid) { $allowed[$uid] = $true }
    }
    $match = [regex]::Match([string]$Reply, '\{[^{}]*\}')
    if (-not $match.Success) { return '' }
    try { $parsed = $match.Value | ConvertFrom-Json } catch { return '' }
    $confident = $false
    if ($parsed.PSObject.Properties['confident']) { $confident = [bool]$parsed.confident }
    $uid = [string]$parsed.recordUid
    if (-not $confident -or -not $uid -or -not $allowed.ContainsKey($uid)) { return '' }
    return $uid
}

function Send-KeeperHatzPrompt {
    param(
        [string]$SettingsPath,
        [string]$Prompt
    )
    if (-not $SettingsPath -or -not (Test-Path -LiteralPath $SettingsPath)) { return '' }
    try {
        $stored = Get-Content -LiteralPath $SettingsPath -Raw -Encoding UTF8 | ConvertFrom-Json
    } catch { return '' }
    $provider = ([string]$stored.provider).Trim().ToLowerInvariant()
    $key = [string]$stored.apiKey
    if ($provider -ne 'hatz' -or [string]::IsNullOrWhiteSpace($key) -or $key -match '\s') { return '' }
    $model = ([string]$stored.model).Trim()
    if (-not $model) { $model = 'gpt-5.2' }
    $system = @'
You match one Keeper login to a client. Use only the records listed. Reply with one JSON object and nothing else: {"recordUid":"","confident":false}
Set recordUid to one listed id when one record is the Microsoft 365 admin for this client. Prefer kind river-run, then global-admin, then m365. Do not choose break-glass unless it is the only admin record. Do not choose a person mailbox. Set confident to true only when one record is clearly the admin login. Otherwise leave recordUid empty and confident false.
'@
    $body = [ordered]@{
        model     = $model
        max_tokens = 200
        messages  = @(
            [ordered]@{ role = 'system'; content = $system.Trim() }
            [ordered]@{ role = 'user'; content = $Prompt }
        )
    }
    try {
        $response = Invoke-RestMethod -Method Post -Uri 'https://ai.hatz.ai/v1/chat/completions' -Headers @{ 'X-API-Key' = $key } -Body ($body | ConvertTo-Json -Depth 6 -Compress) -ContentType 'application/json' -TimeoutSec 45
        $choice = @($response.choices) | Select-Object -First 1
        if ($choice -and $choice.message) { return [string]$choice.message.content }
    } catch { }
    return ''
}

function Complete-KeeperLoginWithHatz {
    [CmdletBinding()]
    param(
        $Decision,
        [string]$ClientName,
        [string]$TicketText = '',
        [object[]]$Records = @(),
        [string]$SettingsPath = '',
        [scriptblock]$Request
    )
    if (-not $Decision -or [string]$Decision.status -eq 'selected' -or [string]$Decision.status -eq 'unavailable') {
        return $Decision
    }
    $candidates = @(Get-KeeperHatzCandidates -Decision $Decision -ClientName $ClientName -TicketText $TicketText -Records $Records)
    if ($candidates.Count -eq 0) { return $Decision }
    $ticket = [string]$TicketText
    if ($ticket.Length -gt 2500) { $ticket = $ticket.Substring(0, 2500) }
    $lines = foreach ($candidate in $candidates) {
        '{0} | {1} | {2} | {3} | {4}' -f $candidate.recordUid, $candidate.kind, $candidate.title, $candidate.folder, $candidate.login
    }
    $prompt = "Client: $ClientName`nTicket:`n$ticket`n`nRecords:`n$($lines -join "`n")"
    $reply = ''
    try {
        if ($Request) { $reply = [string](& $Request $prompt) }
        else { $reply = [string](Send-KeeperHatzPrompt -SettingsPath $SettingsPath -Prompt $prompt) }
    } catch {
        return $Decision
    }
    $uid = ConvertFrom-KeeperHatzChoice -Reply $reply -Candidates $candidates
    if (-not $uid) { return $Decision }
    $picked = $null
    foreach ($candidate in @($candidates)) {
        if ([string]$candidate.recordUid -eq $uid) { $picked = $candidate; break }
    }
    if (-not $picked) { return $Decision }
    $record = [pscustomobject]@{
        Uid         = [string]$picked.recordUid
        Title       = [string]$picked.title
        Folder      = [string]$picked.folder
        Login       = [string]$picked.login
        HasPassword = [bool]$picked.hasPassword
        HasTotp     = [bool]$picked.hasTotp
        Kind        = [string]$picked.kind
    }
    return New-KeeperLoginDecision -Status 'selected' -Source 'hatz' -Reason 'Hatz matched this Keeper login.' -Record $record
}

function Get-KeeperMicrosoftToken {
    param(
        [Parameter(Mandatory = $true)][string]$RecordUid,
        [Parameter(Mandatory = $true)][string]$Login,
        [Parameter(Mandatory = $true)][string[]]$Scopes,
        [string]$TenantId = '',
        [string]$ClientId = '14d82eec-204b-4c2f-b7e8-296a70dab67e',
        [string]$RedirectUri = 'http://localhost',
        $Material = $null
    )
    $uid = $RecordUid.Trim()
    $login = $Login.Trim()
    if (-not $uid -or -not $login) { throw 'Keeper has no authenticator code for this sign-in account.' }
    $material = $null
    $secret = $null
    $totp = $null
    $payload = $null
    $tokenFile = Join-Path ([System.IO.Path]::GetTempPath()) ('eoa-graph-token-' + [guid]::NewGuid().ToString('n'))
    $pidFile = "$tokenFile.pid"
    try {
        # The browser script makes its own code from the TOTP secret, so one Keeper read can serve several sign-ins.
        if ($Material) { $material = $Material }
        else {
            try { $material = Get-KeeperSigninMaterial -RecordUid $uid } catch { throw 'Keeper vault could not be read.' }
        }
        $secret = [string]$material.password
        $totp = [string]$material.totp
        $material = $null
        if (-not $secret) { throw 'Keeper has no password for this sign-in account.' }
        if (-not $totp) { throw 'Keeper has no authenticator code for this sign-in account.' }
        $audience = if ($TenantId) { $TenantId.Trim() } else { 'organizations' }
        $fullScopes = @($Scopes | ForEach-Object {
            $scope = [string]$_
            if ($scope -match '^https://') { $scope } else { "https://graph.microsoft.com/$scope" }
        })
        $scopeText = [uri]::EscapeDataString(($fullScopes -join ' '))
        $hint = [uri]::EscapeDataString($login)
        $client = [uri]::EscapeDataString($ClientId)
        $redirect = [uri]::EscapeDataString($RedirectUri)
        $authorize = "https://login.microsoftonline.com/$audience/oauth2/v2.0/authorize?client_id=$client&response_type=code&redirect_uri=$redirect&response_mode=query&scope=$scopeText&login_hint=$hint&prompt=login"
        $payload = @{
            authorize   = $authorize
            login       = $login
            password    = $secret
            totp        = $totp
            tokenFile   = $tokenFile
            tokenUrl    = "https://login.microsoftonline.com/$audience/oauth2/v2.0/token"
            scope       = ($fullScopes -join ' ')
            clientId    = $ClientId
            redirectUri = $RedirectUri
        } | ConvertTo-Json -Compress -Depth 4
        $secret = $null
        $totp = $null
        $scriptPath = Join-Path $PSScriptRoot 'KeeperMsLogin.mjs'
        $psi = New-Object System.Diagnostics.ProcessStartInfo
        $psi.FileName = 'node'
        $psi.Arguments = '"' + $scriptPath + '"'
        $psi.WorkingDirectory = (Split-Path $PSScriptRoot -Parent)
        $psi.UseShellExecute = $false
        $psi.CreateNoWindow = $true
        $psi.RedirectStandardInput = $true
        $psi.RedirectStandardOutput = $true
        $psi.RedirectStandardError = $true
        Write-Host 'Keeper sign-in: opening a hidden browser.'
        $proc = [System.Diagnostics.Process]::Start($psi)
        $proc.StandardInput.Write($payload)
        $proc.StandardInput.Close()
        $payload = $null
        if (-not $proc.WaitForExit(180000)) {
            try { $proc.Kill() } catch {}
            throw 'Microsoft sign-in timed out.'
        }
        $out = [string]$proc.StandardOutput.ReadToEnd()
        foreach ($line in ([string]$proc.StandardError.ReadToEnd() -split "`r?`n")) {
            if ($line -like 'Keeper sign-in:*') { Write-Host $line.Trim() }
        }
        if ($proc.ExitCode -eq 0 -and (Test-Path -LiteralPath $tokenFile)) {
            $token = [System.IO.File]::ReadAllText($tokenFile).Trim()
            if ($token) { return $token }
        }
        $message = 'Microsoft did not finish the Keeper sign-in.'
        if ($out -match '(?m)^error:\s*(.+)$') { $message = $Matches[1].Trim() }
        throw $message
    }
    finally {
        $payload = $null
        $secret = $null
        $totp = $null
        $material = $null
        if (Test-Path -LiteralPath $pidFile) {
            $browserPid = [string](Get-Content -LiteralPath $pidFile -Raw)
            if ($browserPid -match '^\d+$') { Stop-Process -Id ([int]$browserPid) -Force -ErrorAction SilentlyContinue }
            Remove-Item -LiteralPath $pidFile -Force -ErrorAction SilentlyContinue
        }
        if (Test-Path -LiteralPath $tokenFile) { Remove-Item -LiteralPath $tokenFile -Force -ErrorAction SilentlyContinue }
    }
}

Export-ModuleMember -Function Select-KeeperClientLogin, Resolve-KeeperClientLogin, Save-KeeperClientLoginPreference, Resolve-KeeperNamedLogins, Resolve-KeeperWcmLogins, Get-KeeperRecordPasswords, Get-KeeperSigninMaterial, Complete-KeeperLoginWithHatz, Get-KeeperMicrosoftToken
