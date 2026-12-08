function Get-MultiAccountHunterSettings {
    [CmdletBinding()]
    param(
        [string]$SettingsPath = ''
    )
    
    $defaults = @{
        MaxAllAccountsLimit = 500
        LlmProvider = ''
        LlmModel = ''
        LlmApiKey = ''
    }
    
    if ([string]::IsNullOrWhiteSpace($SettingsPath)) {
        $SettingsPath = Join-Path ([Environment]::GetFolderPath('ApplicationData')) 'ExchangeOnlineAnalyzer\multi-hunter-settings.json'
    }
    
    if (Test-Path -LiteralPath $SettingsPath) {
        try {
            $loaded = Get-Content -LiteralPath $SettingsPath -Raw | ConvertFrom-Json
            foreach ($key in @($defaults.Keys)) {
                if ($loaded.PSObject.Properties.Name -contains $key -and $null -ne $loaded.$key) {
                    $defaults[$key] = $loaded.$key
                }
            }
        }
        catch {
            Write-Warning "Failed to load multi-hunter settings: $($_.Exception.Message)"
        }
    }
    
    return [pscustomobject]$defaults
}

function Set-MultiAccountHunterSettings {
    [CmdletBinding()]
    param(
        [int]$MaxAllAccountsLimit = 0,
        [string]$LlmProvider = '',
        [string]$LlmModel = '',
        [string]$LlmApiKey = '',
        [string]$SettingsPath = ''
    )
    
    $current = Get-MultiAccountHunterSettings -SettingsPath $SettingsPath
    
    if ($MaxAllAccountsLimit -gt 0) { $current.MaxAllAccountsLimit = $MaxAllAccountsLimit }
    if (-not [string]::IsNullOrWhiteSpace($LlmProvider)) { $current.LlmProvider = $LlmProvider.Trim() }
    if (-not [string]::IsNullOrWhiteSpace($LlmModel)) { $current.LlmModel = $LlmModel.Trim() }
    if (-not [string]::IsNullOrWhiteSpace($LlmApiKey)) { $current.LlmApiKey = $LlmApiKey.Trim() }
    
    if ([string]::IsNullOrWhiteSpace($SettingsPath)) {
        $SettingsPath = Join-Path ([Environment]::GetFolderPath('ApplicationData')) 'ExchangeOnlineAnalyzer\multi-hunter-settings.json'
    }
    
    $dir = Split-Path -Parent $SettingsPath
    if (-not (Test-Path -LiteralPath $dir)) {
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
    }
    
    $current | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $SettingsPath -Encoding UTF8
    return $current
}

function ConvertFrom-MultiAccountHunterUserListResponse {
    [CmdletBinding()]
    param([string]$Response)

    $text = [string]$Response
    $idx = $text.IndexOf('REMEDIATE_HUNTER_USERS:')
    if ($idx -lt 0) { return @() }
    $json = $text.Substring($idx + 'REMEDIATE_HUNTER_USERS:'.Length).Trim()
    if (-not $json) { return @() }
    $doc = $json | ConvertFrom-Json -ErrorAction Stop
    $users = @()
    if ($doc -is [System.Array]) { $users = @($doc) }
    elseif ($doc.PSObject.Properties['Users']) { $users = @($doc.Users) }
    $seen = @{}
    $out = New-Object System.Collections.Generic.List[string]
    foreach ($u in $users) {
        $upn = ([string]$u).Trim()
        if (-not $upn -or $upn -notmatch '@') { continue }
        $k = $upn.ToLowerInvariant()
        if ($seen.ContainsKey($k)) { continue }
        $seen[$k] = $true
        [void]$out.Add($upn)
    }
    return @($out.ToArray())
}
function Get-MultiAccountHunterUserList {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Mode,
        
        [string[]]$Users = @(),
        
        [Parameter(Mandatory = $true)]
        [object]$Session,
        
        [Parameter(Mandatory = $true)]
        [int]$ClientNumber,
        
        [int]$MaxUsers = 0,
        
        [string]$SettingsPath = ''
    )

    if ($Mode -eq 'all') {
        if ($MaxUsers -le 0) {
            $settings = Get-MultiAccountHunterSettings -SettingsPath $SettingsPath
            $MaxUsers = $settings.MaxAllAccountsLimit
        }
        
        # The worker only runs known command prefixes, and -NoWait always returns $null.
        # Ask the remediation handler (re-imported per command) for the enabled users over Graph REST,
        # then poll the response file for the final answer.
        $cmd = 'REMEDIATE_HUNTER_USERS'
        [void](Send-BulkRunnerCommand -Session $Session -ClientNumber $ClientNumber -Command $cmd -TimeoutSeconds 0 -NoWait)

        $timeoutSeconds = 180
        $deadline = (Get-Date).AddSeconds($timeoutSeconds)
        $response = $null
        $done = $false
        while (-not $done) {
            $response = Sync-BulkRunnerTenantResponseFromFile -Session $Session -ClientNumber $ClientNumber
            if ($response -and ($response -match 'REMEDIATE_HUNTER_USERS:' -or $response -match 'REMEDIATE_FAILED:')) {
                $done = $true
                break
            }
            if ((Get-Date) -ge $deadline) { break }
            Start-Sleep -Seconds 1
        }

        if (-not $done) {
            throw ('Failed to retrieve user list from tenant: the tenant worker did not answer within {0} seconds.' -f $timeoutSeconds)
        }
        if ($response -match 'REMEDIATE_FAILED:(.*)$') {
            $reason = $Matches[1].Trim()
            if (-not $reason) { $reason = 'unknown worker error' }
            throw "Failed to retrieve user list from tenant: $reason"
        }

        $lines = @(ConvertFrom-MultiAccountHunterUserListResponse -Response $response)
        if ($lines.Count -eq 0) {
            throw 'Failed to retrieve user list from tenant: Graph returned no enabled users.'
        }
        if ($MaxUsers -gt 0 -and $lines.Count -gt $MaxUsers) {
            Write-Warning "Tenant has $($lines.Count) users. Limiting to first $MaxUsers (configurable in multi-hunter-settings.json)."
            $lines = @($lines | Select-Object -First $MaxUsers)
        }
        return @($lines)
    }
    
    return @($Users | Where-Object { $_ })
}

function Invoke-MultiAccountDataPull {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [object]$Session,
        
        [Parameter(Mandatory = $true)]
        [int]$ClientNumber,
        
        [Parameter(Mandatory = $true)]
        [string[]]$Users,
        
        [Parameter(Mandatory = $true)]
        [datetime]$StartTime,
        
        [Parameter(Mandatory = $true)]
        [datetime]$EndTime,
        
        [scriptblock]$ProgressCallback = $null
    )

    $results = @{}
    $pullErrors = New-Object System.Collections.Generic.List[string]
    
    $start = $StartTime.ToUniversalTime().ToString('o')
    $end = $EndTime.ToUniversalTime().ToString('o')
    
    for ($i = 0; $i -lt $Users.Count; $i++) {
        $user = $Users[$i]
        if ($ProgressCallback) {
            & $ProgressCallback "Pulling data for $user ($($i + 1) of $($Users.Count))..."
        }
        
        try {
            $listCmd = "REMEDIATE_HUNTER_LISTS|USER:$user|WITHGRAPH"
            [void](Send-BulkRunnerCommand -Session $Session -ClientNumber $ClientNumber -Command $listCmd -TimeoutSeconds 0 -NoWait)
            Start-Sleep -Seconds 2
            $waitCount = 0
            $listResult = $null
            while ($waitCount -lt 60) {
                $listResult = Sync-BulkRunnerTenantResponseFromFile -Session $Session -ClientNumber $ClientNumber
                if ($listResult -and ($listResult -match 'REMEDIATE_HUNTER_PACK:' -or $listResult -match 'REMEDIATE_HUNTER_LISTS:')) {
                    break
                }
                Start-Sleep -Seconds 2
                $waitCount++
            }
            
            Start-Sleep -Milliseconds 500
            
            $auditCmd = "REMEDIATE_BEC_AUDIT|USER:$user|START:$start|END:$end"
            [void](Send-BulkRunnerCommand -Session $Session -ClientNumber $ClientNumber -Command $auditCmd -TimeoutSeconds 0 -NoWait)
            Start-Sleep -Seconds 2
            $waitCount = 0
            $auditResult = $null
            while ($waitCount -lt 90) {
                $auditResult = Sync-BulkRunnerTenantResponseFromFile -Session $Session -ClientNumber $ClientNumber
                if ($auditResult -and $auditResult -match 'REMEDIATE_BEC:') {
                    break
                }
                Start-Sleep -Seconds 2
                $waitCount++
            }
            
            $results[$user] = @{
                Lists = $listResult
                Audit = $auditResult
                Error = $null
            }
        }
        catch {
            $results[$user] = @{
                Lists = $null
                Audit = $null
                Error = $_.Exception.Message
            }
            [void]$pullErrors.Add("$user : $($_.Exception.Message)")
        }
    }
    
    return [pscustomobject]@{
        Results = $results
        Errors  = @($pullErrors.ToArray())
    }
}

function ConvertTo-MultiAccountAuditSummary {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [hashtable]$Results,
        
        [Parameter(Mandatory = $true)]
        [string]$Instructions,
        
        [int]$Days = 7
    )

    $accounts = New-Object System.Collections.Generic.List[object]
    
    foreach ($user in $Results.Keys) {
        $data = $Results[$user]
        if ($data.Error) {
            [void]$accounts.Add([pscustomobject]@{
                UserPrincipalName = $user
                Status            = 'Error'
                Error             = $data.Error
                Rules             = @()
                Forwards          = @()
                SignIns           = @()
                MessageTrace      = @()
                Alerts            = @()
            })
            continue
        }
        
        try {
            $listsParsed = $null
            if ($data.Lists -and $data.Lists -match 'REMEDIATE_HUNTER_PACK:(.+)$') {
                $listsParsed = $Matches[1] | ConvertFrom-Json -ErrorAction Stop
            }
            
            $auditParsed = $null
            if ($data.Audit -and $data.Audit -match 'REMEDIATE_BEC:(.+)$') {
                $auditParsed = $Matches[1] | ConvertFrom-Json -ErrorAction Stop
            }
            
            $rules = @()
            if ($listsParsed -and $listsParsed.Lists -and $listsParsed.Lists.Rules) {
                $rules = @($listsParsed.Lists.Rules)
            }
            
            $forwards = @()
            if ($listsParsed -and $listsParsed.Lists -and $listsParsed.Lists.Users) {
                foreach ($mbx in $listsParsed.Lists.Users) {
                    if ($mbx.Forwards) { $forwards += @($mbx.Forwards) }
                    if ($mbx.ForwardingSmtpAddress) {
                        $forwards += [pscustomobject]@{ Address = $mbx.ForwardingSmtpAddress; Field = 'Smtp' }
                    }
                    if ($mbx.ForwardingAddress) {
                        $forwards += [pscustomobject]@{ Address = $mbx.ForwardingAddress; Field = 'Recipient' }
                    }
                }
            }
            
            [void]$accounts.Add([pscustomobject]@{
                UserPrincipalName = $user
                Status            = 'Success'
                Error             = $null
                Rules             = $rules
                Forwards          = $forwards
                SignIns           = if ($auditParsed -and $auditParsed.SignIns) { @($auditParsed.SignIns) } else { @() }
                MessageTrace      = if ($auditParsed -and $auditParsed.MessageTrace) { @($auditParsed.MessageTrace) } else { @() }
                Alerts            = if ($auditParsed -and $auditParsed.Alerts) { @($auditParsed.Alerts) } else { @() }
                MfaPosture        = if ($auditParsed) { $auditParsed.MfaPosture } else { $null }
                OAuth             = if ($listsParsed -and $listsParsed.Graph -and $listsParsed.Graph.Grants) { @($listsParsed.Graph.Grants) } else { @() }
                AuthMethods       = if ($listsParsed -and $listsParsed.Graph -and $listsParsed.Graph.Methods) { @($listsParsed.Graph.Methods) } else { @() }
            })
        }
        catch {
            [void]$accounts.Add([pscustomobject]@{
                UserPrincipalName = $user
                Status            = 'ParseError'
                Error             = "Failed to parse results: $($_.Exception.Message)"
                Rules             = @()
                Forwards          = @()
                SignIns           = @()
                MessageTrace      = @()
                Alerts            = @()
            })
        }
    }
    
    return [pscustomobject]@{
        Accounts     = @($accounts.ToArray())
        Instructions = $Instructions
        WindowDays   = $Days
        TotalCount   = $accounts.Count
        SuccessCount = @($accounts | Where-Object { $_.Status -eq 'Success' }).Count
        ErrorCount   = @($accounts | Where-Object { $_.Status -ne 'Success' }).Count
    }
}

function Export-MultiAccountHunterReport {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [object]$Summary,
        
        [Parameter(Mandatory = $true)]
        [string]$OutputFolder,
        
        [string]$TicketNumber = '',

        [string]$Client = ''
    )

    if (-not (Test-Path -LiteralPath $OutputFolder)) {
        [void](New-Item -Path $OutputFolder -ItemType Directory -Force)
    }
    
    $timestamp = Get-Date -Format 'yyyyMMdd_HHmmss'
    $prefix = if ($TicketNumber) { "MultiHunter_${TicketNumber}_" } else { 'MultiHunter_' }
    
    $summaryPath = Join-Path $OutputFolder "${prefix}${timestamp}_Summary.json"
    $Summary | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath $summaryPath -Encoding UTF8
    
    $findings = New-Object System.Collections.Generic.List[object]
    
    foreach ($account in $Summary.Accounts) {
        if ($account.Status -ne 'Success') { continue }
        
        $suspiciousRules = @($account.Rules | Where-Object {
            $_.Hidden -eq $true -or
            $_.RedirectTo -or
            $_.ForwardTo -or
            $_.ForwardAsAttachmentTo -or
            $_.DeleteMessage -eq $true
        })
        
        if ($suspiciousRules.Count -gt 0) {
            foreach ($rule in $suspiciousRules) {
                [void]$findings.Add([pscustomobject]@{
                    User     = $account.UserPrincipalName
                    Category = 'SuspiciousRule'
                    Detail   = "Rule: $($rule.Name), Hidden: $($rule.Hidden), RedirectTo: $($rule.RedirectTo), ForwardTo: $($rule.ForwardTo), DeleteMessage: $($rule.DeleteMessage)"
                    Severity = 'High'
                })
            }
        }
        
        if ($account.Forwards.Count -gt 0) {
            foreach ($fwd in $account.Forwards) {
                [void]$findings.Add([pscustomobject]@{
                    User     = $account.UserPrincipalName
                    Category = 'Forwarding'
                    Detail   = "Forward to: $($fwd.Address) (Field: $($fwd.Field))"
                    Severity = 'Medium'
                })
            }
        }
        
        $riskySignIns = @($account.SignIns | Where-Object {
            $_.RiskLevelDuringSignIn -eq 'high' -or
            $_.RiskLevelAggregated -eq 'high'
        })
        if ($riskySignIns.Count -gt 0) {
            [void]$findings.Add([pscustomobject]@{
                User     = $account.UserPrincipalName
                Category = 'RiskySignIn'
                Detail   = "High-risk sign-ins detected: $($riskySignIns.Count)"
                Severity = 'High'
            })
        }
    }
    
    if ($findings.Count -gt 0) {
        $findingsPath = Join-Path $OutputFolder "${prefix}${timestamp}_Findings.csv"
        $findings.ToArray() | Export-Csv -LiteralPath $findingsPath -NoTypeInformation -Encoding UTF8
    }
    
    $mcpCase = ''
    $mcpMessage = ''
    try {
        $sent = Send-MultiAccountHunterMcpCase -Summary $Summary -Client $Client -TicketNumber $TicketNumber
        if ($sent) {
            $mcpMessage = [string]$sent.Message
            if ($sent.Copied) { $mcpCase = [string]$sent.Case }
        }
    }
    catch {
        $mcpMessage = 'Log MCP copy failed: ' + $_.Exception.Message
    }

    return [pscustomobject]@{
        SummaryFile  = $summaryPath
        FindingsFile = if ($findings.Count -gt 0) { Join-Path $OutputFolder "${prefix}${timestamp}_Findings.csv" } else { $null }
        FindingCount = $findings.Count
        McpCase      = $mcpCase
        McpMessage   = $mcpMessage
    }
}


function ConvertTo-MultiAccountMcpClientName {
    param([string]$Client = '')
    $name = ([string]$Client).Trim()
    if (-not $name) { return '' }
    # App registration labels look like 'The Howard Company (guid) (ESR)'. Keep the client name only.
    $name = $name -replace '\s*\([0-9a-fA-F-]{36}\)\s*(\(ESR\))?\s*$', ''
    $name = $name -replace '\s*\(ESR\)\s*$', ''
    if ($name -match '^[0-9a-fA-F-]{36}$') { return '' }
    return $name.Trim()
}

function Export-MultiAccountMcpCaseFiles {
    param(
        [Parameter(Mandatory = $true)][object]$Summary,
        [Parameter(Mandatory = $true)][string]$Folder,
        [string]$TicketNumber = ''
    )
    if (-not (Test-Path -LiteralPath $Folder)) { [void](New-Item -Path $Folder -ItemType Directory -Force) }
    $accounts = @($Summary.Accounts)
    $written = New-Object System.Collections.Generic.List[string]

    $overview = foreach ($account in $accounts) {
        [pscustomobject]@{
            User          = [string]$account.UserPrincipalName
            Status        = [string]$account.Status
            Error         = [string]$account.Error
            Rules         = @($account.Rules).Count
            Forwards      = @($account.Forwards).Count
            SignIns       = @($account.SignIns).Count
            MessageTrace  = @($account.MessageTrace).Count
            Alerts        = @($account.Alerts).Count
            OAuth         = @($account.OAuth).Count
            AuthMethods   = @($account.AuthMethods).Count
            Ticket        = $TicketNumber
        }
    }
    $path = Join-Path $Folder 'MultiAccountSummary.csv'
    @($overview) | Export-Csv -LiteralPath $path -NoTypeInformation -Encoding UTF8
    [void]$written.Add($path)

    $sets = [ordered]@{
        'SignInLogs.csv'        = 'SignIns'
        'MessageTrace.csv'      = 'MessageTrace'
        'SecurityAlerts.csv'    = 'Alerts'
        'InboxRules.csv'        = 'Rules'
        'MailboxForwarding.csv' = 'Forwards'
        'OAuthGrants.csv'       = 'OAuth'
        'AuthMethods.csv'       = 'AuthMethods'
    }
    foreach ($file in @($sets.Keys)) {
        $prop = $sets[$file]
        $rows = New-Object System.Collections.Generic.List[object]
        foreach ($account in $accounts) {
            if (-not $account.PSObject.Properties[$prop]) { continue }
            foreach ($row in @($account.$prop)) {
                if ($null -eq $row) { continue }
                $flat = [ordered]@{ User = [string]$account.UserPrincipalName }
                if ($row -is [string] -or $row -is [ValueType]) {
                    $flat['Value'] = [string]$row
                }
                else {
                    foreach ($p in $row.PSObject.Properties) {
                        if ($p.Name -eq 'User') { continue }
                        $v = $p.Value
                        if ($v -is [System.Array] -or ($v -is [pscustomobject])) {
                            try { $v = ConvertTo-Json -InputObject $v -Depth 4 -Compress } catch { $v = [string]$v }
                        }
                        $flat[$p.Name] = $v
                    }
                }
                [void]$rows.Add([pscustomobject]$flat)
            }
        }
        if ($rows.Count -eq 0) { continue }
        $out = Join-Path $Folder $file
        $rows.ToArray() | Export-Csv -LiteralPath $out -NoTypeInformation -Encoding UTF8
        [void]$written.Add($out)
    }
    return @($written.ToArray())
}

function Send-MultiAccountHunterMcpCase {
    param(
        [Parameter(Mandatory = $true)][object]$Summary,
        [string]$Client = '',
        [string]$TicketNumber = '',
        [datetime]$Timestamp = (Get-Date),
        $Settings = $null
    )
    $clientName = ConvertTo-MultiAccountMcpClientName -Client $Client
    if (-not $clientName) {
        # No client name (no ticket). Use the accounts' email domain, which the MCP alias file maps to the client.
        foreach ($account in @($Summary.Accounts)) {
            $upn = [string]$account.UserPrincipalName
            if ($upn -match '@([^@\s]+)$' -and $Matches[1] -notmatch '\.onmicrosoft\.com$') { $clientName = $Matches[1].ToLowerInvariant(); break }
        }
        if (-not $clientName) {
            foreach ($account in @($Summary.Accounts)) {
                $upn = [string]$account.UserPrincipalName
                if ($upn -match '@([^@\s]+)$') { $clientName = $Matches[1].ToLowerInvariant(); break }
            }
        }
    }
    if (-not $clientName) {
        return [pscustomobject]@{ Case = ''; Copied = $false; Message = 'Log MCP case skipped: no client name for this multi-account hunt.' }
    }
    $mcpModule = Join-Path $PSScriptRoot 'McpLogCase.psm1'
    Import-Module $mcpModule -Force
    $stage = Join-Path ([IO.Path]::GetTempPath()) ('eoa-multi-mcp-' + [guid]::NewGuid().ToString('n'))
    try {
        [void](Export-MultiAccountMcpCaseFiles -Summary $Summary -Folder $stage -TicketNumber $TicketNumber)
        return (Send-McpLogDirectory -Folder $stage -Client $clientName -Ticket $TicketNumber -CaseStyle 'plain' -Timestamp $Timestamp -Settings $Settings)
    }
    finally {
        Remove-Item -LiteralPath $stage -Recurse -Force -ErrorAction SilentlyContinue
    }
}

function Search-ConnectWiseManageTickets {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Keyword,
        
        [datetime]$StartDate = (Get-Date).AddDays(-90),
        
        [datetime]$EndDate = (Get-Date),
        
        [int]$MaxResults = 100,
        
        [object]$Credentials = $null,
        
        [object]$Settings = $null
    )
    
    Import-Module (Join-Path $PSScriptRoot 'ConnectWiseManage.psm1') -Force -ErrorAction Stop
    
    if (-not $Credentials) {
        $Credentials = Get-ConnectWiseManageCredentialsFromSettings -Settings $Settings
    }
    
    if (-not (Test-ConnectWiseManageCredentialsComplete -Credentials $Credentials)) {
        $status = Get-ConnectWiseManageConfigurationStatus -Settings $Settings
        throw $status.Message
    }
    
    $escaped = [Uri]::EscapeDataString($Keyword)
    $conditions = "summary contains `"$Keyword`" or initialDescription contains `"$Keyword`""
    
    $start = $StartDate.ToString('yyyy-MM-ddT00:00:00Z')
    $end = $EndDate.ToString('yyyy-MM-ddT23:59:59Z')
    $conditions += " and dateEntered >= [$start] and dateEntered <= [$end]"
    
    $conditionsEncoded = [Uri]::EscapeDataString($conditions)
    
    $results = @()
    $page = 1
    $pageSize = 100
    
    while ($results.Count -lt $MaxResults) {
        $path = "service/tickets?conditions=$conditionsEncoded&orderBy=id desc&page=$page&pageSize=$pageSize"
        
        try {
            $response = Invoke-ConnectWiseManageApi -Credentials $Credentials -Method GET -RelativePath $path
            if (-not $response -or $response.Count -eq 0) { break }
            
            $results += @($response)
            if ($response.Count -lt $pageSize) { break }
            $page++
        }
        catch {
            Write-Warning "ConnectWise search failed: $($_.Exception.Message)"
            break
        }
    }
    
    if ($results.Count -gt $MaxResults) {
        $results = @($results | Select-Object -First $MaxResults)
    }
    
    return @($results)
}

function Resolve-MultiAccountHunterLlmConfig {
    [CmdletBinding()]
    param(
        [string]$SettingsPath = '',
        [string]$AiReviewSettingsPath = ''
    )
    
    Import-Module (Join-Path $PSScriptRoot 'EmailTriage.psm1') -Force -ErrorAction Stop
    $triage = Get-Module EmailTriage | Select-Object -First 1
    
    # 1. Explicit multi-hunter settings win.
    $settings = Get-MultiAccountHunterSettings -SettingsPath $SettingsPath
    $provider = ([string]$settings.LlmProvider).Trim().ToLowerInvariant()
    $key = ([string]$settings.LlmApiKey).Trim()
    if ($provider -and $provider -ne 'none' -and $key) {
        $model = ([string]$settings.LlmModel).Trim()
        if (-not $model) { $model = & $triage { param($pv) Get-TriageAiDefaultModel -Provider $pv } $provider }
        return [pscustomobject]@{ Configured = $true; Provider = $provider; Model = $model; ApiKey = $key; Source = 'multi-hunter-settings.json' }
    }
    
    # 2. Fall back to the web runner's AI review settings, read the same way the AI review reads them.
    if ([string]::IsNullOrWhiteSpace($AiReviewSettingsPath)) {
        $projectRoot = Split-Path $PSScriptRoot -Parent
        $AiReviewSettingsPath = Join-Path $projectRoot 'web-runner\ai-review.settings.json'
    }
    if (Test-Path -LiteralPath $AiReviewSettingsPath) {
        try {
            $stored = & $triage { param($p) Read-TriageAiSettingsFile -Path $p } $AiReviewSettingsPath
            $provider = ([string]$stored.provider).Trim().ToLowerInvariant()
            $key = ([string]$stored.apiKey).Trim()
            if ($provider -and $provider -ne 'none' -and $key) {
                $model = ([string]$stored.model).Trim()
                if (-not $model) { $model = & $triage { param($pv) Get-TriageAiDefaultModel -Provider $pv } $provider }
                return [pscustomobject]@{ Configured = $true; Provider = $provider; Model = $model; ApiKey = $key; Source = 'ai-review.settings.json' }
            }
        }
        catch {
            Write-Warning "Could not read AI review settings: $($_.Exception.Message)"
        }
    }
    
    # 3. Nothing usable: the caller uses the rule-based report.
    return [pscustomobject]@{ Configured = $false; Provider = ''; Model = ''; ApiKey = ''; Source = 'none' }
}
function Invoke-MultiAccountLlmAnalysis {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [object]$Summary,
        
        [Parameter(Mandatory = $true)]
        [string]$Instructions,
        
        [string]$SettingsPath = '',
        
        [string]$TicketContent = '',
        
        [string]$AiReviewSettingsPath = ''
    )
    
    Import-Module (Join-Path $PSScriptRoot 'EmailTriage.psm1') -Force -ErrorAction Stop
    
    $config = Resolve-MultiAccountHunterLlmConfig -SettingsPath $SettingsPath -AiReviewSettingsPath $AiReviewSettingsPath
    $provider = [string]$config.Provider
    $model = [string]$config.Model
    $apiKey = [string]$config.ApiKey
    $source = [string]$config.Source
    
    if (-not $config.Configured) {
        return [pscustomobject]@{ Text = ''; Provider = ''; Model = ''; Source = 'none'; Endpoint = ''; Error = 'No LLM provider and key in multi-hunter-settings.json or ai-review.settings.json.' }
    }
    
    $brief = New-Object System.Text.StringBuilder
    [void]$brief.AppendLine("MULTI-ACCOUNT THREAT HUNTER ANALYSIS")
    [void]$brief.AppendLine("")
    [void]$brief.AppendLine("Investigation Parameters:")
    [void]$brief.AppendLine("- Mode: $($Summary.Mode)")
    [void]$brief.AppendLine("- Accounts reviewed: $($Summary.TotalCount)")
    [void]$brief.AppendLine("- Time window: $($Summary.WindowDays) day(s)")
    [void]$brief.AppendLine("- Instructions: $Instructions")
    [void]$brief.AppendLine("")
    
    if (-not [string]::IsNullOrWhiteSpace($TicketContent)) {
        [void]$brief.AppendLine("TICKET CONTEXT:")
        [void]$brief.AppendLine($TicketContent.Substring(0, [Math]::Min(2000, $TicketContent.Length)))
        [void]$brief.AppendLine("")
    }
    
    [void]$brief.AppendLine("PER-ACCOUNT FINDINGS:")
    [void]$brief.AppendLine("")
    
    $accountsShown = 0
    $maxAccounts = 50
    
    foreach ($account in $Summary.Accounts) {
        if ($accountsShown -ge $maxAccounts) {
            [void]$brief.AppendLine("... ($($Summary.TotalCount - $accountsShown) more accounts not shown for brevity)")
            break
        }
        
        [void]$brief.AppendLine("--- $($account.UserPrincipalName) ---")
        
        if ($account.Status -ne 'Success') {
            [void]$brief.AppendLine("Status: $($account.Status) - $($account.Error)")
            [void]$brief.AppendLine("")
            $accountsShown++
            continue
        }
        
        $hasFinding = $false
        
        if ($account.Rules -and $account.Rules.Count -gt 0) {
            $suspiciousRules = @($account.Rules | Where-Object {
                $_.Hidden -eq $true -or $_.RedirectTo -or $_.ForwardTo -or $_.ForwardAsAttachmentTo -or $_.DeleteMessage -eq $true
            })
            if ($suspiciousRules.Count -gt 0) {
                $hasFinding = $true
                [void]$brief.AppendLine("SUSPICIOUS INBOX RULES: $($suspiciousRules.Count)")
                foreach ($rule in $suspiciousRules) {
                    [void]$brief.AppendLine("  - Name: $($rule.Name)")
                    [void]$brief.AppendLine("    Hidden: $($rule.Hidden)")
                    if ($rule.RedirectTo) { [void]$brief.AppendLine("    RedirectTo: $($rule.RedirectTo)") }
                    if ($rule.ForwardTo) { [void]$brief.AppendLine("    ForwardTo: $($rule.ForwardTo)") }
                    if ($rule.ForwardAsAttachmentTo) { [void]$brief.AppendLine("    ForwardAsAttachmentTo: $($rule.ForwardAsAttachmentTo)") }
                    if ($rule.DeleteMessage) { [void]$brief.AppendLine("    DeleteMessage: True") }
                }
            }
        }
        
        if ($account.Forwards -and $account.Forwards.Count -gt 0) {
            $hasFinding = $true
            [void]$brief.AppendLine("FORWARDING CONFIGURED: $($account.Forwards.Count)")
            foreach ($fwd in $account.Forwards) {
                [void]$brief.AppendLine("  - $($fwd.Address) (Field: $($fwd.Field))")
            }
        }
        
        if ($account.SignIns -and $account.SignIns.Count -gt 0) {
            $riskySignIns = @($account.SignIns | Where-Object {
                $_.RiskLevelDuringSignIn -eq 'high' -or $_.RiskLevelAggregated -eq 'high'
            })
            if ($riskySignIns.Count -gt 0) {
                $hasFinding = $true
                [void]$brief.AppendLine("HIGH-RISK SIGN-INS: $($riskySignIns.Count)")
            }
            else {
                [void]$brief.AppendLine("Sign-ins: $($account.SignIns.Count) (none high-risk)")
            }
        }
        
        if ($account.Alerts -and $account.Alerts.Count -gt 0) {
            $hasFinding = $true
            [void]$brief.AppendLine("ALERTS: $($account.Alerts.Count)")
        }
        
        if ($account.OAuth -and $account.OAuth.Count -gt 0) {
            [void]$brief.AppendLine("OAuth apps: $($account.OAuth.Count)")
        }
        
        if ($account.MessageTrace -and $account.MessageTrace.Count -gt 0) {
            [void]$brief.AppendLine("Messages: $($account.MessageTrace.Count) in window")
        }
        
        if (-not $hasFinding) {
            [void]$brief.AppendLine("No significant findings")
        }
        
        [void]$brief.AppendLine("")
        $accountsShown++
    }
    
    $systemPrompt = @"
You are a security analyst reviewing a multi-account threat investigation. 
Analyze the evidence and respond to the investigation request.
Provide a clear, actionable report that:
1. Directly answers the investigation request
2. Highlights critical findings and their severity
3. Provides specific recommendations
4. Notes any accounts that need immediate attention

Be concise but thorough. Use plain language suitable for both technical and non-technical readers.
"@
    
    $briefText = $brief.ToString()
    
    if ($briefText.Length -gt 100000) {
        $briefText = $briefText.Substring(0, 100000) + "`n`n... (truncated for size)"
    }
    
    try {
        Import-Module (Join-Path $PSScriptRoot 'EmailTriage.psm1') -Force -ErrorAction Stop
        
        $request = Get-TriageAiReviewRequest -Provider $provider -Model $model -ApiKey $apiKey -Brief $briefText -SystemPrompt $systemPrompt -MaxTokens 2000
        
        $response = Invoke-RestMethod -Method Post -Uri $request.Uri -Headers $request.Headers -Body $request.Body -ContentType 'application/json' -TimeoutSec 300
        
        $text = ConvertFrom-TriageAiResponse -Response $response -Provider $provider
        $text = ConvertTo-TriageAiPlainText -Text $text
        
        $endpoint = ''
        if ($request -and $request.Uri) { $endpoint = [string]$request.Uri }
        return [pscustomobject]@{ Text = $text.Trim(); Provider = $provider; Model = $model; Source = $source; Endpoint = $endpoint; Error = '' }
    }
    catch {
        Write-Warning "LLM analysis failed: $($_.Exception.Message)"
        return [pscustomobject]@{ Text = ''; Provider = $provider; Model = $model; Source = $source; Endpoint = ''; Error = $_.Exception.Message }
    }
}

function Invoke-MultiAccountReportRevision {
    <#
    .SYNOPSIS
        Rewrites a multi-account hunter report to follow a technician revision, using the
        multi-account system prompt and report format (not the single-mailbox BEC review prompt).
        LLM settings: multi-hunter-settings.json, then ai-review.settings.json, then rule-based
        (the prior report is returned unchanged with a note). Works with or without a ticket.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$PriorReport,

        [string]$Revision = '',

        [string]$Instructions = '',

        [string]$InvestigationType = '',

        [string]$Mode = '',

        [string[]]$Users = @(),

        [int]$Days = 0,

        [string]$TicketContent = '',

        [string]$SettingsPath = '',

        [string]$AiReviewSettingsPath = ''
    )

    $prior = ([string]$PriorReport).Trim()
    if (-not $prior) { throw 'Run the multi-account investigation before revising the review.' }

    $revisionText = ([string]$Revision).Trim()
    if (-not $revisionText) {
        $revisionText = 'Review the previous report again. Keep the same facts and the same conclusions unless the report itself contradicts them.'
    }

    $scopeText = switch (([string]$Mode).Trim().ToLowerInvariant()) {
        'all' { 'All accounts in the tenant' }
        'specific' {
            $n = @($Users | Where-Object { $_ }).Count
            if ($n -gt 0) { "Specific accounts ($n selected)" } else { 'Specific accounts' }
        }
        default { if ($Mode) { [string]$Mode } else { 'Not specified' } }
    }

    $config = Resolve-MultiAccountHunterLlmConfig -SettingsPath $SettingsPath -AiReviewSettingsPath $AiReviewSettingsPath
    $provider = [string]$config.Provider
    $model = [string]$config.Model
    $source = [string]$config.Source

    if (-not $config.Configured) {
        return [pscustomobject]@{
            Report       = $prior
            Revised      = $false
            Provider     = ''
            Model        = ''
            Source       = 'none'
            AnalysisNote = 'Revision: rule-based. No LLM provider and key found in multi-hunter-settings.json or ai-review.settings.json, so the previous report is unchanged.'
            Error        = 'No LLM provider and key in multi-hunter-settings.json or ai-review.settings.json.'
        }
    }

    $brief = New-Object System.Text.StringBuilder
    [void]$brief.AppendLine('MULTI-ACCOUNT THREAT HUNTER REPORT REVISION')
    [void]$brief.AppendLine('')
    [void]$brief.AppendLine('Investigation Parameters:')
    [void]$brief.AppendLine("- Scope: $scopeText")
    if ($Days -gt 0) { [void]$brief.AppendLine("- Time window: $Days day(s)") }
    if (([string]$InvestigationType).Trim()) { [void]$brief.AppendLine("- Investigation type: $(([string]$InvestigationType).Trim())") }
    if (([string]$Instructions).Trim()) { [void]$brief.AppendLine("- Instructions: $(([string]$Instructions).Trim())") }
    [void]$brief.AppendLine('')

    if (-not [string]::IsNullOrWhiteSpace($TicketContent)) {
        [void]$brief.AppendLine('TICKET CONTEXT:')
        [void]$brief.AppendLine($TicketContent.Substring(0, [Math]::Min(2000, $TicketContent.Length)))
        [void]$brief.AppendLine('')
    }

    [void]$brief.AppendLine('PREVIOUS MULTI-ACCOUNT REPORT:')
    if ($prior.Length -gt 80000) { $prior = $prior.Substring(0, 80000) + "`n... (truncated for size)" }
    [void]$brief.AppendLine($prior)
    [void]$brief.AppendLine('')
    [void]$brief.AppendLine('TECHNICIAN REVISION (apply this to the previous report):')
    [void]$brief.AppendLine($revisionText.Substring(0, [Math]::Min(4000, $revisionText.Length)))

    $systemPrompt = @(
        'You are a security analyst revising a multi-account threat investigation report.'
        'Rewrite the previous report so it follows the technician revision. Keep the same multi-account report format and headings as the previous report, starting with the heading MULTI-ACCOUNT THREAT HUNTER REPORT when the previous report has it.'
        'Rules:'
        '1. Use only facts already in the previous report, the investigation parameters, and the ticket context. Do not invent accounts, findings, or log results.'
        '2. Keep findings the revision does not ask to change.'
        '3. This is a multi-account report, not a single-mailbox triage. Do not add "Triage analysis" headings or verdict headings such as False positive, True positive, Authorized activity, or Next steps unless they are already in the previous report.'
        '4. Reply in plain text only, with the full revised report and nothing before or after it.'
    ) -join "`n"

    try {
        Import-Module (Join-Path $PSScriptRoot 'EmailTriage.psm1') -Force -ErrorAction Stop
        $request = Get-TriageAiReviewRequest -Provider $provider -Model $model -ApiKey ([string]$config.ApiKey) -Brief $brief.ToString() -SystemPrompt $systemPrompt -MaxTokens 3000
        $response = Invoke-RestMethod -Method Post -Uri $request.Uri -Headers $request.Headers -Body $request.Body -ContentType 'application/json' -TimeoutSec 300
        $text = ConvertFrom-TriageAiResponse -Response $response -Provider $provider
        $text = (ConvertTo-TriageAiPlainText -Text $text).Trim()
        if (-not $text) { throw 'The model returned an empty report.' }
        return [pscustomobject]@{
            Report       = $text
            Revised      = $true
            Provider     = $provider
            Model        = $model
            Source       = $source
            AnalysisNote = "Revision: LLM, provider $provider, model $model, settings from $source"
            Error        = ''
        }
    }
    catch {
        $msg = [string]$_.Exception.Message
        Write-Warning "Multi-account report revision failed: $msg"
        return [pscustomobject]@{
            Report       = $prior
            Revised      = $false
            Provider     = $provider
            Model        = $model
            Source       = $source
            AnalysisNote = "Revision: rule-based fallback. The LLM call ($provider from $source) failed, so the previous report is unchanged."
            Error        = $msg
        }
    }
}

Export-ModuleMember -Function Get-MultiAccountHunterSettings, Set-MultiAccountHunterSettings, Resolve-MultiAccountHunterLlmConfig, ConvertFrom-MultiAccountHunterUserListResponse, Get-MultiAccountHunterUserList, Invoke-MultiAccountDataPull, ConvertTo-MultiAccountAuditSummary, Export-MultiAccountHunterReport, Send-MultiAccountHunterMcpCase, Search-ConnectWiseManageTickets, Invoke-MultiAccountLlmAnalysis, Invoke-MultiAccountReportRevision
