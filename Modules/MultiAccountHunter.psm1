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
        
        [int]$MaxUsers = 500
    )

    if ($Mode -eq 'all') {
        $cmd = "Get-MgUser -All -Property UserPrincipalName,DisplayName,AccountEnabled -ErrorAction Stop | Where-Object { `$_.AccountEnabled -eq `$true } | Select-Object -ExpandProperty UserPrincipalName"
        $result = Send-BulkRunnerCommand -Session $Session -ClientNumber $ClientNumber -Command $cmd -TimeoutSeconds 120 -NoWait
        if (-not $result) { throw 'Failed to retrieve user list from tenant.' }
        
        Start-Sleep -Seconds 2
        $response = Sync-BulkRunnerTenantResponseFromFile -Session $Session -ClientNumber $ClientNumber
        if (-not $response) { throw 'No response from user list command.' }
        
        $lines = @($response -split "`n" | ForEach-Object { $_.Trim() } | Where-Object { $_ -and $_ -match '@' })
        if ($lines.Count -gt $MaxUsers) {
            Write-Warning "Tenant has $($lines.Count) users. Limiting to first $MaxUsers for safety."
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
        
        [string]$TicketNumber = ''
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
    
    return [pscustomobject]@{
        SummaryFile  = $summaryPath
        FindingsFile = if ($findings.Count -gt 0) { Join-Path $OutputFolder "${prefix}${timestamp}_Findings.csv" } else { $null }
        FindingCount = $findings.Count
    }
}

Export-ModuleMember -Function Get-MultiAccountHunterUserList, Invoke-MultiAccountDataPull, ConvertTo-MultiAccountAuditSummary, Export-MultiAccountHunterReport
