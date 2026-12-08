#Requires -Version 5.1
#Requires -Modules Pester

$modulePath = Join-Path (Split-Path $PSScriptRoot -Parent) 'Modules\McpLogCase.psm1'
Import-Module $modulePath -Force

Describe 'MCP log case' {
    It 'names a case from the client and ticket' {
        Get-McpLogCaseName -Client 'Hannah Schilsky' -Ticket '#184933' | Should -Be 'Hannah_Schilsky_Ticket_184933'
    }

    It 'copies message trace, sign-ins, and the ticket file into the data folder' {
        $root = Join-Path $TestDrive 'mcp'
        $settings = [pscustomobject]@{
            url        = ''
            token      = ''
            host       = ''
            remotePath = ''
            dataRoot   = $root
        }
        $sent = Send-McpLogAudit -Client 'Contoso' -Ticket '184933' -Settings $settings -MessageTrace @(
            [pscustomobject]@{
                Received = '2026-01-01T00:00:00Z'
                SenderAddress = 'a@contoso.com'
                RecipientAddress = 'b@contoso.com'
                Subject = 'Hi'
                Status = 'Delivered'
                FromIP = '203.0.113.10'
                Size = '10'
            }
        ) -SignIns @(
            [pscustomobject]@{
                createdDateTime = '2026-01-01T00:00:00Z'
                userPrincipalName = 'a@contoso.com'
                ipAddress = '203.0.113.10'
                appDisplayName = 'Outlook'
                status = [pscustomobject]@{ errorCode = 0 }
                location = [pscustomobject]@{ countryOrRegion = 'US' }
                clientAppUsed = 'Browser'
            }
        )
        $sent.Copied | Should -BeTrue
        $sent.Case | Should -Be 'Contoso_Ticket_184933'
        $case = Join-Path $root 'Contoso_Ticket_184933'
        Test-Path (Join-Path $case 'MessageTrace.csv') | Should -BeTrue
        Test-Path (Join-Path $case 'SignInLogs.csv') | Should -BeTrue
        (Get-Content -LiteralPath (Join-Path $case 'ticket.txt') -Raw).Trim() | Should -Be '184933'
        $signIn = Import-Csv -LiteralPath (Join-Path $case 'SignInLogs.csv')
        $signIn.UserPrincipalName | Should -Be 'a@contoso.com'
        $signIn.IPAddress | Should -Be '203.0.113.10'
    }

    It 'copies sign-ins passed as a generic list, as the planned pull does' {
        $root = Join-Path $TestDrive 'mcplist'
        $settings = [pscustomobject]@{
            url = ''; token = ''; host = ''; remotePath = ''; dataRoot = $root
        }
        $rows = New-Object System.Collections.Generic.List[object]
        [void]$rows.Add([pscustomobject]@{
            createdDateTime = [datetime]'2026-01-01T00:00:00Z'
            userPrincipalName = 'a@contoso.com'
            ipAddress = '203.0.113.10'
            appDisplayName = 'Outlook'
            status = [pscustomobject]@{ errorCode = 0 }
        })
        $sent = Send-McpLogAudit -Client 'Contoso' -Ticket '184933' -Settings $settings -MessageTrace $null -UnifiedAudit $null -SignIns $rows
        $sent.Copied | Should -BeTrue
        $signIn = Import-Csv -LiteralPath (Join-Path (Join-Path $root 'Contoso_Ticket_184933') 'SignInLogs.csv')
        $signIn.IPAddress | Should -Be '203.0.113.10'
    }

    It 'writes sign-in times as UTC with a Z, whatever form Graph returned' {
        $root = Join-Path $TestDrive 'mcputc'
        $settings = [pscustomobject]@{
            url = ''; token = ''; host = ''; remotePath = ''; dataRoot = $root
        }
        $utc = [datetime]::SpecifyKind([datetime]'2026-11-29 18:32:47', [DateTimeKind]::Utc)
        $rows = New-Object System.Collections.Generic.List[object]
        foreach ($when in @($utc, $utc.ToLocalTime(), '11/29/2026 18:32:47', '2026-11-29T18:32:47Z')) {
            [void]$rows.Add([pscustomobject]@{ createdDateTime = $when; userPrincipalName = 'a@contoso.com'; ipAddress = '203.0.113.10' })
        }
        [void](Send-McpLogAudit -Client 'Contoso' -Ticket '184933' -Settings $settings -SignIns $rows)
        $signIn = @(Import-Csv -LiteralPath (Join-Path (Join-Path $root 'Contoso_Ticket_184933') 'SignInLogs.csv'))
        $signIn.CreatedDateTime | Should -Be @('2026-11-29T18:32:47Z', '2026-11-29T18:32:47Z', '2026-11-29T18:32:47Z', '2026-11-29T18:32:47Z')
    }

    It 'shows MCP page times in local time and names the zone' {
        Mock -ModuleName McpLogCase Read-McpLogSettings { [pscustomobject]@{ url = 'http://mcp.test'; token = 'test' } }
        Mock -ModuleName McpLogCase Invoke-McpLogTool {
            switch ($Name) {
                'log_find' { [pscustomobject]@{ matches = @([pscustomobject]@{ case = 'Contoso_Ticket_1'; files = @('SignInLogs.csv'); sources = @('SignInLogs') }) } }
                'log_open' { [pscustomobject]@{ handle = 'h1'; columns = @('CreatedDateTime', 'UserPrincipalName', 'IPAddress', '_address', '_ip', '_time') } }
                'log_query' {
                    [pscustomobject]@{ total = 2; rows = @(
                            [pscustomobject]@{ CreatedDateTime = '11/29/2026 18:32:47'; IPAddress = '185.215.55.119'; _time = '11/29/2026 18:32:47' }
                            [pscustomobject]@{ CreatedDateTime = '2026-11-29T18:29:26Z'; IPAddress = '185.215.55.119'; _time = '2026-11-29T18:29:26Z' }
                        ) }
                }
                default { $null }
            }
        }
        $note = Get-McpLogReviewNote -Facts ([pscustomobject]@{ useMcpLogs = $true; mcpCase = 'Contoso_Ticket_1'; mailbox = 'a@contoso.com'; mcpSources = @('SignInLogs') })
        $tz = [TimeZoneInfo]::Local
        $local = [TimeZoneInfo]::ConvertTimeFromUtc([datetime]::SpecifyKind([datetime]'2026-11-29 18:32:47', [DateTimeKind]::Utc), $tz)
        $zone = if ($tz.IsDaylightSavingTime($local)) { $tz.DaylightName } else { $tz.StandardName }
        $note | Should -Match ([regex]::Escape(('"CreatedDateTime":"{0}"' -f $local.ToString('yyyy-MM-dd h:mm:ss tt', [cultureinfo]::InvariantCulture))))
        $note | Should -Match ([regex]::Escape(('Times are {0}, converted from UTC.' -f $zone)))
        $note | Should -Not -Match '18:32:47|18:29:26'
    }

    It 'flattens the Graph sign-in status into readable columns' {
        $root = Join-Path $TestDrive 'mcpstatus'
        $settings = [pscustomobject]@{
            url = ''; token = ''; host = ''; remotePath = ''; dataRoot = $root
        }
        $rows = @(
            [pscustomobject]@{ createdDateTime = '2026-11-29T18:32:47Z'; ipAddress = '185.215.55.119'; status = [pscustomobject]@{ errorCode = 53003; failureReason = 'Access has been blocked by Conditional Access policies.'; additionalDetails = 'See the policy that applied.' } }
            [pscustomobject]@{ createdDateTime = '2026-11-29T14:38:41Z'; ipAddress = '47.199.234.104'; status = @{ errorCode = 0; failureReason = 'Other.'; additionalDetails = 'MFA requirement satisfied by claim in the token' } }
        )
        [void](Send-McpLogAudit -Client 'Contoso' -Ticket '184933' -Settings $settings -SignIns $rows)
        $csv = Join-Path (Join-Path $root 'Contoso_Ticket_184933') 'SignInLogs.csv'
        (Get-Content -LiteralPath $csv -Raw) | Should -Not -Match '@\{'
        $signIn = @(Import-Csv -LiteralPath $csv)
        $signIn.Status | Should -Be @('53003', '0')
        $signIn[0].FailureReason | Should -Be 'Access has been blocked by Conditional Access policies.'
        $signIn[1].AdditionalDetails | Should -Be 'MFA requirement satisfied by claim in the token'
    }

    It 'writes unified audit sign-in events as their own sign-in file with readable columns' {
        $root = Join-Path $TestDrive 'mcpual'
        $settings = [pscustomobject]@{
            url = ''; token = ''; host = ''; remotePath = ''; dataRoot = $root
        }
        $audit = '{"CreationTime":"2026-11-29T16:17:21","Operation":"UserLoginFailed","UserId":"a@contoso.com","ClientIP":"203.0.113.5","ResultStatus":"Failed","LogonError":"InvalidUserNameOrPassword","ErrorNumber":"50126","ApplicationId":"4b55a631-6b07-4d07-a701-28f46d72f3df","ExtendedProperties":[{"Name":"UserAgent","Value":"Mozilla/5.0"},{"Name":"ResultStatusDetail","Value":"Redirect"}],"DeviceProperties":[{"Name":"OS","Value":"Windows10"}]}'
        $rows = @([pscustomobject]@{ CreationDate = [datetime]'2026-11-29 16:17:21'; UserIds = 'a@contoso.com'; Operations = 'UserLoginFailed'; RecordType = 'AzureActiveDirectoryStsLogon'; AuditData = $audit })
        $sent = Send-McpLogAudit -Client 'Contoso' -Ticket '1' -Settings $settings -UalSignIns $rows
        $sent.Copied | Should -BeTrue
        $row = @(Import-Csv -LiteralPath (Join-Path (Join-Path $root 'Contoso_Ticket_1') 'SignInLogs_UnifiedAudit.csv'))[0]
        $row.CreatedDateTime | Should -Be '2026-11-29T16:17:21Z'
        $row.UserPrincipalName | Should -Be 'a@contoso.com'
        $row.IPAddress | Should -Be '203.0.113.5'
        $row.Status | Should -Be '50126'
        $row.FailureReason | Should -Be 'InvalidUserNameOrPassword'
        $row.AdditionalDetails | Should -Be 'Redirect'
        $row.ClientAppUsed | Should -Be 'Mozilla/5.0; Windows10'
        $row.Operation | Should -Be 'UserLoginFailed'
        $row.Source | Should -Be 'UnifiedAuditLog'
    }

    It 'reads the ticket time that names its zone ahead of a note header' {
        InModuleScope McpLogCase {
            $text = "[11/29/2026 18:43:23] SOC`nTime the incident occurred: Sunday November 29 2026, 06:39 PM UTC"
            (Read-McpTicketTime -Text $text).ToString('yyyy-MM-ddTHH:mm:ssZ') | Should -Be '2026-11-29T18:39:00Z'
            (Read-McpTicketTime -Text 'Seen at 2026-11-29T12:39:00-06:00').ToString('yyyy-MM-ddTHH:mm:ssZ') | Should -Be '2026-11-29T18:39:00Z'
            (Read-McpTicketTime -Text '[11/29/2026 18:43:23] note').ToString('yyyy-MM-ddTHH:mm:ssZ') | Should -Be '2026-11-29T18:43:23Z'
            Read-McpTicketTime -Text 'no time here' | Should -BeNullOrEmpty
        }
    }

    It 'writes time filters the MCP text comparison gets right for old and new cases' {
        InModuleScope McpLogCase {
            $from = [datetime]::SpecifyKind([datetime]'2026-11-29 18:29:00', 'Utc')
            $to = [datetime]::SpecifyKind([datetime]'2026-11-29 18:33:00', 'Utc')
            $inRange = {
                param($filters, [string]$value)
                foreach ($f in $filters) {
                    $cmp = [string]::CompareOrdinal($value, [string]$f.value)
                    if ($f.op -eq 'gte' -and $cmp -lt 0) { return $false }
                    if ($f.op -eq 'lte' -and $cmp -gt 0) { return $false }
                }
                return $true
            }
            $iso = @(Get-McpTimeFilters -Sample '2026-11-29T18:32:47Z' -From $from -To $to)
            $iso.value | Should -Be @('2026-11-29T18:29:00Z', '2026-11-29T18:33:00Z')
            @('2026-11-29T18:29:26Z', '2026-11-29T18:32:47Z', '2025-11-29T18:30:00Z', '2026-12-01T18:30:00Z', '2026-11-29T14:38:41Z') |
                Where-Object { & $inRange $iso $_ } | Should -Be @('2026-11-29T18:29:26Z', '2026-11-29T18:32:47Z')
            $old = @(Get-McpTimeFilters -Sample '11/29/2026 18:32:47' -From $from -To $to)
            $old.value | Should -Be @('11/29/2026 18:29:00', '11/29/2026 18:33:00')
            @('11/29/2026 18:29:26', '11/29/2026 18:32:47', '11/29/2025 18:30:00', '12/01/2026 18:30:00', '11/29/2026 14:38:41') |
                Where-Object { & $inRange $old $_ } | Should -Be @('11/29/2026 18:29:26', '11/29/2026 18:32:47')
            @(Get-McpTimeFilters -Sample '11/29/2026 18:32:47' -From $from.AddHours(-20) -To $to).Count | Should -Be 0
            @(Get-McpTimeFilters -Sample 'Nov 29 2026 6:32 PM' -From $from -To $to).Count | Should -Be 0
        }
    }

    It 'queries around the ticket time and tidies an old raw status in the review note' {
        $script:queried = New-Object System.Collections.Generic.List[string]
        Mock -ModuleName McpLogCase Read-McpLogSettings { [pscustomobject]@{ url = 'http://mcp.test'; token = 'test' } }
        Mock -ModuleName McpLogCase Invoke-McpLogTool {
            switch ($Name) {
                'log_find' { [pscustomobject]@{ matches = @([pscustomobject]@{ case = 'Contoso_Ticket_1'; files = @('SignInLogs.csv'); sources = @('SignInLogs') }) } }
                'log_open' { [pscustomobject]@{ handle = 'h1'; columns = @('CreatedDateTime', 'UserPrincipalName', 'IPAddress', 'Status', '_address', '_ip', '_time') } }
                'log_query' {
                    [void]$script:queried.Add([string]$Arguments.filters)
                    [pscustomobject]@{ total = 1; rows = @([pscustomobject]@{
                                CreatedDateTime = '11/29/2026 18:32:47'; IPAddress = '185.215.55.119'; _time = '11/29/2026 18:32:47'
                                Status = '@{errorCode=53003; failureReason=Access has been blocked by Conditional Access policies.; additionalDetails=If this is unexpected, see the policy.}'
                            }) }
                }
                default { $null }
            }
        }
        $ticket = "[11/29/2026 18:43:23] SOC`nTime the incident occurred: Sunday November 29 2026, 06:39 PM UTC"
        $note = Get-McpLogReviewNote -Facts ([pscustomobject]@{ useMcpLogs = $true; mcpCase = 'Contoso_Ticket_1'; mailbox = 'a@contoso.com'; ticket = $ticket; mcpSources = @('SignInLogs') })
        Should -Invoke -ModuleName McpLogCase Invoke-McpLogTool -ParameterFilter { $Name -eq 'log_query' -and [string]$Arguments.columns -match 'FailureReason' -and [string]$Arguments.columns -match 'Source' }
        $timeFilters = @($script:queried | Where-Object { $_ } | ForEach-Object { $_ | ConvertFrom-Json } | Where-Object { $_.column -eq '_time' })
        @($timeFilters | ForEach-Object { '{0} {1}' -f $_.op, $_.value }) | Should -Be @('gte 11/29/2026 15:39:00', 'lte 11/29/2026 19:39:00')
        $note | Should -Match 'from 3 hours before to 1 hour after the ticket time'
        $note | Should -Match '"Status":"53003"'
        $note | Should -Match '"FailureReason":"Access has been blocked by Conditional Access policies\."'
        $note | Should -Match '"AdditionalDetails":"If this is unexpected, see the policy\."'
        $note | Should -Not -Match '@\{errorCode'
    }

    It 'keeps ISO times from the MCP as text so the time filter sees the case format' {
        InModuleScope McpLogCase {
            Mock Invoke-RestMethod { [pscustomobject]@{ result = [pscustomobject]@{ content = @([pscustomobject]@{ text = '{"rows":[{"_time":"2026-11-29T22:59:20Z"}]}' }) } } }
            $page = Invoke-McpLogTool -Url 'http://mcp.test' -Token 'test' -Name 'log_query' -Arguments @{ handle = 'h1'; limit = 1 }
            $sample = [string]$page.rows[0]._time
            $sample | Should -Be '2026-11-29T22:59:20Z'
            $from = [datetime]::SpecifyKind([datetime]'2026-11-29 22:00:00', 'Utc')
            @(Get-McpTimeFilters -Sample $sample -From $from -To $from.AddHours(1)).value | Should -Be @('2026-11-29T22:00:00Z', '2026-11-29T23:00:00Z')
        }
    }

    It 'gives unified audit and Graph sign-ins their own pages so Graph rows cannot crowd them out' {
        $script:sourceQueries = New-Object System.Collections.Generic.List[string]
        Mock -ModuleName McpLogCase Read-McpLogSettings { [pscustomobject]@{ url = 'http://mcp.test'; token = 'test' } }
        Mock -ModuleName McpLogCase Invoke-McpLogTool {
            switch ($Name) {
                'log_find' { [pscustomobject]@{ matches = @([pscustomobject]@{ case = 'Contoso_Ticket_1'; files = @('SignInLogs.csv', 'SignInLogs_UnifiedAudit.csv'); sources = @('SignInLogs') }) } }
                'log_open' { [pscustomobject]@{ handle = 'h1'; columns = @('CreatedDateTime', 'UserPrincipalName', 'IPAddress', 'Status', 'Operation', 'Source', '_address', '_ip', '_time') } }
                'log_query' {
                    $wanted = ''
                    if ($Arguments.filters) { $wanted = [string](@($Arguments.filters | ConvertFrom-Json) | Where-Object { $_.column -eq 'Source' } | ForEach-Object { $_.value }) }
                    [void]$script:sourceQueries.Add(('{0}:{1}' -f $wanted, $Arguments.limit))
                    $rows = switch ($wanted) {
                        'UnifiedAuditLog' { @([pscustomobject]@{ CreatedDateTime = '2026-11-29T16:17:21Z'; IPAddress = '203.0.113.5'; Status = '50126'; Operation = 'UserLoginFailed'; Source = 'UnifiedAuditLog'; _time = '2026-11-29T16:17:21Z' }) }
                        'Graph' { @(1..20 | ForEach-Object { [pscustomobject]@{ CreatedDateTime = '2026-11-29T16:20:00Z'; IPAddress = '68.237.89.51'; Status = '0'; Operation = ''; Source = 'Graph'; _time = '2026-11-29T16:20:00Z' } } | Select-Object -First $Arguments.limit) }
                        default { @([pscustomobject]@{ CreatedDateTime = '2026-11-29T16:20:00Z'; Source = 'Graph'; _time = '2026-11-29T16:20:00Z' }) }
                    }
                    [pscustomobject]@{ total = @($rows).Count; returned = @($rows).Count; rows = @($rows) }
                }
                default { $null }
            }
        }
        $ticket = 'Time the incident occurred: Sunday November 29 2026, 04:15 PM UTC'
        $note = Get-McpLogReviewNote -Facts ([pscustomobject]@{ useMcpLogs = $true; mcpCase = 'Contoso_Ticket_1'; mailbox = 'a@contoso.com'; ticket = $ticket; mcpSources = @('SignInLogs') })
        $lines = @($note -split "`r?`n" | Where-Object { $_ -like 'SignInLogs*' })
        $lines.Count | Should -Be 4
        $lines[0] | Should -Match '^SignInLogs \(unified audit log, from 3 hours before to 1 hour after the ticket time\).*"Operation":"UserLoginFailed"'
        $lines[1] | Should -Match '^SignInLogs \(unified audit log, without the ticket time\)'
        $lines[2] | Should -Match '^SignInLogs \(Graph, from 3 hours before to 1 hour after the ticket time\).*"Source":"Graph"'
        $lines[3] | Should -Match '^SignInLogs \(Graph, without the ticket time\)'
        @($script:sourceQueries | Where-Object { $_ -like 'UnifiedAuditLog:*' }).Count | Should -Be 2
        @($script:sourceQueries | Where-Object { $_ -like 'Graph:*' }).Count | Should -Be 2
        @($script:sourceQueries | Where-Object { $_ -match ':(\d+)$' -and [int]$Matches[1] -gt 5 }).Count | Should -Be 0
    }

    It 'copies every CSV from an investigation folder into the case' {
        $export = Join-Path $TestDrive 'export'
        New-Item -ItemType Directory -Path $export | Out-Null
        foreach ($name in @(
            'InboxRules_Ticket_184933.csv',
            'ConditionalAccessPolicies.csv',
            'UserSecurityPosture.csv',
            'HistoricalMessageTrace_20261125_190010.csv',
            'SharePointOneDriveFileActions.csv'
        )) {
            "Name,Value`nrow,1" | Set-Content -LiteralPath (Join-Path $export $name) -Encoding UTF8
        }
        'note only' | Set-Content -LiteralPath (Join-Path $export 'SecurityAlerts_Error.txt') -Encoding UTF8
        $root = Join-Path $TestDrive 'mcpdata'
        $settings = [pscustomobject]@{
            url = ''; token = ''; host = ''; remotePath = ''; dataRoot = $root
        }
        $sent = Send-McpLogDirectory -Folder $export -Client 'Contoso' -Ticket '184933 184934' -Settings $settings
        $sent.Copied | Should -BeTrue
        $sent.Case | Should -Be 'Contoso_Ticket_184933'
        $case = Join-Path $root 'Contoso_Ticket_184933'
        Test-Path (Join-Path $case 'InboxRules_Ticket_184933.csv') | Should -BeTrue
        Test-Path (Join-Path $case 'ConditionalAccessPolicies.csv') | Should -BeTrue
        Test-Path (Join-Path $case 'UserSecurityPosture.csv') | Should -BeTrue
        Test-Path (Join-Path $case 'HistoricalMessageTrace_20261125_190010.csv') | Should -BeTrue
        Test-Path (Join-Path $case 'SharePointOneDriveFileActions.csv') | Should -BeTrue
        Test-Path (Join-Path $case 'SecurityAlerts_Error.txt') | Should -BeFalse
        $tickets = @(Get-Content -LiteralPath (Join-Path $case 'ticket.txt'))
        $tickets | Should -Contain '184933'
        $tickets | Should -Contain '184934'
    }
}
