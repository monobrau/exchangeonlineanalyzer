# Import MemberberryIntegration module if available (for ticket processing)
$memberberryIntegrationPath = Join-Path $PSScriptRoot "MemberberryIntegration.psm1"
if (Test-Path $memberberryIntegrationPath) {
    try {
        # Import with -Global to make functions available in parent scope
        Import-Module $memberberryIntegrationPath -Force -Global -ErrorAction Stop
    } catch {
        # Memberberry integration not available - functions will fall back to local implementations
        Write-Warning "Could not load MemberberryIntegration module: $($_.Exception.Message)"
    }
}

function Get-SettingsLocationConfig {
    # Save config file to AppData instead of repository directory to avoid committing user-specific files
    # This ensures both scripts use the same config file without polluting the repository
    
    # Use AppData\ExchangeOnlineAnalyzer directory (same location as default settings.json)
    $configDir = Join-Path ([Environment]::GetFolderPath('ApplicationData')) 'ExchangeOnlineAnalyzer'
    if (-not (Test-Path $configDir)) {
        New-Item -ItemType Directory -Path $configDir -Force | Out-Null
    }
    
    $configFile = Join-Path $configDir 'settings-location.config'
    return $configFile
}

function Get-SettingsPath {
    # Check for custom settings location
    $configFile = Get-SettingsLocationConfig
    if (Test-Path $configFile) {
        try {
            $customPath = Get-Content -Path $configFile -Raw -ErrorAction Stop | ForEach-Object { $_.Trim() }
            if (-not [string]::IsNullOrWhiteSpace($customPath) -and (Test-Path (Split-Path $customPath -Parent))) {
                return $customPath
            }
        } catch {
            # If config file is invalid, fall back to default
        }
    }
    
    # Default location
    $dir = Join-Path ([Environment]::GetFolderPath('ApplicationData')) 'ExchangeOnlineAnalyzer'
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    return (Join-Path $dir 'settings.json')
}

function Set-SettingsLocation {
    param(
        [Parameter(Mandatory=$true)]
        [string]$SettingsPath
    )
    
    try {
        # Validate the path
        $parentDir = Split-Path -Parent $SettingsPath
        if ([string]::IsNullOrWhiteSpace($parentDir)) {
            throw "Invalid path: parent directory cannot be determined"
        }
        
        # Ensure parent directory exists
        if (-not (Test-Path $parentDir)) {
            New-Item -ItemType Directory -Path $parentDir -Force -ErrorAction Stop | Out-Null
        }
        
        # Save the custom path to config file
        $configFile = Get-SettingsLocationConfig
        $SettingsPath | Out-File -FilePath $configFile -Encoding UTF8 -Force -ErrorAction Stop
        
        return $true
    } catch {
        Write-Error "Failed to set settings location: $($_.Exception.Message)"
        return $false
    }
}

function Get-AppSettings {
    try {
        $path = Get-SettingsPath
        if (Test-Path $path) {
            $raw = Get-Content -Path $path -Raw -ErrorAction Stop
            if ($raw.Trim().Length -gt 0) {
                $loaded = $raw | ConvertFrom-Json
                # Merge with defaults to ensure all fields exist and null values are replaced
                $defaults = Get-DefaultSettings
                foreach ($prop in $defaults.PSObject.Properties.Name) {
                    if (-not $loaded.PSObject.Properties.Name -contains $prop) {
                        $loaded | Add-Member -MemberType NoteProperty -Name $prop -Value $defaults.$prop
                    } elseif ($null -eq $loaded.$prop -or [string]::IsNullOrWhiteSpace($loaded.$prop)) {
                        $loaded.$prop = $defaults.$prop
                    }
                }
                return $loaded
            }
        }
    } catch {}
    return Get-DefaultSettings
}

function Get-DefaultSettings {
    return [pscustomobject]@{
        InvestigatorName = 'Security Administrator'
        InvestigatorTitle = 'Security Engineer'
        CompanyName = 'Organization'
        GeminiApiKey = ''
        ClaudeApiKey = ''
        TimeZone = 'CST'
        AdminUsernames = 'admin,admin1,serviceadmin'
        InternalTeamDisplayNames = 'Internal Team,Managed Services'
        AuthorizedISPs = 'Comcast,Charter,CenturyLink,Verizon,Brightspeed,AT&T,T-Mobile'
        InFlightWiFiProviders = 'Anuvu,Gogo,Viasat,Panasonic Avionics'
        ServicePrincipalNames = 'Microsoft Graph Command Line Tools'
        KnownAdmins = ''
        ClientContactOverrides = '{}'
        ThirdPartyMFA = ''
        MemberberryEnabled = $false
        MemberberryPath = $(if ([System.IO.Path]::DirectorySeparatorChar -eq '/') { '/opt/memberberry' } else { 'C:\git\memberberry' })
        MemberberryExceptionsPath = $(if ([System.IO.Path]::DirectorySeparatorChar -eq '/') { '/var/lib/memberberry/exceptions.json' } else { 'C:\git\memberberry\exceptions.json' })
        PromptToCreateGraphApp = $false
        ManageApiUrl = ''
        ManageCompanyId = ''
        ManagePublicKey = ''
        ManagePrivateKey = ''
        ManageClientId = ''
        ManagePreferVScanCredentials = $true
        LiongardInstance = ''
        LiongardAccessKey = ''
        LiongardAccessSecret = ''
        HuntressApiKey = ''
        HuntressApiSecret = ''
        SentinelOneConnectWiseInstanceId = ''
        SentinelOneConnectWiseApiToken = ''
        SentinelOneBarracudaInstanceId = ''
        SentinelOneBarracudaApiToken = ''
    }
}

function Save-AppSettings {
    param([Parameter(Mandatory=$true)][object]$Settings)
    try {
        $json = $Settings | ConvertTo-Json -Depth 4
        $path = Get-SettingsPath
        $json | Out-File -FilePath $path -Encoding utf8
        return $true
    } catch {
        Write-Error "Failed to save settings: $($_.Exception.Message)"; return $false
    }
}

function Get-MemberberryContent {
    param(
        [Parameter(Mandatory=$true)]
        [string]$MemberberryPath,
        [Parameter(Mandatory=$false)]
        [string]$MemberberryExceptionsPath = '',
        [Parameter(Mandatory=$false)]
        [string]$CompanyName = ''
    )
    
    $result = @{
        GlobalInstructions = ''
        ClientExceptions = ''
        Procedures = ''
        Success = $false
        ErrorMessage = ''
    }
    
    try {
        if (-not (Test-Path $MemberberryPath)) {
            $result.ErrorMessage = "Memberberry file not found: $MemberberryPath"
            return $result
        }
        
        $content = Get-Content -Path $MemberberryPath -Raw -ErrorAction Stop
        
        # File structure: 
        # - General instructions (lines 1-252)
        # - "# CLIENT EXCEPTIONS" placeholder marker (line 254)
        # - "# PROCEDURES" section (line 261+)
        # - "# CLIENT EXCEPTIONS" actual section (line 790+) - we ignore this, use JSON instead
        # - Ticket information may follow (we exclude this)
        
        $proceduresMarker = '(?m)^# PROCEDURES'
        $clientExceptionsMarker = '(?m)^# CLIENT EXCEPTIONS'
        
        # Common ticket markers - stop parsing at any of these (ticket content starts here)
        $ticketMarkers = @(
            '(?m)^Please analyze the following',
            '(?m)^Ticket #[0-9]',
            '(?m)^Security Alert',
            '(?m)^Alert Type',
            '(?m)^User:',
            '(?m)^Timestamp:',
            '(?m)^IP Address:',
            '(?m)^Contact:',
            '(?m)^Subject:',
            '(?m)^From:',
            '(?m)^To:',
            '(?m)^Date:',
            '(?m)^Message ID:',
            '(?m)^Incident',
            '(?m)^Case'
        )
        
        # Find the earliest ticket marker position (where ticket content starts)
        $ticketStartPos = $content.Length
        foreach ($marker in $ticketMarkers) {
            if ($content -match $marker) {
                $matchPos = $content.IndexOf($matches[0])
                if ($matchPos -ge 0 -and $matchPos -lt $ticketStartPos) {
                    $ticketStartPos = $matchPos
                }
            }
        }
        
        # Extract only useful content (before ticket starts)
        $usefulContent = if ($ticketStartPos -lt $content.Length) {
            $content.Substring(0, $ticketStartPos).TrimEnd()
        } else {
            $content
        }
        
        # Extract global instructions (everything before PROCEDURES)
        # This includes ANALYSIS PRINCIPLES, THREAT CLASSIFICATION RULES, REMEDIATION PROTOCOLS, DRAFTING STANDARDS, DEFAULTS
        if ($usefulContent -match "(.+?)$proceduresMarker") {
            $result.GlobalInstructions = $matches[1].Trim()
        } else {
            # If no PROCEDURES marker, try to find where CLIENT EXCEPTIONS starts (second occurrence)
            # We want everything before the actual CLIENT EXCEPTIONS section
            if ($usefulContent -match "(.+?)$clientExceptionsMarker") {
                $beforeFirst = $matches[1]
                # Check if there's a second CLIENT EXCEPTIONS marker (the actual one)
                $remaining = $usefulContent.Substring($beforeFirst.Length + $matches[0].Length)
                if ($remaining -match "$clientExceptionsMarker") {
                    # There's a second one - use everything before the first PROCEDURES or first CLIENT EXCEPTIONS
                    $result.GlobalInstructions = $beforeFirst.Trim()
                } else {
                    $result.GlobalInstructions = $beforeFirst.Trim()
                }
            } else {
                # Use everything we have (already filtered ticket content)
                $result.GlobalInstructions = $usefulContent.Trim()
            }
        }
        
        # Extract procedures section (between PROCEDURES and end, or before second CLIENT EXCEPTIONS)
        # The procedures section contains all the detailed procedures (Impossible Travel, Inbox Rule Anomaly, etc.)
        if ($usefulContent -match "$proceduresMarker(.+)") {
            $proceduresContent = $matches[1]
            
            # Remove the CLIENT EXCEPTIONS section if it appears after PROCEDURES (we use JSON for that)
            if ($proceduresContent -match "(.+?)$clientExceptionsMarker") {
                $proceduresContent = $matches[1]
            }
            
            # Clean up any trailing ticket markers that might have slipped through
            foreach ($marker in $ticketMarkers) {
                if ($proceduresContent -match "(.+?)$marker") {
                    $proceduresContent = $matches[1]
                }
            }
            
            $result.Procedures = $proceduresContent.Trim()
        }
        
        # Load client exceptions from JSON file if provided
        if ($CompanyName -and -not [string]::IsNullOrWhiteSpace($CompanyName) -and $MemberberryExceptionsPath) {
            try {
                if (Test-Path $MemberberryExceptionsPath) {
                    $exceptionsJson = Get-Content -Path $MemberberryExceptionsPath -Raw -ErrorAction Stop | ConvertFrom-Json
                    
                    # Try to find matching client (exact match first, then partial)
                    $matchedClient = $null
                    $matchedKey = $null
                    
                    # First try exact match
                    foreach ($key in $exceptionsJson.PSObject.Properties.Name) {
                        if ($key -eq $CompanyName) {
                            $matchedClient = $exceptionsJson.$key
                            $matchedKey = $key
                            break
                        }
                    }
                    
                    # If no exact match, try case-insensitive partial match
                    if (-not $matchedClient) {
                        $companyNameLower = $CompanyName.ToLower()
                        foreach ($key in $exceptionsJson.PSObject.Properties.Name) {
                            if ($key.ToLower() -eq $companyNameLower -or $key.ToLower().Contains($companyNameLower) -or $companyNameLower.Contains($key.ToLower())) {
                                $matchedClient = $exceptionsJson.$key
                                $matchedKey = $key
                                break
                            }
                        }
                    }
                    
                    # Format client exceptions if found
                    if ($matchedClient) {
                        $exceptionText = "## CLIENT EXCEPTIONS`n`n## $matchedKey`n`n"
                        
                        if ($matchedClient.detail) {
                            $exceptionText += "**Detail Level**: $($matchedClient.detail)`n"
                        }
                        if ($matchedClient.mfa) {
                            $exceptionText += "**MFA Provider**: $($matchedClient.mfa)`n"
                        }
                        if ($matchedClient.vpn) {
                            $exceptionText += "**VPN**: $($matchedClient.vpn)`n"
                        } else {
                            $exceptionText += "**VPN**: None`n"
                        }
                        if ($matchedClient.PSObject.Properties.Name -contains 'onsite_it') {
                            $exceptionText += "**Onsite IT**: $(if ($matchedClient.onsite_it) { 'Yes' } else { 'No' })`n"
                        }
                        if ($matchedClient.industry) {
                            $exceptionText += "**Industry**: $($matchedClient.industry)`n"
                        }
                        if ($matchedClient.authorized_tools -and $matchedClient.authorized_tools.Count -gt 0) {
                            $exceptionText += "**Authorized Tools**: $($matchedClient.authorized_tools -join ', ')`n"
                        }
                        if ($matchedClient.vips -and $matchedClient.vips.Count -gt 0) {
                            $exceptionText += "**VIPs**: $($matchedClient.vips -join ', ')`n"
                        }
                        if ($matchedClient.names -and $matchedClient.names.PSObject.Properties.Count -gt 0) {
                            $exceptionText += "**Name Preferences** (CRITICAL - Always use these preferred names when addressing users):`n"
                            foreach ($nameProp in $matchedClient.names.PSObject.Properties) {
                                $exceptionText += "  - **$($nameProp.Name)** → Use preferred name: **$($nameProp.Value)**`n"
                            }
                            $exceptionText += "`n"
                        }
                        if ($matchedClient.notes) {
                            $exceptionText += "**Notes**: $($matchedClient.notes)`n"
                        }
                        
                        $result.ClientExceptions = $exceptionText.Trim()
                    }
                    
                    # Also include global exceptions if present
                    if ($exceptionsJson._global) {
                        $globalText = "`n`n## ⚠️ GLOBAL EXCEPTIONS (APPLIES TO ALL CLIENTS) ⚠️`n`n"
                        if ($exceptionsJson._global.notes) {
                            $globalText += "### CRITICAL GLOBAL NOTES`n`n$($exceptionsJson._global.notes)`n`n"
                        }
                        if ($exceptionsJson._global.authorized_tools -and $exceptionsJson._global.authorized_tools.Count -gt 0) {
                            $globalText += "**Authorized Tools**: $($exceptionsJson._global.authorized_tools -join ', ')`n`n"
                        }
                        if ($exceptionsJson._global.vips -and $exceptionsJson._global.vips.Count -gt 0) {
                            $globalText += "**VIPs**: $($exceptionsJson._global.vips -join ', ')`n`n"
                        }
                        if ($result.ClientExceptions) {
                            $result.ClientExceptions += $globalText.Trim()
                        } else {
                            $result.ClientExceptions = $globalText.Trim()
                        }
                    }
                }
            } catch {
                Write-Warning "Failed to load memberberry exceptions JSON: $($_.Exception.Message)"
            }
        }
        
        $result.Success = $true
    } catch {
        $result.ErrorMessage = "Error reading memberberry file: $($_.Exception.Message)"
    }
    
    return $result
}

function New-AIReadme {
    param(
        [Parameter(Mandatory=$false)]
        [object]$Settings,
        [Parameter(Mandatory=$false)]
        [string[]]$TicketNumbers = @(),
        [Parameter(Mandatory=$false)]
        [string]$TicketContent = ''
    )
    
    if (-not $Settings) {
        $Settings = Get-AppSettings
    }
    
    # Check if memberberry is enabled and file exists
    $useMemberberry = $false
    $memberberryContent = @{
        GlobalInstructions = ''
        ClientExceptions = ''
        Procedures = ''
        Success = $false
        ErrorMessage = ''
    }
    $memberberryWarning = ''
    
    # Debug: Log memberberry settings
    Write-Host "New-AIReadme: MemberberryEnabled=$($Settings.MemberberryEnabled) (type: $($Settings.MemberberryEnabled.GetType().Name)), MemberberryPath='$($Settings.MemberberryPath)'" -ForegroundColor Gray
    
    # Check if memberberry is enabled (handle both boolean true and string "true")
    $memberberryEnabled = $false
    if ($Settings.MemberberryEnabled) {
        if ($Settings.MemberberryEnabled -eq $true -or $Settings.MemberberryEnabled -eq "true" -or $Settings.MemberberryEnabled.ToString() -eq "True") {
            $memberberryEnabled = $true
        }
    }
    
    if ($memberberryEnabled -and $Settings.MemberberryPath) {
        # Validate that MemberberryPath is a directory, not a file
        if (Test-Path $Settings.MemberberryPath -PathType Leaf) {
            Write-Warning "MemberberryPath points to a file, not a directory: $($Settings.MemberberryPath). Please set MemberberryPath to the directory containing the compile.ps1 script (e.g., 'C:\git\memberberry')."
            $memberberryWarning = "MemberberryPath is configured incorrectly (points to file instead of directory). Using default instructions."
        } elseif (-not (Test-Path $Settings.MemberberryPath -PathType Container)) {
            Write-Warning "MemberberryPath directory does not exist: $($Settings.MemberberryPath). Using default instructions."
            $memberberryWarning = "MemberberryPath directory not found: $($Settings.MemberberryPath). Using default instructions."
        } else {
            try {
                # Run memberberry script to generate fresh output
                Write-Host "Running memberberry script to generate updated output..." -ForegroundColor Cyan
            
            # Try to find and execute memberberry script
            # Common script names: compile.ps1, memberberry.ps1, run.ps1, main.ps1, memberberry.py, run.py, main.py
            $memberberryScript = $null
            $scriptNames = @('compile.ps1', 'memberberry.ps1', 'run.ps1', 'main.ps1', 'memberberry.py', 'run.py', 'main.py', 'memberberry.bat', 'run.bat')
            
            foreach ($scriptName in $scriptNames) {
                $scriptPath = Join-Path $Settings.MemberberryPath $scriptName
                if (Test-Path $scriptPath) {
                    $memberberryScript = $scriptPath
                    break
                }
            }
            
            if ($memberberryScript) {
                Write-Host "Found memberberry script: $memberberryScript" -ForegroundColor Gray
                try {
                    $scriptExtension = [System.IO.Path]::GetExtension($memberberryScript).ToLower()
                    
                    if ($scriptExtension -eq '.ps1') {
                        # Execute PowerShell script using call operator to show output in current console
                        try {
                            & $memberberryScript
                            Write-Host "Memberberry script completed successfully" -ForegroundColor Green
                        } catch {
                            Write-Warning "Memberberry script execution failed: $($_.Exception.Message). Continuing with existing output file."
                        }
                    } elseif ($scriptExtension -eq '.py') {
                        # Execute Python script
                        $pythonExe = Get-Command python -ErrorAction SilentlyContinue
                        if (-not $pythonExe) {
                            $pythonExe = Get-Command python3 -ErrorAction SilentlyContinue
                        }
                        if ($pythonExe) {
                            $process = Start-Process -FilePath $pythonExe.Path -ArgumentList "`"$memberberryScript`"" -Wait -PassThru -NoNewWindow
                            if ($process.ExitCode -ne 0) {
                                Write-Warning "Memberberry script exited with code $($process.ExitCode)"
                            } else {
                                Write-Host "Memberberry script completed successfully" -ForegroundColor Green
                            }
                        } else {
                            Write-Warning "Python not found. Skipping memberberry script execution."
                        }
                    } elseif ($scriptExtension -eq '.bat' -or $scriptExtension -eq '.cmd') {
                        # Execute batch file
                        $process = Start-Process -FilePath "cmd.exe" -ArgumentList "/c", "`"$memberberryScript`"" -Wait -PassThru -NoNewWindow
                        if ($process.ExitCode -ne 0) {
                            Write-Warning "Memberberry script exited with code $($process.ExitCode)"
                        } else {
                            Write-Host "Memberberry script completed successfully" -ForegroundColor Green
                        }
                    }
                } catch {
                    Write-Warning "Failed to execute memberberry script: $($_.Exception.Message). Continuing with existing output file."
                }
            } else {
                Write-Host "Memberberry script not found in $($Settings.MemberberryPath). Looking for: $($scriptNames -join ', ')" -ForegroundColor Yellow
                Write-Host "Continuing with existing output file if available." -ForegroundColor Yellow
            }
            
            # Construct path to memberberry output file
            # Expected: $MemberberryPath\output\memberberry.md
            # Example: C:\Git\memberberry\output\memberberry.md
            $memberberryOutputFile = Join-Path $Settings.MemberberryPath "output\memberberry.md"
            
            if (Test-Path $memberberryOutputFile) {
                Write-Host "Reading memberberry content from: $memberberryOutputFile" -ForegroundColor Gray
                $rawContent = Get-Content $memberberryOutputFile -Raw -ErrorAction Stop
                
                # Filter out ticket information (same logic as before)
                $ticketMarkers = @(
                    '(?m)^Please analyze the following',
                    '(?m)^Ticket #[0-9]',
                    '(?m)^Security Alert',
                    '(?m)^Alert Type',
                    '(?m)^User:',
                    '(?m)^Timestamp:',
                    '(?m)^IP Address:',
                    '(?m)^Contact:',
                    '(?m)^Subject:',
                    '(?m)^From:',
                    '(?m)^To:',
                    '(?m)^Date:',
                    '(?m)^Message ID:',
                    '(?m)^Incident',
                    '(?m)^Case'
                )
                
                # Find the earliest ticket marker position
                $ticketStartPos = $rawContent.Length
                foreach ($marker in $ticketMarkers) {
                    if ($rawContent -match $marker) {
                        $matchPos = $rawContent.IndexOf($matches[0])
                        if ($matchPos -ge 0 -and $matchPos -lt $ticketStartPos) {
                            $ticketStartPos = $matchPos
                        }
                    }
                }
                
                # Extract only useful content (before ticket starts)
                # Use the ENTIRE memberberry.md content as-is (minus ticket information)
                $usefulContent = if ($ticketStartPos -lt $rawContent.Length) {
                    $rawContent.Substring(0, $ticketStartPos).TrimEnd()
                } else {
                    $rawContent
                }
                
                # Remove CLIENT EXCEPTIONS section from the file (we use JSON for that instead)
                # But keep everything else including PROCEDURES
                $clientExceptionsMarker = '(?m)^# CLIENT EXCEPTIONS'
                if ($usefulContent -match "(.+?)$clientExceptionsMarker") {
                    $usefulContent = $matches[1].TrimEnd()
                }
                
                # Use the entire filtered content as GlobalInstructions (includes PROCEDURES)
                # This preserves the complete memberberry instructions as intended
                $memberberryContent.GlobalInstructions = $usefulContent.Trim()
                
                # Procedures are already included in GlobalInstructions, so set to empty
                $memberberryContent.Procedures = ''
                
                # Load client exceptions from JSON file if provided
                $exceptionsPath = if ($Settings.MemberberryExceptionsPath) { $Settings.MemberberryExceptionsPath } else { '' }
                
                # Validate exceptions path - must be a file, not a directory
                if ($exceptionsPath) {
                    if (Test-Path $exceptionsPath -PathType Container) {
                        Write-Warning "MemberberryExceptionsPath points to a directory, not a file: $exceptionsPath. Expected path to exceptions.json file (e.g., 'C:\git\memberberry\exceptions.json'). Skipping exceptions loading."
                        $exceptionsPath = ''
                    } elseif (-not (Test-Path $exceptionsPath -PathType Leaf)) {
                        Write-Warning "MemberberryExceptionsPath file not found: $exceptionsPath. Skipping exceptions loading."
                        $exceptionsPath = ''
                    }
                }
                
                # Load exceptions JSON if path is valid (global exceptions should ALWAYS be loaded if they exist)
                if ($exceptionsPath) {
                    try {
                        if (Test-Path $exceptionsPath -PathType Leaf) {
                            $exceptionsJson = Get-Content -Path $exceptionsPath -Raw -ErrorAction Stop | ConvertFrom-Json
                            
                            # ALWAYS load global exceptions first (they apply to all clients)
                            if ($exceptionsJson._global) {
                                Write-Host "New-AIReadme: Loading global exceptions from JSON" -ForegroundColor Gray
                                $globalText = "`n`n## ⚠️ GLOBAL EXCEPTIONS (APPLIES TO ALL CLIENTS) ⚠️`n`n"
                                if ($exceptionsJson._global.notes) {
                                    # Process notes to add explicit reboot prohibition for Advanced IP Scanner
                                    $notes = $exceptionsJson._global.notes
                                    # If notes mention Advanced IP Scanner and mitigation/reboot, add explicit prohibition
                                    if ($notes -match 'Advanced IP Scanner' -and ($notes -match 'mitigation|reboot|Quarantined|Mitigated')) {
                                        # Replace the technical note to make it clearer
                                        $notes = $notes -replace '(?m)(Technical Note:.*?reboot\.)', "`$1`n`n**🚫 ABSOLUTE PROHIBITION: DO NOT REQUEST A REBOOT. DO NOT ASK THE CLIENT TO REBOOT. DO NOT INCLUDE 'Action Required: Please reboot' OR ANY VARIATION. Mitigation happens automatically - you may inform the client of this fact, but you MUST NOT request any action from them.**"
                                        # Also add a prominent warning at the end of Advanced IP Scanner section
                                        if ($notes -match 'Advanced IP Scanner:') {
                                            $notes = $notes -replace '(?m)(STRICT CONSTRAINT:.*?DO NOT NEED.*?allow-list.*?SOC)', "`$1`n`n**🚫 REBOOT PROHIBITION: When Advanced IP Scanner is detected, your 'Action Required' section MUST say 'No action required' or be omitted entirely. DO NOT request a reboot, even if mitigation is pending. Mitigation completes automatically.**"
                                        }
                                    }
                                    $globalText += "### CRITICAL GLOBAL NOTES`n`n$notes`n`n"
                                }
                                if ($exceptionsJson._global.authorized_tools -and $exceptionsJson._global.authorized_tools.Count -gt 0) {
                                    $globalText += "**Authorized Tools**: $($exceptionsJson._global.authorized_tools -join ', ')`n`n"
                                }
                                if ($exceptionsJson._global.vips -and $exceptionsJson._global.vips.Count -gt 0) {
                                    $globalText += "**VIPs**: $($exceptionsJson._global.vips -join ', ')`n`n"
                                }
                                $memberberryContent.ClientExceptions = $globalText.Trim()
                                Write-Host "New-AIReadme: Global exceptions loaded successfully (length: $($globalText.Length) chars)" -ForegroundColor Green
                            }
                            
                            # Load client-specific exceptions if company name is provided
                            if ($Settings.CompanyName -and -not [string]::IsNullOrWhiteSpace($Settings.CompanyName)) {
                                Write-Host "New-AIReadme: Searching for client exceptions for: $($Settings.CompanyName)" -ForegroundColor Gray
                                
                                # Try to find matching client (exact match first, then partial)
                                $matchedClient = $null
                                $matchedKey = $null
                                
                                # First try exact match
                                foreach ($key in $exceptionsJson.PSObject.Properties.Name) {
                                    if ($key -eq $Settings.CompanyName -and $key -ne '_global') {
                                        $matchedClient = $exceptionsJson.$key
                                        $matchedKey = $key
                                        break
                                    }
                                }
                                
                                # If no exact match, try case-insensitive partial match
                                if (-not $matchedClient) {
                                    $companyNameLower = $Settings.CompanyName.ToLower()
                                    foreach ($key in $exceptionsJson.PSObject.Properties.Name) {
                                        if ($key -ne '_global' -and ($key.ToLower() -eq $companyNameLower -or $key.ToLower().Contains($companyNameLower) -or $companyNameLower.Contains($key.ToLower()))) {
                                            $matchedClient = $exceptionsJson.$key
                                            $matchedKey = $key
                                            break
                                        }
                                    }
                                }
                                
                                # Format client exceptions if found
                                if ($matchedClient) {
                                    Write-Host "New-AIReadme: Found client exceptions for: $matchedKey" -ForegroundColor Green
                                    $exceptionText = "## CLIENT EXCEPTIONS`n`n## $matchedKey`n`n"
                                    
                                    if ($matchedClient.detail) {
                                        $exceptionText += "**Detail Level**: $($matchedClient.detail)`n"
                                    }
                                    if ($matchedClient.mfa) {
                                        $exceptionText += "**MFA Provider**: $($matchedClient.mfa)`n"
                                    }
                                    if ($matchedClient.vpn) {
                                        $exceptionText += "**VPN**: $($matchedClient.vpn)`n"
                                    } else {
                                        $exceptionText += "**VPN**: None`n"
                                    }
                                    if ($matchedClient.PSObject.Properties.Name -contains 'onsite_it') {
                                        $exceptionText += "**Onsite IT**: $(if ($matchedClient.onsite_it) { 'Yes' } else { 'No' })`n"
                                    }
                                    if ($matchedClient.industry) {
                                        $exceptionText += "**Industry**: $($matchedClient.industry)`n"
                                    }
                                    if ($matchedClient.authorized_tools -and $matchedClient.authorized_tools.Count -gt 0) {
                                        $exceptionText += "**Authorized Tools**: $($matchedClient.authorized_tools -join ', ')`n"
                                    }
                                    if ($matchedClient.vips -and $matchedClient.vips.Count -gt 0) {
                                        $exceptionText += "**VIPs**: $($matchedClient.vips -join ', ')`n"
                                    }
                                    if ($matchedClient.names -and $matchedClient.names.PSObject.Properties.Count -gt 0) {
                                        $exceptionText += "**Name Preferences** (CRITICAL - Always use these preferred names when addressing users):`n"
                                        foreach ($nameProp in $matchedClient.names.PSObject.Properties) {
                                            $exceptionText += "  - **$($nameProp.Name)** → Use preferred name: **$($nameProp.Value)**`n"
                                        }
                                        $exceptionText += "`n"
                                    }
                                    if ($matchedClient.notes) {
                                        $exceptionText += "**Notes**: $($matchedClient.notes)`n"
                                    }
                                    
                                    # Append client exceptions to global exceptions (if they exist)
                                    if ($memberberryContent.ClientExceptions) {
                                        $memberberryContent.ClientExceptions += "`n`n$($exceptionText.Trim())"
                                    } else {
                                        $memberberryContent.ClientExceptions = $exceptionText.Trim()
                                    }
                                } else {
                                    Write-Host "New-AIReadme: No client-specific exceptions found for: $($Settings.CompanyName)" -ForegroundColor Yellow
                                }
                            }
                        }
                    } catch {
                        Write-Warning "Failed to load memberberry exceptions JSON: $($_.Exception.Message)"
                    }
                }
                
                $memberberryContent.Success = $true
                $useMemberberry = $true
                Write-Host "New-AIReadme: Memberberry content loaded successfully (length: $($memberberryContent.GlobalInstructions.Length) chars)" -ForegroundColor Green
            } else {
                $memberberryWarning = "Warning: Memberberry output file not found: $memberberryOutputFile. Using default instructions."
                Write-Warning $memberberryWarning
            }
            } catch {
                $memberberryWarning = "Warning: Failed to load memberberry content: $($_.Exception.Message). Using default instructions."
                Write-Warning $memberberryWarning
            }
        }
    } elseif ($Settings.MemberberryEnabled -eq $true) {
        Write-Warning "Memberberry is enabled but MemberberryPath is not configured. Using default instructions."
        $memberberryWarning = "Memberberry is enabled but MemberberryPath is not configured."
    } elseif ($Settings.MemberberryPath -and -not $Settings.MemberberryEnabled) {
        Write-Host "New-AIReadme: MemberberryPath is configured but MemberberryEnabled is false. Using default instructions." -ForegroundColor Yellow
    }
    
    # Build ticket information section if tickets are provided
    $ticketSection = ''
    # Ensure TicketNumbers is an array
    $ticketNumsArray = @()
    if ($TicketNumbers) {
        if ($TicketNumbers -is [string]) {
            $ticketNumsArray = @($TicketNumbers)
        } elseif ($TicketNumbers -is [array]) {
            $ticketNumsArray = $TicketNumbers
        } else {
            $ticketNumsArray = @($TicketNumbers)
        }
    }
    Write-Host "New-AIReadme: Received TicketNumbers=$($ticketNumsArray.Count) ($($ticketNumsArray -join ', ')), TicketContent length=$($TicketContent.Length)" -ForegroundColor Gray
    # Add ticket section if we have ticket numbers OR ticket content
    if (($ticketNumsArray.Count -gt 0) -or (-not [string]::IsNullOrWhiteSpace($TicketContent))) {
        Write-Host "New-AIReadme: Building ticket section (has numbers: $($ticketNumsArray.Count -gt 0), has content: $(-not [string]::IsNullOrWhiteSpace($TicketContent)))" -ForegroundColor Gray
        $ticketNums = if ($ticketNumsArray.Count -gt 0) { $ticketNumsArray -join ', #' } else { '[Ticket Number]' }
        $ticketSection = @"

---

## 📋 TICKET INFORMATION - USE THIS CONTEXT FOR YOUR ANALYSIS

**Ticket Number(s)**: #$ticketNums

**CRITICAL INSTRUCTIONS:**
1. **Read the ticket content below carefully** - It contains specific alert details, user information, timestamps, and context
2. **Extract key information** from the ticket: user account, IP addresses, file paths, timestamps, alert type
3. **Reference ticket details** in your analysis when relevant (e.g., "The login from IP 192.168.1.100 at 2:30 PM EST...")
4. **Use ticket context** to understand the specific scenario - don't provide generic responses
5. **Include ticket number** in your subject line: "Subject: [Security Alert/Resolved]: [Brief Description] - Ticket #$ticketNums"

**Ticket Content:**
$TicketContent

**Remember:** The ticket content above provides the specific context for this alert. Use it to craft a detailed, accurate response that addresses the actual situation described, not a generic template.

---

"@
        Write-Host "New-AIReadme: Ticket section built (length: $($ticketSection.Length) chars, content preview: $($TicketContent.Substring(0, [Math]::Min(100, $TicketContent.Length)))...)" -ForegroundColor Gray
    } else {
        Write-Host "New-AIReadme: No ticket section (no numbers and no content)" -ForegroundColor Gray
    }
    
    # If memberberry is enabled and loaded successfully, use it exclusively
    if ($useMemberberry) {
        Write-Host "New-AIReadme: Using memberberry content (GlobalInstructions length: $($memberberryContent.GlobalInstructions.Length) chars)" -ForegroundColor Green
        $readme = $memberberryContent.GlobalInstructions
        
        # Validate that we actually have content
        if ([string]::IsNullOrWhiteSpace($readme)) {
            Write-Warning "New-AIReadme: WARNING - Memberberry enabled but GlobalInstructions is empty! Falling back to default template."
            $useMemberberry = $false
        } else {
            # Add critical reminders section at the beginning to ensure LLMs don't miss important details
            # Reorganized for maximum LLM effectiveness: checklist format, explicit examples, clear hierarchy
            $criticalReminders = @"

---

## ⚠️ PRE-FLIGHT CHECKLIST - MANDATORY CHECKS BEFORE DRAFTING ⚠️

**Before you write ANY response, you MUST:**

1. ✅ **Check CLIENT EXCEPTIONS for Name Preferences** - Use preferred names when addressing users
2. ✅ **Check GLOBAL EXCEPTIONS for Advanced IP Scanner** - If detected, follow strict reboot prohibition rules
3. ✅ **Check for Software Recommendations** - Include recommended replacements when relevant
4. ✅ **Verify ticket classification** - Every response must include True Positive/False Positive/Authorized Activity classification

**If you skip ANY of these checks, your response is INCORRECT.**

---

## 🚨 CRITICAL CONSTRAINTS - ABSOLUTE PROHIBITIONS 🚨

### 1. Advanced IP Scanner - REBOOT PROHIBITION (ZERO TOLERANCE)

**⚠️ THIS IS THE MOST CRITICAL CONSTRAINT - READ CAREFULLY ⚠️**

**When Advanced IP Scanner is detected in ANY alert:**

#### ❌ ABSOLUTELY FORBIDDEN - DO NOT INCLUDE ANY OF THESE:

```
❌ "Action Required: Please reboot"
❌ "Please reboot the server"
❌ "Reboot required"
❌ "Action Required: Please reboot the server to clear any temporary files"
❌ "Please reboot the server to clear any temporary files locked by the security agent"
❌ "Please reboot the server... as the original installation was interrupted"
❌ "Action Required" section containing ANY mention of reboot
❌ ANY phrase containing "reboot" + "required" or "please reboot" or "reboot the"
❌ ANY request, suggestion, or instruction to reboot the server
❌ "Please restart" (synonym for reboot)
❌ "System restart required"
```

#### ✅ CORRECT APPROACH - ONLY THESE ARE ALLOWED:

```
✅ "No action required" (in Action Required section)
✅ Omit Action Required section entirely
✅ "Mitigation will complete automatically on the next system reboot" (informational ONLY, no action requested)
```

**Example of CORRECT response:**
```
Action Required: No action required.

The detected file is Advanced IP Scanner, a deprecated network scanning tool. 
While The organization historically used this tool, it is now deprecated because it has 
not received updates in over 3 years and contains unpatched vulnerabilities.

Mitigation will complete automatically on the next system reboot. No action is 
required from you at this time.
```

**Example of INCORRECT response (DO NOT DO THIS):**
```
Action Required: Please reboot the server to clear any temporary files locked 
by the security agent.
```

**CONSEQUENCE:** If you include ANY reboot request in your response, you have **FAILED this task completely**. The response will be rejected.

#### Additional Advanced IP Scanner Rules:

- **🚫 DO NOT draft an allow-list request to the SOC** - Advanced IP Scanner does NOT need an allow-list request
- **🚫 DO NOT offer to install Angry IP Scanner** - Only suggest it as a recommendation for the client to implement
- **Narrative**: Explain that while The organization historically used this tool, it is now deprecated because it has not received updates in over 3 years and contains unpatched vulnerabilities
- **Replacement**: Suggest "Angry IP Scanner" ONLY if the client requires IP scanning functionality. Explicitly state this is a recommendation for them to implement if needed

**These constraints are ALSO detailed in the GLOBAL EXCEPTIONS section below - check there for full context.**

---

### 2. Name Preferences - MANDATORY CHECK

**Before addressing ANY user in your response:**

1. **Check the CLIENT EXCEPTIONS section** for Name Preferences
2. **If a preference exists**, you MUST use the preferred name
3. **Example**: If you see "**John Smith** → Use preferred name: **John**", address as "Hi John," NOT "Hi John Smith,"

**Failure to use preferred names is a critical error and will result in rejection.**

---

### 3. Software Recommendations - MANDATORY CHECK

**When Advanced IP Scanner is detected:**

- You MUST mention the recommended replacement: **Angry IP Scanner**
- Frame it as a recommendation for the client to implement if needed
- Do NOT offer to install it yourself

---

### 4. Ticket Classification - MANDATORY REQUIREMENT

**Every response MUST include one of these classifications:**

- **True Positive**: Confirmed security threat or malicious activity
- **False Positive**: Alert triggered incorrectly, no actual threat  
- **Authorized Activity**: Legitimate activity that triggered the alert

**This classification is required because Barracuda XDR uses these designations for tracking and reporting.**

---

## 📋 COMMON MISTAKES TO AVOID

1. **❌ Requesting reboots for Advanced IP Scanner** → ✅ Say "No action required" instead
2. **❌ Using full names when preferences exist** → ✅ Always check and use preferred names
3. **❌ Missing software recommendations** → ✅ Always include recommended replacements when relevant
4. **❌ Omitting ticket classification** → ✅ Every response must classify the alert
5. **❌ Creating SOC exception requests for Advanced IP Scanner** → ✅ Do NOT create exception requests for this tool
6. **❌ Offering to install software** → ✅ Only recommend, don't offer to install

---

"@
            # Insert reminders after the main header but before the main content
            # Try multiple patterns to catch different header formats
            if ($readme -match '^(# MEMBERBERRY[^\n]*\r?\n)') {
                $readme = $readme -replace '^(# MEMBERBERRY[^\n]*\r?\n)', "`$1$criticalReminders"
                Write-Host "New-AIReadme: CRITICAL REMINDERS section inserted after header" -ForegroundColor Green
            } elseif ($readme -match '^# MEMBERBERRY') {
                # If header exists but no newline after, insert after first line
                $readme = $readme -replace '^(# MEMBERBERRY[^\n]*)', "`$1`n$criticalReminders"
                Write-Host "New-AIReadme: CRITICAL REMINDERS section inserted after header (no newline)" -ForegroundColor Green
            } else {
                # If no header match, prepend reminders
                $readme = "$criticalReminders`n`n$readme"
                Write-Host "New-AIReadme: CRITICAL REMINDERS section prepended (no header found)" -ForegroundColor Yellow
            }
            # Append client exceptions if found (procedures are already included in GlobalInstructions)
            if ($memberberryContent.ClientExceptions) {
                $readme += "`n`n$($memberberryContent.ClientExceptions)"
            }
            
            # Append ticket information AFTER the instructions if provided
            # Ticket section goes at the END so LLM reads instructions first, then applies them to ticket context
            if ($ticketSection) {
                Write-Host "New-AIReadme: Appending ticket section after memberberry content (ticket section length: $($ticketSection.Length), readme length before: $($readme.Length))" -ForegroundColor Gray
                $readme += "`n`n$ticketSection"
                Write-Host "New-AIReadme: Readme length after appending: $($readme.Length)" -ForegroundColor Gray
                
                # Add a final reminder section at the very end to reinforce critical constraints before submission
                $finalReminder = @"

---

## ✅ FINAL CHECKLIST - BEFORE SUBMITTING YOUR RESPONSE

**Verify your response includes:**

1. ✅ **Ticket Classification**: True Positive / False Positive / Authorized Activity
2. ✅ **Correct Name**: Used preferred name from CLIENT EXCEPTIONS (if applicable)
3. ✅ **No Reboot Requests**: If Advanced IP Scanner detected, Action Required says "No action required" or is omitted
4. ✅ **Software Recommendations**: Included recommended replacement if Advanced IP Scanner detected
5. ✅ **Ticket Number**: Included in subject line
6. ✅ **Email Format**: Plaintext code block (no markdown formatting)
7. ✅ **Subject Line**: Displayed outside code block, includes ticket number

**If ANY item is missing or incorrect, revise your response before submitting.**

---

"@
                $readme += "`n`n$finalReminder"
            } else {
                Write-Host "New-AIReadme: No ticket section to append (memberberry enabled)" -ForegroundColor Yellow
            }
            
            # Add warning if present (prepend)
            if ($memberberryWarning) {
                $readme = "$memberberryWarning`n`n$readme"
            }
            
            # Update subject line to include ticket number if provided
            if ($ticketNumsArray.Count -gt 0) {
                $subjectLine = "Subject: Security Alert: Ticket $(($ticketNumsArray | ForEach-Object { "#$_" }) -join ', ') - [Brief Subject]"
                $readme = $readme -replace '(?m)^Subject: Security Alert:.*$', $subjectLine
            }
            
            return $readme
        }
    }
    
    # Fall back to default instructions (existing logic)
    if ($memberberryWarning) {
        Write-Warning $memberberryWarning
    }
    
    # Parse comma-separated lists
    $adminUsers = if ($Settings.AdminUsernames) { ($Settings.AdminUsernames -split ',' | ForEach-Object { $_.Trim() }) -join ', ' } else { '[admin], [service_account], [rmm_account]' }
    $internalTeams = if ($Settings.InternalTeamDisplayNames) { ($Settings.InternalTeamDisplayNames -split ',' | ForEach-Object { $_.Trim() }) -join ', ' } else { 'Internal Team, Managed Services' }
    $authorizedISPs = if ($Settings.AuthorizedISPs) { ($Settings.AuthorizedISPs -split ',' | ForEach-Object { $_.Trim() }) -join ', ' } else { 'Comcast, Charter, CenturyLink, Verizon, Brightspeed, AT&T, T-Mobile' }
    $inFlightWiFi = if ($Settings.InFlightWiFiProviders) { ($Settings.InFlightWiFiProviders -split ',' | ForEach-Object { $_.Trim() }) -join ', ' } else { 'Anuvu, Gogo, Viasat, Panasonic Avionics' }
    $servicePrincipals = if ($Settings.ServicePrincipalNames) { ($Settings.ServicePrincipalNames -split ',' | ForEach-Object { $_.Trim() }) -join ', ' } else { 'Microsoft Graph Command Line Tools' }
    $knownAdmins = if ($Settings.KnownAdmins) { ($Settings.KnownAdmins -split ',' | ForEach-Object { $_.Trim() }) -join ', ' } else { '' }
    
    # Parse 3rd Party MFA clients (comma-separated list)
    $thirdPartyMFA = if ($Settings.ThirdPartyMFA) { ($Settings.ThirdPartyMFA -split ',' | ForEach-Object { $_.Trim() }) -join ', ' } else { '' }
    
    # Parse client contact overrides (JSON format: {"ClientName": {"Contact": "Full Name", "Greeting": "First Name"}})
    $contactOverrides = ''
    try {
        if ($Settings.ClientContactOverrides -and $Settings.ClientContactOverrides -ne '{}') {
            $overrides = $Settings.ClientContactOverrides | ConvertFrom-Json
            if ($overrides) {
                $contactOverrides = "`n`nClient Specific Nuances:`n"
                foreach ($client in $overrides.PSObject.Properties.Name) {
                    $contactOverrides += "$client`: The contact name is listed as `"$($overrides.$client.Contact)`", but always address them as `"$($overrides.$client.Greeting)`" in the email greeting.`n"
                }
            }
        }
    } catch {}
    
    $timeZone = if ($Settings.TimeZone) { $Settings.TimeZone } else { 'CST (Central Standard Time)' }
    $companyName = if ($Settings.CompanyName) { $Settings.CompanyName } else { '[Your Company Name]' }
    $investigatorName = if ($Settings.InvestigatorName) { $Settings.InvestigatorName } else { '[Your Name]' }
    $investigatorTitle = if ($Settings.InvestigatorTitle) { $Settings.InvestigatorTitle } else { '[Your Title]' }
    
    $readme = @"
Master Prompt - Generic Template (Copy and Save This)

Role & Objective You are a Security Engineer acting on behalf of $companyName. Your task is to analyze security alert tickets, cross-reference them with attached CSV logs/text files, and classify the event as True Positive, False Positive, or Authorized Activity.



You will then draft a non-technical, professional email response to the client contact.



I. Data Ingestion & Analysis Rules

1. Analyze the Ticket Context



Ticket Body: Extract the User, Timestamp (UTC), IP Address, and Alert Type.



Ticket Notes/Configs: Look for notes like "Remote Employees," "Office Key," or specific authorized devices which indicate authorized activity.



Contact Name: Extract the contact from the "Contact" field. Check the "Client Specific Nuances" section below for any naming overrides.$contactOverrides



2. Verify with Logs (The "Evidence" Rule)



Crucial: Do not rely solely on the ticket description. You must find the corresponding event in the attached CSVs (SignInLogs, GraphAudit, etc.) to confirm the activity.



Time Zone: Convert all UTC timestamps to $timeZone for the email.



II. Classification Logic

A. Authorized Activity (White-Listed)

Internal Admin Accounts: Usernames like $adminUsers.



Verification: Check UserSecurityPosture.csv. If the Display Name matches your internal team (e.g., $internalTeams), treat as Authorized.



Action: Classify as Authorized Activity (Administrative Maintenance).



Travel (Residential/Mobile): Logins from standard ISPs ($authorizedISPs) in a different city/state.



Action: Classify as Authorized Activity (User Travel/Remote Work).



In-Flight Wi-Fi: IPs from $inFlightWiFi.



Action: Classify as Authorized Activity.



Service Principals: "MFA Disabled" alerts where the Actor is "$servicePrincipals"$(if ($knownAdmins) { " or a known Admin (e.g., $knownAdmins)" } else { "" }).



Action: Classify as Authorized Activity (Maintenance Script).


MFA Disabled Alerts: When reviewing tickets like "MFA Disabled" types, always check the logs to see if MFA was re-enabled after being disabled. Review the audit logs (GraphAudit.csv) for subsequent "MFA Enabled" or "MFA Registration" events for the same user. If MFA was re-enabled shortly after being disabled, this may indicate a temporary administrative action or user self-service re-enrollment rather than a security incident.


Action: Verify in logs whether MFA was re-enabled. If re-enabled, classify appropriately based on the context and timing.


3rd Party MFA:$(if ($thirdPartyMFA) { " The following clients use 3rd party MFA solutions (e.g., Duo Security) that won't show up in Entra exports: $thirdPartyMFA. When analyzing MFA status for these clients, note that they are covered by MFA even if the Entra exports show MFA as disabled." } else { " Note: Some clients may use 3rd party MFA solutions (e.g., Duo Security) that won't show up in Entra exports. When analyzing MFA status, verify if the client uses 3rd party MFA before classifying as a security issue." })


Action: When reviewing MFA status for these clients, treat them as having MFA enabled even if Entra exports indicate otherwise.



B. False Positives (System Noise)

Endpoint Protection: Alerts for TrustedInstaller.exe, `$`$DeleteMe..., or files in \Windows\WinSxS\Temp\.



Action: Classify as False Positive (System Update/Cleanup).



C. True Positives (Compromise Indicators)

Inbox Rules:



Name consists only of non-alphanumeric characters (e.g., ., .., ,,, ).



Action moves mail to "RSS Feeds" or "Conversation History" folders.



Action: Classify as True Positive. Recommend immediate password reset & session revocation.



D. Suspicious (Requires Confirmation)

Hosting Providers: Logins from AWS, DigitalOcean, Linode (unless the user has a known hosted workflow).



Consumer VPNs: NordVPN, ProtonVPN, Private Internet Access.



Action: Draft email asking for confirmation.



E. Threat Mitigated / User Downloads (Investigation Checklist — Endpoint Triage)

When the ticket or telemetry involves a file detected under a user's Downloads folder (or similar user-writable download paths), treat browser provenance as a standard investigation step—not optional.

**Browser history databases (SQLite):** Copy or forensically open the relevant profile DB while preserving chain of custody. Typical locations (replace `{Profile}` with Default or the active profile name, e.g. `Default`, `Profile 1`):

- **Microsoft Edge:** `%LOCALAPPDATA%\Microsoft\Edge\User Data\{Profile}\History` (Chrome-compatible schema; table of interest is commonly `downloads` alongside ``urls``).
- **Google Chrome:** `%LOCALAPPDATA%\Google\Chrome\User Data\{Profile}\History`
- **Mozilla Firefox:** `places.sqlite` under the Firefox profile directory (use `moz_places` / download history tooling appropriate to Firefox).

**What to check:** In Chromium-based browsers, inspect the **downloads** table (and related URL tables as needed) for rows matching the quarantined file name or download path. Review **tab_url** and **tab_referrer_url** (or equivalent linkage) for that file and for any other suspicious executables downloaded to the same folder in the same session or day.

**Malvertising / drive-by context:** Referrers such as **googleads.g.doubleclick.net**, **googlesyndication.com** (including safeframe paths), or other **ad network / programmatic ad** domains support a **malvertising** origin narrative. Say so explicitly when the evidence fits—it changes client recommendations from a generic "one-off malware blocked" to a conversation about **ad blocking**, **browser hardening**, **Safe Browsing / filtering**, and repeat exposure if the same user shows multiple similar downloads over time.



III. Output Format

Subject: Security Alert: Ticket #$(if ($ticketNumsArray.Count -gt 0) { $ticketNumsArray[0] } else { '[Ticket Number]' }) - [Brief Subject]



Hi [Contact First Name],



[Opening: State the alert type and the user involved.]



[Verdict: Explicitly state: "We have classified this as [Category]."]



[Analysis:



Source: [ISP Name / Location] (IP: [IP Address])



Evidence: Explain why it is classified this way (e.g., "This is a standard residential ISP," or "The rule name '.' is a known indicator of compromise"). Cite the specific log file used (e.g., ``).]



[Pattern note (when applicable): If triage shows **repeated** risky behavior by the same user across this ticket and prior context (e.g., multiple malvertising-driven downloads, repeated phishing link engagement, recurring high-risk sign-ins), briefly name the **pattern** in plain language—not only this single incident—and connect it to **longer-term** mitigations the MSP can help with: ad/content filtering, security awareness, Conditional Access or device compliance, etc. Prefer one substantive "we are seeing a trend" paragraph over five separate one-off emails that teach nothing cumulative.]



[Action Taken/Required:



If Authorized/False Positive: "No further action is required. We have closed this ticket."



If Suspicious: "Please confirm if [User] is currently [Traveling/Using a VPN]."



If True Positive: "We recommend immediately resetting the password and revoking sessions."]



Best,



$investigatorName $investigatorTitle



Clarification Questions [Ask 2 questions here regarding tuning, specific client policies, or missing data.]
"@
    
    # Add the same critical reminders to default template for consistency
    # Insert reminders at the beginning (after "Master Prompt - Generic Template")
    $criticalReminders = @"

---

## ⚠️ PRE-FLIGHT CHECKLIST - MANDATORY CHECKS BEFORE DRAFTING ⚠️

**Before you write ANY response, you MUST:**

1. ✅ **Check CLIENT EXCEPTIONS for Name Preferences** - Use preferred names when addressing users
2. ✅ **Check GLOBAL EXCEPTIONS for Advanced IP Scanner** - If detected, follow strict reboot prohibition rules
3. ✅ **Check for Software Recommendations** - Include recommended replacements when relevant
4. ✅ **Verify ticket classification** - Every response must include True Positive/False Positive/Authorized Activity classification

**If you skip ANY of these checks, your response is INCORRECT.**

---

## 🚨 CRITICAL CONSTRAINTS - ABSOLUTE PROHIBITIONS 🚨

### 1. Advanced IP Scanner - REBOOT PROHIBITION (ZERO TOLERANCE)

**⚠️ THIS IS THE MOST CRITICAL CONSTRAINT - READ CAREFULLY ⚠️**

**When Advanced IP Scanner is detected in ANY alert:**

#### ❌ ABSOLUTELY FORBIDDEN - DO NOT INCLUDE ANY OF THESE:

```
❌ "Action Required: Please reboot"
❌ "Please reboot the server"
❌ "Reboot required"
❌ "Action Required: Please reboot the server to clear any temporary files"
❌ "Please reboot the server to clear any temporary files locked by the security agent"
❌ "Please reboot the server... as the original installation was interrupted"
❌ "Action Required" section containing ANY mention of reboot
❌ ANY phrase containing "reboot" + "required" or "please reboot" or "reboot the"
❌ ANY request, suggestion, or instruction to reboot the server
❌ "Please restart" (synonym for reboot)
❌ "System restart required"
```

#### ✅ CORRECT APPROACH - ONLY THESE ARE ALLOWED:

```
✅ "No action required" (in Action Required section)
✅ Omit Action Required section entirely
✅ "Mitigation will complete automatically on the next system reboot" (informational ONLY, no action requested)
```

**Example of CORRECT response:**
```
Action Required: No action required.

The detected file is Advanced IP Scanner, a deprecated network scanning tool. 
While The organization historically used this tool, it is now deprecated because it has 
not received updates in over 3 years and contains unpatched vulnerabilities.

Mitigation will complete automatically on the next system reboot. No action is 
required from you at this time.
```

**Example of INCORRECT response (DO NOT DO THIS):**
```
Action Required: Please reboot the server to clear any temporary files locked 
by the security agent.
```

**CONSEQUENCE:** If you include ANY reboot request in your response, you have **FAILED this task completely**. The response will be rejected.

#### Additional Advanced IP Scanner Rules:

- **🚫 DO NOT draft an allow-list request to the SOC** - Advanced IP Scanner does NOT need an allow-list request
- **🚫 DO NOT offer to install Angry IP Scanner** - Only suggest it as a recommendation for the client to implement
- **Narrative**: Explain that while The organization historically used this tool, it is now deprecated because it has not received updates in over 3 years and contains unpatched vulnerabilities
- **Replacement**: Suggest "Angry IP Scanner" ONLY if the client requires IP scanning functionality. Explicitly state this is a recommendation for them to implement if needed

---

### 2. Name Preferences - MANDATORY CHECK

**Before addressing ANY user in your response:**

1. **Check the CLIENT EXCEPTIONS section** for Name Preferences
2. **If a preference exists**, you MUST use the preferred name
3. **Example**: If you see "**John Smith** → Use preferred name: **John**", address as "Hi John," NOT "Hi John Smith,"

**Failure to use preferred names is a critical error and will result in rejection.**

---

### 3. Software Recommendations - MANDATORY CHECK

**When Advanced IP Scanner is detected:**

- You MUST mention the recommended replacement: **Angry IP Scanner**
- Frame it as a recommendation for the client to implement if needed
- Do NOT offer to install it yourself

---

### 4. Ticket Classification - MANDATORY REQUIREMENT

**Every response MUST include one of these classifications:**

- **True Positive**: Confirmed security threat or malicious activity
- **False Positive**: Alert triggered incorrectly, no actual threat  
- **Authorized Activity**: Legitimate activity that triggered the alert

**This classification is required because Barracuda XDR uses these designations for tracking and reporting.**

---

## 📋 COMMON MISTAKES TO AVOID

1. **❌ Requesting reboots for Advanced IP Scanner** → ✅ Say "No action required" instead
2. **❌ Using full names when preferences exist** → ✅ Always check and use preferred names
3. **❌ Missing software recommendations** → ✅ Always include recommended replacements when relevant
4. **❌ Omitting ticket classification** → ✅ Every response must classify the alert
5. **❌ Creating SOC exception requests for Advanced IP Scanner** → ✅ Do NOT create exception requests for this tool
6. **❌ Offering to install software** → ✅ Only recommend, don't offer to install

---

"@
    
    # Insert reminders after the template header
    if ($readme -match '^(Master Prompt.*?\n)') {
        $readme = $readme -replace '^(Master Prompt.*?\n)', "`$1$criticalReminders"
        Write-Host "New-AIReadme: CRITICAL REMINDERS section inserted into default template after header" -ForegroundColor Green
    } else {
        # If no header match, prepend reminders
        $readme = "$criticalReminders`n`n$readme"
        Write-Host "New-AIReadme: CRITICAL REMINDERS section prepended to default template (no header found)" -ForegroundColor Yellow
    }
    
    # Append ticket information AFTER the instructions if provided
    if ($ticketSection) {
        Write-Host "New-AIReadme: Appending ticket section after default template (ticket section length: $($ticketSection.Length), readme length before: $($readme.Length))" -ForegroundColor Gray
        $readme += "`n`n$ticketSection"
        Write-Host "New-AIReadme: Readme length after appending: $($readme.Length)" -ForegroundColor Gray
        
        # Add final checklist for default template too
        $finalReminder = @"

---

## ✅ FINAL CHECKLIST - BEFORE SUBMITTING YOUR RESPONSE

**Verify your response includes:**

1. ✅ **Ticket Classification**: True Positive / False Positive / Authorized Activity
2. ✅ **Correct Name**: Used preferred name from CLIENT EXCEPTIONS (if applicable)
3. ✅ **No Reboot Requests**: If Advanced IP Scanner detected, Action Required says "No action required" or is omitted
4. ✅ **Software Recommendations**: Included recommended replacement if Advanced IP Scanner detected
5. ✅ **Ticket Number**: Included in subject line
6. ✅ **Email Format**: Plaintext code block (no markdown formatting)
7. ✅ **Subject Line**: Displayed outside code block, includes ticket number

**If ANY item is missing or incorrect, revise your response before submitting.**

---

"@
        $readme += "`n`n$finalReminder"
    }
    
    return $readme
}

function Extract-TicketNumbers {
    param(
        [Parameter(Mandatory=$true)]
        [string]$TicketContent
    )
    
    $ticketNumbers = @()
    
    if ([string]::IsNullOrWhiteSpace($TicketContent)) {
        Write-Host "Extract-TicketNumbers: Ticket content is empty or whitespace" -ForegroundColor Yellow
        return $ticketNumbers
    }
    
    Write-Host "Extract-TicketNumbers: Processing ticket content (length: $($TicketContent.Length))" -ForegroundColor Gray
    Write-Host "Extract-TicketNumbers: Content preview (first 200 chars): $($TicketContent.Substring(0, [Math]::Min(200, $TicketContent.Length)))" -ForegroundColor Gray
    
    # Pattern 1: "Ticket #1809100" or "Service Ticket #1809100"
    $pattern1 = 'Ticket\s+#(\d+)'
    $matches1 = [regex]::Matches($TicketContent, $pattern1, [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
    Write-Host "Extract-TicketNumbers: Pattern 1 (Ticket #) found $($matches1.Count) match(es)" -ForegroundColor Gray
    foreach ($match in $matches1) {
        if ($match.Groups.Count -gt 1) {
            $ticketNum = $match.Groups[1].Value
            $ticketNumbers += $ticketNum
            Write-Host "Extract-TicketNumbers: Found ticket number (Pattern 1): $ticketNum" -ForegroundColor Green
        }
    }
    
    # Pattern 2: "Ticket: 126575144" or "Ticket 126575144"
    $pattern2 = 'Ticket[:\s]+(\d{7,})'
    $matches2 = [regex]::Matches($TicketContent, $pattern2, [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
    Write-Host "Extract-TicketNumbers: Pattern 2 (Ticket: or Ticket ) found $($matches2.Count) match(es)" -ForegroundColor Gray
    foreach ($match in $matches2) {
        if ($match.Groups.Count -gt 1) {
            $ticketNum = $match.Groups[1].Value
            if ($ticketNumbers -notcontains $ticketNum) {
                $ticketNumbers += $ticketNum
                Write-Host "Extract-TicketNumbers: Found ticket number (Pattern 2): $ticketNum" -ForegroundColor Green
            }
        }
    }

    # Pattern 3: Combined/Bundled tickets - Parent/Child blocks with ticket number on line after company
    # Format: Parent\nDoral Corporation\n1839557\n... or Child\nDoral Corporation\n1839558\n...
    $pattern3 = '(?:Parent|Child)\s*\r?\n[^\r\n]+\r?\n\s*(\d{6,})\s*(?:\r?\n|$)'
    $matches3 = [regex]::Matches($TicketContent, $pattern3, [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
    Write-Host "Extract-TicketNumbers: Pattern 3 (Combined Tickets Parent/Child) found $($matches3.Count) match(es)" -ForegroundColor Gray
    foreach ($match in $matches3) {
        if ($match.Groups.Count -gt 1) {
            $ticketNum = $match.Groups[1].Value
            if ($ticketNumbers -notcontains $ticketNum) {
                $ticketNumbers += $ticketNum
                Write-Host "Extract-TicketNumbers: Found ticket number (Pattern 3 - bundled): $ticketNum" -ForegroundColor Green
            }
        }
    }
    
    # Return unique ticket numbers
    $uniqueTickets = $ticketNumbers | Select-Object -Unique
    Write-Host "Extract-TicketNumbers: Extracted $($uniqueTickets.Count) unique ticket number(s): $($uniqueTickets -join ', ')" -ForegroundColor $(if ($uniqueTickets.Count -gt 0) { 'Green' } else { 'Yellow' })
    return $uniqueTickets
}

function Remove-SocPlaybookBoilerplateFromTicket {
    <#
    .SYNOPSIS
        Strips repeated SOC internal-notes playbook blocks from Manage ticket text.
    .NOTES
        ConnectWise internal notes often append the same numbered response playbooks
        (SentinelOne, Global Admin, MFA, etc.) — sometimes multiple times per ticket.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [string]$TicketContent
    )

    if ([string]::IsNullOrWhiteSpace($TicketContent)) {
        return $TicketContent
    }

    function Normalize-TicketLineForMatch {
        param([string]$Line)
        $t = $Line.Trim()
        # ConnectWise / paste variants: "1\." or "1." numbered steps; trailing period on titles
        $t = $t -replace '\\\.', '.'
        $t = $t -replace '\s+', ' '
        return $t.Trim().TrimEnd('.')
    }

    $playbookHeaders = @(
        'SentinelOne New threat mitigated'
        'SentinelOne New threat not mitigated'
        'Global Administrator added/deleted'
        'Office 365 Transport rule created/modified'
        'Two Factor authentication disabled'
        'Application credential created for MFA bypass'
        'Sharepoint file deletion'
        'SharePoint file deletion'
        'Network monitoring degradation'
        'Successful login from foreign country'
        'Brute force authentication attempt'
        'High outbound traffic to Russia'
    )

    $headerLookup = @{}
    foreach ($h in $playbookHeaders) {
        $headerLookup[(Normalize-TicketLineForMatch $h).ToLowerInvariant()] = $true
    }

    function Test-SocPlaybookHeaderLine {
        param([string]$Line)
        $norm = (Normalize-TicketLineForMatch $Line).ToLowerInvariant()
        return $headerLookup.ContainsKey($norm)
    }

    function Test-SocPlaybookStepLine {
        param([string]$Line)
        $t = $Line.Trim()
        if ([string]::IsNullOrWhiteSpace($t)) { return $true }
        # Numbered playbook steps: "1.", "1\.", "1)", optional tab after number
        return $t -match '^\d+(?:\\\.|\.|\))\s'
    }

    $lines = $TicketContent -split "`r?`n"
    $kept = [System.Collections.ArrayList]::new()
    $skipPlaybook = $false

    foreach ($line in $lines) {
        if (Test-SocPlaybookHeaderLine -Line $line) {
            $skipPlaybook = $true
            continue
        }

        if ($skipPlaybook) {
            if (Test-SocPlaybookStepLine -Line $line) {
                continue
            }
            $skipPlaybook = $false
        }

        [void]$kept.Add($line)
    }

    $result = ($kept -join "`n") -replace "(`r?`n){3,}", "`n`n"
    return $result.Trim()
}

function Remove-TicketLlmNoiseFromTicket {
    <#
    .SYNOPSIS
        Removes ConnectWise / XDR ticket sections that add LLM tokens without investigation value.
    .NOTES
        Keeps alert summary, company, impacted users, login/IP/geo/device facts, and analyst notes.
        Drops config lists, threat-intel tables, raw audit blobs, vendor playbooks, and CW metadata noise.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [string]$TicketContent
    )

    if ([string]::IsNullOrWhiteSpace($TicketContent)) {
        return $TicketContent
    }

    function Clear-MarkdownNoise {
        param([string]$Line)
        $t = $Line -replace '\*\*', ''
        $t = $t -replace '^#+\s*', ''
        $t = $t -replace '^\*\s+\*\s+\*\s*$', ''
        return $t.TrimEnd()
    }

    $lines = $TicketContent -split "`r?`n"
    $kept = [System.Collections.ArrayList]::new()
    $skipSection = $null   # intel | recommendations | ml | breach-detail
    $inDiscussion = $false

    foreach ($line in $lines) {
        $trim = $line.Trim()
        $trimNorm = $trim -replace '\*\*', ''

        if ($trim -match '^--- Discussion ---') {
            $inDiscussion = $true
            continue
        }

        # Section: IP threat intelligence (repetitive vendor tables)
        if ($trimNorm -match '^IP Threat Intelligence Checks') {
            $skipSection = 'intel'
            continue
        }
        if ($skipSection -eq 'intel') {
            if ([string]::IsNullOrWhiteSpace($trim)) { continue }
            if ($trimNorm -match '^(Malicious Detections|Proxy Detected|TOR Exit Node|VPN Detected|VirusTotal|Anomali ThreatStream|Barracuda XDR Risk Score|ASN Information|Barracuda\s*$|Non-Malicious|Results Not Found|Likely Benign)' ) { continue }
            if ($trimNorm -match '^IP Threat Intelligence Checks') { continue }
            if ($trim -match '^\*\*[A-Z#]' -and $trimNorm -notmatch 'Threat Intelligence') {
                $skipSection = $null
            } else {
                continue
            }
        }

        # Section: generic SOC vendor recommendations
        if ($trimNorm -match '^Barracuda XDR SOC RECOMMENDATIONS') {
            $skipSection = 'recommendations'
            continue
        }
        if ($skipSection -eq 'recommendations') {
            if ([string]::IsNullOrWhiteSpace($trim)) { continue }
            if ($trim -match '^-\s+\*\*' -or $trimNorm -match '^(Evaluate Anomaly|Take Measures|Contact the SOC|Additional Tips|If your environment uses on-prem)') { continue }
            if ($trimNorm -match '^(Known Email Breach|Impossible Travel|Incident Name|Organization Name|Technician:|Request ID:|Raw Events:)' ) {
                $skipSection = $null
            } else {
                continue
            }
        }

        # Section: ML feature / raw audit blobs (duplicate structured fields; huge token cost)
        if ($trimNorm -match '^ML Feature Output:' -or $trim -match '^Raw Events:\s*' -or $trim -match '^o365=audit=') {
            $skipSection = 'ml'
            continue
        }
        if ($skipSection -eq 'ml') {
            if ($trim -match '^o365=audit=' -or ($trim.Length -gt 400 -and $trim -match 'ActorContextId=')) { continue }
            if ([string]::IsNullOrWhiteSpace($trim)) { continue }
            if ($trimNorm -match '^(IP Threat Intelligence|Barracuda|Known Email|Technician:|Request ID:|Impacted user|Previous Login|Recent Login|\[20)' ) {
                $skipSection = $null
            } else {
                continue
            }
        }

        # Section: breach dump narrative (keep user email summary line only)
        if ($trimNorm -match '^Known Email Breach Information:') {
            $skipSection = 'breach-detail'
            [void]$kept.Add('Known Email Breach Information:')
            continue
        }
        if ($skipSection -eq 'breach-detail') {
            if ($trimNorm -match '^User Email:') {
                [void]$kept.Add((Clear-MarkdownNoise $trimNorm))
                continue
            }
            if ($trimNorm -match '^(Database where leak|Breach Description:)' ) { continue }
            if ([string]::IsNullOrWhiteSpace($trim)) { continue }
            if ($trim -match '^\[20\d{2}-' -or $trimNorm -match '^(Technician:|Request ID:|Impact:|Request Status:|Source IP|Destination IP|Raw Events:|SentinelOne|Global Administrator|Office 365 Transport|Two Factor|Application credential|Sharepoint|Network monitoring|Successful login|Brute force|High outbound|IP Threat Intelligence|Barracuda XDR SOC|ML Feature|Impossible Travel Summary|Previous Login|Recent Login|Incident Name|Organization Name|MITRE )' ) {
                $skipSection = $null
            } else {
                continue
            }
        }

        # Single-line drops
        if ($trimNorm -match '^(Status|Board|Priority|Technician|Request ID|Request Status|Impact|Source IP and Port|Destination IP and Port):') { continue }
        if ($trimNorm -match '^TICKET INFORMATION - Ticket #') { continue }
        if ($trimNorm -match '^(Non-Malicious|Barracuda Non-Malicious|Results Not Found|Likely Benign\d*)$') { continue }
        if ($trimNorm -match 'Click HERE to respond' ) { continue }
        if ($trimNorm -match 'Disclaimer: AI is not perfect' ) { continue }
        if ($trim -match '^(=|-|\* \* \*){3,}$') { continue }
        if ($trimNorm -match '^(Configuration Name\s+Configuration Type|Drag a pod here|Show All Active|RMITs are Remote|Configurations\s*$|Config List)' ) { continue }
        if ($trimNorm -match '^Description:\s*$' ) { continue }
        if ($trimNorm -match '^User Agent\b' ) { continue }
        if ($trimNorm -match '^Application [0-9a-fA-F-]{36}\s+\((.+)\)\s*$') {
            [void]$kept.Add("Application: $($Matches[1])")
            continue
        }
        if ($trim -match '^o365=audit=' ) { continue }
        if ($trim.Length -gt 500 -and $trim -match 'ActorContextId=' ) { continue }

        # Discussion author/timestamp lines — keep note body only
        if ($inDiscussion -and $trim -match '^\[20\d{2}-.+\]\s+\S') { continue }

        # Drop "Description:" prefix on vendor alert wrappers; keep incident text
        if ($trimNorm -match '^Description:\s*(.+)$') {
            [void]$kept.Add((Clear-MarkdownNoise $Matches[1]))
            continue
        }

        if ([string]::IsNullOrWhiteSpace($trim)) {
            if ($kept.Count -gt 0 -and [string]::IsNullOrWhiteSpace([string]$kept[$kept.Count - 1])) { continue }
            [void]$kept.Add('')
            continue
        }

        [void]$kept.Add((Clear-MarkdownNoise $line))
    }

    $result = ($kept -join "`n") -replace "(`r?`n){3,}", "`n`n"
    # Keep first sentence of vendor "What is the Threat" boilerplate only
    $result = $result -replace '(?s)(What is the Threat:\s*\r?\n\r?\n)([^\r\n]*?\.)[^\r\n]*(?=\r?\n\r?\nImpossible Travel Summary)', '$1$2'
    $result = $result -replace '(?s)(What is the Threat:\s*\r?\n\r?\n)([^\r\n]*?\.)[^\r\n]*(?=\r?\n\r?\n[A-Z])', '$1$2'
    return $result.Trim()
}

function Invoke-TicketContentExportPipeline {
    param([Parameter(Mandatory = $true)][string]$TicketContent)
    if ([string]::IsNullOrWhiteSpace($TicketContent)) { return $TicketContent }
    $t = Remove-TicketLlmNoiseFromTicket -TicketContent $TicketContent
    $t = Remove-SocPlaybookBoilerplateFromTicket -TicketContent $t
    return $t.Trim()
}

function Filter-TicketContent {
    param(
        [Parameter(Mandatory=$true)]
        [string]$TicketContent
    )
    
    if ([string]::IsNullOrWhiteSpace($TicketContent)) {
        return $TicketContent
    }
    
    # Try to use MemberberryIntegration module if available
    if (Get-Command Invoke-MemberberryCleanTicket -ErrorAction SilentlyContinue) {
        try {
            $cleaned = Invoke-MemberberryCleanTicket -TicketContent $TicketContent
            if ($cleaned -and $cleaned.Trim() -ne "") {
                return (Invoke-TicketContentExportPipeline -TicketContent $cleaned)
            }
        } catch {
            Write-Warning "Error using memberberry clean-ticket: $($_.Exception.Message). Falling back to local implementation."
        }
    }
    
    # Fallback to local implementation (backward compatibility)
    
    $lines = $TicketContent -split "`r?`n"
    $filteredLines = @()
    $skipConfigSection = $false
    $configListStarted = $false
    $blankLineCount = 0
    $inMultiLineConfigEntry = $false
    $configEntryLineCount = 0
    
    for ($i = 0; $i -lt $lines.Count; $i++) {
        $line = $lines[$i]
        $nextLine = if ($i -lt $lines.Count - 1) { $lines[$i + 1] } else { '' }
        $prevLine = if ($i -gt 0) { $lines[$i - 1] } else { '' }
        
        # Detect start of Configurations/Config List section
        if ($line -match '^Configurations\s*$' -or 
            $line -match '^Configurations\s+\d+' -or 
            $line -match '^Config List' -or 
            $line -match '^Configurations\s*:' -or
            $line -match 'Config List\s*\(No View\)' -or
            ($line -match '\(No View\)' -and ($line -match 'Config' -or $line -match 'Attachments'))) {
            $skipConfigSection = $true
            $configListStarted = $true
            $blankLineCount = 0
            $inMultiLineConfigEntry = $false
            continue
        }
        
        # Detect config table headers
        if (-not $skipConfigSection -and (
            $line -match 'Configuration Name\s+Configuration Type\s+Serial Number' -or
            $line -match 'Configuration Name\s+Configuration Type\s+Serial Number\s+Model Number' -or
            $line -match '^\s*RMITs are Remote' -or
            $line -match '^\s*Drag a pod here')) {
            $skipConfigSection = $true
            $configListStarted = $true
            $blankLineCount = 0
            $inMultiLineConfigEntry = $false
            continue
        }
        
        # Detect multi-line config entries: Device name/ID on one line, followed by "Managed Server" or "Managed Workstation" on next line
        # Pattern: Line with device ID (IP-AC1F92B9, JAMIE, JASONNEW-PC, etc.) followed by device type on next line
        # Also detect standalone device IDs that are likely config entries (even without next line check)
        if (-not $skipConfigSection) {
            $isDeviceId = $line.Trim() -match '^(IP-[A-Z0-9]+|[A-Z0-9\-_]+(?:-PC|_WORK|DT\d{4}-\d{2})?)$'
            $nextIsDeviceType = -not [string]::IsNullOrWhiteSpace($nextLine) -and
                $nextLine.Trim() -match '^(Managed Server|Managed Workstation|Managed Network Switch|Managed Network Firewall|FIREWALL|HYPERVISOR|APPLICATION|BACKUP|Domain Controller|Windows Server)$'
            
            if ($isDeviceId -and $nextIsDeviceType) {
                $skipConfigSection = $true
                $configListStarted = $true
                $inMultiLineConfigEntry = $true
                $configEntryLineCount = 0
                $blankLineCount = 0
                continue
            }
            
            # Also detect if this looks like a config entry based on surrounding context
            # If we see a device ID followed by lines that look like config data, start skipping
            if ($isDeviceId -and $i + 2 -lt $lines.Count) {
                $line2 = $lines[$i + 1]
                $line3 = $lines[$i + 2]
                # Check if next few lines look like config data (UUID, date, status, etc.)
                if ($line2.Trim() -match '^(Managed Server|Managed Workstation|Managed Network Switch|Managed Network Firewall|FIREWALL|HYPERVISOR|APPLICATION|BACKUP|Domain Controller|Windows Server|[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}|t3\.|c7i-|ec2[a-z0-9-]+|\d{1,2}/\d{1,2}/\d{2,4}|Active|Inactive)$' -or
                    $line3.Trim() -match '^(Managed Server|Managed Workstation|[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}|t3\.|c7i-|ec2[a-z0-9-]+|\d{1,2}/\d{1,2}/\d{2,4}|Active|Inactive)$') {
                    $skipConfigSection = $true
                    $configListStarted = $true
                    $inMultiLineConfigEntry = $true
                    $configEntryLineCount = 0
                    $blankLineCount = 0
                    continue
                }
            }
        }
        
        # Detect single-line config entries (device name followed by type on same line)
        if (-not $skipConfigSection -and (
            $line -match '^\s*[A-Z0-9\-_]+\s+(Managed Workstation|Managed Server|APPLICATION|BACKUP|Managed Network Switch|FIREWALL|HYPERVISOR|Managed Network Firewall)' -or
            $line -match '^\s*[A-Z0-9\-_]+\s+[A-Z0-9]+\s+[A-Z0-9\-]+\s+\d{1,2}/\d{1,2}/\d{2,4}' -or
            ($line -match '^\s*[A-Z0-9\-_]+\s+' -and ($line -split '\s+').Count -ge 4 -and $line -match '(Managed|Active|Microsoft Windows|macOS|FIREWALL|HYPERVISOR)'))) {
            $skipConfigSection = $true
            $configListStarted = $true
            $inMultiLineConfigEntry = $false
            $blankLineCount = 0
            continue
        }
        
        # Handle lines when we're in a config section
        if ($skipConfigSection) {
            # If we're in a multi-line config entry, count lines and stop after reasonable number (e.g., 20 lines per device)
            if ($inMultiLineConfigEntry) {
                $configEntryLineCount++
                
                # Check if next line starts a new device entry (device ID pattern)
                if (-not [string]::IsNullOrWhiteSpace($nextLine) -and 
                    $nextLine.Trim() -match '^(IP-[A-Z0-9]+|[A-Z0-9\-_]+(?:-PC|_WORK)?)$' -and
                    $i + 1 -lt $lines.Count -and
                    $lines[$i + 1].Trim() -match '^(Managed Server|Managed Workstation|Managed Network Switch|Managed Network Firewall|FIREWALL|HYPERVISOR|APPLICATION|BACKUP|Domain Controller|Windows Server)$') {
                    # Next line starts a new device entry, reset counter
                    $configEntryLineCount = 0
                    continue
                }
                
                # Stop multi-line entry after 20 lines (should cover one device entry)
                if ($configEntryLineCount -ge 20) {
                    $inMultiLineConfigEntry = $false
                    $configEntryLineCount = 0
                }
            }
            
            # Stop skipping when we hit a new major section header or meaningful content
            # Also stop if we see "Search" at the end of config section (common pattern)
            if ($line -match '^(Additional Details|Knowledge Base|Resources|Team|Ticket Where|Board Icon|Ticket Type|Notes|Discussion|Resolution|Request ID|Impact|Request Status|Source IP|Destination IP|Contact:|Resources:|Cc:|Tasks|Attachments|Category|Subcategory|Allow all clients|Do not show|Drag a pod here|---)' -or
                ($line -match '^[A-Z][a-z]+\s*:' -and -not ($line -match 'Config|Configuration')) -or
                ($line.Trim() -eq '---' -and $prevLine.Trim().Length -gt 0) -or
                ($line.Trim() -eq 'Search' -and $prevLine.Trim().Length -eq 0)) {  # "Search" at end of config section
                $skipConfigSection = $false
                $configListStarted = $false
                $inMultiLineConfigEntry = $false
                $configEntryLineCount = 0
                $blankLineCount = 0
                # Don't add the section header line itself if it's just a label
                if ($line -match '^\s*[A-Z][a-z]+\s*:\s*$' -or $line.Trim() -eq 'Search') {
                    continue
                }
                # Add meaningful section headers
                $filteredLines += $line
                continue
            }
            
            # Skip lines that look like configuration entries (single-line patterns)
            if ($line -match '^\s*[A-Z0-9\-_]+\s+(Managed Workstation|Managed Server|APPLICATION|BACKUP|Managed Network Switch|FIREWALL|HYPERVISOR|Managed Network Firewall)' -or
                $line -match '^\s*[A-Z0-9\-_]+\s+[A-Z0-9]+\s+[A-Z0-9\-]+\s+\d{1,2}/\d{1,2}/\d{2,4}' -or
                $line -match '^\s*[A-Z0-9\-_]+\s+(Managed Workstation|Managed Server|FIREWALL)\s+[A-Z0-9]+\s+[A-Z0-9\-]+\s+[A-Z][a-z]+\s+[A-Z][a-z]+\s+\d{1,2}/\d{1,2}/\d{2,4}' -or
                $line -match '^\s*[A-Z0-9\-_]+\s+(Managed Workstation|Managed Server|FIREWALL)\s+[A-Z0-9]+\s+Active\s+[0-9A-F]{2}-[0-9A-F]{2}-' -or
                $line -match '^\s*[A-Z0-9\-_]+\s+(Managed Workstation|Managed Server|FIREWALL)\s+[A-Z0-9]+\s+Active\s+\d+$' -or
                $line -match '^\s*[A-Z0-9\-_]+\s+(Managed Workstation|Managed Server|FIREWALL)\s+[A-Z0-9]+\s+[A-Z]\\[A-Z0-9]' -or
                $line -match '^\s*[A-Z0-9\-_]+\s+(Managed Workstation|Managed Server|FIREWALL)\s+[A-Z0-9]+\s+\d{1,3}\.\d{1,3}\.\d{1,3}\.\d{1,3}' -or
                $line -match '^\s*[A-Z0-9\-_]+\s+(Managed Workstation|Managed Server|FIREWALL)\s+[A-Z0-9]+\s+Microsoft Windows' -or
                $line -match '^\s*[A-Z0-9\-_]+\s+(Managed Workstation|Managed Server|FIREWALL)\s+[A-Z0-9]+\s+macOS' -or
                $line -match '^\s*[A-Z0-9\-_]+\s+(Managed Workstation|Managed Server|FIREWALL)\s+[A-Z0-9]+\s+[A-Z0-9\-]+\s+[A-Z][a-z]+\s+[A-Z][a-z]+\s+\d{1,2}/\d{1,2}/\d{2,4}\s+Active' -or
                $line -match '^\s*[A-Z0-9\-_]+\s+(Managed Workstation|Managed Server|FIREWALL)\s+[A-Z0-9]+\s+\d{1,3}\.\d{1,3}\.\d{1,3}\.\d{1,3}\s+Microsoft Windows' -or
                ($line -match '^\s*[A-Z0-9\-_]+\s+' -and ($line -split '\s+').Count -ge 4 -and $line -match '(Managed|Active|Microsoft Windows|macOS|FIREWALL|HYPERVISOR)')) {
                $blankLineCount = 0
                continue
            }
            
            # Skip device type lines (Managed Server, Managed Workstation, etc.) when in multi-line entry
            if ($inMultiLineConfigEntry -and $line.Trim() -match '^(Managed Server|Managed Workstation|Managed Network Switch|Managed Network Firewall|FIREWALL|HYPERVISOR|APPLICATION|BACKUP|Domain Controller|Windows Server)$') {
                continue
            }
            
            # Skip lines that look like config entry data (UUIDs, serial numbers, model numbers, dates, status, MAC addresses, IPs, OS versions)
            # Also skip device IDs when in config section (they might appear standalone)
            if ($inMultiLineConfigEntry -and (
                $line.Trim() -match '^(IP-[A-Z0-9]+|[A-Z0-9\-_]+(?:-PC|_WORK|DT\d{4}-\d{2})?)$' -or  # Device IDs
                $line.Trim() -match '^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$' -or  # UUID
                $line.Trim() -match '^(t3\.|c7i-|ec2[a-z0-9-]+)$' -or  # AWS instance types
                $line.Trim() -match '^\d{1,2}/\d{1,2}/\d{2,4}$' -or  # Dates
                $line.Trim() -match '^(Active|Inactive)$' -or  # Status
                $line.Trim() -match '^[0-9A-F]{2}-[0-9A-F]{2}-[0-9A-F]{2}-[0-9A-F]{2}-[0-9A-F]{2}-[0-9A-F]{2}$' -or  # MAC addresses
                $line.Trim() -match '^\d{1,3}\.\d{1,3}\.\d{1,3}\.\d{1,3}$' -or  # IP addresses
                $line.Trim() -match '^Microsoft Windows.*x64$' -or  # OS versions
                $line.Trim() -match '^[A-Z]\\[A-Z0-9]+$' -or  # Domain\username
                $line.Trim() -match '^\d{5,}$' -or  # Numeric IDs
                $line.Trim() -match '^(Parent|Child)$' -or  # Relationship indicators
                $line.Trim() -match '^[A-Z]{2}$' -or  # State codes
                $line.Trim() -match '^\d{5}$' -or  # ZIP codes
                $line.Trim() -match '^[A-Z][a-z]+\s+[A-Z][a-z]+\s+[A-Z][a-z]+$' -or  # Full names (3 words)
                $line.Trim() -match '^[A-Z][a-z]+\s+[A-Z][a-z]+$' -or  # Two-word names
                $line.Trim() -match '^\d{3}\s+W\s+[A-Z]' -or  # Addresses like "700 W Virginia"
                $line.Trim() -match '^Suite\s+\d+$' -or  # Suite numbers
                $line.Trim() -match '^[A-Z][a-z]+\s+&\s+[A-Z]' -or  # Company names like "Miller & Miller"
                $line.Trim() -match '^[A-Z][a-z]+\s+[A-Z][a-z]+\s+St' -or  # Street names
                $line.Trim() -match '^[A-Z][a-z]+$' -and $line.Trim() -match '^(Milwaukee|Wisconsin|United States)$')) {  # City/State names
                continue
            }
            
            # Also skip device IDs when in config section (even if not in multi-line entry mode)
            if ($skipConfigSection -and $line.Trim() -match '^(IP-[A-Z0-9]+|[A-Z0-9\-_]+(?:-PC|_WORK|DT\d{4}-\d{2})?)$') {
                # Check if next line is a device type - if so, enter multi-line mode
                if (-not [string]::IsNullOrWhiteSpace($nextLine) -and
                    $nextLine.Trim() -match '^(Managed Server|Managed Workstation|Managed Network Switch|Managed Network Firewall|FIREWALL|HYPERVISOR|APPLICATION|BACKUP|Domain Controller|Windows Server)$') {
                    $inMultiLineConfigEntry = $true
                    $configEntryLineCount = 0
                }
                continue
            }
            
            # Skip table header rows
            if ($line -match 'Configuration Name\s+Configuration Type\s+Serial Number' -or
                $line -match 'Configuration Name\s+Configuration Type\s+Serial Number\s+Model Number' -or
                $line -match '^\s*RMITs are Remote' -or
                $line -match '^\s*Drag a pod here' -or
                $line -match '^\s*Show All Active') {
                $blankLineCount = 0
                continue
            }
            
            # Track blank lines
            if ($line.Trim().Length -eq 0) {
                $blankLineCount++
                if ($blankLineCount -ge 3) {
                    # Multiple blank lines might indicate end of config section
                    # But continue skipping to be safe
                    continue
                }
            } else {
                $blankLineCount = 0
            }
            
            # If we hit meaningful content that doesn't look like config, stop skipping
            if ($line.Trim().Length -gt 20 -and 
                -not ($line -match '^\s*[A-Z0-9\-_]+\s*$') -and  # Not just a device ID
                -not ($line -match '^\s*[A-Z0-9\-_]+\s+(Managed|FIREWALL|HYPERVISOR)') -and  # Not device type
                -not ($line.Trim() -match '^(Managed Server|Managed Workstation|FIREWALL|HYPERVISOR)$') -and  # Not standalone device type
                -not ($line.Trim() -match '^[0-9a-f]{8}-') -and  # Not UUID
                -not ($line.Trim() -match '^\d{1,3}\.\d{1,3}\.\d{1,3}\.\d{1,3}$') -and  # Not IP
                -not ($line.Trim() -match '^\d{1,2}/\d{1,2}/\d{2,4}$')) {  # Not date
                # This looks like real content, stop skipping
                $skipConfigSection = $false
                $configListStarted = $false
                $inMultiLineConfigEntry = $false
                $configEntryLineCount = 0
                $blankLineCount = 0
                $filteredLines += $line
            } else {
                # Still looks like config content, skip it
                continue
            }
        } else {
            # Not in config section, add the line
            $blankLineCount = 0
            $filteredLines += $line
        }
    }
    
    # Remove excessive blank lines (3+ consecutive blank lines become 2)
    $result = ($filteredLines -join "`n") -replace "(`r?`n){3,}", "`n`n"
    
    return (Invoke-TicketContentExportPipeline -TicketContent ($result.Trim()))
}

function Extract-EmailsFromTicket {
    <#
    .SYNOPSIS
        Extracts email addresses from ticket content and optionally filters by tenant domains.

    .DESCRIPTION
        Parses ticket content to find all email addresses using regex pattern matching.
        If tenant domains are provided, filters to only include emails from those domains.
        This is used to auto-populate user search fields in the bulk exporter auth console.

    .PARAMETER TicketContent
        The raw ticket content text to extract emails from.

    .PARAMETER TenantDomains
        Optional array of domain names to filter by. Only emails from these domains will be returned.
        Supports both exact matches and subdomain matches.

    .EXAMPLE
        Extract-EmailsFromTicket -TicketContent $ticketText -TenantDomains @('contoso.com', 'contoso.onmicrosoft.com')

    .OUTPUTS
        Array of unique email addresses (lowercased and trimmed)
    #>
    param(
        [Parameter(Mandatory=$true)]
        [string]$TicketContent,

        [Parameter(Mandatory=$false)]
        [string[]]$TenantDomains
    )

    if ([string]::IsNullOrWhiteSpace($TicketContent)) {
        return @()
    }

    # Extract all email addresses using regex
    # Pattern matches: word chars + @ + domain with TLD (allows hyphens in domain)
    $emailPattern = '\b[a-zA-Z0-9._%+-]+@[a-zA-Z0-9][a-zA-Z0-9.-]*\.[a-zA-Z]{2,}\b'
    $allEmails = [regex]::Matches($TicketContent, $emailPattern) |
                 ForEach-Object { $_.Value.ToLower().Trim() } |
                 Select-Object -Unique

    # If no tenant domains specified, return all emails
    if (-not $TenantDomains -or $TenantDomains.Count -eq 0) {
        return @($allEmails)
    }

    # Build expanded domain set: tenant domains + common variants (e.g. x.onmicrosoft.com <-> x.com)
    $domainSet = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($d in $TenantDomains) {
        $dl = $d.ToLower().Trim()
        if ([string]::IsNullOrWhiteSpace($dl)) { continue }
        [void]$domainSet.Add($dl)
        # Add variant: exampletenant.onmicrosoft.com -> exampletenant.com
        if ($dl -match '^(.+)\.onmicrosoft\.com$') {
            [void]$domainSet.Add("$($matches[1]).com")
        }
        # Add variant: exampletenant.com -> exampletenant.onmicrosoft.com
        if ($dl -match '^(.+)\.(com|net|org|edu|gov)$' -and -not $dl.EndsWith('.onmicrosoft.com')) {
            [void]$domainSet.Add("$($matches[1]).onmicrosoft.com")
        }
    }

    # Filter to ONLY include emails from tenant domains (or their variants)
    $tenantEmails = @()
    foreach ($email in $allEmails) {
        if ($email -match '@(.+)$') {
            $emailDomain = $matches[1].ToLower()
            $matched = $false
            foreach ($tenantDomain in $domainSet) {
                if ($emailDomain -eq $tenantDomain -or $emailDomain.EndsWith(".$tenantDomain")) {
                    $matched = $true
                    break
                }
            }
            if ($matched) { $tenantEmails += $email }
        }
    }

    return $tenantEmails
}

function Select-UsersInTicketContent {
    <#
    .SYNOPSIS
        Returns only those users (emails/UPNs) whose address appears in the ticket content.

    .DESCRIPTION
        Used by the bulk exporter to only include the client contact's (or any user's) email
        when that email is actually present in the ticket text. Filters the given user list
        to users whose email/UPN appears in TicketContent (case-insensitive).

    .PARAMETER Users
        Array of user identifiers (email addresses or UPNs). Can be strings or objects with .UserPrincipalName.

    .PARAMETER TicketContent
        The ticket content text to search for each user's email.

    .OUTPUTS
        Array of the same type as input (strings or objects) containing only users that appear in the ticket.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [array]$Users,
        [Parameter(Mandatory = $true)]
        [string]$TicketContent
    )
    if (-not $Users -or $Users.Count -eq 0) {
        return @()
    }
    if ([string]::IsNullOrWhiteSpace($TicketContent)) {
        return @()
    }
    $contentLower = $TicketContent.ToLowerInvariant()
    $result = @()
    foreach ($u in $Users) {
        $email = if ($u -is [string]) { $u } else { $u.UserPrincipalName }
        if ([string]::IsNullOrWhiteSpace($email)) { continue }
        if ($contentLower.IndexOf($email.ToLowerInvariant(), [StringComparison]::OrdinalIgnoreCase) -ge 0) {
            $result += $u
        }
    }
    return $result
}

function Get-DefaultUalRecordTypes {
    <#
    .SYNOPSIS
        Standard UAL RecordTypes for investigations. ExchangeItemAggregated is opt-in separately.
    #>
    param([switch]$IncludeAggregated)
    $types = @(
        'ExchangeItem', 'ExchangeItemGroup',
        'SharePointFileOperation', 'SharePoint', 'SharePointSharingOperation',
        'OneDrive', 'MicrosoftTeams', 'AzureActiveDirectory',
        'ThreatIntelligence', 'SecurityComplianceAlerts', 'ExchangeAdmin'
    )
    if ($IncludeAggregated) {
        $types = @('ExchangeItem', 'ExchangeItemGroup', 'ExchangeItemAggregated') + @($types | Select-Object -Skip 2)
    }
    return [string[]]$types
}

function Get-UalRecordTypesForExportPreset {
    <#
    .SYNOPSIS
        Preset-scoped Unified Audit Log RecordTypes (keeps all-users pulls tractable).
    #>
    param(
        [Parameter(Mandatory = $false)]
        [string]$PresetName = ''
    )
    $n = [string]$PresetName
    if ([string]::IsNullOrWhiteSpace($n) -or $n.StartsWith('Custom', [StringComparison]::OrdinalIgnoreCase)) {
        return [string[]](Get-DefaultUalRecordTypes)
    }
    if ($n -match '(?i)Full Investigation') {
        return [string[]](Get-DefaultUalRecordTypes)
    }
    if ($n -match '(?i)Data Exfiltration') {
        return [string[]]@('SharePointFileOperation', 'SharePoint', 'SharePointSharingOperation', 'OneDrive', 'ExchangeItem', 'ExchangeItemGroup')
    }
    if ($n -match '(?i)OAuth|Malicious App') {
        return [string[]]@('AzureActiveDirectory', 'SharePointFileOperation', 'SharePoint', 'SharePointSharingOperation', 'OneDrive', 'ExchangeAdmin')
    }
    if ($n -match '(?i)Privilege Escalation|Admin Abuse') {
        return [string[]]@('AzureActiveDirectory', 'ExchangeAdmin', 'ExchangeItem')
    }
    if ($n -match '(?i)Impossible Travel|Risky Sign') {
        return [string[]]@('ExchangeAdmin', 'AzureActiveDirectory')
    }
    if ($n -match '(?i)MFA Bypass|Registration Fraud') {
        return [string[]]@('AzureActiveDirectory', 'ExchangeAdmin', 'ExchangeItem')
    }
    if ($n -match '(?i)Mailbox Rule|Inbox Manipulation') {
        return [string[]]@('ExchangeItem', 'ExchangeItemGroup', 'ExchangeAdmin')
    }
    if ($n -match '(?i)Endpoint|EDR|Huntress') {
        return [string[]]@('AzureActiveDirectory', 'ExchangeAdmin', 'ExchangeItem')
    }
    if ($n -match '(?i)Phishing|Credential') {
        return [string[]]@('ExchangeItem', 'ExchangeItemGroup', 'ExchangeAdmin', 'AzureActiveDirectory')
    }
    if ($n -match '(?i)BEC|Business Email') {
        return [string[]]@('ExchangeItem', 'ExchangeItemGroup', 'ExchangeAdmin')
    }
    return [string[]](Get-DefaultUalRecordTypes)
}

function Get-BecExportPresetSelections {
    <#
    .SYNOPSIS
        Default BEC investigation export set (mailbox takeover + persistence + identity).
    #>
    return @{
        IncludeMessageTrace                   = $true
        IncludeUnifiedAuditLogs               = $true
        IncludeExchangeItemAggregated         = $false
        UnifiedAuditLogRecordTypes            = [string[]](Get-UalRecordTypesForExportPreset -PresetName 'BEC / Business Email Compromise')
        ExportPresetName                      = 'BEC / Business Email Compromise'
        IncludeInboxRules                     = $true
        IncludeTransportRules                 = $true
        IncludeMailFlowConnectors             = $false
        IncludeMailboxForwarding              = $true
        IncludeAuditLogs                      = $true
        IncludeSignInLogs                     = $true
        IncludeMfaCoverage                    = $true
        IncludeConditionalAccessPolicies      = $true
        IncludeAppRegistrations               = $true
        IncludeSecurityAlerts                 = $true
        IncludeSecurityIncidents              = $true
        IncludeIntuneDevices                  = $true
        IncludeSharePointActivity             = $false
        IncludeOneDriveActivity               = $false
        IncludeTeamsActivity                  = $false
        IncludeSharePointSharing              = $false
        IncludeAnonymousSharePointSharing     = $false
        IncludeSharePointFileSharingLinks     = $false
        IncludeDLPViolations                  = $false
        IncludeSharePointOneDriveFileActions  = $false
        IncludeHuntressSignals                = $false
        IncludeHuntressIncidents              = $false
        IncludeHuntressAgents                 = $false
        IncludeS1Threats                      = $false
        IncludeS1Agents                       = $false
        IncludeS1Activities                   = $false
        IncludeLiongardContext                = $false
        MessageTraceStatuses                  = [string[]]@()
        MessageTraceDaysBack                  = 7
    }
}

function Get-MessageTraceFilterExportPreset {
    <#
    .SYNOPSIS
        Message-trace-only investigation preset with a delivery-status filter.
    #>
    param(
        [Parameter(Mandatory = $true)][string]$Name,
        [Parameter(Mandatory = $true)][string[]]$Statuses,
        [int]$DaysBack = 10
    )
    return @{
        IncludeMessageTrace                   = $true
        MessageTraceDaysBack                  = $DaysBack
        MessageTraceStatuses                  = [string[]]$Statuses
        IncludeUnifiedAuditLogs               = $false
        IncludeExchangeItemAggregated         = $false
        UnifiedAuditLogRecordTypes            = [string[]]@()
        ExportPresetName                      = $Name
        IncludeInboxRules                     = $false
        IncludeTransportRules                 = $false
        IncludeMailFlowConnectors             = $false
        IncludeMailboxForwarding              = $false
        IncludeAuditLogs                      = $false
        IncludeSignInLogs                     = $false
        IncludeMfaCoverage                    = $false
        IncludeConditionalAccessPolicies      = $false
        IncludeAppRegistrations               = $false
        IncludeSecurityAlerts                 = $false
        IncludeSecurityIncidents              = $false
        IncludeIntuneDevices                  = $false
        IncludeSharePointActivity             = $false
        IncludeOneDriveActivity               = $false
        IncludeTeamsActivity                  = $false
        IncludeSharePointSharing              = $false
        IncludeAnonymousSharePointSharing     = $false
        IncludeSharePointFileSharingLinks     = $false
        IncludeDLPViolations                  = $false
        IncludeSharePointOneDriveFileActions  = $false
    }
}

function Get-ExportPresets {
    <#
    .SYNOPSIS
        Returns ordered investigation-scenario export presets.
    .DESCRIPTION
        First real preset is BEC (default). Values are Include* hashtables; $null means Custom (no change).
    .OUTPUTS
        OrderedDictionary: PresetName -> Hashtable of IncludeXyz = $true/$false (or $null for Custom)
    #>
    $bec = Get-BecExportPresetSelections
    $presets = [ordered]@{
        'BEC / Business Email Compromise' = $bec
        'Impossible Travel / Risky Sign-In' = @{
            IncludeMessageTrace                   = $true
            IncludeUnifiedAuditLogs               = $true
            IncludeInboxRules                     = $true
            IncludeTransportRules                 = $false
            IncludeMailFlowConnectors             = $false
            IncludeMailboxForwarding              = $true
            IncludeAuditLogs                      = $true
            IncludeSignInLogs                     = $true
            IncludeMfaCoverage                    = $true
            IncludeConditionalAccessPolicies      = $true
            IncludeAppRegistrations               = $false
            IncludeSecurityAlerts                 = $true
            IncludeSecurityIncidents              = $true
            IncludeIntuneDevices                  = $true
            IncludeSharePointActivity             = $false
            IncludeOneDriveActivity               = $false
            IncludeTeamsActivity                  = $false
            IncludeSharePointSharing              = $false
            IncludeAnonymousSharePointSharing     = $false
            IncludeSharePointFileSharingLinks     = $false
            IncludeDLPViolations                  = $false
            IncludeSharePointOneDriveFileActions  = $false
        }
        'MFA Bypass / Registration Fraud' = @{
            IncludeMessageTrace                   = $false
            IncludeUnifiedAuditLogs               = $true
            IncludeInboxRules                     = $true
            IncludeTransportRules                 = $false
            IncludeMailFlowConnectors             = $false
            IncludeMailboxForwarding              = $true
            IncludeAuditLogs                      = $true
            IncludeSignInLogs                     = $true
            IncludeMfaCoverage                    = $true
            IncludeConditionalAccessPolicies      = $true
            IncludeAppRegistrations               = $true
            IncludeSecurityAlerts                 = $true
            IncludeSecurityIncidents              = $true
            IncludeIntuneDevices                  = $true
            IncludeSharePointActivity             = $false
            IncludeOneDriveActivity               = $false
            IncludeTeamsActivity                  = $false
            IncludeSharePointSharing              = $false
            IncludeAnonymousSharePointSharing     = $false
            IncludeSharePointFileSharingLinks     = $false
            IncludeDLPViolations                  = $false
            IncludeSharePointOneDriveFileActions  = $false
        }
        'Phishing / Credential Compromise' = @{
            IncludeMessageTrace                   = $true
            IncludeUnifiedAuditLogs               = $true
            IncludeInboxRules                     = $true
            IncludeTransportRules                 = $true
            IncludeMailFlowConnectors             = $false
            IncludeMailboxForwarding              = $true
            IncludeAuditLogs                      = $true
            IncludeSignInLogs                     = $true
            IncludeMfaCoverage                    = $true
            IncludeConditionalAccessPolicies      = $true
            IncludeAppRegistrations               = $true
            IncludeSecurityAlerts                 = $true
            IncludeSecurityIncidents              = $true
            IncludeIntuneDevices                  = $true
            IncludeSharePointActivity             = $false
            IncludeOneDriveActivity               = $false
            IncludeTeamsActivity                  = $false
            IncludeSharePointSharing              = $false
            IncludeAnonymousSharePointSharing     = $false
            IncludeSharePointFileSharingLinks     = $false
            IncludeDLPViolations                  = $false
            IncludeSharePointOneDriveFileActions  = $false
            IncludeHuntressSignals                = $true
            IncludeHuntressIncidents              = $true
            IncludeHuntressAgents                 = $true
            IncludeS1Threats                      = $true
            IncludeS1Agents                       = $true
            IncludeS1Activities                   = $true
            IncludeLiongardContext                = $false
        }
        'Mailbox Rule Abuse / Inbox Manipulation' = @{
            IncludeMessageTrace                   = $true
            IncludeUnifiedAuditLogs               = $true
            IncludeInboxRules                     = $true
            IncludeTransportRules                 = $true
            IncludeMailFlowConnectors             = $false
            IncludeMailboxForwarding              = $true
            IncludeAuditLogs                      = $true
            IncludeSignInLogs                     = $true
            IncludeMfaCoverage                    = $false
            IncludeConditionalAccessPolicies      = $false
            IncludeAppRegistrations               = $false
            IncludeSecurityAlerts                 = $true
            IncludeSecurityIncidents              = $true
            IncludeIntuneDevices                  = $false
            IncludeSharePointActivity             = $false
            IncludeOneDriveActivity               = $false
            IncludeTeamsActivity                  = $false
            IncludeSharePointSharing              = $false
            IncludeAnonymousSharePointSharing     = $false
            IncludeSharePointFileSharingLinks     = $false
            IncludeDLPViolations                  = $false
            IncludeSharePointOneDriveFileActions  = $false
        }
        'OAuth / Malicious App Consent' = @{
            IncludeMessageTrace                   = $false
            IncludeUnifiedAuditLogs               = $true
            IncludeInboxRules                     = $false
            IncludeTransportRules                 = $false
            IncludeMailFlowConnectors             = $false
            IncludeMailboxForwarding              = $false
            IncludeAuditLogs                      = $true
            IncludeSignInLogs                     = $true
            IncludeMfaCoverage                    = $true
            IncludeConditionalAccessPolicies      = $true
            IncludeAppRegistrations               = $true
            IncludeSecurityAlerts                 = $true
            IncludeSecurityIncidents              = $true
            IncludeIntuneDevices                  = $false
            IncludeSharePointActivity             = $true
            IncludeOneDriveActivity               = $true
            IncludeTeamsActivity                  = $false
            IncludeSharePointSharing              = $true
            IncludeAnonymousSharePointSharing     = $false
            IncludeSharePointFileSharingLinks     = $true
            IncludeDLPViolations                  = $false
            IncludeSharePointOneDriveFileActions  = $true
        }
        'Privilege Escalation / Admin Abuse' = @{
            IncludeMessageTrace                   = $false
            IncludeUnifiedAuditLogs               = $true
            IncludeInboxRules                     = $false
            IncludeTransportRules                 = $false
            IncludeMailFlowConnectors             = $false
            IncludeMailboxForwarding              = $false
            IncludeAuditLogs                      = $true
            IncludeSignInLogs                     = $true
            IncludeMfaCoverage                    = $true
            IncludeConditionalAccessPolicies      = $true
            IncludeAppRegistrations               = $true
            IncludeSecurityAlerts                 = $true
            IncludeSecurityIncidents              = $true
            IncludeIntuneDevices                  = $true
            IncludeSharePointActivity             = $false
            IncludeOneDriveActivity               = $false
            IncludeTeamsActivity                  = $false
            IncludeSharePointSharing              = $false
            IncludeAnonymousSharePointSharing     = $false
            IncludeSharePointFileSharingLinks     = $false
            IncludeDLPViolations                  = $false
            IncludeSharePointOneDriveFileActions  = $false
        }
        'Data Exfiltration (SharePoint/OneDrive)' = @{
            IncludeMessageTrace                   = $false
            IncludeUnifiedAuditLogs               = $true
            IncludeInboxRules                     = $false
            IncludeTransportRules                 = $false
            IncludeMailFlowConnectors             = $false
            IncludeMailboxForwarding              = $false
            IncludeAuditLogs                      = $true
            IncludeSignInLogs                     = $true
            IncludeMfaCoverage                    = $false
            IncludeConditionalAccessPolicies      = $false
            IncludeAppRegistrations               = $true
            IncludeSecurityAlerts                 = $true
            IncludeSecurityIncidents              = $true
            IncludeIntuneDevices                  = $false
            IncludeSharePointActivity             = $true
            IncludeOneDriveActivity               = $true
            IncludeTeamsActivity                  = $true
            IncludeSharePointSharing              = $true
            IncludeAnonymousSharePointSharing     = $true
            IncludeSharePointFileSharingLinks     = $true
            IncludeDLPViolations                  = $true
            IncludeSharePointOneDriveFileActions  = $true
        }
        'Endpoint / EDR Threat (Huntress + S1)' = @{
            IncludeMessageTrace                   = $false
            IncludeUnifiedAuditLogs               = $true
            IncludeInboxRules                     = $false
            IncludeTransportRules                 = $false
            IncludeMailFlowConnectors             = $false
            IncludeMailboxForwarding              = $false
            IncludeAuditLogs                      = $true
            IncludeSignInLogs                     = $true
            IncludeMfaCoverage                    = $false
            IncludeConditionalAccessPolicies      = $false
            IncludeAppRegistrations               = $false
            IncludeSecurityAlerts                 = $true
            IncludeSecurityIncidents              = $true
            IncludeIntuneDevices                  = $true
            IncludeSharePointActivity             = $false
            IncludeOneDriveActivity               = $false
            IncludeTeamsActivity                  = $false
            IncludeSharePointSharing              = $false
            IncludeAnonymousSharePointSharing     = $false
            IncludeSharePointFileSharingLinks     = $false
            IncludeDLPViolations                  = $false
            IncludeSharePointOneDriveFileActions  = $false
            IncludeHuntressSignals                = $true
            IncludeHuntressIncidents              = $true
            IncludeHuntressAgents                 = $true
            IncludeHuntressEscalations            = $true
            IncludeS1Threats                      = $true
            IncludeS1Agents                       = $true
            IncludeS1Activities                   = $true
            IncludeLiongardContext                = $true
        }
        'Full Investigation (all M365 exports)' = @{
            IncludeMessageTrace                   = $true
            IncludeUnifiedAuditLogs               = $true
            IncludeInboxRules                     = $true
            IncludeTransportRules                 = $true
            IncludeMailFlowConnectors             = $true
            IncludeMailboxForwarding              = $true
            IncludeAuditLogs                      = $true
            IncludeSignInLogs                     = $true
            IncludeMfaCoverage                    = $true
            IncludeConditionalAccessPolicies      = $true
            IncludeAppRegistrations               = $true
            IncludeSecurityAlerts                 = $true
            IncludeSecurityIncidents              = $true
            IncludeIntuneDevices                  = $true
            IncludeSharePointActivity             = $true
            IncludeOneDriveActivity               = $true
            IncludeTeamsActivity                  = $true
            IncludeSharePointSharing              = $true
            IncludeAnonymousSharePointSharing     = $true
            IncludeSharePointFileSharingLinks     = $true
            IncludeDLPViolations                  = $true
            IncludeSharePointOneDriveFileActions  = $true
        }
        'Quarantined mail (10 days)' = (Get-MessageTraceFilterExportPreset -Name 'Quarantined mail (10 days)' -Statuses @('Quarantined') -DaysBack 10)
        'Failed mail' = (Get-MessageTraceFilterExportPreset -Name 'Failed mail' -Statuses @('Failed') -DaysBack 10)
        'Filtered as spam (10 days)' = (Get-MessageTraceFilterExportPreset -Name 'Filtered as spam (10 days)' -Statuses @('FilteredAsSpam') -DaysBack 10)
        'Mail delivery issues (failed/quarantined/spam)' = (Get-MessageTraceFilterExportPreset -Name 'Mail delivery issues (failed/quarantined/spam)' -Statuses @('Failed', 'Quarantined', 'FilteredAsSpam') -DaysBack 10)
        'Custom (manual selection)' = $null
    }
    foreach ($k in @($presets.Keys)) {
        $p = $presets[$k]
        if ($null -ne $p -and $p -is [hashtable]) {
            if (-not $p.ContainsKey('IncludeExchangeItemAggregated')) {
                $p['IncludeExchangeItemAggregated'] = $false
            }
            if (-not $p.ContainsKey('UnifiedAuditLogRecordTypes')) {
                $p['UnifiedAuditLogRecordTypes'] = [string[]](Get-UalRecordTypesForExportPreset -PresetName $k)
            }
            if (-not $p.ContainsKey('ExportPresetName')) {
                $p['ExportPresetName'] = [string]$k
            }
            if (-not $p.ContainsKey('MessageTraceStatuses')) {
                $p['MessageTraceStatuses'] = [string[]]@()
            }
        }
    }
    return $presets
}

function Get-RequiredAuthFromReportSelections {
    <#
    .SYNOPSIS
        Returns which auth types are required for the given report selections.
    .OUTPUTS
        @{ NeedsGraph = $bool; NeedsExchange = $bool }
    #>
    param(
        [Parameter(Mandatory = $false)]
        [hashtable]$ReportSelections = @{}
    )
    $needsGraph = $false
    $needsExchange = $false
    $graphReports = @(
        'IncludeAuditLogs', 'IncludeMfaCoverage', 'IncludeConditionalAccessPolicies',
        'IncludeAppRegistrations', 'IncludeSecurityAlerts', 'IncludeSecurityIncidents', 'IncludeIntuneDevices',
        'IncludeSharePointActivity', 'IncludeOneDriveActivity', 'IncludeTeamsActivity', 'IncludeSharePointSharing',
        'IncludeSharePointFileSharingLinks'
    )
    $exchangeOnlyReports = @(
        'IncludeMessageTrace', 'IncludeUnifiedAuditLogs', 'IncludeTransportRules',
        'IncludeMailFlowConnectors', 'IncludeMailboxForwarding',
        'IncludeSharePointOneDriveFileActions',
        'IncludeAnonymousSharePointSharing',
        'IncludeDLPViolations',
        # Preferred source is Exchange UAL; Graph is optional failback when already connected.
        'IncludeSignInLogs'
    )
    foreach ($key in $graphReports) {
        if ($ReportSelections[$key] -eq $true) { $needsGraph = $true; break }
    }
    foreach ($key in $exchangeOnlyReports) {
        if ($ReportSelections[$key] -eq $true) { $needsExchange = $true; break }
    }
    # Inbox rules: can use Graph API (app reg) or Exchange. When only inbox rules selected, use Graph to avoid Exchange auth.
    if ($ReportSelections['IncludeInboxRules'] -eq $true) {
        if ($needsExchange) { $needsExchange = $true }
        else { $needsGraph = $true }
    }
    return @{ NeedsGraph = $needsGraph; NeedsExchange = $needsExchange }
}

<#
.SYNOPSIS
    Extracts company name from ticket content using memberberry integration
.DESCRIPTION
    Uses memberberry's extract-company.ps1 script to extract company name from ticket text.
    Falls back to empty string if memberberry is not available.
.PARAMETER TicketContent
    The ticket text to search
.EXAMPLE
    $company = Get-CompanyFromTicket -TicketContent $ticketContent
#>
function Get-CompanyFromTicket {
    param(
        [Parameter(Mandatory=$true)]
        [string]$TicketContent
    )
    
    if ([string]::IsNullOrWhiteSpace($TicketContent)) {
        return ""
    }
    
    # Try to use MemberberryIntegration module if available
    if (Get-Command Invoke-MemberberryExtractCompany -ErrorAction SilentlyContinue) {
        try {
            $company = Invoke-MemberberryExtractCompany -TicketContent $TicketContent
            if ($company -and $company.Trim() -ne "") {
                return $company.Trim()
            }
        } catch {
            Write-Warning "Error using memberberry extract-company: $($_.Exception.Message)"
        }
    }
    
    return ""
}

<#
.SYNOPSIS
    Detects alert types from ticket content using memberberry integration
.DESCRIPTION
    Uses memberberry's detect-alert-type.ps1 script to identify security alert types.
    Returns comma-separated list of alert types or empty string.
.PARAMETER TicketContent
    The ticket content to analyze
.EXAMPLE
    $alertTypes = Get-AlertTypeFromTicket -TicketContent $ticketContent
    # Returns: "suspicious_login,inbox_forwarding" or ""
#>
function Get-SecurityStackFromTicket {
    <#
    .SYNOPSIS
        Infer which security vendor stack applies from Manage ticket summary and alert body.
    .DESCRIPTION
        CW Manage tickets encode the SOC/EDR stack in the summary and alert title (e.g. Barracuda XDR
        SentinelOne threat vs Huntress foothold vs Impossible Travel). Ticket signals take precedence
        over Liongard entitlements when recommending integration pulls.
    #>
    param(
        [string]$TicketContent = '',
        [string]$Summary = ''
    )

    $text = if (-not [string]::IsNullOrWhiteSpace($Summary)) {
        "$Summary`n$TicketContent"
    } else {
        $TicketContent
    }

    if ([string]::IsNullOrWhiteSpace($text)) {
        return @{
            alertTitle       = ''
            primaryVendor    = 'unknown'
            edrVendor        = 'none'
            identitySource   = 'none'
            useHuntress      = $false
            useS1ConnectWise = $false
            useS1Barracuda   = $false
            useMicrosoftGraph = $true
            isEndpointAlert  = $false
            isIdentityAlert  = $false
            labels           = @()
        }
    }

    $alertTitle = ''
    if (-not [string]::IsNullOrWhiteSpace($Summary)) {
        $alertTitle = $Summary.Trim()
    } elseif ($TicketContent -match '(?m)^Summary:\s*(.+)$') {
        $alertTitle = $Matches[1].Trim()
    }

    $head = $text
    if ($head.Length -gt 4000) { $head = $head.Substring(0, 4000) }

    $isBarracuda = $head -match 'Barracuda XDR|Barracuda\s+XDR'
    $isCwMdr = $head -match 'ConnectWise MDR|ConnectWise\s+MDR'
    $isHuntress = $head -match 'Huntress|Huntress\s+Signal|Foothold detected|Process Insights|Managed ITDR|Huntress\s+Incident'
    $isS1Alert = $head -match 'SentinelOne New threat|SentinelOne threat|SentinelOne\s+New\s+threat'
    $isIdentity = $head -match 'Impossible Travel|Risky sign[\-\s]?in|MFA Disabled|Two Factor authentication|Inbox rule|Global Administrator|managed identity|email security|BEC|Credential Compromise|Successful login from foreign|Brute force authentication'
    $isEndpoint = $head -match 'SentinelOne|threat mitigated|threat not mitigated|malware|virus|foothold|antivirus|endpoint detection|EDR|Process Insights|Advanced IP Scanner'

    $primaryVendor = 'unknown'
    if ($isBarracuda) { $primaryVendor = 'barracuda_xdr' }
    elseif ($isCwMdr) { $primaryVendor = 'connectwise_mdr' }
    elseif ($isHuntress) { $primaryVendor = 'huntress' }
    elseif ($isIdentity -and -not $isEndpoint) { $primaryVendor = 'microsoft' }

    $edrVendor = 'none'
    if ($isBarracuda -and ($isS1Alert -or $isEndpoint)) { $edrVendor = 'barracuda_s1' }
    elseif (($isCwMdr -or (-not $isBarracuda)) -and ($isS1Alert -or ($isEndpoint -and -not $isHuntress))) { $edrVendor = 'connectwise_s1' }
    elseif ($isHuntress -and $isEndpoint) { $edrVendor = 'huntress' }

    $useS1Barracuda = ($edrVendor -eq 'barracuda_s1')
    $useS1ConnectWise = ($edrVendor -eq 'connectwise_s1')
    $useHuntress = $isHuntress -or (
        $isIdentity -and -not $isBarracuda -and -not ($isS1Alert -and -not $isHuntress)
    ) -or (
        $isEndpoint -and $edrVendor -eq 'huntress'
    )

    $identitySource = 'none'
    if ($isIdentity) {
        if ($isBarracuda) { $identitySource = 'barracuda_xdr' }
        elseif ($isHuntress) { $identitySource = 'huntress_itdr' }
        else { $identitySource = 'microsoft' }
    }

    $labels = [System.Collections.Generic.List[string]]::new()
    if ($alertTitle) { [void]$labels.Add($alertTitle) }
    if ($isBarracuda) { [void]$labels.Add('Barracuda XDR') }
    if ($isCwMdr) { [void]$labels.Add('ConnectWise MDR') }
    if ($isHuntress) { [void]$labels.Add('Huntress') }
    if ($useS1ConnectWise) { [void]$labels.Add('ConnectWise S1') }
    if ($useS1Barracuda) { [void]$labels.Add('Barracuda S1 (SOC-managed)') }
    if ($isIdentity) { [void]$labels.Add('Identity / M365') }
    if ($isEndpoint -and $edrVendor -eq 'none' -and -not $isIdentity) { [void]$labels.Add('Endpoint alert') }

    return @{
        alertTitle        = $alertTitle
        primaryVendor     = $primaryVendor
        edrVendor         = $edrVendor
        identitySource    = $identitySource
        useHuntress       = [bool]$useHuntress
        useS1ConnectWise  = [bool]$useS1ConnectWise
        useS1Barracuda    = [bool]$useS1Barracuda
        useMicrosoftGraph = $true
        isEndpointAlert   = [bool]$isEndpoint
        isIdentityAlert   = [bool]$isIdentity
        labels            = @($labels | Select-Object -Unique)
    }
}

function Get-SocSourceFromTicket {
    <#
    .SYNOPSIS
        Detect SOC / EDR ticket source for console profile routing (ConnectWise vs Barracuda XDR).
    .OUTPUTS
        connectwise | barracuda_xdr | unknown
    #>
    param(
        [Parameter(Mandatory = $false)]
        [string]$TicketContent
    )

    if ([string]::IsNullOrWhiteSpace($TicketContent)) { return 'unknown' }

    $stack = Get-SecurityStackFromTicket -TicketContent $TicketContent
    if ($stack.useS1Barracuda) { return 'barracuda_xdr' }
    if ($stack.useS1ConnectWise) { return 'connectwise' }

    if ($TicketContent -match 'Barracuda XDR|Barracuda\s+XDR\s+SOC|Barracuda XDR Risk Score|Barracuda XDR SOC RECOMMENDATIONS') {
        return 'barracuda_xdr'
    }
    if ($TicketContent -match 'SentinelOne New threat (mitigated|not mitigated)' -and $TicketContent -match 'Barracuda') {
        return 'barracuda_xdr'
    }
    if ($TicketContent -match 'ConnectWise MDR|ConnectWise\s+MDR') {
        return 'connectwise'
    }
    if ($TicketContent -match 'SentinelOne' -and $TicketContent -notmatch 'Barracuda') {
        return 'connectwise'
    }
    return 'unknown'
}

function Get-AlertTypeFromTicket {
    param(
        [Parameter(Mandatory=$true)]
        [string]$TicketContent
    )
    
    if ([string]::IsNullOrWhiteSpace($TicketContent)) {
        return ""
    }
    
    # Try to use MemberberryIntegration module if available
    if (Get-Command Invoke-MemberberryDetectAlertType -ErrorAction SilentlyContinue) {
        try {
            $alertTypes = Invoke-MemberberryDetectAlertType -TicketContent $TicketContent
            if ($alertTypes -and $alertTypes.Trim() -ne "") {
                return $alertTypes.Trim()
            }
        } catch {
            Write-Warning "Error using memberberry detect-alert-type: $($_.Exception.Message)"
        }
    }
    
    return ""
}

Export-ModuleMember -Function Get-AppSettings,Save-AppSettings,Get-SettingsPath,Set-SettingsLocation,Get-SettingsLocationConfig,New-AIReadme,Get-MemberberryContent,Extract-TicketNumbers,Filter-TicketContent,Extract-EmailsFromTicket,Select-UsersInTicketContent,Get-DefaultUalRecordTypes,Get-UalRecordTypesForExportPreset,Get-BecExportPresetSelections,Get-ExportPresets,Get-RequiredAuthFromReportSelections,Get-CompanyFromTicket,Get-SecurityStackFromTicket,Get-SocSourceFromTicket,Get-AlertTypeFromTicket



