<#
.SYNOPSIS
    Store and retrieve Graph app credentials (app-only) in Windows Credential Manager.
.DESCRIPTION
    Uses CredentialManager module. Target formats: EOA-GraphApp-{tenantId} (Exchange Online Analyzer),
    ESR-GraphApp-{tenantId} (Entra Secret Rotate). UserName stores "TenantId|ClientId", Password stores ClientSecret.
.NOTES
    Requires: Install-Module CredentialManager
#>

$script:credTargetPrefixEOA = 'EOA-GraphApp-'
$script:credTargetPrefixESR = 'ESR-GraphApp-'
# Legacy alias (EOA); used where a single default prefix string is needed
$script:credTargetPrefix = $script:credTargetPrefixEOA
# CredRead P/Invoke: load native helper type once per session (see _Ensure-CredReadNativeType)
$script:credReadNativeTypeLoaded = $false
# CredWrite P/Invoke for *-DisplayName (avoids cmdkey argv issues with Unicode / special chars in PS Core)
$script:credWriteNativeTypeLoaded = $false

# CredentialManager: avoid repeated Get-Module -ListAvailable / Import-Module on every WCM call
$script:credMgrListAvailable = $null   # $null = not yet checked
$script:credMgrImported = $false
$script:credMgrImportFailed = $false
$script:credMgrCmdkeyFallbackWarned = $false

# Cache Graph /organization displayName per tenant+prefix per session (avoids duplicate token + HTTP)
$script:tenantOrgDisplayNameCache = [System.Collections.Generic.Dictionary[string, object]]::new([StringComparer]::OrdinalIgnoreCase)
# Last token failure detail for Get-TenantDisplayNameFromWCM / UI (Get-GraphAppTokenFromWCM clears on entry; sets before each return $null)
$script:_GraphAppTokenLastFailureMessage = $null

function _Get-CredPrefixString {
    param([Parameter(Mandatory = $true)][ValidateSet('EOA', 'ESR')][string]$Prefix)
    if ($Prefix -eq 'ESR') { return $script:credTargetPrefixESR }
    return $script:credTargetPrefixEOA
}

function _Normalize-GraphAppTenantIdForWcm {
    <#
    .SYNOPSIS
        Canonical tenant id string (no braces, hyphenated GUID) so WCM targets match Get-WCMTenantIds after import/export.
    #>
    param([string]$TenantId)
    if ([string]::IsNullOrWhiteSpace($TenantId)) { return $TenantId }
    $t = ($TenantId.Trim() -replace '[\{\}]', '')
    if ([string]::IsNullOrWhiteSpace($t)) { return $TenantId.Trim() }
    try {
        return [Guid]::Parse($t).ToString('d')
    }
    catch {
        return $t
    }
}

function _Get-WcmGraphAppTenantIdSuffixVariants {
    <#
    .SYNOPSIS
        Suffix variants after EOA-GraphApp- / ESR-GraphApp- (cmdkey targets differ by braces or GUID casing).
    #>
    param([string]$TenantId)
    $cand = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $t = $TenantId.Trim()
    if ($t) { [void]$cand.Add($t) }
    $noBrace = $t -replace '[\{\}]', ''
    if ($noBrace) {
        [void]$cand.Add($noBrace)
        [void]$cand.Add($noBrace.ToLowerInvariant())
        [void]$cand.Add($noBrace.ToUpperInvariant())
        [void]$cand.Add('{' + $noBrace + '}')
        [void]$cand.Add('{' + $noBrace.ToUpperInvariant() + '}')
    }
    return @($cand)
}

function _Get-WcmCredReadTargetVariants {
    <#
    .SYNOPSIS
        Windows stores generic credentials as LegacyGeneric:target=<name> in many cases; CredRead may need either form.
    #>
    param([string]$BaseTarget)
    $set = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    if ([string]::IsNullOrWhiteSpace($BaseTarget)) { return @() }
    $b = $BaseTarget.Trim()
    [void]$set.Add($b)
    if ($b -notlike 'LegacyGeneric:target=*') {
        [void]$set.Add('LegacyGeneric:target=' + $b)
    }
    return @($set)
}

function _EnsureCredentialManagerImported {
    <#
    .SYNOPSIS
        Returns $true if CredentialManager module is loaded; caches list/import state for the session.
    #>
    if ($script:credMgrImported) { return $true }
    if ($script:credMgrImportFailed) { return $false }
    if ($null -eq $script:credMgrListAvailable) {
        $script:credMgrListAvailable = [bool](Get-Module -ListAvailable -Name CredentialManager)
        if (-not $script:credMgrListAvailable) { return $false }
    }
    elseif (-not $script:credMgrListAvailable) { return $false }
    try {
        Import-Module CredentialManager -ErrorAction Stop
        $script:credMgrImported = $true
        return $true
    }
    catch {
        $script:credMgrImportFailed = $true
        return $false
    }
}

function Reset-GraphAppCredentialManagerImportCache {
    <#
    .SYNOPSIS
        Clears cached CredentialManager import state so the next WCM call retries Import-Module (e.g. after Install-Module).
    #>
    $script:credMgrListAvailable = $null
    $script:credMgrImported = $false
    $script:credMgrImportFailed = $false
}

function _Warn-OnceCmdkeyCredentialManager {
    param([string]$Reason)
    if ($script:credMgrCmdkeyFallbackWarned) { return }
    $script:credMgrCmdkeyFallbackWarned = $true
    $r = if ($Reason) { " ($Reason)" } else { '' }
    Write-Warning @"
GraphAppCredential: Using built-in cmdkey for WCM$r  - client secrets can appear in process arguments.
Install: Install-Module CredentialManager -Scope CurrentUser -Force
Then restart this PowerShell session (or run Reset-GraphAppCredentialManagerImportCache and re-import this module).
If Import-Module CredentialManager still fails in PowerShell 7, use Windows PowerShell 5.1 (powershell.exe) for bulk registration.
"@
}

function _Get-SecureStringAsPlainForKey {
    <#
    .SYNOPSIS
        Derives UTF-8 bytes from a SecureString for key material, then zeroes the intermediate BSTR.
    #>
    param([Parameter(Mandatory = $true)][SecureString]$SecureString)
    $bstr = [IntPtr]::Zero
    $bytes = $null
    try {
        $bstr = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($SecureString)
        # PtrToStringAuto is wrong on Linux/Unix: BSTRs are UTF-16 and Auto stops at the first 0x00
        # (first password char only) → export/import keys diverge and decryption looks like a bad password.
        $plain = [System.Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr)
        $bytes = [System.Text.Encoding]::UTF8.GetBytes($plain)
        
        # Zero the byte array when finished using it (caller's responsibility)
        # Note: $plain remains in the managed string pool; best effort only
        
        return $bytes
    }
    finally {
        if ($bstr -ne [IntPtr]::Zero) {
            [System.Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr) | Out-Null
        }
    }
}

function _Ensure-CredReadNativeType {
    <#
    .SYNOPSIS
        Ensures EOACredRead.CredReadHelper (CredRead/CredFree in C#) is loaded exactly once.
    #>
    if ($script:credReadNativeTypeLoaded) { return $true }
    $csharp = @'
using System;
using System.Runtime.InteropServices;

namespace EOACredRead {
    public static class CredReadHelper {
        [DllImport("Advapi32.dll", EntryPoint = "CredReadW", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern bool CredRead(string target, int type, int reservedFlag, out IntPtr credentialPtr);

        [DllImport("Advapi32.dll", EntryPoint = "CredFree", SetLastError = true)]
        private static extern bool CredFree(IntPtr cred);

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct NativeCredential {
            public uint Flags;
            public uint Type;
            public IntPtr TargetName;
            public IntPtr Comment;
            public long LastWritten;
            public uint CredentialBlobSize;
            public IntPtr CredentialBlob;
            public uint Persist;
            public uint AttributeCount;
            public IntPtr Attributes;
            public IntPtr TargetAlias;
            public IntPtr UserName;
        }

        public static bool TryRead(string target, out string userName, out string secret) {
            userName = null;
            secret = null;
            IntPtr ptr;
            if (!CredRead(target, 1, 0, out ptr) || ptr == IntPtr.Zero) {
                return false;
            }
            try {
                NativeCredential n = (NativeCredential)Marshal.PtrToStructure(ptr, typeof(NativeCredential));
                if (n.UserName != IntPtr.Zero) {
                    userName = Marshal.PtrToStringUni(n.UserName);
                }
                if (n.CredentialBlob != IntPtr.Zero && n.CredentialBlobSize > 0) {
                    secret = Marshal.PtrToStringUni(n.CredentialBlob, (int)(n.CredentialBlobSize / 2));
                    if (secret != null) {
                        secret = secret.TrimEnd('\0');
                    }
                }
                return !string.IsNullOrEmpty(secret);
            }
            finally {
                CredFree(ptr);
            }
        }
    }
}
'@
    try {
        Add-Type -TypeDefinition $csharp -Language CSharp -ErrorAction Stop
        $script:credReadNativeTypeLoaded = $true
        return $true
    }
    catch {
        $msg = $_.Exception.Message
        if ($msg -match 'already exists|duplicate type name|already been added|Cannot add type') {
            $script:credReadNativeTypeLoaded = $true
            return $true
        }
        Write-Warning "GraphAppCredential: Could not load CredRead helper (P/Invoke). WCM read fallback may fail: $msg"
        return $false
    }
}

function _Ensure-CredWriteNativeType {
    if ($script:credWriteNativeTypeLoaded) { return $true }
    $sig = @'
public class CredWriteInterop {
    [System.Runtime.InteropServices.DllImport("Advapi32.dll", EntryPoint = "CredWriteW", CharSet = System.Runtime.InteropServices.CharSet.Unicode, SetLastError = true)]
    public static extern bool CredWrite(ref CREDENTIAL cred, uint Flags);

    [System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential, CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
    public struct CREDENTIAL {
        public uint Flags;
        public uint Type;
        public System.IntPtr TargetName;
        public System.IntPtr Comment;
        public long LastWritten;
        public uint CredentialBlobSize;
        public System.IntPtr CredentialBlob;
        public uint Persist;
        public uint AttributeCount;
        public System.IntPtr Attributes;
        public System.IntPtr TargetAlias;
        public System.IntPtr UserName;
    }
}
'@
    try {
        Add-Type -TypeDefinition $sig -Language CSharp -ErrorAction Stop
        $script:credWriteNativeTypeLoaded = $true
        return $true
    }
    catch {
        $msg = $_.Exception.Message
        if ($msg -match 'already exists|duplicate type name|already been added|Cannot add type') {
            $script:credWriteNativeTypeLoaded = $true
            return $true
        }
        Write-Warning "GraphAppCredential: CredWrite native type not loaded: $msg"
        return $false
    }
}

function _Normalize-DisplayNameBlob {
    param([AllowNull()][string]$Text)
    if ($null -eq $Text) { return $null }
    return $Text.TrimEnd([char]0).Trim()
}

function _Write-GenericWcmSecretNative {
    <#
    .SYNOPSIS
        Writes a generic credential via CredWriteW (UTF-16 secret). Avoids cmdkey argv issues (&, quotes, Unicode in secrets).
        Tries CRED_PERSIST_LOCAL_MACHINE (2) then CRED_PERSIST_ENTERPRISE (3); some vaults reject one or the other.
    #>
    param(
        [Parameter(Mandatory = $true)][string]$TargetName,
        [Parameter(Mandatory = $true)][string]$UserName,
        [Parameter(Mandatory = $true)][string]$SecretText
    )
    if (-not (_Ensure-CredWriteNativeType)) { return $false }
    try {
        $interopType = [CredWriteInterop]
        $credType = $interopType.GetNestedType('CREDENTIAL', [System.Reflection.BindingFlags]::Public)
    }
    catch {
        return $false
    }
    if (-not $credType) { return $false }
    $tgtPtr = [IntPtr]::Zero
    $usrPtr = [IntPtr]::Zero
    $blobPtr = [IntPtr]::Zero
    try {
        $tgtPtr = [System.Runtime.InteropServices.Marshal]::StringToCoTaskMemUni($TargetName)
        $usrPtr = [System.Runtime.InteropServices.Marshal]::StringToCoTaskMemUni($UserName)
        $secretWithNul = $SecretText + [char]0
        $bytes = [System.Text.Encoding]::Unicode.GetBytes($secretWithNul)
        $blobPtr = [System.Runtime.InteropServices.Marshal]::AllocCoTaskMem($bytes.Length)
        [System.Runtime.InteropServices.Marshal]::Copy($bytes, 0, $blobPtr, $bytes.Length)
        $lastErr = 0
        foreach ($persist in @(2, 3)) {
            $cred = [System.Activator]::CreateInstance($credType)
            $cred.Flags = 0
            $cred.Type = 1
            $cred.TargetName = $tgtPtr
            $cred.Comment = [IntPtr]::Zero
            $cred.LastWritten = 0
            $cred.CredentialBlobSize = [uint32]$bytes.Length
            $cred.CredentialBlob = $blobPtr
            $cred.Persist = [uint32]$persist
            $cred.AttributeCount = 0
            $cred.Attributes = [IntPtr]::Zero
            $cred.TargetAlias = [IntPtr]::Zero
            $cred.UserName = $usrPtr
            $ok = [CredWriteInterop]::CredWrite([ref]$cred, 0)
            if ($ok) { return $true }
            $lastErr = [System.Runtime.InteropServices.Marshal]::GetLastWin32Error()
            Write-Verbose "_Write-GenericWcmSecretNative: CredWrite Persist=$persist failed LastError=$lastErr Target=$TargetName"
        }
        Write-Warning "GraphAppCredential: CredWrite could not save WCM target '$TargetName' (tried persist 2 and 3). Last Win32 error: $lastErr"
        return $false
    }
    finally {
        if ($blobPtr -ne [IntPtr]::Zero) { [System.Runtime.InteropServices.Marshal]::FreeCoTaskMem($blobPtr) }
        if ($usrPtr -ne [IntPtr]::Zero) { [System.Runtime.InteropServices.Marshal]::FreeCoTaskMem($usrPtr) }
        if ($tgtPtr -ne [IntPtr]::Zero) { [System.Runtime.InteropServices.Marshal]::FreeCoTaskMem($tgtPtr) }
    }
}

function _Get-ImportedCredProperty {
    param(
        [Parameter(Mandatory = $true)]$Object,
        [Parameter(Mandatory = $true)][string]$Name
    )
    if ($null -eq $Object) { return $null }
    if ($Object -is [hashtable]) {
        if ($Object.ContainsKey($Name)) { return $Object[$Name] }
        foreach ($k in @($Object.Keys)) {
            if ([string]::Equals([string]$k, $Name, [StringComparison]::OrdinalIgnoreCase)) { return $Object[$k] }
        }
        return $null
    }
    $p = $Object.PSObject.Properties[$Name]
    if ($p) { return $p.Value }
    foreach ($prop in $Object.PSObject.Properties) {
        if ([string]::Equals($prop.Name, $Name, [StringComparison]::OrdinalIgnoreCase)) { return $prop.Value }
    }
    return $null
}

function _Test-GraphAppCredentialOnWindows {
    return [System.Runtime.InteropServices.RuntimeInformation]::IsOSPlatform([System.Runtime.InteropServices.OSPlatform]::Windows)
}

function _Get-GraphAppCredentialStorePath {
    $override = [string]$env:EOA_CREDENTIAL_STORE
    if (-not [string]::IsNullOrWhiteSpace($override)) { return $override }
    $home = [string]$env:HOME
    if ([string]::IsNullOrWhiteSpace($home)) { $home = '/var/lib/exchangeonlineanalyzer' }
    return (Join-Path (Join-Path $home '.exchangeonlineanalyzer') 'graph-apps.json')
}

function _Read-GraphAppCredentialStore {
    $store = @{
        EOA = @{}
        ESR = @{}
    }
    $path = _Get-GraphAppCredentialStorePath
    if (-not (Test-Path -LiteralPath $path)) { return $store }
    $parsed = [System.IO.File]::ReadAllText($path) | ConvertFrom-Json
    foreach ($prefix in @('EOA', 'ESR')) {
        $bucket = $parsed.$prefix
        if (-not $bucket) { continue }
        foreach ($prop in @($bucket.PSObject.Properties)) {
            $store[$prefix][[string]$prop.Name] = @{
                clientId     = [string]$prop.Value.clientId
                clientSecret = [string]$prop.Value.clientSecret
                displayName  = [string]$prop.Value.displayName
            }
        }
    }
    return $store
}

function Invoke-GraphAppCredentialFileLocked {
    param([Parameter(Mandatory = $true)][scriptblock]$Action)
    $mutex = New-Object System.Threading.Mutex($false, 'EOA-GraphAppCredentialStore')
    $owned = $false
    try {
        $owned = $mutex.WaitOne(15000)
        if (-not $owned) { throw 'Timed out waiting for the shared app registration store.' }
        & $Action
    }
    finally {
        if ($owned) {
            try { $mutex.ReleaseMutex() } catch { }
        }
        $mutex.Dispose()
    }
}

function _Write-GraphAppCredentialStore {
    param($Store)
    $path = _Get-GraphAppCredentialStorePath
    $dir = Split-Path -Parent $path
    if (-not (Test-Path -LiteralPath $dir)) {
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
    }
    $json = $Store | ConvertTo-Json -Depth 6
    $utf8 = New-Object System.Text.UTF8Encoding $false
    $tmp = $path + '.tmp'
    [System.IO.File]::WriteAllText($tmp, $json, $utf8)
    [System.IO.File]::Move($tmp, $path, $true)
    if (-not (_Test-GraphAppCredentialOnWindows)) {
        try { & chmod 700 $dir } catch { }
        try { & chmod 600 $path } catch { }
    }
}

function _Get-GraphAppCredentialFileRow {
    param(
        [string]$TenantId,
        [ValidateSet('EOA', 'ESR')][string]$Prefix = 'EOA'
    )
    $tid = _Normalize-GraphAppTenantIdForWcm -TenantId $TenantId
    if ([string]::IsNullOrWhiteSpace($tid)) { return $null }
    $store = _Read-GraphAppCredentialStore
    $row = $store[$Prefix][$tid]
    if (-not $row) { return $null }
    return $row
}

function _Save-GraphAppCredentialFile {
    param(
        [string]$TenantId,
        [string]$ClientId,
        [string]$ClientSecret,
        [string]$TenantDisplayName,
        [ValidateSet('EOA', 'ESR')][string]$Prefix = 'EOA'
    )
    $tid = _Normalize-GraphAppTenantIdForWcm -TenantId $TenantId
    Invoke-GraphAppCredentialFileLocked {
        $store = _Read-GraphAppCredentialStore
        $store[$Prefix][$tid] = @{
            clientId     = $ClientId
            clientSecret = $ClientSecret
            displayName  = [string]$TenantDisplayName
        }
        _Write-GraphAppCredentialStore -Store $store
    }
}

function _Remove-GraphAppCredentialFile {
    param(
        [string]$TenantId,
        [ValidateSet('EOA', 'ESR')][string]$Prefix = 'EOA'
    )
    $tid = _Normalize-GraphAppTenantIdForWcm -TenantId $TenantId
    Invoke-GraphAppCredentialFileLocked {
        $store = _Read-GraphAppCredentialStore
        if ($store[$Prefix].ContainsKey($tid)) {
            $store[$Prefix].Remove($tid) | Out-Null
            _Write-GraphAppCredentialStore -Store $store
        }
    }
}

function Get-GraphAppCredentialFromWCM {
    <#
    .SYNOPSIS
        Retrieves Graph app credentials from Windows Credential Manager for a tenant.
    .OUTPUTS
        @{ TenantId; ClientId; ClientSecret } or $null if not found
    .NOTES
        Tries CredentialManager first, falls back to CredRead P/Invoke (for pwsh compatibility).
        Use -Prefix ESR for Entra Secret Rotate targets (ESR-GraphApp-...).
    #>
    param(
        [Parameter(Mandatory = $true)]
        [string]$TenantId,
        [Parameter(Mandatory = $false)]
        [ValidateSet('EOA', 'ESR')]
        [string]$Prefix = 'EOA'
    )
    if (-not (_Test-GraphAppCredentialOnWindows)) {
        $row = _Get-GraphAppCredentialFileRow -TenantId $TenantId -Prefix $Prefix
        if (-not $row -or [string]::IsNullOrWhiteSpace([string]$row.clientSecret)) { return $null }
        $tid = _Normalize-GraphAppTenantIdForWcm -TenantId $TenantId
        return [pscustomobject]@{
            TenantId     = $tid
            ClientId     = [string]$row.clientId
            ClientSecret = [string]$row.clientSecret
        }
    }
    $credPrefix = _Get-CredPrefixString -Prefix $Prefix
    foreach ($tidCand in (_Get-WcmGraphAppTenantIdSuffixVariants -TenantId $TenantId)) {
        $baseTarget = "$credPrefix$tidCand"
        foreach ($tn in (_Get-WcmCredReadTargetVariants -BaseTarget $baseTarget)) {
            if (_EnsureCredentialManagerImported) {
                try {
                    $cred = Get-StoredCredential -Target $tn -ErrorAction SilentlyContinue
                    if ($cred) {
                        $parts = $cred.UserName -split '\|', 2
                        if ($parts.Count -ge 2) {
                            $pw = $cred.GetNetworkCredential().Password
                            if (-not [string]::IsNullOrWhiteSpace($pw)) {
                                return [pscustomobject]@{
                                    TenantId       = $parts[0]
                                    ClientId       = $parts[1]
                                    ClientSecret   = $pw
                                }
                            }
                        }
                    }
                } catch {
                    # CredentialManager may fail in pwsh
                }
            }
            try {
                $credObj = _ReadCredentialViaCredRead -Target $tn
                if (-not $credObj) { continue }
                $parts = $credObj.UserName -split '\|', 2
                if ($parts.Count -lt 2) { continue }
                if ([string]::IsNullOrWhiteSpace($credObj.CredentialBlob)) { continue }
                return [pscustomobject]@{
                    TenantId     = $parts[0]
                    ClientId     = $parts[1]
                    ClientSecret = $credObj.CredentialBlob
                }
            } catch { }
        }
    }
    return $null
}

function Save-GraphAppCredentialToWCM {
    <#
    .SYNOPSIS
        Saves Graph app credentials to Windows Credential Manager.
    .PARAMETER TenantDisplayName
        Optional. Tenant display name to store for dropdown display (avoids Graph API lookup later).
    .NOTES
        Uses CredentialManager module when available. Falls back to cmdkey on pwsh (CredentialManager
        fails in pwsh due to System.Web dependency).
    #>
    param(
        [Parameter(Mandatory = $true)]
        [string]$TenantId,
        [Parameter(Mandatory = $true)]
        [string]$ClientId,
        [Parameter(Mandatory = $true)]
        [string]$ClientSecret,
        [Parameter(Mandatory = $false)]
        [string]$TenantDisplayName,
        [Parameter(Mandatory = $false)]
        [ValidateSet('EOA', 'ESR')]
        [string]$Prefix = 'EOA'
    )
    $TenantId = _Normalize-GraphAppTenantIdForWcm -TenantId $TenantId
    if (-not (_Test-GraphAppCredentialOnWindows)) {
        _Save-GraphAppCredentialFile -TenantId $TenantId -ClientId $ClientId -ClientSecret $ClientSecret -TenantDisplayName $TenantDisplayName -Prefix $Prefix
        $readBack = Get-GraphAppCredentialFromWCM -TenantId $TenantId -Prefix $Prefix
        if (-not $readBack -or [string]::IsNullOrWhiteSpace($readBack.ClientSecret)) {
            throw "Graph app credential could not be read back for tenant $TenantId."
        }
        [void]$script:tenantOrgDisplayNameCache.Remove("${Prefix}|$TenantId")
        [void]$script:tenantOrgDisplayNameCache.Remove($TenantId)
        return
    }
    $credPrefix = _Get-CredPrefixString -Prefix $Prefix
    $target = "$credPrefix$TenantId"
    $userName = "${TenantId}|${ClientId}"

    # CredentialManager's New-StoredCredential uses System.Web (.NET Framework) - not available in PowerShell 7+ (Core).
    $psCore = ($PSVersionTable.PSEdition -eq 'Core')
    $mainCredSaved = $false
    if (-not $psCore -and (_EnsureCredentialManagerImported)) {
        try {
            $cred = New-Object PSCredential $userName, (ConvertTo-SecureString $ClientSecret -AsPlainText -Force)
            New-StoredCredential -Target $target -Credentials $cred -ErrorAction Stop | Out-Null
            $mainCredSaved = $true
        } catch {
            _Warn-OnceCmdkeyCredentialManager -Reason "New-StoredCredential failed: $($_.Exception.Message)"
        }
    }
    elseif (-not $mainCredSaved -and -not $script:credMgrCmdkeyFallbackWarned) {
        if ($psCore) {
            _Warn-OnceCmdkeyCredentialManager -Reason 'PowerShell 7+ cannot use CredentialManager for WCM writes (System.Web). Using CredWrite/cmdkey fallback.'
        }
        elseif (-not (_EnsureCredentialManagerImported)) {
            _Warn-OnceCmdkeyCredentialManager -Reason 'CredentialManager module not available or Import-Module failed'
        }
    }

    if (-not $mainCredSaved) {
        if (_Write-GenericWcmSecretNative -TargetName $target -UserName $userName -SecretText $ClientSecret) {
            $mainCredSaved = $true
        }
        else {
            # Native CredWrite failed - do not fall back to cmdkey due to security risk
            # cmdkey exposes secrets in process arguments, visible via Process Explorer/tasklist
            throw @"
Could not save to Windows Credential Manager using native CredWrite API.
Install CredentialManager module to enable secure WCM storage:
    Install-Module CredentialManager -Scope CurrentUser -Force
Then restart PowerShell and try again.

If using PowerShell 7+, run this command in Windows PowerShell 5.1 (powershell.exe) instead,
as CredentialManager requires .NET Framework dependencies.
"@
        }
    }

    $readBack = Get-GraphAppCredentialFromWCM -TenantId $TenantId -Prefix $Prefix
    if (-not $readBack -or [string]::IsNullOrWhiteSpace($readBack.ClientSecret)) {
        throw "Graph app credential could not be read back from Windows Credential Manager for tenant $TenantId."
    }

    # Store tenant display name for dropdown (avoids Graph API lookup later)
    if ($TenantDisplayName -and -not [string]::IsNullOrWhiteSpace($TenantDisplayName)) {
        $nameTarget = "${credPrefix}${TenantId}-DisplayName"
        $dnOk = $false
        try {
            if (-not $psCore -and (_EnsureCredentialManagerImported)) {
                try {
                    $nameCred = New-Object PSCredential 'DisplayName', (ConvertTo-SecureString $TenantDisplayName -AsPlainText -Force)
                    New-StoredCredential -Target $nameTarget -Credentials $nameCred -ErrorAction Stop | Out-Null
                    $dnOk = $true
                }
                catch { }
            }
            if (-not $dnOk -and (_Write-GenericWcmSecretNative -TargetName $nameTarget -UserName 'DisplayName' -SecretText $TenantDisplayName)) {
                $dnOk = $true
            }
            if (-not $dnOk) {
                Write-Warning "GraphAppCredential: Could not save *-DisplayName for $TenantId (name will still resolve via Graph when online)."
            }
        } catch {
            Write-Warning "GraphAppCredential: Could not save *-DisplayName for $TenantId : $($_.Exception.Message)"
        }
    }
    [void]$script:tenantOrgDisplayNameCache.Remove("${Prefix}|$TenantId")
    [void]$script:tenantOrgDisplayNameCache.Remove($TenantId)
}

function _Get-StoredDisplayName {
    param(
        [string]$TenantId,
        [ValidateSet('EOA', 'ESR')]
        [string]$Prefix = 'EOA'
    )
    if (-not (_Test-GraphAppCredentialOnWindows)) {
        $row = _Get-GraphAppCredentialFileRow -TenantId $TenantId -Prefix $Prefix
        if ($row -and -not [string]::IsNullOrWhiteSpace([string]$row.displayName)) {
            return [string]$row.displayName
        }
        return $null
    }
    $credPrefix = _Get-CredPrefixString -Prefix $Prefix
    foreach ($tidCand in (_Get-WcmGraphAppTenantIdSuffixVariants -TenantId $TenantId)) {
        $base = "${credPrefix}${tidCand}-DisplayName"
        foreach ($tn in (_Get-WcmCredReadTargetVariants -BaseTarget $base)) {
            if (_EnsureCredentialManagerImported) {
                try {
                    $c = Get-StoredCredential -Target $tn -ErrorAction SilentlyContinue
                    if ($c) {
                        $pwd = _Normalize-DisplayNameBlob -Text ($c.GetNetworkCredential().Password)
                        if (-not [string]::IsNullOrWhiteSpace($pwd)) { return $pwd }
                    }
                }
                catch { }
            }
            try {
                $obj = _ReadCredentialViaCredRead -Target $tn
                if ($obj -and $obj.CredentialBlob) { return (_Normalize-DisplayNameBlob -Text $obj.CredentialBlob) }
            }
            catch { }
        }
    }
    return $null
}

function Remove-GraphAppCredentialFromWCM {
    param(
        [Parameter(Mandatory = $true)][string]$TenantId,
        [Parameter(Mandatory = $false)][ValidateSet('EOA', 'ESR')][string]$Prefix = 'EOA'
    )
    if (-not (_Test-GraphAppCredentialOnWindows)) {
        _Remove-GraphAppCredentialFile -TenantId $TenantId -Prefix $Prefix
        [void]$script:tenantOrgDisplayNameCache.Remove("${Prefix}|$TenantId")
        [void]$script:tenantOrgDisplayNameCache.Remove($TenantId)
        return
    }
    $credPrefix = _Get-CredPrefixString -Prefix $Prefix
    foreach ($tidCand in (_Get-WcmGraphAppTenantIdSuffixVariants -TenantId $TenantId)) {
        $targets = @("$credPrefix$tidCand", "${credPrefix}${tidCand}-DisplayName")
        foreach ($base in $targets) {
            foreach ($tn in (_Get-WcmCredReadTargetVariants -BaseTarget $base)) {
                if (_EnsureCredentialManagerImported) {
                    try { Remove-StoredCredential -Target $tn -ErrorAction SilentlyContinue } catch { }
                }
                try {
                    Start-Process -FilePath "cmdkey.exe" -ArgumentList "/delete:$tn" -Wait -WindowStyle Hidden -ErrorAction SilentlyContinue
                } catch { }
            }
        }
        $ck = "${Prefix}|$($tidCand.Trim())"
        [void]$script:tenantOrgDisplayNameCache.Remove($ck)
    }
    [void]$script:tenantOrgDisplayNameCache.Remove($TenantId)
    [void]$script:tenantOrgDisplayNameCache.Remove("${Prefix}|$TenantId")
}

function _Get-GraphAppShortTargetsFromCmdKeyList {
    <#
    .SYNOPSIS
        Parses "cmdkey /list" output for stored target names like EOA-GraphApp-{guid} (short form used by WCM APIs).
    #>
    param([Parameter(Mandatory = $true)][string]$NamePrefix)
    $set = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    try {
        $output = cmdkey /list 2>$null
        $text = if ($output -is [string]) { $output } else { [string]::Join([Environment]::NewLine, @($output)) }
        foreach ($line in $text -split '\r?\n') {
            if ($line -notmatch 'Target:\s*(.+)$') { continue }
            $rest = $Matches[1].Trim()
            $short = $null
            if ($rest -match 'target=(.+)$') { $short = $Matches[1].Trim() }
            elseif ($rest.StartsWith($NamePrefix, [StringComparison]::OrdinalIgnoreCase)) { $short = $rest }
            if ($short -and $short.StartsWith($NamePrefix, [StringComparison]::OrdinalIgnoreCase)) {
                [void]$set.Add($short)
            }
        }
    } catch {}
    return @($set)
}

function Get-WCMUnrecognizedGraphAppTargets {
    <#
    .SYNOPSIS
        Lists GraphApp-* credential targets for the given prefix family that do not match the expected tenant GUID (or GUID-DisplayName) pattern.
        Use Remove-WCMGraphCredentialTarget to delete these individually.
    #>
    param(
        [Parameter(Mandatory = $false)]
        [ValidateSet('EOA', 'ESR')]
        [string]$Prefix = 'EOA'
    )
    $prefix = _Get-CredPrefixString -Prefix $Prefix
    $esc = [regex]::Escape($prefix)
    $validMain = "^$esc[a-fA-F0-9]{8}-[a-fA-F0-9]{4}-[a-fA-F0-9]{4}-[a-fA-F0-9]{4}-[a-fA-F0-9]{12}$"
    $validDisp = "^$esc[a-fA-F0-9]{8}-[a-fA-F0-9]{4}-[a-fA-F0-9]{4}-[a-fA-F0-9]{4}-[a-fA-F0-9]{12}-DisplayName$"
    $all = _Get-GraphAppShortTargetsFromCmdKeyList -NamePrefix $prefix
    $orphans = [System.Collections.Generic.List[string]]::new()
    foreach ($t in $all) {
        if ($t -notmatch $validMain -and $t -notmatch $validDisp) {
            $orphans.Add($t)
        }
    }
    return @($orphans | Sort-Object)
}

function Remove-WCMGraphCredentialTarget {
    <#
    .SYNOPSIS
        Removes a single Windows Credential Manager entry by its short target name (e.g. EOA-GraphApp-...).
        Does not call Microsoft Graph or delete Entra app registrations.
    #>
    param([Parameter(Mandatory = $true)][string]$TargetName)
    if (_EnsureCredentialManagerImported) {
        try { Remove-StoredCredential -Target $TargetName -ErrorAction SilentlyContinue } catch { }
    }
    try {
        Start-Process -FilePath "cmdkey.exe" -ArgumentList "/delete:$TargetName" -Wait -WindowStyle Hidden -ErrorAction SilentlyContinue
    } catch { }
}

function Remove-GraphAppCredentialsLocalOnly {
    <#
    .SYNOPSIS
        Removes stored Graph app credentials for the given tenant(s) from Windows Credential Manager only.
        Does not delete app registrations in Entra ID.
    #>
    param(
        [Parameter(Mandatory = $true)][string[]]$TenantId,
        [Parameter(Mandatory = $false)][ValidateSet('EOA', 'ESR')][string]$Prefix = 'EOA'
    )
    foreach ($tid in $TenantId) {
        if ([string]::IsNullOrWhiteSpace($tid)) { continue }
        Remove-GraphAppCredentialFromWCM -TenantId $tid.Trim() -Prefix $Prefix
    }
}

function Get-WCMTenantIds {
    <#
    .SYNOPSIS
        Returns tenant IDs that have Graph app credentials stored in Windows Credential Manager.
    .OUTPUTS
        [string[]] Tenant IDs, or @() if none found
    .NOTES
        Parses cmdkey /list for EOA-GraphApp-{GUID} or ESR-GraphApp-{GUID} (excludes *-DisplayName rows).
    #>
    param(
        [Parameter(Mandatory = $false)]
        [ValidateSet('EOA', 'ESR')]
        [string]$Prefix = 'EOA'
    )
    if (-not (_Test-GraphAppCredentialOnWindows)) {
        $store = _Read-GraphAppCredentialStore
        return @($store[$Prefix].Keys | Sort-Object)
    }
    $credPrefix = _Get-CredPrefixString -Prefix $Prefix
    $tenantIds = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    try {
        $output = cmdkey /list 2>$null
        if ($output) {
            $text = if ($output -is [string]) { $output } else { [string]::Join([Environment]::NewLine, @($output)) }
            $pattern = [regex]::Escape($credPrefix) + '(?:\{)?([a-fA-F0-9]{8}-[a-fA-F0-9]{4}-[a-fA-F0-9]{4}-[a-fA-F0-9]{4}-[a-fA-F0-9]{12})(?:\})?(?!-DisplayName)'
            $m = [regex]::Matches($text, $pattern)
            foreach ($match in $m) {
                if ($match.Success -and $match.Groups[1].Value) {
                    [void]$tenantIds.Add($match.Groups[1].Value)
                }
            }
        }
    } catch {}
    return @($tenantIds | Sort-Object)
}

function _Format-GraphRestExceptionDetail {
    param([System.Management.Automation.ErrorRecord]$ErrorRecord)
    if (-not $ErrorRecord) { return 'Unknown error' }
    $msg = $ErrorRecord.Exception.Message
    if ($ErrorRecord.ErrorDetails -and $ErrorRecord.ErrorDetails.Message) {
        $raw = [string]$ErrorRecord.ErrorDetails.Message
        try {
            $j = $raw | ConvertFrom-Json -ErrorAction Stop
            if ($j.error.message) { return ($msg + '  - ' + [string]$j.error.message) }
            if ($j.error.code) { return ($msg + '  - ' + [string]$j.error.code) }
        } catch {
            if ($raw.Length -lt 500) { return ($msg + '  - ' + $raw) }
        }
    }
    return $msg
}

function _Set-DisplayNameLookupErrorRef {
    param($Ref, $Message)
    try {
        if ($null -ne $Ref -and $Ref -is [System.Management.Automation.PSReference]) {
            $Ref.Value = $Message
        }
    } catch { }
}

function Get-TenantDisplayNameFromWCM {
    <#
    .SYNOPSIS
        Resolves tenant ID to display name using Graph API (requires WCM credentials).
    .PARAMETER ForceRefresh
        Ignore session cache for this tenant/prefix (retry after failures or before re-register).
    .PARAMETER LastError
        Optional [ref] string assigned when this function returns $null (token or Graph failure reason).
    .OUTPUTS
        Display name string, or $null if resolution fails
    #>
    param(
        [Parameter(Mandatory = $true)][string]$TenantId,
        [Parameter(Mandatory = $false)][ValidateSet('EOA', 'ESR')][string]$Prefix = 'EOA',
        [Parameter(Mandatory = $false)][switch]$ForceRefresh,
        $LastError
    )
    _Set-DisplayNameLookupErrorRef -Ref $LastError -Message $null
    $cacheKey = "${Prefix}|$TenantId"
    if ($ForceRefresh) {
        [void]$script:tenantOrgDisplayNameCache.Remove($cacheKey)
    }
    elseif ($script:tenantOrgDisplayNameCache.ContainsKey($cacheKey)) {
        $cached = $script:tenantOrgDisplayNameCache[$cacheKey]
        # Do not treat cached failure ($null) as final  - allow retry on next call (same session).
        if ($null -ne $cached -and -not [string]::IsNullOrWhiteSpace([string]$cached)) {
            return [string]$cached
        }
    }
    $token = Get-GraphAppTokenFromWCM -TenantId $TenantId -Prefix $Prefix
    if (-not $token) {
        $why = $script:_GraphAppTokenLastFailureMessage
        if (-not $why) { $why = 'App-only token request failed (check WCM client id/secret and app registration).' }
        _Set-DisplayNameLookupErrorRef -Ref $LastError -Message $why
        return $null
    }
    try {
        $headers = @{ Authorization = "Bearer $token" }
        $resp = Invoke-RestMethod -Uri "https://graph.microsoft.com/v1.0/organization" -Headers $headers -Method Get -ErrorAction Stop
        $vals = @($resp.value)
        if ($vals.Count -gt 0) {
            $dn = $vals[0].displayName
            if (-not [string]::IsNullOrWhiteSpace([string]$dn)) {
                $name = [string]$dn.Trim()
                $script:tenantOrgDisplayNameCache[$cacheKey] = $name
                return $name
            }
        }
        _Set-DisplayNameLookupErrorRef -Ref $LastError -Message 'Microsoft Graph returned no organization displayName (empty or missing field). Grant Organization.Read.All or Directory.Read.All + admin consent for the app.'
    } catch {
        $detail = _Format-GraphRestExceptionDetail -ErrorRecord $_
        Write-Warning "Get-TenantDisplayNameFromWCM: Graph GET /organization failed ($Prefix, tenant $TenantId): $detail"
        _Set-DisplayNameLookupErrorRef -Ref $LastError -Message $detail
    }
    return $null
}

function Get-WCMTenantListWithNames {
    <#
    .SYNOPSIS
        Returns WCM tenants with display names for dropdown display, sorted alphabetically by DisplayText.
    .PARAMETER SkipGraphLookup
        When set, skips per-tenant client_credentials token + Graph /organization calls. Use for responsive UI
        (same pattern as CA Manager / XOA); labels use stored WCM *-DisplayName entries or raw tenant GUIDs.
    .PARAMETER ForceRefreshFromGraph
        When set (and SkipGraphLookup is not set), calls Get-TenantDisplayNameFromWCM -ForceRefresh so dropdowns
        pick up current /organization names even if a previous lookup cached a failure in-session.
    .OUTPUTS
        @(@{ TenantId; DisplayName; DisplayText; Source }, ...)
    #>
    param(
        [Parameter(Mandatory = $false)][ValidateSet('EOA', 'ESR')][string]$Prefix = 'EOA',
        [Parameter(Mandatory = $false)][switch]$SkipGraphLookup,
        [Parameter(Mandatory = $false)][switch]$ForceRefreshFromGraph
    )
    $result = [System.Collections.ArrayList]::new()
    $ids = Get-WCMTenantIds -Prefix $Prefix
    $guidNamePattern = '^[0-9a-fA-F]{8}-([0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}$'
    foreach ($tid in $ids) {
        $name = _Get-StoredDisplayName -TenantId $tid -Prefix $Prefix
        if ($name -and $name -match $guidNamePattern) { $name = $null }
        if (-not $SkipGraphLookup) {
            if ($ForceRefreshFromGraph) {
                $g = Get-TenantDisplayNameFromWCM -TenantId $tid -Prefix $Prefix -ForceRefresh
                if ($g) { $name = $g }
                elseif (-not $name) {
                    $alt = if ($Prefix -eq 'EOA') { 'ESR' } else { 'EOA' }
                    $g2 = Get-TenantDisplayNameFromWCM -TenantId $tid -Prefix $alt -ForceRefresh
                    if ($g2) { $name = $g2 }
                }
            }
            else {
                if (-not $name) {
                    $name = Get-TenantDisplayNameFromWCM -TenantId $tid -Prefix $Prefix
                }
                if (-not $name) {
                    $alt = if ($Prefix -eq 'EOA') { 'ESR' } else { 'EOA' }
                    $name = Get-TenantDisplayNameFromWCM -TenantId $tid -Prefix $alt
                }
            }
        }
        $displayText = if ($name) {
            if ($Prefix -eq 'ESR') { "$name ($tid) (ESR)" } else { "$name ($tid)" }
        } else {
            if ($Prefix -eq 'ESR') { "$tid (ESR)" } else { $tid }
        }
        [void]$result.Add([pscustomobject]@{
                TenantId    = $tid
                DisplayName = $name
                DisplayText = $displayText
                Source      = $Prefix
            })
    }
    return @($result | Sort-Object -Property DisplayText)
}

function Get-WCMTenantListWithNamesForAppRegCombo {
    <#
    .SYNOPSIS
        Merged EOA + ESR WCM tenants for client-auth "App reg tenant" dropdowns (Exchange Online Analyzer / Bulk Tenant Exporter).
    .DESCRIPTION
        Calls Get-WCMTenantListWithNames **without** -SkipGraphLookup so missing *-DisplayName WCM entries still get a friendly
        name from Graph. Merges duplicate tenant IDs (prefers EOA row unless EOA has no DisplayName and ESR does).
    .PARAMETER ForceRefreshFromGraph
        Passed through to Get-WCMTenantListWithNames (e.g. after Refresh tenant names in the auth console).
    .PARAMETER SkipGraphLookup
        When set, uses WCM *-DisplayName entries only (fast; no per-tenant Graph token calls).
    #>
    param(
        [Parameter(Mandatory = $false)]
        [switch]$ForceRefreshFromGraph,
        [Parameter(Mandatory = $false)]
        [switch]$SkipGraphLookup
    )
    $merged = @{}
    foreach ($pfx in @('EOA', 'ESR')) {
        foreach ($row in @(Get-WCMTenantListWithNames -Prefix $pfx -ForceRefreshFromGraph:$ForceRefreshFromGraph -SkipGraphLookup:$SkipGraphLookup -ErrorAction SilentlyContinue)) {
            $tid = [string]$row.TenantId
            if (-not $merged.ContainsKey($tid)) {
                $merged[$tid] = $row
                continue
            }
            $cur = $merged[$tid]
            $curWeak = [string]::IsNullOrWhiteSpace($cur.DisplayName)
            $newStrong = -not [string]::IsNullOrWhiteSpace($row.DisplayName)
            if ($curWeak -and $newStrong) {
                $merged[$tid] = $row
            }
        }
    }
    return @($merged.Values | Sort-Object DisplayText)
}

function Register-GraphAppTenantDisplayNamesInWCM {
    <#
    .SYNOPSIS
        Creates WCM *-DisplayName entries for each stored Graph app tenant by calling Graph /organization.
    .DESCRIPTION
        Export-GraphAppCredentialsToFile only embeds TenantDisplayName when these entries exist (or when
        -ResolveMissingDisplayNamesFromGraph is used). After registering on a PC where Graph works, export/import
        carries friendly names to machines where Graph lookup may fail.
    .PARAMETER Prefix
        EOA, ESR, or Both (default).
    .PARAMETER ForceRefresh
        When set, re-queries Microsoft Graph /organization for every stored tenant and rewrites WCM *-DisplayName even if one already exists.
    .OUTPUTS
        Count of tenants where *-DisplayName was verified in WCM after save (not merely Save invoked).
    .PARAMETER DiagnosticMessages
        Optional [ref] to an object; after the run, .Value is a string[] of per-tenant failure lines (for UI).
    #>
    param(
        [Parameter(Mandatory = $false)]
        [ValidateSet('EOA', 'ESR', 'Both')]
        [string]$Prefix = 'Both',

        [Parameter(Mandatory = $false)]
        [switch]$ForceRefresh,

        $DiagnosticMessages
    )
    $prefixes = if ($Prefix -eq 'Both') { @('EOA', 'ESR') } else { @($Prefix) }
    $registered = 0
    $diag = [System.Collections.Generic.List[string]]::new()
    foreach ($pfx in $prefixes) {
        foreach ($tidRaw in @(Get-WCMTenantIds -Prefix $pfx)) {
            if ([string]::IsNullOrWhiteSpace($tidRaw)) { continue }
            $tid = _Normalize-GraphAppTenantIdForWcm -TenantId $tidRaw
            if (-not $ForceRefresh -and (_Get-StoredDisplayName -TenantId $tid -Prefix $pfx)) { continue }
            $c = Get-GraphAppCredentialFromWCM -TenantId $tid -Prefix $pfx
            if (-not $c) {
                [void]$diag.Add("[$pfx $tid] No app credentials found in WCM for this prefix.")
                continue
            }
            $le = $null
            $name = Get-TenantDisplayNameFromWCM -TenantId $tid -Prefix $pfx -ForceRefresh -LastError ([ref]$le)
            if (-not $name) {
                $alt = if ($pfx -eq 'EOA') { 'ESR' } else { 'EOA' }
                $le2 = $null
                $name = Get-TenantDisplayNameFromWCM -TenantId $tid -Prefix $alt -ForceRefresh -LastError ([ref]$le2)
            }
            if (-not $name) {
                $parts = [System.Collections.Generic.List[string]]::new()
                if ($le) { [void]$parts.Add("$pfx`: $le") }
                if ($le2) { [void]$parts.Add("$alt`: $le2") }
                $line = if ($parts.Count -gt 0) { ($parts -join ' | ') } else { 'Could not resolve display name from Microsoft Graph.' }
                [void]$diag.Add("[$pfx $tid] $line")
                Write-Warning "Register-GraphAppTenantDisplayNamesInWCM [$pfx $tid]: $line"
                continue
            }
            try {
                Save-GraphAppCredentialToWCM -TenantId $c.TenantId -ClientId $c.ClientId -ClientSecret $c.ClientSecret -TenantDisplayName $name -Prefix $pfx
            }
            catch {
                [void]$diag.Add("[$pfx $tid] Save to WCM failed: $($_.Exception.Message)")
                Write-Warning "Register-GraphAppTenantDisplayNamesInWCM [$pfx $tid]: $($_.Exception.Message)"
                continue
            }
            $verify = _Get-StoredDisplayName -TenantId $tid -Prefix $pfx
            if ([string]::IsNullOrWhiteSpace($verify)) {
                [void]$diag.Add("[$pfx $tid] Graph returned a display name but *-DisplayName is missing in WCM afterward (CredentialManager/cmdkey write failed; try Windows PowerShell 5.1).")
                continue
            }
            $registered++
        }
    }
    try {
        if ($null -ne $DiagnosticMessages -and $DiagnosticMessages -is [System.Management.Automation.PSReference]) {
            $DiagnosticMessages.Value = @($diag)
        }
    } catch { }
    return $registered
}

function _Set-GraphAppFailureInCallerScope {
    <#
    .SYNOPSIS
        Sets a variable in the caller's scope (not the module scope). Exported module functions use Scope 1 = module;
        Set-Variable -Scope 1 from Get-GraphAppTokenFromWCM did not update the worker/GUI script's $wcmErr.
    #>
    param([string]$Name, [string]$Message)
    if (-not $Name) { return }
    foreach ($s in 2..25) {
        try {
            Set-Variable -Name $Name -Value $Message -Scope $s -ErrorAction Stop
            return
        } catch { }
    }
    try { Set-Variable -Name $Name -Value $Message -Scope Global -ErrorAction SilentlyContinue } catch { }
}

function _Report-GraphAppTokenFailure {
    <#
    .SYNOPSIS
        Sets FailureVariable in caller scope when possible, and always emits WARNING so bulk worker consoles show the reason
        even when nested scopes block Set-Variable (e.g. invoked scriptblocks).
    #>
    param([string]$FailureVariable, [string]$TenantId, [string]$Message)
    if (-not $FailureVariable) { return }
    _Set-GraphAppFailureInCallerScope -Name $FailureVariable -Message $Message
    Write-Warning "Get-GraphAppTokenFromWCM [$TenantId]: $Message"
}

function Get-GraphAppTokenFromWCM {
    <#
    .SYNOPSIS
        Gets an app-only access token using credentials from WCM. Returns $null if not found or token request fails.
    .PARAMETER FailureVariable
        Optional. Name (string) of a variable in a parent scope to set with a short failure reason, e.g. -FailureVariable 'wcmErr' (quotes required  - not $wcmErr).
    .NOTES
        Use -Verbose for additional detail. Also sets script-level detail for Get-TenantDisplayNameFromWCM when token acquisition fails.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$TenantId,
        [Parameter(Mandatory = $false)][ValidateSet('EOA', 'ESR')][string]$Prefix = 'EOA',
        [Parameter(Mandatory = $false)][string]$FailureVariable
    )
    $script:_GraphAppTokenLastFailureMessage = $null
    $cred = Get-GraphAppCredentialFromWCM -TenantId $TenantId -Prefix $Prefix
    if (-not $cred) {
        $msg = "No app credentials found in WCM for tenant $TenantId (prefix $Prefix)."
        Write-Verbose "Get-GraphAppTokenFromWCM: $msg"
        $script:_GraphAppTokenLastFailureMessage = $msg
        _Report-GraphAppTokenFailure -FailureVariable $FailureVariable -TenantId $TenantId -Message $msg
        return $null
    }
    $tenantForUrl = ($cred.TenantId -replace '[\{\}]', '').Trim()
    if (-not $tenantForUrl) { $tenantForUrl = ($TenantId -replace '[\{\}]', '').Trim() }
    $tokenUrl = "https://login.microsoftonline.com/$tenantForUrl/oauth2/v2.0/token"
    $body = @{
        client_id     = $cred.ClientId
        client_secret = $cred.ClientSecret
        scope         = 'https://graph.microsoft.com/.default'
        grant_type    = 'client_credentials'
    }
    try {
        $resp = Invoke-RestMethod -Uri $tokenUrl -Method POST -Body $body -ContentType 'application/x-www-form-urlencoded' -ErrorAction Stop
        if (-not $resp.access_token) {
            $msg = 'Token endpoint returned no access_token (check app registration and tenant).'
            Write-Verbose "Get-GraphAppTokenFromWCM: $msg"
            $script:_GraphAppTokenLastFailureMessage = $msg
            _Report-GraphAppTokenFailure -FailureVariable $FailureVariable -TenantId $TenantId -Message $msg
            return $null
        }
        return $resp.access_token
    }
    catch {
        $detail = $_.Exception.Message
        if ($_.ErrorDetails.Message) {
            try {
                $j = $_.ErrorDetails.Message | ConvertFrom-Json -ErrorAction SilentlyContinue
                if ($j.error_description) { $detail = $j.error_description }
                elseif ($j.error) { $detail = $j.error }
            }
            catch {
                # JSON parse failed; keep $detail from Exception.Message
            }
        }
        $msg = "Token request failed: $detail"
        Write-Verbose "Get-GraphAppTokenFromWCM: $msg"
        $script:_GraphAppTokenLastFailureMessage = $msg
        _Report-GraphAppTokenFailure -FailureVariable $FailureVariable -TenantId $TenantId -Message $msg
        return $null
    }
}

function _ReadCredentialViaCredRead {
    param([string]$Target)
    if (-not $Target) { return $null }
    if (-not (_Ensure-CredReadNativeType)) { return $null }
    try {
        $userName = [string]::Empty
        $secret = [string]::Empty
        $ok = [EOACredRead.CredReadHelper]::TryRead($Target, [ref]$userName, [ref]$secret)
        if (-not $ok -or [string]::IsNullOrWhiteSpace($secret)) { return $null }
        return [pscustomobject]@{ UserName = $userName; CredentialBlob = $secret }
    } catch {
        Write-Warning "GraphAppCredential: CredRead failed for target '$Target': $($_.Exception.Message)"
        return $null
    }
}

function New-GraphAppCredentialsExportPayload {
    <#
    .SYNOPSIS
        Builds the encrypted .eoa-creds file body from WCM (does not write to disk).
    .OUTPUTS
        Hashtable with Count and Content (UTF-8 text of the export file).
    #>
    param(
        [Parameter(Mandatory = $true)][SecureString]$Password,
        [Parameter(Mandatory = $false)][ValidateSet('EOA', 'ESR')][string]$Prefix = 'EOA'
    )
    $ids = Get-WCMTenantIds -Prefix $Prefix
    if ($ids.Count -eq 0) {
        throw "No app credentials found in Windows Credential Manager for prefix $Prefix."
    }
    $creds = [System.Collections.ArrayList]::new()
    foreach ($tid in $ids) {
        $c = Get-GraphAppCredentialFromWCM -TenantId $tid -Prefix $Prefix
        if ($c) {
            $normTid = _Normalize-GraphAppTenantIdForWcm -TenantId ([string]$c.TenantId)
            if ($normTid -and $normTid -ne [string]$c.TenantId) {
                $c | Add-Member -NotePropertyName TenantId -NotePropertyValue $normTid -Force
            }
            $dn = _Get-StoredDisplayName -TenantId $tid -Prefix $Prefix
            # Always fill a missing label from Graph so Import on another PC gets names, not raw GUIDs.
            if (-not $dn) {
                $dn = Get-TenantDisplayNameFromWCM -TenantId $tid -Prefix $Prefix -ForceRefresh
                if (-not $dn) {
                    $alt = if ($Prefix -eq 'EOA') { 'ESR' } else { 'EOA' }
                    $dn = Get-TenantDisplayNameFromWCM -TenantId $tid -Prefix $alt -ForceRefresh
                }
            }
            if ($dn) { $c | Add-Member -NotePropertyName 'TenantDisplayName' -NotePropertyValue $dn -Force }
            $c | Add-Member -NotePropertyName 'WcmPrefix' -NotePropertyValue $Prefix -Force
            [void]$creds.Add($c)
        }
    }
    if ($creds.Count -eq 0) { throw "Could not read any credentials." }
    $namesInExport = 0
    foreach ($row in $creds) {
        $rdn = _Get-ImportedCredProperty -Object $row -Name 'TenantDisplayName'
        if (-not [string]::IsNullOrWhiteSpace([string]$rdn)) { $namesInExport++ }
    }
    if ($namesInExport -eq 0) {
        Write-Warning "Export: no tenant display names will be in this file. Import on another PC will show GUIDs until names exist in WCM there. Fix: check 'Embed tenant display names' in the app, or run Register-GraphAppTenantDisplayNamesInWCM on this PC, then export again."
    }
    # -Depth ensures TenantDisplayName and long secrets serialize reliably; -EnumsAsStrings not needed
    $json = @($creds) | ConvertTo-Json -Compress -Depth 8
    $pwdBytes = _Get-SecureStringAsPlainForKey -SecureString $Password
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $key = $sha.ComputeHash($pwdBytes)[0..31]
        if ($pwdBytes) { [Array]::Clear($pwdBytes, 0, $pwdBytes.Length) }
    }
    finally {
        $sha.Dispose()
    }
    $secure = ConvertTo-SecureString $json -AsPlainText -Force
    $encrypted = $secure | ConvertFrom-SecureString -Key $key
    if ($key) { [Array]::Clear($key, 0, $key.Length) }
    return @{
        Count   = $creds.Count
        Content = "EOA-CREDS-1`n$encrypted"
    }
}

function Export-GraphAppCredentialsToFile {
    <#
    .SYNOPSIS
        Exports all Graph app credentials from WCM to an encrypted file.
    .PARAMETER Path
        Output file path (e.g. .eoa-creds). Will be overwritten. Must be a file path, not a folder.
    .PARAMETER Password
        SecureString password for encryption. Required for security.
    .PARAMETER ResolveMissingDisplayNamesFromGraph
        When WCM has no *-DisplayName entry for a tenant, resolve display name via Graph and embed TenantDisplayName
        in the file so Import recreates friendly labels on PCs where Graph lookup fails.
    #>
    param(
        [Parameter(Mandatory=$true)][string]$Path,
        [Parameter(Mandatory=$true)][SecureString]$Password,
        [Parameter(Mandatory=$false)][ValidateSet('EOA', 'ESR')][string]$Prefix = 'EOA',
        [Parameter(Mandatory=$false)]
        [switch]$ResolveMissingDisplayNamesFromGraph
    )
    if ([string]::IsNullOrWhiteSpace($Path)) { throw 'Missing export path.' }
    $fullPath = [System.IO.Path]::GetFullPath($Path)
    if (Test-Path -LiteralPath $fullPath -PathType Container) {
        throw "Export path is a folder, not a file: $fullPath. Choose a file such as $(Join-Path $fullPath 'GraphAppCredentials.eoa-creds')."
    }
    $parent = [System.IO.Path]::GetDirectoryName($fullPath)
    if ($parent -and -not (Test-Path -LiteralPath $parent -PathType Container)) {
        throw "Export folder does not exist: $parent"
    }
    $payload = New-GraphAppCredentialsExportPayload -Password $Password -Prefix $Prefix
    [System.IO.File]::WriteAllText($fullPath, [string]$payload.Content, [System.Text.Encoding]::UTF8)
    return [int]$payload.Count
}

function Get-GraphAppCredentialEncryptedFileSummary {
    <#
    .SYNOPSIS
        Decrypts an .eoa-creds export and reports how many rows include TenantDisplayName (does not print secrets).
    .DESCRIPTION
        Run on the export PC before copying the file, or on the import PC to verify the file before Import-GraphAppCredentialsFromFile.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][SecureString]$Password
    )
    if (-not (Test-Path $Path)) { throw "File not found: $Path" }
    $content = [System.IO.File]::ReadAllText($Path, [System.Text.Encoding]::UTF8)
    if ($content -notmatch '^EOA-CREDS-1\r?\n(.+)$') { throw "Invalid file format (expected EOA-CREDS-1 header)." }
    $encrypted = $Matches[1]
    $pwdBytes = _Get-SecureStringAsPlainForKey -SecureString $Password
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $key = $sha.ComputeHash($pwdBytes)[0..31]
        # Zero password bytes after use
        if ($pwdBytes) { [Array]::Clear($pwdBytes, 0, $pwdBytes.Length) }
    }
    finally {
        $sha.Dispose()
    }
    $secure = $encrypted | ConvertTo-SecureString -Key $key
    # Zero key after use
    if ($key) { [Array]::Clear($key, 0, $key.Length) }
    $bstr = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($secure)
    try {
        $json = [System.Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr)
    }
    finally {
        [System.Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr)
    }
    $creds = $json | ConvertFrom-Json
    if (-not $creds) {
        return [pscustomobject]@{
            TotalCredentials          = 0
            WithTenantDisplayName     = 0
            WithoutTenantDisplayName  = 0
            SampleTenantIds           = @()
        }
    }
    if ($creds -isnot [Array]) { $creds = @($creds) }
    $withDn = 0
    $sampleTids = [System.Collections.Generic.List[string]]::new()
    foreach ($row in $creds) {
        $tid = [string](_Get-ImportedCredProperty -Object $row -Name 'TenantId')
        $dn = _Get-ImportedCredProperty -Object $row -Name 'TenantDisplayName'
        if ($sampleTids.Count -lt 8 -and -not [string]::IsNullOrWhiteSpace($tid)) { [void]$sampleTids.Add($tid) }
        if (-not [string]::IsNullOrWhiteSpace([string]$dn)) { $withDn++ }
    }
    return [pscustomobject]@{
        TotalCredentials          = $creds.Count
        WithTenantDisplayName     = $withDn
        WithoutTenantDisplayName  = ($creds.Count - $withDn)
        SampleTenantIds           = @($sampleTids)
    }
}

function Import-GraphAppCredentialsFromFile {
    <#
    .SYNOPSIS
        Imports Graph app credentials from an encrypted file into WCM.
    .PARAMETER Path
        Input file path (e.g. .eoa-creds).
    .PARAMETER Password
        SecureString password used when the file was exported.
    .OUTPUTS
        Number of credentials imported.
    #>
    param(
        [Parameter(Mandatory=$false)][string]$Path,
        [Parameter(Mandatory=$false)][string]$FileText,
        [Parameter(Mandatory=$true)][SecureString]$Password
    )
    if (-not [string]::IsNullOrWhiteSpace($FileText)) {
        $content = $FileText
    }
    elseif (-not [string]::IsNullOrWhiteSpace($Path)) {
        if (-not (Test-Path -LiteralPath $Path)) { throw "File not found: $Path" }
        $content = [System.IO.File]::ReadAllText($Path, [System.Text.Encoding]::UTF8)
    }
    else {
        throw 'Choose an .eoa-creds file.'
    }
    if ($content -notmatch '(?s)^EOA-CREDS-1\r?\n(.+?)\s*$') { throw "Invalid file format. File must be exported by this tool." }
    $encrypted = $Matches[1]
    $pwdBytes = _Get-SecureStringAsPlainForKey -SecureString $Password
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $key = $sha.ComputeHash($pwdBytes)[0..31]
        # Zero password bytes after use
        if ($pwdBytes) { [Array]::Clear($pwdBytes, 0, $pwdBytes.Length) }
    }
    finally {
        $sha.Dispose()
    }
    try {
        $secure = $encrypted | ConvertTo-SecureString -Key $key
        # Zero key after use
        if ($key) { [Array]::Clear($key, 0, $key.Length) }
        $bstr = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($secure)
        $json = [System.Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr)
        [System.Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr)
    } catch {
        # Zero key on error path
        if ($key) { [Array]::Clear($key, 0, $key.Length) }
        throw "Decryption failed. Wrong password, or the file was altered. On Linux runners, password keying must use PtrToStringBSTR (not Auto)."
    }
    $creds = $json | ConvertFrom-Json
    if (-not $creds) { throw 'No credentials were imported.' }
    if ($creds -isnot [Array]) { $creds = @($creds) }
    $withDisplayName = 0
    foreach ($ic in $creds) {
        $dnProbe = _Get-ImportedCredProperty -Object $ic -Name 'TenantDisplayName'
        if (-not [string]::IsNullOrWhiteSpace([string]$dnProbe)) { $withDisplayName++ }
    }
    if ($withDisplayName -eq 0 -and $creds.Count -gt 0) {
        Write-Warning "Import: no TenantDisplayName fields in this file  - export on a PC with 'Embed tenant display names' checked (or run Register-GraphAppTenantDisplayNamesInWCM before export). Dropdowns may show GUIDs until names are stored."
    }
    $count = 0
    $failures = [System.Collections.Generic.List[string]]::new()
    foreach ($c in $creds) {
        $tid = [string](_Get-ImportedCredProperty -Object $c -Name 'TenantId')
        $cid = [string](_Get-ImportedCredProperty -Object $c -Name 'ClientId')
        $secret = [string](_Get-ImportedCredProperty -Object $c -Name 'ClientSecret')
        if ([string]::IsNullOrWhiteSpace($tid) -or [string]::IsNullOrWhiteSpace($cid) -or [string]::IsNullOrWhiteSpace($secret)) { continue }
        $tid = _Normalize-GraphAppTenantIdForWcm -TenantId $tid
        $displayName = _Get-ImportedCredProperty -Object $c -Name 'TenantDisplayName'
        if ($null -ne $displayName -and $displayName -isnot [string]) { $displayName = "$displayName" }
        if ([string]::IsNullOrWhiteSpace([string]$displayName)) { $displayName = $null }
        else { $displayName = $displayName.Trim() }
        $wcmPfx = _Get-ImportedCredProperty -Object $c -Name 'WcmPrefix'
        $savePrefix = if ([string]$wcmPfx -eq 'ESR') { 'ESR' } else { 'EOA' }
        try {
            Save-GraphAppCredentialToWCM -TenantId $tid -ClientId $cid -ClientSecret $secret -TenantDisplayName $displayName -Prefix $savePrefix
            $count++
        } catch { [void]$failures.Add("Failed to import ${tid}: $($_.Exception.Message)") }
    }
    if ($count -eq 0) {
        if ($failures.Count -gt 0) { throw ($failures -join ' ') }
        throw 'No credentials were imported.'
    }
    return $count
}

function Show-ClearLocalGraphWcmPicker {
    <#
    .SYNOPSIS
        UI: pick stored EOA Graph app credential(s) to remove from Windows Credential Manager only (Entra unchanged).
    .OUTPUTS
        Number of tenant/orphan entries cleared.
    #>
    try {
        Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop
    } catch {
        Write-Warning "Show-ClearLocalGraphWcmPicker: System.Windows.Forms not available: $($_.Exception.Message)"
        return 0
    }
    $rowList = [System.Collections.ArrayList]::new()
    foreach ($pfx in @('EOA', 'ESR')) {
        foreach ($t in @(Get-WCMTenantListWithNames -Prefix $pfx -SkipGraphLookup)) {
            $label = if ($t.DisplayName) { $t.DisplayText } else { "$($t.TenantId)  (tenant ID - display name unknown)" }
            [void]$rowList.Add([pscustomobject]@{ DisplayText = $label; Kind = 'Tenant'; TenantId = $t.TenantId; WcmPrefix = $pfx; OrphanTarget = [string]$null })
        }
    }
    foreach ($pfx in @('EOA', 'ESR')) {
        foreach ($o in @(Get-WCMUnrecognizedGraphAppTargets -Prefix $pfx)) {
            [void]$rowList.Add([pscustomobject]@{ DisplayText = "Unrecognized WCM target ($pfx): $o"; Kind = 'Orphan'; TenantId = [string]$null; WcmPrefix = $pfx; OrphanTarget = $o })
        }
    }
    if ($rowList.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show(
            "No Graph app credentials (EOA/ESR) found in Windows Credential Manager.",
            "Clear local credentials",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information
        )
        return 0
    }
    $sorted = @($rowList | Sort-Object -Property DisplayText)
    $selForm = New-Object System.Windows.Forms.Form
    $selForm.Text = "Clear local credentials (this PC only)"
    $selForm.Size = New-Object System.Drawing.Size(520, 400)
    $selForm.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
    $selForm.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Text = "Removes entries from Windows Credential Manager only.`r`nDoes NOT delete app registrations in Entra ID.`r`n`r`nSelect one or more rows (tenant ID shown even when the name is unknown):"
    $lbl.Location = New-Object System.Drawing.Point(10, 10)
    $lbl.Size = New-Object System.Drawing.Size(490, 70)
    $clb = New-Object System.Windows.Forms.CheckedListBox
    $clb.Location = New-Object System.Drawing.Point(10, 85)
    $clb.Size = New-Object System.Drawing.Size(490, 220)
    $clb.CheckOnClick = $true
    foreach ($r in $sorted) { [void]$clb.Items.Add($r.DisplayText, $false) }
    $btnOk = New-Object System.Windows.Forms.Button
    $btnOk.Text = "Remove selected"
    $btnOk.Location = New-Object System.Drawing.Point(200, 315)
    $btnOk.Size = New-Object System.Drawing.Size(140, 28)
    $btnOk.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = "Cancel"
    $btnCancel.Location = New-Object System.Drawing.Point(350, 315)
    $btnCancel.Size = New-Object System.Drawing.Size(100, 28)
    $btnCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $selForm.AcceptButton = $btnOk
    $selForm.CancelButton = $btnCancel
    $selForm.Controls.AddRange(@($lbl, $clb, $btnOk, $btnCancel))
    if ($selForm.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) { return 0 }
    $picked = @()
    for ($i = 0; $i -lt $clb.Items.Count; $i++) {
        if ($clb.GetItemChecked($i)) { $picked += $sorted[$i] }
    }
    if ($picked.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show("No rows selected.", "Clear local credentials", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
        return 0
    }
    $confirm = [System.Windows.Forms.MessageBox]::Show(
        "Remove $($picked.Count) stored credential entry/entries from this PC only?`n`nEntra app registrations will NOT be changed.",
        "Confirm",
        [System.Windows.Forms.MessageBoxButtons]::YesNo,
        [System.Windows.Forms.MessageBoxIcon]::Warning
    )
    if ($confirm -ne [System.Windows.Forms.DialogResult]::Yes) { return 0 }
    $removed = 0
    foreach ($p in $picked) {
        if ($p.Kind -eq 'Tenant' -and $p.TenantId) {
            $pfx = if ($p.WcmPrefix -eq 'ESR') { 'ESR' } else { 'EOA' }
            Remove-GraphAppCredentialsLocalOnly -TenantId @($p.TenantId) -Prefix $pfx
            $removed++
        }
        elseif ($p.Kind -eq 'Orphan' -and $p.OrphanTarget) {
            Remove-WCMGraphCredentialTarget -TargetName $p.OrphanTarget
            $removed++
        }
    }
    [System.Windows.Forms.MessageBox]::Show(
        "Removed $removed local credential entry/entries from Windows Credential Manager.",
        "Clear local credentials",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Information
    )
    return $removed
}

function Invoke-GraphAppCreateWithWcmSave {
    <#
    .SYNOPSIS
        Runs Start-NewGraphInboxRulesApp.ps1 (-SaveToWCM, or -UpdateExisting) in the same PowerShell host family as the caller.
    .OUTPUTS
        PSCustomObject with ExitCode, Result, LogPath
    #>
    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,

        [Parameter(Mandatory = $false)]
        [string]$TenantId,

        [Parameter(Mandatory = $false)]
        [string]$JobId,

        [switch]$UpdateExisting,

        [switch]$ReplaceExisting,

        [string]$LoginHint,

        [switch]$NoWait
    )
    $launcherPath = Join-Path $ProjectRoot 'Start-NewGraphInboxRulesApp.ps1'
    if (-not (Test-Path -LiteralPath $launcherPath)) {
        throw "Script not found: $launcherPath"
    }
    # Same executable as the GUI (pwsh when you launch from pwsh). Do not switch to Windows PowerShell 5.1:
    # -NoProfile there hides Microsoft.Graph modules installed for pwsh.
    $psExe = (Get-Process -Id $PID -ErrorAction Stop).Path
    $jobToken = $null
    if (-not [string]::IsNullOrWhiteSpace($JobId) -and $JobId -match '^[0-9a-fA-F]{8}(?:-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}$') {
        $jobToken = $JobId.ToLowerInvariant()
    }
    if ($jobToken) {
        $resultPath = Join-Path $env:TEMP "EOA-GraphAppCreate-$jobToken-result.json"
        $logPath = Join-Path $env:TEMP "EOA-GraphAppCreate-$jobToken-last.log"
    } else {
        $resultPath = Join-Path $env:TEMP 'EOA-GraphAppCreate-result.json'
        $logPath = Join-Path $env:TEMP 'EOA-GraphAppCreate-last.log'
    }
    $devicePath = if ($logPath) { $logPath -replace '-last\.log$','-device.json' } else { $null }
    foreach ($p in @($resultPath, $logPath, "${logPath}.err", $devicePath)) {
        if ($p -and (Test-Path -LiteralPath $p)) {
            Remove-Item -LiteralPath $p -Force -ErrorAction SilentlyContinue
        }
    }
    $argList = [System.Collections.ArrayList]@(
        '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $launcherPath
    )
    if ($UpdateExisting) {
        [void]$argList.Add('-UpdateExisting')
    } else {
        [void]$argList.Add('-SaveToWCM')
        if ($ReplaceExisting) { [void]$argList.Add('-ReplaceExisting') }
    }
    if (-not [string]::IsNullOrWhiteSpace($TenantId)) {
        $tid = $TenantId.Trim()
        [void]$argList.Add('-TenantId')
        [void]$argList.Add($tid)
    }
    if ($LoginHint -and $LoginHint -match '@') {
        [void]$argList.Add('-LoginHint')
        [void]$argList.Add($LoginHint.Trim())
    }
    $onWindows = [System.Runtime.InteropServices.RuntimeInformation]::IsOSPlatform([System.Runtime.InteropServices.OSPlatform]::Windows)
    $prevAuto = $env:EOA_GRAPH_APP_AUTOCONFIRM
    $prevDevice = $env:EOA_GRAPH_APP_DEVICE_FILE
    $userCode = $null
    $verificationUri = $null
    if (-not $onWindows) {
        [void]$argList.Add('-UseDeviceCode')
        $env:EOA_GRAPH_APP_AUTOCONFIRM = '1'
        $audience = if (-not [string]::IsNullOrWhiteSpace($TenantId)) { $TenantId.Trim() } else { 'organizations' }
        $scope = 'https://graph.microsoft.com/Application.ReadWrite.All https://graph.microsoft.com/AppRoleAssignment.ReadWrite.All https://graph.microsoft.com/Organization.Read.All offline_access openid profile'
        $dc = Invoke-RestMethod -Method POST -Uri "https://login.microsoftonline.com/$audience/oauth2/v2.0/devicecode" -ContentType 'application/x-www-form-urlencoded' -Body @{
            client_id = '14d82eec-204b-4c2f-b7e8-296a70dab67e'
            scope     = $scope
        }
        $userCode = [string]$dc.user_code
        $verificationUri = if ($dc.verification_uri) { [string]$dc.verification_uri } else { 'https://login.microsoft.com/device' }
        $deviceDoc = @{
            user_code         = $userCode
            verification_uri  = $verificationUri
            device_code       = [string]$dc.device_code
            interval          = [int]$dc.interval
            expires_in        = [int]$dc.expires_in
            audience          = $audience
        } | ConvertTo-Json -Compress
        [System.IO.File]::WriteAllText($devicePath, $deviceDoc)
        $env:EOA_GRAPH_APP_DEVICE_FILE = $devicePath
    }
    # Interactive console required for browser sign-in and Read-Host (Y/n). Redirecting stdout breaks both.
    $prevJobEnv = $env:EOA_GRAPH_APP_JOB_ID
    if ($jobToken) { $env:EOA_GRAPH_APP_JOB_ID = $jobToken } else { Remove-Item Env:EOA_GRAPH_APP_JOB_ID -ErrorAction SilentlyContinue }
    try {
        $startParams = @{
            FilePath         = $psExe
            ArgumentList     = [string[]]$argList
            PassThru         = $true
            WorkingDirectory = $ProjectRoot
        }
        if (-not $NoWait) { $startParams.Wait = $true }
        $proc = Start-Process @startParams
    } finally {
        if ($null -ne $prevJobEnv -and $prevJobEnv -ne '') {
            $env:EOA_GRAPH_APP_JOB_ID = $prevJobEnv
        } else {
            Remove-Item Env:EOA_GRAPH_APP_JOB_ID -ErrorAction SilentlyContinue
        }
        if ($null -ne $prevAuto -and $prevAuto -ne '') {
            $env:EOA_GRAPH_APP_AUTOCONFIRM = $prevAuto
        } else {
            Remove-Item Env:EOA_GRAPH_APP_AUTOCONFIRM -ErrorAction SilentlyContinue
        }
        if ($null -ne $prevDevice -and $prevDevice -ne '') {
            $env:EOA_GRAPH_APP_DEVICE_FILE = $prevDevice
        } else {
            Remove-Item Env:EOA_GRAPH_APP_DEVICE_FILE -ErrorAction SilentlyContinue
        }
    }
    if ($NoWait) {
        return [pscustomobject]@{
            Started         = $true
            ProcessId       = $proc.Id
            Process         = $proc
            ResultPath      = $resultPath
            LogPath         = $logPath
            ExitCode        = $null
            Result          = $null
            UserCode        = $userCode
            VerificationUri = $verificationUri
        }
    }
    $result = $null
    if (Test-Path -LiteralPath $resultPath) {
        try {
            $result = Get-Content -LiteralPath $resultPath -Raw -ErrorAction Stop | ConvertFrom-Json
        } catch { }
    }
    return [pscustomobject]@{
        ExitCode = $proc.ExitCode
        Result   = $result
        LogPath  = $logPath
    }
}

function Show-GraphAppCreateResultMessage {
    <#
    .SYNOPSIS
        MessageBox text for Invoke-GraphAppCreateWithWcmSave outcome (Information vs Warning).
    #>
    param(
        [Parameter(Mandatory = $true)]
        $CreateOutcome
    )
    try { Add-Type -AssemblyName System.Windows.Forms -ErrorAction SilentlyContinue } catch { }
    $r = $CreateOutcome.Result
    if ($CreateOutcome.ExitCode -eq 0 -and $r -and $r.WcmSaved) {
        $dn = if ($r.TenantDisplayName) { $r.TenantDisplayName } else { $r.TenantId }
        return @{
            Text = "App created and saved to Windows Credential Manager for:`n$dn`n($($r.TenantId))`n`nSelect this tenant in App reg tenant, then run Graph Auth."
            Title = 'Create Graph App'
            Icon  = [System.Windows.Forms.MessageBoxIcon]::Information
        }
    }
    $detailParts = [System.Collections.Generic.List[string]]::new()
    if ($r -and $r.ScriptError) { [void]$detailParts.Add([string]$r.ScriptError) }
    elseif ($r -and $r.WcmError) { [void]$detailParts.Add([string]$r.WcmError) }
    elseif ($CreateOutcome.ExitCode -eq 2) { [void]$detailParts.Add('Credential Manager save failed or could not be verified.') }
    elseif ($CreateOutcome.ExitCode -eq -1073741510) {
        [void]$detailParts.Add('The Create Graph App console was closed or cancelled before the script finished.')
        [void]$detailParts.Add('Sign in to the correct tenant in the browser, then type Y at "Is this the correct tenant?" and complete any replace (y/n) prompts.')
    }
    else { [void]$detailParts.Add("Script exit code $($CreateOutcome.ExitCode).") }
    $logPath = $CreateOutcome.LogPath
    if ($logPath -and (Test-Path -LiteralPath $logPath)) {
        try {
            $tail = @(Get-Content -LiteralPath $logPath -Tail 6 -ErrorAction SilentlyContinue)
            if ($tail.Count -gt 0) {
                [void]$detailParts.Add('')
                [void]$detailParts.Add('Last output:')
                [void]$detailParts.Add(($tail -join "`n"))
            }
        } catch { }
    }
    $detail = $detailParts -join "`n"
    $tid = if ($r -and $r.TenantId) { "`nTenant: $($r.TenantId)" } else { '' }
    $title = if ($CreateOutcome.ExitCode -eq 2) { 'Create Graph App - WCM save failed' } else { 'Create Graph App failed' }
    $intro = if ($CreateOutcome.ExitCode -eq 2) {
        "The Entra app may exist, but credentials were NOT stored in Windows Credential Manager on this PC.$tid"
    } else {
        "Create Graph App did not finish successfully.$tid"
    }
    return @{
        Text  = "$intro`n`n$detail`n`nIf Graph module errors persist, in pwsh run:`n  Update-Module Microsoft.Graph* -Scope CurrentUser -Force`n  (or: Install-Module Microsoft.Graph -Scope CurrentUser -Force)"
        Title = $title
        Icon  = [System.Windows.Forms.MessageBoxIcon]::Warning
    }
}

function Connect-MgGraphWithWcmApp {
    <#
    .SYNOPSIS
        Connects to Microsoft Graph using app-only client secret credentials from WCM.
    .NOTES
        Prefer this over Connect-MgGraph -AccessToken; UserProvidedTokenCredential is broken in some Graph module versions.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$TenantId,
        [Parameter(Mandatory = $false)]
        [ValidateSet('EOA', 'ESR')]
        [string]$Prefix = 'EOA'
    )
    if (-not (Get-Command Connect-MgGraph -ErrorAction SilentlyContinue)) {
        Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
    }
    $cred = Get-GraphAppCredentialFromWCM -TenantId $TenantId -Prefix $Prefix
    if (-not $cred) {
        throw "No Graph app credentials in Windows Credential Manager for tenant $TenantId (prefix $Prefix)."
    }
    $tenantGuid = ($cred.TenantId -replace '[\{\}]', '').Trim()
    if (-not $tenantGuid) { $tenantGuid = ($TenantId -replace '[\{\}]', '').Trim() }
    $sec = ConvertTo-SecureString $cred.ClientSecret -AsPlainText -Force
    $clientCred = New-Object System.Management.Automation.PSCredential($cred.ClientId, $sec)
    $connectParams = @{
        TenantId               = $tenantGuid
        ClientSecretCredential = $clientCred
        NoWelcome              = $true
        ErrorAction            = 'Stop'
    }
    Connect-MgGraph @connectParams | Out-Null
}

function Search-GraphUsersWithWcm {
    <#
    .SYNOPSIS
        Searches Graph users using app-only WCM token and REST (no Connect-MgGraph / Get-MgUser).
    .OUTPUTS
        @(@{ UserPrincipalName; DisplayName }, ...)
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$TenantId,
        [Parameter(Mandatory = $true)]
        [string[]]$SearchTerms,
        [Parameter(Mandatory = $false)]
        [ValidateSet('EOA', 'ESR')]
        [string]$Prefix = 'EOA',
        [Parameter(Mandatory = $false)]
        [string]$AccessToken
    )

    $token = $AccessToken
    if ([string]::IsNullOrWhiteSpace($token)) {
        $token = Get-GraphAppTokenFromWCM -TenantId $TenantId -Prefix $Prefix
    }
    if ([string]::IsNullOrWhiteSpace($token)) {
        throw "Could not obtain Graph app-only token for tenant $TenantId."
    }

    $baseHeaders = @{
        Authorization = "Bearer $token"
        Accept        = 'application/json'
    }
    $allUsers = [System.Collections.ArrayList]::new()
    $seen = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)

    foreach ($searchTerm in $SearchTerms) {
        $term = $searchTerm.Trim()
        if ([string]::IsNullOrWhiteSpace($term)) { continue }

        Write-Host "  Searching for users matching: '$term'" -ForegroundColor Gray
        $batch = @()

        if ($term -match '@') {
            try {
                $enc = [Uri]::EscapeDataString($term)
                $u = Invoke-RestMethod -Uri "https://graph.microsoft.com/v1.0/users/$enc`?$select=userPrincipalName,displayName,id" -Headers $baseHeaders -Method GET -ErrorAction Stop
                if ($u -and $u.userPrincipalName) { $batch = @($u); Write-Host '    Found via direct UPN lookup' -ForegroundColor Gray }
            } catch {
                Write-Host "    Direct UPN lookup failed: $($_.Exception.Message)" -ForegroundColor DarkGray
            }
        }

        if ($batch.Count -eq 0) {
            $escaped = $term.Replace("'", "''")
            $filterAttempts = @(
                "startswith(displayName,'$escaped') or startswith(userPrincipalName,'$escaped')",
                "contains(displayName,'$escaped') or contains(userPrincipalName,'$escaped')"
            )
            foreach ($filter in $filterAttempts) {
                if ($batch.Count -gt 0) { break }
                try {
                    $uri = 'https://graph.microsoft.com/v1.0/users?$filter=' + [Uri]::EscapeDataString($filter) + '&$select=userPrincipalName,displayName,id&$top=50'
                    $headers = @{
                        Authorization    = $baseHeaders.Authorization
                        Accept           = $baseHeaders.Accept
                        ConsistencyLevel = 'eventual'
                    }
                    $resp = Invoke-RestMethod -Uri $uri -Headers $headers -Method GET -ErrorAction Stop
                    if ($resp.value -and $resp.value.Count -gt 0) {
                        $batch = @($resp.value)
                        Write-Host "    Found $($batch.Count) user(s) via Graph REST filter" -ForegroundColor Gray
                    }
                } catch {
                    Write-Host "    Graph REST filter failed: $($_.Exception.Message)" -ForegroundColor DarkGray
                }
            }
        }

        foreach ($u in $batch) {
            $upn = [string]$u.userPrincipalName
            if (-not [string]::IsNullOrWhiteSpace($upn) -and $seen.Add($upn)) {
                [void]$allUsers.Add([pscustomobject]@{
                        UserPrincipalName = $upn
                        DisplayName       = [string]$u.displayName
                    })
            }
        }
    }

    return @($allUsers)
}

function Show-GraphAppCredentialSaveFileDialog {
    <#
    .SYNOPSIS
        Windows Save File dialog for .eoa-creds export (STA-safe for web-runner HTTP threads).
    .OUTPUTS
        Selected full path, or $null if the user cancels / dialog unavailable.
    #>
    [CmdletBinding()]
    param(
        [string]$DefaultFileName = 'GraphAppCredentials.eoa-creds',
        [string]$InitialDirectory = ''
    )

    $onWindows = [System.Runtime.InteropServices.RuntimeInformation]::IsOSPlatform([System.Runtime.InteropServices.OSPlatform]::Windows)
    if (-not $onWindows) {
        throw 'Save file dialog requires Windows.'
    }

    $dialogScript = {
        param([string]$DefaultFileName, [string]$InitialDirectory)
        Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop
        try { [System.Windows.Forms.Application]::EnableVisualStyles() } catch { }
        $owner = New-Object System.Windows.Forms.Form
        $owner.TopMost = $true
        $owner.ShowInTaskbar = $false
        $owner.WindowState = [System.Windows.Forms.FormWindowState]::Minimized
        $owner.Opacity = 0
        [void]$owner.Show()
        try {
            $sfd = New-Object System.Windows.Forms.SaveFileDialog
            $sfd.Title = 'Export Graph app credentials'
            $sfd.Filter = 'EOA Credentials (*.eoa-creds)|*.eoa-creds|All files (*.*)|*.*'
            $sfd.DefaultExt = 'eoa-creds'
            $sfd.AddExtension = $true
            $sfd.OverwritePrompt = $true
            $sfd.CheckPathExists = $true
            $sfd.FileName = if ([string]::IsNullOrWhiteSpace($DefaultFileName)) { 'GraphAppCredentials.eoa-creds' } else { $DefaultFileName }
            if ($InitialDirectory -and (Test-Path -LiteralPath $InitialDirectory)) {
                $sfd.InitialDirectory = $InitialDirectory
            } else {
                try {
                    $downloads = Join-Path ([Environment]::GetFolderPath('UserProfile')) 'Downloads'
                    if ($downloads -and (Test-Path -LiteralPath $downloads)) {
                        $sfd.InitialDirectory = $downloads
                    } else {
                        $docs = [Environment]::GetFolderPath('MyDocuments')
                        if ($docs) { $sfd.InitialDirectory = $docs }
                    }
                } catch { }
            }
            $result = $sfd.ShowDialog($owner)
            if ($result -eq [System.Windows.Forms.DialogResult]::OK -and -not [string]::IsNullOrWhiteSpace($sfd.FileName)) {
                return [string]$sfd.FileName
            }
            return $null
        } finally {
            try { $owner.Close() } catch { }
            try { $owner.Dispose() } catch { }
        }
    }

    $isSta = ([System.Threading.Thread]::CurrentThread.GetApartmentState() -eq [System.Threading.ApartmentState]::STA)
    if ($isSta) {
        return & $dialogScript $DefaultFileName $InitialDirectory
    }

    $rs = [System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspace()
    $rs.ApartmentState = [System.Threading.ApartmentState]::STA
    $rs.ThreadOptions = [System.Management.Automation.Runspaces.PSThreadOptions]::ReuseThread
    $rs.Open()
    try {
        $ps = [PowerShell]::Create()
        $ps.Runspace = $rs
        [void]$ps.AddScript($dialogScript.ToString()).AddArgument($DefaultFileName).AddArgument($InitialDirectory)
        $out = $ps.Invoke()
        if ($ps.HadErrors) {
            $err = @($ps.Streams.Error | ForEach-Object { $_.ToString() }) -join '; '
            throw "Save dialog failed: $err"
        }
        if ($null -eq $out -or $out.Count -eq 0) { return $null }
        $picked = [string]$out[0]
        if ([string]::IsNullOrWhiteSpace($picked)) { return $null }
        return $picked
    } finally {
        try { $rs.Close() } catch { }
        try { $rs.Dispose() } catch { }
    }
}

function Get-RiverRunInvestigatorExpectedAppRoles {
    <#
    .SYNOPSIS
        Canonical Microsoft Graph application roles for River Run Security Investigator.
    .OUTPUTS
        Objects with Id, Name, Impact (what fails or is limited without the role).
    #>
    @(
        [pscustomobject]@{ Id = '810c84a8-4a9e-49e6-bf7d-12d183f40d01'; Name = 'Mail.Read'; Impact = 'Inbox rules via Graph' }
        [pscustomobject]@{ Id = '89b20d8a-76e2-4057-867b-9961f800b9a4'; Name = 'ExchangeMessageTrace.Read.All'; Impact = 'Graph message trace' }
        [pscustomobject]@{ Id = '40f97065-369a-49f4-947c-6a255697ae91'; Name = 'MailboxSettings.Read'; Impact = 'Mailbox settings / auto-reply' }
        [pscustomobject]@{ Id = 'df021288-bdef-4463-88db-98f22de89214'; Name = 'User.Read.All'; Impact = 'User lookups' }
        [pscustomobject]@{ Id = 'b0afded3-3588-46d8-8b3d-9842eff778da'; Name = 'AuditLog.Read.All'; Impact = 'Sign-in and directory audit logs' }
        [pscustomobject]@{ Id = '7ab1d382-f21e-4acd-a863-ba3e13f7da61'; Name = 'Directory.Read.All'; Impact = 'Directory reads' }
        [pscustomobject]@{ Id = '498476ce-e0fe-48b0-b801-37ba7e2685c6'; Name = 'Organization.Read.All'; Impact = 'Tenant display name' }
        [pscustomobject]@{ Id = '246dd0d5-5bd0-4def-940b-0421030a5b68'; Name = 'Policy.Read.All'; Impact = 'Conditional Access read' }
        [pscustomobject]@{ Id = '01c0a623-fc9b-48e9-b794-0756f8e8f067'; Name = 'Policy.ReadWrite.ConditionalAccess'; Impact = 'Conditional Access write / CA Manager' }
        [pscustomobject]@{ Id = '9a5d68dd-52b0-4cc2-bd40-abcf44ac3a30'; Name = 'Application.Read.All'; Impact = 'App registrations report' }
        [pscustomobject]@{ Id = '1bfefb4e-e0b5-418b-a88f-73c46d2cc8e9'; Name = 'Application.ReadWrite.All'; Impact = 'App write, secret rotate, delete apps' }
        [pscustomobject]@{ Id = '06b708a9-e830-4db3-a914-8e69da51d44f'; Name = 'AppRoleAssignment.ReadWrite.All'; Impact = 'Admin consent / scope self-heal' }
        [pscustomobject]@{ Id = '230c1aed-a721-4c5d-9cb4-a90514e508ef'; Name = 'Reports.Read.All'; Impact = 'SPO/OD/Teams activity reports' }
        [pscustomobject]@{ Id = '332a536c-c7ef-4017-ab91-336970924f0d'; Name = 'Sites.Read.All'; Impact = 'Sharing links' }
        [pscustomobject]@{ Id = 'bf394140-e372-4bf9-a898-299cfc7564e5'; Name = 'SecurityEvents.Read.All'; Impact = 'Security events' }
        [pscustomobject]@{ Id = '472e4a4d-bb4a-4026-98d1-0b0d74cb74a5'; Name = 'SecurityAlert.Read.All'; Impact = 'Defender alerts' }
        [pscustomobject]@{ Id = '45cc0394-e837-488b-a098-1918f48d186c'; Name = 'SecurityIncident.Read.All'; Impact = 'Defender incidents' }
        [pscustomobject]@{ Id = '38d9df27-64da-44fd-b7c5-a6fbac20248f'; Name = 'UserAuthenticationMethod.Read.All'; Impact = 'MFA coverage read' }
        [pscustomobject]@{ Id = '50483e42-d915-4231-9639-7fdb7fd190e5'; Name = 'UserAuthenticationMethod.ReadWrite.All'; Impact = 'Containment: delete MFA methods' }
        [pscustomobject]@{ Id = '1138cb37-bd11-4084-a2b7-9f71582aeddb'; Name = 'Device.ReadWrite.All'; Impact = 'Containment: delete Entra devices' }
        [pscustomobject]@{ Id = '77f3a031-c388-4f99-b373-dc68676a979e'; Name = 'User.RevokeSessions.All'; Impact = 'Containment: revoke sessions / quick lock' }
        [pscustomobject]@{ Id = '3011c876-62b7-4ada-afa2-506cbbecc68c'; Name = 'User.EnableDisableAccount.All'; Impact = 'Containment: block / unblock' }
        [pscustomobject]@{ Id = 'cc117bb9-00cf-4eb8-b580-ea2a878fe8f7'; Name = 'User-PasswordProfile.ReadWrite.All'; Impact = 'Containment: password reset (also needs User Administrator on the app)' }
        [pscustomobject]@{ Id = '8e8e4742-1d95-4f68-9d56-6ee75648c72a'; Name = 'DelegatedPermissionGrant.ReadWrite.All'; Impact = 'Containment: revoke OAuth grants' }
        [pscustomobject]@{ Id = '9e3f62cf-ca93-4989-b6ce-bf83c28f9fe8'; Name = 'RoleManagement.ReadWrite.Directory'; Impact = 'Containment: directory role changes' }
        [pscustomobject]@{ Id = 'dbaae8cf-10b5-4b86-a4a1-f871c94c6695'; Name = 'GroupMember.ReadWrite.All'; Impact = 'Containment: group membership changes' }
        [pscustomobject]@{ Id = '2f51be20-0bb4-4fed-bf7b-db946066c75e'; Name = 'DeviceManagementManagedDevices.Read.All'; Impact = 'Intune device read' }
        [pscustomobject]@{ Id = '243333ab-4d21-40cb-a475-36241daa0842'; Name = 'DeviceManagementManagedDevices.ReadWrite.All'; Impact = 'Intune device write' }
        [pscustomobject]@{ Id = '5b07b0dd-2377-4e44-a38d-703f09a0dc3c'; Name = 'DeviceManagementManagedDevices.PrivilegedOperations.All'; Impact = 'Intune wipe / retire' }
    )
}

function _Get-GraphAppJwtPayload {
    param([string]$Token)
    if ([string]::IsNullOrWhiteSpace($Token)) { return $null }
    $parts = $Token.Split('.')
    if ($parts.Count -lt 2) { return $null }
    $p = $parts[1].Replace('-', '+').Replace('_', '/')
    switch ($p.Length % 4) {
        2 { $p += '==' }
        3 { $p += '=' }
    }
    try {
        return ([Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($p)) | ConvertFrom-Json)
    } catch {
        return $null
    }
}

function Test-GraphAppPermissionStatusFromWCM {
    <#
    .SYNOPSIS
        Compare a WCM app-only token's roles claim to the expected River Run investigator set.
    .DESCRIPTION
        Uses client_credentials (fresh token). Missing roles usually mean Update Graph App scopes + admin consent.
        Tries EOA then ESR when -Prefix is omitted.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$TenantId,
        [Parameter(Mandatory = $false)][ValidateSet('EOA', 'ESR')][string]$Prefix
    )

    $expected = @(Get-RiverRunInvestigatorExpectedAppRoles)
    $prefixes = if ($PSBoundParameters.ContainsKey('Prefix') -and $Prefix) { @($Prefix) } else { @('EOA', 'ESR') }
    $token = $null
    $usedPrefix = $null
    $tokenError = $null
    foreach ($pfx in $prefixes) {
        $token = Get-GraphAppTokenFromWCM -TenantId $TenantId -Prefix $pfx
        if ($token) {
            $usedPrefix = $pfx
            break
        }
        if ($script:_GraphAppTokenLastFailureMessage) {
            $tokenError = [string]$script:_GraphAppTokenLastFailureMessage
        }
    }

    if (-not $token) {
        return [pscustomobject]@{
            TenantId       = $TenantId
            Status         = 'tokenFailed'
            WcmPrefix      = $null
            ExpectedCount  = $expected.Count
            PresentCount   = 0
            MissingCount   = $expected.Count
            MissingRoles   = @($expected | ForEach-Object { $_.Name })
            PresentRoles   = @()
            Impacts        = @($expected | ForEach-Object { $_.Impact } | Select-Object -Unique)
            Error          = if ($tokenError) { $tokenError } else { 'Could not acquire app-only token from WCM.' }
            CheckedAtUtc   = (Get-Date).ToUniversalTime().ToString('o')
        }
    }

    $payload = _Get-GraphAppJwtPayload -Token $token
    if (-not $payload) {
        return [pscustomobject]@{
            TenantId       = $TenantId
            Status         = 'tokenFailed'
            WcmPrefix      = $usedPrefix
            ExpectedCount  = $expected.Count
            PresentCount   = 0
            MissingCount   = $expected.Count
            MissingRoles   = @($expected | ForEach-Object { $_.Name })
            PresentRoles   = @()
            Impacts        = @()
            Error          = 'Token acquired but JWT roles claim could not be decoded.'
            CheckedAtUtc   = (Get-Date).ToUniversalTime().ToString('o')
        }
    }

    $claimed = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($r in @($payload.roles)) {
        if ($r) { [void]$claimed.Add([string]$r) }
    }
    if ($payload.scp) {
        foreach ($s in ([string]$payload.scp -split '\s+')) {
            if ($s) { [void]$claimed.Add($s) }
        }
    }

    $present = [System.Collections.ArrayList]::new()
    $missing = [System.Collections.ArrayList]::new()
    $impacts = [System.Collections.ArrayList]::new()
    foreach ($role in $expected) {
        if ($claimed.Contains([string]$role.Name)) {
            [void]$present.Add([string]$role.Name)
        } else {
            [void]$missing.Add([string]$role.Name)
            if ($role.Impact) { [void]$impacts.Add([string]$role.Impact) }
        }
    }

    $status = if ($missing.Count -eq 0) { 'current' } else { 'needsUpgrade' }
    return [pscustomobject]@{
        TenantId       = $TenantId
        Status         = $status
        WcmPrefix      = $usedPrefix
        ExpectedCount  = $expected.Count
        PresentCount   = $present.Count
        MissingCount   = $missing.Count
        MissingRoles   = @($missing)
        PresentRoles   = @($present)
        Impacts        = @($impacts | Select-Object -Unique)
        Error          = $null
        CheckedAtUtc   = (Get-Date).ToUniversalTime().ToString('o')
    }
}

function Get-GraphAppPermissionStatusesFromWCM {
    <#
    .SYNOPSIS
        Permission status for every tenant in the App reg combo (or a supplied TenantId list).
    #>
    [CmdletBinding()]
    param(
        [string[]]$TenantId
    )
    $ids = @()
    if ($TenantId -and $TenantId.Count -gt 0) {
        $ids = @($TenantId | ForEach-Object { [string]$_ } | Where-Object { $_ } | Select-Object -Unique)
    } else {
        foreach ($row in @(Get-WCMTenantListWithNamesForAppRegCombo -SkipGraphLookup -ErrorAction SilentlyContinue)) {
            if ($row.TenantId) { $ids += [string]$row.TenantId }
        }
        $ids = @($ids | Select-Object -Unique)
    }
    $out = [System.Collections.ArrayList]::new()
    foreach ($tid in $ids) {
        [void]$out.Add((Test-GraphAppPermissionStatusFromWCM -TenantId $tid))
    }
    return @($out)
}

Export-ModuleMember -Function Get-GraphAppCredentialFromWCM, Save-GraphAppCredentialToWCM, Remove-GraphAppCredentialFromWCM, Get-GraphAppTokenFromWCM, Connect-MgGraphWithWcmApp, Search-GraphUsersWithWcm, Get-WCMTenantIds, Get-TenantDisplayNameFromWCM, Get-WCMTenantListWithNames, Get-WCMTenantListWithNamesForAppRegCombo, Register-GraphAppTenantDisplayNamesInWCM, New-GraphAppCredentialsExportPayload, Export-GraphAppCredentialsToFile, Import-GraphAppCredentialsFromFile, Get-GraphAppCredentialEncryptedFileSummary, Get-WCMUnrecognizedGraphAppTargets, Remove-WCMGraphCredentialTarget, Remove-GraphAppCredentialsLocalOnly, Show-ClearLocalGraphWcmPicker, Show-GraphAppCredentialSaveFileDialog, Reset-GraphAppCredentialManagerImportCache, Invoke-GraphAppCreateWithWcmSave, Show-GraphAppCreateResultMessage, Get-RiverRunInvestigatorExpectedAppRoles, Test-GraphAppPermissionStatusFromWCM, Get-GraphAppPermissionStatusesFromWCM
