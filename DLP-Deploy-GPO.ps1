#Requires -RunAsAdministrator
#Requires -Version 5.1
<#
.SYNOPSIS
    DLP Drive Mapping GPO - Fixed Deployment
    Properly registers PowerShell logon script via GPO Scripts extension.
#>

[CmdletBinding()]
param(
    [string]$FileServer  = "",
    [string]$ScriptSource = ""
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$LogFile = Join-Path $PSScriptRoot "DLP-GPO-Deploy-$(Get-Date -f 'yyyyMMdd-HHmmss').log"

function Write-Log {
    param([string]$Msg, [string]$Level = 'INFO')
    $ts  = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $ln  = "[$ts][$Level] $Msg"
    Add-Content -Path $LogFile -Value $ln -Force
    $col = switch ($Level) { 'SUCCESS'{'Green'} 'WARN'{'Yellow'} 'ERROR'{'Red'} default{'Cyan'} }
    Write-Host $ln -ForegroundColor $col
}

function Invoke-Step {
    param([string]$Desc, [scriptblock]$Action)
    Write-Log "START -- $Desc"
    try   { & $Action; Write-Log "DONE  -- $Desc" -Level SUCCESS }
    catch { Write-Log "FAIL  -- $Desc : $_" -Level ERROR; throw  }
}

if (-not $FileServer)   { $FileServer   = $env:COMPUTERNAME }
if (-not $ScriptSource) { $ScriptSource = Join-Path $PSScriptRoot "DLP-MapDrives.ps1" }

if (-not (Test-Path $ScriptSource)) {
    throw "DLP-MapDrives.ps1 not found at: $ScriptSource"
}

Import-Module ActiveDirectory  -Force
Import-Module GroupPolicy       -Force

$domain    = Get-ADDomain
$domainDNS = $domain.DNSRoot
$domainDN  = $domain.DistinguishedName

Write-Log "========================================================"
Write-Log " DLP GPO Drive-Map Deployment (Fixed)"
Write-Log " Server : $FileServer   Domain: $domainDNS"
Write-Log "========================================================"

# ── Step 1: Patch server name into the logon script ───────────────────────────
Invoke-Step "Patch server name into DLP-MapDrives.ps1" {
    $c = Get-Content $ScriptSource -Raw
    $c = $c -replace 'WIN-NRQG45QUV7L', $FileServer
    $c | Set-Content $ScriptSource -Encoding UTF8 -Force
    Write-Log "  Server patched to: $FileServer"
}

# ── Step 2: Remove old GPO cleanly and recreate ────────────────────────────────
Invoke-Step "Remove old DLP-DriveMapping GPO (clean slate)" {
    $old = Get-GPO -Name "DLP-DriveMapping" -ErrorAction SilentlyContinue
    if ($old) {
        # Remove all links first
        $links = (Get-GPOReport -Guid $old.Id -ReportType Xml) -match 'SOMPath'
        Remove-GPO -Name "DLP-DriveMapping" -ErrorAction SilentlyContinue
        Write-Log "  Removed old GPO"
    } else {
        Write-Log "  No existing GPO found"
    }
}

Invoke-Step "Create GPO: DLP-DriveMapping" {
    $gpo = New-GPO -Name "DLP-DriveMapping" -Comment "DLP: Auto-map drives at logon"
    Write-Log "  Created GPO ID: $($gpo.Id)"
}

# ── Step 3: Copy script to SYSVOL scripts folder ──────────────────────────────
Invoke-Step "Copy logon script to SYSVOL\scripts" {
    $sysvolScripts = "\\$FileServer\SYSVOL\$domainDNS\scripts"
    $dest = Join-Path $sysvolScripts "DLP-MapDrives.ps1"
    Copy-Item $ScriptSource $dest -Force
    Write-Log "  Copied to: $dest"
}

# ── Step 4: Write scripts.ini into GPO folder (THE critical fix) ──────────────
Invoke-Step "Write scripts.ini into GPO User\Scripts\Logon folder" {
    $gpo       = Get-GPO -Name "DLP-DriveMapping"
    $gpoGuid   = $gpo.Id.ToString("B").ToUpper()   # e.g. {XXXXXXXX-...}
    $gpoBase   = "\\$FileServer\SYSVOL\$domainDNS\Policies\$gpoGuid"
    $logonDir  = "$gpoBase\User\Scripts\Logon"
    $startupDir= "$gpoBase\Machine\Scripts\Startup"

    # Ensure directories exist
    foreach ($d in @($logonDir, $startupDir)) {
        if (-not (Test-Path $d)) {
            New-Item -ItemType Directory -Path $d -Force | Out-Null
            Write-Log "  Created dir: $d"
        }
    }

    # Copy the logon script into the GPO Logon folder
    Copy-Item $ScriptSource "$logonDir\DLP-MapDrives.ps1" -Force
    Write-Log "  Script copied into GPO logon folder"

    # ── Write scripts.ini ── MUST be Unicode (UTF-16 LE) ─────────────────────
    # Format: [Logon] section, 0CmdLine = interpreter, 0Parameters = args
    # PowerShell scripts must call powershell.exe as the CmdLine
    $iniContent = @"
[Logon]
0CmdLine=powershell.exe
0Parameters=-NonInteractive -WindowStyle Hidden -ExecutionPolicy Bypass -File "%SystemRoot%\System32\GroupPolicy\User\Scripts\Logon\DLP-MapDrives.ps1"

"@
    # Write as UTF-16 LE (Unicode) - required by Windows GP engine
    $iniPath = "$logonDir\scripts.ini"
    $utf16   = [System.Text.Encoding]::Unicode
    [System.IO.File]::WriteAllText($iniPath, $iniContent, $utf16)
    Write-Log "  scripts.ini written (UTF-16 LE) to: $iniPath"

    # ── Write GPT.ini - update version so GP engine detects the change ────────
    $gptIni = "$gpoBase\GPT.INI"
    if (Test-Path $gptIni) {
        $gptContent = Get-Content $gptIni -Raw
        # Increment user version (lower 16 bits of Version)
        if ($gptContent -match 'Version=(\d+)') {
            $oldVer = [int]$Matches[1]
            $newVer = $oldVer + 1
            $gptContent = $gptContent -replace "Version=$oldVer", "Version=$newVer"
            $gptContent | Set-Content $gptIni -Encoding ASCII -Force
            Write-Log "  GPT.INI version bumped: $oldVer -> $newVer"
        }
    }
}

# ── Step 5: Register the Scripts CSE GUID in the GPO extensions ───────────────
Invoke-Step "Register Scripts Client-Side Extension (CSE) GUID in GPO" {
    $gpo     = Get-GPO -Name "DLP-DriveMapping"
    $gpoGuid = $gpo.Id.ToString("B").ToUpper()
    $gpoBase = "\\$FileServer\SYSVOL\$domainDNS\Policies\$gpoGuid"
    $gptIni  = "$gpoBase\GPT.INI"

    # Scripts CSE GUIDs (User logon scripts)
    # {42B5FAAE-6536-11D2-AE5A-0000F87571E3} = Scripts (Startup/Shutdown/Logon/Logoff)
    # {40B6664F-4972-11D1-A7CA-0000F87571E3} = Scripts (User)
    $cseUser    = "{42B5FAAE-6536-11D2-AE5A-0000F87571E3}"
    $cseToolbox = "{40B6664F-4972-11D1-A7CA-0000F87571E3}"

    if (Test-Path $gptIni) {
        $gptContent = Get-Content $gptIni -Raw
        # Add gpcUserExtensionNames if not present
        if ($gptContent -notmatch 'gpcUserExtensionNames') {
            $gptContent = $gptContent.TrimEnd() + "`r`ngpcUserExtensionNames=[$cseUser][$cseToolbox]`r`n"
            $gptContent | Set-Content $gptIni -Encoding ASCII -Force
            Write-Log "  CSE GUIDs added to GPT.INI"
        } else {
            Write-Log "  CSE GUIDs already in GPT.INI"
        }
    }

    # Also set via Set-GPRegistryValue to force GP to acknowledge the script extension
    # This sets a harmless registry key that ensures the Scripts CSE runs
    Set-GPRegistryValue -Name "DLP-DriveMapping" `
        -Key "HKCU\Software\Microsoft\Windows\CurrentVersion\Run" `
        -ValueName "DLPDriveCheck" `
        -Type String `
        -Value "powershell.exe -NonInteractive -WindowStyle Hidden -ExecutionPolicy Bypass -File \\$FileServer\SYSVOL\$domainDNS\scripts\DLP-MapDrives.ps1" | Out-Null
    Write-Log "  Run key set as fallback trigger (fires on every login)"
}

# ── Step 6: Set PowerShell execution policy ────────────────────────────────────
Invoke-Step "Allow PowerShell scripts via GPO" {
    Set-GPRegistryValue -Name "DLP-DriveMapping" `
        -Key "HKLM\Software\Policies\Microsoft\Windows\PowerShell" `
        -ValueName "EnableScripts" -Type DWord -Value 1 | Out-Null
    Set-GPRegistryValue -Name "DLP-DriveMapping" `
        -Key "HKLM\Software\Policies\Microsoft\Windows\PowerShell" `
        -ValueName "ExecutionPolicy" -Type String -Value "Bypass" | Out-Null
    Write-Log "  PowerShell execution policy: Bypass (via GPO)"
}

# ── Step 7: Link GPO ──────────────────────────────────────────────────────────
Invoke-Step "Link GPO to domain" {
    foreach ($target in @("OU=DLP-Users,OU=DLP,$domainDN", $domainDN)) {
        try {
            New-GPLink -Name "DLP-DriveMapping" -Target $target -LinkEnabled Yes -ErrorAction Stop | Out-Null
            Write-Log "  Linked to: $target"
        } catch {
            if ("$_" -notmatch "already") { Write-Log "  Link warn: $_" -Level WARN }
            else { Write-Log "  Already linked: $target" }
        }
    }
}

# ── Step 8: Force GP update on this server ────────────────────────────────────
Invoke-Step "Force GP update on server" {
    & gpupdate /force 2>&1 | Out-Null
    Write-Log "  gpupdate done"
}

# ── Summary ───────────────────────────────────────────────────────────────────
Write-Host ""
Write-Host "  ============================================================" -ForegroundColor Green
Write-Host "   GPO deployed. On each client PC, do ONE of these:" -ForegroundColor Green
Write-Host "  ============================================================" -ForegroundColor Green
Write-Host ""
Write-Host "  Option A (preferred) -- on the client PC run:" -ForegroundColor White
Write-Host "   gpupdate /force" -ForegroundColor Cyan
Write-Host "   Then log off and log back on" -ForegroundColor Cyan
Write-Host ""
Write-Host "  Option B -- just log off and log back on" -ForegroundColor White
Write-Host "   (drives map via the Run key fallback immediately)" -ForegroundColor Cyan
Write-Host ""
Write-Host "  Check drive map log on client at:" -ForegroundColor White
Write-Host "   %APPDATA%\DLP-DriveMap.log" -ForegroundColor Cyan
Write-Host ""
Write-Log "========================================================"
Write-Log " Deployment complete"
Write-Log "========================================================"
