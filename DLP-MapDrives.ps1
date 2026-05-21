#Requires -Version 5.1
# DLP Drive Mapping Logon Script
# Runs automatically at every user logon via GPO

# ── Configuration — only change the server name ───────────────────────────────
$FileServer  = "WIN-NRQG45QUV7L"
$DriveDept   = "Z"
$DriveHome   = "H"
$DriveShared = "S"

$LogFile = "$env:APPDATA\DLP-DriveMap.log"

function Write-Log {
    param([string]$Msg)
    $ts = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    Add-Content -Path $LogFile -Value "[$ts] $Msg" -Force -ErrorAction SilentlyContinue
}

Write-Log "===== Logon script started for $env:USERNAME ====="

# ── Check server reachable on port 445 ────────────────────────────────────────
$reachable = $false
try {
    $tcp  = New-Object System.Net.Sockets.TcpClient
    $conn = $tcp.BeginConnect($FileServer, 445, $null, $null)
    $ok   = $conn.AsyncWaitHandle.WaitOne(3000, $false)
    if ($ok -and $tcp.Connected) { $reachable = $true }
    $tcp.Close()
} catch { }

if (-not $reachable) {
    Write-Log "  ERROR: $FileServer not reachable on port 445"
    Write-Log "  Run on server: Enable-NetFirewallRule -DisplayGroup 'File and Printer Sharing'"
    Write-Log "===== Script ended (server unreachable) ====="
    exit 1
}
Write-Log "  Server reachable"

# ── Get department from AD ─────────────────────────────────────────────────────
$dept = $null
try {
    $s = New-Object DirectoryServices.DirectorySearcher
    $s.Filter = "(&(objectCategory=person)(objectClass=user)(sAMAccountName=$env:USERNAME))"
    $s.PropertiesToLoad.Add("department") | Out-Null
    $r = $s.FindOne()
    if ($r -and $r.Properties["department"].Count -gt 0) {
        $dept = $r.Properties["department"][0].ToString().Trim()
    }
} catch { }

Write-Log "  Department: $dept"

# ── Remove existing drives cleanly ────────────────────────────────────────────
function Remove-Drive {
    param([string]$Letter)
    try {
        $net = New-Object -ComObject WScript.Network
        $net.RemoveNetworkDrive("${Letter}:", $true, $true)
        Write-Log "  Removed ${Letter}:"
    } catch { }
    # Also remove via net use in case WScript fails
    & net use "${Letter}:" /delete /yes 2>$null | Out-Null
}

Remove-Drive $DriveDept
Remove-Drive $DriveHome
Remove-Drive $DriveShared
Start-Sleep -Milliseconds 800

# ── Map drives using net use (most reliable method) ───────────────────────────
function Map-Drive {
    param([string]$Letter, [string]$Path, [string]$Label)
    Write-Log "  Mapping ${Letter}: --> $Path"
    # Use net use — works in all Windows logon contexts without COM issues
    $result = & net use "${Letter}:" $Path /persistent:yes 2>&1
    if ($LASTEXITCODE -eq 0) {
        Write-Log "  SUCCESS: ${Letter}: mapped"
    } else {
        Write-Log "  FAILED: ${Letter}: -- $result"
    }
}

# Department share
if ($dept) {
    $safeDept = $dept -replace '\s','_'
    $deptPath = "\\$FileServer\Designs\$safeDept"
} else {
    $deptPath = "\\$FileServer\Designs"
}

Map-Drive $DriveDept   $deptPath              "$dept Files"
Map-Drive $DriveHome   "\\$FileServer\Users\$env:USERNAME"  "My Files"
Map-Drive $DriveShared "\\$FileServer\Shared" "Templates"

# ── Verify and log result ──────────────────────────────────────────────────────
Start-Sleep -Milliseconds 500
$mapped = @()
foreach ($l in @($DriveDept, $DriveHome, $DriveShared)) {
    if (Test-Path "${l}:") { $mapped += "${l}:" }
}

if ($mapped.Count -gt 0) {
    Write-Log "  Drives mapped OK: $($mapped -join ' ')"
} else {
    Write-Log "  WARNING: No drives confirmed mapped"
}

Write-Log "===== Logon script ended successfully ====="
