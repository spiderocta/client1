#Requires -RunAsAdministrator
#Requires -Version 5.1

[CmdletBinding()]
param(
    [string]$ExcelPath        = "",
    [string]$FileServerRoot   = "C:\SecureDesigns",
    [string]$DomainName       = "company.local",
    [string]$DomainNetbios    = "COMPANY",
    [string]$AlertEmailTo     = "admin@company.local",
    [string]$SmtpServer       = "smtp.company.local",
    [securestring]$SafeModePassword = $null,

    [Parameter()]
    [int64]$DeptQuotaGB = 50,       # Quota per department folder in GB

    [Parameter()]
    [int64]$DefaultUserQuotaGB = 20  # Default per-user quota if Excel column blank
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

if (-not $ExcelPath) { $ExcelPath = Join-Path $PSScriptRoot "DLP-Employees.xlsx" }
$LogFile = Join-Path $PSScriptRoot "DLP-Setup-$(Get-Date -f 'yyyyMMdd-HHmmss').log"

function Write-Log {
    param([string]$Message, [ValidateSet('INFO','WARN','ERROR','SUCCESS')]$Level = 'INFO')
    $ts   = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $line = "[$ts][$Level] $Message"
    Add-Content -Path $LogFile -Value $line -Force
    switch ($Level) {
        'INFO'    { Write-Host $line -ForegroundColor Cyan    }
        'WARN'    { Write-Host $line -ForegroundColor Yellow  }
        'ERROR'   { Write-Host $line -ForegroundColor Red     }
        'SUCCESS' { Write-Host $line -ForegroundColor Green   }
    }
}

function Invoke-Step {
    param([string]$Description, [scriptblock]$Action)
    Write-Log "START -- $Description"
    try   { & $Action; Write-Log "DONE  -- $Description" -Level SUCCESS }
    catch { Write-Log "FAIL  -- $Description : $_" -Level ERROR; throw  }
}

Clear-Host
Write-Host ""
Write-Host "  DLP Full Setup - Active Directory + File Server" -ForegroundColor Cyan
Write-Host "  ------------------------------------------------" -ForegroundColor DarkGray
Write-Host "  Log    : $LogFile"       -ForegroundColor DarkGray
Write-Host "  Excel  : $ExcelPath"     -ForegroundColor DarkGray
Write-Host "  Root   : $FileServerRoot" -ForegroundColor DarkGray
Write-Host "  Domain : $DomainName ($DomainNetbios)" -ForegroundColor DarkGray
Write-Host ""

Write-Log "========================================================"
Write-Log " DLP Setup starting -- $env:COMPUTERNAME"
Write-Log "========================================================"

# ── SECTION 1: Windows Features ───────────────────────────────────────────────
Invoke-Step "Install required Windows features" {
    $features = @("AD-Domain-Services","RSAT-AD-Tools","RSAT-AD-PowerShell",
                  "FS-Resource-Manager","FS-FileServer","DNS")
    foreach ($f in $features) {
        if (-not (Get-WindowsFeature $f).Installed) {
            Install-WindowsFeature $f -IncludeManagementTools | Out-Null
            Write-Log "  Installed: $f"
        } else { Write-Log "  Already installed: $f" }
    }
}

# ── SECTION 2: ImportExcel ────────────────────────────────────────────────────
Invoke-Step "Install ImportExcel module" {
    if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
        Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Force -Scope AllUsers | Out-Null
        Install-Module -Name ImportExcel -Force -Scope AllUsers -AllowClobber
    }
    Import-Module ImportExcel -Force
}

# ── SECTION 3: Active Directory Promotion ─────────────────────────────────────
Invoke-Step "Promote server to Active Directory Domain Controller" {
    $adReady = $false
    try {
        $domain = Get-ADDomain -ErrorAction Stop
        Write-Log "  AD already configured: $($domain.DNSRoot) -- skipping promotion"
        $adReady = $true
        $script:DomainDN   = $domain.DistinguishedName
        $script:DomainFQDN = $domain.DNSRoot
        $script:DomainNB   = $domain.NetBIOSName
    } catch { }

    if (-not $adReady) {
        Write-Log "  Promoting server as new forest DC: $DomainName"
        if (-not $SafeModePassword) {
            Write-Host ""
            Write-Host "  Enter a DSRM (Safe Mode Recovery) password for the Domain Controller." -ForegroundColor Yellow
            Write-Host "  Write it down and store it safely. Press Enter when done." -ForegroundColor Yellow
            Write-Host ""
            $SafeModePassword = Read-Host "  DSRM Password" -AsSecureString
        }
        Import-Module ADDSDeployment -Force
        Install-ADDSForest `
            -DomainName $DomainName `
            -DomainNetbiosName $DomainNetbios `
            -ForestMode "WinThreshold" `
            -DomainMode  "WinThreshold" `
            -InstallDns:$true `
            -SafeModeAdministratorPassword $SafeModePassword `
            -NoRebootOnCompletion:$false `
            -Force:$true | Out-Null

        Write-Log "  AD promotion done -- server will reboot now"
        Write-Host ""
        Write-Host "  SERVER REBOOTING to complete AD setup." -ForegroundColor Red
        Write-Host "  Run this script again after reboot to finish setup." -ForegroundColor Yellow
        Start-Sleep -Seconds 5
        Restart-Computer -Force
        exit
    }
}

# ── SECTION 4: Load AD context ────────────────────────────────────────────────
Invoke-Step "Load Active Directory domain context" {
    Import-Module ActiveDirectory -Force
    $domain = Get-ADDomain
    $script:DomainDN   = $domain.DistinguishedName
    $script:DomainFQDN = $domain.DNSRoot
    $script:DomainNB   = $domain.NetBIOSName
    Write-Log "  Domain: $($script:DomainFQDN)  NetBIOS: $($script:DomainNB)"
}

# ── SECTION 5: Read Excel ─────────────────────────────────────────────────────
Invoke-Step "Read employee data from Excel" {
    if (-not (Test-Path $ExcelPath)) {
        throw "Excel file not found at: $ExcelPath"
    }
    $raw = Import-Excel -Path $ExcelPath -WorksheetName "Employees" -StartRow 3
    $script:Employees = $raw | ForEach-Object {
        $obj = [ordered]@{}
        foreach ($prop in $_.PSObject.Properties) {
            $cleanName = ($prop.Name -replace '\s*\*\s*$','').Trim()
            $obj[$cleanName] = $prop.Value
        }
        [pscustomobject]$obj
    }
    $script:Employees = @($script:Employees | Where-Object {
        $_.FullName -and $_.FullName -notmatch '^e\.g\.' -and
        $_.Username -and $_.Username -notmatch '^e\.g\.'
    })
    if ($script:Employees.Count -eq 0) {
        throw "No valid employee rows found. Fill the Employees sheet and try again."
    }
    $required = @("FullName","Username","Department","AccessLevel","Email","ManagerUsername","StartDate","Notes")
    $cols = ($script:Employees[0] | Get-Member -MemberType NoteProperty).Name
    foreach ($r in $required) {
        if ($r -notin $cols) {
            $foundCols = $cols -join " | "
            throw "Missing required column: $r. Found: $foundCols"
        }
    }
    $script:Employees = $script:Employees | ForEach-Object {
        $rawQ = $null
        if ($cols -contains "Quota") { $rawQ = $_."Quota" }
        $qBytes = if ($rawQ -and "$rawQ".Trim() -ne "") {
            $num = [regex]::Match("$rawQ", '\d+').Value
            [int64]$num * 1GB
        } else { $DefaultUserQuotaGB * 1GB }
        $_ | Add-Member -NotePropertyName "QuotaBytes" -NotePropertyValue $qBytes -PassThru -Force
    }
    $script:Departments = @($script:Employees | Select-Object -ExpandProperty Department -Unique)
    Write-Log "  Loaded $($script:Employees.Count) employee(s) -- Departments: $($script:Departments -join ', ')"
    foreach ($e in $script:Employees) {
        Write-Log "  $($e.Username) | $($e.Department) | $($e.AccessLevel) | Quota: $([math]::Round($e.QuotaBytes/1GB,0)) GB"
    }
}

# ── SECTION 6: AD Organisational Units ───────────────────────────────────────
Invoke-Step "Create Active Directory Organisational Units" {
    function New-OUSafe {
        param([string]$Name, [string]$Path, [string]$Description)
        $filter = "Name -eq '$Name'"
        if (-not (Get-ADOrganizationalUnit -Filter $filter -SearchBase $Path -ErrorAction SilentlyContinue)) {
            New-ADOrganizationalUnit -Name $Name -Path $Path -Description $Description -ProtectedFromAccidentalDeletion $false
            Write-Log "  Created OU: OU=$Name,$Path"
        } else { Write-Log "  OU exists: OU=$Name,$Path" }
    }
    New-OUSafe "DLP"           $script:DomainDN                            "DLP managed objects"
    New-OUSafe "DLP-Users"     "OU=DLP,$($script:DomainDN)"                "DLP user accounts"
    New-OUSafe "DLP-Groups"    "OU=DLP,$($script:DomainDN)"                "DLP security groups"
    New-OUSafe "DLP-Computers" "OU=DLP,$($script:DomainDN)"                "DLP managed workstations"
    foreach ($dept in $script:Departments) {
        New-OUSafe $dept "OU=DLP-Users,OU=DLP,$($script:DomainDN)" "Department: $dept"
    }
    $script:OUUsers  = "OU=DLP-Users,OU=DLP,$($script:DomainDN)"
    $script:OUGroups = "OU=DLP-Groups,OU=DLP,$($script:DomainDN)"
}

# ── SECTION 7: AD Security Groups ────────────────────────────────────────────
Invoke-Step "Create Active Directory security groups" {
    $script:GroupMap = @{}
    function New-ADGroupSafe {
        param([string]$Name, [string]$Desc, [string]$Path)
        $filter = "Name -eq '$Name'"
        if (-not (Get-ADGroup -Filter $filter -ErrorAction SilentlyContinue)) {
            New-ADGroup -Name $Name -GroupScope Global -GroupCategory Security -Description $Desc -Path $Path | Out-Null
            Write-Log "  Created group: $Name"
        } else { Write-Log "  Group exists: $Name" }
    }
    foreach ($g in @(
        @{N="DLP-DesignReadOnly";  D="Read-only access to design files"},
        @{N="DLP-DesignReadWrite"; D="Read-write access to design files"},
        @{N="DLP-DesignAdmin";     D="Full admin access to file server"},
        @{N="DLP-USBBlocked";      D="USB storage blocked"},
        @{N="DLP-Audited";         D="Full file audit enabled"}
    )) { New-ADGroupSafe $g.N $g.D $script:OUGroups }

    foreach ($dept in $script:Departments) {
        $gName = "DLP-Dept-" + ($dept -replace '\s','')
        New-ADGroupSafe $gName "DLP dept group: $dept" $script:OUGroups
        $script:GroupMap[$dept] = $gName
    }
}

# ── SECTION 8: AD User Accounts ──────────────────────────────────────────────
Invoke-Step "Create Active Directory user accounts" {
    foreach ($emp in $script:Employees) {
        $user  = $emp.Username.Trim()
        $full  = $emp.FullName.Trim()
        $dept  = $emp.Department.Trim()
        $lvl   = $emp.AccessLevel.Trim()
        $email = $emp.Email.Trim()
        $ouDept = "OU=$dept,$($script:OUUsers)"
        $chars  = "ABCDEFGHJKLMNPQRSTUVWXYZ".ToCharArray()
        $suffix = -join ($chars | Get-Random -Count 3)
        $rawPwd = "DLP@$(Get-Random -Min 1000 -Max 9999)!$suffix"
        $securePwd = ConvertTo-SecureString $rawPwd -AsPlainText -Force
        $filterStr = "SamAccountName -eq '$user'"
        if (Get-ADUser -Filter $filterStr -ErrorAction SilentlyContinue) {
            Write-Log "  AD user exists, skipping: $user" -Level WARN
        } else {
            $parts = $full.Trim().Split(' ')
            $first = $parts[0]
            $last  = if ($parts.Count -gt 1) { $parts[-1] } else { $user }
            New-ADUser `
                -SamAccountName $user `
                -UserPrincipalName "$user@$($script:DomainFQDN)" `
                -Name $full -GivenName $first -Surname $last `
                -DisplayName $full -EmailAddress $email -Department $dept `
                -AccountPassword $securePwd -Enabled $true -Path $ouDept `
                -ChangePasswordAtLogon $true -PasswordNeverExpires $false | Out-Null
            Write-Log "  Created: $user ($full) TempPwd: $rawPwd"
            Add-Content -Path (Join-Path $PSScriptRoot "DLP-TempCredentials-DELETE-AFTER-USE.txt") `
                -Value "$user`t$full`t$rawPwd`t$email`t$dept" -Force
        }
        $groupsToAdd = [System.Collections.Generic.List[string]]@("DLP-Audited","DLP-USBBlocked")
        switch ($lvl) {
            "ReadOnly"  { $groupsToAdd.Add("DLP-DesignReadOnly")  }
            "ReadWrite" { $groupsToAdd.Add("DLP-DesignReadWrite") }
            "Admin"     { $groupsToAdd.Add("DLP-DesignAdmin"); $groupsToAdd.Remove("DLP-USBBlocked") | Out-Null }
        }
        $groupsToAdd.Add($script:GroupMap[$dept])
        foreach ($g in $groupsToAdd) {
            try { Add-ADGroupMember -Identity $g -Members $user -ErrorAction Stop }
            catch { if ("$_" -notmatch "already a member") { Write-Log "  Warning $user -> $g : $_" -Level WARN } }
        }
    }
}

# ── SECTION 9: Group Policy Objects ──────────────────────────────────────────
Invoke-Step "Create Group Policy Objects" {
    Import-Module GroupPolicy -Force
    $gpoName = "DLP-USB-Block"
    if (-not (Get-GPO -Name $gpoName -ErrorAction SilentlyContinue)) {
        New-GPO -Name $gpoName -Comment "DLP: Disable USB removable storage" | Out-Null
        Write-Log "  Created GPO: $gpoName"
    }
    Set-GPRegistryValue -Name $gpoName `
        -Key "HKLM\SYSTEM\CurrentControlSet\Services\USBSTOR" `
        -ValueName "Start" -Type DWord -Value 4 | Out-Null
    Set-GPRegistryValue -Name $gpoName `
        -Key "HKLM\SOFTWARE\Policies\Microsoft\Windows\DeviceInstall\Restrictions" `
        -ValueName "DenyRemovableDevices" -Type DWord -Value 1 | Out-Null
    $ouComp = "OU=DLP-Computers,OU=DLP,$($script:DomainDN)"
    try { New-GPLink -Name $gpoName -Target $ouComp -LinkEnabled Yes -ErrorAction Stop | Out-Null }
    catch { if ("$_" -notmatch "already") { Write-Log "  GPLink warn: $_" -Level WARN } }

    $gpoPwd = "DLP-PasswordPolicy"
    if (-not (Get-GPO -Name $gpoPwd -ErrorAction SilentlyContinue)) {
        New-GPO -Name $gpoPwd -Comment "DLP: Strong passwords" | Out-Null
    }
    try { New-GPLink -Name $gpoPwd -Target $script:DomainDN -LinkEnabled Yes -ErrorAction Stop | Out-Null }
    catch { if ("$_" -notmatch "already") { Write-Log "  GPLink warn: $_" -Level WARN } }
    Write-Log "  GPOs configured -- move workstations to OU=DLP-Computers for USB block to apply"
}

# ── SECTION 10: Directory Structure ──────────────────────────────────────────
Invoke-Step "Create file server directory structure" {
    if (Test-Path $FileServerRoot -ErrorAction SilentlyContinue) {
        Write-Log "  Root exists -- restoring admin access..."
        & icacls $FileServerRoot /grant "Administrators:(OI)(CI)F" /T /Q | Out-Null
        & icacls $FileServerRoot /grant "SYSTEM:(OI)(CI)F"         /T /Q | Out-Null
    }
    $dirs = [System.Collections.Generic.List[string]]@(
        $FileServerRoot,
        "$FileServerRoot\_ARCHIVE",
        "$FileServerRoot\_QUARANTINE",
        "$FileServerRoot\_AUDIT_LOGS",
        "$FileServerRoot\SHARED\Templates",
        "$FileServerRoot\SHARED\References"
    )
    foreach ($dept in $script:Departments) {
        $safe = $dept -replace '\s','_'
        $dirs.Add("$FileServerRoot\DEPARTMENTS\$safe")
        $dirs.Add("$FileServerRoot\DEPARTMENTS\$safe\Active")
        $dirs.Add("$FileServerRoot\DEPARTMENTS\$safe\Archive")
        $dirs.Add("$FileServerRoot\DEPARTMENTS\$safe\Temp")
    }
    foreach ($emp in $script:Employees) { $dirs.Add("$FileServerRoot\USERS\$($emp.Username)") }
    foreach ($d in $dirs) {
        if (-not (Test-Path $d)) {
            New-Item -ItemType Directory -Path $d -Force | Out-Null
            Write-Log "  Created: $d"
        }
    }
}

# ── SECTION 11: NTFS ACLs ─────────────────────────────────────────────────────
Invoke-Step "Apply NTFS ACL permissions" {
    function Set-DlpAcl {
        param([string]$Path,[string]$Identity,[string]$Rights,
              [string]$Type="Allow",[switch]$DisableInheritance,[switch]$ResetAcl)
        $acl = Get-Acl $Path
        if ($DisableInheritance) { $acl.SetAccessRuleProtection($true,$false) }
        if ($ResetAcl) { foreach ($r in @($acl.Access)) { $acl.RemoveAccessRule($r) | Out-Null } }
        $perm    = [System.Security.AccessControl.FileSystemRights]$Rights
        $inherit = [System.Security.AccessControl.InheritanceFlags]"ContainerInherit,ObjectInherit"
        $prop    = [System.Security.AccessControl.PropagationFlags]::None
        $ctrl    = [System.Security.AccessControl.AccessControlType]$Type
        $rule    = New-Object System.Security.AccessControl.FileSystemAccessRule($Identity,$perm,$inherit,$prop,$ctrl)
        $acl.AddAccessRule($rule)
        Set-Acl -Path $Path -AclObject $acl
    }
    $nb = $script:DomainNB
    Set-DlpAcl $FileServerRoot "SYSTEM"               FullControl -DisableInheritance -ResetAcl
    Set-DlpAcl $FileServerRoot "Administrators"        FullControl
    Set-DlpAcl $FileServerRoot "$nb\DLP-DesignAdmin"   FullControl
    Set-DlpAcl "$FileServerRoot\SHARED" "$nb\DLP-DesignReadOnly"  ReadAndExecute
    Set-DlpAcl "$FileServerRoot\SHARED" "$nb\DLP-DesignReadWrite" Modify
    Set-DlpAcl "$FileServerRoot\SHARED" "$nb\DLP-DesignAdmin"     FullControl
    foreach ($dept in $script:Departments) {
        $safe = $dept -replace '\s','_'
        $dp   = "$FileServerRoot\DEPARTMENTS\$safe"
        $dg   = "$nb\$($script:GroupMap[$dept])"
        Set-DlpAcl $dp $dg                        Modify         -DisableInheritance -ResetAcl
        Set-DlpAcl $dp "$nb\DLP-DesignReadOnly"   ReadAndExecute
        Set-DlpAcl $dp "$nb\DLP-DesignAdmin"      FullControl
        Set-DlpAcl $dp "SYSTEM"                   FullControl
    }
    foreach ($emp in $script:Employees) {
        $up = "$FileServerRoot\USERS\$($emp.Username)"
        Set-DlpAcl $up "$nb\$($emp.Username)"  Modify      -DisableInheritance -ResetAcl
        Set-DlpAcl $up "$nb\DLP-DesignAdmin"   FullControl
        Set-DlpAcl $up "SYSTEM"                FullControl
    }
    Set-DlpAcl "$FileServerRoot\_QUARANTINE" "$nb\DLP-DesignAdmin" FullControl -DisableInheritance -ResetAcl
    Set-DlpAcl "$FileServerRoot\_QUARANTINE" "SYSTEM"              FullControl
}

# ── SECTION 12: SMB Shares ────────────────────────────────────────────────────
Invoke-Step "Create encrypted SMB shares" {
    $nb = $script:DomainNB
    function New-DlpShare {
        param([string]$Name,[string]$Path,[string]$Desc)
        if (Get-SmbShare -Name $Name -ErrorAction SilentlyContinue) { Remove-SmbShare -Name $Name -Force }
        New-SmbShare -Name $Name -Path $Path -Description $Desc `
            -EncryptData $true -FolderEnumerationMode AccessBased `
            -FullAccess   "$nb\DLP-DesignAdmin" `
            -ChangeAccess "$nb\DLP-DesignReadWrite" `
            -ReadAccess   "$nb\DLP-DesignReadOnly" | Out-Null
        Write-Log "  Share: \\$env:COMPUTERNAME\$Name --> $Path"
    }
    New-DlpShare "Designs" "$FileServerRoot\DEPARTMENTS" "DLP Protected Designs"
    New-DlpShare "Shared"  "$FileServerRoot\SHARED"      "DLP Shared Templates"
    New-DlpShare "Users"   "$FileServerRoot\USERS"       "DLP User Home Folders"
    Set-SmbServerConfiguration -EnableSMB1Protocol $false -Force
    Set-SmbServerConfiguration -RequireSecuritySignature $true -Force
}

# ── SECTION 13: FSRM File Screening + Per-User Quotas ────────────────────────
Invoke-Step "Configure FSRM file screening and per-user quotas" {
    Import-Module FileServerResourceManager -Force
    $blockedExe  = @("*.exe","*.bat","*.cmd","*.ps1","*.vbs","*.js","*.jar",
                     "*.msi","*.com","*.scr","*.pif","*.hta","*.wsf","*.reg")
    $blockedArch = @("*.zip","*.rar","*.7z","*.tar","*.gz","*.iso","*.img","*.cab","*.arj")
    $designFiles = @("*.ai","*.psd","*.indd","*.xd","*.fig","*.sketch",
                     "*.dwg","*.dxf","*.cdr","*.eps","*.svg","*.afdesign","*.pdf","*.pptx")
    foreach ($grp in @(
        @{N="DLP-BlockedExecutables"; P=$blockedExe},
        @{N="DLP-BlockedArchives";    P=$blockedArch},
        @{N="DLP-SensitiveDesigns";   P=$designFiles}
    )) {
        New-FsrmFileGroup -Name $grp.N -IncludePattern $grp.P -ErrorAction SilentlyContinue | Out-Null
        Set-FsrmFileGroup -Name $grp.N -IncludePattern $grp.P
    }
    $eventAction = New-FsrmAction -Type Event -EventType Warning `
        -Body "DLP BLOCK: [Source Io Owner] attempted [Source File Path]" -RunLimitInterval 5
    foreach ($t in @(
        @{N="DLP-BlockExecutables"; G="DLP-BlockedExecutables"},
        @{N="DLP-BlockArchives";    G="DLP-BlockedArchives"}
    )) {
        New-FsrmFileScreenTemplate -Name $t.N -IncludeGroup @($t.G) `
            -Active -Notification @($eventAction) -ErrorAction SilentlyContinue | Out-Null
    }
    New-FsrmFileScreen -Path $FileServerRoot -Template "DLP-BlockExecutables" -ErrorAction SilentlyContinue | Out-Null
    Write-Log "  FSRM screens applied"

    $deptQuotaBytes = $DeptQuotaGB * 1GB
    $deptTmplName   = "DLP-DeptQuota-${DeptQuotaGB}GB"
    if (-not (Get-FsrmQuotaTemplate -Name $deptTmplName -ErrorAction SilentlyContinue)) {
        New-FsrmQuotaTemplate -Name $deptTmplName -Size $deptQuotaBytes -SoftLimit:$false | Out-Null
        Write-Log "  Created dept quota template: $deptTmplName"
    }
    foreach ($dept in $script:Departments) {
        $safe = $dept -replace '\s','_'
        Remove-FsrmQuota -Path "$FileServerRoot\DEPARTMENTS\$safe" -ErrorAction SilentlyContinue -Confirm:$false | Out-Null
        New-FsrmQuota -Path "$FileServerRoot\DEPARTMENTS\$safe" -Template $deptTmplName -ErrorAction SilentlyContinue | Out-Null
        Write-Log "  Dept quota $dept : ${DeptQuotaGB} GB"
    }
    foreach ($emp in $script:Employees) {
        $uPath  = "$FileServerRoot\USERS\$($emp.Username)"
        $qBytes = $emp.QuotaBytes
        $qGB    = [math]::Round($qBytes / 1GB, 0)
        $tName  = "DLP-UserQuota-${qGB}GB"
        if (-not (Get-FsrmQuotaTemplate -Name $tName -ErrorAction SilentlyContinue)) {
            New-FsrmQuotaTemplate -Name $tName -Size $qBytes -SoftLimit:$false | Out-Null
            Write-Log "  Created quota template: $tName"
        }
        Remove-FsrmQuota -Path $uPath -ErrorAction SilentlyContinue -Confirm:$false | Out-Null
        New-FsrmQuota -Path $uPath -Template $tName | Out-Null
        Write-Log "  Quota $($emp.Username): ${qGB} GB"
    }
}

# ── SECTION 14: Audit Policy ──────────────────────────────────────────────────
Invoke-Step "Enable advanced audit policy" {
    foreach ($cat in @("Object Access","Logon/Logoff","Account Logon","Privilege Use","Policy Change","System","DS Access")) {
        auditpol /set /category:"$cat" /success:enable /failure:enable | Out-Null
        Write-Log "  Audit: $cat"
    }
    $sacl = Get-Acl -Audit $FileServerRoot
    $ar = New-Object System.Security.AccessControl.FileSystemAuditRule(
        "Everyone","Read,Write,Delete,ReadPermissions,ChangePermissions",
        "ContainerInherit,ObjectInherit","None","Success,Failure")
    $sacl.AddAuditRule($ar)
    Set-Acl -Path $FileServerRoot -AclObject $sacl
    wevtutil sl Security /ms:536870912 | Out-Null
    Write-Log "  SACL applied, Security log expanded to 512 MB"
}

# ── SECTION 15: USB Block ─────────────────────────────────────────────────────
Invoke-Step "Block USB removable storage on this server" {
    $usbPath = "HKLM:\SYSTEM\CurrentControlSet\Services\USBSTOR"
    if (-not (Test-Path $usbPath)) { New-Item -Path $usbPath -Force | Out-Null }
    Set-ItemProperty -Path $usbPath -Name "Start" -Value 4 -Type DWord
    $devPath = "HKLM:\SOFTWARE\Policies\Microsoft\Windows\DeviceInstall\Restrictions"
    if (-not (Test-Path $devPath)) { New-Item -Path $devPath -Force | Out-Null }
    Set-ItemProperty -Path $devPath -Name "DenyRemovableDevices" -Value 1 -Type DWord
    Set-ItemProperty -Path $devPath -Name "AllowAdminInstall"    -Value 1 -Type DWord
    $trigger   = New-ScheduledTaskTrigger -AtStartup
    $action    = New-ScheduledTaskAction -Execute "powershell.exe" `
        -Argument "-NonInteractive -WindowStyle Hidden -Command Set-ItemProperty -Path HKLM:\SYSTEM\CurrentControlSet\Services\USBSTOR -Name Start -Value 4 -Type DWord"
    $principal = New-ScheduledTaskPrincipal -UserId "SYSTEM" -RunLevel Highest
    Register-ScheduledTask -TaskName "DLP-UsbEnforce" -Trigger $trigger `
        -Action $action -Principal $principal -Force | Out-Null
    Write-Log "  USB blocked on server + scheduled task registered"
}

# ── SECTION 16: Firewall ──────────────────────────────────────────────────────
Invoke-Step "Configure firewall rules" {
    $blockedHosts = @("www.dropbox.com","api.dropbox.com","www.box.com","dl.boxcloud.com",
                      "www.wetransfer.com","wetransfer.com","mega.nz","g.api.mega.co.nz",
                      "www.sendspace.com","transfer.sh")
    foreach ($h in $blockedHosts) {
        try {
            $ips = [System.Net.Dns]::GetHostAddresses($h) | Select-Object -ExpandProperty IPAddressToString
            foreach ($ip in $ips) {
                $rn = "DLP-Block-" + ($h -replace '\.','_') + "-" + ($ip -replace '\.','_')
                if (-not (Get-NetFirewallRule -DisplayName $rn -ErrorAction SilentlyContinue)) {
                    New-NetFirewallRule -DisplayName $rn -Direction Outbound -Action Block `
                        -RemoteAddress $ip -Profile Any -Enabled True | Out-Null
                    Write-Log "  Blocked $ip ($h)"
                }
            }
        } catch { Write-Log "  Could not resolve $h" -Level WARN }
    }
    foreach ($port in @(21,990,2222)) {
        $rn = "DLP-BlockOutboundPort-$port"
        if (-not (Get-NetFirewallRule -DisplayName $rn -ErrorAction SilentlyContinue)) {
            New-NetFirewallRule -DisplayName $rn -Direction Outbound -Action Block `
                -Protocol TCP -RemotePort $port -Profile Any -Enabled True | Out-Null
            Write-Log "  Blocked outbound TCP $port"
        }
    }
}

# ── SECTION 17: AppLocker ─────────────────────────────────────────────────────
Invoke-Step "Configure AppLocker" {
    & sc.exe config AppIDSvc start= auto | Out-Null
    & sc.exe start  AppIDSvc            | Out-Null
    $tmpXml = [System.IO.Path]::Combine($env:TEMP, "dlp-applocker.xml")
    $xmlContent = '<AppLockerPolicy Version="1"><RuleCollection Type="Exe" EnforcementMode="Enabled">'
    $xmlContent += '<FilePathRule Id="fd686d83-a829-4351-8ff4-27c7de5755d2" Name="Allow Admins" Description="" UserOrGroupSid="S-1-5-32-544" Action="Allow"><Conditions><FilePathCondition Path="*"/></Conditions></FilePathRule>'
    $xmlContent += '<FilePathRule Id="921cc481-6e17-4653-8f75-050b80acca20" Name="Allow Windows" Description="" UserOrGroupSid="S-1-1-0" Action="Allow"><Conditions><FilePathCondition Path="%WINDIR%\*"/></Conditions></FilePathRule>'
    $xmlContent += '<FilePathRule Id="a61c8b2c-a319-4cd0-9690-d2177cad7b51" Name="Allow ProgramFiles" Description="" UserOrGroupSid="S-1-1-0" Action="Allow"><Conditions><FilePathCondition Path="%PROGRAMFILES%\*"/></Conditions></FilePathRule>'
    $xmlContent += '</RuleCollection></AppLockerPolicy>'
    $xmlContent | Out-File -FilePath $tmpXml -Encoding UTF8 -Force
    Set-AppLockerPolicy -XmlPolicy $tmpXml -Merge -ErrorAction SilentlyContinue
    Remove-Item $tmpXml -Force -ErrorAction SilentlyContinue
    Write-Log "  AppLocker policy applied"
}

# ── SECTION 18: Daily Audit Report ───────────────────────────────────────────
Invoke-Step "Create scheduled daily audit report" {
    $rptDir = "$FileServerRoot\_AUDIT_LOGS"
    $sc = '$f="' + $rptDir + '\DLP-Audit-$(Get-Date -f yyyyMMdd).csv";'
    $sc += '$y=(Get-Date).AddDays(-1);'
    $sc += '$ev=Get-WinEvent -FilterHashtable @{LogName="Security";Id=4663;StartTime=$y} -EA SilentlyContinue;'
    $sc += '($ev|ForEach-Object{[pscustomobject]@{Time=$_.TimeCreated;Msg=$_.Message.Substring(0,[Math]::Min(200,$_.Message.Length))}})|Export-Csv $f -NoTypeInformation -Force'
    $sp = "C:\Windows\DLP-AuditReport.ps1"
    $sc | Out-File -FilePath $sp -Encoding UTF8 -Force
    $trigger   = New-ScheduledTaskTrigger -Daily -At "06:00AM"
    $action    = New-ScheduledTaskAction -Execute "powershell.exe" -Argument "-NonInteractive -File `"$sp`""
    $principal = New-ScheduledTaskPrincipal -UserId "SYSTEM" -RunLevel Highest
    Register-ScheduledTask -TaskName "DLP-DailyAuditReport" -Trigger $trigger `
        -Action $action -Principal $principal -Force | Out-Null
    Write-Log "  Scheduled: DLP-DailyAuditReport at 06:00 daily"
}

# ── SECTION 19: Summary ───────────────────────────────────────────────────────
Invoke-Step "Generate setup summary" {
    $qs = ($script:Employees | ForEach-Object { "$($_.Username)=$([math]::Round($_.QuotaBytes/1GB,0))GB" }) -join " | "
    $summary = [pscustomobject]@{
        SetupDate       = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
        Server          = $env:COMPUTERNAME
        Domain          = $script:DomainFQDN
        FileServerRoot  = $FileServerRoot
        Employees       = $script:Employees.Count
        Departments     = ($script:Departments -join " | ")
        SMBShares       = "Designs | Shared | Users"
        UsbBlocked      = "Yes -- server + GPO for workstations"
        AuditPolicy     = "Enabled Success+Failure"
        UserQuotas      = $qs
        DeptQuota       = "50 GB each"
        CredFile        = (Join-Path $PSScriptRoot "DLP-TempCredentials-DELETE-AFTER-USE.txt")
        LogFile         = $LogFile
    }
    $summary | Format-List
    $summary | Export-Csv -Path (Join-Path $PSScriptRoot "DLP-SetupSummary.csv") -NoTypeInformation -Force
}

Write-Host ""
Write-Host "  ============================================================" -ForegroundColor Green
Write-Host "   DLP SETUP COMPLETE" -ForegroundColor Green
Write-Host "  ============================================================" -ForegroundColor Green
Write-Host ""
Write-Host "  Next steps:" -ForegroundColor White
Write-Host "   1. Join workstations to domain: $($script:DomainFQDN)" -ForegroundColor Cyan
Write-Host "   2. Move workstation accounts in AD to: OU=DLP-Computers" -ForegroundColor Cyan
Write-Host "   3. Distribute passwords from DLP-TempCredentials file"    -ForegroundColor Cyan
Write-Host "   4. DELETE the DLP-TempCredentials file after!"             -ForegroundColor Red
Write-Host ""
Write-Log "========================================================"
Write-Log " DLP SETUP COMPLETE"
Write-Log " DELETE DLP-TempCredentials-DELETE-AFTER-USE.txt now!"
Write-Log "========================================================"
