@echo off
title DLP Setup Launcher
color 1F
cls
echo.
echo  ============================================================
echo   DLP Full Setup Launcher
echo   Data Loss Prevention - Windows Server 2022
echo  ============================================================
echo.

:: Check admin rights
net session >nul 2>&1
if %errorLevel% neq 0 (
    echo  ERROR: Right-click this file and choose "Run as Administrator"
    echo.
    pause
    exit /b 1
)

:: Check files exist
set "SCRIPTDIR=%~dp0"
if not exist "%SCRIPTDIR%DLP-Setup.ps1" (
    echo  ERROR: DLP-Setup.ps1 not found in %SCRIPTDIR%
    pause
    exit /b 1
)
if not exist "%SCRIPTDIR%DLP-Employees.xlsx" (
    echo  ERROR: DLP-Employees.xlsx not found in %SCRIPTDIR%
    pause
    exit /b 1
)

echo  Before continuing, make sure DLP-Employees.xlsx is filled.
echo.
pause

:: ── Question 1: File server root ──────────────────────────────────────────────
cls
echo.
echo  ============================================================
echo   STEP 1 of 4 — Where should the secure files be stored?
echo  ============================================================
echo.
echo  Enter the folder path for secure design files.
echo.
echo  Examples:
echo    C:\SecureDesigns        (test server, single disk)
echo    D:\SecureDesigns        (production, data disk)
echo    E:\CompanyFiles\DLP     (custom path)
echo.
echo  Press ENTER to use the default: C:\SecureDesigns
echo.
set /p FILE_ROOT="  Folder path: "
if "%FILE_ROOT%"=="" set "FILE_ROOT=C:\SecureDesigns"
echo.
echo  Will use: %FILE_ROOT%
echo.
pause

:: ── Question 2: Domain name ───────────────────────────────────────────────────
cls
echo.
echo  ============================================================
echo   STEP 2 of 4 — What is your company domain name?
echo  ============================================================
echo.
echo  This is the Active Directory domain that will be created.
echo.
echo  Examples:
echo    company.local
echo    mycompany.local
echo    designstudio.local
echo.
echo  Press ENTER to use the default: company.local
echo.
set /p DOMAIN_NAME="  Domain name: "
if "%DOMAIN_NAME%"=="" set "DOMAIN_NAME=company.local"

:: Extract NetBIOS name (part before the dot)
for /f "tokens=1 delims=." %%A in ("%DOMAIN_NAME%") do set "DOMAIN_NB=%%A"
:: Convert to uppercase
for /f "usebackq delims=" %%A in (`powershell -Command "'%DOMAIN_NB%'.ToUpper()"`) do set "DOMAIN_NB=%%A"

echo.
echo  Domain : %DOMAIN_NAME%
echo  NetBIOS: %DOMAIN_NB%
echo.
pause

:: ── Question 3: Department quota ──────────────────────────────────────────────
cls
echo.
echo  ============================================================
echo   STEP 3 of 4 — Storage limit per department folder
echo  ============================================================
echo.
echo  This is the maximum storage for each department's shared folder.
echo  Enter the number in GB (gigabytes).
echo.
echo  Examples:
echo    50       =   50 GB  (small team / test)
echo    500      =  500 GB  (medium team)
echo    2000     =    2 TB  (large team)
echo    5000     =    5 TB  (enterprise)
echo.
echo  Press ENTER to use the default: 50 GB
echo.
set /p DEPT_QUOTA="  Department quota (GB): "
if "%DEPT_QUOTA%"=="" set "DEPT_QUOTA=50"
echo.
echo  Department quota: %DEPT_QUOTA% GB
echo.
pause

:: ── Question 4: Default user quota ───────────────────────────────────────────
cls
echo.
echo  ============================================================
echo   STEP 4 of 4 — Default personal folder size per user
echo  ============================================================
echo.
echo  Each user gets a private folder (H: drive). This is the default
echo  size if no quota is set in the Excel file (column J).
echo.
echo  Note: You can override this per-user in the Excel Quota column.
echo.
echo  Examples:
echo    20       =  20 GB  (small / test)
echo    100      = 100 GB  (standard)
echo    500      = 500 GB  (power users)
echo    1000     =   1 TB  (designers with large files)
echo.
echo  Press ENTER to use the default: 20 GB
echo.
set /p USER_QUOTA="  Default user quota (GB): "
if "%USER_QUOTA%"=="" set "USER_QUOTA=20"
echo.
echo  Default user quota: %USER_QUOTA% GB
echo.
pause

:: ── Confirmation screen ───────────────────────────────────────────────────────
cls
echo.
echo  ============================================================
echo   Review your settings before starting
echo  ============================================================
echo.
echo   Secure files folder  : %FILE_ROOT%
echo   Domain name          : %DOMAIN_NAME%
echo   NetBIOS name         : %DOMAIN_NB%
echo   Department quota     : %DEPT_QUOTA% GB per department
echo   Default user quota   : %USER_QUOTA% GB per user
echo   Excel file           : %SCRIPTDIR%DLP-Employees.xlsx
echo.
echo  ============================================================
echo.
echo  Press ENTER to START or close this window to cancel.
echo.
pause

:: ── Run the script ────────────────────────────────────────────────────────────
cls
echo.
echo  Starting DLP setup... please wait, this may take a few minutes.
echo  Do NOT close this window.
echo.

powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%SCRIPTDIR%DLP-Setup.ps1" ^
    -ExcelPath "%SCRIPTDIR%DLP-Employees.xlsx" ^
    -FileServerRoot "%FILE_ROOT%" ^
    -DomainName "%DOMAIN_NAME%" ^
    -DomainNetbios "%DOMAIN_NB%" ^
    -DeptQuotaGB %DEPT_QUOTA% ^
    -DefaultUserQuotaGB %USER_QUOTA%

:: ── Result ────────────────────────────────────────────────────────────────────
echo.
echo  ============================================================
if %errorLevel% equ 0 (
    echo   Setup completed successfully!
    echo.
    echo   Next steps:
    echo    1. Check DLP-TempCredentials-DELETE-AFTER-USE.txt
    echo    2. Distribute passwords to employees
    echo    3. DELETE that file immediately after
    echo    4. Join workstations to domain: %DOMAIN_NAME%
) else (
    echo   Setup encountered errors.
    echo   Check the log file in: %SCRIPTDIR%
    echo   Look for [ERROR] lines in the latest DLP-Setup-*.log file
)
echo  ============================================================
echo.
pause
