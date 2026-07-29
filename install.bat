@echo off
title BRS1 Staffing Tool - Installer
color 0B
echo.
echo  ================================================
echo    BRS1 CPT Staffing Tool - INSTALLER
echo    Avonmouth FC - BRS1
echo  ================================================
echo.
echo  This installer will:
echo    1. Check Python is installed
echo    2. Install required Python packages
echo    3. Authenticate with Microsoft 365
echo    4. Create a desktop shortcut
echo.
pause

REM ── Check Python ──
echo.
echo  [1/4] Checking Python...
python --version >nul 2>&1
if errorlevel 1 (
    echo  Python not found. Please install from https://www.python.org/downloads/
    echo  Tick "Add Python to PATH" during install, then re-run this installer.
    start https://www.python.org/downloads/
    pause
    exit /b 1
)
python --version
echo  Python OK.

REM ── Install packages ──
echo.
echo  [2/4] Installing required packages...
pip install openpyxl requests browser_cookie3 urllib3 msal --upgrade -q --disable-pip-version-check
echo  Packages installed.

REM ── M365 Auth ──
echo.
echo  [3/4] Setting up Microsoft 365 access...
echo  A browser window will open. Sign in with your Amazon account.
echo  This is a one-time step to allow reading the Staffing Board from SharePoint.
echo.
cd /d "%~dp0"
python m365_auth.py
echo.
echo  M365 auth step complete.

REM ── Create desktop shortcut ──
echo.
echo  [4/4] Creating desktop shortcut...
set SCRIPT_DIR=%~dp0
set SHORTCUT=%USERPROFILE%\Desktop\BRS1 Staffing Tool.lnk
set TARGET=%SCRIPT_DIR%run.bat

powershell -Command "$ws = New-Object -ComObject WScript.Shell; $s = $ws.CreateShortcut('%SHORTCUT%'); $s.TargetPath = '%TARGET%'; $s.WorkingDirectory = '%SCRIPT_DIR%'; $s.Description = 'BRS1 CPT Staffing Tool'; $s.Save()"

if exist "%SHORTCUT%" (
    echo  Desktop shortcut created.
) else (
    echo  [WARN] Shortcut not created — run %SCRIPT_DIR%run.bat directly.
)

echo.
echo  ================================================
echo  SETUP COMPLETE
echo.
echo  How to use each shift:
echo    1. Make sure Staffing Board is filled in by 19:00
echo    2. Double-click "BRS1 Staffing Tool" on desktop
echo    3. TV board updates within 15 seconds
echo    4. Re-run any time staffing changes
echo  ================================================
echo.
pause
