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
echo    3. Create a desktop shortcut
echo.
pause

REM ── Check Python ──
echo.
echo  [1/3] Checking Python...
python --version >nul 2>&1
if errorlevel 1 (
    echo  Python not found. Downloading installer...
    echo.
    echo  Please install Python from https://www.python.org/downloads/
    echo  Make sure to tick "Add Python to PATH" during install.
    echo  Then re-run this installer.
    echo.
    start https://www.python.org/downloads/
    pause
    exit /b 1
)
python --version
echo  Python OK.

REM ── Install packages ──
echo.
echo  [2/3] Installing required packages...
pip install openpyxl requests browser_cookie3 urllib3 --upgrade -q --disable-pip-version-check
if errorlevel 1 (
    echo  [WARN] Some packages may not have installed correctly.
    echo         The tool may still work for core functionality.
)
echo  Packages installed.

REM ── Create desktop shortcut ──
echo.
echo  [3/3] Creating desktop shortcut...
set SCRIPT_DIR=%~dp0
set SHORTCUT=%USERPROFILE%\Desktop\BRS1 Staffing Tool.lnk
set TARGET=%SCRIPT_DIR%run.bat

powershell -Command "$ws = New-Object -ComObject WScript.Shell; $s = $ws.CreateShortcut('%SHORTCUT%'); $s.TargetPath = '%TARGET%'; $s.WorkingDirectory = '%SCRIPT_DIR%'; $s.Description = 'BRS1 CPT Staffing Tool'; $s.Save()"

if exist "%SHORTCUT%" (
    echo  Desktop shortcut created: "BRS1 Staffing Tool"
) else (
    echo  [WARN] Could not create shortcut automatically.
    echo         You can run the tool directly from: %SCRIPT_DIR%run.bat
)

echo.
echo  ================================================
echo  SETUP COMPLETE
echo.
echo  Next steps:
echo    1. Add your GitHub token to: %SCRIPT_DIR%token.txt
echo       (Create the file if it doesn't exist, paste token on line 1)
echo.
echo    2. Double-click "BRS1 Staffing Tool" on your desktop to run
echo.
echo    3. Make sure Book.xlsx is open and staffing is filled in
echo       before running the tool
echo  ================================================
echo.
pause
