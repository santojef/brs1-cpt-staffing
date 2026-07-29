@echo off
title BRS1 CPT Staffing Tool
color 0A
echo.
echo  ================================================
echo    BRS1 CPT Staffing Tool - Avonmouth FC
echo  ================================================
echo.

REM Check Python is installed
python --version >nul 2>&1
if errorlevel 1 (
    echo  [ERROR] Python not found. Please run install.bat first.
    pause
    exit /b 1
)

REM Check we're in the right directory
if not exist "%~dp0engine.py" (
    echo  [ERROR] engine.py not found. Run from the correct folder.
    pause
    exit /b 1
)

cd /d "%~dp0"

REM Install dependencies quietly if needed
pip install openpyxl requests browser_cookie3 urllib3 -q --disable-pip-version-check 2>nul

echo  Running assignment engine...
echo.
python engine.py

echo.
echo  ================================================
echo  Press any key to close, or re-run to refresh.
echo  ================================================
pause
