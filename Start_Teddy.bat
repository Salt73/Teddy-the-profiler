@echo off
setlocal
title Teddy the Profiler - Launcher
cd /d "%~dp0"

echo ==================================================
echo   Teddy the Profiler - One-Click Setup ^& Launch
echo ==================================================
echo.

:: Locate Python (prefer py launcher, fall back to python)
where py >nul 2>nul
if %errorlevel%==0 (
    set "PY_CMD=py -3"
) else (
    where python >nul 2>nul
    if %errorlevel%==0 (
        set "PY_CMD=python"
    ) else (
        echo [!] Python 3.10+ was not found on this computer.
        echo.
        echo Please download Python from: https://www.python.org/downloads/
        echo Make sure to tick "Add python.exe to PATH" during installation,
        echo then double-click Start_Teddy.bat again!
        echo.
        pause
        exit /b 1
    )
)

:: Create isolated virtual environment on first run
if not exist "venv\Scripts\python.exe" (
    echo [1/2] Creating Teddy's cozy environment ^(first time only^)...
    %PY_CMD% -m venv venv
    if errorlevel 1 (
        echo [!] Failed to create virtual environment.
        pause
        exit /b 1
    )
)

:: Install / verify Teradata driver
echo [2/2] Checking Teradata driver ^(requirements.txt^)...
"venv\Scripts\python.exe" -c "import teradatasql" >nul 2>nul
if errorlevel 1 (
    "venv\Scripts\python.exe" -m pip install --quiet --upgrade pip
    "venv\Scripts\python.exe" -m pip install -r requirements.txt
    if errorlevel 1 (
        echo [!] Could not install requirements. Check your internet connection and try again.
        pause
        exit /b 1
    )
)

echo.
echo Waking Teddy up... You can close this window if it stays open.
start "" "venv\Scripts\pythonw.exe" "teddy.pyw"
exit /b 0
