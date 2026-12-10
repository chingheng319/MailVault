@echo off
setlocal
cd /d "%~dp0"

echo ========================================================
echo   MailVault - Windows 11 Setup and Launcher
echo ========================================================
echo.

set "PY_CMD="
        if not errorlevel 1 set "PY_CMD=%%C"
if "%PY_CMD%"=="" (
    python3.12 --version >nul 2>&1
    if not errorlevel 1 set "PY_CMD=python3.12"
if "%PY_CMD%"=="" (
    python3.13 --version >nul 2>&1
    if not errorlevel 1 set "PY_CMD=python3.13"
if "%PY_CMD%"=="" (
    python3.11 --version >nul 2>&1
    if not errorlevel 1 set "PY_CMD=python3.11"
if "%PY_CMD%"=="" (
    python3 --version >nul 2>&1
    if not errorlevel 1 set "PY_CMD=python3"
if "%PY_CMD%"=="" (
    py -3 --version >nul 2>&1
    if not errorlevel 1 set "PY_CMD=py -3"
if "%PY_CMD%"=="" (
    python --version >nul 2>&1
    if not errorlevel 1 set "PY_CMD=python"

if "%PY_CMD%"=="" (
    echo [INFO] Official Python 3.12 not found.
    echo        Opening Microsoft Store... Please click Get/Install, then run this file again.
    start "" "ms-windows-store://pdp/?ProductId=9NCVDN91XZQP"
    pause
    exit /b 0

echo [1/3] Creating virtual environment using %PY_CMD% ...
if not exist ".venv\Scripts\python.exe" (
    %PY_CMD% -m venv .venv
    if errorlevel 1 goto :error

echo [2/3] Installing MailVault packages (first run takes 30-60s)...
".venv\Scripts\python.exe" -m pip install --upgrade pip -q
".venv\Scripts\python.exe" -m pip install -e . -q
if errorlevel 1 goto :error

echo [3/3] Creating Desktop shortcut and launching MailVault...
".venv\Scripts\python.exe" packaging\win_setup.py
if errorlevel 1 goto :error

echo.
echo [DONE] MailVault is starting in your browser!
timeout /t 3 >nul
exit /b 0

:error
echo.
echo [ERROR] Setup failed. Please check internet connection or Python 3.11+ installation.
pause
exit /b 1
