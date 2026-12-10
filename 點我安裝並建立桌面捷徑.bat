@echo off
chcp 65001 >nul
setlocal

cd /d "%~dp0"
set "APP_DIR=%~dp0"

echo ========================================================
echo   MailVault 敦陽科技 - Windows 11 免封鎖一鍵安裝與啟動
echo ========================================================
echo.

:: 1. Detect official Python (python.org or Microsoft Store)
set "PY_CMD="
where py >nul 2>&1
if %errorlevel%==0 (
    py -3 --version >nul 2>&1
    if %errorlevel%==0 set "PY_CMD=py -3"
)
if "%PY_CMD%"=="" (
    where python >nul 2>&1
    if %errorlevel%==0 (
        python --version 2>&1 | findstr /R "Python 3\.1[1-9]" >nul
        if %errorlevel%==0 set "PY_CMD=python"
    )
)

if "%PY_CMD%"=="" (
    echo [提示] 偵測到您的電腦尚未安裝微軟官方 Python 3.12。
    echo        為通過 Windows 11 智慧型應用程式控制，請先安裝免費的官方 Python：
    echo        即將為您開啟 Microsoft Store，請點「取得」安裝完成後，再雙擊一次本檔案！
    echo.
    start "" "ms-windows-store://pdp/?ProductId=9NCVDN91XZQP"
    pause
    exit /b 0
)

echo [1/3] 已偵測到官方 Python (%PY_CMD%)，正在建立獨立執行環境...
if not exist ".venv\Scripts\python.exe" (
    %PY_CMD% -m venv .venv
    if %errorlevel% neq 0 goto :error
)

echo [2/3] 正在安裝 MailVault 所需套件（首次約需 30~60 秒）...
".venv\Scripts\python.exe" -m pip install --upgrade pip -q
".venv\Scripts\python.exe" -m pip install -e . -q
if %errorlevel% neq 0 goto :error

echo [3/3] 正在桌面建立「MailVault 敦陽科技」藍色圖示捷徑...
set "PYTHONW=%APP_DIR%.venv\Scripts\pythonw.exe"
set "ICON_PATH=%APP_DIR%packaging\icons\mailvault.ico"

powershell -NoProfile -Command "$ws = New-Object -ComObject WScript.Shell; $s = $ws.CreateShortcut([Environment]::GetFolderPath('Desktop') + '\MailVault 敦陽科技.lnk'); $s.TargetPath = '%PYTHONW%'; $s.Arguments = '-m mailvault.launcher'; $s.WorkingDirectory = '%APP_DIR%'; $s.IconLocation = '%ICON_PATH%'; $s.Description = 'MailVault 敦陽科技 個人郵件保險庫'; $s.Save()"

echo.
echo ========================================================
echo   ✅ 安裝完成！已在桌面建立「MailVault 敦陽科技」捷徑。
echo   正在為您啟動 MailVault（之後直接點桌面圖示即可開啟）...
echo ========================================================
start "" "%PYTHONW%" -m mailvault.launcher
timeout /t 3 >nul
exit /b 0

:error
echo.
echo ❌ 安裝過程發生錯誤，請確認網路連線正常，或截圖此畫面回報。
pause
exit /b 1
