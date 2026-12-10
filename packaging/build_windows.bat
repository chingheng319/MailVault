@echo off
chcp 65001 >nul
setlocal

cd /d "%~dp0\.."
echo ====================================================
echo   MailVault 敦陽科技 - Windows 獨立版一鍵打包工具
echo ====================================================

where uv >nul 2>&1
if %errorlevel%==0 (
    echo [1/2] 使用 uv 安裝依賴並開始打包...
    uv sync --extra dev
    if %errorlevel% neq 0 goto :error
    uv run pyinstaller --noconfirm --clean packaging\mailvault.spec
    if %errorlevel% neq 0 goto :error
) else (
    echo [1/2] 未偵測到 uv，改用本機 Python 虛擬環境打包...
    if not exist ".venv-win" (
        python -m venv .venv-win
        if %errorlevel% neq 0 goto :error
    )
    call .venv-win\Scripts\activate.bat
    pip install --upgrade pip
    pip install -e ".[dev]"
    if %errorlevel% neq 0 goto :error
    pyinstaller --noconfirm --clean packaging\mailvault.spec
    if %errorlevel% neq 0 goto :error
)

echo [2/2] 複製「建立桌面捷徑」工具到輸出資料夾...
copy /Y packaging\create_windows_shortcut.bat "dist\MailVault\點我建立桌面捷徑.bat" >nul

echo.
echo ====================================================
echo   ✅ Windows 打包完成！
echo   輸出位置：dist\MailVault\MailVault.exe
echo   （將整個 dist\MailVault 資料夾壓縮成 .zip 發給同事，解壓後雙擊「點我建立桌面捷徑.bat」就能在桌面產生圖示！）
echo ====================================================
pause
exit /b 0

:error
echo.
echo ❌ 打包過程發生錯誤，請確認電腦已安裝 Python 3.11+ 或 uv。
pause
exit /b 1
