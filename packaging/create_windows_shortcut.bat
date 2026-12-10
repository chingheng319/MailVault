@echo off
chcp 65001 >nul
setlocal
set "APP_DIR=%~dp0"
set "EXE_PATH=%APP_DIR%MailVault.exe"

if not exist "%EXE_PATH%" (
    echo 找不到 MailVault.exe，請確認此檔案與 MailVault.exe 放在同一個資料夾內。
    pause
    exit /b 1
)

powershell -NoProfile -Command "$ws = New-Object -ComObject WScript.Shell; $s = $ws.CreateShortcut([Environment]::GetFolderPath('Desktop') + '\MailVault 敦陽科技.lnk'); $s.TargetPath = '%EXE_PATH%'; $s.WorkingDirectory = '%APP_DIR%'; $s.IconLocation = '%EXE_PATH%,0'; $s.Description = 'MailVault 敦陽科技 個人郵件保險庫'; $s.Save()"

echo.
echo ✅ 已在您的桌面建立「MailVault 敦陽科技」捷徑圖示！
echo 以後直接雙擊桌面圖示就能啟動系統。
pause
