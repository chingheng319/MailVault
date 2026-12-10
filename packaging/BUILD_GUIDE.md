# MailVault 跨平台打包與分發指南

## 1. 打包 macOS 版本（`.app`）
在 Mac 終端機執行：
```bash
cd /Users/chingheng/Documents/AI_Project/MailVault
chmod +x packaging/build_mac.sh
./packaging/build_mac.sh
```
產出：`dist/MailVault.app`（雙擊即可啟動，自動開啟瀏覽器並預設將資料存於 `~/Documents/MailVault_Data`）。

---

## 2. 打包 Windows 版本（`.exe`）
> PyInstaller 需在 Windows 環境下編譯 `.exe`。

1. 將 `MailVault` 專案資料夾複製到你的 Windows 電腦（**不需要**複製 `.venv`、`dist`、`build` 與 `vault_data`）。
2. 確認 Windows 已安裝 Python 3.11+（或 `uv`）。
3. 直接雙擊 **`packaging\build_windows.bat`**。
4. 完成後會產生 **`dist\MailVault\MailVault.exe`**。
5. 要發給其他 Windows 同事時：把整個 **`dist\MailVault`** 資料夾壓縮成 `MailVault-Win.zip`，同事解壓後雙擊 `MailVault.exe` 就能直接用（**完全不用裝 Python**）！

---

## 3. 資料目錄與換版升級說明
- 預設存放目錄：
  - **Windows**：`C:\Users\<帳號>\Documents\MailVault_Data`
  - **macOS**：`~/Documents/MailVault_Data`
- 使用者可在右上角 **「⚙️ 設定」** 隨時更改存放目錄（例如改到 `D:\MailVault_Data`）或一鍵安全熱備份。
- 日後發新版時，同事只需覆蓋 `MailVault.app` 或 `dist\MailVault` 資料夾，所有歷史信件、附件、標籤與分類 Policy **100% 保留不受影響**。
