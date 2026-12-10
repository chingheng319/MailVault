#!/usr/bin/env bash
set -euo pipefail

cd "$(dirname "$0")/.."
echo "==> 同步依賴套件（含 PyInstaller）..."
uv sync --extra dev

echo "==> 開始打包 macOS MailVault.app..."
uv run pyinstaller --noconfirm --clean packaging/mailvault.spec

echo "==> 清理擴充屬性並進行本機簽章..."
xattr -cr dist/MailVault.app || true
codesign --force --deep --sign - dist/MailVault.app 2>/dev/null || true

echo "==> 自動更新 /Applications/MailVault.app（不影響既有設定與郵件資料）..."
pkill -f "/Applications/MailVault.app" 2>/dev/null || true
rm -rf /Applications/MailVault.app
cp -R dist/MailVault.app /Applications/MailVault.app
xattr -cr /Applications/MailVault.app || true
codesign --force --deep --sign - /Applications/MailVault.app 2>/dev/null || true

echo "==> 同步產出最新 Windows 打包套件 (dist/MailVault-Windows-Builder.zip)..."
./packaging/make_windows_kit.sh

echo ""
echo "✅ 打包與升級完成！直接雙擊桌面或應用程式中的 MailVault 圖示即可啟動最新版。"
