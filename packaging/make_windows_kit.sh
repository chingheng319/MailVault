#!/usr/bin/env bash
set -euo pipefail

cd "$(dirname "$0")/.."
OUT_ZIP="$(pwd)/dist/MailVault-Windows-Builder.zip"
STAGE_DIR="$(mktemp -d)"
PKG_ROOT="$STAGE_DIR/MailVault-Windows-Builder"

mkdir -p "$PKG_ROOT" dist

# Copy only clean source files (exclude __pycache__, .venv, dist, build, vault_data)
rsync -a --exclude '__pycache__' --exclude '*.pyc' --exclude '.DS_Store' backend "$PKG_ROOT/"
rsync -a --exclude '__pycache__' --exclude '*.pyc' --exclude '.DS_Store' packaging "$PKG_ROOT/"
cp pyproject.toml README.md "$PKG_ROOT/"

# Put a top-level one-click launcher right in the root folder for Windows
cat <<'EOF' > "$PKG_ROOT/點我打包Windows版.bat"
@echo off
call "%~dp0packaging\build_windows.bat"
EOF

rm -f "$OUT_ZIP"
(cd "$STAGE_DIR" && zip -qr "$OUT_ZIP" "MailVault-Windows-Builder")
rm -rf "$STAGE_DIR"

echo "✅ 已產出乾淨的 Windows 打包套件：$OUT_ZIP"
ls -lh "$OUT_ZIP"
