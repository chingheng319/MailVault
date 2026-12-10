# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller spec for MailVault (builds MailVault.app on macOS, MailVault.exe on Windows)."""

import sys
from pathlib import Path

ROOT = Path(SPECPATH).parent
BACKEND = ROOT / "backend"
STATIC_DIR = BACKEND / "mailvault" / "static"
ICONS_DIR = ROOT / "packaging" / "icons"
WIN_ICON = str(ICONS_DIR / "mailvault.ico") if (ICONS_DIR / "mailvault.ico").exists() else None
MAC_ICON = str(ICONS_DIR / "mailvault.icns") if (ICONS_DIR / "mailvault.icns").exists() else None

hiddenimports = [
    "uvicorn.logging",
    "uvicorn.loops",
    "uvicorn.loops.auto",
    "uvicorn.protocols",
    "uvicorn.protocols.http",
    "uvicorn.protocols.http.auto",
    "uvicorn.protocols.websockets",
    "uvicorn.protocols.websockets.auto",
    "uvicorn.lifespan",
    "uvicorn.lifespan.on",
    "multipart",
    "python_multipart",
    "zstandard",
    "pypdf",
    "docx",
    "openpyxl",
    "pptx",
]

a = Analysis(
    [str(BACKEND / "mailvault" / "launcher.py")],
    pathex=[str(BACKEND)],
    binaries=[],
    datas=[(str(STATIC_DIR), "mailvault/static")],
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=["tkinter", "matplotlib", "numpy", "scipy", "pandas"],
    noarchive=False,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="MailVault",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=(sys.platform == "win32"),  # Windows keeps a minimal status window so user knows it's running & can close it cleanly
    icon=WIN_ICON if sys.platform == "win32" else MAC_ICON,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    name="MailVault",
)

if sys.platform == "darwin":
    app = BUNDLE(
        coll,
        name="MailVault.app",
        icon=MAC_ICON,
        bundle_identifier="com.sti.mailvault",
        info_plist={
            "CFBundleName": "MailVault",
            "CFBundleDisplayName": "MailVault 敦陽科技",
            "CFBundleShortVersionString": "0.3.1",
            "NSHighResolutionCapable": True,
            "NSAppleEventsUsageDescription": "MailVault 需要透過系統自動化介面讀取本機 Apple 郵件或 Outlook 進行郵件歸檔與開啟回覆草稿。",
        },
    )
