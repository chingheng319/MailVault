"""Cross-platform user configuration (stored separately from the app binary & data vault)."""

from __future__ import annotations

import json
import os
import platform
import shutil
import sqlite3
from pathlib import Path
from typing import Any


def get_app_config_dir() -> Path:
    """Return OS-standard per-user config directory so app upgrades never touch user settings."""
    sys_name = platform.system()
    if sys_name == "Darwin":
        base = Path.home() / "Library" / "Application Support" / "MailVault"
    elif sys_name == "Windows":
        appdata = os.environ.get("APPDATA")
        base = Path(appdata) / "MailVault" if appdata else Path.home() / "AppData" / "Roaming" / "MailVault"
    else:
        base = Path.home() / ".config" / "mailvault"
    base.mkdir(parents=True, exist_ok=True)
    return base


def get_config_file_path() -> Path:
    return get_app_config_dir() / "config.json"


def load_user_config() -> dict[str, Any]:
    cfg_path = get_config_file_path()
    if not cfg_path.exists():
        return {}
    try:
        return json.loads(cfg_path.read_text(encoding="utf-8"))
    except Exception:
        return {}


def save_user_config(updates: dict[str, Any]) -> dict[str, Any]:
    cfg = load_user_config()
    cfg.update(updates)
    cfg_path = get_config_file_path()
    cfg_path.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
    return cfg


def resolve_data_dir(cli_data_dir: str | None = None) -> Path:
    """Resolve the active vault data directory with safe precedence:
    1. Explicit CLI flag (--data-dir) or MAILVAULT_DATA_DIR env var
    2. Saved user config (~Library/Application Support/MailVault/config.json or %APPDATA%)
    3. Existing ./vault_data/vault.db in current working directory (dev continuity)
    4. Default OS user Documents/MailVault_Data (safe for packaged app upgrades)
    """
    if cli_data_dir:
        return Path(cli_data_dir).expanduser().resolve()

    env_dir = os.environ.get("MAILVAULT_DATA_DIR")
    if env_dir:
        return Path(env_dir).expanduser().resolve()

    cfg = load_user_config()
    if cfg.get("data_dir"):
        return Path(str(cfg["data_dir"])).expanduser().resolve()

    local_dev = Path("./vault_data").resolve()
    if (local_dev / "vault.db").exists():
        return local_dev

    return (Path.home() / "Documents" / "MailVault_Data").resolve()


def hot_backup_vault(src_conn: sqlite3.Connection, src_dir: Path, dest_dir: Path) -> Path:
    """Perform a safe online backup of vault.db + eml/ + blobs/ while MailVault is running."""
    dest = dest_dir.expanduser().resolve()
    if dest == src_dir.resolve():
        raise ValueError("備份目標不可與目前資料目錄相同")
    dest.mkdir(parents=True, exist_ok=True)

    # 1. SQLite online backup API (safe even during WAL writes)
    dest_db = dest / "vault.db"
    dst_conn = sqlite3.connect(dest_db)
    try:
        src_conn.backup(dst_conn)
    finally:
        dst_conn.close()

    # 2. Copy immutable .eml.zst and deduplicated blobs (skip already-copied files for speed)
    for sub in ("eml", "blobs"):
        src_sub = src_dir / sub
        if not src_sub.exists():
            continue
        dst_sub = dest / sub
        for root, _, files in os.walk(src_sub):
            rel = Path(root).relative_to(src_sub)
            target_root = dst_sub / rel
            target_root.mkdir(parents=True, exist_ok=True)
            for fname in files:
                if fname.endswith(".tmp"):
                    continue
                s_file = Path(root) / fname
                d_file = target_root / fname
                if not d_file.exists():
                    shutil.copy2(s_file, d_file)

    return dest
