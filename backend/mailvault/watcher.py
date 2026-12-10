"""Auto-discovery of local mail backups and desktop drop-folder auto-archiving watcher."""

from __future__ import annotations

import os
import platform
import shutil
import subprocess
import threading
import time
from pathlib import Path
from typing import Any, Callable

from mailvault.db import MailVaultDB
from mailvault.importers import import_path

SUPPORTED_EXTS = {".eml", ".olm", ".mbox"}
DEFAULT_DROP_FOLDER_NAME = "把信拖進這裡歸檔"


def get_default_drop_folder() -> Path:
    return Path.home() / "Desktop" / DEFAULT_DROP_FOLDER_NAME


def open_folder_in_os(folder: Path) -> None:
    folder.mkdir(parents=True, exist_ok=True)
    sys_name = platform.system()
    if sys_name == "Darwin":
        subprocess.Popen(["open", str(folder)])
    elif sys_name == "Windows":
        os.startfile(str(folder))  # type: ignore[attr-defined]
    else:
        subprocess.Popen(["xdg-open", str(folder)])


def discover_local_mail_files(max_depth: int = 3, max_results: int = 200) -> list[dict[str, Any]]:
    """Scan common user folders (Desktop, Documents, Downloads) for mail files/backups."""
    home = Path.home()
    roots = [
        ("桌面", home / "Desktop"),
        ("文件", home / "Documents"),
        ("下載項目", home / "Downloads"),
    ]

    found_by_dir: dict[Path, dict[str, Any]] = {}
    total_files = 0

    for label, root in roots:
        if not root.exists() or not root.is_dir():
            continue
        root_depth = len(root.parts)
        for dirpath, dirnames, filenames in os.walk(root):
            cur = Path(dirpath)
            # Skip hidden dirs and already-processed dropbox folders
            dirnames[:] = [
                d for d in dirnames
                if not d.startswith(".") and d not in {"已完成歸檔", "node_modules", ".venv"}
            ]
            if len(cur.parts) - root_depth >= max_depth:
                dirnames[:] = []

            for fname in filenames:
                ext = Path(fname).suffix.lower()
                if ext not in SUPPORTED_EXTS:
                    continue
                fpath = cur / fname
                try:
                    size = fpath.stat().st_size
                except OSError:
                    continue

                if ext in {".olm", ".mbox"}:
                    # Show archive files individually
                    key = fpath
                    found_by_dir[key] = {
                        "label": f"{label} / {fname}",
                        "kind": "Outlook 郵件備份檔" if ext == ".olm" else "郵件封存檔",
                        "path": str(fpath),
                        "file_count": 1,
                        "total_bytes": size,
                    }
                else:
                    # Group .eml files by containing folder
                    entry = found_by_dir.get(cur)
                    if entry is None:
                        rel_display = cur.relative_to(root).as_posix() if cur != root else ""
                        pretty = f"{label} / {rel_display}" if rel_display else label
                        entry = {
                            "label": pretty,
                            "kind": "郵件資料夾",
                            "path": str(cur),
                            "file_count": 0,
                            "total_bytes": 0,
                        }
                        found_by_dir[cur] = entry
                    entry["file_count"] += 1
                    entry["total_bytes"] += size

                total_files += 1
                if total_files >= max_results:
                    break
            if total_files >= max_results:
                break

    items = list(found_by_dir.values())
    items.sort(key=lambda x: x["file_count"], reverse=True)
    return items


class DropFolderWatcher:
    """Lightweight polling watcher that auto-imports any mail dropped into the Desktop folder."""

    def __init__(
        self,
        db: MailVaultDB,
        *,
        on_archived: Callable[[str], None] | None = None,
        folder: Path | None = None,
        poll_interval: float = 2.0,
    ) -> None:
        self.db = db
        self.on_archived = on_archived
        self.folder = (folder or get_default_drop_folder()).expanduser().resolve()
        self.poll_interval = poll_interval
        self._stop_event = threading.Event()
        self._thread: threading.Thread | None = None
        self.total_auto_imported = 0

    @property
    def is_running(self) -> bool:
        return self._thread is not None and self._thread.is_alive()

    def start(self) -> Path:
        self.folder.mkdir(parents=True, exist_ok=True)
        if not self.is_running:
            self._stop_event.clear()
            self._thread = threading.Thread(target=self._loop, daemon=True)
            self._thread.start()
        return self.folder

    def stop(self) -> None:
        self._stop_event.set()
        if self._thread is not None:
            self._thread.join(timeout=3.0)

    def scan_once(self) -> int:
        if not self.folder.exists():
            return 0
        done_dir = self.folder / "已完成歸檔"
        imported_now = 0

        for item in list(self.folder.iterdir()):
            if item.name.startswith(".") or item.name == "已完成歸檔":
                continue
            if item.is_file() and item.suffix.lower() not in SUPPORTED_EXTS:
                continue

            summary = import_path(self.db, item, on_archived=self.on_archived)
            if summary.imported > 0 or summary.skipped > 0:
                imported_now += summary.imported
                self.total_auto_imported += summary.imported
                done_dir.mkdir(exist_ok=True)
                target = done_dir / item.name
                if target.exists():
                    target = done_dir / f"{int(time.time())}_{item.name}"
                try:
                    shutil.move(str(item), str(target))
                except Exception:
                    pass

        return imported_now

    def _loop(self) -> None:
        while not self._stop_event.is_set():
            try:
                self.scan_once()
            except Exception:
                pass
            self._stop_event.wait(self.poll_interval)
