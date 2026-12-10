"""Background worker that extracts searchable text from deferred attachment blobs."""

from __future__ import annotations

import threading
from typing import Any

from mailvault.db import MailVaultDB


class AttachmentIndexer:
    """Continuously indexes pending attachment blobs in the background without blocking email sync."""

    def __init__(self, db: MailVaultDB, idle_interval: float = 2.0) -> None:
        self.db = db
        self.idle_interval = idle_interval
        self._stop_event = threading.Event()
        self._thread: threading.Thread | None = None
        self.active: bool = False
        self.current_file: str = ""
        self.session_processed: int = 0

    def start(self) -> None:
        if self._thread is not None and self._thread.is_alive():
            return
        self._stop_event.clear()
        self._thread = threading.Thread(target=self._loop, daemon=True)
        self._thread.start()

    def stop(self) -> None:
        self._stop_event.set()
        if self._thread is not None:
            self._thread.join(timeout=3.0)

    def get_status(self) -> dict[str, Any]:
        stats = self.db.get_attachment_index_stats()
        total = stats["total_blobs"]
        indexed = stats["indexed_blobs"]
        pending = stats["pending_blobs"]
        pct = round((indexed / total) * 100, 1) if total > 0 else 100.0
        return {
            "active": self.active and pending > 0,
            "current_file": self.current_file if pending > 0 else "",
            "total_blobs": total,
            "indexed_blobs": indexed,
            "pending_blobs": pending,
            "percent": pct,
            "session_processed": self.session_processed,
        }

    def _loop(self) -> None:
        while not self._stop_event.is_set():
            try:
                fname = self.db.index_next_pending_blob()
                if fname is not None:
                    self.active = True
                    self.current_file = fname
                    self.session_processed += 1
                    continue
                self.active = False
                self.current_file = ""
            except Exception:
                self.active = False
                self.current_file = ""
            self._stop_event.wait(self.idle_interval)
