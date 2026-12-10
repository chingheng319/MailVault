"""SQLite metadata store, tag/policy storage, and FTS5 trigram full-text search index."""

from __future__ import annotations

import json
import re
import sqlite3
import threading
import uuid
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from mailvault.extractors import extract_text_from_attachment
from mailvault.parser import ParsedMessage, parse_mime_bytes
from mailvault.storage import VaultStorage


_THREAD_PREFIX_RE = re.compile(
    r"^\s*((re|fw|fwd|回覆|轉寄|回复|转发)\s*[:：]\s*)+",
    flags=re.IGNORECASE,
)

FILE_TYPE_EXTENSIONS: dict[str, tuple[str, ...]] = {
    "pdf": (".pdf",),
    "excel": (".xls", ".xlsx", ".xlsm", ".csv"),
    "word": (".doc", ".docx", ".rtf"),
    "ppt": (".ppt", ".pptx"),
    "image": (".png", ".jpg", ".jpeg", ".gif", ".webp", ".bmp"),
    "zip": (".zip", ".rar", ".7z", ".tar", ".gz"),
}


def normalize_thread_subject(subject: str | None) -> str:
    cleaned = _THREAD_PREFIX_RE.sub("", (subject or "").strip()).strip()
    return cleaned.lower() or "(無主旨)"


SCHEMA_SQL = """
PRAGMA journal_mode = WAL;
PRAGMA foreign_keys = ON;

CREATE TABLE IF NOT EXISTS messages (
    id                  TEXT PRIMARY KEY,
    ews_item_id         TEXT UNIQUE,
    ews_change_key      TEXT,
    internet_message_id TEXT,
    folder_name         TEXT NOT NULL,
    subject             TEXT,
    sender_name         TEXT,
    sender_email        TEXT,
    recipients_to       TEXT,
    recipients_cc       TEXT,
    received_at         TEXT NOT NULL,
    size_bytes          INTEGER DEFAULT 0,
    compressed_bytes    INTEGER DEFAULT 0,
    has_attachments     INTEGER DEFAULT 0,
    eml_rel_path        TEXT NOT NULL,
    eml_sha256          TEXT NOT NULL,
    body_text           TEXT,
    is_on_server        INTEGER DEFAULT 1,
    archived_at         TEXT NOT NULL
);

CREATE INDEX IF NOT EXISTS idx_messages_received_at ON messages(received_at DESC);
CREATE INDEX IF NOT EXISTS idx_messages_internet_id ON messages(internet_message_id);
CREATE INDEX IF NOT EXISTS idx_messages_folder ON messages(folder_name);

CREATE TABLE IF NOT EXISTS blobs (
    sha256              TEXT PRIMARY KEY,
    size_bytes          INTEGER NOT NULL,
    rel_path            TEXT NOT NULL,
    extracted_text      TEXT DEFAULT '',
    text_indexed        INTEGER DEFAULT 0
);

CREATE TABLE IF NOT EXISTS message_attachments (
    id                  INTEGER PRIMARY KEY AUTOINCREMENT,
    message_id          TEXT NOT NULL REFERENCES messages(id) ON DELETE CASCADE,
    filename            TEXT NOT NULL,
    content_type        TEXT,
    blob_sha256         TEXT NOT NULL REFERENCES blobs(sha256),
    is_inline           INTEGER DEFAULT 0
);

CREATE INDEX IF NOT EXISTS idx_attachments_msg ON message_attachments(message_id);

CREATE TABLE IF NOT EXISTS tags (
    id                  INTEGER PRIMARY KEY AUTOINCREMENT,
    name                TEXT UNIQUE NOT NULL,
    color               TEXT DEFAULT '#3b82f6'
);

CREATE TABLE IF NOT EXISTS message_tags (
    message_id          TEXT NOT NULL REFERENCES messages(id) ON DELETE CASCADE,
    tag_id              INTEGER NOT NULL REFERENCES tags(id) ON DELETE CASCADE,
    PRIMARY KEY (message_id, tag_id)
);

CREATE TABLE IF NOT EXISTS policies (
    id                  INTEGER PRIMARY KEY AUTOINCREMENT,
    name                TEXT NOT NULL,
    priority            INTEGER DEFAULT 100,
    enabled             INTEGER DEFAULT 1,
    rule_json           TEXT NOT NULL,
    created_at          TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS sync_states (
    folder_name         TEXT PRIMARY KEY,
    sync_state_token    TEXT,
    last_synced_at      TEXT
);

CREATE TABLE IF NOT EXISTS app_settings (
    key                 TEXT PRIMARY KEY,
    value_json          TEXT NOT NULL,
    updated_at          TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS deleted_message_ids (
    internet_message_id TEXT PRIMARY KEY,
    deleted_at          TEXT NOT NULL
);

CREATE VIRTUAL TABLE IF NOT EXISTS messages_fts USING fts5(
    message_id UNINDEXED,
    subject,
    sender,
    recipients,
    body_text,
    attachment_names,
    attachment_text,
    tokenize = 'trigram'
);
"""


@dataclass(frozen=True)
class ArchiveResult:
    message_id: str
    skipped: bool
    attachment_count: int
    deduplicated_attachments: int


@dataclass(frozen=True)
class SearchHit:
    message_id: str
    subject: str
    sender: str
    received_at: str
    folder_name: str
    attachment_count: int
    snippet: str
    tags: list[dict[str, Any]]
    thread_count: int = 1
    thread_key: str = ""


@dataclass(frozen=True)
class VaultStats:
    total_messages: int
    total_attachments: int
    unique_blobs: int
    raw_eml_bytes: int
    compressed_eml_bytes: int
    logical_attachment_bytes: int
    physical_blob_bytes: int


class MailVaultDB:
    """High-level interface combining VaultStorage and SQLite + FTS5."""

    def __init__(self, data_dir: str | Path) -> None:
        self.data_dir = Path(data_dir).expanduser().resolve()
        self.data_dir.mkdir(parents=True, exist_ok=True)
        self.db_path = self.data_dir / "vault.db"
        self.storage = VaultStorage(self.data_dir)
        self.conn = sqlite3.connect(self.db_path, check_same_thread=False)
        self.conn.row_factory = sqlite3.Row
        self._lock = threading.RLock()
        self.conn.executescript(SCHEMA_SQL)
        self._migrate_schema()

    def _migrate_schema(self) -> None:
        cols = {
            r["name"]
            for r in self.conn.execute("PRAGMA table_info(blobs)").fetchall()
        }
        if "text_indexed" not in cols:
            with self._lock, self.conn:
                self.conn.execute("ALTER TABLE blobs ADD COLUMN text_indexed INTEGER DEFAULT 0")
                # Mark blobs that already have extracted text as indexed
                self.conn.execute(
                    "UPDATE blobs SET text_indexed = 1 WHERE COALESCE(extracted_text, '') != ''"
                )

    def close(self) -> None:
        self.conn.close()

    def __enter__(self) -> MailVaultDB:
        return self

    def __exit__(self, *args: object) -> None:
        self.close()

    def exists_by_ews_id(self, ews_item_id: str) -> bool:
        row = self.conn.execute(
            "SELECT 1 FROM messages WHERE ews_item_id = ? LIMIT 1",
            (ews_item_id,),
        ).fetchone()
        return row is not None

    def archive_raw_mime(
        self,
        raw_mime: bytes,
        *,
        folder_name: str = "Inbox",
        ews_item_id: str | None = None,
        ews_change_key: str | None = None,
        fallback_received_at: datetime | None = None,
        defer_attachment_indexing: bool = False,
    ) -> ArchiveResult:
        """Parse, store (.eml.zst + deduplicated blobs), and index.

        When `defer_attachment_indexing=True`, PDF/Office text extraction is skipped during
        sync so archiving runs 2-3x faster; the background AttachmentIndexer fills it in afterward.
        """
        with self._lock:
            return self._archive_raw_mime_locked(
                raw_mime,
                folder_name=folder_name,
                ews_item_id=ews_item_id,
                ews_change_key=ews_change_key,
                fallback_received_at=fallback_received_at,
                defer_attachment_indexing=defer_attachment_indexing,
            )

    def _archive_raw_mime_locked(
        self,
        raw_mime: bytes,
        *,
        folder_name: str = "Inbox",
        ews_item_id: str | None = None,
        ews_change_key: str | None = None,
        fallback_received_at: datetime | None = None,
        defer_attachment_indexing: bool = False,
    ) -> ArchiveResult:
        if ews_item_id and self.exists_by_ews_id(ews_item_id):
            return ArchiveResult(
                message_id="",
                skipped=True,
                attachment_count=0,
                deduplicated_attachments=0,
            )

        parsed: ParsedMessage = parse_mime_bytes(
            raw_mime, fallback_received_at=fallback_received_at
        )

        # Global dedup by RFC 5322 Message-ID (including user-deleted tombstone list) or exact EML SHA-256
        eml_sha = self.storage.sha256_bytes(raw_mime)
        if parsed.internet_message_id:
            row = self.conn.execute(
                "SELECT id FROM messages WHERE internet_message_id = ? LIMIT 1",
                (parsed.internet_message_id,),
            ).fetchone()
            if row is not None:
                return ArchiveResult(
                    message_id=row["id"],
                    skipped=True,
                    attachment_count=0,
                    deduplicated_attachments=0,
                )
            del_row = self.conn.execute(
                "SELECT 1 FROM deleted_message_ids WHERE internet_message_id = ? LIMIT 1",
                (parsed.internet_message_id,),
            ).fetchone()
            if del_row is not None:
                return ArchiveResult(
                    message_id="",
                    skipped=True,
                    attachment_count=0,
                    deduplicated_attachments=0,
                )

        row = self.conn.execute(
            "SELECT id FROM messages WHERE eml_sha256 = ? LIMIT 1",
            (eml_sha,),
        ).fetchone()
        if row is not None:
            return ArchiveResult(
                message_id=row["id"],
                skipped=True,
                attachment_count=0,
                deduplicated_attachments=0,
            )

        msg_uuid = str(uuid.uuid4())
        stored_eml = self.storage.save_eml(msg_uuid, raw_mime, parsed.received_at)

        dedup_count = 0
        att_names: list[str] = []
        att_texts: list[str] = []
        att_records: list[tuple[str, str, str, int]] = []

        with self.conn:
            for att in parsed.attachments:
                blob = self.storage.save_blob(att.payload)
                if blob.deduplicated:
                    dedup_count += 1

                existing_blob = self.conn.execute(
                    "SELECT extracted_text FROM blobs WHERE sha256 = ?",
                    (blob.sha256,),
                ).fetchone()

                if existing_blob is not None:
                    extracted = existing_blob["extracted_text"] or ""
                elif defer_attachment_indexing:
                    extracted = ""
                    self.conn.execute(
                        """
                        INSERT OR IGNORE INTO blobs (sha256, size_bytes, rel_path, extracted_text, text_indexed)
                        VALUES (?, ?, ?, '', 0)
                        """,
                        (blob.sha256, blob.size_bytes, blob.rel_path),
                    )
                else:
                    extracted = extract_text_from_attachment(
                        att.filename, att.payload, att.content_type
                    )
                    self.conn.execute(
                        """
                        INSERT OR IGNORE INTO blobs (sha256, size_bytes, rel_path, extracted_text, text_indexed)
                        VALUES (?, ?, ?, ?, 1)
                        """,
                        (blob.sha256, blob.size_bytes, blob.rel_path, extracted),
                    )

                att_names.append(att.filename)
                if extracted:
                    att_texts.append(extracted)
                att_records.append(
                    (att.filename, att.content_type, blob.sha256, 1 if att.is_inline else 0)
                )

            now_iso = datetime.now(timezone.utc).isoformat()
            self.conn.execute(
                """
                INSERT INTO messages (
                    id, ews_item_id, ews_change_key, internet_message_id,
                    folder_name, subject, sender_name, sender_email,
                    recipients_to, recipients_cc, received_at,
                    size_bytes, compressed_bytes, has_attachments,
                    eml_rel_path, eml_sha256, body_text, is_on_server, archived_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 1, ?)
                """,
                (
                    msg_uuid,
                    ews_item_id,
                    ews_change_key,
                    parsed.internet_message_id,
                    folder_name,
                    parsed.subject,
                    parsed.sender_name,
                    parsed.sender_email,
                    json.dumps(parsed.recipients_to, ensure_ascii=False),
                    json.dumps(parsed.recipients_cc, ensure_ascii=False),
                    parsed.received_at.isoformat(),
                    stored_eml.raw_size,
                    stored_eml.compressed_size,
                    1 if att_records else 0,
                    stored_eml.rel_path,
                    stored_eml.sha256,
                    parsed.body_text,
                    now_iso,
                ),
            )

            for filename, content_type, blob_sha256, is_inline in att_records:
                self.conn.execute(
                    """
                    INSERT INTO message_attachments (
                        message_id, filename, content_type, blob_sha256, is_inline
                    ) VALUES (?, ?, ?, ?, ?)
                    """,
                    (msg_uuid, filename, content_type, blob_sha256, is_inline),
                )

            sender_combined = f"{parsed.sender_name} {parsed.sender_email}".strip()
            recipients_combined = " ".join(parsed.recipients_to + parsed.recipients_cc)

            self.conn.execute(
                """
                INSERT INTO messages_fts (
                    message_id, subject, sender, recipients,
                    body_text, attachment_names, attachment_text
                ) VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    msg_uuid,
                    parsed.subject,
                    sender_combined,
                    recipients_combined,
                    parsed.body_text,
                    " ".join(att_names),
                    "\n".join(att_texts),
                ),
            )

        return ArchiveResult(
            message_id=msg_uuid,
            skipped=False,
            attachment_count=len(att_records),
            deduplicated_attachments=dedup_count,
        )

    # ---------- Tag Helpers ----------

    def list_tags(self) -> list[dict[str, Any]]:
        rows = self.conn.execute(
            """
            SELECT t.id, t.name, t.color, COUNT(mt.message_id) AS count
            FROM tags t
            LEFT JOIN message_tags mt ON mt.tag_id = t.id
            GROUP BY t.id
            ORDER BY t.name ASC
            """
        ).fetchall()
        return [dict(r) for r in rows]

    def ensure_tag(self, name: str, color: str = "#3b82f6") -> int:
        clean = name.strip()
        row = self.conn.execute("SELECT id FROM tags WHERE name = ?", (clean,)).fetchone()
        if row:
            return int(row["id"])
        with self.conn:
            cur = self.conn.execute(
                "INSERT INTO tags (name, color) VALUES (?, ?)", (clean, color)
            )
            return int(cur.lastrowid)

    def add_tag_to_message(self, message_id: str, tag_name: str, color: str = "#3b82f6") -> int:
        tag_id = self.ensure_tag(tag_name, color=color)
        with self.conn:
            self.conn.execute(
                "INSERT OR IGNORE INTO message_tags (message_id, tag_id) VALUES (?, ?)",
                (message_id, tag_id),
            )
        return tag_id

    def remove_tag_from_message(self, message_id: str, tag_id: int) -> None:
        with self.conn:
            self.conn.execute(
                "DELETE FROM message_tags WHERE message_id = ? AND tag_id = ?",
                (message_id, tag_id),
            )

    def get_tags_for_messages(self, message_ids: list[str]) -> dict[str, list[dict[str, Any]]]:
        if not message_ids:
            return {}
        placeholders = ",".join("?" for _ in message_ids)
        rows = self.conn.execute(
            f"""
            SELECT mt.message_id, t.id, t.name, t.color
            FROM message_tags mt
            JOIN tags t ON t.id = mt.tag_id
            WHERE mt.message_id IN ({placeholders})
            ORDER BY t.name ASC
            """,
            message_ids,
        ).fetchall()
        result: dict[str, list[dict[str, Any]]] = {mid: [] for mid in message_ids}
        for r in rows:
            result[r["message_id"]].append({"id": r["id"], "name": r["name"], "color": r["color"]})
        return result

    def list_folders(self) -> list[dict[str, Any]]:
        rows = self.conn.execute(
            """
            SELECT folder_name AS name, COUNT(*) AS count
            FROM messages
            GROUP BY folder_name
            ORDER BY count DESC, folder_name ASC
            """
        ).fetchall()
        return [dict(r) for r in rows]

    # ---------- Search & Retrieval ----------

    def _file_type_sql(self, file_type: str | None) -> tuple[str | None, list[str]]:
        if not file_type:
            return None, []
        exts = FILE_TYPE_EXTENSIONS.get(file_type.lower())
        if not exts:
            return None, []
        likes = " OR ".join("LOWER(a.filename) LIKE ?" for _ in exts)
        return (
            f"EXISTS (SELECT 1 FROM message_attachments a WHERE a.message_id = m.id AND a.is_inline = 0 AND ({likes}))",
            [f"%{ext}" for ext in exts],
        )

    def search(
        self,
        query: str = "",
        *,
        folder: str | None = None,
        tag: str | None = None,
        untagged: bool | None = None,
        has_attachments: bool | None = None,
        sender: str | None = None,
        date_from: str | None = None,
        date_to: str | None = None,
        file_type: str | None = None,
        group_threads: bool = False,
        limit: int = 50,
        offset: int = 0,
    ) -> list[SearchHit]:
        """Full-text search (including attachment contents) with advanced filters & optional thread grouping."""
        q = (query or "").strip()
        where_clauses: list[str] = []
        params: list[Any] = []

        if folder:
            where_clauses.append("m.folder_name = ?")
            params.append(folder)
        if has_attachments is True:
            where_clauses.append("m.has_attachments = 1")
        if sender and sender.strip():
            s_pat = f"%{sender.strip()}%"
            where_clauses.append("(m.sender_name LIKE ? OR m.sender_email LIKE ?)")
            params.extend([s_pat, s_pat])
        if date_from and date_from.strip():
            where_clauses.append("m.received_at >= ?")
            params.append(date_from.strip())
        if date_to and date_to.strip():
            d_to = date_to.strip()
            where_clauses.append("m.received_at <= ?")
            params.append(f"{d_to}T23:59:59+99:99" if len(d_to) == 10 else d_to)
        ft_sql, ft_params = self._file_type_sql(file_type)
        if ft_sql:
            where_clauses.append(ft_sql)
            params.extend(ft_params)
        if tag:
            where_clauses.append(
                """EXISTS (
                    SELECT 1 FROM message_tags mt
                    JOIN tags t ON t.id = mt.tag_id
                    WHERE mt.message_id = m.id AND t.name = ?
                )"""
            )
            params.append(tag)
        elif untagged is True:
            where_clauses.append(
                "NOT EXISTS (SELECT 1 FROM message_tags mt WHERE mt.message_id = m.id)"
            )

        # Fetch a wider window when grouping threads so we still return `limit` distinct threads
        sql_limit = min(limit * 6, 1500) if group_threads else limit
        sql_offset = 0 if group_threads else offset

        if not q:
            where_sql = f"WHERE {' AND '.join(where_clauses)}" if where_clauses else ""
            rows = self.conn.execute(
                f"""
                SELECT
                    m.id, m.subject, m.sender_name, m.sender_email,
                    m.received_at, m.folder_name,
                    (SELECT COUNT(*) FROM message_attachments a WHERE a.message_id = m.id) AS att_count,
                    substr(COALESCE(m.body_text, ''), 1, 140) AS body_snippet
                FROM messages m
                {where_sql}
                ORDER BY m.received_at DESC
                LIMIT ? OFFSET ?
                """,
                [*params, sql_limit, sql_offset],
            ).fetchall()
        elif len(q) >= 3:
            escaped = q.replace('"', '""')
            fts_query = f'"{escaped}"'
            where_clauses.insert(0, "messages_fts MATCH ?")
            params.insert(0, fts_query)
            where_sql = f"WHERE {' AND '.join(where_clauses)}"
            rows = self.conn.execute(
                f"""
                SELECT
                    m.id, m.subject, m.sender_name, m.sender_email,
                    m.received_at, m.folder_name,
                    (SELECT COUNT(*) FROM message_attachments a WHERE a.message_id = m.id) AS att_count,
                    snippet(messages_fts, 4, '[', ']', '...', 24) AS body_snippet
                FROM messages_fts f
                JOIN messages m ON m.id = f.message_id
                {where_sql}
                ORDER BY m.received_at DESC
                LIMIT ? OFFSET ?
                """,
                [*params, sql_limit, sql_offset],
            ).fetchall()
        else:
            like_pat = f"%{q}%"
            where_clauses.insert(
                0,
                """(
                    m.subject LIKE ?
                    OR m.body_text LIKE ?
                    OR m.sender_name LIKE ?
                    OR m.sender_email LIKE ?
                    OR EXISTS (
                        SELECT 1 FROM message_attachments a
                        JOIN blobs b ON b.sha256 = a.blob_sha256
                        WHERE a.message_id = m.id
                          AND (a.filename LIKE ? OR b.extracted_text LIKE ?)
                    )
                )""",
            )
            params = [like_pat, like_pat, like_pat, like_pat, like_pat, like_pat, *params]
            where_sql = f"WHERE {' AND '.join(where_clauses)}"
            rows = self.conn.execute(
                f"""
                SELECT
                    m.id, m.subject, m.sender_name, m.sender_email,
                    m.received_at, m.folder_name,
                    (SELECT COUNT(*) FROM message_attachments a WHERE a.message_id = m.id) AS att_count,
                    substr(COALESCE(m.body_text, ''), 1, 140) AS body_snippet
                FROM messages m
                {where_sql}
                ORDER BY m.received_at DESC
                LIMIT ? OFFSET ?
                """,
                [*params, sql_limit, sql_offset],
            ).fetchall()

        if group_threads:
            grouped: dict[str, dict[str, Any]] = {}
            order: list[str] = []
            for r in rows:
                tkey = normalize_thread_subject(r["subject"])
                if tkey not in grouped:
                    grouped[tkey] = {"row": r, "count": 1, "att_total": r["att_count"]}
                    order.append(tkey)
                else:
                    grouped[tkey]["count"] += 1
                    grouped[tkey]["att_total"] += r["att_count"]
                    if r["received_at"] > grouped[tkey]["row"]["received_at"]:
                        grouped[tkey]["row"] = r

            order.sort(key=lambda k: grouped[k]["row"]["received_at"], reverse=True)
            sliced_keys = order[offset : offset + limit]
            selected_rows = [(tkey, grouped[tkey]) for tkey in sliced_keys]
            mids = [item["row"]["id"] for _, item in selected_rows]
            tags_map = self.get_tags_for_messages(mids)

            hits: list[SearchHit] = []
            for tkey, item in selected_rows:
                r = item["row"]
                sender_str = (
                    f"{r['sender_name']} <{r['sender_email']}>"
                    if r["sender_name"] and r["sender_email"]
                    else (r["sender_email"] or r["sender_name"] or "")
                )
                hits.append(
                    SearchHit(
                        message_id=r["id"],
                        subject=r["subject"] or "(無主旨)",
                        sender=sender_str,
                        received_at=r["received_at"],
                        folder_name=r["folder_name"],
                        attachment_count=item["att_total"],
                        snippet=(r["body_snippet"] or "").replace("\n", " ").strip(),
                        tags=tags_map.get(r["id"], []),
                        thread_count=item["count"],
                        thread_key=tkey,
                    )
                )
            return hits

        mids = [r["id"] for r in rows]
        tags_map = self.get_tags_for_messages(mids)

        hits = []
        for r in rows:
            sender_str = (
                f"{r['sender_name']} <{r['sender_email']}>"
                if r["sender_name"] and r["sender_email"]
                else (r["sender_email"] or r["sender_name"] or "")
            )
            hits.append(
                SearchHit(
                    message_id=r["id"],
                    subject=r["subject"] or "(無主旨)",
                    sender=sender_str,
                    received_at=r["received_at"],
                    folder_name=r["folder_name"],
                    attachment_count=r["att_count"],
                    snippet=(r["body_snippet"] or "").replace("\n", " ").strip(),
                    tags=tags_map.get(r["id"], []),
                    thread_count=1,
                    thread_key=normalize_thread_subject(r["subject"]),
                )
            )
        return hits

    def get_thread_messages(self, thread_key: str, limit: int = 100) -> list[dict[str, Any]]:
        """Return all archived messages belonging to the same normalized subject thread, oldest first."""
        clean_key = (thread_key or "").strip().lower()
        if not clean_key:
            return []
        like_pat = f"%{clean_key}%"
        rows = self.conn.execute(
            """
            SELECT id, subject
            FROM messages
            WHERE LOWER(COALESCE(subject, '')) LIKE ?
            ORDER BY received_at ASC
            LIMIT ?
            """,
            (like_pat, limit * 3),
        ).fetchall()

        matched_ids = [
            r["id"] for r in rows if normalize_thread_subject(r["subject"]) == clean_key
        ][:limit]

        details: list[dict[str, Any]] = []
        for mid in matched_ids:
            d = self.get_message_detail(mid)
            if d is not None:
                details.append(d)
        return details

    def list_attachments(
        self,
        *,
        query: str = "",
        file_type: str | None = None,
        limit: int = 100,
        offset: int = 0,
    ) -> list[dict[str, Any]]:
        """Attachment Explorer: search & filter non-inline attachments across all archived emails."""
        where_clauses = ["ma.is_inline = 0"]
        params: list[Any] = []

        q = (query or "").strip()
        if q:
            like_pat = f"%{q}%"
            where_clauses.append(
                "(ma.filename LIKE ? OR b.extracted_text LIKE ? OR m.subject LIKE ? OR m.sender_name LIKE ? OR m.sender_email LIKE ?)"
            )
            params.extend([like_pat, like_pat, like_pat, like_pat, like_pat])

        if file_type:
            exts = FILE_TYPE_EXTENSIONS.get(file_type.lower())
            if exts:
                likes = " OR ".join("LOWER(ma.filename) LIKE ?" for _ in exts)
                where_clauses.append(f"({likes})")
                params.extend(f"%{ext}" for ext in exts)

        where_sql = f"WHERE {' AND '.join(where_clauses)}"
        rows = self.conn.execute(
            f"""
            SELECT
                ma.id AS attachment_id,
                ma.filename,
                ma.content_type,
                b.size_bytes,
                m.id AS message_id,
                m.subject,
                m.sender_name,
                m.sender_email,
                m.received_at,
                m.folder_name
            FROM message_attachments ma
            JOIN blobs b ON b.sha256 = ma.blob_sha256
            JOIN messages m ON m.id = ma.message_id
            {where_sql}
            ORDER BY m.received_at DESC, ma.id DESC
            LIMIT ? OFFSET ?
            """,
            [*params, limit, offset],
        ).fetchall()

        items: list[dict[str, Any]] = []
        for r in rows:
            sender_str = (
                f"{r['sender_name']} <{r['sender_email']}>"
                if r["sender_name"] and r["sender_email"]
                else (r["sender_email"] or r["sender_name"] or "")
            )
            items.append(
                {
                    "attachment_id": r["attachment_id"],
                    "filename": r["filename"],
                    "content_type": r["content_type"] or "application/octet-stream",
                    "size_bytes": r["size_bytes"],
                    "message_id": r["message_id"],
                    "subject": r["subject"] or "(無主旨)",
                    "sender": sender_str,
                    "received_at": r["received_at"],
                    "folder_name": r["folder_name"],
                }
            )
        return items

    def get_message_detail(self, message_id: str) -> dict[str, Any] | None:
        row = self.conn.execute("SELECT * FROM messages WHERE id = ?", (message_id,)).fetchone()
        if not row:
            return None

        atts = self.conn.execute(
            """
            SELECT ma.id, ma.filename, ma.content_type, ma.blob_sha256, ma.is_inline, b.size_bytes
            FROM message_attachments ma
            JOIN blobs b ON b.sha256 = ma.blob_sha256
            WHERE ma.message_id = ?
            ORDER BY ma.id ASC
            """,
            (message_id,),
        ).fetchall()

        tags = self.get_tags_for_messages([message_id]).get(message_id, [])

        # On-demand HTML extraction from archived .eml.zst
        body_html: str | None = None
        try:
            raw_mime = self.storage.read_eml(row["eml_rel_path"])
            parsed = parse_mime_bytes(raw_mime)
            body_html = parsed.body_html
        except Exception:
            body_html = None

        return {
            "id": row["id"],
            "folder_name": row["folder_name"],
            "subject": row["subject"] or "(無主旨)",
            "sender_name": row["sender_name"] or "",
            "sender_email": row["sender_email"] or "",
            "recipients_to": json.loads(row["recipients_to"] or "[]"),
            "recipients_cc": json.loads(row["recipients_cc"] or "[]"),
            "received_at": row["received_at"],
            "size_bytes": row["size_bytes"],
            "compressed_bytes": row["compressed_bytes"],
            "eml_rel_path": row["eml_rel_path"],
            "eml_sha256": row["eml_sha256"],
            "body_text": row["body_text"] or "",
            "body_html": body_html,
            "attachments": [dict(a) for a in atts],
            "tags": tags,
        }

    def get_attachment_data(self, attachment_id: int) -> tuple[str, str, bytes] | None:
        row = self.conn.execute(
            """
            SELECT ma.filename, ma.content_type, b.rel_path
            FROM message_attachments ma
            JOIN blobs b ON b.sha256 = ma.blob_sha256
            WHERE ma.id = ?
            """,
            (attachment_id,),
        ).fetchone()
        if not row:
            return None
        data = (self.storage.root / row["rel_path"]).read_bytes()
        return row["filename"], row["content_type"] or "application/octet-stream", data

    def delete_messages(self, message_ids: list[str]) -> int:
        """Delete one or more archived messages, their FTS entries, .eml.zst files, and orphan blobs."""
        clean_ids = [mid for mid in message_ids if mid]
        if not clean_ids:
            return 0

        placeholders = ",".join("?" for _ in clean_ids)
        rows = self.conn.execute(
            f"SELECT id, eml_rel_path, internet_message_id FROM messages WHERE id IN ({placeholders})",
            clean_ids,
        ).fetchall()
        if not rows:
            return 0

        eml_paths = [r["eml_rel_path"] for r in rows]
        deleted_mids = [r["internet_message_id"] for r in rows if r["internet_message_id"]]
        att_rows = self.conn.execute(
            f"SELECT DISTINCT blob_sha256 FROM message_attachments WHERE message_id IN ({placeholders})",
            clean_ids,
        ).fetchall()
        candidate_blobs = [r["blob_sha256"] for r in att_rows]

        orphan_blob_paths: list[str] = []
        now_iso = datetime.now(timezone.utc).isoformat()
        with self._lock, self.conn:
            for mid in deleted_mids:
                self.conn.execute(
                    "INSERT OR IGNORE INTO deleted_message_ids (internet_message_id, deleted_at) VALUES (?, ?)",
                    (mid, now_iso),
                )
            self.conn.execute(
                f"DELETE FROM messages_fts WHERE message_id IN ({placeholders})",
                clean_ids,
            )
            self.conn.execute(
                f"DELETE FROM messages WHERE id IN ({placeholders})",
                clean_ids,
            )
            for sha in candidate_blobs:
                still_used = self.conn.execute(
                    "SELECT 1 FROM message_attachments WHERE blob_sha256 = ? LIMIT 1",
                    (sha,),
                ).fetchone()
                if still_used is None:
                    b_row = self.conn.execute(
                        "SELECT rel_path FROM blobs WHERE sha256 = ?",
                        (sha,),
                    ).fetchone()
                    if b_row:
                        orphan_blob_paths.append(b_row["rel_path"])
                    self.conn.execute("DELETE FROM blobs WHERE sha256 = ?", (sha,))

        for rel in eml_paths:
            try:
                (self.storage.root / rel).unlink(missing_ok=True)
            except OSError:
                pass
        for rel in orphan_blob_paths:
            try:
                (self.storage.root / rel).unlink(missing_ok=True)
            except OSError:
                pass

        return len(rows)

    def get_known_message_ids(self) -> set[str]:
        """Return all archived + user-deleted Message-IDs for O(1) skip during sync."""
        known: set[str] = set()
        with self._lock:
            for table in ("messages", "deleted_message_ids"):
                for row in self.conn.execute(
                    f"SELECT internet_message_id FROM {table} WHERE internet_message_id IS NOT NULL"
                ):
                    mid = str(row["internet_message_id"]).strip()
                    known.add(mid)
                    known.add(mid.strip("<>"))
        return known

    def get_setting(self, key: str, default: Any = None) -> Any:
        row = self.conn.execute(
            "SELECT value_json FROM app_settings WHERE key = ?", (key,)
        ).fetchone()
        if row is None:
            return default
        try:
            return json.loads(row["value_json"])
        except Exception:
            return default

    def set_setting(self, key: str, value: Any) -> None:
        now_iso = datetime.now(timezone.utc).isoformat()
        with self.conn:
            self.conn.execute(
                """
                INSERT INTO app_settings (key, value_json, updated_at)
                VALUES (?, ?, ?)
                ON CONFLICT(key) DO UPDATE SET
                    value_json = excluded.value_json,
                    updated_at = excluded.updated_at
                """,
                (key, json.dumps(value, ensure_ascii=False), now_iso),
            )

    def get_attachment_index_stats(self) -> dict[str, int]:
        with self._lock:
            row = self.conn.execute(
                """
                SELECT
                    COUNT(*) AS total_blobs,
                    COALESCE(SUM(CASE WHEN text_indexed = 1 THEN 1 ELSE 0 END), 0) AS indexed_blobs,
                    COALESCE(SUM(CASE WHEN text_indexed = 0 THEN 1 ELSE 0 END), 0) AS pending_blobs
                FROM blobs
                """
            ).fetchone()
            return {
                "total_blobs": int(row["total_blobs"]),
                "indexed_blobs": int(row["indexed_blobs"]),
                "pending_blobs": int(row["pending_blobs"]),
            }

    def index_next_pending_blob(self) -> str | None:
        """Extract text for one pending attachment blob and update FTS5 for all referencing emails.

        Returns the processed filename, or None if no pending blobs remain.
        """
        with self._lock:
            row = self.conn.execute(
                """
                SELECT b.sha256, b.rel_path,
                       COALESCE(ma.filename, '') AS filename,
                       COALESCE(ma.content_type, '') AS content_type
                FROM blobs b
                LEFT JOIN message_attachments ma ON ma.blob_sha256 = b.sha256
                WHERE b.text_indexed = 0
                LIMIT 1
                """
            ).fetchone()
            if row is None:
                return None

        sha = row["sha256"]
        filename = row["filename"] or sha[:12]
        content_type = row["content_type"] or ""
        blob_path = self.storage.root / row["rel_path"]

        extracted = ""
        if blob_path.exists():
            try:
                extracted = extract_text_from_attachment(
                    filename, blob_path.read_bytes(), content_type
                )
            except Exception:
                extracted = ""

        with self._lock, self.conn:
            self.conn.execute(
                "UPDATE blobs SET extracted_text = ?, text_indexed = 1 WHERE sha256 = ?",
                (extracted, sha),
            )
            if extracted:
                msg_rows = self.conn.execute(
                    "SELECT DISTINCT message_id FROM message_attachments WHERE blob_sha256 = ?",
                    (sha,),
                ).fetchall()
                for mr in msg_rows:
                    mid = mr["message_id"]
                    texts = [
                        r["extracted_text"]
                        for r in self.conn.execute(
                            """
                            SELECT DISTINCT b.extracted_text
                            FROM message_attachments ma
                            JOIN blobs b ON b.sha256 = ma.blob_sha256
                            WHERE ma.message_id = ? AND COALESCE(b.extracted_text, '') != ''
                            """,
                            (mid,),
                        ).fetchall()
                    ]
                    self.conn.execute(
                        "UPDATE messages_fts SET attachment_text = ? WHERE message_id = ?",
                        ("\n".join(texts), mid),
                    )
        return filename

    def count_untagged(self) -> int:
        with self._lock:
            row = self.conn.execute(
                """
                SELECT COUNT(*) AS cnt
                FROM messages m
                WHERE NOT EXISTS (SELECT 1 FROM message_tags mt WHERE mt.message_id = m.id)
                """
            ).fetchone()
            return int(row["cnt"])

    def stats(self) -> VaultStats:
        msg_row = self.conn.execute(
            """
            SELECT
                COUNT(*) AS cnt,
                COALESCE(SUM(size_bytes), 0) AS raw_bytes,
                COALESCE(SUM(compressed_bytes), 0) AS comp_bytes
            FROM messages
            """
        ).fetchone()
        att_row = self.conn.execute(
            """
            SELECT
                COUNT(*) AS total_att,
                COALESCE(SUM(b.size_bytes), 0) AS logical_bytes
            FROM message_attachments ma
            JOIN blobs b ON b.sha256 = ma.blob_sha256
            """
        ).fetchone()
        blob_row = self.conn.execute(
            """
            SELECT
                COUNT(*) AS unique_blobs,
                COALESCE(SUM(size_bytes), 0) AS physical_bytes
            FROM blobs
            """
        ).fetchone()

        return VaultStats(
            total_messages=msg_row["cnt"],
            total_attachments=att_row["total_att"],
            unique_blobs=blob_row["unique_blobs"],
            raw_eml_bytes=msg_row["raw_bytes"],
            compressed_eml_bytes=msg_row["comp_bytes"],
            logical_attachment_bytes=att_row["logical_bytes"],
            physical_blob_bytes=blob_row["physical_bytes"],
        )
