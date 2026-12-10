"""FastAPI local backend serving the MailVault REST API and three-pane Web UI."""

from __future__ import annotations

import json
import platform
import sys
import tempfile
import time
import urllib.request
from contextlib import asynccontextmanager
from dataclasses import asdict
from email.message import EmailMessage
from pathlib import Path
from typing import Any, AsyncIterator
from urllib.parse import quote

from fastapi import FastAPI, File, HTTPException, Query, Response, UploadFile
from fastapi.responses import FileResponse, HTMLResponse
from pydantic import BaseModel, Field

from mailvault import GITHUB_REPO, __version__

from mailvault.config import (
    get_config_file_path,
    hot_backup_vault,
    load_user_config,
    resolve_data_dir,
    save_user_config,
)
from mailvault.db import MailVaultDB
from mailvault.importers import import_eml_bytes, import_mbox_file, import_olm_file, import_path
from mailvault.indexer import AttachmentIndexer
from mailvault.outlook_bridge import (
    AutoSyncScheduler,
    SyncJobState,
    compose_local_draft,
    detect_platform_info,
    list_outlook_accounts,
    list_outlook_folders,
    start_background_sync,
    sync_from_local_outlook,
)
from mailvault.policy_engine import PolicyEngine
from mailvault.watcher import DropFolderWatcher, discover_local_mail_files, open_folder_in_os


def _resolve_static_dir() -> Path:
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS) / "mailvault" / "static"
    return Path(__file__).parent / "static"


STATIC_DIR = _resolve_static_dir()


class TagAddRequest(BaseModel):
    name: str = Field(..., min_length=1, max_length=64)
    color: str = Field(default="#3b82f6")


class ImportPathRequest(BaseModel):
    path: str = Field(..., min_length=1)


class PolicyCreateRequest(BaseModel):
    name: str = Field(..., min_length=1, max_length=120)
    priority: int = 100
    enabled: bool = True
    apply_existing: bool = True
    rule: dict[str, Any]


class PolicyToggleRequest(BaseModel):
    enabled: bool


class ComposeRequest(BaseModel):
    mode: str = Field(default="forward", pattern="^(reply|forward)$")


class BatchDeleteRequest(BaseModel):
    ids: list[str] = Field(..., min_length=1)


class OutlookSyncRequest(BaseModel):
    limit: int = Field(default=50, ge=0, le=100000)
    account_email: str = Field(default="")
    source: str = Field(default="auto")
    folders: list[str] = Field(default_factory=list)


class AutoSyncUpdateRequest(BaseModel):
    enabled: bool = False
    interval_minutes: int = Field(default=30, ge=5, le=10080)
    account_email: str = Field(default="")
    source: str = Field(default="auto")
    folders: list[str] = Field(default_factory=list)
    limit: int = Field(default=200, ge=0, le=100000)


class StorageConfigRequest(BaseModel):
    data_dir: str = Field(..., min_length=1)
    copy_existing: bool = True


class BackupRequest(BaseModel):
    dest_dir: str = Field(..., min_length=1)


def create_app(data_dir: str | Path | None = None) -> FastAPI:
    resolved_dir = resolve_data_dir(str(data_dir) if data_dir is not None else None)
    db = MailVaultDB(resolved_dir)
    policy_engine = PolicyEngine(db)
    watcher = DropFolderWatcher(db, on_archived=policy_engine.apply_to_message)
    sync_state = SyncJobState()
    autosync = AutoSyncScheduler(db, sync_state, on_archived=policy_engine.apply_to_message)
    indexer = AttachmentIndexer(db)

    @asynccontextmanager
    async def lifespan(_app: FastAPI) -> AsyncIterator[None]:
        autosync.start()
        indexer.start()
        try:
            yield
        finally:
            indexer.stop()
            autosync.stop()
            watcher.stop()
            db.close()

    app = FastAPI(title="MailVault Local Engine", version="0.3.0", lifespan=lifespan)
    app.state.db = db
    app.state.policy_engine = policy_engine
    app.state.watcher = watcher

    @app.get("/api/system/info")
    def get_system_info() -> dict[str, Any]:
        info = detect_platform_info()
        info["version"] = __version__
        info["drop_folder"] = str(watcher.folder)
        info["watcher_running"] = watcher.is_running
        info["auto_imported_count"] = watcher.total_auto_imported
        return info

    @app.get("/api/system/update-check")
    def check_github_update() -> dict[str, Any]:
        """Check GitHub Releases for a newer version of MailVault."""
        api_url = f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest"
        try:
            req = urllib.request.Request(
                api_url,
                headers={"Accept": "application/vnd.github+json", "User-Agent": f"MailVault/{__version__}"},
            )
            with urllib.request.urlopen(req, timeout=6) as resp:
                data = json.loads(resp.read().decode("utf-8"))
        except Exception as exc:
            return {
                "ok": False,
                "current_version": __version__,
                "has_update": False,
                "message": f"無法連線檢查更新（{exc}）",
            }

        latest_tag = str(data.get("tag_name") or "").strip()
        latest_ver = latest_tag.lstrip("vV")

        def _ver_tuple(v: str) -> tuple[int, ...]:
            parts = []
            for p in v.split("."):
                try:
                    parts.append(int("".join(ch for ch in p if ch.isdigit()) or "0"))
                except ValueError:
                    parts.append(0)
            return tuple(parts)

        has_update = bool(latest_ver) and _ver_tuple(latest_ver) > _ver_tuple(__version__)
        sys_name = platform.system()
        download_url = str(data.get("html_url") or f"https://github.com/{GITHUB_REPO}/releases")
        for asset in data.get("assets") or []:
            aname = str(asset.get("name") or "").lower()
            if sys_name == "Windows" and "win" in aname and aname.endswith(".zip"):
                download_url = str(asset.get("browser_download_url") or download_url)
                break
            if sys_name == "Darwin" and ("mac" in aname or "darwin" in aname) and aname.endswith(".zip"):
                download_url = str(asset.get("browser_download_url") or download_url)
                break

        return {
            "ok": True,
            "current_version": __version__,
            "latest_version": latest_ver or __version__,
            "has_update": has_update,
            "release_url": str(data.get("html_url") or ""),
            "download_url": download_url,
            "notes": str(data.get("body") or "")[:400],
        }

    @app.get("/api/import/outlook/accounts")
    def get_outlook_accounts() -> dict[str, Any]:
        return list_outlook_accounts()

    @app.get("/api/import/outlook/folders")
    def get_outlook_folders(
        account_email: str = Query(default=""),
        source: str = Query(default="auto"),
    ) -> dict[str, Any]:
        return list_outlook_folders(account_email=account_email, source=source)

    @app.post("/api/import/outlook/start")
    def start_outlook_sync(body: OutlookSyncRequest) -> dict[str, Any]:
        start_background_sync(
            db,
            sync_state,
            limit=body.limit,
            account_email=body.account_email,
            source=body.source,
            folders=body.folders,
            on_archived=policy_engine.apply_to_message,
        )
        return sync_state.to_dict()

    @app.get("/api/import/outlook/status")
    def get_outlook_sync_status() -> dict[str, Any]:
        return sync_state.to_dict()

    @app.post("/api/import/outlook/cancel")
    def cancel_outlook_sync() -> dict[str, Any]:
        sync_state.cancel_requested = True
        return sync_state.to_dict()

    @app.get("/api/background/status")
    def get_background_status() -> dict[str, Any]:
        return {
            "sync": sync_state.to_dict(),
            "indexer": indexer.get_status(),
            "watcher_running": watcher.is_running,
            "auto_imported_count": watcher.total_auto_imported,
        }

    @app.get("/api/autosync")
    def get_autosync() -> dict[str, Any]:
        cfg = autosync.get_config()
        cfg["running"] = sync_state.running
        return cfg

    @app.post("/api/autosync")
    def update_autosync(body: AutoSyncUpdateRequest) -> dict[str, Any]:
        cfg = autosync.update_config(body.model_dump())
        cfg["running"] = sync_state.running
        return cfg

    @app.post("/api/import/outlook")
    def import_from_outlook(body: OutlookSyncRequest) -> dict[str, Any]:
        res = sync_from_local_outlook(
            db,
            limit=body.limit,
            account_email=body.account_email,
            source=body.source,
            on_archived=policy_engine.apply_to_message,
        )
        return asdict(res)

    @app.get("/api/import/discover")
    def discover_backups() -> dict[str, Any]:
        items = discover_local_mail_files()
        return {"count": len(items), "items": items}

    @app.post("/api/watcher/open")
    def open_and_start_watcher() -> dict[str, Any]:
        folder = watcher.start()
        try:
            open_folder_in_os(folder)
        except Exception:
            pass
        return {"status": "running", "folder": str(folder)}

    # ---------- Storage Directory & Safe Hot Backup ----------

    @app.get("/api/settings/storage")
    def get_storage_settings() -> dict[str, Any]:
        cfg = load_user_config()
        return {
            "active_data_dir": str(db.data_dir),
            "configured_data_dir": str(cfg.get("data_dir") or db.data_dir),
            "config_file": str(get_config_file_path()),
        }

    @app.post("/api/settings/storage")
    def update_storage_settings(body: StorageConfigRequest) -> dict[str, Any]:
        new_dir = Path(body.data_dir).expanduser().resolve()
        copied = False
        if body.copy_existing and new_dir != db.data_dir:
            try:
                with db._lock:
                    hot_backup_vault(db.conn, db.data_dir, new_dir)
                copied = True
            except Exception as exc:
                raise HTTPException(status_code=400, detail=f"複製既有資料失敗：{exc}") from exc
        else:
            new_dir.mkdir(parents=True, exist_ok=True)

        save_user_config({"data_dir": str(new_dir)})
        return {
            "status": "ok",
            "new_data_dir": str(new_dir),
            "copied_existing": copied,
            "restart_required": new_dir != db.data_dir,
        }

    @app.post("/api/settings/open-data-dir")
    def open_active_data_dir() -> dict[str, str]:
        try:
            open_folder_in_os(db.data_dir)
        except Exception as exc:
            raise HTTPException(status_code=400, detail=str(exc)) from exc
        return {"status": "ok", "path": str(db.data_dir)}

    @app.post("/api/settings/backup")
    def backup_vault_now(body: BackupRequest) -> dict[str, str]:
        try:
            with db._lock:
                out = hot_backup_vault(db.conn, db.data_dir, Path(body.dest_dir))
            return {"status": "ok", "backup_path": str(out)}
        except Exception as exc:
            raise HTTPException(status_code=400, detail=str(exc)) from exc

    @app.get("/", response_class=HTMLResponse)
    def index() -> FileResponse:
        return FileResponse(STATIC_DIR / "index.html")

    @app.get("/api/stats")
    def get_stats() -> dict[str, Any]:
        st = asdict(db.stats())
        st["data_dir"] = str(db.data_dir)
        st["untagged_messages"] = db.count_untagged()
        return st

    @app.get("/api/folders")
    def get_folders() -> list[dict[str, Any]]:
        return db.list_folders()

    @app.get("/api/tags")
    def get_tags() -> list[dict[str, Any]]:
        return db.list_tags()

    @app.get("/api/messages")
    def list_messages(
        q: str = Query(default=""),
        folder: str | None = Query(default=None),
        tag: str | None = Query(default=None),
        untagged: bool | None = Query(default=None),
        has_attachments: bool | None = Query(default=None),
        sender: str | None = Query(default=None),
        date_from: str | None = Query(default=None),
        date_to: str | None = Query(default=None),
        file_type: str | None = Query(default=None),
        group_threads: bool = Query(default=False),
        limit: int = Query(default=50, ge=1, le=200),
        offset: int = Query(default=0, ge=0),
    ) -> dict[str, Any]:
        t0 = time.perf_counter()
        hits = db.search(
            q,
            folder=folder or None,
            tag=tag or None,
            untagged=untagged,
            has_attachments=has_attachments,
            sender=sender or None,
            date_from=date_from or None,
            date_to=date_to or None,
            file_type=file_type or None,
            group_threads=group_threads,
            limit=limit,
            offset=offset,
        )
        elapsed_ms = round((time.perf_counter() - t0) * 1000, 2)
        return {
            "elapsed_ms": elapsed_ms,
            "count": len(hits),
            "items": [asdict(h) for h in hits],
        }

    @app.get("/api/threads")
    def get_thread(key: str = Query(..., min_length=1)) -> dict[str, Any]:
        items = db.get_thread_messages(key)
        return {"thread_key": key, "count": len(items), "items": items}

    @app.get("/api/attachments")
    def list_all_attachments(
        q: str = Query(default=""),
        file_type: str | None = Query(default=None),
        limit: int = Query(default=100, ge=1, le=500),
        offset: int = Query(default=0, ge=0),
    ) -> dict[str, Any]:
        t0 = time.perf_counter()
        items = db.list_attachments(
            query=q,
            file_type=file_type or None,
            limit=limit,
            offset=offset,
        )
        elapsed_ms = round((time.perf_counter() - t0) * 1000, 2)
        return {"elapsed_ms": elapsed_ms, "count": len(items), "items": items}

    @app.get("/api/messages/{message_id}")
    def get_message(message_id: str) -> dict[str, Any]:
        detail = db.get_message_detail(message_id)
        if detail is None:
            raise HTTPException(status_code=404, detail="找不到此郵件")
        return detail

    @app.post("/api/messages/{message_id}/compose")
    def compose_message_draft(message_id: str, body: ComposeRequest) -> dict[str, Any]:
        res = compose_local_draft(db, message_id, mode=body.mode)
        if not res.get("ok"):
            raise HTTPException(status_code=400, detail=res.get("message") or "無法開啟草稿")
        return res

    @app.delete("/api/messages/{message_id}")
    def delete_single_message(message_id: str) -> dict[str, Any]:
        deleted = db.delete_messages([message_id])
        if deleted == 0:
            raise HTTPException(status_code=404, detail="找不到此郵件")
        return {"deleted": deleted}

    @app.post("/api/messages/batch-delete")
    def batch_delete_messages(body: BatchDeleteRequest) -> dict[str, Any]:
        deleted = db.delete_messages(body.ids)
        return {"deleted": deleted}

    @app.get("/api/messages/{message_id}/raw")
    def download_raw_eml(message_id: str) -> Response:
        detail = db.get_message_detail(message_id)
        if detail is None:
            raise HTTPException(status_code=404, detail="找不到此郵件")
        raw = db.storage.read_eml(detail["eml_rel_path"])
        filename = f"{message_id[:8]}.eml"
        return Response(
            content=raw,
            media_type="message/rfc822",
            headers={"Content-Disposition": f'attachment; filename="{filename}"'},
        )

    @app.get("/api/attachments/{attachment_id}")
    def download_attachment(attachment_id: int) -> Response:
        data_tuple = db.get_attachment_data(attachment_id)
        if data_tuple is None:
            raise HTTPException(status_code=404, detail="找不到附件")
        filename, content_type, data = data_tuple
        encoded = quote(filename)
        return Response(
            content=data,
            media_type=content_type,
            headers={"Content-Disposition": f"attachment; filename*=UTF-8''{encoded}"},
        )

    @app.post("/api/messages/{message_id}/tags")
    def add_message_tag(message_id: str, body: TagAddRequest) -> dict[str, Any]:
        tag_id = db.add_tag_to_message(message_id, body.name, color=body.color)
        return {"tag_id": tag_id, "name": body.name.strip()}

    @app.delete("/api/messages/{message_id}/tags/{tag_id}")
    def remove_message_tag(message_id: str, tag_id: int) -> dict[str, str]:
        db.remove_tag_from_message(message_id, tag_id)
        return {"status": "ok"}

    @app.post("/api/import/path")
    def import_from_path(body: ImportPathRequest) -> dict[str, Any]:
        summary = import_path(db, body.path, on_archived=policy_engine.apply_to_message)
        return asdict(summary)

    @app.post("/api/import/upload")
    async def import_uploaded_files(files: list[UploadFile] = File(...)) -> dict[str, Any]:
        imported = 0
        skipped = 0
        failed = 0
        attachments = 0
        dedup_att = 0
        errors: list[str] = []

        for f in files:
            name = f.filename or "upload.eml"
            ext = Path(name).suffix.lower()
            content = await f.read()

            if ext == ".eml":
                sub = import_eml_bytes(
                    db, content, folder_name="Uploaded", on_archived=policy_engine.apply_to_message
                )
            elif ext in {".olm", ".mbox"}:
                with tempfile.NamedTemporaryFile(suffix=ext, delete=True) as tmp:
                    tmp.write(content)
                    tmp.flush()
                    tmp_path = Path(tmp.name)
                    sub = (
                        import_olm_file(db, tmp_path, on_archived=policy_engine.apply_to_message)
                        if ext == ".olm"
                        else import_mbox_file(
                            db, tmp_path, folder_name=Path(name).stem, on_archived=policy_engine.apply_to_message
                        )
                    )
            else:
                failed += 1
                errors.append(f"不支援的檔案格式: {name}（請使用 .eml / .olm / .mbox）")
                continue

            imported += sub.imported
            skipped += sub.skipped
            failed += sub.failed
            attachments += sub.attachments
            dedup_att += sub.deduplicated_attachments
            if sub.errors:
                errors.extend(sub.errors)

        return {
            "imported": imported,
            "skipped": skipped,
            "failed": failed,
            "attachments": attachments,
            "deduplicated_attachments": dedup_att,
            "errors": errors[:20],
        }

    # ---------- Policies ----------

    @app.get("/api/policies")
    def list_policies() -> list[dict[str, Any]]:
        return policy_engine.list_policies()

    @app.post("/api/policies")
    def create_policy(body: PolicyCreateRequest) -> dict[str, Any]:
        pid = policy_engine.create_policy(
            name=body.name,
            rule=body.rule,
            priority=body.priority,
            enabled=body.enabled,
        )
        backfill = policy_engine.apply_all_backfill() if body.apply_existing else {"processed": 0, "matched_messages": 0}
        return {"id": pid, **backfill}

    @app.put("/api/policies/{policy_id}")
    def update_policy(policy_id: int, body: PolicyCreateRequest) -> dict[str, Any]:
        updated = policy_engine.update_policy(
            policy_id,
            name=body.name,
            rule=body.rule,
            priority=body.priority,
            enabled=body.enabled,
        )
        if not updated:
            raise HTTPException(status_code=404, detail="找不到此分類規則")
        backfill = (
            policy_engine.apply_all_backfill()
            if body.apply_existing
            else {"processed": 0, "matched_messages": 0}
        )
        return {"id": policy_id, **backfill}

    @app.patch("/api/policies/{policy_id}")
    def toggle_policy(policy_id: int, body: PolicyToggleRequest) -> dict[str, str]:
        policy_engine.toggle_policy(policy_id, body.enabled)
        return {"status": "ok"}

    @app.delete("/api/policies/{policy_id}")
    def delete_policy(policy_id: int) -> dict[str, str]:
        policy_engine.delete_policy(policy_id)
        return {"status": "ok"}

    @app.post("/api/policies/backfill")
    def backfill_policies() -> dict[str, int]:
        return policy_engine.apply_all_backfill()

    @app.post("/api/demo-seed")
    def seed_demo_data() -> dict[str, Any]:
        """Optional sample emails so users can immediately try search/dedup/policy features."""
        shared_spec = (
            "ClientA N3E 製程定檢規格書 v2.1\n"
            "專案代碼: CASE-100234\n"
            "關鍵料號: LOT-202612-N3E-8841\n"
            "備註: 本文件供內部專案歸檔測試附件內文搜尋使用。\n"
        ).encode("utf-8")

        samples = [
            (
                "<demo-001@mailvault.local>",
                "Inbox",
                "案例已更新 - CASE-100234 - 專案規格確認",
                "Support Team <support@vendor.example.com>",
                "Alex Chen <alex@example.com>",
                "您好，已更新案件 CASE-100234 的處理進度，請查閱附件中的定檢規格書。",
                "ClientA_Spec_v2.txt",
                shared_spec,
            ),
            (
                "<demo-002@mailvault.local>",
                "Inbox",
                "FW: 案例已更新 - CASE-100234 - 轉寄給專案團隊",
                "Bob Lin <bob@example.com>",
                "Alex Chen <alex@example.com>",
                "各位好，下週三 12:00-13:00 進行系統維護，順便附上同一份規格檔給大家參考（測試附件去重）。",
                "ClientA_Spec_v2.txt",
                shared_spec,
            ),
            (
                "<demo-003@mailvault.local>",
                "Sent",
                "Re: 2026 Q4 部門定檢單未結案明細回覆",
                "Alex Chen <alex@example.com>",
                "Carol Wu <carol@example.com>",
                "Hi Carol，已確認本週定檢清單，剩餘 2 筆將於週五前結案並留存歸檔。",
                None,
                None,
            ),
        ]

        imported = 0
        for mid, folder, subj, sender, to, body, att_name, att_bytes in samples:
            msg = EmailMessage()
            msg["Message-ID"] = mid
            msg["Subject"] = subj
            msg["From"] = sender
            msg["To"] = to
            msg["Date"] = "Wed, 09 Dec 2026 15:30:00 +0800"
            msg.set_content(body)
            if att_name and att_bytes:
                msg.add_attachment(att_bytes, maintype="text", subtype="plain", filename=att_name)
            res = db.archive_raw_mime(msg.as_bytes(), folder_name=folder)
            if not res.skipped:
                imported += 1
                policy_engine.apply_to_message(res.message_id)

        return {"imported": imported}

    return app
