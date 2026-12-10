"""Fast local Thunderbird profile reader (supports Microsoft Store & standard Windows/macOS builds).

Reads standard MBOX and Maildir folders directly from disk (5,000+ emails in seconds),
with O(1) Message-ID skip and real-time SyncJobState progress reporting.
"""

from __future__ import annotations

import mailbox
import os
import platform
import re
from pathlib import Path
from typing import TYPE_CHECKING, Any, Callable

from mailvault.db import MailVaultDB

if TYPE_CHECKING:
    from mailvault.outlook_bridge import SyncJobState

_PREF_RE = re.compile(r'user_pref\("([^"]+)",\s*"((?:[^"\\]|\\.)*)"\);')
_SKIP_MBOX_NAMES = {"msgFilterRules.dat", "popstate.dat", "filterlog.html"}


def _get_thunderbird_profile_roots() -> list[Path]:
    """Return candidate Thunderbird Profiles directories across Windows (incl. MS Store), macOS, Linux."""
    roots: list[Path] = []
    sys_name = platform.system()

    if sys_name == "Windows":
        appdata = os.environ.get("APPDATA")
        if appdata:
            roots.append(Path(appdata) / "Thunderbird" / "Profiles")
        local_appdata = os.environ.get("LOCALAPPDATA")
        if local_appdata:
            # Microsoft Store packaged Thunderbird stores profiles under Packages/MozillaThunderbird...
            pkg_dir = Path(local_appdata) / "Packages"
            if pkg_dir.exists():
                for child in pkg_dir.iterdir():
                    if "thunderbird" in child.name.lower():
                        roots.append(child / "LocalCache" / "Roaming" / "Thunderbird" / "Profiles")
    elif sys_name == "Darwin":
        roots.append(Path.home() / "Library" / "Thunderbird" / "Profiles")
    else:
        roots.append(Path.home() / ".thunderbird")

    found_profiles: list[Path] = []
    for root in roots:
        if not root.exists() or not root.is_dir():
            continue
        for prof in root.iterdir():
            if prof.is_dir() and (
                (prof / "prefs.js").exists()
                or (prof / "ImapMail").exists()
                or (prof / "Mail").exists()
                or (prof / "EwsMail").exists()
            ):
                found_profiles.append(prof)
    return found_profiles


def _parse_prefs_accounts(profile_dir: Path) -> list[dict[str, str]]:
    """Extract (email, account_dir) mappings from Thunderbird prefs.js."""
    prefs_file = profile_dir / "prefs.js"
    prefs: dict[str, str] = {}
    if prefs_file.exists():
        try:
            text = prefs_file.read_text(encoding="utf-8", errors="replace")
            for k, v in _PREF_RE.findall(text):
                prefs[k] = v.replace("\\\\", "\\").replace('\\"', '"')
        except OSError:
            pass

    # Map serverKey -> email via mail.account.accountN.{identities, server}
    server_to_email: dict[str, str] = {}
    acc_ids = {
        k.split(".")[2]
        for k in prefs
        if k.startswith("mail.account.account") and k.count(".") >= 3
    }
    for acc_id in acc_ids:
        srv = prefs.get(f"mail.account.{acc_id}.server")
        idents = prefs.get(f"mail.account.{acc_id}.identities", "")
        if not srv or not idents:
            continue
        first_ident = idents.split(",")[0].strip()
        email_addr = prefs.get(f"mail.identity.{first_ident}.useremail", "").strip()
        if email_addr:
            server_to_email[srv] = email_addr

    accounts: list[dict[str, str]] = []
    seen_dirs: set[Path] = set()

    for srv, email_addr in server_to_email.items():
        dir_path: Path | None = None
        rel = prefs.get(f"mail.server.{srv}.directory-rel", "")
        abs_dir = prefs.get(f"mail.server.{srv}.directory", "")
        if rel.startswith("[ProfD]"):
            candidate = profile_dir / rel.removeprefix("[ProfD]").lstrip("/\\")
            if candidate.exists():
                dir_path = candidate
        if dir_path is None and abs_dir:
            candidate = Path(abs_dir)
            if candidate.exists():
                dir_path = candidate
        if dir_path is not None and dir_path.resolve() not in seen_dirs:
            seen_dirs.add(dir_path.resolve())
            accounts.append(
                {
                    "email": email_addr,
                    "name": email_addr,
                    "kind": "Thunderbird",
                    "source": "thunderbird",
                    "account_dir": str(dir_path.resolve()),
                }
            )

    # Fallback: discover any ImapMail / EwsMail / Mail directories not matched in prefs.js
    for sub_name in ("ImapMail", "EwsMail", "Mail"):
        sub = profile_dir / sub_name
        if not sub.exists() or not sub.is_dir():
            continue
        for child in sub.iterdir():
            if not child.is_dir() or child.name.lower() == "local folders":
                continue
            if child.resolve() in seen_dirs:
                continue
            seen_dirs.add(child.resolve())
            accounts.append(
                {
                    "email": child.name,
                    "name": child.name,
                    "kind": "Thunderbird",
                    "source": "thunderbird",
                    "account_dir": str(child.resolve()),
                }
            )

    return accounts


def list_thunderbird_accounts(extra_profiles: list[Path] | None = None) -> list[dict[str, str]]:
    """List all Thunderbird accounts detected on this machine."""
    profiles = extra_profiles if extra_profiles is not None else _get_thunderbird_profile_roots()
    accounts: list[dict[str, str]] = []
    seen_emails: set[str] = set()
    for prof in profiles:
        for acc in _parse_prefs_accounts(prof):
            key = acc["email"].lower()
            if key in seen_emails:
                continue
            seen_emails.add(key)
            accounts.append(acc)
    return accounts


def _is_maildir(path: Path) -> bool:
    return path.is_dir() and ((path / "cur").is_dir() or (path / "new").is_dir())


def _count_mbox_messages(path: Path) -> int:
    count = 0
    try:
        with path.open("rb") as f:
            for line in f:
                if line.startswith(b"From "):
                    count += 1
    except OSError:
        return 0
    return count


def _count_maildir_messages(path: Path) -> int:
    total = 0
    for sub in ("cur", "new"):
        d = path / sub
        if d.is_dir():
            total += sum(1 for p in d.iterdir() if p.is_file())
    return total


def _discover_folders_in_account_dir(account_dir: Path) -> list[dict[str, Any]]:
    """Find MBOX files and Maildir folders inside a Thunderbird account directory."""
    folders: list[dict[str, Any]] = []

    def _walk(cur_dir: Path, prefix: str = "") -> None:
        if not cur_dir.exists() or not cur_dir.is_dir():
            return
        for entry in sorted(cur_dir.iterdir(), key=lambda p: p.name.lower()):
            name = entry.name
            if name.startswith(".") or name in _SKIP_MBOX_NAMES:
                continue
            if entry.is_dir():
                if _is_maildir(entry):
                    cnt = _count_maildir_messages(entry)
                    if cnt > 0:
                        disp = f"{prefix}{name}"
                        folders.append({"name": disp, "count": cnt, "path": str(entry), "format": "maildir"})
                elif name.endswith(".sbd"):
                    base = name[:-4]
                    _walk(entry, prefix=f"{prefix}{base}/")
            elif entry.is_file():
                # Thunderbird MBOX files have no extension (or a companion .msf file)
                if entry.suffix.lower() in {".msf", ".dat", ".html", ".json", ".sqlite", ".bak"}:
                    continue
                if entry.stat().st_size == 0:
                    continue
                if (cur_dir / f"{name}.msf").exists() or entry.suffix == "":
                    cnt = _count_mbox_messages(entry)
                    if cnt > 0:
                        disp = f"{prefix}{name}"
                        folders.append({"name": disp, "count": cnt, "path": str(entry), "format": "mbox"})

    _walk(account_dir)
    return folders


def _is_recommended(name: str) -> bool:
    low = name.split("/")[-1].strip().lower()
    return low in {"inbox", "收件匣", "sent", "sent items", "sent messages", "寄件備份"}


def _is_junk(name: str) -> bool:
    low = name.lower()
    return any(k in low for k in ("trash", "deleted", "junk", "spam", "draft", "垃圾", "刪除", "草稿"))


def list_thunderbird_folders(
    account_email: str = "",
    extra_profiles: list[Path] | None = None,
) -> dict[str, Any]:
    accounts = list_thunderbird_accounts(extra_profiles=extra_profiles)
    if not accounts:
        return {"ok": False, "folders": [], "message": "未偵測到 Thunderbird 信箱"}

    target = None
    clean = (account_email or "").strip().lower()
    if clean:
        for a in accounts:
            if a["email"].lower() == clean:
                target = a
                break
    if target is None:
        target = accounts[0]

    raw_folders = _discover_folders_in_account_dir(Path(target["account_dir"]))
    folders = [
        {
            "name": f["name"],
            "count": f["count"],
            "recommended": _is_recommended(f["name"]),
            "is_system_junk": _is_junk(f["name"]),
            "path": f["path"],
            "format": f["format"],
        }
        for f in raw_folders
    ]
    folders.sort(
        key=lambda x: (
            0 if x["recommended"] else (2 if x["is_system_junk"] else 1),
            -x["count"],
            x["name"],
        )
    )
    return {"ok": True, "folders": folders, "account_email": target["email"]}


def run_thunderbird_sync(
    db: MailVaultDB,
    state: SyncJobState,
    *,
    limit: int = 50,
    account_email: str = "",
    folders: list[str] | None = None,
    on_archived: Callable[[str], None] | None = None,
    extra_profiles: list[Path] | None = None,
) -> bool:
    """Fast local sync directly from Thunderbird MBOX / Maildir files."""
    res = list_thunderbird_folders(account_email=account_email, extra_profiles=extra_profiles)
    if not res.get("ok") or not res.get("folders"):
        state.ok = False
        state.message = "找不到 Thunderbird 的郵件資料夾，請確認已在 Thunderbird 完成登入並下載信件。"
        return False

    all_folders: list[dict[str, Any]] = res["folders"]
    resolved_email = res.get("account_email") or account_email
    wanted = {f.strip() for f in (folders or []) if f and f.strip()}

    if wanted:
        targets = [f for f in all_folders if f["name"] in wanted]
    else:
        targets = [f for f in all_folders if f["recommended"]] or all_folders[:1]

    if not targets:
        state.ok = True
        state.message = "所選 Thunderbird 資料夾中目前沒有信件。"
        return True

    grand_total = sum(
        f["count"] if (limit == 0 or f["count"] < limit) else limit for f in targets
    )
    state.total = grand_total
    known_mids = db.get_known_message_ids()

    for f in targets:
        if state.cancel_requested:
            state.message = f"已手動停止：新增 {state.imported} 封、略過重複 {state.skipped} 封。"
            return True

        fname = f["name"]
        fpath = Path(f["path"])
        fmt = f["format"]
        folder_label = f"{fname} ({resolved_email})" if resolved_email else fname
        max_for_folder = f["count"] if (limit == 0 or f["count"] < limit) else limit
        processed_in_folder = 0

        if fmt == "mbox":
            box = mailbox.mbox(str(fpath))
            try:
                # Iterate newest-last in mbox by walking indices in reverse so newest messages arrive first
                keys = list(box.keys())
                keys.reverse()
                for key in keys:
                    if state.cancel_requested or processed_in_folder >= max_for_folder:
                        break
                    processed_in_folder += 1
                    try:
                        msg = box.get_message(key)
                        mid = (msg.get("Message-ID") or "").strip()
                        mid_clean = mid.strip("<>")
                        if mid_clean and (mid in known_mids or mid_clean in known_mids):
                            state.skipped += 1
                            state.processed += 1
                            continue
                        raw_bytes = bytes(msg)
                        ar = db.archive_raw_mime(
                            raw_bytes,
                            folder_name=folder_label,
                            defer_attachment_indexing=True,
                        )
                        if ar.skipped:
                            state.skipped += 1
                        else:
                            state.imported += 1
                            if mid_clean:
                                known_mids.add(mid)
                                known_mids.add(mid_clean)
                            if on_archived and ar.message_id:
                                on_archived(ar.message_id)
                    except Exception:
                        state.failed += 1
                    state.processed += 1
                    if state.processed % 20 == 0:
                        state.message = f"[Thunderbird・{fname}] 歸檔中：{state.processed} / {grand_total} 封（新增 {state.imported}、略過 {state.skipped}）"
            finally:
                box.close()
        elif fmt == "maildir":
            files: list[Path] = []
            for sub in ("cur", "new"):
                d = fpath / sub
                if d.is_dir():
                    files.extend(p for p in d.iterdir() if p.is_file())
            files.sort(key=lambda p: p.stat().st_mtime, reverse=True)
            for mf in files[:max_for_folder]:
                if state.cancel_requested:
                    break
                try:
                    raw_bytes = mf.read_bytes()
                    ar = db.archive_raw_mime(
                        raw_bytes,
                        folder_name=folder_label,
                        defer_attachment_indexing=True,
                    )
                    if ar.skipped:
                        state.skipped += 1
                    else:
                        state.imported += 1
                        if on_archived and ar.message_id:
                            on_archived(ar.message_id)
                except Exception:
                    state.failed += 1
                state.processed += 1
                if state.processed % 20 == 0:
                    state.message = f"[Thunderbird・{fname}] 歸檔中：{state.processed} / {grand_total} 封（新增 {state.imported}、略過 {state.skipped}）"

    state.ok = True
    state.processed = max(state.processed, grand_total)
    state.message = f"Thunderbird 同步完成！新增 {state.imported} 封、略過已歸檔 {state.skipped} 封。"
    return True
