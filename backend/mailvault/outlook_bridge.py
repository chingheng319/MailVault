"""Direct local Outlook bridge (macOS AppleScript & Windows Outlook COM).

Supports:
- Listing all configured email accounts in desktop Outlook
- Syncing a specific email account (or all accounts)
- Syncing N newest messages OR all messages (limit=0)
"""

from __future__ import annotations

import json
import platform
import re
import subprocess
import tempfile
import threading
import time
from dataclasses import dataclass, field
from datetime import datetime, timedelta, timezone
from email.message import EmailMessage
from email.utils import format_datetime
from pathlib import Path
from typing import Any, Callable

from mailvault.db import MailVaultDB
from mailvault.thunderbird_bridge import (
    list_thunderbird_accounts,
    list_thunderbird_folders,
    run_thunderbird_sync,
)


@dataclass
class SyncJobState:
    running: bool = False
    cancel_requested: bool = False
    account_email: str = ""
    total: int = 0
    processed: int = 0
    imported: int = 0
    skipped: int = 0
    failed: int = 0
    message: str = ""
    hint: str = ""
    ok: bool = True

    def to_dict(self) -> dict[str, Any]:
        pct = round((self.processed / self.total) * 100, 1) if self.total > 0 else 0.0
        return {
            "running": self.running,
            "cancel_requested": self.cancel_requested,
            "account_email": self.account_email,
            "total": self.total,
            "processed": self.processed,
            "imported": self.imported,
            "skipped": self.skipped,
            "failed": self.failed,
            "percent": pct,
            "message": self.message,
            "hint": self.hint,
            "ok": self.ok,
        }


_MAC_MAIL_LIST_FOLDERS = r'''
on run argv
    set targetEmail to (item 1 of argv) as text
    tell application "Mail"
        if not running then return "ERR:NOT_RUNNING"
        set outList to {}
        repeat with a in accounts
            try
                set matched to false
                if targetEmail is "" then
                    set matched to true
                else
                    set addrs to email addresses of a
                    repeat with addr in addrs
                        if (contents of addr as text) is targetEmail then
                            set matched to true
                            exit repeat
                        end if
                    end repeat
                end if
                if matched then
                    repeat with mb in mailboxes of a
                        try
                            set mbName to name of mb
                            set mbCount to count of messages of mb
                            set end of outList to mbName & "|" & (mbCount as text)
                        end try
                    end repeat
                    if targetEmail is not "" then exit repeat
                end if
            end try
        end repeat
        set AppleScript's text item delimiters to linefeed
        return outList as text
    end tell
end run
'''

_MAC_MAIL_COUNT_SCRIPT = r'''
on run argv
    set targetEmail to (item 1 of argv) as text
    set targetFolder to (item 2 of argv) as text
    tell application "Mail"
        if not running then return "ERR:NOT_RUNNING"
        set targetBox to missing value
        repeat with a in accounts
            try
                set matched to false
                if targetEmail is "" then
                    set matched to true
                else
                    set addrs to email addresses of a
                    repeat with addr in addrs
                        if (contents of addr as text) is targetEmail then
                            set matched to true
                            exit repeat
                        end if
                    end repeat
                end if
                if matched then
                    repeat with mb in mailboxes of a
                        set mbName to name of mb
                        if targetFolder is not "" then
                            if mbName is targetFolder then
                                set targetBox to mb
                                exit repeat
                            end if
                        else
                            if mbName is "INBOX" or mbName is "Inbox" or mbName is "收件匣" then
                                set targetBox to mb
                                exit repeat
                            end if
                        end if
                    end repeat
                    if targetBox is not missing value then exit repeat
                end if
            end try
        end repeat
        if targetBox is missing value and targetEmail is "" and targetFolder is "" then set targetBox to inbox
        if targetBox is missing value then return "0"
        return (count of messages of targetBox) as text
    end tell
end run
'''

_MAC_MAIL_BATCH_IDS_SCRIPT = r'''
on run argv
    set startIdx to (item 1 of argv) as integer
    set endIdx to (item 2 of argv) as integer
    set targetEmail to (item 3 of argv) as text
    set targetFolder to (item 4 of argv) as text
    tell application "Mail"
        if not running then return "ERR:NOT_RUNNING"
        set targetBox to missing value
        repeat with a in accounts
            try
                set matched to false
                if targetEmail is "" then
                    set matched to true
                else
                    set addrs to email addresses of a
                    repeat with addr in addrs
                        if (contents of addr as text) is targetEmail then
                            set matched to true
                            exit repeat
                        end if
                    end repeat
                end if
                if matched then
                    repeat with mb in mailboxes of a
                        set mbName to name of mb
                        if targetFolder is not "" then
                            if mbName is targetFolder then
                                set targetBox to mb
                                exit repeat
                            end if
                        else
                            if mbName is "INBOX" or mbName is "Inbox" or mbName is "收件匣" then
                                set targetBox to mb
                                exit repeat
                            end if
                        end if
                    end repeat
                    if targetBox is not missing value then exit repeat
                end if
            end try
        end repeat
        if targetBox is missing value and targetEmail is "" and targetFolder is "" then set targetBox to inbox
        if targetBox is missing value then return ""
        set msgs to messages of targetBox
        set totalCount to count of msgs
        if startIdx > totalCount then return ""
        if endIdx > totalCount then set endIdx to totalCount
        set idList to {}
        repeat with i from startIdx to endIdx
            try
                set mid to message id of (item i of msgs)
                set end of idList to (i as text) & "|" & mid
            end try
        end repeat
        set AppleScript's text item delimiters to linefeed
        return idList as text
    end tell
end run
'''

_MAC_MAIL_FETCH_INDICES_SCRIPT = r'''
on run argv
    set idxCsv to (item 1 of argv) as text
    set targetEmail to (item 2 of argv) as text
    set targetFolder to (item 3 of argv) as text
    set AppleScript's text item delimiters to ","
    set idxStrings to text items of idxCsv
    tell application "Mail"
        if not running then return "ERR:NOT_RUNNING"
        set targetBox to missing value
        repeat with a in accounts
            try
                set matched to false
                if targetEmail is "" then
                    set matched to true
                else
                    set addrs to email addresses of a
                    repeat with addr in addrs
                        if (contents of addr as text) is targetEmail then
                            set matched to true
                            exit repeat
                        end if
                    end repeat
                end if
                if matched then
                    repeat with mb in mailboxes of a
                        set mbName to name of mb
                        if targetFolder is not "" then
                            if mbName is targetFolder then
                                set targetBox to mb
                                exit repeat
                            end if
                        else
                            if mbName is "INBOX" or mbName is "Inbox" or mbName is "收件匣" then
                                set targetBox to mb
                                exit repeat
                            end if
                        end if
                    end repeat
                    if targetBox is not missing value then exit repeat
                end if
            end try
        end repeat
        if targetBox is missing value and targetEmail is "" and targetFolder is "" then set targetBox to inbox
        if targetBox is missing value then return ""
        set msgs to messages of targetBox
        set outList to {}
        repeat with s in idxStrings
            set idx to (s as integer)
            try
                set rawSrc to source of (item idx of msgs)
                if rawSrc is not missing value and rawSrc is not "" then
                    set end of outList to "<<<MAILVAULT_MSG_START>>>" & linefeed & rawSrc & linefeed & "<<<MAILVAULT_MSG_END>>>"
                end if
            end try
        end repeat
        set AppleScript's text item delimiters to linefeed
        return outList as text
    end tell
end run
'''


@dataclass
class OutlookSyncResult:
    ok: bool
    platform: str
    imported: int = 0
    skipped: int = 0
    message: str = ""
    hint: str = ""


_MAC_MAIL_LIST_ACCOUNTS = r'''
tell application "Mail"
    if not running then
        return "ERR:NOT_RUNNING"
    end if
    set accList to {}
    repeat with a in accounts
        try
            set nm to name of a
            set addrs to email addresses of a
            if (count of addrs) > 0 then
                set em to item 1 of addrs
                set end of accList to em & "|" & nm & "|Apple Mail"
            end if
        end try
    end repeat
    set AppleScript's text item delimiters to linefeed
    return accList as text
end tell
'''

_MAC_MAIL_SYNC_SCRIPT = r'''
on run argv
    set maxCount to (item 1 of argv) as integer
    set targetEmail to (item 2 of argv) as text
    tell application "Mail"
        if not running then
            return "ERR:NOT_RUNNING"
        end if
        set targetBox to missing value
        if targetEmail is not "" then
            repeat with a in accounts
                try
                    set addrs to email addresses of a
                    repeat with addr in addrs
                        if (addr as text) is targetEmail then
                            repeat with mb in mailboxes of a
                                set mbName to name of mb
                                if mbName is "INBOX" or mbName is "Inbox" or mbName is "收件匣" then
                                    set targetBox to mb
                                    exit repeat
                                end if
                            end repeat
                            exit repeat
                        end if
                    end repeat
                end try
                if targetBox is not missing value then exit repeat
            end repeat
        end if
        if targetBox is missing value then
            set targetBox to inbox
        end if
        set msgs to messages of targetBox
        set totalCount to count of msgs
        if totalCount is 0 then
            return "EMPTY"
        end if
        if maxCount is 0 or totalCount < maxCount then
            set maxCount to totalCount
        end if
        set outList to {}
        repeat with i from 1 to maxCount
            set m to item i of msgs
            try
                set rawSrc to source of m
                if rawSrc is not missing value and rawSrc is not "" then
                    set end of outList to "<<<MAILVAULT_MSG_START>>>" & linefeed & rawSrc & linefeed & "<<<MAILVAULT_MSG_END>>>"
                end if
            end try
        end repeat
        set AppleScript's text item delimiters to linefeed
        return outList as text
    end tell
end run
'''

_MAC_LIST_ACCOUNTS = r'''
tell application "Microsoft Outlook"
    if not running then
        return "ERR:NOT_RUNNING"
    end if
    set accList to {}
    try
        repeat with a in exchange accounts
            try
                set em to email address of a
                set nm to name of a
                if em is not missing value and em is not "" then
                    set end of accList to em & "|" & nm & "|Exchange"
                end if
            end try
        end repeat
        repeat with a in imap accounts
            try
                set em to email address of a
                set nm to name of a
                if em is not missing value and em is not "" then
                    set end of accList to em & "|" & nm & "|IMAP"
                end if
            end try
        end repeat
        repeat with a in pop accounts
            try
                set em to email address of a
                set nm to name of a
                if em is not missing value and em is not "" then
                    set end of accList to em & "|" & nm & "|POP"
                end if
            end try
        end repeat
    on error errMsg
        return "ERR:NEW_OUTLOOK:" & errMsg
    end try
    set AppleScript's text item delimiters to linefeed
    return accList as text
end tell
'''

_MAC_SYNC_SCRIPT = r'''
on run argv
    set maxCount to (item 1 of argv) as integer
    set targetEmail to (item 2 of argv) as text
    tell application "Microsoft Outlook"
        if not running then
            return "ERR:NOT_RUNNING"
        end if
        set targetInbox to missing value
        try
            if targetEmail is not "" then
                repeat with a in exchange accounts
                    try
                        if (email address of a) is targetEmail then
                            set targetInbox to inbox of a
                            exit repeat
                        end if
                    end try
                end repeat
                if targetInbox is missing value then
                    repeat with a in imap accounts
                        try
                            if (email address of a) is targetEmail then
                                set targetInbox to inbox of a
                                exit repeat
                            end if
                        end try
                    end repeat
                end if
                if targetInbox is missing value then
                    repeat with a in pop accounts
                        try
                            if (email address of a) is targetEmail then
                                set targetInbox to inbox of a
                                exit repeat
                            end if
                        end try
                    end repeat
                end if
            end if
            if targetInbox is missing value then
                set targetInbox to inbox
            end if
            set msgs to messages of targetInbox
        on error errMsg
            return "ERR:NEW_OUTLOOK:" & errMsg
        end try

        set totalCount to count of msgs
        set accTotal to (count of exchange accounts) + (count of imap accounts) + (count of pop accounts)
        if totalCount is 0 then
            if accTotal is 0 then
                return "ERR:NEW_OUTLOOK_EMPTY"
            end if
            return "EMPTY"
        end if
        if maxCount is 0 or totalCount < maxCount then
            set maxCount to totalCount
        end if

        set outList to {}
        repeat with i from 1 to maxCount
            set m to item i of msgs
            try
                set rawSrc to source of m
                if rawSrc is not missing value and rawSrc is not "" then
                    set end of outList to "<<<MAILVAULT_MSG_START>>>" & linefeed & rawSrc & linefeed & "<<<MAILVAULT_MSG_END>>>"
                end if
            end try
        end repeat
        set AppleScript's text item delimiters to linefeed
        return outList as text
    end tell
end run
'''

_WIN_OUTLOOK_HELPER = r'''
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8
function Get-OutlookApp {
    try {
        return [System.Runtime.InteropServices.Marshal]::GetActiveObject("Outlook.Application")
    } catch {
        return New-Object -ComObject Outlook.Application
    }
}
'''

_WIN_LIST_ACCOUNTS = _WIN_OUTLOOK_HELPER + r'''
try {
    $outlook = Get-OutlookApp
    $ns = $outlook.GetNamespace("MAPI")
    $res = @()
    foreach ($acc in $ns.Accounts) {
        if ($acc.SmtpAddress) {
            $res += @{
                email = $acc.SmtpAddress
                name = $acc.DisplayName
                kind = "Outlook"
                source = "outlook"
            }
        }
    }
    if ($res.Count -eq 0) { Write-Output "[]" }
    else { ConvertTo-Json -InputObject @($res) -Depth 3 -Compress }
} catch {
    Write-Output ("ERR:" + $_.Exception.Message)
}
'''

_WIN_LIST_FOLDERS = r'''
param([string]$TargetEmail = "")
''' + _WIN_OUTLOOK_HELPER + r'''
try {
    $outlook = Get-OutlookApp
    $ns = $outlook.GetNamespace("MAPI")
    $root = $null
    if ($TargetEmail -ne "") {
        foreach ($acc in $ns.Accounts) {
            if ($acc.SmtpAddress -ieq $TargetEmail) {
                $root = $acc.DeliveryStore.GetRootFolder()
                break
            }
        }
    }
    if ($null -eq $root) { $root = $ns.DefaultStore.GetRootFolder() }
    $res = @()
    foreach ($f in $root.Folders) {
        try {
            if ($f.DefaultItemType -eq 0) {
                $cnt = $f.Items.Count
                if ($cnt -gt 0) {
                    $res += @{ name = $f.Name; count = $cnt }
                }
            }
        } catch {}
    }
    if ($res.Count -eq 0) { Write-Output "[]" }
    else { ConvertTo-Json -InputObject @($res) -Depth 3 -Compress }
} catch {
    Write-Output ("ERR:" + $_.Exception.Message)
}
'''

_WIN_SYNC_SCRIPT = r'''
param([int]$Limit = 50, [string]$TargetEmail = "", [string]$FolderName = "")
''' + _WIN_OUTLOOK_HELPER + r'''
try {
    $outlook = Get-OutlookApp
    $ns = $outlook.GetNamespace("MAPI")
    $store = $null
    if ($TargetEmail -ne "") {
        foreach ($acc in $ns.Accounts) {
            if ($acc.SmtpAddress -ieq $TargetEmail) {
                $store = $acc.DeliveryStore
                break
            }
        }
    }
    if ($null -eq $store) { $store = $ns.DefaultStore }

    $targetFolder = $null
    if ($FolderName -ne "") {
        $root = $store.GetRootFolder()
        foreach ($f in $root.Folders) {
            if ($f.Name -eq $FolderName) {
                $targetFolder = $f
                break
            }
        }
    }
    if ($null -eq $targetFolder) {
        $targetFolder = $store.GetDefaultFolder(6)
    }

    $items = $targetFolder.Items
    $items.Sort("[ReceivedTime]", $true)
    $results = @()
    $count = 0
    foreach ($item in $items) {
        if ($Limit -gt 0 -and $count -ge $Limit) { break }
        if ($item.Class -ne 43) { continue }
        $attList = @()
        $tempDir = Join-Path $env:TEMP ("mv_" + [guid]::NewGuid().ToString("N"))
        if ($item.Attachments.Count -gt 0) {
            New-Item -ItemType Directory -Path $tempDir -Force | Out-Null
            foreach ($att in $item.Attachments) {
                try {
                    $fpath = Join-Path $tempDir $att.FileName
                    $att.SaveAsFile($fpath)
                    $bytes = [System.IO.File]::ReadAllBytes($fpath)
                    $attList += @{
                        filename = $att.FileName
                        b64 = [Convert]::ToBase64String($bytes)
                    }
                } catch {}
            }
            Remove-Item -Path $tempDir -Recurse -Force -ErrorAction SilentlyContinue
        }
        $results += @{
            entry_id = $item.EntryID
            subject = $item.Subject
            sender_name = $item.SenderName
            sender_email = $item.SenderEmailAddress
            to = $item.To
            cc = $item.CC
            received = $item.ReceivedTime.ToUniversalTime().ToString("o")
            body = $item.Body
            html = $item.HTMLBody
            attachments = $attList
        }
        $count++
    }
    if ($results.Count -eq 0) { Write-Output "[]" }
    else { ConvertTo-Json -InputObject @($results) -Depth 5 -Compress }
} catch {
    Write-Output ("ERR:" + $_.Exception.Message)
}
'''


def _run_ps1(script_text: str, args: list[str] | None = None, timeout: int = 30) -> subprocess.CompletedProcess[str]:
    """Run a PowerShell script via a UTF-8 temp .ps1 file so param(...) and Unicode work reliably."""
    with tempfile.NamedTemporaryFile(
        mode="w", suffix=".ps1", encoding="utf-8-sig", delete=False
    ) as tf:
        tf.write(script_text)
        ps1_path = tf.name
    try:
        cmd = ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", ps1_path]
        if args:
            cmd.extend(args)
        return subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=timeout,
        )
    finally:
        try:
            Path(ps1_path).unlink(missing_ok=True)
        except OSError:
            pass


def detect_platform_info() -> dict[str, str]:
    sys_name = platform.system()
    if sys_name == "Darwin":
        return {"os": "macOS", "label": "Mac 版 Outlook"}
    if sys_name == "Windows":
        return {"os": "Windows", "label": "Windows Office Outlook"}
    return {"os": sys_name, "label": "桌面版 Outlook"}


def list_outlook_accounts() -> dict[str, Any]:
    """Return all email accounts detected in desktop Outlook and (on macOS) Apple Mail."""
    sys_name = platform.system()
    if sys_name == "Darwin":
        accounts: list[dict[str, str]] = []
        seen: set[tuple[str, str]] = set()

        # 1. Check Apple Mail (works seamlessly even when user uses New Outlook for Mac)
        try:
            proc_mail = subprocess.run(
                ["osascript", "-e", _MAC_MAIL_LIST_ACCOUNTS],
                capture_output=True,
                text=True,
                timeout=15,
            )
            out_mail = (proc_mail.stdout or "").strip()
            if proc_mail.returncode == 0 and out_mail and not out_mail.startswith("ERR:"):
                for line in out_mail.splitlines():
                    parts = line.split("|")
                    if len(parts) >= 2 and parts[0].strip():
                        em = parts[0].strip()
                        key = (em.lower(), "apple_mail")
                        if key in seen:
                            continue
                        seen.add(key)
                        accounts.append(
                            {
                                "email": em,
                                "name": parts[1].strip() or em,
                                "kind": "Apple Mail",
                                "source": "apple_mail",
                            }
                        )
        except Exception:
            pass

        # 2. Check Microsoft Outlook (Legacy)
        try:
            proc = subprocess.run(
                ["osascript", "-e", _MAC_LIST_ACCOUNTS],
                capture_output=True,
                text=True,
                timeout=15,
            )
            out = (proc.stdout or "").strip()
            if proc.returncode == 0 and out and not out.startswith("ERR:"):
                for line in out.splitlines():
                    parts = line.split("|")
                    if len(parts) >= 2 and parts[0].strip():
                        em = parts[0].strip()
                        key = (em.lower(), "outlook")
                        if key in seen:
                            continue
                        seen.add(key)
                        accounts.append(
                            {
                                "email": em,
                                "name": parts[1].strip() or em,
                                "kind": f"Outlook {parts[2].strip()}" if len(parts) > 2 else "Outlook",
                                "source": "outlook",
                            }
                        )
        except Exception:
            pass

        # 3. Also include Thunderbird accounts if installed on macOS
        for tb in list_thunderbird_accounts():
            key = (tb["email"].lower(), "thunderbird")
            if key not in seen:
                seen.add(key)
                accounts.append(tb)

        if accounts:
            return {"ok": True, "accounts": accounts, "message": ""}
        return {
            "ok": False,
            "accounts": [],
            "message": "未偵測到可讀取的信箱（請開啟 Apple 郵件、Thunderbird 或傳統版 Outlook）",
        }

    if sys_name == "Windows":
        accounts = []
        # 1. Classic Office Outlook (COM)
        try:
            proc = _run_ps1(_WIN_LIST_ACCOUNTS, timeout=20)
            out = (proc.stdout or "").strip()
            if out and not out.startswith("ERR:"):
                parsed = json.loads(out)
                if isinstance(parsed, dict):
                    parsed = [parsed]
                accounts.extend(parsed)
        except Exception:
            pass

        # 2. Thunderbird (works on Windows 11 even when only New Outlook is installed)
        accounts.extend(list_thunderbird_accounts())

        if accounts:
            return {"ok": True, "accounts": accounts, "message": ""}
        return {
            "ok": False,
            "accounts": [],
            "message": "未偵測到傳統版 Outlook 或 Thunderbird 信箱",
        }

    return {"ok": False, "accounts": [], "message": "不支援的作業系統"}


def sync_from_local_outlook(
    db: MailVaultDB,
    *,
    limit: int = 50,
    account_email: str = "",
    source: str = "auto",
    on_archived: Callable[[str], None] | None = None,
) -> OutlookSyncResult:
    """Pull emails directly from desktop Outlook or (on macOS) Apple Mail.

    limit=0 means sync ALL messages in the selected account's Inbox.
    """
    sys_name = platform.system()
    clean_email = (account_email or "").strip()

    if sys_name == "Darwin":
        if source == "apple_mail":
            return _sync_macos_apple_mail(
                db, limit=limit, account_email=clean_email, on_archived=on_archived
            )
        if source == "auto":
            # Prefer Apple Mail if running & has accounts, otherwise fall back to Outlook
            mail_res = _sync_macos_apple_mail(
                db, limit=limit, account_email=clean_email, on_archived=on_archived
            )
            if mail_res.ok:
                return mail_res
        return _sync_macos_outlook(db, limit=limit, account_email=clean_email, on_archived=on_archived)
    if sys_name == "Windows":
        return _sync_windows_outlook(db, limit=limit, account_email=clean_email, on_archived=on_archived)

    return OutlookSyncResult(
        ok=False,
        platform=sys_name,
        message="目前系統不支援直接連線桌面版郵件軟體。",
        hint="請直接從郵件軟體拖曳信件到匯入區即可。",
    )


def _is_default_selected_folder(name: str) -> bool:
    low = name.strip().lower()
    return low in {"inbox", "收件匣", "sent", "sent items", "sent messages", "寄件備份"}


def _is_skip_by_default_folder(name: str) -> bool:
    low = name.strip().lower()
    return any(
        k in low
        for k in ("trash", "deleted", "junk", "spam", "draft", "垃圾", "刪除", "草稿", "感染", "rss", "outbox", "寄件匣")
    )


def list_outlook_folders(account_email: str = "", source: str = "auto") -> dict[str, Any]:
    """List mail folders and message counts for the selected account."""
    sys_name = platform.system()
    clean_email = (account_email or "").strip()

    if source == "thunderbird":
        return list_thunderbird_folders(account_email=clean_email)

    if sys_name == "Darwin" and source in {"apple_mail", "auto"}:
        try:
            proc = subprocess.run(
                ["osascript", "-e", _MAC_MAIL_LIST_FOLDERS, clean_email],
                capture_output=True,
                text=True,
                timeout=20,
            )
            out = (proc.stdout or "").strip()
            if proc.returncode == 0 and out and not out.startswith("ERR:"):
                folders: list[dict[str, Any]] = []
                seen: set[str] = set()
                for ln in out.splitlines():
                    if "|" not in ln:
                        continue
                    fname, _, cnt_str = ln.rpartition("|")
                    fname = fname.strip()
                    if not fname or fname in seen:
                        continue
                    seen.add(fname)
                    try:
                        cnt = int(cnt_str.strip())
                    except ValueError:
                        cnt = 0
                    is_rec = _is_default_selected_folder(fname)
                    is_junk = _is_skip_by_default_folder(fname)
                    # Hide empty folders so users only see folders that actually contain emails
                    if cnt == 0:
                        continue
                    folders.append(
                        {
                            "name": fname,
                            "count": cnt,
                            "recommended": is_rec,
                            "is_system_junk": is_junk,
                        }
                    )
                # Put recommended (Inbox/Sent) first, then non-junk folders by count
                folders.sort(
                    key=lambda x: (
                        0 if x["recommended"] else (2 if x["is_system_junk"] else 1),
                        -x["count"],
                        x["name"],
                    )
                )
                return {"ok": True, "folders": folders}
        except Exception as exc:
            return {"ok": False, "folders": [], "message": str(exc)}

    if sys_name == "Windows":
        try:
            proc = _run_ps1(_WIN_LIST_FOLDERS, ["-TargetEmail", clean_email], timeout=20)
            out = (proc.stdout or "").strip()
            if proc.returncode == 0 and out and not out.startswith("ERR:"):
                raw = json.loads(out)
                if isinstance(raw, dict):
                    raw = [raw]
                folders = [
                    {
                        "name": f["name"],
                        "count": int(f.get("count") or 0),
                        "recommended": _is_default_selected_folder(f["name"]),
                        "is_system_junk": _is_skip_by_default_folder(f["name"]),
                    }
                    for f in raw
                ]
                folders.sort(
                    key=lambda x: (
                        0 if x["recommended"] else (2 if x["is_system_junk"] else 1),
                        -x["count"],
                        x["name"],
                    )
                )
                return {"ok": True, "folders": folders}
        except Exception:
            pass
        # Fallback to Thunderbird if Outlook COM is unavailable on Windows 11 (New Outlook)
        tb_res = list_thunderbird_folders(account_email=clean_email)
        if tb_res.get("ok"):
            return tb_res

    return {"ok": False, "folders": []}


def start_background_sync(
    db: MailVaultDB,
    state: SyncJobState,
    *,
    limit: int = 50,
    account_email: str = "",
    source: str = "auto",
    folders: list[str] | None = None,
    on_archived: Callable[[str], None] | None = None,
) -> None:
    """Run sync in a background thread with real-time multi-folder batch progress and cancellation."""
    if state.running:
        return

    selected_folders = [f.strip() for f in (folders or []) if f and f.strip()]
    if not selected_folders:
        selected_folders = [""]  # Default to Inbox

    state.running = True
    state.cancel_requested = False
    state.account_email = account_email
    state.total = 0
    state.processed = 0
    state.imported = 0
    state.skipped = 0
    state.failed = 0
    state.ok = True
    state.hint = ""
    state.message = "正在連線郵件軟體並計算所選資料夾信件總數..."

    def _worker() -> None:
        try:
            if source == "thunderbird":
                run_thunderbird_sync(
                    db,
                    state,
                    limit=limit,
                    account_email=account_email,
                    folders=selected_folders,
                    on_archived=on_archived,
                )
                return

            sys_name = platform.system()
            if sys_name == "Darwin" and source in {"apple_mail", "auto"}:
                if _run_batched_apple_mail(
                    db,
                    state,
                    limit=limit,
                    account_email=account_email,
                    folders=selected_folders,
                    on_archived=on_archived,
                ):
                    return
                if source == "apple_mail":
                    return

            if sys_name == "Windows":
                # If user picked auto and Thunderbird is available while Classic Outlook is not
                if source == "auto" and list_thunderbird_accounts():
                    if run_thunderbird_sync(
                        db,
                        state,
                        limit=limit,
                        account_email=account_email,
                        folders=selected_folders,
                        on_archived=on_archived,
                    ):
                        return

                total_imp = 0
                total_skip = 0
                for f_name in selected_folders:
                    if state.cancel_requested:
                        break
                    state.message = f"[{f_name or 'Inbox'}] 正在同步 Windows Outlook..."
                    res = _sync_windows_outlook(
                        db,
                        limit=limit,
                        account_email=account_email,
                        folder_name=f_name,
                        on_archived=on_archived,
                    )
                    if not res.ok:
                        state.ok = False
                        state.message = res.message
                        state.hint = res.hint
                        return
                    total_imp += res.imported
                    total_skip += res.skipped
                    state.imported = total_imp
                    state.skipped = total_skip
                    state.processed = total_imp + total_skip
                    state.total = state.processed
                state.ok = True
                state.message = f"Windows Outlook 同步完成：新增 {total_imp} 封、略過已歸檔 {total_skip} 封。"
                return

            # Fallback to single-shot sync (Legacy Mac Outlook)
            res = sync_from_local_outlook(
                db,
                limit=limit,
                account_email=account_email,
                source=source,
                on_archived=on_archived,
            )
            state.ok = res.ok
            state.imported = res.imported
            state.skipped = res.skipped
            state.processed = res.imported + res.skipped
            state.total = state.processed
            state.message = res.message
            state.hint = res.hint
        except Exception as exc:
            state.ok = False
            state.message = f"同步發生錯誤：{exc}"
        finally:
            state.running = False

    threading.Thread(target=_worker, daemon=True).start()


DEFAULT_AUTOSYNC_CONFIG: dict[str, Any] = {
    "enabled": False,
    "interval_minutes": 30,
    "account_email": "",
    "source": "auto",
    "folders": [],
    "limit": 200,
    "last_run_at": None,
}


class AutoSyncScheduler:
    """Persistent background scheduler that periodically triggers incremental local sync."""

    SETTING_KEY = "auto_sync_config"

    def __init__(
        self,
        db: MailVaultDB,
        sync_state: SyncJobState,
        *,
        on_archived: Callable[[str], None] | None = None,
        tick_seconds: float = 15.0,
    ) -> None:
        self.db = db
        self.sync_state = sync_state
        self.on_archived = on_archived
        self.tick_seconds = tick_seconds
        self._stop_event = threading.Event()
        self._thread: threading.Thread | None = None

    def get_config(self) -> dict[str, Any]:
        saved = self.db.get_setting(self.SETTING_KEY, {}) or {}
        cfg = {**DEFAULT_AUTOSYNC_CONFIG, **saved}
        cfg["next_run_at"] = self._compute_next_run(cfg)
        return cfg

    def update_config(self, updates: dict[str, Any]) -> dict[str, Any]:
        cfg = self.get_config()
        cfg.pop("next_run_at", None)
        for k in ("enabled", "interval_minutes", "account_email", "source", "folders", "limit"):
            if k in updates and updates[k] is not None:
                cfg[k] = updates[k]
        cfg["interval_minutes"] = max(5, min(int(cfg["interval_minutes"]), 10080))
        self.db.set_setting(self.SETTING_KEY, cfg)
        cfg["next_run_at"] = self._compute_next_run(cfg)
        return cfg

    @staticmethod
    def _compute_next_run(cfg: dict[str, Any]) -> str | None:
        if not cfg.get("enabled"):
            return None
        interval = timedelta(minutes=int(cfg.get("interval_minutes") or 30))
        last = cfg.get("last_run_at")
        if not last:
            return (datetime.now(timezone.utc) + interval).isoformat()
        try:
            last_dt = datetime.fromisoformat(str(last).replace("Z", "+00:00"))
            return (last_dt + interval).isoformat()
        except ValueError:
            return (datetime.now(timezone.utc) + interval).isoformat()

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

    def _is_due(self, cfg: dict[str, Any]) -> bool:
        if not cfg.get("enabled"):
            return False
        interval = timedelta(minutes=int(cfg.get("interval_minutes") or 30))
        last = cfg.get("last_run_at")
        if not last:
            return True
        try:
            last_dt = datetime.fromisoformat(str(last).replace("Z", "+00:00"))
        except ValueError:
            return True
        return datetime.now(timezone.utc) >= last_dt + interval

    def _loop(self) -> None:
        while not self._stop_event.is_set():
            try:
                cfg = self.get_config()
                if not self.sync_state.running and self._is_due(cfg):
                    now_iso = datetime.now(timezone.utc).isoformat()
                    cfg_save = {k: v for k, v in cfg.items() if k != "next_run_at"}
                    cfg_save["last_run_at"] = now_iso
                    self.db.set_setting(self.SETTING_KEY, cfg_save)
                    start_background_sync(
                        self.db,
                        self.sync_state,
                        limit=int(cfg.get("limit") or 200),
                        account_email=str(cfg.get("account_email") or ""),
                        source=str(cfg.get("source") or "auto"),
                        folders=list(cfg.get("folders") or []),
                        on_archived=self.on_archived,
                    )
            except Exception:
                pass
            self._stop_event.wait(self.tick_seconds)


_MAC_COMPOSE_SCRIPT = r'''
on run argv
    set subjText to item 1 of argv
    set toAddr to item 2 of argv
    set bodyFile to item 3 of argv
    set attListText to item 4 of argv
    set bodyText to read (POSIX file bodyFile) as «class utf8»
    tell application "Mail"
        set newMsg to make new outgoing message with properties {subject:subjText, content:bodyText, visible:true}
        tell newMsg
            if toAddr is not "" then
                make new to recipient at end of to recipients with properties {address:toAddr}
            end if
            if attListText is not "" then
                set AppleScript's text item delimiters to linefeed
                set attPaths to text items of attListText
                repeat with p in attPaths
                    if (p as text) is not "" then
                        try
                            make new attachment with properties {file name:(POSIX file (p as text))} at after the last paragraph
                        end try
                    end if
                end repeat
            end if
        end tell
        activate
    end tell
    return "OK"
end run
'''

_WIN_COMPOSE_SCRIPT = r'''
param([string]$Subject, [string]$ToAddr, [string]$BodyFile, [string]$AttListFile)
''' + _WIN_OUTLOOK_HELPER + r'''
try {
    $outlook = Get-OutlookApp
    $mail = $outlook.CreateItem(0)
    $mail.Subject = $Subject
    if ($ToAddr -ne "") { $mail.To = $ToAddr }
    $mail.Body = [System.IO.File]::ReadAllText($BodyFile, [System.Text.Encoding]::UTF8)
    if ($AttListFile -ne "" -and (Test-Path $AttListFile)) {
        foreach ($p in [System.IO.File]::ReadAllLines($AttListFile, [System.Text.Encoding]::UTF8)) {
            if ($p -and (Test-Path $p)) {
                $mail.Attachments.Add($p) | Out-Null
            }
        }
    }
    $mail.Display()
    Write-Output "OK"
} catch {
    Write-Output ("ERR:" + $_.Exception.Message)
}
'''

_SAFE_ATT_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]+')


def compose_local_draft(db: MailVaultDB, message_id: str, mode: str = "forward") -> dict[str, Any]:
    """Open a pre-filled Reply or Forward draft in local Apple Mail (macOS) or Outlook (Windows)."""
    detail = db.get_message_detail(message_id)
    if detail is None:
        return {"ok": False, "message": "找不到該封郵件"}

    raw_subj = (detail["subject"] or "(無主旨)").strip()
    is_reply = mode.lower() == "reply"

    if is_reply:
        subject = raw_subj if raw_subj.lower().startswith("re:") else f"Re: {raw_subj}"
        to_addr = (detail["sender_email"] or "").strip()
    else:
        subject = raw_subj if raw_subj.lower().startswith(("fw:", "fwd:")) else f"FW: {raw_subj}"
        to_addr = ""

    sender_disp = (
        f"{detail['sender_name']} <{detail['sender_email']}>"
        if detail["sender_name"] and detail["sender_email"]
        else (detail["sender_email"] or detail["sender_name"] or "")
    )
    quoted_body = (
        "\n\n"
        "---------- 原始郵件 ----------\n"
        f"寄件人：{sender_disp}\n"
        f"日期：{detail['received_at']}\n"
        f"主旨：{raw_subj}\n"
        f"收件人：{', '.join(detail['recipients_to'])}\n"
        "------------------------------\n\n"
        f"{detail['body_text'] or ''}\n"
    )

    draft_dir = Path(tempfile.gettempdir()) / "mailvault_drafts" / message_id[:12]
    draft_dir.mkdir(parents=True, exist_ok=True)
    body_file = draft_dir / "body.txt"
    body_file.write_text(quoted_body, encoding="utf-8")

    # Restore original attachments when forwarding
    att_paths: list[str] = []
    if not is_reply and detail["attachments"]:
        for att in detail["attachments"]:
            if att.get("is_inline"):
                continue
            data_tuple = db.get_attachment_data(att["id"])
            if data_tuple is None:
                continue
            fname, _, content = data_tuple
            safe_name = _SAFE_ATT_RE.sub("_", fname).strip(" .") or f"attachment_{att['id']}"
            out_path = draft_dir / safe_name
            out_path.write_bytes(content)
            att_paths.append(str(out_path))

    sys_name = platform.system()
    if sys_name == "Darwin":
        try:
            proc = subprocess.run(
                [
                    "osascript",
                    "-e",
                    _MAC_COMPOSE_SCRIPT,
                    subject,
                    to_addr,
                    str(body_file),
                    "\n".join(att_paths),
                ],
                capture_output=True,
                text=True,
                timeout=30,
            )
            if proc.returncode == 0:
                action_label = "回覆" if is_reply else "轉寄"
                att_note = f"（已自動夾帶 {len(att_paths)} 個原附件）" if att_paths else ""
                return {"ok": True, "message": f"已在 Apple 郵件開啟{action_label}草稿視窗{att_note}"}
            return {"ok": False, "message": f"無法開啟草稿視窗：{proc.stderr.strip()}"}
        except Exception as exc:
            return {"ok": False, "message": f"開啟草稿失敗：{exc}"}

    if sys_name == "Windows":
        att_list_file = draft_dir / "atts.txt"
        att_list_file.write_text("\n".join(att_paths), encoding="utf-8")
        try:
            proc = _run_ps1(
                _WIN_COMPOSE_SCRIPT,
                [
                    "-Subject",
                    subject,
                    "-ToAddr",
                    to_addr,
                    "-BodyFile",
                    str(body_file),
                    "-AttListFile",
                    str(att_list_file),
                ],
                timeout=30,
            )
            out = (proc.stdout or "").strip()
            if proc.returncode == 0 and out == "OK":
                action_label = "回覆" if is_reply else "轉寄"
                att_note = f"（已自動夾帶 {len(att_paths)} 個原附件）" if att_paths else ""
                return {"ok": True, "message": f"已在 Outlook 開啟{action_label}草稿視窗{att_note}"}
            return {"ok": False, "message": f"無法開啟 Outlook 草稿：{out or proc.stderr.strip()}"}
        except Exception as exc:
            return {"ok": False, "message": f"開啟草稿失敗：{exc}"}

    return {"ok": False, "message": "目前作業系統不支援自動開啟草稿視窗"}


def _run_batched_apple_mail(
    db: MailVaultDB,
    state: SyncJobState,
    *,
    limit: int,
    account_email: str,
    folders: list[str],
    on_archived: Callable[[str], None] | None,
) -> bool:
    """Fast batched multi-folder Apple Mail sync with O(1) Message-ID skip."""
    folder_targets: list[tuple[str, int]] = []
    grand_total = 0

    for f_name in folders:
        try:
            cnt_proc = subprocess.run(
                ["osascript", "-e", _MAC_MAIL_COUNT_SCRIPT, account_email, f_name],
                capture_output=True,
                text=True,
                timeout=20,
            )
        except Exception:
            return False

        cnt_out = (cnt_proc.stdout or "").strip()
        if cnt_proc.returncode != 0 or not cnt_out or cnt_out.startswith("ERR:"):
            return False

        try:
            box_total = int(cnt_out)
        except ValueError:
            box_total = 0

        target_n = box_total if (limit == 0 or box_total < limit) else limit
        if target_n > 0:
            folder_targets.append((f_name, target_n))
            grand_total += target_n

    state.total = grand_total
    if grand_total == 0:
        state.ok = True
        state.message = "所選資料夾中目前沒有信件。"
        return True

    # Load existing + user-deleted Message-IDs into a set for O(1) skip without reading MIME source
    existing_mids = db.get_known_message_ids()

    id_batch_size = 50
    fetch_batch_size = 10

    for f_name, target_total in folder_targets:
        display_folder = f_name or "Inbox"
        folder_label = f"{display_folder} ({account_email})" if account_email else display_folder

        for start_idx in range(1, target_total + 1, id_batch_size):
            if state.cancel_requested:
                state.message = f"已手動停止：新增 {state.imported} 封、略過重複 {state.skipped} 封。"
                return True

            end_idx = min(start_idx + id_batch_size - 1, target_total)
            state.message = f"[{display_folder}] 比對第 {start_idx}～{end_idx} 封（總進度 {state.processed}/{grand_total}）..."

            id_proc = subprocess.run(
                ["osascript", "-e", _MAC_MAIL_BATCH_IDS_SCRIPT, str(start_idx), str(end_idx), account_email, f_name],
                capture_output=True,
                text=True,
                timeout=30,
            )
            id_lines = [ln for ln in (id_proc.stdout or "").splitlines() if "|" in ln]

            to_fetch: list[str] = []
            for ln in id_lines:
                idx_str, _, mid_raw = ln.partition("|")
                mid_clean = mid_raw.strip().strip("<>")
                if mid_clean and (mid_clean in existing_mids or f"<{mid_clean}>" in existing_mids):
                    state.skipped += 1
                    state.processed += 1
                else:
                    to_fetch.append(idx_str.strip())

            for f_start in range(0, len(to_fetch), fetch_batch_size):
                if state.cancel_requested:
                    state.message = f"已手動停止：新增 {state.imported} 封、略過重複 {state.skipped} 封。"
                    return True

                sub_indices = to_fetch[f_start : f_start + fetch_batch_size]
                state.message = f"[{display_folder}] 歸檔中：{state.processed} / {grand_total} 封（新增 {state.imported}、略過 {state.skipped}）"

                try:
                    fetch_proc = subprocess.run(
                        ["osascript", "-e", _MAC_MAIL_FETCH_INDICES_SCRIPT, ",".join(sub_indices), account_email, f_name],
                        capture_output=True,
                        text=True,
                        timeout=120,
                    )
                except subprocess.TimeoutExpired:
                    state.failed += len(sub_indices)
                    state.processed += len(sub_indices)
                    continue

                chunks = (fetch_proc.stdout or "").split("<<<MAILVAULT_MSG_START>>>")
                fetched_in_batch = 0
                for chunk in chunks:
                    if "<<<MAILVAULT_MSG_END>>>" not in chunk:
                        continue
                    raw_text = chunk.split("<<<MAILVAULT_MSG_END>>>", 1)[0].strip()
                    if not raw_text:
                        continue
                    fetched_in_batch += 1
                    try:
                        res = db.archive_raw_mime(
                            raw_text.encode("utf-8", errors="replace"),
                            folder_name=folder_label,
                            defer_attachment_indexing=True,
                        )
                        if res.skipped:
                            state.skipped += 1
                        else:
                            state.imported += 1
                            if on_archived and res.message_id:
                                on_archived(res.message_id)
                    except Exception:
                        state.failed += 1
                    state.processed += 1

                missing = len(sub_indices) - fetched_in_batch
                if missing > 0:
                    state.processed += missing

    state.ok = True
    state.processed = grand_total
    state.message = f"全部所選資料夾同步完成！新增 {state.imported} 封、略過已歸檔 {state.skipped} 封。"
    return True


def _sync_macos_apple_mail(
    db: MailVaultDB,
    *,
    limit: int,
    account_email: str,
    on_archived: Callable[[str], None] | None,
) -> OutlookSyncResult:
    timeout_sec = 600 if limit == 0 or limit > 500 else 120
    try:
        proc = subprocess.run(
            ["osascript", "-e", _MAC_MAIL_SYNC_SCRIPT, str(limit), account_email],
            capture_output=True,
            text=True,
            timeout=timeout_sec,
        )
    except subprocess.TimeoutExpired:
        return OutlookSyncResult(
            ok=False,
            platform="macOS (Apple Mail)",
            message="連線 Apple 郵件逾時，建議先選 200 或 500 封分批同步。",
        )
    except Exception as exc:
        return OutlookSyncResult(ok=False, platform="macOS (Apple Mail)", message=f"無法連線 Apple 郵件：{exc}")

    output = (proc.stdout or "").strip()
    if output == "ERR:NOT_RUNNING" or proc.returncode != 0:
        return OutlookSyncResult(
            ok=False,
            platform="macOS (Apple Mail)",
            message="Apple 郵件（Mail.app）尚未開啟。",
        )
    if output == "EMPTY" or not output:
        return OutlookSyncResult(
            ok=True,
            platform="macOS (Apple Mail)",
            message="Apple 郵件收件匣中目前沒有可同步的新信件。",
        )

    folder_label = f"Inbox ({account_email})" if account_email else "Inbox"
    imported = 0
    skipped = 0
    chunks = output.split("<<<MAILVAULT_MSG_START>>>")
    for chunk in chunks:
        if "<<<MAILVAULT_MSG_END>>>" not in chunk:
            continue
        raw_text = chunk.split("<<<MAILVAULT_MSG_END>>>", 1)[0].strip()
        if not raw_text:
            continue
        res = db.archive_raw_mime(raw_text.encode("utf-8", errors="replace"), folder_name=folder_label)
        if res.skipped:
            skipped += 1
        else:
            imported += 1
            if on_archived and res.message_id:
                on_archived(res.message_id)

    return OutlookSyncResult(
        ok=True,
        platform="macOS (Apple Mail)",
        imported=imported,
        skipped=skipped,
        message=f"已完成同步（Apple 郵件）：新增 {imported} 封信件，略過已歸檔 {skipped} 封。",
    )


def _sync_macos_outlook(
    db: MailVaultDB,
    *,
    limit: int,
    account_email: str,
    on_archived: Callable[[str], None] | None,
) -> OutlookSyncResult:
    timeout_sec = 600 if limit == 0 or limit > 500 else 120
    try:
        proc = subprocess.run(
            ["osascript", "-e", _MAC_SYNC_SCRIPT, str(limit), account_email],
            capture_output=True,
            text=True,
            timeout=timeout_sec,
        )
    except subprocess.TimeoutExpired:
        return OutlookSyncResult(
            ok=False,
            platform="macOS",
            message="連線 Mac Outlook 逾時（信件量較大時建議先分批同步或改用方式二拖曳匯入）。",
        )
    except Exception as exc:
        return OutlookSyncResult(ok=False, platform="macOS", message=f"無法執行連線：{exc}")

    output = (proc.stdout or "").strip()
    stderr = (proc.stderr or "").strip()

    if output == "ERR:NOT_RUNNING":
        return OutlookSyncResult(
            ok=False,
            platform="macOS",
            message="請先打開電腦上的 Microsoft Outlook，再點一次同步。",
        )
    if output == "ERR:NEW_OUTLOOK_EMPTY" or output.startswith("ERR:NEW_OUTLOOK") or "not allowed" in stderr.lower() or proc.returncode != 0:
        return OutlookSyncResult(
            ok=False,
            platform="macOS",
            message="偵測到您的 Mac Outlook 目前使用「新版 Outlook」介面（微軟限制了新版介面由外部自動讀取信件）。",
            hint="兩個快速解法：(1) 免改設定：點下方「打開桌面『把信拖進這裡歸檔』資料夾」，直接從 Outlook 把信拖拉進去即可 1 秒自動歸檔；(2) 若要一鍵同步：點左上角選單「Outlook」→ 取消勾選「新版 Outlook」切回傳統版即可！",
        )
    if output == "EMPTY" or not output:
        return OutlookSyncResult(
            ok=True,
            platform="macOS",
            message="所選信箱的收件匣中目前沒有可同步的新信件。",
        )

    folder_label = f"Inbox ({account_email})" if account_email else "Inbox"
    imported = 0
    skipped = 0
    chunks = output.split("<<<MAILVAULT_MSG_START>>>")
    for chunk in chunks:
        if "<<<MAILVAULT_MSG_END>>>" not in chunk:
            continue
        raw_text = chunk.split("<<<MAILVAULT_MSG_END>>>", 1)[0].strip()
        if not raw_text:
            continue
        res = db.archive_raw_mime(raw_text.encode("utf-8", errors="replace"), folder_name=folder_label)
        if res.skipped:
            skipped += 1
        else:
            imported += 1
            if on_archived and res.message_id:
                on_archived(res.message_id)

    return OutlookSyncResult(
        ok=True,
        platform="macOS",
        imported=imported,
        skipped=skipped,
        message=f"已完成同步：新增 {imported} 封信件，略過已歸檔 {skipped} 封。",
    )


def _sync_windows_outlook(
    db: MailVaultDB,
    *,
    limit: int,
    account_email: str,
    folder_name: str = "",
    on_archived: Callable[[str], None] | None,
) -> OutlookSyncResult:
    import base64

    timeout_sec = 600 if limit == 0 or limit > 500 else 180
    try:
        proc = _run_ps1(
            _WIN_SYNC_SCRIPT,
            [
                "-Limit",
                str(limit),
                "-TargetEmail",
                account_email,
                "-FolderName",
                folder_name,
            ],
            timeout=timeout_sec,
        )
    except Exception as exc:
        return OutlookSyncResult(ok=False, platform="Windows", message=f"無法連線 Windows Outlook：{exc}")

    output = (proc.stdout or "").strip()
    stderr = (proc.stderr or "").strip()
    if not output or output.startswith("ERR:"):
        detail = output if output.startswith("ERR:") else stderr
        return OutlookSyncResult(
            ok=False,
            platform="Windows",
            message="無法直接讀取本機 Outlook（請確認已開啟傳統版 Office Outlook，非新版 New Outlook）。",
            hint=f"技術詳情：{detail[:200]}" if detail else "您也可以直接從 Outlook 把信件選取後「拖拉」進下方匯入框！",
        )

    try:
        items = json.loads(output)
        if isinstance(items, dict):
            items = [items]
    except json.JSONDecodeError:
        return OutlookSyncResult(ok=False, platform="Windows", message="讀取 Outlook 資料格式異常。")

    disp_folder = folder_name or "Inbox"
    folder_label = f"{disp_folder} ({account_email})" if account_email else disp_folder
    imported = 0
    skipped = 0
    for it in items:
        msg = EmailMessage()
        msg["Subject"] = it.get("subject") or "(無主旨)"
        sender_name = it.get("sender_name") or ""
        sender_email = it.get("sender_email") or ""
        msg["From"] = f"{sender_name} <{sender_email}>" if sender_name and sender_email else (sender_email or sender_name)
        if it.get("to"):
            msg["To"] = it["to"]
        if it.get("cc"):
            msg["Cc"] = it["cc"]

        rec_dt = None
        if it.get("received"):
            try:
                rec_dt = datetime.fromisoformat(it["received"].replace("Z", "+00:00")).astimezone(timezone.utc)
                msg["Date"] = format_datetime(rec_dt)
            except Exception:
                pass

        if it.get("html"):
            msg.set_content(it.get("body") or " ")
            msg.add_alternative(it["html"], subtype="html")
        else:
            msg.set_content(it.get("body") or "")

        for att in it.get("attachments") or []:
            try:
                data = base64.b64decode(att["b64"])
                msg.add_attachment(
                    data,
                    maintype="application",
                    subtype="octet-stream",
                    filename=att.get("filename") or "attachment.bin",
                )
            except Exception:
                pass

        res = db.archive_raw_mime(
            msg.as_bytes(),
            folder_name=folder_label,
            ews_item_id=f"win-com-{it.get('entry_id')}" if it.get("entry_id") else None,
            fallback_received_at=rec_dt,
            defer_attachment_indexing=True,
        )
        if res.skipped:
            skipped += 1
        else:
            imported += 1
            if on_archived and res.message_id:
                on_archived(res.message_id)

    return OutlookSyncResult(
        ok=True,
        platform="Windows",
        imported=imported,
        skipped=skipped,
        message=f"已完成同步：新增 {imported} 封信件，略過已歸檔 {skipped} 封。",
    )
