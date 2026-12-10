"""Local file importers for .eml, directories, Mac Outlook .olm, and .mbox archives."""

from __future__ import annotations

import mailbox
import mimetypes
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass
from datetime import datetime, timezone
from email.message import EmailMessage
from email.utils import format_datetime
from pathlib import Path
from typing import Callable

from mailvault.db import MailVaultDB


@dataclass
class ImportSummary:
    source: str
    imported: int = 0
    skipped: int = 0
    failed: int = 0
    attachments: int = 0
    deduplicated_attachments: int = 0
    errors: list[str] | None = None

    def add_error(self, err: str) -> None:
        if self.errors is None:
            self.errors = []
        if len(self.errors) < 20:
            self.errors.append(err)


def _infer_folder_from_path(file_path: Path, base_dir: Path | None) -> str:
    if base_dir is not None:
        try:
            rel = file_path.relative_to(base_dir)
            if len(rel.parts) > 1:
                return "/".join(rel.parts[:-1])
        except ValueError:
            pass
    return "Imported"


def import_eml_bytes(
    db: MailVaultDB,
    raw_mime: bytes,
    *,
    folder_name: str = "Imported",
    on_archived: Callable[[str], None] | None = None,
) -> ImportSummary:
    summary = ImportSummary(source=folder_name)
    try:
        res = db.archive_raw_mime(raw_mime, folder_name=folder_name)
        if res.skipped:
            summary.skipped += 1
        else:
            summary.imported += 1
            summary.attachments += res.attachment_count
            summary.deduplicated_attachments += res.deduplicated_attachments
            if on_archived and res.message_id:
                on_archived(res.message_id)
    except Exception as exc:
        summary.failed += 1
        summary.add_error(str(exc))
    return summary


def import_mbox_file(
    db: MailVaultDB,
    mbox_path: Path,
    *,
    folder_name: str | None = None,
    on_archived: Callable[[str], None] | None = None,
) -> ImportSummary:
    folder = folder_name or mbox_path.stem or "MBOX"
    summary = ImportSummary(source=str(mbox_path))
    box = mailbox.mbox(str(mbox_path))
    try:
        for idx, msg in enumerate(box):
            try:
                raw_bytes = bytes(msg)
                res = db.archive_raw_mime(raw_bytes, folder_name=folder)
                if res.skipped:
                    summary.skipped += 1
                else:
                    summary.imported += 1
                    summary.attachments += res.attachment_count
                    summary.deduplicated_attachments += res.deduplicated_attachments
                    if on_archived and res.message_id:
                        on_archived(res.message_id)
            except Exception as exc:
                summary.failed += 1
                summary.add_error(f"mbox[{idx}]: {exc}")
    finally:
        box.close()
    return summary


def _olm_xml_to_eml(xml_bytes: bytes, zf: zipfile.ZipFile) -> tuple[bytes, datetime | None]:
    """Convert a Mac Outlook .olm XML email entry + attachments into standard RFC 5322 .eml bytes."""
    root = ET.fromstring(xml_bytes)
    email_el = root.find(".//email")
    if email_el is None:
        email_el = root

    def _txt(tag: str) -> str:
        el = email_el.find(tag)
        return (el.text or "").strip() if el is not None and el.text else ""

    def _collect_addrs(parent_tag: str) -> list[str]:
        addrs: list[str] = []
        parent = email_el.find(parent_tag)
        if parent is None:
            return addrs
        for addr_el in parent.findall(".//emailAddress"):
            name = (addr_el.attrib.get("OPFContactEmailAddressName") or "").strip()
            addr = (addr_el.attrib.get("OPFContactEmailAddressAddress") or "").strip()
            if addr:
                addrs.append(f"{name} <{addr}>" if name else addr)
        return addrs

    subject = _txt("OPFMessageCopySubject") or "(無主旨)"
    msg_id = _txt("OPFMessageCopyMessageID")
    sent_str = _txt("OPFMessageCopyReceivedTime") or _txt("OPFMessageCopySentTime")

    parsed_dt: datetime | None = None
    if sent_str:
        try:
            parsed_dt = datetime.fromisoformat(sent_str.replace("Z", "+00:00"))
            if parsed_dt.tzinfo is None:
                parsed_dt = parsed_dt.replace(tzinfo=timezone.utc)
        except ValueError:
            parsed_dt = None

    from_list = _collect_addrs("OPFMessageCopyFromAddresses")
    to_list = _collect_addrs("OPFMessageCopyToAddresses")
    cc_list = _collect_addrs("OPFMessageCopyCCAddresses")

    body_text = _txt("OPFMessageCopyBody")
    body_html = _txt("OPFMessageCopyHTMLBody")

    msg = EmailMessage()
    msg["Subject"] = subject
    if msg_id:
        msg["Message-ID"] = msg_id if msg_id.startswith("<") else f"<{msg_id}>"
    if from_list:
        msg["From"] = from_list[0]
    if to_list:
        msg["To"] = ", ".join(to_list)
    if cc_list:
        msg["Cc"] = ", ".join(cc_list)
    if parsed_dt:
        msg["Date"] = format_datetime(parsed_dt)

    if body_html:
        msg.set_content(body_text or " ")
        msg.add_alternative(body_html, subtype="html")
    else:
        msg.set_content(body_text or "")

    # Attach referenced files from inside the .olm zip archive
    att_parent = email_el.find("OPFMessageCopyAttachmentList")
    if att_parent is not None:
        for att_el in att_parent.findall(".//messageAttachment"):
            att_name = att_el.attrib.get("OPFAttachmentName") or "attachment.bin"
            att_url = att_el.attrib.get("OPFAttachmentURL")
            if not att_url:
                continue
            try:
                att_bytes = zf.read(att_url)
            except KeyError:
                continue
            ctype = att_el.attrib.get("OPFAttachmentContentType") or mimetypes.guess_type(att_name)[0] or "application/octet-stream"
            maintype, _, subtype = ctype.partition("/")
            msg.add_attachment(
                att_bytes,
                maintype=maintype or "application",
                subtype=subtype or "octet-stream",
                filename=att_name,
            )

    return msg.as_bytes(), parsed_dt


def import_olm_file(
    db: MailVaultDB,
    olm_path: Path,
    *,
    on_archived: Callable[[str], None] | None = None,
) -> ImportSummary:
    """Import emails from a Mac Outlook .olm archive (ZIP + XML)."""
    summary = ImportSummary(source=str(olm_path))
    with zipfile.ZipFile(olm_path, "r") as zf:
        for name in zf.namelist():
            lower = name.lower()
            if not (lower.endswith(".xml") and "message_" in Path(lower).name):
                continue
            try:
                raw_mime, dt = _olm_xml_to_eml(zf.read(name), zf)
                # Infer folder from archive path e.g. Accounts/.../com.microsoft.__Messages/Inbox/message_0001.xml
                parts = Path(name).parts
                folder = parts[-2] if len(parts) >= 2 else "OLM"
                res = db.archive_raw_mime(
                    raw_mime,
                    folder_name=folder,
                    fallback_received_at=dt,
                )
                if res.skipped:
                    summary.skipped += 1
                else:
                    summary.imported += 1
                    summary.attachments += res.attachment_count
                    summary.deduplicated_attachments += res.deduplicated_attachments
                    if on_archived and res.message_id:
                        on_archived(res.message_id)
            except Exception as exc:
                summary.failed += 1
                summary.add_error(f"{name}: {exc}")
    return summary


def import_path(
    db: MailVaultDB,
    target: str | Path,
    *,
    on_archived: Callable[[str], None] | None = None,
) -> ImportSummary:
    """Import a single file (.eml / .olm / .mbox) or recursively scan a directory."""
    path = Path(target).expanduser().resolve()
    summary = ImportSummary(source=str(path))

    if not path.exists():
        summary.failed += 1
        summary.add_error(f"路徑不存在: {path}")
        return summary

    if path.is_file():
        files = [path]
        base_dir = None
    else:
        files = sorted(
            p for p in path.rglob("*")
            if p.is_file() and p.suffix.lower() in {".eml", ".olm", ".mbox"}
        )
        base_dir = path

    for f in files:
        ext = f.suffix.lower()
        if ext == ".eml":
            sub = import_eml_bytes(
                db,
                f.read_bytes(),
                folder_name=_infer_folder_from_path(f, base_dir),
                on_archived=on_archived,
            )
        elif ext == ".olm":
            sub = import_olm_file(db, f, on_archived=on_archived)
        elif ext == ".mbox":
            sub = import_mbox_file(db, f, on_archived=on_archived)
        else:
            continue

        summary.imported += sub.imported
        summary.skipped += sub.skipped
        summary.failed += sub.failed
        summary.attachments += sub.attachments
        summary.deduplicated_attachments += sub.deduplicated_attachments
        if sub.errors:
            for e in sub.errors:
                summary.add_error(f"{f.name}: {e}")

    return summary
