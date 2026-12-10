"""RFC 5322 MIME (.eml) email parser with HTML fallback and attachment extraction."""

from __future__ import annotations

import email
import html
import re
from dataclasses import dataclass, field
from datetime import datetime, timezone
from email import policy
from email.header import decode_header
from email.utils import getaddresses, parsedate_to_datetime


_STYLE_SCRIPT_RE = re.compile(r"<(script|style)[^>]*>.*?</\1>", re.IGNORECASE | re.DOTALL)
_TAG_RE = re.compile(r"<[^>]+>")
_WS_RE = re.compile(r"[ \t\r\f\v]+")
_NL_RE = re.compile(r"\n{3,}")
_HTML_CHARSET_META_RE = re.compile(r"(charset\s*=\s*['\"]?)[a-zA-Z0-9._-]+", re.IGNORECASE)

# WHATWG / Outlook encoding superset upgrades
_CHARSET_UPGRADES: dict[str, str] = {
    "gb2312": "gb18030",
    "gb_2312": "gb18030",
    "gb_2312-80": "gb18030",
    "gbk": "gb18030",
    "csgb2312": "gb18030",
    "x-gbk": "gb18030",
    "big5": "cp950",
    "big5-hkscs": "big5hkscs",
    "ks_c_5601-1987": "cp949",
    "iso-8859-1": "cp1252",
}


def _upgrade_charset(charset: str | None) -> str:
    cs = (charset or "utf-8").strip().lower().strip("\"'")
    return _CHARSET_UPGRADES.get(cs, cs or "utf-8")


def _decode_bytes(data: bytes, charset: str | None) -> str:
    upgraded = _upgrade_charset(charset)
    for enc in (upgraded, "utf-8", "gb18030", "cp950", "latin-1"):
        try:
            return data.decode(enc)
        except (UnicodeDecodeError, LookupError):
            continue
    return data.decode("utf-8", errors="replace")


def _decode_mime_header_raw(raw_header: str | None) -> str:
    if not raw_header:
        return ""
    parts: list[str] = []
    for chunk, cs in decode_header(raw_header):
        if isinstance(chunk, bytes):
            parts.append(_decode_bytes(chunk, cs))
        else:
            parts.append(str(chunk))
    return "".join(parts).strip()


@dataclass
class ParsedAttachment:
    filename: str
    content_type: str
    payload: bytes
    is_inline: bool = False


@dataclass
class ParsedMessage:
    internet_message_id: str | None
    subject: str
    sender_name: str
    sender_email: str
    recipients_to: list[str]
    recipients_cc: list[str]
    received_at: datetime
    body_text: str
    body_html: str | None
    attachments: list[ParsedAttachment] = field(default_factory=list)


def _html_to_text(raw_html: str) -> str:
    cleaned = _STYLE_SCRIPT_RE.sub(" ", raw_html)
    cleaned = re.sub(r"<(br|p|div|tr|li)[^>]*>", "\n", cleaned, flags=re.IGNORECASE)
    cleaned = _TAG_RE.sub(" ", cleaned)
    cleaned = html.unescape(cleaned)
    cleaned = _WS_RE.sub(" ", cleaned)
    cleaned = _NL_RE.sub("\n\n", cleaned)
    return cleaned.strip()


def _safe_decode_part(part: email.message.EmailMessage) -> str:
    payload = part.get_payload(decode=True)
    if isinstance(payload, bytes):
        return _decode_bytes(payload, part.get_content_charset())
    try:
        content = part.get_content()
        if isinstance(content, str):
            return content
        if isinstance(content, bytes):
            return _decode_bytes(content, part.get_content_charset())
    except Exception:
        pass
    return ""


def _parse_date(date_header: str | None) -> datetime:
    if date_header:
        try:
            dt = parsedate_to_datetime(date_header)
            if dt.tzinfo is None:
                dt = dt.replace(tzinfo=timezone.utc)
            return dt.astimezone(timezone.utc)
        except Exception:
            pass
    return datetime.now(timezone.utc)


def parse_mime_bytes(raw_mime: bytes, fallback_received_at: datetime | None = None) -> ParsedMessage:
    """Parse raw RFC 5322 MIME bytes into structured fields and attachments."""
    # Use compat32 for raw RFC 2047 headers so we can upgrade gb2312->gb18030 & big5->cp950 cleanly
    raw_msg = email.message_from_bytes(raw_mime)
    msg = email.message_from_bytes(raw_mime, policy=policy.default)

    internet_message_id = (raw_msg.get("Message-ID") or "").strip() or None
    subject = _decode_mime_header_raw(raw_msg.get("Subject")) or "(無主旨)"

    from_addrs = getaddresses([raw_msg.get("From") or ""])
    sender_name = _decode_mime_header_raw(from_addrs[0][0]) if from_addrs else ""
    sender_email = from_addrs[0][1].strip() if from_addrs else ""

    to_addrs = [
        f"{_decode_mime_header_raw(name)} <{addr}>".strip() if name else addr
        for name, addr in getaddresses(raw_msg.get_all("To", []))
        if addr
    ]
    cc_addrs = [
        f"{_decode_mime_header_raw(name)} <{addr}>".strip() if name else addr
        for name, addr in getaddresses(raw_msg.get_all("Cc", []))
        if addr
    ]

    received_at = (
        fallback_received_at.astimezone(timezone.utc)
        if fallback_received_at is not None
        else _parse_date(msg.get("Date"))
    )

    text_parts: list[str] = []
    html_parts: list[str] = []
    attachments: list[ParsedAttachment] = []

    if msg.is_multipart():
        for part in msg.walk():
            if part.is_multipart():
                continue
            content_type = (part.get_content_type() or "application/octet-stream").lower()
            disposition = (part.get_content_disposition() or "").lower()
            filename = part.get_filename()

            is_attachment = disposition == "attachment" or bool(filename)
            is_inline = disposition == "inline" and bool(filename)

            if is_attachment or is_inline:
                payload = part.get_payload(decode=True)
                if payload is not None:
                    attachments.append(
                        ParsedAttachment(
                            filename=str(filename or "unnamed.bin"),
                            content_type=content_type,
                            payload=payload,
                            is_inline=is_inline,
                        )
                    )
                continue

            if content_type == "text/plain":
                text_parts.append(_safe_decode_part(part))
            elif content_type == "text/html":
                html_parts.append(_safe_decode_part(part))
    else:
        content_type = (msg.get_content_type() or "text/plain").lower()
        if content_type == "text/html":
            html_parts.append(_safe_decode_part(msg))
        else:
            text_parts.append(_safe_decode_part(msg))

    body_html = "\n".join(html_parts).strip() or None
    if body_html:
        body_html = _HTML_CHARSET_META_RE.sub(r"\1utf-8", body_html)
    body_text = "\n".join(text_parts).strip()
    if not body_text and body_html:
        body_text = _html_to_text(body_html)

    return ParsedMessage(
        internet_message_id=internet_message_id,
        subject=subject,
        sender_name=sender_name,
        sender_email=sender_email,
        recipients_to=to_addrs,
        recipients_cc=cc_addrs,
        received_at=received_at,
        body_text=body_text,
        body_html=body_html,
        attachments=attachments,
    )
