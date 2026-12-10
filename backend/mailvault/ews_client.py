"""STRICTLY READ-ONLY Exchange Web Services (EWS) client for POC verification.

Safety guarantee:
This module intentionally does NOT implement delete, move, update, or send operations.
It only reads message metadata and raw MIME content from the Exchange server.
"""

from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
from typing import Iterator

from exchangelib import Account, BASIC, Configuration, Credentials, DELEGATE, NTLM


@dataclass(frozen=True)
class EwsRawMessage:
    ews_item_id: str
    ews_change_key: str | None
    folder_name: str
    received_at: datetime | None
    raw_mime: bytes


class ReadOnlyEwsClient:
    """Connects to an on-premises Exchange Server via EWS in strictly read-only mode."""

    def __init__(
        self,
        *,
        server: str,
        email: str,
        username: str,
        password: str,
        auth_type: str = "auto",
    ) -> None:
        self.server = server.removeprefix("https://").removeprefix("http://").split("/")[0]
        self.email = email
        self.username = username

        credentials = Credentials(username=username, password=password)

        auth_map = {
            "ntlm": NTLM,
            "basic": BASIC,
            "auto": None,
        }
        chosen_auth = auth_map.get(auth_type.lower())

        config = Configuration(
            server=self.server,
            credentials=credentials,
            auth_type=chosen_auth,
        )
        self.account = Account(
            primary_smtp_address=email,
            config=config,
            autodiscover=False,
            access_type=DELEGATE,
        )

    def fetch_recent_inbox(self, limit: int = 5) -> Iterator[EwsRawMessage]:
        """Yield up to `limit` newest messages from Inbox with full RFC 5322 MIME content."""
        qs = (
            self.account.inbox.all()
            .only("id", "changekey", "datetime_received", "mime_content")
            .order_by("-datetime_received")[:limit]
        )
        for item in qs:
            raw_mime = item.mime_content
            if not raw_mime:
                continue
            received_dt = item.datetime_received
            py_dt = (
                datetime.fromtimestamp(received_dt.timestamp(), tz=received_dt.tzinfo)
                if received_dt is not None
                else None
            )
            yield EwsRawMessage(
                ews_item_id=str(item.id),
                ews_change_key=str(item.changekey) if item.changekey else None,
                folder_name="Inbox",
                received_at=py_dt,
                raw_mime=bytes(raw_mime),
            )
