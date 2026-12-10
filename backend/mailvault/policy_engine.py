"""Automated classification policy engine (tagging & SharePoint folder export)."""

from __future__ import annotations

import json
import re
from datetime import datetime, timezone
from typing import Any

from mailvault.db import MailVaultDB


class PolicyEngine:
    """Evaluates user-defined JSON policies against archived emails."""

    def __init__(self, db: MailVaultDB) -> None:
        self.db = db

    def list_policies(self) -> list[dict[str, Any]]:
        rows = self.db.conn.execute(
            "SELECT id, name, priority, enabled, rule_json, created_at FROM policies ORDER BY priority ASC, id ASC"
        ).fetchall()
        result: list[dict[str, Any]] = []
        for r in rows:
            rule = json.loads(r["rule_json"])
            result.append(
                {
                    "id": r["id"],
                    "name": r["name"],
                    "priority": r["priority"],
                    "enabled": bool(r["enabled"]),
                    "rule": rule,
                    "created_at": r["created_at"],
                }
            )
        return result

    def create_policy(
        self,
        *,
        name: str,
        rule: dict[str, Any],
        priority: int = 100,
        enabled: bool = True,
    ) -> int:
        now_iso = datetime.now(timezone.utc).isoformat()
        with self.db.conn:
            cur = self.db.conn.execute(
                """
                INSERT INTO policies (name, priority, enabled, rule_json, created_at)
                VALUES (?, ?, ?, ?, ?)
                """,
                (name.strip(), priority, 1 if enabled else 0, json.dumps(rule, ensure_ascii=False), now_iso),
            )
            return int(cur.lastrowid)

    def update_policy(
        self,
        policy_id: int,
        *,
        name: str,
        rule: dict[str, Any],
        priority: int = 100,
        enabled: bool = True,
    ) -> bool:
        with self.db.conn:
            cur = self.db.conn.execute(
                """
                UPDATE policies
                SET name = ?, priority = ?, enabled = ?, rule_json = ?
                WHERE id = ?
                """,
                (
                    name.strip(),
                    priority,
                    1 if enabled else 0,
                    json.dumps(rule, ensure_ascii=False),
                    policy_id,
                ),
            )
            return cur.rowcount > 0

    def toggle_policy(self, policy_id: int, enabled: bool) -> None:
        with self.db.conn:
            self.db.conn.execute(
                "UPDATE policies SET enabled = ? WHERE id = ?",
                (1 if enabled else 0, policy_id),
            )

    def delete_policy(self, policy_id: int) -> None:
        with self.db.conn:
            self.db.conn.execute("DELETE FROM policies WHERE id = ?", (policy_id,))

    @staticmethod
    def _match_condition(ctx: dict[str, Any], cond: dict[str, Any]) -> bool:
        field = cond.get("field", "")
        op = (cond.get("op") or "contains").lower()
        target = cond.get("value")
        actual = ctx.get(field)

        if op in {"eq", "equals"}:
            if isinstance(actual, bool):
                return actual is bool(target)
            return str(actual or "").lower() == str(target or "").lower()

        actual_str = str(actual or "")
        target_str = str(target or "")

        if op == "contains":
            return target_str.lower() in actual_str.lower()
        if op == "not_contains":
            return target_str.lower() not in actual_str.lower()
        if op == "regex":
            try:
                return re.search(target_str, actual_str, flags=re.IGNORECASE) is not None
            except re.error:
                return False
        return False

    def _build_message_context(self, message_id: str) -> dict[str, Any] | None:
        row = self.db.conn.execute(
            """
            SELECT id, folder_name, subject, sender_name, sender_email,
                   recipients_to, recipients_cc, has_attachments, body_text
            FROM messages
            WHERE id = ?
            """,
            (message_id,),
        ).fetchone()
        if row is None:
            return None

        att_rows = self.db.conn.execute(
            "SELECT filename FROM message_attachments WHERE message_id = ?",
            (message_id,),
        ).fetchall()
        att_names = " ".join(r["filename"] for r in att_rows)

        return {
            "folder_name": row["folder_name"] or "",
            "subject": row["subject"] or "",
            "sender": f"{row['sender_name'] or ''} {row['sender_email'] or ''}".strip(),
            "recipients": f"{row['recipients_to'] or ''} {row['recipients_cc'] or ''}",
            "has_attachments": bool(row["has_attachments"]),
            "attachment_names": att_names,
            "body_text": row["body_text"] or "",
        }

    def apply_to_message(self, message_id: str) -> int:
        """Evaluate all enabled policies on a single message. Returns count of matched policies."""
        ctx = self._build_message_context(message_id)
        if ctx is None:
            return 0

        policies = [p for p in self.list_policies() if p["enabled"]]
        matched_count = 0

        for p in policies:
            rule = p["rule"]
            conditions = rule.get("conditions") or []
            if not conditions:
                continue
            mode = (rule.get("match") or "ALL").upper()
            results = [self._match_condition(ctx, c) for c in conditions]
            matched = all(results) if mode == "ALL" else any(results)
            if not matched:
                continue

            matched_count += 1
            for action in rule.get("actions") or []:
                atype = action.get("type")
                aval = action.get("value")
                if atype == "add_tag" and aval:
                    self.db.add_tag_to_message(
                        message_id,
                        str(aval),
                        color=str(action.get("color") or "#3b82f6"),
                    )

        return matched_count

    def apply_all_backfill(self) -> dict[str, int]:
        """Re-run all enabled policies across every archived message."""
        rows = self.db.conn.execute("SELECT id FROM messages").fetchall()
        processed = 0
        matched_messages = 0
        for r in rows:
            processed += 1
            if self.apply_to_message(r["id"]) > 0:
                matched_messages += 1
        return {"processed": processed, "matched_messages": matched_messages}
