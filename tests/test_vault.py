"""End-to-end tests for MailVault storage, importers, attachment text indexing, policies, export, and API."""

from __future__ import annotations

import zipfile
from email.message import EmailMessage
from pathlib import Path

from fastapi.testclient import TestClient

from mailvault.api import create_app
from mailvault.db import MailVaultDB
from mailvault.importers import import_path
from mailvault.policy_engine import PolicyEngine


def _make_sample_eml(
    *,
    message_id: str,
    subject: str,
    sender: str,
    recipient: str,
    body: str,
    attachment_name: str | None = None,
    attachment_bytes: bytes | None = None,
    subtype: str = "octet-stream",
) -> bytes:
    msg = EmailMessage()
    msg["Message-ID"] = message_id
    msg["Subject"] = subject
    msg["From"] = sender
    msg["To"] = recipient
    msg["Date"] = "Wed, 09 Dec 2026 14:15:00 +0800"
    msg.set_content(body)
    if attachment_name and attachment_bytes is not None:
        msg.add_attachment(
            attachment_bytes,
            maintype="text" if subtype == "plain" else "application",
            subtype=subtype,
            filename=attachment_name,
        )
    return msg.as_bytes()


def test_archive_dedup_attachment_text_and_search(tmp_path: Path) -> None:
    shared_txt = "本附件內含隱藏料號 LOT-889977-N3E 與機台校正紀錄。".encode("utf-8")

    eml1 = _make_sample_eml(
        message_id="<msg-001@example.com>",
        subject="案例已更新 - CASE-100234 - 專案討論",
        sender="Support Team <support@vendor.example.com>",
        recipient="Alex Chen <alex@example.com>",
        body="您好，請確認客戶 N3E 定檢報告。",
        attachment_name="ClientA_Spec_v2.txt",
        attachment_bytes=shared_txt,
        subtype="plain",
    )
    eml2 = _make_sample_eml(
        message_id="<msg-002@example.com>",
        subject="FW: 案例已更新 - CASE-100234 - 轉寄給團隊",
        sender="Bob Lin <bob@example.com>",
        recipient="Alex Chen <alex@example.com>",
        body="各位好，下週三進行系統維護，附上同一份規格檔。",
        attachment_name="ClientA_Spec_v2.txt",
        attachment_bytes=shared_txt,
        subtype="plain",
    )

    with MailVaultDB(tmp_path / "vault") as db:
        r1 = db.archive_raw_mime(eml1, ews_item_id="ews-1")
        r2 = db.archive_raw_mime(eml2, ews_item_id="ews-2")
        r_dup = db.archive_raw_mime(eml1, ews_item_id="ews-1")

        assert not r1.skipped and r1.deduplicated_attachments == 0
        assert not r2.skipped and r2.deduplicated_attachments == 1
        assert r_dup.skipped

        # Search inside attachment text (not in subject or body!)
        hits_att_content = db.search("889977")
        assert len(hits_att_content) == 2

        hits_zh_att = db.search("機台校正")
        assert len(hits_zh_att) == 2

        # Search by ticket substring & 2-char Chinese
        assert len(db.search("100234")) == 2
        assert len(db.search("客戶")) == 1


def test_olm_import_and_multi_condition_policy(tmp_path: Path) -> None:
    olm_path = tmp_path / "mac_outlook_backup.olm"
    sample_xml = """<?xml version="1.0" encoding="utf-8"?>
    <emails>
      <email>
        <OPFMessageCopyMessageID>olm-msg-001@example.com</OPFMessageCopyMessageID>
        <OPFMessageCopySubject>ClientA Fab18 季度稽核報告</OPFMessageCopySubject>
        <OPFMessageCopyReceivedTime>2026-12-09T09:30:00Z</OPFMessageCopyReceivedTime>
        <OPFMessageCopyFromAddresses>
          <emailAddress OPFContactEmailAddressName="Carol Wu" OPFContactEmailAddressAddress="carol@example.com"/>
        </OPFMessageCopyFromAddresses>
        <OPFMessageCopyToAddresses>
          <emailAddress OPFContactEmailAddressName="Alex Chen" OPFContactEmailAddressAddress="alex@example.com"/>
        </OPFMessageCopyToAddresses>
        <OPFMessageCopyBody>附件為 Fab18 稽核檢核表。</OPFMessageCopyBody>
        <OPFMessageCopyAttachmentList>
          <messageAttachment OPFAttachmentName="audit_checklist.txt" OPFAttachmentURL="Accounts/acc/Attachments/audit_checklist.txt" OPFAttachmentContentType="text/plain"/>
        </OPFMessageCopyAttachmentList>
      </email>
    </emails>"""

    with zipfile.ZipFile(olm_path, "w") as zf:
        zf.writestr("Accounts/acc/com.microsoft.__Messages/Inbox/message_0001.xml", sample_xml)
        zf.writestr("Accounts/acc/Attachments/audit_checklist.txt", "Fab18 稽核項目：磁碟加密與本地留存規範")

    with MailVaultDB(tmp_path / "vault") as db:
        engine = PolicyEngine(db)
        engine.create_policy(
            name="ClientA 自動標籤",
            rule={
                "match": "ALL",
                "conditions": [{"field": "subject", "op": "regex", "value": "ClientA|Fab18"}],
                "actions": [{"type": "add_tag", "value": "客戶稽核"}],
            },
        )

        summary = import_path(db, olm_path, on_archived=engine.apply_to_message)
        assert summary.imported == 1
        assert summary.attachments == 1

        # Verify policy auto-tagged it & attachment text is searchable
        hits = db.search("磁碟加密", tag="客戶稽核")
        assert len(hits) == 1

        # Test multi-condition AND policy added AFTER import (auto backfill)
        engine.create_policy(
            name="Fab18 且有附件",
            rule={
                "match": "ALL",
                "conditions": [
                    {"field": "subject", "op": "contains", "value": "Fab18"},
                    {"field": "has_attachments", "op": "eq", "value": True},
                ],
                "actions": [{"type": "add_tag", "value": "重要附件"}],
            },
        )
        bf = engine.apply_all_backfill()
        assert bf["matched_messages"] == 1
        assert len(db.search("稽核", tag="重要附件")) == 1


def test_fastapi_endpoints(tmp_path: Path) -> None:
    app = create_app(data_dir=tmp_path / "api_vault")
    client = TestClient(app)

    assert client.get("/").status_code == 200

    seed = client.post("/api/demo-seed")
    assert seed.status_code == 200
    assert seed.json()["imported"] == 3

    # Search inside demo attachment text ("LOT-202612-N3E-8841")
    res = client.get("/api/messages", params={"q": "8841"})
    assert res.status_code == 200
    data = res.json()
    assert data["count"] == 2

    msg_id = data["items"][0]["message_id"]
    detail = client.get(f"/api/messages/{msg_id}")
    assert detail.status_code == 200
    assert detail.json()["attachments"]

    # Add tag via API
    tag_res = client.post(f"/api/messages/{msg_id}/tags", json={"name": "重點專案"})
    assert tag_res.status_code == 200

    tagged = client.get("/api/messages", params={"tag": "重點專案"})
    assert tagged.json()["count"] == 1

    # System info & AutoSync config persistence
    sys_info = client.get("/api/system/info")
    assert sys_info.status_code == 200
    assert "drop_folder" in sys_info.json()

    as_save = client.post(
        "/api/autosync",
        json={
            "enabled": True,
            "interval_minutes": 30,
            "account_email": "alex@example.com",
            "source": "apple_mail",
            "folders": ["INBOX", "Sent Items"],
            "limit": 200,
        },
    )
    assert as_save.status_code == 200
    assert as_save.json()["enabled"] is True
    assert as_save.json()["next_run_at"] is not None

    as_get = client.get("/api/autosync")
    assert as_get.status_code == 200
    assert as_get.json()["folders"] == ["INBOX", "Sent Items"]

    # Attachment explorer endpoint
    att_res = client.get("/api/attachments", params={"q": "8841"})
    assert att_res.status_code == 200
    assert att_res.json()["count"] == 2

    # Advanced filter by sender & date
    f_res = client.get("/api/messages", params={"sender": "Bob", "date_from": "2026-01-01"})
    assert f_res.status_code == 200
    assert f_res.json()["count"] == 1

    # Thread grouping + thread timeline endpoint
    th_list = client.get("/api/messages", params={"group_threads": "true"})
    assert th_list.status_code == 200
    # Demo has 3 emails, 2 share subject with FW: prefix -> should group into 2 threads or 3 depending on suffix
    assert th_list.json()["count"] >= 2

    # Explicitly test Re:/FW: thread grouping with identical base subject
    with MailVaultDB(tmp_path / "thread_vault") as tdb:
        e1 = _make_sample_eml(
            message_id="<t1@example.com>",
            subject="客戶A 2026 年度報價單",
            sender="Sales <sales@example.com>",
            recipient="Client <c@client.com>",
            body="第一封報價。",
        )
        e2 = _make_sample_eml(
            message_id="<t2@example.com>",
            subject="Re: 客戶A 2026 年度報價單",
            sender="Client <c@client.com>",
            recipient="Sales <sales@example.com>",
            body="收到，請問可以再優惠嗎？",
        )
        e3 = _make_sample_eml(
            message_id="<t3@example.com>",
            subject="FW: Re: 客戶A 2026 年度報價單",
            sender="Sales <sales@example.com>",
            recipient="Boss <boss@example.com>",
            body="請老闆核准折扣。",
        )
        tdb.archive_raw_mime(e1, folder_name="Sent")
        tdb.archive_raw_mime(e2, folder_name="Inbox")
        tdb.archive_raw_mime(e3, folder_name="Sent")

        grouped = tdb.search("", group_threads=True)
        assert len(grouped) == 1
        assert grouped[0].thread_count == 3

        timeline = tdb.get_thread_messages(grouped[0].thread_key)
        assert len(timeline) == 3

        # Test deferred attachment indexing -> fast archive, then background indexer makes it searchable
        e_att = _make_sample_eml(
            message_id="<t-att@example.com>",
            subject="延遲索引測試",
            sender="Sales <sales@example.com>",
            recipient="Client <c@client.com>",
            body="請看附件。",
            attachment_name="secret_spec.txt",
            attachment_bytes="機密代碼 ZZZ-776655 專屬測試".encode("utf-8"),
            subtype="plain",
        )
        tdb.archive_raw_mime(e_att, defer_attachment_indexing=True)
        assert tdb.get_attachment_index_stats()["pending_blobs"] == 1
        assert len(tdb.search("776655")) == 0  # Not indexed yet

        processed_name = tdb.index_next_pending_blob()
        assert processed_name == "secret_spec.txt"
        assert tdb.get_attachment_index_stats()["pending_blobs"] == 0
        assert len(tdb.search("776655")) == 1  # Now searchable!

        # Delete message -> re-archiving the same Message-ID must be skipped (tombstone)
        att_msg_id = tdb.search("776655")[0].message_id
        assert tdb.delete_messages([att_msg_id]) == 1
        res_reimport = tdb.archive_raw_mime(e_att)
        assert res_reimport.skipped is True
        assert "<t-att@example.com>" in tdb.get_known_message_ids()

    # Test POST /api/policies auto-applies to existing demo messages (OR condition)
    pol_res = client.post(
        "/api/policies",
        json={
            "name": "供應商或定檢",
            "apply_existing": True,
            "rule": {
                "match": "ANY",
                "conditions": [
                    {"field": "sender", "op": "contains", "value": "vendor.example.com"},
                    {"field": "subject", "op": "contains", "value": "定檢"},
                ],
                "actions": [{"type": "add_tag", "value": "自動分類"}],
            },
        },
    )
    assert pol_res.status_code == 200
    assert pol_res.json()["matched_messages"] == 2
    assert client.get("/api/messages", params={"tag": "自動分類"}).json()["count"] == 2

    # Edit existing policy via PUT /api/policies/{id}
    pid = pol_res.json()["id"]
    upd_res = client.put(
        f"/api/policies/{pid}",
        json={
            "name": "維護通知（更新）",
            "apply_existing": True,
            "rule": {
                "match": "ANY",
                "conditions": [{"field": "body_text", "op": "contains", "value": "系統維護"}],
                "actions": [{"type": "add_tag", "value": "維護通知"}],
            },
        },
    )
    assert upd_res.status_code == 200
    assert client.get("/api/messages", params={"tag": "維護通知"}).json()["count"] == 1

    # Hot backup endpoint
    backup_dest = tmp_path / "hot_backup"
    bk_res = client.post("/api/settings/backup", json={"dest_dir": str(backup_dest)})
    assert bk_res.status_code == 200
    assert (backup_dest / "vault.db").exists()
    with MailVaultDB(backup_dest) as bdb:
        assert bdb.stats().total_messages == 3

    # Delete 1 of the 2 messages sharing the same deduplicated attachment
    del1 = client.delete(f"/api/messages/{msg_id}")
    assert del1.status_code == 200
    assert del1.json()["deleted"] == 1
    # Shared attachment must still exist for the remaining message
    assert client.get("/api/stats").json()["unique_blobs"] == 1

    # Batch delete remaining messages -> orphan blobs & FTS must be cleaned up
    remaining = [m["message_id"] for m in client.get("/api/messages").json()["items"]]
    del_rest = client.post("/api/messages/batch-delete", json={"ids": remaining})
    assert del_rest.status_code == 200
    assert client.get("/api/stats").json()["total_messages"] == 0
    assert client.get("/api/stats").json()["unique_blobs"] == 0
    assert client.get("/api/messages", params={"q": "8841"}).json()["count"] == 0


def test_drop_folder_watcher(tmp_path: Path) -> None:
    from mailvault.watcher import DropFolderWatcher

    drop_dir = tmp_path / "drop"
    drop_dir.mkdir()
    sample = _make_sample_eml(
        message_id="<drop-001@example.com>",
        subject="業務報價單 - 客戶 A 2026 年度合約",
        sender="Sales <sales@example.com>",
        recipient="Customer <buyer@client.com>",
        body="附上最終報價單，請查收。",
    )
    (drop_dir / "quote.eml").write_bytes(sample)

    with MailVaultDB(tmp_path / "vault") as db:
        watcher = DropFolderWatcher(db, folder=drop_dir)
        imported = watcher.scan_once()
        assert imported == 1
        # Original file moved safely into 已完成歸檔/
        assert (drop_dir / "已完成歸檔" / "quote.eml").exists()
        assert len(db.search("年度合約")) == 1


def test_thunderbird_bridge_detection_and_sync(tmp_path: Path) -> None:
    import mailbox
    from mailvault.outlook_bridge import SyncJobState
    from mailvault.thunderbird_bridge import (
        list_thunderbird_accounts,
        list_thunderbird_folders,
        run_thunderbird_sync,
    )

    prof = tmp_path / "abcd1234.default-release"
    acc_dir = prof / "ImapMail" / "mail.example.com"
    acc_dir.mkdir(parents=True)
    (prof / "prefs.js").write_text(
        'user_pref("mail.account.account1.identities", "id1");\n'
        'user_pref("mail.account.account1.server", "server1");\n'
        'user_pref("mail.identity.id1.useremail", "sales@example.com");\n'
        'user_pref("mail.server.server1.directory-rel", "[ProfD]ImapMail/mail.example.com");\n',
        encoding="utf-8",
    )

    # Create sample INBOX and Sent mbox files
    for fname, subj, mid in (
        ("INBOX", "客戶報價需求單 #TB-901", "<tb-1@example.com>"),
        ("Sent", "Re: 客戶報價需求單 #TB-901", "<tb-2@example.com>"),
    ):
        mb = mailbox.mbox(str(acc_dir / fname))
        raw = _make_sample_eml(
            message_id=mid,
            subject=subj,
            sender="Sales <sales@example.com>",
            recipient="Client <c@client.com>",
            body=f"Thunderbird 測試內文 {subj}",
        )
        mb.add(raw)
        mb.close()
        (acc_dir / f"{fname}.msf").write_text("", encoding="utf-8")

    accounts = list_thunderbird_accounts(extra_profiles=[prof])
    assert len(accounts) == 1
    assert accounts[0]["email"] == "sales@example.com"

    f_res = list_thunderbird_folders("sales@example.com", extra_profiles=[prof])
    assert f_res["ok"] is True
    assert {f["name"] for f in f_res["folders"]} == {"INBOX", "Sent"}

    with MailVaultDB(tmp_path / "tb_vault") as db:
        st = SyncJobState()
        ok = run_thunderbird_sync(
            db,
            st,
            limit=0,
            account_email="sales@example.com",
            folders=["INBOX", "Sent"],
            extra_profiles=[prof],
        )
        assert ok is True
        assert st.imported == 2
        assert len(db.search("TB-901")) == 2


