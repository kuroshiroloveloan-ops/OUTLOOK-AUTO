from __future__ import annotations

from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any

import openpyxl

from outlook_assistant.config import AppSettings, save_settings
from outlook_assistant.connectors.base import MailConnector
from outlook_assistant.db import Database
from outlook_assistant.models import (
    ConnectionStatus,
    MailFolderInfo,
    RawAttachmentMeta,
    RawMailDetail,
    RawMailHeader,
)
from outlook_assistant.scheduler import ReminderScheduler, compute_snooze_until
from outlook_assistant.sync_service import SyncService

TZ_VN = timezone(timedelta(hours=7))


class FakeConnector(MailConnector):
    connector_type = "fake_com"

    def __init__(self, xlsx_bytes: bytes, now_dt: datetime) -> None:
        self.xlsx_bytes = xlsx_bytes
        self.now_dt = now_dt
        self.detail_fetches: list[str] = []

    def test_connection(self) -> ConnectionStatus:
        return ConnectionStatus(ok=True, connector_type=self.connector_type, detected_emails=["me@company.vn"])

    def list_mail_folders(self) -> list[MailFolderInfo]:
        return [
            MailFolderInfo("s1", "Work", "inbox", "Work / Inbox", "inbox", 3),
        ]

    def fetch_headers(self, store_id: str, folder_id: str, since_iso: str = "", limit: int = 300) -> list[RawMailHeader]:
        t_recent = (self.now_dt - timedelta(days=1)).isoformat(timespec="seconds")
        t_mid = (self.now_dt - timedelta(days=30)).isoformat(timespec="seconds")
        t_old = (self.now_dt - timedelta(days=180)).isoformat(timespec="seconds")
        return [
            RawMailHeader(
                message_uid="fake:1",
                connector_type=self.connector_type,
                store_id="s1",
                folder_id="inbox",
                entry_id="e1",
                internet_msg_id="<1@client>",
                in_reply_to="",
                conversation_topic="Gấp: Báo giá PO-2026-111",
                subject="Gấp: Báo giá PO-2026-111",
                sender_name="Buyer",
                sender_email="buyer@alpha-corp.com",
                to_recipients=[{"name": "Me", "email": "me@company.vn"}],
                received_at_iso=t_recent,
                has_attachments=True,
                preview_text="Vui lòng gửi báo giá...",
            ),
            RawMailHeader(
                message_uid="fake:2",
                connector_type=self.connector_type,
                store_id="s1",
                folder_id="inbox",
                entry_id="e2",
                internet_msg_id="<2@client>",
                in_reply_to="",
                conversation_topic="Hợp đồng tháng trước",
                subject="Hợp đồng tháng trước",
                sender_name="Buyer",
                sender_email="buyer@alpha-corp.com",
                to_recipients=[{"name": "Me", "email": "me@company.vn"}],
                received_at_iso=t_mid,
                has_attachments=True,
                preview_text="Hợp đồng lưu...",
            ),
            RawMailHeader(
                message_uid="fake:3",
                connector_type=self.connector_type,
                store_id="s1",
                folder_id="inbox",
                entry_id="e3",
                internet_msg_id="<3@client>",
                in_reply_to="",
                conversation_topic="Mail nửa năm trước",
                subject="Mail nửa năm trước",
                sender_name="Buyer",
                sender_email="buyer@alpha-corp.com",
                to_recipients=[{"name": "Me", "email": "me@company.vn"}],
                received_at_iso=t_old,
                has_attachments=False,
                preview_text="Lưu trữ cũ...",
            ),
        ]

    def fetch_full_detail(self, message_ref: dict[str, Any], is_background: bool = False) -> RawMailDetail:
        eid = str(message_ref["entry_id"])
        self.detail_fetches.append(eid)
        hdr = RawMailHeader(
            message_uid=str(message_ref["message_uid"]),
            connector_type=self.connector_type,
            store_id="s1",
            folder_id="inbox",
            entry_id=eid,
            internet_msg_id="",
            in_reply_to="",
            conversation_topic=str(message_ref["subject"]),
            subject=str(message_ref["subject"]),
            sender_name="Buyer",
            sender_email="buyer@alpha-corp.com",
            to_recipients=[{"name": "Me", "email": "me@company.vn"}],
            received_at_iso=str(message_ref["received_at"]),
        )
        return RawMailDetail(
            header=hdr,
            body_text="Vui lòng gửi báo giá đơn PO-2026-111 trước 16:00 ngày mai.",
            body_html="<p>Vui lòng gửi báo giá đơn PO-2026-111 trước 16:00 ngày mai.</p>",
            body_status="hydrated",
            attachments=[
                RawAttachmentMeta(att_index=1, filename="Spec_111.xlsx", ext=".xlsx", size_bytes=len(self.xlsx_bytes))
            ],
        )

    def save_attachment_to(self, message_ref: dict[str, Any], att_index: int, dest_path: Path) -> Path:
        dest_path.parent.mkdir(parents=True, exist_ok=True)
        dest_path.write_bytes(self.xlsx_bytes)
        return dest_path

    def export_message_to(self, message_ref: dict[str, Any], fmt: str, dest_path: Path) -> Path:
        dest_path.write_text("exported", encoding="utf-8")
        return dest_path

    def open_in_client(self, message_ref: dict[str, Any], action: str = "view", draft_body: str = "") -> dict[str, Any]:
        return {"ok": True}

    def push_reminder_to_client(self, task_row: dict[str, Any], temp_dir: Path) -> dict[str, Any]:
        return {"ok": True}


def test_three_tier_sync_hydrates_90d_and_analyzes_only_7d(tmp_path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["PartCode", "TargetPrice"])
    ws.append(["SPK-ULTRA-77", "12.50 USD"])
    xlsx_tmp = tmp_path / "spec.xlsx"
    wb.save(xlsx_tmp)
    xlsx_bytes = xlsx_tmp.read_bytes()

    now_dt = datetime(2026, 12, 25, 14, 0, tzinfo=TZ_VN)
    db = Database(tmp_path / "assistant.db")
    settings = AppSettings(
        onboarding_completed=True,
        my_emails=["me@company.vn"],
        internal_domains=["company.vn"],
        ai_provider="offline",
        detail_hydration_days=90,
        ai_scan_days=7,
    )
    save_settings(tmp_path, settings)

    acc_id = db.upsert_account("Work", "fake_com", "me@company.vn", {}, "")
    db.upsert_monitored_folder(acc_id, "fake_com", "s1", "Work", "inbox", "Work / Inbox", "inbox", True)

    fake_conn = FakeConnector(xlsx_bytes=xlsx_bytes, now_dt=now_dt)
    svc = SyncService(data_dir=tmp_path, db=db, connector_factory=lambda _acc: fake_conn)

    report = svc.run_sync_cycle(now_dt=now_dt)
    assert report["headers_synced"] == 3
    # Only e1 (1d old) and e2 (30d old) fall inside 90-day hydration window; e3 (180d old) stays header-only!
    assert set(fake_conn.detail_fetches) == {"e1", "e2"}

    emails = {e["entry_id"]: e for e in db.list_emails(limit=10)}
    assert emails["e1"]["body_status"] == "hydrated"
    assert emails["e1"]["ai_status"] == "analyzed"
    assert emails["e2"]["body_status"] == "hydrated"
    assert emails["e2"]["ai_status"] == "pending"  # 30d old -> 0 AI calls burned!
    assert emails["e3"]["body_status"] == "preview_only"

    # Attachment text from e1's .xlsx is searchable via FTS5, and temp_extract is completely clean!
    fts_hits = db.search_emails_fts("SPK-ULTRA-77")
    assert len(fts_hits) == 1 and fts_hits[0]["entry_id"] == "e1"
    assert list((tmp_path / "temp_extract").iterdir()) == []


def test_reminder_scheduler_escalation_and_snooze_presets(tmp_path: Path) -> None:
    db = Database(tmp_path / "assistant.db")
    settings = AppSettings(reminder_sound_enabled=False, reminder_repeat_minutes=30)
    save_settings(tmp_path, settings)

    t_id = db.create_task(
        title="Gửi Invoice trước 15h",
        task_type="todo",
        priority="urgent",
        due_at="2026-12-25T15:00:00+07:00",
        remind_at="2026-12-25T14:30:00+07:00",
    )

    fired_batches: list[list[dict]] = []
    sched = ReminderScheduler(
        data_dir=tmp_path,
        db=db,
        on_due_reminders=lambda items: fired_batches.append(items),
        play_sound_fn=lambda: None,
    )

    now1 = datetime(2026, 12, 25, 14, 31, tzinfo=TZ_VN)
    due1 = sched.check_once(now_dt=now1)
    assert len(due1) == 1 and due1[0]["id"] == t_id
    assert len(fired_batches) == 1

    # Because advance_task_nudge pushed next_remind_at forward by 30 minutes, checking 5 minutes later doesn't spam
    assert sched.check_once(now_dt=now1 + timedelta(minutes=5)) == []
    # Checking 31 minutes later re-nudges because task was still not completed!
    due2 = sched.check_once(now_dt=now1 + timedelta(minutes=31))
    assert len(due2) == 1

    tmr = compute_snooze_until("tomorrow_morning", now1)
    assert tmr.hour == 8 and tmr.minute == 30 and tmr.date() == datetime(2026, 12, 26).date()


def test_imap_direct_fetch_headers_skips_known_uids_and_batches_new_uids(monkeypatch) -> None:
    from outlook_assistant.connectors.imap_direct import DirectImapConnector

    fetch_calls: list[tuple[str, str]] = []

    class FakeImapConn:
        def select(self, mailbox: str, readonly: bool = True):
            return ("OK", [b"5"])

        def uid(self, cmd: str, *args):
            if cmd == "SEARCH":
                return ("OK", [b"101 102 103 104 105"])
            if cmd == "FETCH":
                uid_spec, criteria = args[0], args[1]
                fetch_calls.append((uid_spec, criteria))
                out = []
                for idx, u in enumerate(uid_spec.split(","), start=1):
                    hdr = (
                        f"Subject: New Mail UID {u}\r\n"
                        f"From: Buyer <buyer@client.com>\r\n"
                        f"To: sales@firm.vn\r\n"
                        f"Message-ID: <uid-{u}@client.com>\r\n"
                        f"Date: Mon, 28 Dec 2026 10:0{idx}:00 +0700\r\n\r\n"
                    ).encode("utf-8")
                    flag_bytes = b"\\Seen" if u == "104" else b""
                    meta = f"{idx} (UID {u} FLAGS ({flag_bytes.decode()}) BODY[HEADER] {{{len(hdr)}}}".encode("ascii")
                    out.append((meta, hdr))
                    out.append(b")")
                return ("OK", out)
            raise AssertionError(f"Unexpected cmd {cmd}")

        def logout(self):
            return ("BYE", [b""])

    conn = DirectImapConnector(host="imap.firm.vn", email_address="sales@firm.vn", password="pw")
    monkeypatch.setattr(conn, "_connect", lambda: FakeImapConn())

    # 1. All UIDs already known -> 0 FETCH commands sent!
    empty = conn.fetch_headers(
        store_id="sales@firm.vn",
        folder_id="INBOX",
        since_iso="2026-12-28T09:00:00+07:00",
        limit=250,
        known_entry_ids=["101", "102", "103", "104", "105"],
    )
    assert empty == []
    assert fetch_calls == []

    # 2. Only UIDs 104 and 105 are new -> 1 batched FETCH("105,104") sent!
    new_hdrs = conn.fetch_headers(
        store_id="sales@firm.vn",
        folder_id="INBOX",
        since_iso="2026-12-28T09:00:00+07:00",
        limit=250,
        known_entry_ids=["101", "102", "103"],
    )
    assert len(fetch_calls) == 1
    assert fetch_calls[0][0] == "105,104"
    assert [h.entry_id for h in new_hdrs] == ["105", "104"]
    assert new_hdrs[0].is_unread is True
    assert new_hdrs[1].is_unread is False
