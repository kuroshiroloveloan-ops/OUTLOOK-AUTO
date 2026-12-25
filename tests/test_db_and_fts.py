from __future__ import annotations

from pathlib import Path

from outlook_assistant.db import Database
from outlook_assistant.models import RawAttachmentMeta, RawMailDetail, RawMailHeader


def _sample_header(uid: str = "msg-1", subject: str = "PO-2026-500 Lịch xuất hàng Pioneer") -> RawMailHeader:
    return RawMailHeader(
        message_uid=uid,
        connector_type="classic_com",
        store_id="store-1",
        folder_id="inbox-1",
        entry_id=f"entry-{uid}",
        internet_msg_id=f"<{uid}@client.example>",
        in_reply_to="",
        conversation_topic=subject,
        subject=subject,
        sender_name="Kenji Sato",
        sender_email="kenji@client-corp.co.jp",
        to_recipients=[{"name": "Sales", "email": "me@mycompany.vn"}],
        cc_recipients=[],
        received_at_iso="2026-12-25T09:30:00+07:00",
        is_unread=True,
        importance=2,
        has_attachments=True,
        preview_text="Vui lòng xác nhận lịch tàu PO-2026-500...",
    )


def test_account_secret_is_encrypted_at_rest_in_sqlite(tmp_path: Path) -> None:
    db = Database(tmp_path / "assistant.db")
    acc_id = db.upsert_account(
        account_name="Company IMAP",
        connector_type="imap_direct",
        email_address="me@mycompany.vn",
        config={"host": "mail.mycompany.vn", "port": 993},
        secret="PlaintextImapPassword999!",
    )
    raw_bytes = (tmp_path / "assistant.db").read_bytes()
    assert b"PlaintextImapPassword999!" not in raw_bytes

    acc = db.get_account(acc_id)
    assert acc is not None
    assert acc["secret"] == "PlaintextImapPassword999!"


def test_header_upsert_preserves_existing_hydrated_body_and_ai_fields(tmp_path: Path) -> None:
    db = Database(tmp_path / "assistant.db")
    acc_id = db.upsert_account("Classic", "classic_com", "me@mycompany.vn", {}, "")
    cust_id = db.upsert_customer("CLIENT CORP", primary_domain="client-corp.co.jp")

    hdr = _sample_header("msg-keep-1")
    email_id = db.upsert_email_header(
        account_id=acc_id,
        header=hdr,
        customer_id=cust_id,
        direction="inbound",
        is_direct_to_me=True,
        thread_key="cust:1:po-2026-500",
    )

    detail = RawMailDetail(
        header=hdr,
        body_text="Nội dung chi tiết đầy đủ của đơn hàng PO-2026-500 giao trước 16h chiều mai.",
        body_html="<p>Nội dung chi tiết đầy đủ của đơn hàng PO-2026-500</p>",
        body_status="hydrated",
        attachments=[
            RawAttachmentMeta(att_index=1, filename="PackingList_500.xlsx", ext=".xlsx", size_bytes=48200)
        ],
    )
    db.save_email_detail(email_id, detail)
    db.update_attachment_extracted_text(email_id, 1, "Sheet1: Mặt hàng loa TPV-8899 số lượng 2400 PCS")
    db.save_email_analysis(
        email_id=email_id,
        ai_status="analyzed",
        summary="Khách gửi Packing List đơn PO-2026-500 cần xác nhận trước 16h mai.",
        category="shipping_docs",
        priority="urgent",
        extracted_refs=["PO-2026-500", "TPV-8899"],
        suggested_reply="Dear Kenji, we received PO-2026-500 and will confirm by 16:00 tomorrow.",
    )

    # Re-syncing Tầng 1 header later MUST NOT wipe body_text, attachments, or AI summary
    hdr.is_unread = False
    db.upsert_email_header(
        account_id=acc_id,
        header=hdr,
        customer_id=cust_id,
        direction="inbound",
        is_direct_to_me=True,
        thread_key="cust:1:po-2026-500",
    )

    row = db.get_email(email_id)
    assert row is not None
    assert row["is_unread"] == 0
    assert row["body_status"] == "hydrated"
    assert "giao trước 16h chiều mai" in row["body_text"]
    assert row["ai_status"] == "analyzed"
    assert "Packing List" in row["ai_summary"]

    # FTS5 must match text inside attachment extracted_text as well as body & Vietnamese subject
    hits_att = db.search_emails_fts("TPV-8899")
    assert [h["id"] for h in hits_att] == [email_id]

    hits_vn = db.search_emails_fts("xuất hàng")
    assert [h["id"] for h in hits_vn] == [email_id]


def test_tasks_lifecycle_and_default_templates_seeded(tmp_path: Path) -> None:
    db = Database(tmp_path / "assistant.db")
    templates = db.list_reply_templates()
    assert len(templates) >= 4

    task_id = db.create_task(
        title="Gửi chứng từ hải quan",
        task_type="todo",
        priority="urgent",
        due_at="2026-12-25T16:00:00+07:00",
        remind_at="2026-12-25T15:30:00+07:00",
        source="manual",
    )
    due = db.list_due_reminders("2026-12-25T15:35:00+07:00")
    assert any(t["id"] == task_id for t in due)

    db.snooze_task(task_id, "2026-12-25T16:30:00+07:00")
    assert db.list_due_reminders("2026-12-25T15:40:00+07:00") == []

    db.complete_task(task_id, "2026-12-25T15:45:00+07:00")
    t_after = db.get_task(task_id)
    assert t_after is not None
    assert t_after["status"] == "completed"
