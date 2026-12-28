from __future__ import annotations

from email.message import EmailMessage
import inspect
from pathlib import Path
from types import SimpleNamespace

from fastapi.testclient import TestClient

from outlook_assistant.config import AppSettings, load_settings, save_settings
from outlook_assistant.connectors import file_importer
from outlook_assistant.customer_resolver import classify_participants_and_resolve_customer
from outlook_assistant.db import Database
from outlook_assistant.models import RawMailHeader
from outlook_assistant.sync_service import SyncService
from outlook_assistant.webapp.app import create_app


def test_parse_msg_semicolon_recipients_and_sent_vs_received_folder_detection(tmp_path: Path, monkeypatch) -> None:
    # 1. Outlook semicolon + tab separated headers (including quoted display name with comma)
    parsed = file_importer._parse_addr_header(
        ['<dt.anhb@estecphutho.com>;\t<dtt.phuong@estecphutho.com>;\t"Nguyen, Van A" <vana@client.co.jp>']
    )
    assert [p["email"] for p in parsed] == [
        "dt.anhb@estecphutho.com",
        "dtt.phuong@estecphutho.com",
        "vana@client.co.jp",
    ]
    assert parsed[2]["name"] == "Nguyen, Van A"

    # 2. Folder role detection from SENT / RECEIVED backup directory trees
    sent_dir = tmp_path / "OUTLOOK BACKUP" / "SENT" / "2026" / "08" / "11"
    recv_dir = tmp_path / "OUTLOOK BACKUP" / "RECEIVED" / "2026" / "12" / "26"
    sent_dir.mkdir(parents=True)
    recv_dir.mkdir(parents=True)
    sent_msg_path = sent_dir / "2026-08-11_08-48-15_SENT_Chung_tu_ESTEC.msg"
    recv_msg_path = recv_dir / "2026-12-26_08-12-58_RECEIVED_New_PO.msg"
    sent_msg_path.write_bytes(b"FAKE_MSG_BYTES_SENT")
    recv_msg_path.write_bytes(b"FAKE_MSG_BYTES_RECV")

    assert file_importer.detect_local_mail_folder_role(sent_msg_path) == ("sent", "local_sent")
    assert file_importer.detect_local_mail_folder_role(recv_msg_path) == ("inbox", "local_inbox")
    assert (
        file_importer.recover_unicode_subject_from_backup_filename(
            "PIONEER TPV - Trung Qu?c xác nh?n l?ch h? tr? BTP",
            "2026-08-11_16-13-22_SENT_PIONEER TPV - Trung Quốc xác nhận lịch hỗ trợ BTP.msg",
        )
        == "PIONEER TPV - Trung Quốc xác nhận lịch hỗ trợ BTP"
    )

    # 3. parse_msg_file extracts MAPI recipients (TO=1, CC=2) + semicolon fallback & sets folder_id='local_sent'
    class FakeMsg:
        subject = "Chứng từ + Tờ khai hàng xuất ESTEC EVP ngày 11.Aug"
        sender = "<anyuser@company-a.vn>"
        senderEmail = None
        to = "<dt.anhb@estecphutho.com>;\t<dtt.phuong@estecphutho.com>"
        cc = "<cc.person@estecphutho.com>"
        date = None
        body = "Em gửi bộ chứng từ xuất hàng ngày 11.Aug"
        htmlBody = b"<p>Em g\xe1\xbb\xadi b\xe1\xbb\x99 ch\xe1\xbb\xa9ng t\xe1\xbb\xab</p>"
        attachments = []
        messageId = "<msg-sent-0811@company-a.vn>"
        inReplyTo = ""
        recipients = [
            SimpleNamespace(name="'dt.anhb@estecphutho.com'", email="dt.anhb@estecphutho.com", type=1),
            SimpleNamespace(name="Phuong DTT", email="dtt.phuong@estecphutho.com", type=1),
            SimpleNamespace(name="CC Person", email="cc.person@estecphutho.com", type=2),
        ]

        def close(self) -> None:
            pass

    import sys

    fake_extract_msg = SimpleNamespace(openMsg=lambda _p: FakeMsg())
    monkeypatch.setitem(sys.modules, "extract_msg", fake_extract_msg)

    detail = file_importer.parse_msg_file(sent_msg_path, message_uid="localfile:test1")
    assert detail.header.folder_id == "local_sent"
    assert detail.header.raw_meta.get("folder_role") == "sent"
    assert detail.header.sender_email == "anyuser@company-a.vn"
    assert [r["email"] for r in detail.header.to_recipients] == [
        "dt.anhb@estecphutho.com",
        "dtt.phuong@estecphutho.com",
    ]
    assert [r["email"] for r in detail.header.cc_recipients] == ["cc.person@estecphutho.com"]

    db = Database(tmp_path / "assistant.db")
    ident = classify_participants_and_resolve_customer(
        db=db,
        sender_email=detail.header.sender_email,
        sender_name=detail.header.sender_name,
        to_list=detail.header.to_recipients,
        cc_list=detail.header.cc_recipients,
        subject=detail.header.subject,
        my_emails=["anyuser@company-a.vn"],
        internal_domains=["company-a.vn"],
        folder_role=str(detail.header.raw_meta.get("folder_role") or ""),
    )
    assert ident.direction == "outbound"
    assert ident.customer_id is not None
    cust = db.get_customer(ident.customer_id)
    assert cust is not None
    assert "estecphutho.com" in (cust.get("primary_domain") or "")


def test_bulk_directory_import_unlimited_deduplicates_internet_msg_id_and_watches_folder(tmp_path: Path) -> None:
    # Default max_files MUST be 0 (unlimited) so 8,973+ .msg archives are never truncated at 3,000
    sig = inspect.signature(SyncService.import_local_directory)
    assert sig.parameters["max_files"].default == 0

    app_data = tmp_path / "app_data"
    save_settings(
        app_data,
        AppSettings(
            onboarding_completed=True,
            my_emails=["owner@mycorp.vn"],
            internal_domains=["mycorp.vn"],
            ai_provider="offline",
        ),
    )
    app = create_app(data_dir=app_data)
    client = TestClient(app)
    db: Database = app.state.db

    # Pre-insert an unhydrated IMAP email sharing Message-ID <dup-imap-1@client.com>
    imap_acc = db.upsert_account("IMAP", "imap_direct", "owner@mycorp.vn", {"host": "imap.example.com"}, "")
    existing_eid = db.upsert_email_header(
        account_id=imap_acc,
        header=RawMailHeader(
            message_uid="imap:INBOX:99",
            connector_type="imap_direct",
            store_id="owner@mycorp.vn",
            folder_id="INBOX",
            entry_id="99",
            internet_msg_id="<dup-imap-1@client.com>",
            in_reply_to="",
            conversation_topic="PO-9991 Delivery",
            subject="PO-9991 Delivery",
            sender_name="Buyer",
            sender_email="buyer@client-x.com",
            to_recipients=[{"name": "Owner", "email": "owner@mycorp.vn"}],
            received_at_iso="2026-12-20T09:00:00+07:00",
            preview_text="Short preview",
        ),
        customer_id=None,
        direction="inbound",
        is_direct_to_me=True,
        thread_key="po-9991 delivery",
    )
    assert db.get_email(existing_eid)["body_status"] == "preview_only"

    backup_root = tmp_path / "OUTLOOK_BACKUP"
    recv_sub = backup_root / "RECEIVED" / "2026" / "12"
    sent_sub = backup_root / "SENT" / "2026" / "12"
    recv_sub.mkdir(parents=True)
    sent_sub.mkdir(parents=True)

    # File 1: Same internet_msg_id as existing_eid -> MUST hydrate existing_eid without duplicating!
    m_dup = EmailMessage()
    m_dup["Subject"] = "PO-9991 Delivery"
    m_dup["From"] = "Buyer <buyer@client-x.com>"
    m_dup["To"] = "owner@mycorp.vn"
    m_dup["Message-ID"] = "<dup-imap-1@client.com>"
    m_dup["Date"] = "Sun, 20 Dec 2026 09:00:00 +0700"
    m_dup.set_content("Full hydrated body from local backup file PO-9991!")
    m_dup.add_attachment(b"PDF_BYTES_9991", maintype="application", subtype="pdf", filename="PO_9991.pdf")
    (recv_sub / "2026-12-20_RECEIVED_PO-9991.eml").write_bytes(m_dup.as_bytes())

    # Files 2..5: Brand new RECEIVED and SENT archive files
    for i in range(3):
        mr = EmailMessage()
        mr["Subject"] = f"Inbound Archive #{i}"
        mr["From"] = f"vendor{i}@supplier-y.com"
        mr["To"] = "owner@mycorp.vn"
        mr["Message-ID"] = f"<arch-recv-{i}@supplier-y.com>"
        mr["Date"] = "Mon, 15 Jun 2026 10:00:00 +0700"
        mr.set_content(f"Received archive content {i}")
        (recv_sub / f"recv_{i}.eml").write_bytes(mr.as_bytes())

    for j in range(2):
        ms = EmailMessage()
        ms["Subject"] = f"Sent Archive #{j}"
        ms["From"] = "owner@mycorp.vn"
        ms["To"] = "buyer@client-x.com"
        ms["Message-ID"] = f"<arch-sent-{j}@mycorp.vn>"
        ms["Date"] = "Tue, 16 Jun 2026 14:00:00 +0700"
        ms.set_content(f"Sent archive content {j}")
        (sent_sub / f"sent_{j}.eml").write_bytes(ms.as_bytes())

    r1 = client.post("/api/import/local-folder", json={"folder_path": str(backup_root)})
    assert r1.status_code == 200
    b1 = r1.json()
    assert b1["ok"] is True
    assert b1["scanned_files"] == 6
    # 5 brand-new emails inserted; 1 existing IMAP email hydrated/deduplicated (total in DB == 6, NOT 7!)
    counts = client.get("/api/health").json()["counts"]
    assert counts["total_emails"] == 6

    hydrated = db.get_email(existing_eid)
    assert hydrated["body_status"] == "hydrated"
    assert "Full hydrated body from local backup file PO-9991!" in hydrated["body_text"]
    assert any(a["filename"] == "PO_9991.pdf" for a in hydrated["attachments"])

    # Import status endpoint reports completed state
    st = client.get("/api/import/status").json()
    assert st["ok"] is True
    assert st["status"]["scanned_files"] == 6

    # Watched backup directory was saved in settings so incremental sync picks up new files automatically!
    loaded_set = load_settings(app_data)
    assert any(Path(p).resolve() == backup_root.resolve() for p in loaded_set.watched_backup_dirs)

    # Re-scan skips all 6 files immediately
    r2 = client.post("/api/import/local-folder", json={"folder_path": str(backup_root)})
    assert r2.json()["imported_count"] == 0
    assert r2.json()["skipped_existing"] == 6

    # Drop 1 brand-new file into SENT:
    # Normal Outlook sync (/api/sync/run) MUST NOT re-scan local backup files,
    # and automatic background scan MUST run at most ONCE per calendar day!
    ms_new = EmailMessage()
    ms_new["Subject"] = "Incremental Sent Backup Mail"
    ms_new["From"] = "owner@mycorp.vn"
    ms_new["To"] = "buyer@client-x.com"
    ms_new["Message-ID"] = "<arch-sent-inc-99@mycorp.vn>"
    ms_new["Date"] = "Wed, 24 Dec 2026 16:00:00 +0700"
    ms_new.set_content("Newly backed up sent email!")
    (sent_sub / "sent_incremental.eml").write_bytes(ms_new.as_bytes())

    r_cycle = client.post("/api/sync/run", json={})
    assert r_cycle.status_code == 200
    assert r_cycle.json()["backup_scanned"] is False
    assert client.get("/api/health").json()["counts"]["total_emails"] == 6

    from datetime import datetime, timedelta, timezone

    sync_svc: SyncService = app.state.sync_service
    today_dt = datetime.now(timezone.utc).astimezone()
    same_day_tick = sync_svc.run_periodic_sync_tick(now_dt=today_dt)
    assert same_day_tick["daily_backup"]["scanned"] is False
    assert same_day_tick["daily_backup"]["skipped_already_scanned_today"] is True
    assert client.get("/api/health").json()["counts"]["total_emails"] == 6

    next_day_dt = today_dt + timedelta(days=1)
    next_day_tick = sync_svc.run_periodic_sync_tick(now_dt=next_day_dt)
    assert next_day_tick["daily_backup"]["scanned"] is True
    assert next_day_tick["daily_backup"]["imported_count"] == 1
    assert client.get("/api/health").json()["counts"]["total_emails"] == 7

    # A second periodic tick on that same next day skips local backup scan again!
    next_day_tick_2 = sync_svc.run_periodic_sync_tick(now_dt=next_day_dt + timedelta(minutes=1))
    assert next_day_tick_2["daily_backup"]["scanned"] is False
    assert next_day_tick_2["daily_backup"]["skipped_already_scanned_today"] is True


def _seed_four_directional_mails_via_folder_import(
    client: TestClient,
    backup_dir: Path,
    active_user_email: str,
    colleague_email: str,
    customer_email: str,
) -> None:
    recv_d = backup_dir / "RECEIVED"
    sent_d = backup_dir / "SENT"
    recv_d.mkdir(parents=True, exist_ok=True)
    sent_d.mkdir(parents=True, exist_ok=True)

    # 1. Customer -> Active User (Received)
    m1 = EmailMessage()
    m1["Subject"] = "1-Customer-Inbound-RFQ"
    m1["From"] = customer_email
    m1["To"] = active_user_email
    m1["Message-ID"] = f"<m1-{active_user_email}>"
    m1["Date"] = "Mon, 21 Dec 2026 09:00:00 +0700"
    m1.set_content("Customer asking for quote")
    (recv_d / "m1.eml").write_bytes(m1.as_bytes())

    # 2. Colleague -> Customer + CC Active User (Received by Active User)
    m2 = EmailMessage()
    m2["Subject"] = "2-Colleague-To-Customer"
    m2["From"] = colleague_email
    m2["To"] = customer_email
    m2["Cc"] = active_user_email
    m2["Message-ID"] = f"<m2-{active_user_email}>"
    m2["Date"] = "Mon, 21 Dec 2026 10:00:00 +0700"
    m2.set_content("Colleague updating customer")
    (recv_d / "m2.eml").write_bytes(m2.as_bytes())

    # 3. Active User -> Customer (Sent by Active User to external customer)
    m3 = EmailMessage()
    m3["Subject"] = "3-User-Sent-To-Customer"
    m3["From"] = active_user_email
    m3["To"] = customer_email
    m3["Message-ID"] = f"<m3-{active_user_email}>"
    m3["Date"] = "Mon, 21 Dec 2026 11:00:00 +0700"
    m3.set_content("Active user sending quotation to customer")
    (sent_d / "m3.eml").write_bytes(m3.as_bytes())

    # 4. Active User -> Internal Colleague (Sent by Active User internally!)
    m4 = EmailMessage()
    m4["Subject"] = "4-User-Sent-To-Colleague"
    m4["From"] = active_user_email
    m4["To"] = colleague_email
    m4["Message-ID"] = f"<m4-{active_user_email}>"
    m4["Date"] = "Mon, 21 Dec 2026 12:00:00 +0700"
    m4.set_content("Active user asking internal production team")
    (sent_d / "m4.eml").write_bytes(m4.as_bytes())

    res = client.post("/api/import/local-folder", json={"folder_path": str(backup_dir)})
    assert res.status_code == 200


def test_universal_multi_user_sent_and_received_views_and_org_split(tmp_path: Path) -> None:
    # Scenario A: User Alice explicitly configured in settings.my_emails
    dir_a = tmp_path / "user_alice"
    save_settings(
        dir_a,
        AppSettings(
            onboarding_completed=True,
            my_emails=["alice@alpha-corp.vn"],
            internal_domains=["alpha-corp.vn"],
            ai_provider="offline",
        ),
    )
    client_a = TestClient(create_app(data_dir=dir_a))
    _seed_four_directional_mails_via_folder_import(
        client_a,
        tmp_path / "backup_alice",
        active_user_email="alice@alpha-corp.vn",
        colleague_email="teammate@alpha-corp.vn",
        customer_email="buyer@pioneer-client.com",
    )

    # Scenario B: User Bob on another machine with empty settings.my_emails (only imported SENT/RECEIVED backup!)
    dir_b = tmp_path / "user_bob"
    save_settings(
        dir_b,
        AppSettings(
            onboarding_completed=True,
            my_emails=[],
            internal_domains=[],
            ai_provider="offline",
        ),
    )
    client_b = TestClient(create_app(data_dir=dir_b))
    _seed_four_directional_mails_via_folder_import(
        client_b,
        tmp_path / "backup_bob",
        active_user_email="bob@beta-trading.co.jp",
        colleague_email="staff2@beta-trading.co.jp",
        customer_email="purchasing@foster-partner.com",
    )

    for label, client in [("alice", client_a), ("bob", client_b)]:
        counts = client.get("/api/health").json()["counts"]
        assert counts["total_emails"] == 4, label
        assert counts["sent_emails"] == 2, label
        assert counts["received_emails"] == 2, label

        sent_items = client.get("/api/emails?view=sent&group_threads=false").json()["emails"]
        assert {m["subject"] for m in sent_items} == {
            "3-User-Sent-To-Customer",
            "4-User-Sent-To-Colleague",
        }, label
        assert all(m.get("is_user_sent") for m in sent_items), label

        recv_items = client.get("/api/emails?view=received&group_threads=false").json()["emails"]
        assert {m["subject"] for m in recv_items} == {
            "1-Customer-Inbound-RFQ",
            "2-Colleague-To-Customer",
        }, label
        assert all(not m.get("is_user_sent") for m in recv_items), label

        # Organization-scoped Sent vs Received quick split
        custs = client.get("/api/customers").json()["customers"]
        ext_cust = next(c for c in custs if c.get("entity_type") != "internal")
        cid = ext_cust["id"]

        org_sent = client.get(
            f"/api/emails?view=all&customer_id={cid}&direction_filter=user_sent&group_threads=false"
        ).json()["emails"]
        assert [m["subject"] for m in org_sent] == ["3-User-Sent-To-Customer"], label

        org_recv = client.get(
            f"/api/emails?view=all&customer_id={cid}&direction_filter=user_received&group_threads=false"
        ).json()["emails"]
        assert {m["subject"] for m in org_recv} == {
            "1-Customer-Inbound-RFQ",
            "2-Colleague-To-Customer",
        }, label

        # Explicit direction_filter overrides received/sent base view without A AND NOT A conflict
        override_sent = client.get(
            f"/api/emails?view=received&customer_id={cid}&direction_filter=user_sent&group_threads=false"
        ).json()["emails"]
        assert [m["subject"] for m in override_sent] == ["3-User-Sent-To-Customer"], label

    # Verify UI markup only shows Mail Nhận & Mail Đã Gửi (no redundant Tất cả Email or inner mailboxSplitBar)
    html = client_a.get("/").text
    assert 'data-view="received"' in html
    assert 'data-view="sent"' in html
    assert 'id="cntReceived"' in html
    assert 'id="cntSent"' in html
    assert 'class="nav-item active" data-view="received"' in html
    assert 'data-view="all"' not in html
    assert 'id="cntAll"' not in html
    assert "Tất cả Email" not in html
    assert "Chống Sót Việc" not in html
    assert "no-cache" in client_a.get("/").headers.get("cache-control", "")
    assert "no-cache" in client_a.get("/static/app.js").headers.get("cache-control", "")
    assert "mailboxSplitBar" not in html
    assert "data-mailbox-split" not in html

    js_txt = client_a.get("/static/app.js").text
    assert "view: 'received'" in js_txt
    assert "mailboxSplitBar" not in js_txt
    assert "data-mailbox-split" not in js_txt


def test_lazy_msg_rtf_html_loads_and_caches_on_first_viewer_request(tmp_path: Path, monkeypatch) -> None:
    import sys

    msg_file = tmp_path / "SENT" / "2026-08-11_SENT_Lazy_Rich_Table.msg"
    msg_file.parent.mkdir(parents=True)
    msg_file.write_bytes(b"FAKE_LAZY_MSG_CONTENT")

    html_calls = {"n": 0}

    class FakeRtfMsg:
        subject = "Lazy Rich Table MSG"
        sender = "<sales@mycorp.vn>"
        senderEmail = None
        to = "<buyer@client-z.com>"
        cc = ""
        date = None
        body = "Plain text fallback for immediate FTS search"
        attachments = []
        messageId = "<lazy-rtf-msg-1@mycorp.vn>"
        inReplyTo = ""
        recipients = [SimpleNamespace(name="Buyer", email="buyer@client-z.com", type=1)]

        def exists(self, stream_name: str) -> bool:
            return stream_name == "__substg1.0_10090102"

        @property
        def htmlBody(self) -> bytes:
            html_calls["n"] += 1
            return b"<table><tr><td>Rich Decompressed RTF Table Cell</td></tr></table>"

        def close(self) -> None:
            pass

    monkeypatch.setitem(sys.modules, "extract_msg", SimpleNamespace(openMsg=lambda _p: FakeRtfMsg()))

    # Bulk index pass with defer_rtf_html=True MUST NOT invoke slow RTF decompression upfront
    fast_detail = file_importer.parse_msg_file(msg_file, message_uid="localfile:lazy1", pre_sanitize_html=True, defer_rtf_html=True)
    assert html_calls["n"] == 0
    assert fast_detail.body_text == "Plain text fallback for immediate FTS search"
    assert fast_detail.body_html == ""

    app_data = tmp_path / "app_data"
    save_settings(app_data, AppSettings(onboarding_completed=True, my_emails=["sales@mycorp.vn"], ai_provider="offline"))
    app = create_app(data_dir=app_data)
    client = TestClient(app)
    db: Database = app.state.db
    acc_id = db.upsert_account("Kho Mail", "file_import", "", {}, "")
    ident = classify_participants_and_resolve_customer(
        db=db,
        sender_email=fast_detail.header.sender_email,
        sender_name=fast_detail.header.sender_name,
        to_list=fast_detail.header.to_recipients,
        cc_list=fast_detail.header.cc_recipients,
        subject=fast_detail.header.subject,
        my_emails=["sales@mycorp.vn"],
        internal_domains=["mycorp.vn"],
        folder_role="sent",
    )
    from outlook_assistant.analyzer import analyze_email

    analysis = analyze_email(
        AppSettings(ai_provider="offline", ai_enabled=False),
        {"subject": fast_detail.header.subject, "body_text": fast_detail.body_text, "direction": "outbound"},
    )
    res = db.bulk_persist_local_import_batch(
        acc_id,
        [
            {
                "kind": "insert_new",
                "detail": fast_detail,
                "clean_html": "",
                "ident": ident,
                "thread_key": "lazy rich table msg",
                "analysis": analysis,
            }
        ],
    )
    eid = res["inserted_ids"][0]

    # First click on viewer endpoint lazily decompresses rich HTML and caches it in email_bodies
    r_view1 = client.get(f"/api/emails/{eid}/body-html")
    assert r_view1.status_code == 200
    assert "Rich Decompressed RTF Table Cell" in r_view1.text
    assert html_calls["n"] == 1

    # Second click serves directly from SQLite email_bodies cache without re-opening .msg!
    r_view2 = client.get(f"/api/emails/{eid}/body-html")
    assert "Rich Decompressed RTF Table Cell" in r_view2.text
    assert html_calls["n"] == 1


def test_fast_search_button_ui_status_and_lock_free_wal_search(tmp_path: Path) -> None:
    import threading
    import time
    from outlook_assistant.models import RawAttachmentMeta, RawMailDetail

    app_data = tmp_path / "app_data"
    save_settings(
        app_data,
        AppSettings(onboarding_completed=True, my_emails=["sales1@vonmax.com.vn"], ai_provider="offline"),
    )
    app = create_app(data_dir=app_data)
    client = TestClient(app)
    db: Database = app.state.db

    # 1. Verify Search Bar has explicit Search button, Clear button, Spinner & Result Status pill
    html = client.get("/").text
    assert 'id="btnRunSearch"' in html
    assert 'id="btnClearSearchInput"' in html
    assert 'id="searchBtnSpinner"' in html
    assert 'id="searchStatusBadge"' in html

    js_txt = client.get("/static/app.js").text
    assert "runGlobalSearchNow" in js_txt
    assert "setSearchUiStatus" in js_txt
    assert "AbortController" in js_txt

    # 2. Populate test emails with deep body text + attachment text + recipients_json
    acc_id = db.upsert_account("IMAP", "imap_direct", "sales1@vonmax.com.vn", {}, "")
    hdr1 = RawMailHeader(
        message_uid="srch-1",
        connector_type="imap_direct",
        store_id="s1",
        folder_id="INBOX",
        entry_id="1",
        internet_msg_id="<srch1@test>",
        in_reply_to="",
        conversation_topic="Lô hàng BTP",
        subject="RE: Lô hàng BTP + vỏ thùng nhựa tím nhập khẩu",
        sender_name="Toan",
        sender_email="sales1@vonmax.com.vn",
        to_recipients=[{"name": "PMC Team", "email": "pmc@vonmax.com.vn"}],
        received_at_iso="2026-12-28T02:17:00Z",
        preview_text="Dear All, Chứng từ lô hàng mới",
    )
    e1 = db.upsert_email_header(acc_id, hdr1, None, "internal", True, "tk:btp1")
    db.save_email_detail(
        e1,
        RawMailDetail(
            header=hdr1,
            body_text="Dear All\n" + ("Nội dung dài. " * 200) + "Mã đơn đặc biệt PO-998877-VN nằm ở cuối thân mail.",
            body_html="<p>Body</p>",
            body_status="hydrated",
            attachments=[
                RawAttachmentMeta(att_index=1, filename="Packing_Spec_2027.xlsx", ext=".xlsx", size_bytes=12000)
            ],
        ),
    )
    db.update_attachment_extracted_text(e1, 1, "Chi tiết khuôn nhựa ABS mã KHUON-7766-TÍM số lượng 5000 pcs")

    # Search deep body keyword (not in preview_text) returns email + windowed snippet
    res_deep = client.get("/api/emails", params={"q": "PO-998877-VN", "group_threads": "false"}).json()["emails"]
    assert [m["id"] for m in res_deep] == [e1]
    assert "PO-998877-VN" in (res_deep[0].get("search_snippet") or "")

    # Search attachment extracted text (unaccented & accented) returns "[Trong file]" snippet
    res_att = client.get("/api/emails", params={"q": "khuon 7766 tim", "group_threads": "false"}).json()["emails"]
    assert [m["id"] for m in res_att] == [e1]
    assert "[Trong file]" in (res_att[0].get("search_snippet") or "")

    # Searching JSON key word "name" must NOT false-positive match recipients_json structure
    res_json_key = client.get("/api/emails", params={"q": "name", "group_threads": "false"}).json()["emails"]
    assert res_json_key == []

    # 3. Verify WAL read concurrency: search does NOT block even while background sync holds db._lock!
    lock_acquired = threading.Event()
    release_lock = threading.Event()

    def _simulated_background_writer() -> None:
        with db._lock:
            lock_acquired.set()
            release_lock.wait(timeout=3.0)

    writer_thread = threading.Thread(target=_simulated_background_writer, daemon=True)
    writer_thread.start()
    assert lock_acquired.wait(timeout=1.0)
    try:
        t0 = time.perf_counter()
        concurrent_res = client.get("/api/emails", params={"q": "thung nhua", "group_threads": "true"}).json()
        elapsed_ms = (time.perf_counter() - t0) * 1000.0
        assert concurrent_res["ok"] is True
        assert [m["id"] for m in concurrent_res["emails"]] == [e1]
        assert elapsed_ms < 500.0
    finally:
        release_lock.set()
        writer_thread.join(timeout=1.0)
        db.close()


def test_msg_rtf_fcharset_cp1258_gb18030_and_auto_db_encoding_repair(tmp_path: Path, monkeypatch) -> None:
    import compressed_rtf
    import json
    import sys

    # 1. [MS-OXRTFEX] RTF with \ansicpg1252 + \f4 (\fcharset163 CP1258 Vietnamese) + \f6 (\fcharset134 GB18030 Chinese)
    sample_rtf = (
        b"{\\rtf1\\ansi\\ansicpg1252\\fromhtml1 \\deff0{\\fonttbl"
        b"{\\f0\\fswiss\\fcharset0 Arial;}"
        b"{\\f4\\fswiss\\fcharset163 Arial;}"
        b"{\\f6\\fswiss\\fcharset134 DengXian;}}"
        b"\\uc1\\pard\\plain\\f0\\fs24 "
        b"{\\*\\htmltag96 <div>}"
        b"\\htmlrtf{\\f4\\fs24\\htmlrtf0 Dear Ms Tha\\'d2o, Anh g\\'fd\\'d2i th\\'f4ng tin \\'f0a\\'de giao ha\\'ccng ta\\'f2i Estec nh\\'fd hi\\'ccnh file. Ca\\'d2m \\'f5n!\\htmlrtf\\f0}\\htmlrtf0"
        b"{\\*\\htmltag104 </div>}"
        b"{\\*\\htmltag96 <div>}"
        b"\\htmlrtf{\\f4\\fs24\\htmlrtf0 L\\u7883 ?ch 23.Dec c\\'f3 \\'f0\\'fd\\u7907 ?c kh\\'f4ng \\u7841 ??\\htmlrtf\\f0}\\htmlrtf0 "
        b"\\htmlrtf{\\f6\\fs24\\htmlrtf0 \\'b0\\'a2\\'bb\\'d4\\htmlrtf\\f0}\\htmlrtf0"
        b"{\\*\\htmltag104 </div>}}"
    )
    html_out, plain_out = file_importer.decode_rtf_stream(sample_rtf)
    assert plain_out == ""
    assert "Dear Ms Thảo, Anh gửi thông tin đã giao hàng tại Estec như hình file. Cảm ơn!" in html_out
    assert "Lịch 23.Dec có được không ạ?" in html_out
    assert "阿辉" in html_out
    assert not file_importer.has_garbled_mail_text(html_out, check_qmark=False)

    # 2. GB2312-declared GBK/Traditional header + C1 CP1252 + Non-question-mark ANSI filename subject recovery
    assert file_importer.decode_rfc2047_robust("=?GB2312?B?nKudTdPx?=") == "湯滿玉"
    assert (
        file_importer.recover_unicode_subject_from_backup_filename(
            "Ðon khách hàng 22.Dec",
            "2026-12-22_14-43-39_SENT_Đơn khách hàng 22.Dec.msg",
        )
        == "Đơn khách hàng 22.Dec"
    )
    assert (
        file_importer.recover_unicode_subject_from_backup_filename(
            "RE: Ðon khách hàng 13.Oct",
            "2026-10-13_09-00-00_SENT_RE_ Đơn khách hàng 13.Oct.msg",
        )
        == "RE: Đơn khách hàng 13.Oct"
    )
    assert (
        file_importer.recover_unicode_subject_from_backup_filename(
            "EIP-VM  \x96 Thông báo quy cách dóng gói",
            "2026-11-21_14-27-11_SENT_EIP-VM  – Thông báo quy cách đóng gói.msg",
        )
        == "EIP-VM  – Thông báo quy cách đóng gói"
    )

    # 3. Verify ANSI .msg with defer_rtf_html=True still recovers clean Unicode body_text + transport headers
    comp_bytes = compressed_rtf.compress(sample_rtf)
    transport_hdr = (
        b"From: =?GB2312?B?nKudTdPx?= <lulu@vonmax.com.cn>\r\n"
        b"To: =?utf-8?B?J0hvw6BuZyBUaOG7iyBQaMawxqFuZyBUaMO6eSc=?= <xnk1@estecphutho.com>\r\n"
        b"Subject: =?utf-8?B?xJDGoW4ga2jDoWNoIGjDoG5nIDIyLkRlYw==?=\r\n\r\n"
    )
    msg_path = tmp_path / "RECEIVED" / "2026-12-22_14-43-39_RECEIVED_Đơn khách hàng 22.Dec.msg"
    msg_path.parent.mkdir(parents=True)
    msg_path.write_bytes(b"FAKE_ANSI_MSG")

    class FakeAnsiMsg:
        areStringsUnicode = False
        subject = "Ðon khách hàng 22.Dec"
        sender = "=?GB2312?B?nKudTdPx?= <lulu@vonmax.com.cn>"
        senderEmail = "lulu@vonmax.com.cn"
        to = "'Hoàng Th? Phuong Thúy' <xnk1@estecphutho.com>"
        cc = ""
        date = None
        body = "Dear Ms Tha?o, Anh gu?i thông tin da~ giao ha`ng ta?i Estec. L?ch 23.Dec có du?c không ??"
        attachments = []
        messageId = "<ansi-fix-1@vonmax.com.cn>"
        inReplyTo = ""
        recipients = [SimpleNamespace(name="Hoàng Th? Phuong Thúy", email="xnk1@estecphutho.com", type=1)]

        def exists(self, name: str) -> bool:
            return name in ("__substg1.0_10090102", "__substg1.0_007D001E")

        def getStream(self, name: str) -> bytes:
            if name == "__substg1.0_10090102":
                return comp_bytes
            if name == "__substg1.0_007D001E":
                return transport_hdr
            return b""

        @property
        def htmlBody(self) -> bytes:
            # Simulate upstream RTFDE bug where CP1258 was mis-decoded as Latin-1
            return b"<div>Dear Ms Tha\xc3\x92o, c\xc3\xb3 \xc3\xb0\xc3\xbd\xe1\xbb\xa3c kh\xc3\xb4ng? Ca\xc3\x92m \xc3\xb5n!</div>"

        def close(self) -> None:
            pass

    monkeypatch.setitem(sys.modules, "extract_msg", SimpleNamespace(openMsg=lambda *_a, **_kw: FakeAnsiMsg()))

    det_deferred = file_importer.parse_msg_file(msg_path, message_uid="localfile:ansi1", pre_sanitize_html=True, defer_rtf_html=True)
    assert det_deferred.header.subject == "Đơn khách hàng 22.Dec"
    assert det_deferred.header.sender_name == "湯滿玉"
    assert det_deferred.header.to_recipients[0]["name"] == "Hoàng Thị Phương Thúy"
    assert "Dear Ms Thảo, Anh gửi thông tin đã giao hàng tại Estec như hình file. Cảm ơn!" in det_deferred.body_text
    assert "có được không ạ?" in det_deferred.body_text
    assert det_deferred.body_html == ""

    # 4. Pre-existing garbled SQLite row + cached garbled RTFDE HTML heals automatically on viewer request!
    app_data = tmp_path / "app_data"
    save_settings(app_data, AppSettings(onboarding_completed=True, my_emails=["xnk1@estecphutho.com"], ai_provider="offline"))
    app = create_app(data_dir=app_data)
    client = TestClient(app)
    db: Database = app.state.db
    acc_id = db.upsert_account("Kho Mail", "file_import", "", {}, "")

    broken_hdr = RawMailHeader(
        message_uid="localfile:broken1",
        connector_type="file_import",
        store_id="local",
        folder_id="local_inbox",
        entry_id=str(msg_path),
        internet_msg_id="<broken1@test>",
        in_reply_to="",
        conversation_topic="Ðon khách hàng 22.Dec",
        subject="Ðon khách hàng 22.Dec",
        sender_name="=?GB2312?B?nKudTdPx?=",
        sender_email="lulu@vonmax.com.cn",
        to_recipients=[{"name": "Hoàng Th? Phuong Thúy", "email": "xnk1@estecphutho.com"}],
        received_at_iso="2026-12-22T07:43:39Z",
        preview_text="Dear Ms Tha?o, Anh gu?i thông tin da~ giao ha`ng",
        raw_meta={"source_path": str(msg_path)},
    )
    eid = db.upsert_email_header(acc_id, broken_hdr, None, "inbound", True, "tk:broken1")
    with db._lock:
        db._conn.execute(
            "UPDATE emails SET body_text = ?, ai_summary = ? WHERE id = ?",
            ("Dear Ms Tha?o, Anh gu?i thông tin", "Anh gu?i thông tin", eid),
        )
        db._conn.execute(
            "INSERT OR REPLACE INTO email_bodies(email_id, body_html) VALUES (?, ?)",
            (eid, "<div>Dear Ms ThaÒo, có ðýợc không ạ? CaÒm õn!</div>"),
        )
        db._conn.commit()

    r_html = client.get(f"/api/emails/{eid}/body-html")
    assert r_html.status_code == 200
    assert "Dear Ms Thảo, Anh gửi thông tin đã giao hàng tại Estec như hình file. Cảm ơn!" in r_html.text
    assert "ThaÒo" not in r_html.text
    assert "ðýợc" not in r_html.text

    healed_em = db.get_email(eid)
    assert healed_em["subject"] == "Đơn khách hàng 22.Dec"
    assert healed_em["sender_name"] == "湯滿玉"
    assert healed_em["recipients"]["to"][0]["name"] == "Hoàng Thị Phương Thúy"
    assert "Anh gửi thông tin đã giao hàng tại Estec" in healed_em["preview_text"]
    assert not file_importer.has_garbled_mail_text(healed_em["ai_summary"])
    db.close()



