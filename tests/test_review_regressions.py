from __future__ import annotations

from datetime import datetime, timedelta, timezone
from pathlib import Path

from fastapi.testclient import TestClient

from outlook_assistant.analyzer import analyze_email_offline
from outlook_assistant.config import AppSettings, save_settings
from outlook_assistant.connectors.classic_com import ClassicOutlookComConnector
from outlook_assistant.customer_resolver import (
    classify_participants_and_resolve_customer,
    merge_customers,
)
from outlook_assistant.db import Database, normalize_iso_utc
from outlook_assistant.exporters import sanitize_windows_filename
from outlook_assistant.followup_tracker import (
    normalize_thread_key,
    recompute_thread_states_and_sla_tasks,
)
from outlook_assistant.models import RawAttachmentMeta, RawMailDetail, RawMailHeader
from outlook_assistant.security import sanitize_email_html
from outlook_assistant.webapp.app import create_app

TZ_VN = timezone(timedelta(hours=7))


def test_critical1_classic_com_eml_export_prevents_temp_attachment_path_traversal(tmp_path: Path) -> None:
    saved_paths: list[Path] = []

    def fake_rpc(cmd: str, payload: dict, timeout: float = 5.0) -> dict:
        if cmd == "save_attachment":
            p = Path(payload["dest_path"])
            saved_paths.append(p)
            p.parent.mkdir(parents=True, exist_ok=True)
            p.write_bytes(b"SAFE-CONTENT")
            return {"ok": True, "dest_path": str(p)}
        return {"ok": True}

    conn = ClassicOutlookComConnector(rpc_runner=fake_rpc)
    export_dir = tmp_path / "chosen_export"
    evil_record = {
        "store_id": "s1",
        "entry_id": "e1",
        "subject": "Test export",
        "sender_email": "a@b.com",
        "body_text": "Hello",
        "attachments": [
            {"att_index": 1, "filename": r"..\..\..\evil_startup.bat", "is_inline_noise": False},
        ],
    }
    out_eml = conn.export_message_to(evil_record, "eml", export_dir / "safe.eml")
    assert out_eml.is_file()
    assert len(saved_paths) == 1
    # Temp attachment MUST NOT escape into parent directories of export_dir
    assert "evil_startup.bat" == saved_paths[0].name or saved_paths[0].name.endswith("evil_startup.bat")
    assert export_dir.parent not in saved_paths[0].parents or saved_paths[0].parent != tmp_path.parent
    assert not (tmp_path.parent / "evil_startup.bat").exists()
    assert not saved_paths[0].exists()  # cleaned up after building EML


def test_critical2_mixed_utc_z_and_local_offset_timestamps_compare_accurately(tmp_path: Path) -> None:
    db = Database(tmp_path / "assistant.db")
    # 15:30+07:00 == 08:30Z
    assert normalize_iso_utc("2026-12-25T15:30:00+07:00") == "2026-12-25T08:30:00Z"
    assert normalize_iso_utc("2026-12-25T08:30:00.000Z") == "2026-12-25T08:30:00Z"

    # Frontend creates task using UTC .000Z string for 15:30+07:00 (08:30Z)
    tid = db.create_task(
        title="Họp chốt đơn lúc 15:30 chiều",
        due_at="2026-12-25T08:30:00.000Z",
        remind_at="2026-12-25T08:30:00.000Z",
    )
    # Scheduler checking at 15:00+07:00 (08:00Z) MUST NOT fire 30 minutes early!
    assert db.list_due_reminders("2026-12-25T15:00:00+07:00") == []
    # Scheduler checking at 15:31+07:00 (08:31Z) MUST fire!
    due = db.list_due_reminders("2026-12-25T15:31:00+07:00")
    assert [t["id"] for t in due] == [tid]


def test_critical3_header_resync_preserves_hydrated_customer_cc_and_thread_key(tmp_path: Path) -> None:
    db = Database(tmp_path / "assistant.db")
    acc_id = db.upsert_account("Classic", "classic_com", "me@firm.vn", {}, "")
    c1 = db.upsert_customer("UNHYDRATED GUESS", primary_domain="guess.com")
    c_real = db.upsert_customer("REAL HYDRATED CLIENT", primary_domain="realclient.com")

    hdr = RawMailHeader(
        message_uid="msg-hyd-1",
        connector_type="classic_com",
        store_id="s1",
        folder_id="f1",
        entry_id="e1",
        internet_msg_id="<h1@real>",
        in_reply_to="",
        conversation_topic="Order 55",
        subject="Order 55",
        sender_name="Sender",
        sender_email="s@guess.com",
    )
    eid = db.upsert_email_header(acc_id, hdr, c1, "inbound", True, "cust:1:order 55")

    # Hydrate with true CC-only & real customer
    detail = RawMailDetail(header=hdr, body_text="Full body", body_status="hydrated")
    db.save_email_detail(
        eid,
        detail,
        customer_id=c_real,
        direction="outbound_teammate",
        is_direct_to_me=False,
        thread_key=f"cust:{c_real}:order 55",
    )

    # Subsequent Tier 1 header re-sync passes unhydrated fallback values -> MUST NOT overwrite hydrated identity!
    db.upsert_email_header(acc_id, hdr, c1, "inbound", True, "cust:1:order 55")
    saved = db.get_email(eid)
    assert saved["customer_id"] == c_real
    assert saved["direction"] == "outbound_teammate"
    assert saved["is_direct_to_me"] == 0
    assert saved["thread_key"] == f"cust:{c_real}:order 55"


def test_important1_and_2_merge_updates_thread_key_and_old_pending_mails_do_not_alarm(tmp_path: Path) -> None:
    db = Database(tmp_path / "assistant.db")
    acc_id = db.upsert_account("Classic", "classic_com", "me@firm.vn", {}, "")
    settings = AppSettings(my_emails=["me@firm.vn"], internal_domains=["firm.vn"], ai_scan_days=7)
    now_dt = datetime(2026, 12, 25, 15, 0, tzinfo=TZ_VN)

    c_main = db.upsert_customer("PIONEER", primary_domain="pioneer.example")
    c_fwd = db.upsert_customer("FORWARDER", primary_domain="fwd.example")

    # Old unanalyzed email (30 days old, ai_status='pending') MUST NOT trigger unreplied SLA alarm
    old_iso = (now_dt - timedelta(days=30)).isoformat(timespec="seconds")
    e_old = db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="old-1",
            connector_type="classic_com",
            store_id="s1",
            folder_id="f1",
            entry_id="eo1",
            internet_msg_id="",
            in_reply_to="",
            conversation_topic="Old FYI",
            subject="Old FYI",
            sender_name="P",
            sender_email="p@pioneer.example",
            to_recipients=[{"name": "Me", "email": "me@firm.vn"}],
            received_at_iso=old_iso,
        ),
        c_main,
        "inbound",
        True,
        normalize_thread_key("Old FYI", c_main),
    )
    recompute_thread_states_and_sla_tasks(db, settings, now_dt=now_dt)
    assert db.get_email(e_old)["reply_state"] != "unreplied"

    # Thread split across c_fwd (inbound question) and c_main (outbound reply), then merged!
    t_in = (now_dt - timedelta(hours=6)).isoformat(timespec="seconds")
    t_out = (now_dt - timedelta(hours=5)).isoformat(timespec="seconds")
    e_in = db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="merge-in",
            connector_type="classic_com",
            store_id="s1",
            folder_id="f1",
            entry_id="emi",
            internet_msg_id="",
            in_reply_to="",
            conversation_topic="Booking PO-77",
            subject="Booking PO-77",
            sender_name="Fwd",
            sender_email="op@fwd.example",
            to_recipients=[{"name": "Me", "email": "me@firm.vn"}],
            received_at_iso=t_in,
        ),
        c_fwd,
        "inbound",
        True,
        normalize_thread_key("Booking PO-77", c_fwd),
    )
    db.save_email_analysis(e_in, "analyzed", "Ask", "shipping_docs", "high", [], "", needs_user_reply=True)

    db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="merge-out",
            connector_type="classic_com",
            store_id="s1",
            folder_id="f2",
            entry_id="emo",
            internet_msg_id="",
            in_reply_to="",
            conversation_topic="Booking PO-77",
            subject="RE: Booking PO-77",
            sender_name="Me",
            sender_email="me@firm.vn",
            to_recipients=[{"name": "P", "email": "p@pioneer.example"}],
            received_at_iso=t_out,
        ),
        c_main,
        "outbound",
        False,
        normalize_thread_key("RE: Booking PO-77", c_main),
    )

    merge_customers(db, target_customer_id=c_main, source_customer_id=c_fwd)
    recompute_thread_states_and_sla_tasks(db, settings, now_dt=now_dt)
    assert db.get_email(e_in)["reply_state"] == "replied"


def test_important3_and_6_marketing_order_not_dropped_and_html_sanitizer_blocks_svg_style_tab_uri() -> None:
    rec_dt = datetime(2026, 12, 25, 10, 0, tzinfo=TZ_VN)
    order = analyze_email_offline(
        subject="Urgent quotation for our Q1 marketing campaign PO-2026-88",
        body_text="Please send quotation for 500 promotional speaker units before 16:00 tomorrow.",
        attachment_texts="",
        direction="inbound",
        received_at=rec_dt,
        sender_email="buyer@retail-client.com",
    )
    assert order.category != "fyi_newsletter"
    assert order.needs_user_reply is True
    assert len(order.tasks) == 1

    dirty_html = """
    <style>.meta { display: none !important; }</style>
    <svg onload="alert(1)"><script>alert(2)</script></svg>
    <a href="java&#x09;script:alert(3)">Tab JS</a>
    <img src="data:image/svg+xml;base64,PHN2Zz4=" srcset="javascript:alert(4)">
    <p>Safe text</p>
    """
    clean = sanitize_email_html(dirty_html)
    assert "<style" not in clean.lower()
    assert "<svg" not in clean.lower()
    assert "script:" not in clean.lower()
    assert "data:image/svg" not in clean.lower()
    assert "srcset" not in clean.lower()
    assert "Safe text" in clean
    assert sanitize_windows_filename("CON.tar.gz") == "_CON.tar.gz"


def test_important7_and_11_csrf_origin_guard_open_folder_dir_only_and_settings_whitelist(tmp_path: Path) -> None:
    save_settings(tmp_path, AppSettings(onboarding_completed=True))
    app = create_app(data_dir=tmp_path)
    client = TestClient(app)

    # Cross-origin POST from external website MUST be blocked with 403
    r_csrf = client.post("/api/profile/reset", headers={"Origin": "https://evil.example.com"})
    assert r_csrf.status_code == 403

    # open-folder MUST reject regular files (preventing arbitrary .exe/.bat execution via os.startfile)
    some_file = tmp_path / "script.bat"
    some_file.write_text("@echo off", encoding="utf-8")
    r_file = client.post("/api/desktop/open-folder", json={"path": str(some_file)})
    assert r_file.status_code == 400

    # PUT /api/settings MUST ignore method names like effective_ai_api_key
    r_set = client.put(
        "/api/settings",
        json={"effective_ai_api_key": "hacked", "detail_hydration_days": -50},
    )
    assert r_set.status_code == 200
    assert r_set.json()["settings"]["detail_hydration_days"] >= 1


def test_local_backup_directory_recursive_sync_keeps_files_in_place(tmp_path: Path) -> None:
    from email.message import EmailMessage

    backup_root = tmp_path / "D_Drive_Mail_Backup"
    sub1 = backup_root / "2025" / "Pioneer"
    sub2 = backup_root / "2026" / "Sony"
    sub1.mkdir(parents=True)
    sub2.mkdir(parents=True)

    for folder, subj, sender, att_name in [
        (sub1, "Old PO-2025-10", "ken@pioneer-arch.co.jp", "Spec_2025.txt"),
        (sub2, "Archived PO-2026-20", "aya@sony-arch.co.jp", "Spec_2026.txt"),
    ]:
        msg = EmailMessage()
        msg["Subject"] = subj
        msg["From"] = sender
        msg["To"] = "me@firm.vn"
        msg["Date"] = "Mon, 10 Nov 2025 09:00:00 +0700"
        msg.set_content(f"Archived local mail for {subj}")
        msg.add_attachment(b"ARCHIVE_ATTACHMENT_DATA", maintype="text", subtype="plain", filename=att_name)
        (folder / f"{att_name}.eml").write_bytes(msg.as_bytes())

    app_data = tmp_path / "app_data"
    save_settings(app_data, AppSettings(onboarding_completed=True, my_emails=["me@firm.vn"], internal_domains=["firm.vn"]))
    app = create_app(data_dir=app_data)
    client = TestClient(app)

    r_sync = client.post("/api/import/local-folder", json={"folder_path": str(backup_root)})
    assert r_sync.status_code == 200
    body = r_sync.json()
    assert body["ok"] is True
    assert body["imported_count"] == 2
    assert body["skipped_existing"] == 0

    # Re-scanning same backup directory skips already-indexed files
    r_sync2 = client.post("/api/import/local-folder", json={"folder_path": str(backup_root)})
    assert r_sync2.json()["imported_count"] == 0
    assert r_sync2.json()["skipped_existing"] == 2

    # In-place reference: did NOT duplicate files into app_data/imported_mails, yet manual download still works!
    assert not (app_data / "imported_mails").exists() or list((app_data / "imported_mails").iterdir()) == []
    atts = client.get("/api/attachments").json()["attachments"]
    assert len(atts) == 2

    dl_out = tmp_path / "DownloadedFromLocalBackup"
    r_dl = client.post(
        "/api/attachments/download",
        json={"attachment_ids": [atts[0]["id"]], "target_dir": str(dl_out), "organize_by_customer": False},
    )
    assert r_dl.json()["ok"] is True
    assert len(r_dl.json()["saved_files"]) == 1
    assert Path(r_dl.json()["saved_files"][0]).read_bytes() == b"ARCHIVE_ATTACHMENT_DATA"

    # Vietnamese Unicode Desktop shortcut ('ợ') must save without WshShortcut ANSI mangling
    from outlook_assistant.desktop_shell import create_desktop_shortcut

    fake_desktop = tmp_path / "DesktopTest"
    lnk = create_desktop_shortcut(
        target_path=Path(__file__).resolve(),
        shortcut_name="Trợ Lý Outlook AI.lnk",
        desktop_dir_override=fake_desktop,
    )
    assert lnk.is_file()
    assert lnk.name == "Trợ Lý Outlook AI.lnk"


def test_persistent_sta_com_runner_retries_busy_and_times_out_cleanly_without_subprocess(monkeypatch) -> None:
    import time
    import outlook_assistant.connectors.classic_com as cmod

    attempts = {"n": 0}

    def fake_in_proc(cmd: str, payload: dict) -> dict:
        if cmd == "flaky_busy":
            attempts["n"] += 1
            if attempts["n"] < 3:
                raise RuntimeError("(-2147418111, 'Call was rejected by callee.')")
            return {"ok": True, "recovered": True}
        if cmd == "hang_forever":
            time.sleep(2.0)
            return {"ok": True}
        return {"ok": True}

    monkeypatch.setattr(cmod, "execute_com_operation_in_process", fake_in_proc)
    runner = cmod.PersistentStaComRunner()
    try:
        res = runner("flaky_busy", {}, 5.0)
        assert res["ok"] is True and res["recovered"] is True
        assert attempts["n"] == 3

        t0 = time.perf_counter()
        try:
            runner("hang_forever", {}, 0.25)
            assert False, "Expected TimeoutError"
        except TimeoutError as exc:
            elapsed = time.perf_counter() - t0
            assert elapsed < 1.0
            assert "Outlook" in str(exc)
    finally:
        runner.shutdown()


def test_onboarding_auto_selects_inbox_and_sent_when_user_skips_step2(tmp_path: Path, monkeypatch) -> None:
    from outlook_assistant.models import MailFolderInfo
    import outlook_assistant.webapp.app as app_mod

    class StubClassic:
        def list_mail_folders(self):
            return [
                MailFolderInfo("s1", "Work", "f_in", "Work / Inbox", "inbox", 120),
                MailFolderInfo("s1", "Work", "f_sent", "Work / Sent", "sent", 35),
                MailFolderInfo("s2", "Archives", "f_arch", "Archives", "archive", 800),
            ]

    monkeypatch.setattr(app_mod, "ClassicOutlookComConnector", StubClassic)
    app = create_app(data_dir=tmp_path)
    client = TestClient(app)

    r = client.post(
        "/api/onboarding/complete",
        json={
            "connector_type": "classic_com",
            "my_emails": ["sales@firm.vn"],
            "internal_domains": ["firm.vn"],
            "ai_provider": "offline",
            "selected_folders": [],
        },
    )
    assert r.status_code == 200
    monitored = app.state.db.list_monitored_folders(only_enabled=True)
    assert {m["folder_id"] for m in monitored} == {"f_in", "f_sent"}


def test_test_connection_never_touches_oom_guarded_account_smtp_address(monkeypatch) -> None:
    import outlook_assistant.connectors.classic_com as cmod

    class GuardedAccount:
        DisplayName = "user@corp-test.com.vn"

        @property
        def SmtpAddress(self):
            raise RuntimeError("OOM Guard modal triggered on Account.SmtpAddress!")

    class FakeCollection:
        def __init__(self, items):
            self._items = items
            self.Count = len(items)

        def Item(self, idx):
            return self._items[idx - 1]

    class FakeStore:
        DisplayName = "Archives"
        StoreID = "st-arch"

    class FakeNamespace:
        Accounts = FakeCollection([GuardedAccount()])
        Stores = FakeCollection([FakeStore()])

    class FakeOutlook:
        Version = "16.0.0.20326"

    monkeypatch.setattr(cmod, "_get_outlook_app_and_ns", lambda: (FakeOutlook(), FakeNamespace()))
    res = cmod.execute_com_operation_in_process("test_connection", {})
    assert res["ok"] is True
    assert res["detected_emails"] == ["user@corp-test.com.vn"]
    assert res["detected_domains"] == ["corp-test.com.vn"]


def test_tabbed_detail_layout_and_customer_sla_mute_and_internal_migration(tmp_path: Path) -> None:
    import sqlite3

    # Simulate an existing pre-upgrade assistant.db whose customers table lacks ignore_sla
    # AND has an already-cached greeting-only summary ("晚上好 !") from before the upgrade
    legacy_db_path = tmp_path / "assistant.db"
    LegacyDb = Database(legacy_db_path)
    acc0 = LegacyDb.upsert_account("Classic", "classic_com", "sales@firm.com.vn", {}, "")
    e_greet = LegacyDb.upsert_email_header(
        acc0,
        RawMailHeader(
            message_uid="legacy-greet-1",
            connector_type="classic_com",
            store_id="s1",
            folder_id="f1",
            entry_id="eg1",
            internet_msg_id="",
            in_reply_to="",
            conversation_topic="TYF2068-A/VI",
            subject="回复: (16.Dec.2026) - TYF2068-A/VI",
            sender_name="Lulu",
            sender_email="lulu@firm.com.cn",
            to_recipients=[{"name": "Sales", "email": "sales@firm.com.vn"}],
            received_at_iso="2026-12-25T12:07:00Z",
            preview_text="晚上好 ! Please see updated container ETD Dec 28.",
        ),
        None,
        "inbound",
        True,
        "cust:0:tyf2068",
    )
    with LegacyDb._lock:
        LegacyDb._conn.execute(
            "UPDATE emails SET body_text = ?, ai_summary = ? WHERE id = ?",
            ("晚上好 !\nPlease see updated container ETD Dec 28.", "晚上好 !", e_greet),
        )
        LegacyDb._conn.commit()
    LegacyDb.close()

    # Drop ignore_sla column via table rebuild to simulate pre-migration schema simultaneously
    raw_conn = sqlite3.connect(str(legacy_db_path))
    raw_conn.executescript(
        """
        DROP TABLE customers;
        CREATE TABLE customers (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            display_name TEXT NOT NULL,
            primary_domain TEXT NOT NULL DEFAULT '',
            is_vip INTEGER NOT NULL DEFAULT 0,
            sla_reply_hours REAL NOT NULL DEFAULT 0,
            notes TEXT NOT NULL DEFAULT '',
            color_tag TEXT NOT NULL DEFAULT '#0D9488',
            created_at TEXT NOT NULL
        );
        """
    )
    raw_conn.commit()
    raw_conn.close()

    save_settings(
        tmp_path,
        AppSettings(onboarding_completed=True, my_emails=["sales@firm.com.vn"], internal_domains=["firm.com.vn"]),
    )
    app = create_app(data_dir=tmp_path)
    client = TestClient(app)

    repaired_mail = app.state.db.get_email(e_greet)
    assert "晚上好" not in repaired_mail["ai_summary"]
    assert "updated container ETD Dec 28" in repaired_mail["ai_summary"]

    # UI must include non-scrolling segmented tabs in Right Detail Pane + customer context bar
    html_txt = client.get("/").text
    assert 'data-detail-tab="mail"' in html_txt
    assert 'data-detail-tab="files"' in html_txt
    assert 'data-detail-tab="work"' in html_txt
    assert 'id="customerContextBar"' in html_txt

    # Chinese greeting ("晚上好 !") must be skipped in offline summary, and "回复:" stripped in thread keys
    from outlook_assistant.followup_tracker import strip_subject_prefixes

    assert strip_subject_prefixes("回复: 回复： (16.Dec.2026) - TYF2068-A/VI") == "(16.Dec.2026) - TYF2068-A/VI"
    cn_res = analyze_email_offline(
        subject="回复: (16.Dec.2026) - TYF2068-A/VI",
        body_text="晚上好 !\nPlease check the updated container packing list for TYF2068-A/VI tomorrow.",
        attachment_texts="",
        direction="inbound",
        received_at=datetime(2026, 12, 25, 19, 7, tzinfo=TZ_VN),
        sender_email="lulu@firm.com.cn",
    )
    assert "晚上好" not in cn_res.summary
    assert "container packing list" in cn_res.summary

    db: Database = app.state.db
    acc_id = db.upsert_account("Classic", "classic_com", "sales@firm.com.vn", {}, "")
    c_einv = db.upsert_customer("EINVOICE", primary_domain="einvoice-auto.vn")
    c_client = db.upsert_customer("FOSTER", primary_domain="foster.example.com")
    c_sister = db.upsert_customer("FIRM CHINA", primary_domain="firm.com.cn")

    old_rec = "2026-12-25T01:00:00Z"
    e1 = db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="einv-1",
            connector_type="classic_com",
            store_id="s1",
            folder_id="f1",
            entry_id="ee1",
            internet_msg_id="",
            in_reply_to="",
            conversation_topic="Hóa đơn điện tử #123",
            subject="Hóa đơn điện tử #123",
            sender_name="E-Invoice",
            sender_email="notify@einvoice-auto.vn",
            to_recipients=[{"name": "Sales", "email": "sales@firm.com.vn"}],
            received_at_iso=old_rec,
        ),
        c_einv,
        "inbound",
        True,
        normalize_thread_key("Hóa đơn điện tử #123", c_einv),
    )
    db.save_email_analysis(e1, "analyzed", "Hóa đơn", "shipping_docs", "normal", [], "", needs_user_reply=True)

    e_foster = db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="fos-1",
            connector_type="classic_com",
            store_id="s1",
            folder_id="f1",
            entry_id="ef1",
            internet_msg_id="",
            in_reply_to="",
            conversation_topic="Foster order",
            subject="Foster order",
            sender_name="Buyer",
            sender_email="buyer@foster.example.com",
            to_recipients=[{"name": "Sales", "email": "sales@firm.com.vn"}],
            received_at_iso=old_rec,
        ),
        c_client,
        "inbound",
        True,
        normalize_thread_key("Foster order", c_client),
    )
    db.save_email_analysis(e_foster, "analyzed", "Đơn Foster", "quotation_order", "normal", [], "", needs_user_reply=True)

    e2 = db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="sis-1",
            connector_type="classic_com",
            store_id="s1",
            folder_id="f1",
            entry_id="es1",
            internet_msg_id="",
            in_reply_to="",
            conversation_topic="Internal schedule",
            subject="Internal schedule",
            sender_name="Lulu",
            sender_email="lulu@firm.com.cn",
            to_recipients=[{"name": "Sales", "email": "sales@firm.com.vn"}],
            received_at_iso=old_rec,
        ),
        c_sister,
        "inbound",
        True,
        normalize_thread_key("Internal schedule", c_sister),
    )
    db.save_email_analysis(e2, "analyzed", "Lịch nội bộ", "customer_request", "normal", [], "", needs_user_reply=True)

    recompute_thread_states_and_sla_tasks(db, AppSettings(my_emails=["sales@firm.com.vn"]))
    assert db.get_email(e1)["reply_state"] == "unreplied"
    assert db.get_email(e_foster)["reply_state"] == "unreplied"

    # 1. One-click mark all replied for FOSTER clears current unreplied alarm
    r_rep = client.post(f"/api/customers/{c_client}/mark-all-replied")
    assert r_rep.status_code == 200
    assert db.get_email(e_foster)["reply_state"] == "replied"

    # 2. Mute SLA on EINVOICE -> clears unreplied and prevents future recompute from re-raising unreplied alarms
    r_mute = client.put(f"/api/customers/{c_einv}", json={"ignore_sla": True})
    assert r_mute.status_code == 200
    recompute_thread_states_and_sla_tasks(db, AppSettings(my_emails=["sales@firm.com.vn"]))
    assert db.get_email(e1)["reply_state"] != "unreplied"

    # 3. Move sister company domain (firm.com.cn) to internal -> adds to internal_domains & reclassifies emails
    r_int = client.post(f"/api/customers/{c_sister}/move-to-internal")
    assert r_int.status_code == 200
    assert db.get_email(e2)["direction"] == "internal"
    assert db.get_email(e2)["customer_id"] is None
    assert "firm.com.cn" in client.get("/api/settings").json()["settings"]["internal_domains"]


def test_no_orphan_sla_tasks_einvoice_bot_filtered_and_past_quoted_dates_ignored(tmp_path: Path) -> None:
    # 1. Automated E-Invoice delivery email must NOT trigger needs_user_reply or tasks
    rec_dt = datetime(2026, 12, 24, 9, 51, tzinfo=TZ_VN)
    einv_res = analyze_email_offline(
        subject="Hóa đơn điện tử số 1369 được gửi từ CÔNG TY TNHH VONMAX INDUSTRIAL VIỆT NAM - MST: 2300889",
        body_text="Kính gửi Quý khách hàng, Quý khách vui lòng kiểm tra và tra cứu hóa đơn điện tử đính kèm.",
        attachment_texts="",
        direction="inbound",
        received_at=rec_dt,
        sender_email="einvoice@amazonses.com",
    )
    assert einv_res.category == "fyi_newsletter"
    assert einv_res.needs_user_reply is False
    assert einv_res.tasks == []

    # 2. Quoted history dates in the past (2026-12-02 on an email received 2026-12-21) must NOT create a past due_at
    rec_dec21 = datetime(2026, 12, 21, 8, 0, tzinfo=TZ_VN)
    booking_res = analyze_email_offline(
        subject="RE: Booking request",
        body_text=(
            "Please send updated booking confirmation.\n\n"
            "-----Original Message-----\n"
            "From: Buyer\n"
            "Sent: 2026-12-02 18:02\n"
            "Please check 02 Dec 2026 schedule."
        ),
        attachment_texts="",
        direction="inbound",
        received_at=rec_dec21,
        sender_email="buyer@client.example.com",
    )
    assert len(booking_res.tasks) == 1
    extracted_due = datetime.fromisoformat(booking_res.tasks[0].due_at_iso)
    assert extracted_due >= rec_dec21

    # 3. Orphaned reply_sla tasks & auto-todo tasks on already-replied threads must auto-complete
    db = Database(tmp_path / "clean_tasks.db")
    acc_id = db.upsert_account("Classic", "classic_com", "sales@firm.vn", {}, "")
    cid = db.upsert_customer("CLIENT A", primary_domain="clienta.com")

    e_in = db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="thread-in-1",
            connector_type="classic_com",
            store_id="s1",
            folder_id="f1",
            entry_id="ei1",
            internet_msg_id="",
            in_reply_to="",
            conversation_topic="Order A1",
            subject="Order A1",
            sender_name="Buyer",
            sender_email="b@clienta.com",
            to_recipients=[{"name": "Sales", "email": "sales@firm.vn"}],
            received_at_iso="2026-12-23T02:00:00Z",
        ),
        cid,
        "inbound",
        True,
        normalize_thread_key("Order A1", cid),
    )
    db.save_email_analysis(e_in, "analyzed", "Order A1", "quotation_order", "normal", [], "", needs_user_reply=True)
    t_auto_todo = db.upsert_auto_task(
        email_id=e_in,
        customer_id=cid,
        title="Xử lý yêu cầu: Order A1",
        task_type="todo",
        priority="normal",
        due_at="2026-12-23T06:00:00Z",
        remind_at="2026-12-23T05:30:00Z",
        source="offline_rule",
    )
    t_manual = db.create_task(
        title="Việc ghi chú tay cần giữ lại",
        task_type="todo",
        email_id=e_in,
        customer_id=cid,
        source="manual",
    )

    # Also simulate an orphaned reply_sla task on an internal/old email whose reply_state != 'unreplied'
    e_old = db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="old-cc-1",
            connector_type="classic_com",
            store_id="s1",
            folder_id="f1",
            entry_id="eo1",
            internet_msg_id="",
            in_reply_to="",
            conversation_topic="Old FYI",
            subject="Old FYI",
            sender_name="Other",
            sender_email="o@clienta.com",
            to_recipients=[{"name": "Boss", "email": "boss@firm.vn"}],
            cc_recipients=[{"name": "Sales", "email": "sales@firm.vn"}],
            received_at_iso="2026-11-01T02:00:00Z",
        ),
        cid,
        "inbound",
        False,
        normalize_thread_key("Old FYI", cid),
    )
    t_orphan_sla = db.upsert_auto_task(
        email_id=e_old,
        customer_id=cid,
        title="Chưa phản hồi khách: Old FYI",
        task_type="reply_sla",
        priority="high",
        due_at="2026-11-01T06:00:00Z",
        remind_at="2026-11-01T06:00:00Z",
        source="sla_tracker",
    )

    # User replies to Order A1
    db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="thread-out-2",
            connector_type="classic_com",
            store_id="s1",
            folder_id="f2",
            entry_id="eo2",
            internet_msg_id="",
            in_reply_to="",
            conversation_topic="Order A1",
            subject="RE: Order A1",
            sender_name="Sales",
            sender_email="sales@firm.vn",
            to_recipients=[{"name": "Buyer", "email": "b@clienta.com"}],
            received_at_iso="2026-12-23T03:00:00Z",
        ),
        cid,
        "outbound",
        False,
        normalize_thread_key("RE: Order A1", cid),
    )

    recompute_thread_states_and_sla_tasks(
        db,
        AppSettings(my_emails=["sales@firm.vn"]),
        now_dt=datetime(2026, 12, 25, 10, 0, tzinfo=TZ_VN),
    )
    assert db.get_task(t_orphan_sla)["status"] == "completed"
    assert db.get_task(t_auto_todo)["status"] == "completed"
    assert db.get_task(t_manual)["status"] == "pending"
    db.close()


def test_no_continuous_oom_prompts_imap_autodiscover_and_seamless_switch(tmp_path: Path, monkeypatch) -> None:
    from outlook_assistant.config import load_settings
    import outlook_assistant.connectors.classic_com as cmod
    import outlook_assistant.webapp.app as app_mod

    # 1. Default unguarded GetTable fast-check: when top EntryIDs are already known, Columns.Add is NEVER called!
    columns_add_calls = {"count": 0}

    class FakeColumns:
        def __init__(self):
            self._cols = ["EntryID", "Subject", "CreationTime", "LastModificationTime", "MessageClass"]

        @property
        def Count(self):
            return len(self._cols)

        def Item(self, idx):
            class _Col:
                Name = self._cols[idx - 1]
            return _Col()

        def RemoveAll(self):
            self._cols = []

        def Add(self, name):
            columns_add_calls["count"] += 1
            self._cols.append(name)

    class FakeRow:
        def __init__(self, vals):
            self._vals = vals

        def GetValues(self):
            return self._vals

    class FakeTable:
        def __init__(self, rows):
            self._rows = list(rows)
            self._idx = 0
            self.Columns = FakeColumns()

        @property
        def EndOfTable(self):
            return self._idx >= len(self._rows)

        def GetNextRow(self):
            r = FakeRow(self._rows[self._idx])
            self._idx += 1
            return r

        def Sort(self, *_args):
            pass

    class FakeFolder:
        def GetTable(self):
            return FakeTable([("entry-already-synced", "PO-100", datetime(2026, 12, 26, 8, 0), datetime(2026, 12, 26, 8, 0), "IPM.Note")])

    class FakeNs:
        def GetFolderFromID(self, *_args):
            return FakeFolder()

    monkeypatch.setattr(cmod, "_get_outlook_app_and_ns", lambda: (object(), FakeNs()))
    fast_res = cmod.execute_com_operation_in_process(
        "fetch_headers",
        {"store_id": "s1", "folder_id": "f1", "since_iso": "2026-12-26T00:00:00Z", "known_entry_ids": ["entry-already-synced"]},
    )
    assert fast_res["ok"] is True
    assert fast_res["headers"] == []
    assert columns_add_calls["count"] == 0

    # 2. First OOM guard timeout immediately trips no-popup guard & blocks click-hydration from nagging user again
    save_settings(tmp_path, AppSettings(onboarding_completed=True, my_emails=["sales3@vonmax.com.vn"]))
    app = create_app(data_dir=tmp_path)
    client = TestClient(app)
    db: Database = app.state.db

    acc_com = db.upsert_account("Outlook Classic", "classic_com", "sales3@vonmax.com.vn", {}, "")
    db.upsert_monitored_folder(acc_com, "classic_com", "s1", "Work", "f_in", "Work / Inbox", "inbox", True)
    eid = db.upsert_email_header(
        acc_com,
        RawMailHeader(
            message_uid="com:<shared-msgid-999@vonmax.com.vn>",
            connector_type="classic_com",
            store_id="s1",
            folder_id="f_in",
            entry_id="entry-1",
            internet_msg_id="<shared-msgid-999@vonmax.com.vn>",
            in_reply_to="",
            conversation_topic="Shipment 999",
            subject="Shipment 999",
            sender_name="Buyer",
            sender_email="buyer@client.com",
            to_recipients=[{"name": "Sales", "email": "sales3@vonmax.com.vn"}],
            received_at_iso="2026-12-26T01:00:00Z",
            preview_text="Preview text without popup",
        ),
        None,
        "inbound",
        True,
        "cust:0:shipment 999",
    )

    detail_calls = {"count": 0}

    def fake_oom_blocked_rpc(cmd: str, payload: dict, timeout: float) -> dict:
        if cmd == "fetch_detail":
            detail_calls["count"] += 1
            raise TimeoutError("Outlook modal blocked")
        return {"ok": True}

    app.state.sync_service._classic_com._rpc = fake_oom_blocked_rpc

    # First click hits timeout ONCE -> persists classic_com_no_popup_mode=True
    r1 = client.get(f"/api/emails/{eid}?hydrate=true")
    assert r1.status_code == 200
    assert detail_calls["count"] == 1
    assert load_settings(tmp_path).classic_com_no_popup_mode is True

    # Subsequent clicks on preview_only emails MUST NOT call fetch_detail again (zero repeated popups!)
    eid2 = db.upsert_email_header(
        acc_com,
        RawMailHeader(
            message_uid="com:<shared-msgid-1000@vonmax.com.vn>",
            connector_type="classic_com",
            store_id="s1",
            folder_id="f_in",
            entry_id="entry-2",
            internet_msg_id="<shared-msgid-1000@vonmax.com.vn>",
            in_reply_to="",
            conversation_topic="Shipment 1000",
            subject="Shipment 1000",
            sender_name="Buyer",
            sender_email="buyer@client.com",
            to_recipients=[{"name": "Sales", "email": "sales3@vonmax.com.vn"}],
            received_at_iso="2026-12-26T01:05:00Z",
            preview_text="Second preview without popup",
        ),
        None,
        "inbound",
        True,
        "cust:0:shipment 1000",
    )
    r2 = client.get(f"/api/emails/{eid2}?hydrate=true")
    assert r2.status_code == 200
    assert detail_calls["count"] == 1  # Still 1! Zero extra COM detail calls!

    # 3. Auto-discover IMAP endpoint & seamless switch from classic_com to imap_direct without duplicating emails
    monkeypatch.setattr(
        app_mod,
        "discover_imap_settings",
        lambda email_hint="": {
            "ok": True,
            "email_address": email_hint or "sales3@vonmax.com.vn",
            "host": "mail.vonmax.com.vn",
            "port": 993,
            "use_ssl": True,
            "source": "outlook_profile",
        },
    )
    r_disc = client.post("/api/connectors/discover-imap", json={})
    assert r_disc.status_code == 200
    assert r_disc.json()["host"] == "mail.vonmax.com.vn"

    r_switch = client.post(
        "/api/onboarding/complete",
        json={
            "connector_type": "imap_direct",
            "host": "mail.vonmax.com.vn",
            "port": 993,
            "email_address": "sales3@vonmax.com.vn",
            "password": "secret-app-password",
            "selected_folders": [
                {
                    "store_id": "sales3@vonmax.com.vn",
                    "store_name": "sales3@vonmax.com.vn",
                    "folder_id": "INBOX",
                    "folder_path": "sales3@vonmax.com.vn / INBOX",
                    "folder_role": "inbox",
                }
            ],
            "my_emails": ["sales3@vonmax.com.vn"],
            "internal_domains": ["vonmax.com.vn"],
            "run_initial_sync": False,
        },
    )
    assert r_switch.status_code == 200
    imap_acc_id = r_switch.json()["account_id"]

    # Old classic_com account must now be disabled so background COM sync never runs again!
    enabled_accs = db.list_accounts(only_enabled=True)
    assert [a["connector_type"] for a in enabled_accs] == ["imap_direct"]

    # Syncing the same email via IMAP (same internet_msg_id) upgrades the existing row in-place without duplicates!
    eid_after = db.upsert_email_header(
        imap_acc_id,
        RawMailHeader(
            message_uid="imap:sales3@vonmax.com.vn:INBOX:501",
            connector_type="imap_direct",
            store_id="sales3@vonmax.com.vn",
            folder_id="INBOX",
            entry_id="501",
            internet_msg_id="<shared-msgid-999@vonmax.com.vn>",
            in_reply_to="",
            conversation_topic="Shipment 999",
            subject="Shipment 999",
            sender_name="Buyer",
            sender_email="buyer@client.com",
            to_recipients=[{"name": "Sales", "email": "sales3@vonmax.com.vn"}],
            received_at_iso="2026-12-26T01:00:00Z",
        ),
        None,
        "inbound",
        True,
        "cust:0:shipment 999",
    )
    assert eid_after == eid
    assert db.get_email(eid)["connector_type"] == "imap_direct"
    assert db.get_email(eid)["entry_id"] == "501"


def test_thread_view_groups_same_subject_across_replies_and_internal_forwards(tmp_path: Path) -> None:
    import sqlite3

    # Simulate an existing assistant.db whose emails table was created BEFORE subject_base / user_handled existed
    legacy_db = tmp_path / "assistant.db"
    raw = sqlite3.connect(str(legacy_db))
    raw.execute(
        """
        CREATE TABLE emails (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            account_id INTEGER NOT NULL,
            message_uid TEXT NOT NULL UNIQUE,
            connector_type TEXT NOT NULL,
            store_id TEXT NOT NULL DEFAULT '',
            folder_id TEXT NOT NULL DEFAULT '',
            entry_id TEXT NOT NULL DEFAULT '',
            internet_msg_id TEXT NOT NULL DEFAULT '',
            in_reply_to TEXT NOT NULL DEFAULT '',
            thread_key TEXT NOT NULL DEFAULT '',
            customer_id INTEGER,
            direction TEXT NOT NULL DEFAULT 'inbound',
            is_direct_to_me INTEGER NOT NULL DEFAULT 1,
            subject TEXT NOT NULL DEFAULT '',
            sender_name TEXT NOT NULL DEFAULT '',
            sender_email TEXT NOT NULL DEFAULT '',
            recipients_json TEXT NOT NULL DEFAULT '{}',
            received_at TEXT NOT NULL DEFAULT '',
            is_unread INTEGER NOT NULL DEFAULT 0,
            importance INTEGER NOT NULL DEFAULT 1,
            has_attachments INTEGER NOT NULL DEFAULT 0,
            real_attachment_count INTEGER NOT NULL DEFAULT 0,
            preview_text TEXT NOT NULL DEFAULT '',
            body_text TEXT NOT NULL DEFAULT '',
            body_html TEXT NOT NULL DEFAULT '',
            body_status TEXT NOT NULL DEFAULT 'preview_only',
            ai_status TEXT NOT NULL DEFAULT 'pending',
            ai_summary TEXT NOT NULL DEFAULT '',
            ai_category TEXT NOT NULL DEFAULT '',
            ai_priority TEXT NOT NULL DEFAULT 'normal',
            needs_user_reply INTEGER NOT NULL DEFAULT 0,
            expects_their_reply INTEGER NOT NULL DEFAULT 0,
            extracted_refs_json TEXT NOT NULL DEFAULT '[]',
            suggested_reply TEXT NOT NULL DEFAULT '',
            reply_state TEXT NOT NULL DEFAULT 'none',
            raw_meta_json TEXT NOT NULL DEFAULT '{}'
        );
        """
    )
    raw.commit()
    raw.close()

    save_settings(
        tmp_path,
        AppSettings(onboarding_completed=True, my_emails=["sales@firm.vn"], internal_domains=["firm.vn"]),
    )
    app = create_app(data_dir=tmp_path)
    client = TestClient(app)

    html_txt = client.get("/").text
    assert 'data-detail-tab="thread"' in html_txt
    assert 'id="threadTimelineBar"' in html_txt

    db: Database = app.state.db
    acc_id = db.upsert_account("Classic", "classic_com", "sales@firm.vn", {}, "")
    c_cust = db.upsert_customer("ESTECVINA", primary_domain="estec.example.com")

    e1 = db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="th-1",
            connector_type="classic_com",
            store_id="s1",
            folder_id="f_in",
            entry_id="e1",
            internet_msg_id="<m1@estec.example.com>",
            in_reply_to="",
            conversation_topic="Booking PO-2026-777 schedule",
            subject="Booking PO-2026-777 schedule",
            sender_name="Estec Buyer",
            sender_email="buyer@estec.example.com",
            to_recipients=[{"name": "Sales", "email": "sales@firm.vn"}],
            received_at_iso="2026-12-20T02:00:00Z",
            preview_text="Initial booking request",
        ),
        c_cust,
        "inbound",
        True,
        normalize_thread_key("Booking PO-2026-777 schedule", c_cust),
    )

    # Internal forward has customer_id=None and direction='internal', yet shares the exact same normalized subject
    e2 = db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="th-2",
            connector_type="classic_com",
            store_id="s1",
            folder_id="f_sent",
            entry_id="e2",
            internet_msg_id="<m2@firm.vn>",
            in_reply_to="<m1@estec.example.com>",
            conversation_topic="Booking PO-2026-777 schedule",
            subject="FW: Booking PO-2026-777 schedule",
            sender_name="Sales",
            sender_email="sales@firm.vn",
            to_recipients=[{"name": "Warehouse", "email": "wh@firm.vn"}],
            received_at_iso="2026-12-21T04:00:00Z",
            preview_text="Forwarding to warehouse team",
        ),
        None,
        "internal",
        False,
        normalize_thread_key("FW: Booking PO-2026-777 schedule", None),
    )

    e3 = db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="th-3",
            connector_type="classic_com",
            store_id="s1",
            folder_id="f_in",
            entry_id="e3",
            internet_msg_id="<m3@estec.example.com>",
            in_reply_to="<m2@firm.vn>",
            conversation_topic="Booking PO-2026-777 schedule",
            subject="回复: RE: Booking PO-2026-777 schedule",
            sender_name="Estec Buyer",
            sender_email="buyer@estec.example.com",
            to_recipients=[{"name": "Sales", "email": "sales@firm.vn"}],
            received_at_iso="2026-12-25T08:00:00Z",
            preview_text="Updated ETD confirmation",
        ),
        c_cust,
        "inbound",
        True,
        normalize_thread_key("回复: RE: Booking PO-2026-777 schedule", c_cust),
    )

    # Grouped list collapses the 3 messages into 1 latest thread representative with thread_count=3
    grouped = client.get("/api/emails?view=all&group_threads=true").json()["emails"]
    assert len(grouped) == 1
    assert grouped[0]["id"] == e3
    assert grouped[0]["thread_count"] == 3

    # Ungrouped list still returns all 3 individual emails when requested
    ungrouped = client.get("/api/emails?view=all&group_threads=false").json()["emails"]
    assert len(ungrouped) == 3

    # Opening any email in the thread returns all 3 chronological thread_emails (oldest -> newest)
    detail_res = client.get(f"/api/emails/{e3}?hydrate=false").json()["email"]
    assert [m["id"] for m in detail_res["thread_emails"]] == [e1, e2, e3]


def test_completing_task_permanently_suppresses_resurrection_across_sync_sla_and_reanalyze(tmp_path: Path) -> None:
    save_settings(
        tmp_path,
        AppSettings(onboarding_completed=True, my_emails=["sales@firm.vn"], internal_domains=["firm.vn"]),
    )
    app = create_app(data_dir=tmp_path)
    client = TestClient(app)
    db: Database = app.state.db

    acc_id = db.upsert_account("File", "file_import", "sales@firm.vn", {}, "")
    c_cust = db.upsert_customer("PIONEER", primary_domain="pioneer.example.com")

    e1 = db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="done-lock-1",
            connector_type="file_import",
            store_id="",
            folder_id="",
            entry_id="",
            internet_msg_id="<done1@pioneer.example.com>",
            in_reply_to="",
            conversation_topic="Urgent quotation PO-555",
            subject="Urgent quotation PO-555",
            sender_name="Buyer",
            sender_email="buyer@pioneer.example.com",
            to_recipients=[{"name": "Sales", "email": "sales@firm.vn"}],
            received_at_iso="2026-12-23T02:00:00Z",
            preview_text="Please send quotation for PO-555 asap.",
        ),
        c_cust,
        "inbound",
        True,
        normalize_thread_key("Urgent quotation PO-555", c_cust),
    )
    with db._lock:
        db._conn.execute(
            "UPDATE emails SET body_text = 'Please send quotation for PO-555 asap.', body_status = 'hydrated' WHERE id = ?",
            (e1,),
        )
        db._conn.commit()

    # Run initial analysis + SLA tracker -> creates both offline todo task and reply_sla task, plus active reminder
    client.post("/api/emails/analyze", json={"email_ids": [e1]})
    recompute_thread_states_and_sla_tasks(
        db,
        AppSettings(my_emails=["sales@firm.vn"]),
        now_dt=datetime(2026, 12, 25, 15, 0, tzinfo=TZ_VN),
    )
    app.state.scheduler.check_once(now_dt=datetime(2026, 12, 25, 15, 5, tzinfo=TZ_VN))

    open_before = client.get("/api/tasks?status=open").json()["tasks"]
    assert len(open_before) >= 1
    assert len(client.get("/api/emails?view=unreplied").json()["emails"]) == 1
    assert len(client.get("/api/reminders/active").json()["items"]) >= 1

    # User clicks "Đã xong" on ONE task of that email -> whole email's pending work & SLA alarm are permanently done!
    first_tid = open_before[0]["id"]
    r_done = client.post(f"/api/tasks/{first_tid}/complete")
    assert r_done.status_code == 200

    assert client.get("/api/tasks?status=open").json()["tasks"] == []
    assert client.get("/api/emails?view=unreplied").json()["emails"] == []
    assert client.get("/api/reminders/active").json()["items"] == []

    # Re-running SLA tracker, re-analyzing the email, and ticking ReminderScheduler MUST NOT resurrect any task!
    recompute_thread_states_and_sla_tasks(
        db,
        AppSettings(my_emails=["sales@firm.vn"]),
        now_dt=datetime(2026, 12, 26, 10, 0, tzinfo=TZ_VN),
    )
    client.post("/api/emails/analyze", json={"email_ids": [e1]})
    app.state.scheduler.check_once(now_dt=datetime(2026, 12, 26, 10, 5, tzinfo=TZ_VN))

    assert client.get("/api/tasks?status=open").json()["tasks"] == []
    assert client.get("/api/emails?view=unreplied").json()["emails"] == []
    assert client.get("/api/reminders/active").json()["items"] == []

    # However, if a BRAND NEW email arrives later in the same thread, the new email still creates a fresh task!
    e2_received_iso = max(
        datetime(2026, 12, 26, 3, 0, tzinfo=timezone.utc),
        datetime.now(timezone.utc) - timedelta(minutes=30),
    ).strftime("%Y-%m-%dT%H:%M:%SZ")
    e2 = db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="done-lock-2",
            connector_type="file_import",
            store_id="",
            folder_id="",
            entry_id="",
            internet_msg_id="<done2@pioneer.example.com>",
            in_reply_to="<done1@pioneer.example.com>",
            conversation_topic="Urgent quotation PO-555",
            subject="RE: Urgent quotation PO-555",
            sender_name="Buyer",
            sender_email="buyer@pioneer.example.com",
            to_recipients=[{"name": "Sales", "email": "sales@firm.vn"}],
            received_at_iso=e2_received_iso,
            preview_text="Could you also revise quantity to 1,000 pcs?",
        ),
        c_cust,
        "inbound",
        True,
        normalize_thread_key("RE: Urgent quotation PO-555", c_cust),
    )
    client.post("/api/emails/analyze", json={"email_ids": [e2]})
    open_new = client.get("/api/tasks?status=open").json()["tasks"]
    assert len(open_new) == 1
    assert open_new[0]["email_id"] == e2


def test_inline_cid_images_render_as_safe_base64_and_object_replacement_char_not_in_summary(tmp_path: Path) -> None:
    from email.mime.image import MIMEImage
    from email.mime.multipart import MIMEMultipart
    from email.mime.text import MIMEText
    from outlook_assistant.connectors.file_importer import parse_eml_bytes

    # Tiny valid 1x1 PNG bytes
    png_1x1 = (
        b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01"
        b"\x08\x06\x00\x00\x00\x1f\x15\xc4\x89\x00\x00\x00\nIDATx\x9cc\x00\x01"
        b"\x00\x00\x05\x00\x01\r\n-\xb4\x00\x00\x00\x00IEND\xaeB`\x82"
    )

    msg = MIMEMultipart("related")
    msg["Subject"] = "RE: New shipment in Haiphong // 26ASNA1920 //SGN3660344"
    msg["From"] = "sales2@firm.vn"
    msg["To"] = "sophia@ring.com.vn"
    msg["Message-ID"] = "<cid-test-1@firm.vn>"

    alt = MIMEMultipart("alternative")
    # Simulate Outlook's U+FFFD / U+FFFC placeholder when email body is pasted screenshots only
    alt.attach(MIMEText("\ufffd\n\ufffc", "plain", "utf-8"))
    alt.attach(
        MIMEText(
            '<html><body><p>Screenshot:</p><img src="cid:image005.png@01DC77AA.BBCC"></body></html>',
            "html",
            "utf-8",
        )
    )
    msg.attach(alt)

    img_part = MIMEImage(png_1x1, _subtype="png", name="image005.png")
    img_part.add_header("Content-ID", "<image005.png@01DC77AA.BBCC>")
    img_part.add_header("Content-Disposition", "inline", filename="image005.png")
    msg.attach(img_part)

    raw_eml = msg.as_bytes()
    parsed = parse_eml_bytes(raw_eml, message_uid="cid-msg-1")
    assert "data:image/png;base64," in parsed.body_html
    assert "cid:image005.png" not in parsed.body_html
    assert "\ufffd" not in parsed.body_text

    # Also verify "SOPHIA" (from sophia@ring.com.vn) is NOT falsely extracted as a PO/SO reference
    off = analyze_email_offline(
        subject=parsed.header.subject,
        body_text=parsed.body_text,
        attachment_texts="sophia@ring.com.vn",
        direction="inbound",
        received_at=datetime(2026, 12, 26, 9, 58, tzinfo=TZ_VN),
        sender_email="sophia@ring.com.vn",
    )
    assert "SOPHIA" not in off.extracted_po_or_refs
    assert "\ufffd" not in off.summary

    # Also verify ALREADY-SYNCED emails in SQLite that still have src="cid:..." heal automatically on GET /api/emails/{id}
    eml_file = tmp_path / "legacy_cid.eml"
    eml_file.write_bytes(raw_eml)

    save_settings(tmp_path, AppSettings(onboarding_completed=True, my_emails=["sales@firm.vn"]))
    app = create_app(data_dir=tmp_path)
    client = TestClient(app)
    db: Database = app.state.db
    acc_id = db.upsert_account("File", "file_import", "", {}, "")
    eid = db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="legacy-cid-row",
            connector_type="file_import",
            store_id="local",
            folder_id="imported",
            entry_id=str(eml_file),
            internet_msg_id="<cid-test-1@firm.vn>",
            in_reply_to="",
            conversation_topic=parsed.header.subject,
            subject=parsed.header.subject,
            sender_name="Sales2",
            sender_email="sales2@firm.vn",
            to_recipients=[{"name": "Sophia", "email": "sophia@ring.com.vn"}],
            received_at_iso="2026-12-26T02:58:00Z",
            has_attachments=True,
            raw_meta={"source_path": str(eml_file)},
        ),
        None,
        "inbound",
        True,
        "cust:0:new shipment",
    )
    # Simulate legacy DB state before the CID fix where body_html literally stored src="cid:..."
    legacy_detail = RawMailDetail(
        header=parsed.header,
        body_text="",
        body_html='<p>Legacy:</p><img src="cid:image005.png@01DC77AA.BBCC">',
        body_status="hydrated",
        attachments=parsed.attachments,
    )
    db.save_email_detail(eid, legacy_detail)
    assert "cid:image005.png" in db.get_email(eid)["body_html"]

    healed = client.get(f"/api/emails/{eid}").json()["email"]
    assert "data:image/png;base64," in healed["body_html"]
    assert "cid:image005.png" not in healed["body_html"]


def test_entity_types_customer_supplier_internal_and_department_rules(tmp_path: Path) -> None:
    save_settings(
        tmp_path,
        AppSettings(onboarding_completed=True, my_emails=["me@firm.vn"], internal_domains=["firm.vn"]),
    )
    app = create_app(data_dir=tmp_path)
    client = TestClient(app)
    db: Database = app.state.db

    acc_id = db.upsert_account("IMAP", "imap_direct", "me@firm.vn", {"host": "mail.firm.vn", "port": 993}, "pw")

    # Pre-existing emails before department & supplier rules are configured
    e_buyer = db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="dept-1",
            connector_type="imap_direct",
            store_id="me@firm.vn",
            folder_id="INBOX",
            entry_id="1",
            internet_msg_id="<d1@estec.com>",
            in_reply_to="",
            conversation_topic="PO-101",
            subject="PO-101 Order",
            sender_name="Kim Buyer",
            sender_email="buyer@estec.com",
            to_recipients=[{"name": "Me", "email": "me@firm.vn"}],
            received_at_iso="2026-12-25T02:00:00Z",
        ),
        None,
        "inbound",
        True,
        "cust:0:po-101 order",
    )
    e_acc = db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="dept-2",
            connector_type="imap_direct",
            store_id="me@firm.vn",
            folder_id="INBOX",
            entry_id="2",
            internet_msg_id="<d2@estec.com>",
            in_reply_to="",
            conversation_topic="Payment statement",
            subject="Payment statement",
            sender_name="Park Accounting",
            sender_email="acc@estec.com",
            to_recipients=[{"name": "Me", "email": "me@firm.vn"}],
            received_at_iso="2026-12-25T03:00:00Z",
        ),
        None,
        "inbound",
        True,
        "cust:0:payment statement",
    )
    e_sup = db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="dept-3",
            connector_type="imap_direct",
            store_id="me@firm.vn",
            folder_id="INBOX",
            entry_id="3",
            internet_msg_id="<d3@dhslogistics.vn>",
            in_reply_to="",
            conversation_topic="Booking BKG-900",
            subject="Booking BKG-900",
            sender_name="Trans Docs",
            sender_email="docs@dhslogistics.vn",
            to_recipients=[{"name": "Me", "email": "me@firm.vn"}],
            received_at_iso="2026-12-25T04:00:00Z",
        ),
        None,
        "inbound",
        True,
        "cust:0:booking bkg-900",
    )
    e_int = db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="dept-4",
            connector_type="imap_direct",
            store_id="me@firm.vn",
            folder_id="INBOX",
            entry_id="4",
            internet_msg_id="<d4@firm.vn>",
            in_reply_to="",
            conversation_topic="Stock check",
            subject="Stock check",
            sender_name="Colleague Sales1",
            sender_email="sales1@firm.vn",
            to_recipients=[{"name": "Me", "email": "me@firm.vn"}],
            received_at_iso="2026-12-25T05:00:00Z",
        ),
        None,
        "internal",
        True,
        "cust:0:stock check",
    )

    # 1. Create Customer profile + 2 distinct Department rules
    c_estec = client.post(
        "/api/customers",
        json={"display_name": "ESTECVINA", "primary_domain": "estec.com", "entity_type": "customer"},
    ).json()["customer_id"]
    client.post(
        f"/api/customers/{c_estec}/rules",
        json={"match_type": "email", "match_value": "buyer@estec.com", "department": "BP Mua hàng"},
    )
    client.post(
        f"/api/customers/{c_estec}/rules",
        json={"match_type": "email", "match_value": "acc@estec.com", "department": "BP Kế toán"},
    )

    # 2. Create Supplier profile + Department rule
    c_sup = client.post(
        "/api/customers",
        json={
            "display_name": "DHSLOGISTICS",
            "primary_domain": "dhslogistics.vn",
            "entity_type": "supplier",
            "default_department": "BP Xuất nhập khẩu",
        },
    ).json()["customer_id"]
    client.post(
        f"/api/customers/{c_sup}/rules",
        json={"match_type": "email", "match_value": "docs@dhslogistics.vn", "department": "BP Chứng từ"},
    )

    # 3. Create Internal profile + Department rule (must stay direction='internal' so no external SLA false alarm!)
    c_int = client.post(
        "/api/customers",
        json={"display_name": "FIRM NỘI BỘ", "primary_domain": "firm.vn", "entity_type": "internal"},
    ).json()["customer_id"]
    r_apply = client.post(
        f"/api/customers/{c_int}/rules",
        json={"match_type": "email", "match_value": "sales1@firm.vn", "department": "BP Kinh doanh", "reapply": True},
    )
    assert r_apply.status_code == 200

    assert db.get_email(e_buyer)["department"] == "BP Mua hàng"
    assert db.get_email(e_buyer)["customer_entity_type"] == "customer"
    assert db.get_email(e_acc)["department"] == "BP Kế toán"
    assert db.get_email(e_sup)["department"] == "BP Chứng từ"
    assert db.get_email(e_sup)["customer_entity_type"] == "supplier"
    assert db.get_email(e_int)["department"] == "BP Kinh doanh"
    assert db.get_email(e_int)["direction"] == "internal"
    assert db.get_email(e_int)["customer_id"] == c_int

    # Filter API by entity_type and department
    sup_mails = client.get("/api/emails?entity_type=supplier&group_threads=false").json()["emails"]
    assert [m["id"] for m in sup_mails] == [e_sup]

    purch_mails = client.get(f"/api/emails?customer_id={c_estec}&department=BP Mua hàng&group_threads=false").json()["emails"]
    assert [m["id"] for m in purch_mails] == [e_buyer]


def test_in_app_smtp_send_contacts_groups_and_quick_steps_sync(tmp_path: Path, monkeypatch) -> None:
    save_settings(
        tmp_path,
        AppSettings(onboarding_completed=True, my_emails=["sales3@firm.vn"], internal_domains=["firm.vn"]),
    )
    app = create_app(data_dir=tmp_path)
    client = TestClient(app)
    db: Database = app.state.db

    html_txt = client.get("/").text
    assert 'id="composeDialog"' in html_txt
    assert 'id="contactsQuickStepsDialog"' in html_txt
    assert 'id="directoryTypeTabs"' in html_txt
    assert 'id="btnComposeNewMail"' in html_txt

    acc_id = db.upsert_account(
        "IMAP Trực tiếp",
        "imap_direct",
        "sales3@firm.vn",
        {"host": "mail.firm.vn", "port": 993, "smtp_host": "mail.firm.vn", "smtp_port": 587},
        "secret-pw",
    )
    c_tpv = db.upsert_customer("INTL PIONEER", primary_domain="pioneer.example.com")
    e_in = db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="send-reply-1",
            connector_type="imap_direct",
            store_id="sales3@firm.vn",
            folder_id="INBOX",
            entry_id="88",
            internet_msg_id="<in88@pioneer.example.com>",
            in_reply_to="",
            conversation_topic="TPV shipment docs",
            subject="TPV shipment docs",
            sender_name="Ken TPV",
            sender_email="ken@pioneer.example.com",
            to_recipients=[{"name": "Sales3", "email": "sales3@firm.vn"}],
            received_at_iso="2026-12-25T01:00:00Z",
        ),
        c_tpv,
        "inbound",
        True,
        normalize_thread_key("TPV shipment docs", c_tpv),
    )
    db.save_email_analysis(e_in, "analyzed", "Cần gửi chứng từ TPV", "shipping_docs", "high", [], "", needs_user_reply=True)
    recompute_thread_states_and_sla_tasks(db, AppSettings(my_emails=["sales3@firm.vn"]))
    assert db.get_email(e_in)["reply_state"] == "unreplied"

    # 1. Contacts are auto-harvested from synced email history
    contacts = client.get("/api/contacts").json()["contacts"]
    assert any(c["email"] == "ken@pioneer.example.com" for c in contacts)

    # 2. Create / sync Contact Group (e.g. "CHỨNG TỪ + TKTQ TPV") and Quick Step
    r_grp = client.post(
        "/api/contact-groups",
        json={
            "group_name": "CHỨNG TỪ + TKTQ TPV",
            "members": [
                {"name": "Ken TPV", "email": "ken@pioneer.example.com", "role": "to"},
                {"name": "Docs Team", "email": "docs@firm.vn", "role": "cc"},
            ],
            "department": "BP Chứng từ",
        },
    )
    assert r_grp.status_code == 200
    grp_id = r_grp.json()["group_id"]

    r_qs = client.post(
        "/api/quick-steps",
        json={
            "title": "Gửi chứng từ TPV",
            "action_type": "compose",
            "contact_group_id": grp_id,
            "subject_template": "[TPV] Bộ chứng từ xuất hàng",
            "body_template": "Chào Anh/Chị,\nEm gửi bộ chứng từ lô hàng hôm nay ạ.",
        },
    )
    assert r_qs.status_code == 200
    assert any(q["title"] == "Gửi chứng từ TPV" for q in client.get("/api/quick-steps").json()["quick_steps"])

    # 3. Send Reply directly from App with attachment via SMTP (intercepted in test)
    sent_captures: list[dict] = []

    import outlook_assistant.mail_sender as smod

    def fake_smtp_transport(smtp_cfg: dict, mime_bytes: bytes, from_addr: str, rcpt_addrs: list[str]) -> None:
        sent_captures.append({"cfg": smtp_cfg, "raw": mime_bytes, "from": from_addr, "rcpts": rcpt_addrs})

    monkeypatch.setattr(smod, "_deliver_via_smtp", fake_smtp_transport)
    monkeypatch.setattr(smod, "_try_append_to_imap_sent", lambda *_a, **_kw: True)

    r_send = client.post(
        "/api/mail/send",
        data={
            "to": "ken@pioneer.example.com",
            "cc": "docs@firm.vn",
            "subject": "RE: TPV shipment docs",
            "body_text": "Dear Ken,\nPlease find attached Invoice & Packing List.\nBest regards,",
            "reply_to_email_id": str(e_in),
        },
        files=[("attachments", ("Invoice_TPV.pdf", b"%PDF-1.4-TEST", "application/pdf"))],
    )
    assert r_send.status_code == 200
    assert r_send.json()["ok"] is True
    assert len(sent_captures) == 1
    assert set(sent_captures[0]["rcpts"]) == {"ken@pioneer.example.com", "docs@firm.vn"}
    assert b"Invoice_TPV.pdf" in sent_captures[0]["raw"]
    assert b"<in88@pioneer.example.com>" in sent_captures[0]["raw"]

    # Replied inbound email is immediately marked handled/replied and outbound sent mail is indexed locally!
    assert db.get_email(e_in)["reply_state"] == "replied"
    assert db.get_email(e_in)["user_handled"] == 1
    assert client.get("/api/tasks?status=open").json()["tasks"] == []


def test_task_board_year_rollover_cc_filter_archive_cutoff_and_dedup(tmp_path: Path) -> None:
    from outlook_assistant.sync_service import SyncService
    # 1. Dec 22, 2026 shipping booking email mentioning "10 JAN" without year -> rolls over to 2027-01-10 (NOT 2026-01-10),
    #    and "please call us" in forwarder body is NOT misclassified as a meeting appointment.
    rec_dec = datetime(2026, 12, 22, 9, 36, tzinfo=TZ_VN)
    res_jan = analyze_email_offline(
        subject="NEW BK COSU9512240160 : booking request, CRD 10.JAN",
        body_text="Dear Team,\nPlease check booking confirmation.\nSI & VGM cut off time: 15:00 10 JAN\nIf any discrepancy please call us.",
        attachment_texts="",
        direction="inbound",
        received_at=rec_dec,
        sender_email="ops@hellmann.example.com",
    )
    assert len(res_jan.tasks) == 1
    assert res_jan.tasks[0].task_type == "todo"
    assert res_jan.tasks[0].due_at_iso.startswith("2027-01-10")

    # 2. Routine outbound daily invoice/customs delivery ("kiểm tra giúp em") must NOT set expects_their_reply=True,
    #    whereas an actual outbound question ("xác nhận lại lịch giúp em?") DOES set expects_their_reply=True.
    res_out_routine = analyze_email_offline(
        subject="Chứng từ + Tờ khai hàng xuất ESTEC EVS ngày 21.Dec Inv# EVS-VM261221",
        body_text="Chào anh/chị,\nEm gửi chứng từ và tờ khai hàng xuất hôm nay, anh/chị kiểm tra giúp em nhé.\nEm cảm ơn.",
        attachment_texts="",
        direction="outbound",
        received_at=rec_dec,
        sender_email="sales3@firm.vn",
    )
    assert res_out_routine.expects_their_reply is False

    res_out_question = analyze_email_offline(
        subject="Hỏi lịch lấy hàng lô TPV-VM261225",
        body_text="Chào anh,\nNhờ anh xác nhận lại giờ xe vào kho lấy hàng ngày mai giúp em nhé?",
        attachment_texts="",
        direction="outbound",
        received_at=rec_dec,
        sender_email="sales3@firm.vn",
    )
    assert res_out_question.expects_their_reply is True

    # 3. End-to-end DB + SyncService + SLA Sweep verification:
    #    - CC-only inbound email creates 0 auto-tasks when alert_on_cc=False
    #    - Archived January 2026 email creates 0 auto-tasks / 0 SLA tasks
    #    - Pre-existing corrupted 2026-01 due_at tasks (< received_at) & duplicate followup tasks are swept cleanly
    settings = AppSettings(
        onboarding_completed=True,
        my_emails=["sales3@firm.vn"],
        internal_domains=["firm.vn"],
        ai_provider="offline",
        ai_enabled=False,
        alert_on_cc=False,
        ai_scan_days=7,
    )
    save_settings(tmp_path, settings)
    db = Database(tmp_path / "assistant.db")
    acc_id = db.upsert_account("IMAP", "imap_direct", "sales3@firm.vn", {}, "")
    c_fwd = db.upsert_customer("HELLMANN", primary_domain="hellmann.example.com")
    c_tpv = db.upsert_customer("PIONEER TPV", primary_domain="pioneer.example.com")

    # (a) CC-only email received Dec 24, 2026
    e_cc = db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="cc-only-1",
            connector_type="imap_direct",
            store_id="s1",
            folder_id="INBOX",
            entry_id="101",
            internet_msg_id="<cc101@hellmann.example.com>",
            in_reply_to="",
            conversation_topic="CC Booking 101",
            subject="NEW BK 101 : ETD 11.Jan.2027",
            sender_name="Forwarder",
            sender_email="ops@hellmann.example.com",
            to_recipients=[{"name": "Sales1", "email": "sales1@firm.vn"}],
            cc_recipients=[{"name": "Sales3", "email": "sales3@firm.vn"}],
            received_at_iso="2026-12-24T03:00:00Z",
            preview_text="Dear Sales1, please confirm SI cut off 10 JAN.",
        ),
        c_fwd,
        "inbound",
        False,
        normalize_thread_key("NEW BK 101 : ETD 11.Jan.2027", c_fwd),
    )
    # Simulate legacy corrupted task on CC-only email with impossible past due_at 2026-01-10 (< received_at 2026-12-24)
    t_corrupt_jan = db.create_task(
        title="Lịch hẹn / Họp: NEW BK 101 (POWER)",
        task_type="appointment",
        priority="urgent",
        due_at="2026-01-10T14:39:00Z",
        remind_at="2026-01-10T14:09:00Z",
        email_id=e_cc,
        customer_id=c_fwd,
        source="offline_rule",
    )

    # (b) Archived old email from January 2026 (11 months old)
    e_old_jan = db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="arch-jan-1",
            connector_type="imap_direct",
            store_id="s1",
            folder_id="Archive",
            entry_id="102",
            internet_msg_id="<jan102@pioneer.example.com>",
            in_reply_to="",
            conversation_topic="Old Jan Order",
            subject="Old January 2026 PO request",
            sender_name="Ken",
            sender_email="ken@pioneer.example.com",
            to_recipients=[{"name": "Sales3", "email": "sales3@firm.vn"}],
            received_at_iso="2026-01-15T02:00:00Z",
            preview_text="Please confirm quotation for January order?",
        ),
        c_tpv,
        "inbound",
        True,
        normalize_thread_key("Old January 2026 PO request", c_tpv),
    )

    # (c) Duplicate legacy followup rows on the same outbound email
    e_out = db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="out-q-1",
            connector_type="imap_direct",
            store_id="s1",
            folder_id="Sent",
            entry_id="103",
            internet_msg_id="<out103@firm.vn>",
            in_reply_to="",
            conversation_topic="PIONEER TPV: PHỤ LỤC X",
            subject="PIONEER TPV: PHỤ LỤC X",
            sender_name="Sales3",
            sender_email="sales3@firm.vn",
            to_recipients=[{"name": "Ken", "email": "ken@pioneer.example.com"}],
            received_at_iso="2026-12-22T02:00:00Z",
            preview_text="Nhờ anh xác nhận lại phụ lục giúp em nhé?",
        ),
        c_tpv,
        "outbound",
        False,
        normalize_thread_key("PIONEER TPV: PHỤ LỤC X", c_tpv),
    )
    db.save_email_analysis(e_out, "analyzed", "Hỏi phụ lục", "shipping_docs", "normal", [], "", expects_their_reply=True)
    dup1 = db.create_task("Follow-up hỏi lại khách: PIONEER TPV: PHỤ LỤC X", "followup", "normal", "2026-12-24T02:00:00Z", email_id=e_out, customer_id=c_tpv, source="sla_tracker")
    dup2 = db.create_task("Follow-up hỏi lại khách: PIONEER TPV: PHỤ LỤC X", "followup", "normal", "2026-12-24T02:00:00Z", email_id=e_out, customer_id=c_tpv, source="sla_tracker")
    assert dup1 != dup2

    svc = SyncService(data_dir=tmp_path, db=db)
    now_ref = datetime(2026, 12, 26, 10, 50, tzinfo=TZ_VN)
    svc._analyze_email_row(e_cc, settings, {}, now_ref)
    svc._analyze_email_row(e_old_jan, settings, {}, now_ref)
    recompute_thread_states_and_sla_tasks(db, settings, now_dt=now_ref)

    open_tasks = db.list_tasks(status_filter="open")
    # Corrupted 2026-01 appointment on CC email must be closed, CC email creates 0 tasks, Jan 2026 archive email creates 0 tasks!
    assert db.get_task(t_corrupt_jan)["status"] == "completed"
    assert all(t["email_id"] != e_cc for t in open_tasks)
    assert all(t["email_id"] != e_old_jan for t in open_tasks)
    assert db.get_email(e_old_jan)["reply_state"] != "unreplied"
    # Duplicate followup rows on e_out collapsed to exactly 1 open followup task!
    e_out_open = [t for t in open_tasks if t["email_id"] == e_out]
    assert len(e_out_open) == 1
    db.close()


def test_customer_candidate_emails_suggestion_and_multi_email_rule_save(tmp_path: Path) -> None:
    save_settings(
        tmp_path,
        AppSettings(
            onboarding_completed=True,
            my_emails=["sales3@firm.vn"],
            internal_domains=["firm.vn"],
        ),
    )
    app = create_app(data_dir=tmp_path)
    client = TestClient(app)

    html_txt = client.get("/").text
    assert 'id="ruleValueSuggest"' in html_txt
    assert 'id="custSuggestedEmailsList"' in html_txt
    assert 'id="btnClearPickedRuleValues"' in html_txt

    db: Database = app.state.db
    acc_id = db.upsert_account("IMAP", "imap_direct", "sales3@firm.vn", {}, "")
    c_estec = db.upsert_customer("ESTEC", primary_domain="estec.example.com", entity_type="customer")
    c_firm = db.upsert_customer("FIRM INTERNAL", primary_domain="firm.com.cn", entity_type="internal")
    db.add_customer_rule(c_firm, "domain", "firm.com.cn")

    db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="cand-1",
            connector_type="imap_direct",
            store_id="s1",
            folder_id="INBOX",
            entry_id="201",
            internet_msg_id="<c201@estec.example.com>",
            in_reply_to="",
            conversation_topic="PO & Shipping",
            subject="PO & Shipping",
            sender_name="Buyer One",
            sender_email="buyer1@estec.example.com",
            to_recipients=[
                {"name": "Sales1", "email": "sales1@firm.vn"},
                {"name": "Sales3", "email": "sales3@firm.vn"},
            ],
            cc_recipients=[
                {"name": "Estec Docs", "email": "docs@estec.example.com"},
                {"name": "Sales2", "email": "sales2@firm.vn"},
                {"name": "Customs", "email": "customs@firm.vn"},
                {"name": "Lulu CN", "email": "lulu@firm.com.cn"},
            ],
            received_at_iso="2026-12-26T02:00:00Z",
        ),
        c_estec,
        "inbound",
        True,
        normalize_thread_key("PO & Shipping", c_estec),
    )
    db.harvest_contacts_from_emails(["sales3@firm.vn"])

    # 1. GET /api/customers/{c_estec} returns candidate_emails for ESTEC without typing
    estec_detail = client.get(f"/api/customers/{c_estec}").json()["customer"]
    estec_addrs = [x["email"] for x in estec_detail["candidate_emails"]]
    assert "buyer1@estec.example.com" in estec_addrs
    assert "docs@estec.example.com" in estec_addrs

    # 2. GET /api/customers/{c_firm} (entity_type='internal') automatically includes internal colleague emails (@firm.vn & @firm.com.cn)!
    firm_detail = client.get(f"/api/customers/{c_firm}").json()["customer"]
    firm_addrs = [x["email"] for x in firm_detail["candidate_emails"]]
    assert "sales1@firm.vn" in firm_addrs
    assert "sales2@firm.vn" in firm_addrs
    assert "customs@firm.vn" in firm_addrs
    assert "lulu@firm.com.cn" in firm_addrs

    # 3. POST /api/customers/{c_firm}/rules accepts multiple semicolon-separated picked emails in 1 click!
    r_multi = client.post(
        f"/api/customers/{c_firm}/rules",
        json={
            "match_type": "email",
            "match_value": "sales1@firm.vn; sales2@firm.vn",
            "department": "BP Kinh doanh",
            "reapply": True,
        },
    )
    assert r_multi.status_code == 200
    assert r_multi.json()["added_count"] == 2

    firm_after = client.get(f"/api/customers/{c_firm}").json()["customer"]
    rule_map = {r["match_value"]: r["department"] for r in firm_after["rules"] if r["match_type"] == "email"}
    assert rule_map["sales1@firm.vn"] == "BP Kinh doanh"
    assert rule_map["sales2@firm.vn"] == "BP Kinh doanh"


def test_rename_delete_customer_and_assign_emails_threads_domains(tmp_path: Path) -> None:
    save_settings(
        tmp_path,
        AppSettings(
            onboarding_completed=True,
            my_emails=["sales3@firm.vn"],
            internal_domains=["firm.vn"],
        ),
    )
    app = create_app(data_dir=tmp_path)
    client = TestClient(app)

    html_txt = client.get("/").text
    assert 'id="editSelectedCustNameInput"' in html_txt
    assert 'id="btnSaveCustRename"' in html_txt
    assert 'id="btnDeleteSelectedCust"' in html_txt
    assert 'id="btnRenameCustQuick"' in html_txt
    assert 'id="btnBatchAssignCustomer"' in html_txt
    assert 'id="assignEmailsDialog"' in html_txt

    db: Database = app.state.db
    acc_id = db.upsert_account("IMAP", "imap_direct", "sales3@firm.vn", {}, "")
    c_foster = db.upsert_customer("FOSTER", primary_domain="foster.co.jp")
    c_foster_com = db.upsert_customer("FOSTER COM", primary_domain="foster.com.vn")
    c_ugly = db.upsert_customer("hhlogistics hhlogistics (hh@gmail.com)", primary_domain="", entity_type="supplier")
    c_junk = db.upsert_customer("JUNK BOT", primary_domain="junkbot.example")

    e_f1 = db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="f-1",
            connector_type="imap_direct",
            store_id="s1",
            folder_id="INBOX",
            entry_id="301",
            internet_msg_id="<f1@foster.co.jp>",
            in_reply_to="",
            conversation_topic="Foster Order 1",
            subject="Foster Order 1",
            sender_name="Foster JP",
            sender_email="jp@foster.co.jp",
            to_recipients=[{"name": "Sales3", "email": "sales3@firm.vn"}],
            received_at_iso="2026-12-25T01:00:00Z",
        ),
        c_foster,
        "inbound",
        True,
        normalize_thread_key("Foster Order 1", c_foster),
    )
    e_f2 = db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="f-2",
            connector_type="imap_direct",
            store_id="s1",
            folder_id="INBOX",
            entry_id="302",
            internet_msg_id="<f2@foster.com.vn>",
            in_reply_to="",
            conversation_topic="Foster VN Order 2",
            subject="Foster VN Order 2",
            sender_name="Foster VN",
            sender_email="vn@foster.com.vn",
            to_recipients=[{"name": "Sales3", "email": "sales3@firm.vn"}],
            received_at_iso="2026-12-25T02:00:00Z",
        ),
        c_foster_com,
        "inbound",
        True,
        normalize_thread_key("Foster VN Order 2", c_foster_com),
    )
    e_junk = db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="j-1",
            connector_type="imap_direct",
            store_id="s1",
            folder_id="INBOX",
            entry_id="303",
            internet_msg_id="<j1@junkbot.example>",
            in_reply_to="",
            conversation_topic="Promo",
            subject="Promo notice",
            sender_name="Bot",
            sender_email="bot@junkbot.example",
            to_recipients=[{"name": "Sales3", "email": "sales3@firm.vn"}],
            received_at_iso="2026-12-25T03:00:00Z",
        ),
        c_junk,
        "inbound",
        True,
        normalize_thread_key("Promo notice", c_junk),
    )

    # 1. Rename ugly customer cleanly
    r_ren = client.put(f"/api/customers/{c_ugly}", json={"display_name": "HH LOGISTICS"})
    assert r_ren.status_code == 200
    assert r_ren.json()["customer"]["display_name"] == "HH LOGISTICS"

    # 2. Renaming "FOSTER COM" to existing name "FOSTER" auto-merges into "FOSTER" without UNIQUE constraint crash!
    r_ren_merge = client.put(f"/api/customers/{c_foster_com}", json={"display_name": "FOSTER"})
    assert r_ren_merge.status_code == 200
    assert r_ren_merge.json()["merged_into_id"] == c_foster
    assert db.get_email(e_f1)["customer_id"] == c_foster
    assert db.get_email(e_f2)["customer_id"] == c_foster

    # 3. Delete JUNK BOT customer -> removes customer profile & rules, preserves email safely
    r_del = client.delete(f"/api/customers/{c_junk}")
    assert r_del.status_code == 200
    assert db.get_customer(c_junk) is None
    assert db.get_email(e_junk) is not None
    assert db.get_email(e_junk)["customer_id"] is None

    # 4. Assign an entire Conversation Thread (2 emails sharing thread subject) into FOSTER + BP Mua hàng
    e_th1 = db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="th-assign-1",
            connector_type="imap_direct",
            store_id="s1",
            folder_id="INBOX",
            entry_id="304",
            internet_msg_id="<ta1@gmail.com>",
            in_reply_to="",
            conversation_topic="Shipment Lot FVB-2026-999 urgent",
            subject="Shipment Lot FVB-2026-999 urgent",
            sender_name="Trucker",
            sender_email="driver99@gmail.com",
            to_recipients=[{"name": "Sales3", "email": "sales3@firm.vn"}],
            received_at_iso="2026-12-26T01:00:00Z",
        ),
        c_ugly,
        "inbound",
        True,
        normalize_thread_key("Shipment Lot FVB-2026-999 urgent", c_ugly),
    )
    e_th2 = db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="th-assign-2",
            connector_type="imap_direct",
            store_id="s1",
            folder_id="INBOX",
            entry_id="305",
            internet_msg_id="<ta2@firm.vn>",
            in_reply_to="<ta1@gmail.com>",
            conversation_topic="Shipment Lot FVB-2026-999 urgent",
            subject="RE: Shipment Lot FVB-2026-999 urgent",
            sender_name="Sales1",
            sender_email="sales1@firm.vn",
            to_recipients=[{"name": "Sales3", "email": "sales3@firm.vn"}],
            received_at_iso="2026-12-26T02:00:00Z",
        ),
        None,
        "internal",
        True,
        normalize_thread_key("RE: Shipment Lot FVB-2026-999 urgent", None),
    )

    r_assign_th = client.post(
        "/api/emails/assign-customer",
        json={
            "email_ids": [e_th1],
            "customer_id": c_foster,
            "department": "BP Kho / Giao nhận",
            "scope": "thread",
        },
    )
    assert r_assign_th.status_code == 200
    assert r_assign_th.json()["updated_emails"] >= 2
    assert db.get_email(e_th1)["customer_id"] == c_foster
    assert db.get_email(e_th1)["department"] == "BP Kho / Giao nhận"
    assert db.get_email(e_th2)["customer_id"] == c_foster

    # 5. Assign selected_only email with manual lock -> survives full rule reapply!
    r_assign_one = client.post(
        "/api/emails/assign-customer",
        json={
            "email_ids": [e_junk],
            "customer_id": c_ugly,
            "department": "BP Chứng từ / XNK",
            "scope": "selected_only",
        },
    )
    assert r_assign_one.status_code == 200
    client.post("/api/classification/reapply")
    assert db.get_email(e_junk)["customer_id"] == c_ugly
    assert db.get_email(e_junk)["department"] == "BP Chứng từ / XNK"


def test_starred_important_emails_by_customer_subject_thread_and_date(tmp_path: Path) -> None:
    save_settings(
        tmp_path,
        AppSettings(
            onboarding_completed=True,
            my_emails=["sales3@firm.vn"],
            internal_domains=["firm.vn"],
        ),
    )
    app = create_app(data_dir=tmp_path)
    client = TestClient(app)

    html_txt = client.get("/").text
    assert 'data-view="starred"' in html_txt
    assert 'id="cntStarred"' in html_txt
    assert 'id="starredFilterBar"' in html_txt
    assert 'id="starredGroupBySelect"' in html_txt
    assert 'id="btnToggleStarSingle"' in html_txt
    assert 'id="btnStarEntireThread"' in html_txt
    assert 'id="btnBatchStarMails"' in html_txt

    db: Database = app.state.db
    acc_id = db.upsert_account("IMAP", "imap_direct", "sales3@firm.vn", {}, "")
    c_foster = db.upsert_customer("FOSTER", primary_domain="foster.co.jp")
    c_tpv = db.upsert_customer("PIONEER TPV", primary_domain="pioneer.example.com")

    e1 = db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="st-1",
            connector_type="imap_direct",
            store_id="s1",
            folder_id="INBOX",
            entry_id="401",
            internet_msg_id="<st1@foster.co.jp>",
            in_reply_to="",
            conversation_topic="Contract Price 2027 Foster",
            subject="Contract Price 2027 Foster",
            sender_name="Foster Buyer",
            sender_email="buyer@foster.co.jp",
            to_recipients=[{"name": "Sales3", "email": "sales3@firm.vn"}],
            received_at_iso="2026-11-15T03:00:00Z",
            preview_text="Official 2027 price table",
        ),
        c_foster,
        "inbound",
        True,
        normalize_thread_key("Contract Price 2027 Foster", c_foster),
    )
    e2 = db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="st-2",
            connector_type="imap_direct",
            store_id="s1",
            folder_id="Sent",
            entry_id="402",
            internet_msg_id="<st2@firm.vn>",
            in_reply_to="<st1@foster.co.jp>",
            conversation_topic="Contract Price 2027 Foster",
            subject="RE: Contract Price 2027 Foster",
            sender_name="Sales3",
            sender_email="sales3@firm.vn",
            to_recipients=[{"name": "Foster Buyer", "email": "buyer@foster.co.jp"}],
            received_at_iso="2026-12-25T05:00:00Z",
            preview_text="Confirmed price table",
        ),
        c_foster,
        "outbound",
        False,
        normalize_thread_key("RE: Contract Price 2027 Foster", c_foster),
    )
    e3 = db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="st-3",
            connector_type="imap_direct",
            store_id="s1",
            folder_id="INBOX",
            entry_id="403",
            internet_msg_id="<st3@pioneer.example.com>",
            in_reply_to="",
            conversation_topic="TPV Master PO 2026-12",
            subject="TPV Master PO 2026-12",
            sender_name="Ken TPV",
            sender_email="ken@pioneer.example.com",
            to_recipients=[{"name": "Sales3", "email": "sales3@firm.vn"}],
            received_at_iso="2026-12-26T02:00:00Z",
            preview_text="Important Master PO",
        ),
        c_tpv,
        "inbound",
        True,
        normalize_thread_key("TPV Master PO 2026-12", c_tpv),
    )
    e4_unstarred = db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="st-4",
            connector_type="imap_direct",
            store_id="s1",
            folder_id="INBOX",
            entry_id="404",
            internet_msg_id="<st4@pioneer.example.com>",
            in_reply_to="",
            conversation_topic="Routine daily ping",
            subject="Routine daily ping",
            sender_name="Ken TPV",
            sender_email="ken@pioneer.example.com",
            to_recipients=[{"name": "Sales3", "email": "sales3@firm.vn"}],
            received_at_iso="2026-12-26T03:00:00Z",
        ),
        c_tpv,
        "inbound",
        True,
        normalize_thread_key("Routine daily ping", c_tpv),
    )

    # 1. Star single email e3
    r_s1 = client.post(f"/api/emails/{e3}/star", json={"starred": True})
    assert r_s1.status_code == 200
    assert r_s1.json()["is_starred"] is True
    assert r_s1.json()["counts"]["starred"] == 1

    # 2. Star entire thread from e1 -> both e1 (Nov 2026) and e2 (Dec 2026) become starred!
    r_th = client.post(f"/api/emails/{e1}/star", json={"starred": True, "apply_to_thread": True})
    assert r_th.status_code == 200
    assert r_th.json()["updated_count"] == 2
    assert r_th.json()["counts"]["starred"] == 3

    # 3. Filter starred emails by: all, customer, subject/search query, thread grouping, and date range!
    all_starred = client.get("/api/emails?view=starred&group_threads=false").json()["emails"]
    assert {m["id"] for m in all_starred} == {e1, e2, e3}
    assert all(m["id"] != e4_unstarred for m in all_starred)

    # Filter starred by customer (FOSTER -> e1, e2)
    foster_starred = client.get(f"/api/emails?view=starred&customer_id={c_foster}&group_threads=false").json()["emails"]
    assert {m["id"] for m in foster_starred} == {e1, e2}

    # Filter starred by conversation thread grouping (e1+e2 collapsed to 1 thread + e3 = 2 threads)
    grouped_starred = client.get("/api/emails?view=starred&group_threads=true").json()["emails"]
    assert len(grouped_starred) == 2

    # Filter starred by subject keyword ("Master PO" -> only e3; "Routine" -> empty because e4 is not starred!)
    subj_hit = client.get("/api/emails?view=starred&q=Master").json()["emails"]
    assert [m["id"] for m in subj_hit] == [e3]
    subj_miss = client.get("/api/emails?view=starred&q=Routine").json()["emails"]
    assert subj_miss == []

    # Filter starred by date/month (Nov 2026 -> only e1)
    nov_starred = client.get(
        "/api/emails?view=starred&group_threads=false&date_from=2026-11-01&date_to=2026-11-30T23:59:59"
    ).json()["emails"]
    assert [m["id"] for m in nov_starred] == [e1]

    # 4. Header re-sync preserves starred flag 100%
    db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="st-3",
            connector_type="imap_direct",
            store_id="s1",
            folder_id="INBOX",
            entry_id="403",
            internet_msg_id="<st3@pioneer.example.com>",
            in_reply_to="",
            conversation_topic="TPV Master PO 2026-12",
            subject="TPV Master PO 2026-12",
            sender_name="Ken TPV",
            sender_email="ken@pioneer.example.com",
            to_recipients=[{"name": "Sales3", "email": "sales3@firm.vn"}],
            received_at_iso="2026-12-26T02:00:00Z",
        ),
        c_tpv,
        "inbound",
        True,
        normalize_thread_key("TPV Master PO 2026-12", c_tpv),
    )
    assert db.get_email(e3)["is_starred"] == 1

    # 5. Batch unstar works cleanly
    r_batch = client.post("/api/emails/batch-star", json={"email_ids": [e1, e2], "starred": False})
    assert r_batch.status_code == 200
    assert r_batch.json()["counts"]["starred"] == 1


def test_word_by_word_mail_search_and_sender_recipient_advanced_filters(tmp_path: Path) -> None:
    from outlook_assistant.models import RawAttachmentMeta, RawMailDetail

    save_settings(
        tmp_path,
        AppSettings(
            onboarding_completed=True,
            my_emails=["sales3@firm.vn"],
            internal_domains=["firm.vn"],
        ),
    )
    app = create_app(data_dir=tmp_path)
    client = TestClient(app)

    html_txt = client.get("/").text
    assert 'id="filterSenderInput"' in html_txt
    assert 'id="filterRecipientInput"' in html_txt
    assert 'id="filterDirectionSelect"' in html_txt
    assert 'id="filterAttachmentSelect"' in html_txt
    assert 'id="filterSearchScopeSelect"' in html_txt

    db: Database = app.state.db
    acc_id = db.upsert_account("IMAP", "imap_direct", "sales3@firm.vn", {}, "")
    c_tpv = db.upsert_customer("PIONEER TPV", primary_domain="intl.pioneer.co.jp")
    c_pss = db.upsert_customer("PSS HUNGARY", primary_domain="pss.example.com")

    hdr1 = RawMailHeader(
        message_uid="srch-1",
        connector_type="imap_direct",
        store_id="s1",
        folder_id="Sent",
        entry_id="501",
        internet_msg_id="<s501@firm.vn>",
        in_reply_to="",
        conversation_topic="PIONEER TPV: New item / TYF3250-A/VI",
        subject="PIONEER TPV: New item / TYF3250-A/VI",
        sender_name="Sales 1",
        sender_email="sales1@firm.vn",
        to_recipients=[
            {"name": "Bui Ha", "email": "ha_bui@intl.pioneer.co.jp"},
            {"name": "Sales 3", "email": "sales3@firm.vn"},
        ],
        cc_recipients=[{"name": "Finance Team", "email": "finance@firm.vn"}],
        received_at_iso="2026-06-24T04:23:00Z",
        has_attachments=True,
        preview_text="Dear Chị Hà, Bên em gửi bảng báo giá + chi phí khuôn trong attach file",
    )
    e1 = db.upsert_email_header(acc_id, hdr1, c_tpv, "outbound_teammate", True, normalize_thread_key(hdr1.subject, c_tpv))
    db.save_email_detail(
        e1,
        RawMailDetail(
            header=hdr1,
            body_text="Dear Chị Hà\nBên em gửi bảng báo giá + chi phí khuôn trong attach file\nChị nhận thông tin và xác nhận phản hồi giúp bên em ạ",
            body_html="<p>Bên em gửi bảng báo giá + chi phí khuôn</p>",
            attachments=[
                RawAttachmentMeta(att_index=1, filename="TYF3250 QUOTATION.pdf", ext=".pdf", size_bytes=45000, content_id="", is_inline_noise=False)
            ],
        ),
        customer_id=c_tpv,
        direction="outbound_teammate",
        is_direct_to_me=True,
    )
    db.update_attachment_extracted_text(e1, 1, "Mold tooling cost USD 4,800 cavity 1x2")

    hdr2 = RawMailHeader(
        message_uid="srch-2",
        connector_type="imap_direct",
        store_id="s1",
        folder_id="INBOX",
        entry_id="502",
        internet_msg_id="<s502@pss.example.com>",
        in_reply_to="",
        conversation_topic="RE: S2601804542 : PSS HUNGARY: Booking Request",
        subject="RE: S2601804542 : PSS HUNGARY: Booking Request",
        sender_name="Jenny Yao",
        sender_email="jenny.yao@pss.example.com",
        to_recipients=[{"name": "Hang Nguyen", "email": "hang@hellmann.example.com"}],
        cc_recipients=[{"name": "Sales 3", "email": "sales3@firm.vn"}],
        received_at_iso="2026-06-24T13:23:00Z",
        has_attachments=True,
        preview_text="Hi Hang, Any update for SO release? Pls help share the booking confirmation to us",
    )
    e2 = db.upsert_email_header(acc_id, hdr2, c_pss, "inbound", False, normalize_thread_key(hdr2.subject, c_pss))
    db.save_email_detail(
        e2,
        RawMailDetail(
            header=hdr2,
            body_text="Hi Hang, Any update for SO release? Pls help share the booking confirmation to us, thanks.",
            body_html="<p>Hi Hang, Any update for SO release?</p>",
            attachments=[
                RawAttachmentMeta(att_index=1, filename="Booking_Schedule.xlsx", ext=".xlsx", size_bytes=28000, content_id="", is_inline_noise=False)
            ],
        ),
        customer_id=c_pss,
        direction="inbound",
        is_direct_to_me=False,
    )

    # 1. Word-by-word search across scattered non-adjacent words in email body (both accented AND unaccented!)
    r_words = client.get("/api/emails", params={"q": "gửi khuôn xác nhận", "group_threads": "false"}).json()["emails"]
    assert [m["id"] for m in r_words] == [e1]

    r_unaccented = client.get("/api/emails", params={"q": "bang bao gia chi phi khuon", "group_threads": "false"}).json()["emails"]
    assert [m["id"] for m in r_unaccented] == [e1]

    # 2. Mid-word code & punctuation-heavy code search ("3250", "TYF3250-A/VI", "1804542") never crashes FTS5 and finds exact mail!
    assert [m["id"] for m in client.get("/api/emails", params={"q": "3250"}).json()["emails"]] == [e1]
    assert [m["id"] for m in client.get("/api/emails", params={"q": "TYF3250-A/VI"}).json()["emails"]] == [e1]
    assert [m["id"] for m in client.get("/api/emails", params={"q": "1804542"}).json()["emails"]] == [e2]

    # 3. Search inside attachment text ("cavity 1x2") & search_scope ("subject" vs "body" vs "attachment")
    assert [m["id"] for m in client.get("/api/emails", params={"q": "tooling cavity"}).json()["emails"]] == [e1]
    assert client.get("/api/emails", params={"q": "chi phí khuôn", "search_scope": "subject"}).json()["emails"] == []
    assert [m["id"] for m in client.get("/api/emails", params={"q": "chi phí khuôn", "search_scope": "body"}).json()["emails"]] == [e1]
    assert [m["id"] for m in client.get("/api/emails", params={"q": "QUOTATION.pdf", "search_scope": "attachment"}).json()["emails"]] == [e1]

    # 4. Filter by Sender (name or email)
    assert [m["id"] for m in client.get("/api/emails", params={"sender": "Jenny Yao"}).json()["emails"]] == [e2]
    assert [m["id"] for m in client.get("/api/emails", params={"sender": "sales1@firm.vn"}).json()["emails"]] == [e1]

    # 5. Filter by Recipient (To or CC name or email)
    assert [m["id"] for m in client.get("/api/emails", params={"recipient": "ha_bui@intl.pioneer.co.jp"}).json()["emails"]] == [e1]
    assert [m["id"] for m in client.get("/api/emails", params={"recipient": "finance@firm.vn"}).json()["emails"]] == [e1]
    assert [m["id"] for m in client.get("/api/emails", params={"recipient": "Hang Nguyen"}).json()["emails"]] == [e2]

    # 6. Filter by Direction / To-vs-CC role & Attachment file type
    assert [m["id"] for m in client.get("/api/emails", params={"direction_filter": "cc_only"}).json()["emails"]] == [e2]
    assert [m["id"] for m in client.get("/api/emails", params={"direction_filter": "direct_to_me"}).json()["emails"]] == [e1]
    assert [m["id"] for m in client.get("/api/emails", params={"attachment_filter": "pdf"}).json()["emails"]] == [e1]
    assert [m["id"] for m in client.get("/api/emails", params={"attachment_filter": "excel"}).json()["emails"]] == [e2]


def test_internal_colleague_rules_never_swallow_external_customer_threads(tmp_path: Path) -> None:
    save_settings(
        tmp_path,
        AppSettings(
            onboarding_completed=True,
            my_emails=["sales3@firm.vn"],
            internal_domains=["firm.vn"],
        ),
    )
    db = Database(tmp_path / "assistant.db")
    acc_id = db.upsert_account("IMAP", "imap_direct", "sales3@firm.vn", {}, "")

    # Internal org has secondary domain firm.com.cn AND specific colleague email rule
    c_int = db.upsert_customer("FIRM INTERNAL", primary_domain="firm.com.cn", entity_type="internal")
    db.add_customer_rule(c_int, "email", "sales1@firm.vn", department="BP Kinh doanh")

    # External customer only has a domain rule (no individual email rule)
    c_tpv = db.upsert_customer("INTL PIONEER", primary_domain="intl.pioneer.co.jp", entity_type="customer")

    # 1. Teammate sends email to external customer + internal sister-domain CC -> MUST resolve to INTL PIONEER!
    ident_out = classify_participants_and_resolve_customer(
        db=db,
        sender_email="sales1@firm.vn",
        sender_name="Sales 1",
        to_list=[{"name": "Bui Ha", "email": "ha_bui@intl.pioneer.co.jp"}],
        cc_list=[{"name": "Candy", "email": "candy@firm.com.cn"}, {"name": "Sales 3", "email": "sales3@firm.vn"}],
        subject="PIONEER TPV: New item / TYF3250-A/VI",
        my_emails=["sales3@firm.vn"],
        internal_domains=["firm.vn"],
    )
    assert ident_out.customer_id == c_tpv
    assert ident_out.direction == "outbound_teammate"

    # 2. Inbound email from external customer to internal colleague with email rule -> MUST resolve to INTL PIONEER!
    ident_in = classify_participants_and_resolve_customer(
        db=db,
        sender_email="ha_bui@intl.pioneer.co.jp",
        sender_name="Bui Ha",
        to_list=[{"name": "Sales 1", "email": "sales1@firm.vn"}],
        cc_list=[{"name": "Sales 3", "email": "sales3@firm.vn"}],
        subject="RE: PIONEER TPV: New item / TYF3250-A/VI",
        my_emails=["sales3@firm.vn"],
        internal_domains=["firm.vn"],
    )
    assert ident_in.customer_id == c_tpv
    assert ident_in.direction == "inbound"

    # 3. Purely internal email between firm.vn and firm.com.cn -> resolves to FIRM INTERNAL + BP Kinh doanh!
    ident_pure_int = classify_participants_and_resolve_customer(
        db=db,
        sender_email="sales1@firm.vn",
        sender_name="Sales 1",
        to_list=[{"name": "Candy", "email": "candy@firm.com.cn"}],
        cc_list=[{"name": "Sales 3", "email": "sales3@firm.vn"}],
        subject="Internal mold schedule",
        my_emails=["sales3@firm.vn"],
        internal_domains=["firm.vn"],
    )
    assert ident_pure_int.customer_id == c_int
    assert ident_pure_int.direction == "internal"
    assert ident_pure_int.department == "BP Kinh doanh"

    # 4. Simulate legacy misclassified external email saved under c_int; startup create_app auto-heals it!
    hdr_legacy = RawMailHeader(
        message_uid="legacy-swallowed-1",
        connector_type="imap_direct",
        store_id="s1",
        folder_id="INBOX",
        entry_id="701",
        internet_msg_id="<701@pioneer>",
        in_reply_to="",
        conversation_topic="PIONEER TPV: New item",
        subject="PIONEER TPV: New item",
        sender_name="Sales 1",
        sender_email="sales1@firm.vn",
        to_recipients=[{"name": "Bui Ha", "email": "ha_bui@intl.pioneer.co.jp"}],
        cc_recipients=[{"name": "Sales 3", "email": "sales3@firm.vn"}],
        received_at_iso="2026-12-25T03:00:00Z",
        has_attachments=False,
        preview_text="Legacy misclassified row",
    )
    eid_legacy = db.upsert_email_header(acc_id, hdr_legacy, c_int, "internal", False, "cust:1:legacy")
    db.close()

    app = create_app(data_dir=tmp_path)
    healed = app.state.db.get_email(eid_legacy)
    assert healed["customer_id"] == c_tpv
    assert healed["direction"] == "outbound_teammate"


def test_email_bodies_side_table_offloads_inline_html_and_fast_vi_fold(tmp_path: Path) -> None:
    import time
    from outlook_assistant.db import _fold_vi_text
    from outlook_assistant.models import RawMailDetail

    assert _fold_vi_text("Đơn hàng khuôn ĐỒNG bộ Ẩm Ướt TỶ LỆ") == "don hang khuon dong bo am uot ty le"
    big_text = "Bảng báo giá chi phí khuôn đồng bộ xuất khẩu Hải Phòng " * 10000
    t0 = time.perf_counter()
    folded = _fold_vi_text(big_text)
    elapsed_ms = (time.perf_counter() - t0) * 1000.0
    assert "bang bao gia chi phi khuon dong bo" in folded
    assert elapsed_ms < 200.0

    db = Database(tmp_path / "perf.db")
    acc_id = db.upsert_account("IMAP", "imap_direct", "me@firm.vn", {}, "")
    hdr = RawMailHeader(
        message_uid="perf-html-1",
        connector_type="imap_direct",
        store_id="s1",
        folder_id="INBOX",
        entry_id="801",
        internet_msg_id="<801@firm.vn>",
        in_reply_to="",
        conversation_topic="Heavy HTML",
        subject="Heavy HTML",
        sender_name="Buyer",
        sender_email="buyer@cust.com",
        to_recipients=[{"name": "Me", "email": "me@firm.vn"}],
        cc_recipients=[],
        received_at_iso="2026-12-25T04:00:00Z",
        has_attachments=False,
        preview_text="Heavy inline html",
    )
    eid = db.upsert_email_header(acc_id, hdr, None, "inbound", True, "tk:heavy")
    heavy_html = "<p>Hello Mold Tooling</p><div>" + ("A" * 25000) + "</div>"
    db.save_email_detail(eid, RawMailDetail(header=hdr, body_text="Hello Mold Tooling", body_html=heavy_html, attachments=[]))

    with db._lock:
        inline_len = db._conn.execute("SELECT LENGTH(body_html) FROM emails WHERE id = ?", (eid,)).fetchone()[0]
        side_len = db._conn.execute("SELECT LENGTH(body_html) FROM email_bodies WHERE email_id = ?", (eid,)).fetchone()[0]
    assert inline_len == 0
    assert side_len > 25000
    loaded = db.get_email(eid)
    assert "Hello Mold Tooling" in loaded["body_html"]
    assert len(loaded["body_html"]) > 25000
    db.close()


def test_pptx_xml_xls_extraction_and_in_app_attachment_quick_preview(tmp_path: Path) -> None:
    import openpyxl
    import zipfile
    from email.message import EmailMessage
    from outlook_assistant.attachment_reader import extract_text_from_file

    # 1. Create a valid .pptx OOXML file
    pptx_path = tmp_path / "presentation.pptx"
    with zipfile.ZipFile(pptx_path, "w") as zf:
        zf.writestr(
            "ppt/slides/slide1.xml",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/presentation">'
            "<p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>Q4 Mold Tooling Roadmap TYF9988</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>",
        )
    assert "TYF9988" in extract_text_from_file(pptx_path)

    # 2. Create an e-invoice .xml file and an ERP HTML-table .xls file
    xml_path = tmp_path / "einvoice.xml"
    xml_path.write_text(
        '<?xml version="1.0" encoding="UTF-8"?><HDon><NDHDon><NBan><Ten>CONG TY TNHH VONMAX</Ten></NBan>'
        "<DSHHDVu><HHDVu><THHDVu>Khuon nhua TYF7766</THHDVu><ThTien>125000000</ThTien></HHDVu></DSHHDVu></NDHDon></HDon>",
        encoding="utf-8",
    )
    assert "TYF7766" in extract_text_from_file(xml_path)

    xls_path = tmp_path / "erp_export.xls"
    xls_path.write_text(
        "<html><body><table><tr><th>Part No</th><th>Qty</th></tr><tr><td>TYF5544-B</td><td>1200</td></tr></table></body></html>",
        encoding="utf-8",
    )
    assert "TYF5544-B" in extract_text_from_file(xls_path)

    # 3. Create an email .eml containing an .xlsx workbook and import via API, then call /api/attachments/{id}/preview & /raw
    xlsx_path = tmp_path / "quote.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Quotation"
    ws.append(["Item Code", "Unit Price", "MOQ"])
    ws.append(["TYF3250-A/VI", "4.85", "5000"])
    wb.save(xlsx_path)

    eml_msg = EmailMessage()
    eml_msg["Subject"] = "Quotation Sheet Preview Test"
    eml_msg["From"] = "buyer@pioneer.example.com"
    eml_msg["To"] = "sales3@firm.vn"
    eml_msg["Message-ID"] = "<prev-test-1@pioneer.example.com>"
    eml_msg.set_content("Attached quotation sheet and ERP XLS.")
    eml_msg.add_attachment(
        xlsx_path.read_bytes(),
        maintype="application",
        subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename="quote.xlsx",
    )
    eml_msg.add_attachment(
        xls_path.read_bytes(),
        maintype="application",
        subtype="vnd.ms-excel",
        filename="erp_export.xls",
    )

    app_dir = tmp_path / "app_data"
    save_settings(app_dir, AppSettings(onboarding_completed=True, my_emails=["sales3@firm.vn"], internal_domains=["firm.vn"]))
    app = create_app(data_dir=app_dir)
    client = TestClient(app)

    html_ui = client.get("/").text
    assert 'id="attachmentPreviewDialog"' in html_ui

    r_imp = client.post(
        "/api/import/files",
        files=[("files", ("quote_mail.eml", eml_msg.as_bytes(), "message/rfc822"))],
    )
    assert r_imp.status_code == 200

    atts = client.get("/api/attachments").json()["attachments"]
    xlsx_att = next(a for a in atts if a["filename"] == "quote.xlsx")
    xls_att = next(a for a in atts if a["filename"] == "erp_export.xls")

    # Word-by-word search finds text extracted from the .xls attachment!
    srch_xls = client.get("/api/emails", params={"q": "TYF5544-B", "search_scope": "attachment"}).json()["emails"]
    assert len(srch_xls) == 1

    # Structured in-app preview returns spreadsheet sheets + rows without downloading to user's Downloads!
    prev_res = client.get(f"/api/attachments/{xlsx_att['id']}/preview")
    assert prev_res.status_code == 200
    prev_json = prev_res.json()
    assert prev_json["ok"] is True
    assert prev_json["preview_kind"] == "spreadsheet"
    assert prev_json["sheets"][0]["name"] == "Quotation"
    assert prev_json["sheets"][0]["rows"][1][0] == "TYF3250-A/VI"

    prev_xls_res = client.get(f"/api/attachments/{xls_att['id']}/preview").json()
    assert prev_xls_res["preview_kind"] == "spreadsheet"
    assert prev_xls_res["sheets"][0]["rows"][1][0] == "TYF5544-B"

    raw_res = client.get(f"/api/attachments/{xlsx_att['id']}/raw")
    assert raw_res.status_code == 200
    assert len(raw_res.content) == len(xlsx_path.read_bytes())


def test_progressive_archive_hydration_for_non_com_accounts(tmp_path: Path) -> None:
    from outlook_assistant.connectors.base import MailConnector
    from outlook_assistant.models import RawMailDetail
    from outlook_assistant.sync_service import SyncService

    class FakeImapArchiveConnector(MailConnector):
        connector_type = "imap_direct"

        def test_connection(self) -> dict:
            return {"ok": True}

        def list_mail_folders(self) -> list:
            return []

        def fetch_headers(self, store_id: str, folder_id: str, since_iso: str = "", limit: int = 200) -> list[RawMailHeader]:
            return []

        def fetch_full_detail(self, email_row: dict, is_background: bool = False) -> RawMailDetail:
            hdr = RawMailHeader(
                message_uid=email_row["message_uid"],
                connector_type="imap_direct",
                store_id="s1",
                folder_id="INBOX",
                entry_id=email_row["entry_id"],
                internet_msg_id="<arch-1@cust.com>",
                in_reply_to="",
                conversation_topic=email_row["subject"],
                subject=email_row["subject"],
                sender_name=email_row["sender_name"],
                sender_email=email_row["sender_email"],
                to_recipients=[{"name": "Me", "email": "sales3@firm.vn"}],
                cc_recipients=[],
                received_at_iso=email_row["received_at"],
                has_attachments=False,
                preview_text="Short preview",
            )
            return RawMailDetail(
                header=hdr,
                body_text="Full hydrated archive body from 6 months ago with PO-ARCHIVE-202606",
                body_html="<p>Full hydrated archive body from 6 months ago with PO-ARCHIVE-202606</p>",
                attachments=[],
            )

        def save_attachment_to(self, email_row: dict, att_index: int, dest_path: Path) -> Path:
            return dest_path

        def export_message_to(self, email_row: dict, fmt: str, dest_path: Path) -> Path:
            return dest_path

        def open_in_client(self, email_row: dict, action: str = "view", draft_body: str = "") -> dict:
            return {"ok": True}

        def push_reminder_to_client(self, task_row: dict, temp_dir: Path) -> dict:
            return {"ok": True}

    save_settings(
        tmp_path,
        AppSettings(
            onboarding_completed=True,
            my_emails=["sales3@firm.vn"],
            internal_domains=["firm.vn"],
            detail_hydration_days=90,
        ),
    )
    db = Database(tmp_path / "assistant.db")
    acc_id = db.upsert_account("IMAP", "imap_direct", "sales3@firm.vn", {"host": "imap.firm.vn"}, "pw")
    old_hdr = RawMailHeader(
        message_uid="old-arch-180d",
        connector_type="imap_direct",
        store_id="s1",
        folder_id="INBOX",
        entry_id="101",
        internet_msg_id="<arch-1@cust.com>",
        in_reply_to="",
        conversation_topic="Old June Order",
        subject="Old June Order",
        sender_name="Old Buyer",
        sender_email="buyer@oldcust.com",
        to_recipients=[{"name": "Me", "email": "sales3@firm.vn"}],
        cc_recipients=[],
        received_at_iso="2026-06-15T08:00:00Z",
        has_attachments=False,
        preview_text="Short preview",
    )
    old_eid = db.upsert_email_header(acc_id, old_hdr, None, "inbound", True, "tk:old")
    assert db.get_email(old_eid)["body_status"] == "preview_only"

    svc = SyncService(data_dir=tmp_path, db=db, connector_factory=lambda _acc: FakeImapArchiveConnector())
    rep = svc.run_sync_cycle(now_dt=datetime(2026, 12, 26, 5, 0, tzinfo=timezone.utc))
    assert rep["details_hydrated"] >= 1
    updated = db.get_email(old_eid)
    assert updated["body_status"] == "hydrated"
    assert "PO-ARCHIVE-202606" in updated["body_text"]
    db.close()


def test_batch_mark_selected_unreplied_emails_as_replied_clears_threads_and_tasks(tmp_path: Path) -> None:
    from outlook_assistant.config import load_settings

    save_settings(
        tmp_path,
        AppSettings(
            onboarding_completed=True,
            my_emails=["sales3@firm.vn"],
            internal_domains=["firm.vn"],
            default_sla_reply_hours=2.0,
            use_business_hours=False,
        ),
    )
    app = create_app(data_dir=tmp_path)
    client = TestClient(app)
    db: Database = app.state.db

    html_txt = client.get("/").text
    assert 'id="btnBatchMarkReplied"' in html_txt
    assert 'id="unrepliedQuickActionBar"' in html_txt

    acc_id = db.upsert_account("IMAP", "imap_direct", "sales3@firm.vn", {}, "")
    c_tpv = db.upsert_customer("INTL PIONEER", primary_domain="intl.pioneer.co.jp")
    c_est = db.upsert_customer("ESTECVINA", primary_domain="estecvina.com")

    def _ins(uid: str, cid: int, sender: str, subj: str, rec_iso: str, tkey: str) -> int:
        hdr = RawMailHeader(
            message_uid=uid,
            connector_type="imap_direct",
            store_id="s1",
            folder_id="INBOX",
            entry_id=uid,
            internet_msg_id=f"<{uid}@cust>",
            in_reply_to="",
            conversation_topic=subj,
            subject=subj,
            sender_name="Buyer",
            sender_email=sender,
            to_recipients=[{"name": "Sales 3", "email": "sales3@firm.vn"}],
            cc_recipients=[],
            received_at_iso=rec_iso,
            has_attachments=False,
            preview_text="Please confirm PO schedule",
        )
        eid = db.upsert_email_header(acc_id, hdr, cid, "inbound", True, tkey)
        db.save_email_analysis(eid, "analyzed", "Confirm PO", "customer_request", "high", [], "", needs_user_reply=True)
        with db._lock:
            db._conn.execute("UPDATE emails SET reply_state = 'unreplied' WHERE id = ?", (eid,))
            db._conn.commit()
        db.upsert_auto_task(
            email_id=eid,
            customer_id=cid,
            title=f"Chưa phản hồi khách: {subj}",
            task_type="reply_sla",
            priority="high",
            due_at="2026-12-25T06:00:00Z",
            remind_at="2026-12-25T06:00:00Z",
            source="sla_tracker",
        )
        return eid

    # Thread 1 has two messages sharing subject_base (even with distinct legacy thread_keys)
    e1_old = _ins("unrep-1a", c_tpv, "mai@intl.pioneer.co.jp", "PIONEER TPV: NEW PO+DO+FC VONMAX 2026.12.21", "2026-12-21T09:18:00Z", "cust:0:legacy-po")
    e1_new = _ins("unrep-1b", c_tpv, "mai@intl.pioneer.co.jp", "RE: PIONEER TPV: NEW PO+DO+FC VONMAX 2026.12.21", "2026-12-21T11:20:00Z", f"cust:{c_tpv}:pioneer-po")
    e2 = _ins("unrep-2", c_est, "thao@estecvina.com", "RE: YOKEWIN CR 2027 Requests", "2026-12-21T10:46:00Z", f"cust:{c_est}:yokewin")
    e3_unselected = _ins("unrep-3", c_est, "thao@estecvina.com", "Urgent Delivery 25.Dec", "2026-12-25T02:00:00Z", f"cust:{c_est}:urgent25")

    # Select only e1_new (representing grouped Thread 1) and e2, leaving e3_unselected unchecked
    res = client.post(
        "/api/emails/batch-mark-handled",
        json={"email_ids": [e1_new, e2], "include_thread": True},
    )
    assert res.status_code == 200
    body = res.json()
    assert body["ok"] is True
    assert body["updated_emails"] == 3  # e1_old + e1_new + e2!
    assert body["counts"]["unreplied"] == 1

    for resolved_id in (e1_old, e1_new, e2):
        em_row = db.get_email(resolved_id)
        assert em_row["user_handled"] == 1
        assert em_row["reply_state"] == "replied"

    assert db.get_email(e3_unselected)["reply_state"] == "unreplied"
    remaining = client.get("/api/emails", params={"view": "unreplied", "group_threads": "true"}).json()["emails"]
    assert [m["id"] for m in remaining] == [e3_unselected]
    assert len(client.get("/api/tasks", params={"status": "open"}).json()["tasks"]) == 1

    # Recomputing SLA states keeps batch-replied threads permanently resolved
    recompute_thread_states_and_sla_tasks(
        db,
        load_settings(tmp_path),
        now_dt=datetime(2026, 12, 26, 6, 0, tzinfo=timezone.utc),
    )
    remaining_after = client.get("/api/emails", params={"view": "unreplied", "group_threads": "true"}).json()["emails"]
    assert [m["id"] for m in remaining_after] == [e3_unselected]


def test_remove_outsider_suggested_emails_from_organization_and_reclassify(tmp_path: Path) -> None:
    save_settings(
        tmp_path,
        AppSettings(
            onboarding_completed=True,
            my_emails=["sales3@vonmax.com.vn"],
            internal_domains=["vonmax.com.vn"],
        ),
    )
    app = create_app(data_dir=tmp_path)
    client = TestClient(app)
    db: Database = app.state.db

    html_txt = client.get("/").text
    assert 'id="btnRemovePickedFromOrg"' in html_txt

    acc_id = db.upsert_account("IMAP", "imap_direct", "sales3@vonmax.com.vn", {}, "")
    c_vonmax = db.upsert_customer("VONMAX", primary_domain="vonmax.com.cn", entity_type="internal")
    db.add_customer_rule(c_vonmax, "email", "sales1@vonmax.com.vn", department="BP Kinh doanh")

    # Simulate an outsider customer email that slipped into VONMAX (locked or via contact/rule)
    leaked_hdr = RawMailHeader(
        message_uid="leaked-cust-1",
        connector_type="imap_direct",
        store_id="s1",
        folder_id="INBOX",
        entry_id="901",
        internet_msg_id="<901@aktrion.example.com>",
        in_reply_to="",
        conversation_topic="RFQ Speaker Frame",
        subject="RFQ Speaker Frame",
        sender_name="Janos Buyer",
        sender_email="janos@aktrion.example.com",
        to_recipients=[{"name": "Sales 1", "email": "sales1@vonmax.com.vn"}],
        cc_recipients=[{"name": "Sales 3", "email": "sales3@vonmax.com.vn"}],
        received_at_iso="2026-12-25T07:00:00Z",
        has_attachments=False,
        preview_text="Please quote speaker frame",
    )
    leaked_eid = db.upsert_email_header(acc_id, leaked_hdr, c_vonmax, "inbound", False, f"cust:{c_vonmax}:rfq")
    with db._lock:
        db._conn.execute("UPDATE emails SET manual_customer_lock = 1 WHERE id = ?", (leaked_eid,))
        db._conn.commit()
    db.upsert_contact(
        email="janos@aktrion.example.com",
        name="Janos Buyer",
        company_name="VONMAX",
        customer_id=c_vonmax,
        entity_type="internal",
    )

    cands_before = [x["email"] for x in client.get(f"/api/customers/{c_vonmax}").json()["customer"]["candidate_emails"]]
    assert "janos@aktrion.example.com" in cands_before

    # User clicks '×' (or batch remove) on janos@aktrion.example.com inside VONMAX's quick suggestions
    r_rem = client.post(
        f"/api/customers/{c_vonmax}/exclude-candidates",
        json={"item_type": "email", "values": ["janos@aktrion.example.com"]},
    )
    assert r_rem.status_code == 200
    assert r_rem.json()["ok"] is True

    # 1. Outsider email is permanently removed from VONMAX's candidate_emails
    cands_after = [x["email"] for x in client.get(f"/api/customers/{c_vonmax}").json()["customer"]["candidate_emails"]]
    assert "janos@aktrion.example.com" not in cands_after
    assert "sales1@vonmax.com.vn" in cands_after

    # 2. The leaked email is preserved in mailbox and automatically reclassified out of VONMAX to AKTRION EXAMPLE!
    moved_mail = db.get_email(leaked_eid)
    assert moved_mail is not None
    assert moved_mail["customer_id"] != c_vonmax
    assert "AKTRION" in (moved_mail["customer_name"] or "").upper()


def test_compact_center_pane_header_collapses_filters_and_org_actions_by_default(tmp_path: Path) -> None:
    import re

    save_settings(tmp_path, AppSettings(onboarding_completed=True))
    app = create_app(data_dir=tmp_path)
    client = TestClient(app)

    html_txt = client.get("/").text
    assert 'id="btnToggleCustActionsMenu"' in html_txt
    assert 'id="custActionsPopover"' in html_txt
    # Advanced filter panel must start collapsed (hidden) by default so email list gets maximum vertical space
    assert re.search(r'id="advEmailFiltersPanel"[^>]*class="[^"]*\bhidden\b', html_txt) or re.search(
        r'class="[^"]*\bhidden\b[^"]*"[^>]*id="advEmailFiltersPanel"',
        html_txt,
    )
    assert 'id="btnToggleAdvFilters"' in html_txt
    assert 'aria-expanded="false"' in html_txt

    css_txt = client.get("/static/styles.css").text
    dept_block = re.search(r"\.dept-pills-row\s*\{([^}]*)\}", css_txt)
    assert dept_block is not None
    assert "nowrap" in dept_block.group(1)


def test_fast_email_click_skips_false_alt_cid_refetch_and_streams_body_html(tmp_path: Path) -> None:
    from outlook_assistant.models import RawMailDetail

    save_settings(tmp_path, AppSettings(onboarding_completed=True, my_emails=["sales3@firm.vn"]))
    app = create_app(data_dir=tmp_path)
    client = TestClient(app)
    db: Database = app.state.db

    imap_calls = {"count": 0}

    def _boom_if_called(*_args, **_kwargs):
        imap_calls["count"] += 1
        raise RuntimeError("Should not reconnect to IMAP when only alt='Description: cid:...' exists")

    acc_id = db.upsert_account("IMAP", "imap_direct", "sales3@firm.vn", {"host": "imap.invalid.local"}, "pw")
    hdr = RawMailHeader(
        message_uid="fast-click-1",
        connector_type="imap_direct",
        store_id="s1",
        folder_id="INBOX",
        entry_id="973",
        internet_msg_id="<973@cust.com>",
        in_reply_to="",
        conversation_topic="Booking QTSGN2658456",
        subject="Booking QTSGN2658456",
        sender_name="Shipper",
        sender_email="ops@shipper.com",
        to_recipients=[{"name": "Sales 3", "email": "sales3@firm.vn"}],
        cc_recipients=[],
        received_at_iso="2026-12-26T01:00:00Z",
        has_attachments=False,
        preview_text="Bảng báo giá chi phí khuôn",
    )
    eid = db.upsert_email_header(acc_id, hdr, None, "inbound", True, "tk:fast973")
    b64_png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="
    outlook_html = (
        f'<p>Bảng báo giá chi phí khuôn lô hàng mới</p>'
        f'<img alt="Description: cid:image004.png@01DAFEEA.2BAF44C0" src="data:image/png;base64,{b64_png}">'
    )
    db.save_email_detail(
        eid,
        RawMailDetail(header=hdr, body_text="Bảng báo giá chi phí khuôn lô hàng mới", body_html=outlook_html, attachments=[]),
    )

    app.state.sync_service._custom_factory = lambda _acc: type(
        "SpyConn", (), {"save_attachment_to": _boom_if_called, "_fetch_raw_rfc822": _boom_if_called}
    )()

    # 1. Lightweight detail fetch excludes multi-MB body_html from JSON and does NOT trigger false CID heal on alt="Description: cid:..."
    r_meta = client.get(f"/api/emails/{eid}", params={"hydrate": "true", "include_html": "false"})
    assert r_meta.status_code == 200
    em_meta = r_meta.json()["email"]
    assert em_meta["has_body_html"] is True
    assert em_meta["body_html"] == ""
    assert imap_calls["count"] == 0

    # 2. Dedicated /body-html stream endpoint serves full HTML document with word highlight while keeping data:image src intact
    r_html = client.get(f"/api/emails/{eid}/body-html", params={"q": "chi phi khuon"})
    assert r_html.status_code == 200
    assert "text/html" in r_html.headers["content-type"]
    html_doc = r_html.text
    assert f"data:image/png;base64,{b64_png}" in html_doc
    assert '<mark class="owa-hl">chi</mark>' in html_doc
    assert '<mark class="owa-hl">khuôn</mark>' in html_doc

    # 3. Frontend app.js uses O(1) row selection highlight and /body-html streaming
    js_txt = client.get("/static/app.js").text
    assert "updateSelectedEmailRowHighlight" in js_txt
    assert "/body-html" in js_txt


def test_compact_right_detail_pane_maximizes_email_reading_space(tmp_path: Path) -> None:
    save_settings(tmp_path, AppSettings(onboarding_completed=True, my_emails=["sales3@firm.vn"]))
    app = create_app(data_dir=tmp_path)
    client = TestClient(app)

    html_txt = client.get("/").text
    css_txt = client.get("/static/styles.css").text
    js_txt = client.get("/static/app.js").text

    # 1. Secondary mail actions are tucked into floating #detailMoreActionsPopover (collapsed by default)
    assert 'id="btnToggleDetailMoreActions"' in html_txt
    assert 'id="detailMoreActionsPopover"' in html_txt
    more_idx = html_txt.index('id="detailMoreActionsPopover"')
    more_tag_start = html_txt.rfind("<", 0, more_idx)
    more_tag_end = html_txt.find(">", more_idx)
    assert "hidden" in html_txt[more_tag_start:more_tag_end]
    more_block = html_txt[more_tag_start : more_tag_start + 2600]
    for sec_btn_id in (
        'id="btnStarEntireThread"',
        'id="btnAssignSingleThread"',
        'id="btnQuickClassifySender"',
        'id="btnOpenOriginalOutlook"',
        'id="btnExportSingleMail"',
        'id="btnReanalyzeSingle"',
    ):
        assert sec_btn_id in more_block

    # 2. AI summary strip is collapsed by default behind #btnToggleAiSummary, and reader focus toggle exists
    assert 'id="btnToggleAiSummary"' in html_txt
    assert 'id="btnToggleCompactReader"' in html_txt
    ai_idx = html_txt.index('id="detailAiBox"')
    ai_tag_start = html_txt.rfind("<", 0, ai_idx)
    ai_tag_end = html_txt.find(">", ai_idx)
    assert "hidden" in html_txt[ai_tag_start:ai_tag_end]

    # 3. Tabs + inline thread stepper share a single compact bar (.detail-nav-bar) and popovers float via position: absolute
    assert "detail-nav-bar" in html_txt
    assert ".detail-more-popover" in css_txt
    assert "position: absolute" in css_txt
    assert ".reader-focus-mode" in css_txt

    # 4. #quickAttStrip in reading view is hidden when an email only has inline signature/embedded images
    assert "isInlineEmbeddedImage" in js_txt
    assert "quickVisibleAtts.length === 0" in js_txt
    assert "reader-focus-mode" in js_txt


def test_electron_bridge_callbacks_host_exe_shortcut_and_single_exe_packaging_config(
    tmp_path: Path, monkeypatch
) -> None:
    from http.server import BaseHTTPRequestHandler, HTTPServer
    import json
    import threading
    from outlook_assistant.desktop_shell import (
        build_electron_bridge_callbacks,
        create_desktop_shortcut,
    )

    bridge_calls: list[tuple[str, dict]] = []
    secret_tok = "bridge-tok-123"

    class _FakeElectronBridge(BaseHTTPRequestHandler):
        def log_message(self, format: str, *args) -> None:  # noqa: A003
            return

        def do_POST(self) -> None:  # noqa: N802
            assert self.headers.get("X-Bridge-Token") == secret_tok
            raw = self.rfile.read(int(self.headers.get("Content-Length", "0") or 0))
            body = json.loads(raw.decode("utf-8") or "{}")
            bridge_calls.append((self.path, body))
            if self.path == "/pick-folder":
                resp = {"ok": True, "path": str(tmp_path / "picked_export_dir")}
            elif self.path == "/pick-pst":
                resp = {"ok": True, "path": str(tmp_path / "archive.pst")}
            else:
                resp = {"ok": True}
            payload = json.dumps(resp).encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "application/json")
            self.send_header("Content-Length", str(len(payload)))
            self.end_headers()
            self.wfile.write(payload)

    srv = HTTPServer(("127.0.0.1", 0), _FakeElectronBridge)
    port = srv.server_address[1]
    t = threading.Thread(target=srv.serve_forever, daemon=True)
    t.start()
    try:
        cbs = build_electron_bridge_callbacks(port, secret_tok)
        assert cbs["pick_folder_fn"]("C:/Downloads") == str(tmp_path / "picked_export_dir")
        assert cbs["pick_pst_fn"]("C:/Users") == str(tmp_path / "archive.pst")
        cbs["show_popup_fn"]([{"id": 1, "title": "Nhắc báo giá"}])
        cbs["focus_main_fn"](42)
        assert [p for p, _ in bridge_calls] == ["/pick-folder", "/pick-pst", "/show-popup", "/focus-main"]
    finally:
        srv.shutdown()
        srv.server_close()

    # Verify OWA_HOST_EXE makes create_desktop_shortcut target the outer Electron .exe
    fake_electron_exe = tmp_path / "OutlookWorkAssistant.exe"
    fake_electron_exe.write_bytes(b"MZ-ELECTRON-HOST")
    fake_desktop = tmp_path / "Desktop"
    monkeypatch.setenv("OWA_HOST_EXE", str(fake_electron_exe))
    lnk = create_desktop_shortcut(desktop_dir_override=fake_desktop)
    assert lnk.is_file()
    # Read back via ASCII temp copy because WScript.Shell.CreateShortCut uses Win32 ANSI API on 'ợ'
    ascii_read_copy = fake_desktop / "readback_check.lnk"
    ascii_read_copy.write_bytes(lnk.read_bytes())
    import win32com.client

    sc = win32com.client.Dispatch("WScript.Shell").CreateShortCut(str(ascii_read_copy))
    assert Path(sc.Targetpath).resolve() == fake_electron_exe.resolve()

    # Verify electron/package.json & electron/main.js exist and configure single-file NSIS one-click .exe bundling backend
    repo_root = Path(__file__).resolve().parents[1]
    pkg_json_path = repo_root / "electron" / "package.json"
    main_js_path = repo_root / "electron" / "main.js"
    assert pkg_json_path.is_file()
    assert main_js_path.is_file()
    pkg = json.loads(pkg_json_path.read_text(encoding="utf-8"))
    assert pkg["build"]["nsis"]["oneClick"] is True
    assert pkg["build"]["nsis"]["runAfterFinish"] is True
    assert pkg["build"]["nsis"]["perMachine"] is False
    extra_froms = [x["from"] for x in pkg["build"]["extraResources"]]
    assert "../dist/OutlookWorkAssistant" in extra_froms


def test_filter_sender_recipient_autocomplete_displays_pure_email_without_company_or_dept_clutter(
    tmp_path: Path,
) -> None:
    save_settings(tmp_path, AppSettings(onboarding_completed=True, my_emails=["sales3@firm.vn"]))
    app = create_app(data_dir=tmp_path)
    client = TestClient(app)

    js_txt = client.get("/static/app.js").text
    css_txt = client.get("/static/styles.css").text

    fn_start = js_txt.index("function wireFilterContactAutocomplete")
    fn_end = js_txt.index("let searchTimer = null;", fn_start)
    fn_body = js_txt[fn_start:fn_end]

    # Must render pure email address with .filter-mail-only-text and NO company/department meta span inside filter dropdown
    assert "filter-mail-only-text" in fn_body
    assert "rightSpan" not in fn_body
    assert "`${c.name} <${c.email}>`" not in fn_body

    # CSS must widen .adv-filter-cell .contact-suggest-dropdown and right-align #filterRecipientSuggest so full emails are visible
    assert "#filterRecipientSuggest" in css_txt
    assert ".filter-mail-only-text" in css_txt


















