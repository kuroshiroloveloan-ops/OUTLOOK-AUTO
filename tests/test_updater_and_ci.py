from __future__ import annotations

import hashlib
import json
from pathlib import Path
import time

from fastapi.testclient import TestClient
import httpx

from outlook_assistant.config import AppSettings, load_settings, save_settings
from outlook_assistant.models import RawMailHeader
from outlook_assistant.updater import AppUpdater, is_newer_version, parse_semver_tuple
from outlook_assistant.webapp.app import create_app


def test_semver_comparison_handles_v_prefix_and_build_numbers() -> None:
    assert parse_semver_tuple("v1.1.12") == (1, 1, 12)
    assert is_newer_version("v1.1.1", "1.1.0") is True
    assert is_newer_version("1.1.10", "1.1.2") is True
    assert is_newer_version("1.1.0", "1.1.0") is False
    assert is_newer_version("v1.0.99", "1.1.0") is False


def test_updater_check_latest_release_and_office_nat_rate_limit_fallback(tmp_path: Path) -> None:
    fake_sha = "A" * 64

    def _api_ok_handler(request: httpx.Request) -> httpx.Response:
        assert "/releases/latest" in str(request.url)
        return httpx.Response(
            200,
            json={
                "tag_name": "v1.1.8",
                "name": "Build v1.1.8",
                "html_url": "https://github.com/kuroshiroloveloan-ops/OUTLOOK-AUTO/releases/tag/v1.1.8",
                "published_at": "2026-12-26T08:00:00Z",
                "body": f"Cải tiến tốc độ đọc mail\n- **SHA-256:** `{fake_sha}`",
                "assets": [
                    {
                        "name": "OutlookWorkAssistant-Setup.exe",
                        "size": 124900000,
                        "browser_download_url": "https://github.com/kuroshiroloveloan-ops/OUTLOOK-AUTO/releases/download/v1.1.8/OutlookWorkAssistant-Setup.exe",
                    }
                ],
            },
        )

    up1 = AppUpdater(
        current_version="1.1.0",
        repo="kuroshiroloveloan-ops/OUTLOOK-AUTO",
        download_dir=tmp_path / "up1",
        transport=httpx.MockTransport(_api_ok_handler),
    )
    info1 = up1.check_latest_release()
    assert info1["ok"] is True
    assert info1["update_available"] is True
    assert info1["latest_version"] == "1.1.8"
    assert info1["expected_sha256"] == fake_sha
    assert info1["download_url"].endswith("/OutlookWorkAssistant-Setup.exe")

    # Simulate 403 GitHub API rate limit on shared office IP -> fallback to web 302 redirect
    def _rate_limited_handler(request: httpx.Request) -> httpx.Response:
        url = str(request.url)
        if "api.github.com" in url:
            return httpx.Response(403, json={"message": "API rate limit exceeded"})
        if url.endswith("/releases/latest"):
            return httpx.Response(
                302,
                headers={"Location": "https://github.com/kuroshiroloveloan-ops/OUTLOOK-AUTO/releases/tag/v1.1.9"},
            )
        return httpx.Response(404)

    up2 = AppUpdater(
        current_version="1.1.0",
        repo="kuroshiroloveloan-ops/OUTLOOK-AUTO",
        download_dir=tmp_path / "up2",
        transport=httpx.MockTransport(_rate_limited_handler),
    )
    info2 = up2.check_latest_release()
    assert info2["ok"] is True
    assert info2["update_available"] is True
    assert info2["latest_version"] == "1.1.9"
    assert info2["download_url"].endswith("/v1.1.9/OutlookWorkAssistant-Setup.exe")


def test_in_app_update_downloads_verifies_spawns_upgrade_and_preserves_user_data(tmp_path: Path) -> None:
    fake_pe_bytes = b"MZ" + (b"\x90" * 4096) + b"OUTLOOK-SETUP-PAYLOAD"
    good_sha = hashlib.sha256(fake_pe_bytes).hexdigest().upper()

    launched_installers: list[Path] = []
    quit_triggered = {"count": 0}

    def _mock_github(request: httpx.Request) -> httpx.Response:
        url = str(request.url)
        if "api.github.com" in url and url.endswith("/releases/latest"):
            return httpx.Response(
                200,
                json={
                    "tag_name": "v99.0.1",
                    "name": "Trợ Lý Outlook AI v99.0.1",
                    "html_url": "https://github.com/kuroshiroloveloan-ops/OUTLOOK-AUTO/releases/tag/v99.0.1",
                    "body": f"Bản mới tự động\nSHA-256: `{good_sha}`",
                    "assets": [
                        {
                            "name": "OutlookWorkAssistant-Setup.exe",
                            "size": len(fake_pe_bytes),
                            "browser_download_url": "https://objects.githubusercontent.com/OutlookWorkAssistant-Setup.exe",
                        }
                    ],
                },
            )
        if "OutlookWorkAssistant-Setup.exe" in url:
            return httpx.Response(
                200,
                content=fake_pe_bytes,
                headers={"Content-Length": str(len(fake_pe_bytes))},
            )
        return httpx.Response(404)

    # Pre-populate user settings & synced email history to verify 100% preservation
    save_settings(
        tmp_path,
        AppSettings(onboarding_completed=True, my_emails=["colleague@vonmax.com.vn"], internal_domains=["vonmax.com.vn"]),
    )
    app = create_app(
        data_dir=tmp_path,
        quit_app_fn=lambda: quit_triggered.__setitem__("count", quit_triggered["count"] + 1),
    )
    db = app.state.db
    acc_id = db.upsert_account("IMAP", "imap_direct", "colleague@vonmax.com.vn", {"host": "mail.vonmax.com.vn"}, "secret")
    saved_eid = db.upsert_email_header(
        acc_id,
        RawMailHeader(
            message_uid="keep-history-1",
            connector_type="imap_direct",
            store_id="s1",
            folder_id="INBOX",
            entry_id="101",
            internet_msg_id="<101@cust.com>",
            in_reply_to="",
            conversation_topic="PO Keep History",
            subject="PO Keep History",
            sender_name="Customer",
            sender_email="buyer@cust.com",
            to_recipients=[{"name": "Colleague", "email": "colleague@vonmax.com.vn"}],
            received_at_iso="2026-12-26T02:00:00Z",
            preview_text="Important PO history must stay intact",
        ),
        None,
        "inbound",
        True,
        "tk:keep101",
    )

    # Inject mock transport & spy trampoline launcher into app.state.updater
    updater: AppUpdater = app.state.updater
    updater._transport = httpx.MockTransport(_mock_github)
    updater._download_dir = tmp_path / "updates_dl"
    updater._trampoline_launcher = lambda exe_p, _e_pid, _b_pid: launched_installers.append(Path(exe_p))
    updater._quit_delay_sec = 0.05

    client = TestClient(app)
    r_chk = client.get("/api/update/check")
    assert r_chk.status_code == 200
    assert r_chk.json()["update_available"] is True
    assert r_chk.json()["latest_version"] == "99.0.1"

    r_inst = client.post("/api/update/install", json={})
    assert r_inst.status_code == 200

    deadline = time.monotonic() + 5.0
    final_status = {}
    while time.monotonic() < deadline:
        final_status = client.get("/api/update/status").json()
        if final_status.get("phase") in ("launching_installer", "done", "error"):
            break
        time.sleep(0.05)

    assert final_status.get("phase") in ("launching_installer", "done"), final_status
    time.sleep(0.12)
    assert len(launched_installers) == 1
    assert launched_installers[0].is_file()
    assert launched_installers[0].read_bytes() == fake_pe_bytes
    assert quit_triggered["count"] == 1

    # Confirm user's configuration & synced email history remain 100% untouched!
    assert load_settings(tmp_path).my_emails == ["colleague@vonmax.com.vn"]
    assert db.get_email(saved_eid)["subject"] == "PO Keep History"

    # Also verify corrupted / tampered download is rejected and NEVER executed
    launched_installers.clear()
    quit_triggered["count"] = 0

    def _corrupt_github(request: httpx.Request) -> httpx.Response:
        url = str(request.url)
        if url.endswith("/releases/latest"):
            return httpx.Response(
                200,
                json={
                    "tag_name": "v99.0.2",
                    "body": f"SHA-256: `{'F' * 64}`",
                    "assets": [
                        {
                            "name": "OutlookWorkAssistant-Setup.exe",
                            "size": len(fake_pe_bytes),
                            "browser_download_url": "https://objects.githubusercontent.com/OutlookWorkAssistant-Setup.exe",
                        }
                    ],
                },
            )
        return httpx.Response(200, content=fake_pe_bytes)

    bad_updater = AppUpdater(
        current_version="1.1.0",
        download_dir=tmp_path / "bad_dl",
        transport=httpx.MockTransport(_corrupt_github),
        trampoline_launcher=lambda exe_p, _e, _b: launched_installers.append(Path(exe_p)),
        quit_app_fn=lambda: quit_triggered.__setitem__("count", quit_triggered["count"] + 1),
    )
    bad_updater.start_download_and_install()
    deadline = time.monotonic() + 5.0
    while time.monotonic() < deadline:
        st = bad_updater.get_status()
        if st["phase"] in ("error", "done", "launching_installer"):
            break
        time.sleep(0.05)
    assert bad_updater.get_status()["phase"] == "error"
    assert launched_installers == []
    assert quit_triggered["count"] == 0


def test_ui_update_controls_and_github_actions_auto_release_workflow_exist(tmp_path: Path) -> None:
    save_settings(tmp_path, AppSettings(onboarding_completed=True))
    app = create_app(data_dir=tmp_path)
    client = TestClient(app)

    health = client.get("/api/health").json()
    assert "app_version" in health and health["app_version"]

    html_txt = client.get("/").text
    assert 'id="btnCheckAppUpdate"' in html_txt
    assert 'id="updateDialog"' in html_txt
    assert 'id="btnStartSelfUpdate"' in html_txt

    repo_root = Path(__file__).resolve().parents[1]
    pkg = json.loads((repo_root / "electron" / "package.json").read_text(encoding="utf-8"))
    assert pkg["build"]["nsis"]["artifactName"] == "OutlookWorkAssistant-Setup.exe"

    main_js = (repo_root / "electron" / "main.js").read_text(encoding="utf-8")
    assert "/quit-for-update" in main_js
    assert "mainWindow.maximize()" in main_js

    desktop_shell_py = (repo_root / "src" / "outlook_assistant" / "desktop_shell.py").read_text(encoding="utf-8")
    assert "maximized=not args.smoke_test" in desktop_shell_py

    wf_path = repo_root / ".github" / "workflows" / "release-exe.yml"
    assert wf_path.is_file()
    wf_txt = wf_path.read_text(encoding="utf-8")
    assert "branches:" in wf_txt and "main" in wf_txt
    assert "contents: write" in wf_txt
    assert "OutlookWorkAssistant-Setup.exe" in wf_txt
    assert "OutlookWorkAssistant-Portable.exe" in wf_txt


def test_shared_org_rules_zero_plaintext_leak_and_automatic_colleague_classification(tmp_path: Path) -> None:
    from outlook_assistant.customer_resolver import reapply_all_classification_rules
    from outlook_assistant.db import Database
    from outlook_assistant.shared_rules import load_default_org_rules_path, sync_shared_org_rules_with_db

    rules_file = load_default_org_rules_path()
    assert rules_file is not None and rules_file.is_file()
    raw_txt = rules_file.read_text(encoding="utf-8")

    # 1. Privacy guarantee for public GitHub repo: ZERO '@' emails or plain-text company domains in default_org_rules.json!
    assert "@" not in raw_txt
    for sensitive in ("estecvina", "pioneer", "vonmax.com", "foster.co", "tranthao", "dhslogistics", "gmail.com"):
        assert sensitive not in raw_txt.lower()

    # 2. Brand-new colleague machine receiving VONMAX customer/internal emails automatically unlocks & applies org + department rules!
    db = Database(tmp_path / "colleague.db")
    acc_id = db.upsert_account("Colleague IMAP", "imap_direct", "sales2@vonmax.com.vn", {"host": "mail.vonmax.com.vn"}, "pw")
    samples = [
        ("m1", "tranthao@estecvina.com", "sales2@vonmax.com.vn", "PO YOKEWIN"),
        ("m2", "ha_bui@intl.pioneer.co.jp", "sales2@vonmax.com.vn", "TPV New PO"),
        ("m3", "ops@dhslogistics.vn", "sales2@vonmax.com.vn", "Arrival Notice"),
        ("m4", "pmc@vonmax.com.vn", "sales2@vonmax.com.vn", "Lịch giao hàng"),
    ]
    eids: dict[str, int] = {}
    for uid, sender, recip, subj in samples:
        eids[uid] = db.upsert_email_header(
            acc_id,
            RawMailHeader(
                message_uid=uid,
                connector_type="imap_direct",
                store_id="s1",
                folder_id="INBOX",
                entry_id=uid,
                internet_msg_id=f"<{uid}@test>",
                in_reply_to="",
                conversation_topic=subj,
                subject=subj,
                sender_name="",
                sender_email=sender,
                to_recipients=[{"name": "", "email": recip}],
                received_at_iso="2026-12-26T03:00:00Z",
                preview_text=subj,
            ),
            None,
            "inbound",
            True,
            f"tk:{uid}",
        )

    unlocked = sync_shared_org_rules_with_db(db, rules_file)
    assert unlocked >= 4
    reapply_all_classification_rules(db, ["sales2@vonmax.com.vn"], ["vonmax.com.vn"])

    em_evs = db.get_email(eids["m1"])
    assert em_evs["customer_name"] == "ESTEC EVS"
    assert em_evs["customer_entity_type"] == "customer"
    assert em_evs["department"] == "BP Mua hàng"

    em_tpv = db.get_email(eids["m2"])
    assert em_tpv["customer_name"] == "PIONEER TPV"
    assert em_tpv["customer_entity_type"] == "customer"

    em_dhs = db.get_email(eids["m3"])
    assert em_dhs["customer_name"] == "DHS LOGISTICS"
    assert em_dhs["customer_entity_type"] == "supplier"

    em_vm = db.get_email(eids["m4"])
    assert em_vm["customer_name"] == "VONMAX"
    assert em_vm["customer_entity_type"] == "internal"
    assert em_vm["department"] == "BP Sản xuất"

    # 3. Non-destructive guarantee: if colleague customizes tranthao@estecvina.com department, re-sync preserves their override and reports 0 newly unlocked rules!
    db.add_customer_rule(em_evs["customer_id"], "email", "tranthao@estecvina.com", "BP Mua hàng Riêng")
    assert sync_shared_org_rules_with_db(db, rules_file) == 0
    reapply_all_classification_rules(db, ["sales2@vonmax.com.vn"], ["vonmax.com.vn"])
    assert db.get_email(eids["m1"])["department"] == "BP Mua hàng Riêng"
    db.close()


def test_dual_portable_and_setup_exe_targets_and_1366_topbar_no_overflow(tmp_path: Path) -> None:
    repo_root = Path(__file__).resolve().parents[1]
    pkg = json.loads((repo_root / "electron" / "package.json").read_text(encoding="utf-8"))
    win_targets = [t["target"] if isinstance(t, dict) else t for t in pkg["build"]["win"]["target"]]
    assert "nsis" in win_targets
    assert "portable" in win_targets
    assert pkg["build"]["portable"]["artifactName"] == "OutlookWorkAssistant-Portable.exe"

    # Portable self-updater prefers OutlookWorkAssistant-Portable.exe when running in portable mode
    fake_portable_pe = b"MZ" + (b"\x90" * 2048) + b"PORTABLE-PAYLOAD"
    portable_target = tmp_path / "OutlookWorkAssistant-Portable.exe"
    portable_target.write_bytes(b"MZ-OLD-PORTABLE")
    swapped: list[tuple[Path, Path]] = []

    def _mock_dual_rel(request: httpx.Request) -> httpx.Response:
        url = str(request.url)
        if url.endswith("/releases/latest"):
            return httpx.Response(
                200,
                json={
                    "tag_name": "v99.1.0",
                    "body": "Dual release",
                    "assets": [
                        {
                            "name": "OutlookWorkAssistant-Setup.exe",
                            "size": 1000,
                            "browser_download_url": "https://objects.githubusercontent.com/OutlookWorkAssistant-Setup.exe",
                        },
                        {
                            "name": "OutlookWorkAssistant-Portable.exe",
                            "size": len(fake_portable_pe),
                            "browser_download_url": "https://objects.githubusercontent.com/OutlookWorkAssistant-Portable.exe",
                        },
                    ],
                },
            )
        if "OutlookWorkAssistant-Portable.exe" in url:
            return httpx.Response(200, content=fake_portable_pe)
        return httpx.Response(404)

    up_port = AppUpdater(
        current_version="1.1.0",
        download_dir=tmp_path / "port_dl",
        is_portable=True,
        portable_exe_path=portable_target,
        transport=httpx.MockTransport(_mock_dual_rel),
        portable_swap_launcher=lambda src, dst, _e, _b: swapped.append((Path(src), Path(dst))),
    )
    rel_info = up_port.check_latest_release()
    assert rel_info["asset_name"] == "OutlookWorkAssistant-Portable.exe"
    up_port.start_download_and_install()
    deadline = time.monotonic() + 5.0
    while time.monotonic() < deadline:
        if up_port.get_status()["phase"] in ("launching_installer", "done", "error"):
            break
        time.sleep(0.05)
    assert len(swapped) == 1
    assert swapped[0][1] == portable_target

    # Verify topbar update button never expands to a long overflow label on 1366x768 screens
    save_settings(tmp_path / "web", AppSettings(onboarding_completed=True))
    client = TestClient(create_app(data_dir=tmp_path / "web"))
    js_txt = client.get("/static/app.js").text
    assert "Có bản mới v${info.latest_version}!" not in js_txt


def test_minimal_direct_update_ui_removes_release_notes_clutter(tmp_path: Path) -> None:
    save_settings(tmp_path, AppSettings(onboarding_completed=True))
    client = TestClient(create_app(data_dir=tmp_path))

    html_txt = client.get("/").text
    # Essential direct-update elements remain
    assert 'id="btnCheckAppUpdate"' in html_txt
    assert 'id="updateDialog"' in html_txt
    assert 'id="btnStartSelfUpdate"' in html_txt
    assert 'id="updProgressWrap"' in html_txt

    # Verbose release-notes & multi-card clutter MUST NOT exist in UI
    assert "updNotesWrap" not in html_txt
    assert "updReleaseNotesBox" not in html_txt
    assert "Thông tin bản phát hành mới nhất" not in html_txt
    assert "update-safe-note" not in html_txt

    js_txt = client.get("/static/app.js").text
    assert "info.release_notes" not in js_txt
    assert "startDirectSelfUpdate" in js_txt


