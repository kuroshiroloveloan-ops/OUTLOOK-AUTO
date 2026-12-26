from __future__ import annotations

from email.message import EmailMessage
from pathlib import Path

from fastapi.testclient import TestClient

from outlook_assistant.webapp.app import create_app


def _build_eml_with_file(subject: str, sender: str, filename: str, content: bytes) -> bytes:
    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = sender
    msg["To"] = "me@myfirm.vn"
    msg["Date"] = "Fri, 25 Dec 2026 11:00:00 +0700"
    msg.set_content(f"Vui lòng kiểm tra file {filename} và phản hồi trước 16:00 ngày mai.")
    msg.add_attachment(content, maintype="text", subtype="plain", filename=filename)
    return msg.as_bytes()


def test_webapp_onboarding_eml_import_manual_batch_download_and_export(tmp_path: Path) -> None:
    app = create_app(data_dir=tmp_path)
    client = TestClient(app)

    r_health = client.get("/api/health")
    assert r_health.status_code == 200
    assert r_health.json()["ok"] is True

    # Complete onboarding with file_import / offline mode
    r_onb = client.post(
        "/api/onboarding/complete",
        json={
            "connector_type": "file_import",
            "account_name": "Kho Mail Cục Bộ",
            "email_address": "me@myfirm.vn",
            "my_emails": ["me@myfirm.vn"],
            "internal_domains": ["myfirm.vn"],
            "ai_provider": "offline",
            "selected_folders": [],
        },
    )
    assert r_onb.status_code == 200
    assert r_onb.json()["ok"] is True

    # Upload 2 EML files from 2 corporate contacts
    eml1 = _build_eml_with_file("PO-2026-901 Đặt hàng", " Sato <sato@nippon-client.co.jp>", "PO_901.txt", b"QTY=1000")
    eml2 = _build_eml_with_file("PO-2026-902 Đặt hàng", " Kato <kato@nippon-client.co.jp>", "PO_902.txt", b"QTY=2000")

    r_imp = client.post(
        "/api/import/files",
        files=[
            ("files", ("mail1.eml", eml1, "message/rfc822")),
            ("files", ("mail2.eml", eml2, "message/rfc822")),
        ],
    )
    assert r_imp.status_code == 200
    assert r_imp.json()["imported_count"] == 2

    # Both grouped under 1 customer "NIPPON CLIENT"
    custs = client.get("/api/customers").json()["customers"]
    assert len(custs) == 1
    assert custs[0]["display_name"] == "NIPPON CLIENT"
    assert custs[0]["email_count"] == 2

    # Attachments gallery lists both files; manual download saves into <dest>/<Customer>/<File>
    atts = client.get("/api/attachments").json()["attachments"]
    assert len(atts) == 2
    dl_dir = tmp_path / "ManualDownloads"
    r_dl = client.post(
        "/api/attachments/download",
        json={
            "attachment_ids": [a["id"] for a in atts],
            "target_dir": str(dl_dir),
            "organize_by_customer": True,
        },
    )
    assert r_dl.status_code == 200
    dl_report = r_dl.json()
    assert dl_report["ok"] is True
    assert len(dl_report["saved_files"]) == 2
    assert (dl_dir / "NIPPON CLIENT" / "PO_901.txt").read_bytes() == b"QTY=1000"
    assert (dl_dir / "NIPPON CLIENT" / "PO_902.txt").read_bytes() == b"QTY=2000"

    # Manual batch email export (.eml, .html, .xlsx)
    emails = client.get("/api/emails").json()["emails"]
    email_ids = [e["id"] for e in emails]
    exp_dir = tmp_path / "ManualMailExport"
    for fmt in ("eml", "html", "xlsx"):
        r_exp = client.post(
            "/api/emails/export",
            json={"email_ids": email_ids, "format": fmt, "target_dir": str(exp_dir)},
        )
        assert r_exp.status_code == 200
        assert r_exp.json()["ok"] is True
        assert len(r_exp.json()["saved_files"]) >= 1

    # Tasks created & can be completed
    tasks = client.get("/api/tasks").json()["tasks"]
    assert len(tasks) >= 2
    tid = tasks[0]["id"]
    assert client.post(f"/api/tasks/{tid}/complete").json()["ok"] is True

    brief = client.get("/api/briefing").json()
    assert brief["ok"] is True
    assert brief["counts"]["total_emails"] == 2


def test_modern_web_ui_assets_dialogs_sandbox_and_tray_icon(tmp_path: Path) -> None:
    from outlook_assistant.desktop_shell import build_tray_icon_image

    app = create_app(data_dir=tmp_path)
    client = TestClient(app)

    index_resp = client.get("/")
    assert index_resp.status_code == 200
    html_txt = index_resp.text
    assert 'id="onboardingDialog"' in html_txt
    assert 'id="settingsDialog"' in html_txt
    assert 'id="briefingDialog"' in html_txt
    assert 'id="downloadDialog"' in html_txt
    assert 'closedby="any"' in html_txt
    assert 'role="dialog"' not in html_txt
    assert 'aria-modal="true"' not in html_txt
    assert 'id="emailBodyFrame"' in html_txt
    assert 'sandbox=""' in html_txt
    assert "<svg" in html_txt

    popup_resp = client.get("/popup")
    assert popup_resp.status_code == 200
    assert "reminderList" in popup_resp.text

    css_resp = client.get("/static/styles.css")
    assert css_resp.status_code == 200
    assert "dialog:modal" in css_resp.text
    assert "overscroll-behavior: contain" in css_resp.text
    assert "grid-template-columns: minmax(0, 1fr) minmax(0, 1fr)" in css_resp.text
    assert "overflow-x: hidden" in css_resp.text
    assert "--color-primary" in css_resp.text

    js_resp = client.get("/static/app.js")
    assert js_resp.status_code == 200
    assert "HTMLDialogElement.prototype" in js_resp.text
    assert "/api/events" in js_resp.text

    icon_img = build_tray_icon_image()
    assert icon_img.size == (64, 64)

    from outlook_assistant.desktop_shell import create_desktop_shortcut, ensure_ico_file

    ico_out = ensure_ico_file(tmp_path)
    assert ico_out.is_file()
    assert ico_out.stat().st_size > 1000
    lnk_out = create_desktop_shortcut(
        target_path=ico_out,
        ico_path=ico_out,
        desktop_dir_override=tmp_path,
    )
    assert lnk_out.is_file()
    assert lnk_out.name == "Trợ Lý Outlook AI.lnk"

