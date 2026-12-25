from __future__ import annotations

from email.message import EmailMessage
from pathlib import Path

from outlook_assistant.connectors.classic_com import ClassicOutlookComConnector
from outlook_assistant.connectors.file_importer import parse_eml_bytes, save_attachment_from_eml
from outlook_assistant.exporters import (
    batch_export_emails_to_xlsx,
    build_eml_bytes_from_record,
    build_html_export_from_record,
    build_ics_calendar_file,
    resolve_collision_safe_path,
    sanitize_windows_filename,
)


def _make_sample_eml_bytes() -> bytes:
    msg = EmailMessage()
    msg["Subject"] = "Đơn hàng PO-2026-321 & Chứng từ xuất khẩu"
    msg["From"] = "Tanaka Ken <tanaka@pioneer-test.co.jp>"
    msg["To"] = "Sales Team <sales@company-test.vn>"
    msg["Cc"] = "Manager <boss@company-test.vn>"
    msg["Message-ID"] = "<msg-321@pioneer-test.co.jp>"
    msg["Date"] = "Fri, 25 Dec 2026 10:15:00 +0700"
    msg.set_content("Xin chào, gửi kèm bảng kê chi tiết đơn hàng PO-2026-321.")
    msg.add_alternative(
        "<html><body><p>Xin chào, gửi kèm <b>bảng kê chi tiết</b> đơn hàng PO-2026-321.</p></body></html>",
        subtype="html",
    )
    msg.add_attachment(
        b"PO,QTY\nPO-2026-321,500\n",
        maintype="text",
        subtype="csv",
        filename="PO_2026_321.csv",
    )
    return msg.as_bytes()


def test_windows_filename_sanitization_and_collision_numbering(tmp_path: Path) -> None:
    assert sanitize_windows_filename(r"..\..\Windows\System32\evil.exe") == "evil.exe"
    assert sanitize_windows_filename('PO:2026/12*Draft?"A"<B>|C.xlsx') == "PO_2026_12_Draft_A_B_C.xlsx"
    assert sanitize_windows_filename("CON.txt") == "_CON.txt"

    p1 = resolve_collision_safe_path(tmp_path, "Invoice.pdf")
    p1.write_bytes(b"1")
    p2 = resolve_collision_safe_path(tmp_path, "Invoice.pdf")
    p2.write_bytes(b"2")
    p3 = resolve_collision_safe_path(tmp_path, "Invoice.pdf")

    assert p1.name == "Invoice.pdf"
    assert p2.name == "Invoice (1).pdf"
    assert p3.name == "Invoice (2).pdf"


def test_eml_parsing_attachment_extraction_and_html_ics_xlsx_exports(tmp_path: Path) -> None:
    eml_bytes = _make_sample_eml_bytes()
    eml_file = tmp_path / "sample.eml"
    eml_file.write_bytes(eml_bytes)

    detail = parse_eml_bytes(eml_bytes, message_uid="file:sample", source_path=str(eml_file))
    assert detail.header.subject == "Đơn hàng PO-2026-321 & Chứng từ xuất khẩu"
    assert detail.header.sender_email == "tanaka@pioneer-test.co.jp"
    assert "bảng kê chi tiết" in detail.body_text
    assert len(detail.attachments) == 1
    assert detail.attachments[0].filename == "PO_2026_321.csv"

    saved_att = tmp_path / "out_att" / "PO_2026_321.csv"
    save_attachment_from_eml(eml_file, att_index=0, dest_path=saved_att)
    assert saved_att.read_text(encoding="utf-8").startswith("PO,QTY")

    # Export reconstructed .eml, .html, .ics, and .xlsx report
    record = {
        "id": 1,
        "subject": detail.header.subject,
        "sender_name": detail.header.sender_name,
        "sender_email": detail.header.sender_email,
        "recipients": {"to": detail.header.to_recipients, "cc": detail.header.cc_recipients},
        "received_at": detail.header.received_at_iso,
        "customer_name": "PIONEER TEST",
        "direction": "inbound",
        "ai_priority": "urgent",
        "reply_state": "unreplied",
        "ai_summary": "Khách gửi CSV đơn PO-2026-321",
        "body_text": detail.body_text,
        "body_html": detail.body_html,
    }
    rebuilt_eml = build_eml_bytes_from_record(record, [(saved_att.name, saved_att.read_bytes())])
    reparsed = parse_eml_bytes(rebuilt_eml, message_uid="rebuilt:1")
    assert reparsed.header.subject == detail.header.subject
    assert len(reparsed.attachments) == 1

    html_out = build_html_export_from_record(record)
    assert "PO-2026-321" in html_out
    assert "tanaka@pioneer-test.co.jp" in html_out

    ics_path = build_ics_calendar_file(
        {
            "id": 99,
            "title": "Họp chốt lịch xuất hàng PO-2026-321",
            "description": "Kiểm tra container",
            "due_at": "2026-12-26T15:00:00+07:00",
        },
        tmp_path / "meeting.ics",
    )
    ics_txt = ics_path.read_text(encoding="utf-8")
    assert "BEGIN:VCALENDAR" in ics_txt
    assert "PO-2026-321" in ics_txt

    xlsx_out = batch_export_emails_to_xlsx([record], tmp_path / "report.xlsx")
    assert xlsx_out.is_file() and xlsx_out.stat().st_size > 1000


def test_classic_com_circuit_breaker_trips_after_two_oom_guard_failures() -> None:
    calls = {"detail": 0}

    def fake_worker_rpc(cmd: str, payload: dict, timeout: float = 5.0) -> dict:
        if cmd == "fetch_detail":
            calls["detail"] += 1
            raise TimeoutError("Outlook Object Model Guard modal blocked > 5s")
        return {"ok": True}

    conn = ClassicOutlookComConnector(rpc_runner=fake_worker_rpc)
    assert conn.oom_guarded is False

    d1 = conn.fetch_full_detail({"store_id": "s1", "entry_id": "e1", "preview_text": "Preview 1"})
    assert d1.body_status == "oom_guarded"
    assert conn.oom_guarded is False  # 1st strike

    d2 = conn.fetch_full_detail({"store_id": "s1", "entry_id": "e2", "preview_text": "Preview 2"})
    assert d2.body_status == "oom_guarded"
    assert conn.oom_guarded is True  # 2nd consecutive strike trips circuit-breaker!

    # 3rd background call short-circuits immediately without invoking blocked COM RPC
    d3 = conn.fetch_full_detail(
        {"store_id": "s1", "entry_id": "e3", "preview_text": "Preview 3"},
        is_background=True,
    )
    assert d3.body_status == "oom_guarded"
    assert d3.body_text == "Preview 3"
    assert calls["detail"] == 2


def test_com_table_iter_uses_get_next_row_when_get_rows_unsupported_and_skips_trash() -> None:
    from outlook_assistant.connectors.classic_com import _iter_com_table_rows, _should_skip_folder

    assert _should_skip_folder("Trash") is True
    assert _should_skip_folder("spam") is True
    assert _should_skip_folder("Drafts (This computer only)") is True
    assert _should_skip_folder("Deleted Items") is True
    assert _should_skip_folder("Inbox") is False
    assert _should_skip_folder("Sent") is False

    class FakeRow:
        def __init__(self, vals):
            self._vals = vals

        def GetValues(self):
            return self._vals

    class FakeDynamicTable:
        def __init__(self, rows):
            self._rows = list(rows)
            self._idx = 0

        @property
        def EndOfTable(self):
            return self._idx >= len(self._rows)

        def GetRows(self, _n):
            raise RuntimeError("GetTable.GetRows dynamic SAFEARRAY unsupported")

        def GetNextRow(self):
            if self.EndOfTable:
                return None
            r = FakeRow(self._rows[self._idx])
            self._idx += 1
            return r

    tbl = FakeDynamicTable([("e1", "Subj 1"), ("e2", "Subj 2"), ("e3", "Subj 3")])
    collected = list(_iter_com_table_rows(tbl, max_rows=2))
    assert collected == [("e1", "Subj 1"), ("e2", "Subj 2")]


def test_com_worker_cli_file_ipc_works_when_stdin_stdout_are_none(tmp_path: Path, monkeypatch) -> None:
    import json
    import sys
    import outlook_assistant.connectors.classic_com as cmod

    # Simulate PyInstaller console=False (runw.exe / pythonw.exe) where stdin & stdout are None!
    monkeypatch.setattr(sys, "stdin", None)
    monkeypatch.setattr(sys, "stdout", None)
    monkeypatch.setattr(
        cmod,
        "execute_com_operation_in_process",
        lambda cmd, payload: {"ok": True, "echo_cmd": cmd, "echo_payload": payload},
    )

    req_file = tmp_path / "req.json"
    resp_file = tmp_path / "resp.json"
    req_file.write_text("\ufeff" + json.dumps({"cmd": "test_connection", "payload": {"x": 1}}), encoding="utf-8")

    rc = cmod.run_com_worker_cli(["--com-worker", "--req-file", str(req_file), "--resp-file", str(resp_file)])
    assert rc == 0
    out = json.loads(resp_file.read_text(encoding="utf-8"))
    assert out["ok"] is True
    assert out["echo_cmd"] == "test_connection"


