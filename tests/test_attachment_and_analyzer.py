from __future__ import annotations

from datetime import datetime, timedelta, timezone
import json
from pathlib import Path
import docx
import httpx
import openpyxl

from outlook_assistant.analyzer import (
    analyze_email,
    analyze_email_offline,
    detect_best_gemini_model,
    rank_gemini_models,
)
from outlook_assistant.attachment_reader import (
    extract_text_from_file,
    extract_with_temp_cleanup,
    is_inline_signature_noise,
)
from outlook_assistant.config import AppSettings

TZ_VN = timezone(timedelta(hours=7))


def test_inline_signature_noise_detection() -> None:
    assert is_inline_signature_noise("image001.png", 4200, "image001.png@01DB") is True
    assert is_inline_signature_noise("logo_footer.gif", 8000, "") is True
    assert is_inline_signature_noise("PO_Scan_Screenshot.png", 185000, "cid123") is False
    assert is_inline_signature_noise("PO_2026_12.xlsx", 6500, "") is False


def test_extract_xlsx_and_docx_and_temp_cleanup(tmp_path: Path) -> None:
    xlsx_path = tmp_path / "Order_Schedule.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "ShippingPlan"
    ws.append(["PO Number", "Model", "ETD Deadline"])
    ws.append(["PO-2026-7788", "SPK-900", "2026-12-29 15:00"])
    wb.save(xlsx_path)

    xlsx_text = extract_text_from_file(xlsx_path)
    assert "ShippingPlan" in xlsx_text
    assert "PO-2026-7788" in xlsx_text
    assert "2026-12-29" in xlsx_text

    docx_path = tmp_path / "Contract_Note.docx"
    doc = docx.Document()
    doc.add_paragraph("Vui lòng gửi bộ chứng từ gốc trước 16:30 ngày 28/12/2026.")
    tbl = doc.add_table(rows=1, cols=2)
    tbl.rows[0].cells[0].text = "Booking#"
    tbl.rows[0].cells[1].text = "BKG-9921"
    doc.save(docx_path)

    docx_text = extract_text_from_file(docx_path)
    assert "16:30" in docx_text
    assert "BKG-9921" in docx_text

    # Verify extract_with_temp_cleanup removes temporary file immediately after reading
    temp_extract_dir = tmp_path / "temp_extract"
    extracted = extract_with_temp_cleanup(
        temp_dir=temp_extract_dir,
        filename="Secret_PO.docx",
        loader_fn=lambda dest: dest.write_bytes(docx_path.read_bytes()),
    )
    assert "BKG-9921" in extracted
    assert list(temp_extract_dir.iterdir()) == []


def test_offline_nlp_extracts_vietnamese_and_english_tasks_and_skips_newsletters() -> None:
    rec_dt = datetime(2026, 12, 25, 9, 0, tzinfo=TZ_VN)

    res = analyze_email_offline(
        subject="Gấp: Nhờ báo giá và xác nhận lịch giao đơn PO-2026-991",
        body_text="Chào Việt,\nVui lòng gửi báo giá và xác nhận lịch tàu đơn PO-2026-991 trước 16:00 ngày mai giúp mình nhé!",
        attachment_texts="",
        direction="inbound",
        received_at=rec_dt,
    )
    assert res.priority in ("urgent", "high")
    assert res.needs_user_reply is True
    assert "PO-2026-991" in res.extracted_po_or_refs
    assert len(res.tasks) >= 1
    assert res.tasks[0].due_at_iso.startswith("2026-12-26T16:00")
    assert res.suggested_reply != ""

    newsletter = analyze_email_offline(
        subject="Weekly Marketing Promo - 50% Discount",
        body_text="Click here to unsubscribe from our promotional newsletter.",
        attachment_texts="",
        direction="inbound",
        received_at=rec_dt,
        sender_email="no-reply@marketing.example",
    )
    assert newsletter.category == "fyi_newsletter"
    assert newsletter.needs_user_reply is False
    assert newsletter.tasks == []


def test_gemini_model_ranking_and_ai_json_parsing_with_mock_transport() -> None:
    ranked = rank_gemini_models(
        [
            "gemini-2.5-flash",
            "gemini-4-carbon",
            "gemini-helium",
            "gemini-2.5-flash-preview-tts",
            "gemini-embedding-001",
        ]
    )
    assert ranked[0] == "gemini-4-carbon"
    assert "gemini-helium" in ranked[:3]
    assert "gemini-2.5-flash-preview-tts" not in ranked
    assert "gemini-embedding-001" not in ranked

    def handler(request: httpx.Request) -> httpx.Response:
        url = str(request.url)
        if url.endswith("/v1beta/models?pageSize=100"):
            return httpx.Response(
                200,
                json={
                    "models": [
                        {"name": "models/gemini-4-carbon", "supportedGenerationMethods": ["generateContent"]},
                        {"name": "models/gemini-helium", "supportedGenerationMethods": ["generateContent"]},
                    ]
                },
            )
        if "gemini-4-carbon:generateContent" in url:
            return httpx.Response(429, json={"error": {"message": "Quota exceeded"}})
        if "gemini-helium:generateContent" in url:
            body = json.loads(request.content.decode("utf-8"))
            prompt_text = body["contents"][0]["parts"][0]["text"]
            if "Reply OK" in prompt_text:
                return httpx.Response(
                    200,
                    json={"candidates": [{"content": {"parts": [{"text": "OK"}]}}]},
                )
            ai_json = {
                "summary": "Khách yêu cầu gửi Packing List cho PO-888 trước 15h ngày 26/12.",
                "category": "shipping_docs",
                "priority": "urgent",
                "needs_user_reply": True,
                "expects_their_reply": False,
                "extracted_po_or_refs": ["PO-888"],
                "tasks": [
                    {
                        "title": "Gửi Packing List đơn PO-888",
                        "task_type": "todo",
                        "due_at_iso": "2026-12-26T15:00:00+07:00",
                        "remind_before_minutes": 30,
                        "evidence": "Please send PL before 3PM Dec 26",
                    }
                ],
                "suggested_reply": "Dear Customer, we will send the Packing List for PO-888 before 3PM tomorrow.",
            }
            return httpx.Response(
                200,
                json={"candidates": [{"content": {"parts": [{"text": json.dumps(ai_json)}]}}]},
            )
        return httpx.Response(404)

    mock_client = httpx.Client(transport=httpx.MockTransport(handler))
    probe = detect_best_gemini_model(api_key="test-key", provider="gemini", client=mock_client)
    assert probe["ok"] is True
    assert probe["selected_model"] == "gemini-helium"

    settings = AppSettings(ai_enabled=True, ai_provider="gemini", ai_api_key="test-key", ai_model="gemini-helium")
    analysis = analyze_email(
        settings,
        {
            "subject": "Packing List PO-888",
            "sender_name": "John",
            "sender_email": "john@client.com",
            "direction": "inbound",
            "received_at": "2026-12-25T10:00:00+07:00",
            "body_text": "Please send PL for PO-888 before 3PM Dec 26.",
            "attachment_texts": "",
        },
        client=mock_client,
    )
    assert analysis.source == "ai"
    assert analysis.priority == "urgent"
    assert analysis.extracted_po_or_refs == ["PO-888"]
    assert len(analysis.tasks) == 1
    assert analysis.tasks[0].title == "Gửi Packing List đơn PO-888"
