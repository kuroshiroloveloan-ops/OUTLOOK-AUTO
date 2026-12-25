from __future__ import annotations

from datetime import datetime, timezone
import html
import ntpath
from pathlib import Path
import posixpath
import re
from typing import Any

from outlook_assistant.models import BatchExportReport
from outlook_assistant.security import sanitize_email_html

_ILLEGAL_WIN_CHARS_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]+')
_RESERVED_WIN_NAMES = {
    "CON",
    "PRN",
    "AUX",
    "NUL",
    *(f"COM{i}" for i in range(1, 10)),
    *(f"LPT{i}" for i in range(1, 10)),
}


def sanitize_windows_filename(name: str, fallback: str = "file") -> str:
    raw = (name or "").strip()
    if ".." in raw or re.match(r"^(?:[a-zA-Z]:[\\/]|[\\/])", raw):
        base = posixpath.basename(ntpath.basename(raw))
    else:
        base = raw
    cleaned = _ILLEGAL_WIN_CHARS_RE.sub("_", base)
    cleaned = re.sub(r"_+", "_", cleaned).strip(" .")
    if not cleaned:
        cleaned = fallback

    p = Path(cleaned)
    stem = p.stem
    suffix = p.suffix
    first_token = cleaned.split(".", 1)[0]
    if stem.upper() in _RESERVED_WIN_NAMES or first_token.upper() in _RESERVED_WIN_NAMES:
        return f"_{cleaned}"[:165]
    stem = stem[:140].rstrip(" .") or fallback
    return f"{stem}{suffix[:20]}"


def resolve_collision_safe_path(dest_dir: Path, filename: str) -> Path:
    dest_dir.mkdir(parents=True, exist_ok=True)
    safe_name = sanitize_windows_filename(filename)
    candidate = dest_dir / safe_name
    if not candidate.exists():
        return candidate

    p = Path(safe_name)
    stem = p.stem
    suffix = p.suffix
    for idx in range(1, 5000):
        cand = dest_dir / f"{stem} ({idx}){suffix}"
        if not cand.exists():
            return cand
    return dest_dir / f"{stem}_{int(datetime.now().timestamp())}{suffix}"


def build_eml_bytes_from_record(
    email_row: dict[str, Any],
    attachments_data: list[tuple[str, bytes]] | None = None,
) -> bytes:
    from email.message import EmailMessage
    import mimetypes

    msg = EmailMessage()
    msg["Subject"] = str(email_row.get("subject") or "(Không tiêu đề)")
    s_name = str(email_row.get("sender_name") or "").strip()
    s_email = str(email_row.get("sender_email") or "unknown@local.invalid").strip()
    msg["From"] = f"{s_name} <{s_email}>" if s_name and "@" in s_email else (s_email or s_name or "unknown@local.invalid")

    recips = email_row.get("recipients") or {}
    to_items = recips.get("to") or []
    cc_items = recips.get("cc") or []
    if to_items:
        msg["To"] = ", ".join(
            f"{r.get('name', '').strip()} <{r['email']}>".strip()
            if r.get("email") and "@" in r.get("email", "")
            else (r.get("name") or r.get("email") or "")
            for r in to_items
            if r.get("email") or r.get("name")
        )
    if cc_items:
        msg["Cc"] = ", ".join(
            f"{r.get('name', '').strip()} <{r['email']}>".strip()
            if r.get("email") and "@" in r.get("email", "")
            else (r.get("name") or r.get("email") or "")
            for r in cc_items
            if r.get("email") or r.get("name")
        )

    rec_iso = str(email_row.get("received_at") or "")
    if rec_iso:
        try:
            from email.utils import format_datetime

            dt = datetime.fromisoformat(rec_iso.replace("Z", "+00:00"))
            if dt.tzinfo is None:
                dt = dt.replace(tzinfo=timezone.utc)
            msg["Date"] = format_datetime(dt)
        except Exception:
            pass

    if email_row.get("internet_msg_id"):
        msg["Message-ID"] = str(email_row["internet_msg_id"])

    body_text = str(email_row.get("body_text") or email_row.get("preview_text") or "")
    body_html = str(email_row.get("body_html") or "")
    msg.set_content(body_text or "(Không có nội dung văn bản)")
    if body_html.strip():
        msg.add_alternative(body_html, subtype="html")

    for fname, file_bytes in attachments_data or []:
        mime_type, _ = mimetypes.guess_type(fname)
        if mime_type and "/" in mime_type:
            maintype, subtype = mime_type.split("/", 1)
        else:
            maintype, subtype = "application", "octet-stream"
        msg.add_attachment(file_bytes, maintype=maintype, subtype=subtype, filename=fname)

    return msg.as_bytes()


def build_html_export_from_record(email_row: dict[str, Any]) -> str:
    subj = html.escape(str(email_row.get("subject") or "(Không tiêu đề)"))
    sender = html.escape(f"{email_row.get('sender_name', '')} <{email_row.get('sender_email', '')}>".strip())
    rec_at = html.escape(str(email_row.get("received_at") or ""))
    cust = html.escape(str(email_row.get("customer_name") or "Chưa phân nhóm"))
    summary = html.escape(str(email_row.get("ai_summary") or ""))

    raw_body_html = str(email_row.get("body_html") or "").strip()
    if raw_body_html:
        safe_content = sanitize_email_html(raw_body_html)
    else:
        plain = html.escape(str(email_row.get("body_text") or email_row.get("preview_text") or ""))
        safe_content = f"<pre style='white-space:pre-wrap;font-family:inherit'>{plain}</pre>"

    summary_block = (
        f"<div style='background:#f0fdfa;border-left:4px solid #0d9488;padding:12px 16px;margin:16px 0;border-radius:4px'>"
        f"<strong>Tóm tắt công việc:</strong> {summary}</div>"
        if summary
        else ""
    )

    return f"""<!DOCTYPE html>
<html lang="vi">
<head>
<meta charset="utf-8">
<title>{subj}</title>
<style>
  body {{ font-family: 'Segoe UI', Arial, sans-serif; max-width: 920px; margin: 24px auto; padding: 0 20px; color: #0f172a; line-height: 1.55; }}
  .meta {{ background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 8px; padding: 16px; margin-bottom: 18px; }}
  .meta h1 {{ font-size: 20px; margin: 0 0 10px 0; color: #0f766e; }}
  .meta-row {{ font-size: 13px; color: #475569; margin: 4px 0; }}
  .content {{ border-top: 1px solid #e2e8f0; padding-top: 18px; }}
</style>
</head>
<body>
  <div class="meta">
    <h1>{subj}</h1>
    <div class="meta-row"><strong>Người gửi:</strong> {sender}</div>
    <div class="meta-row"><strong>Thời gian:</strong> {rec_at}</div>
    <div class="meta-row"><strong>Khách hàng:</strong> {cust}</div>
  </div>
  {summary_block}
  <div class="content">{safe_content}</div>
</body>
</html>"""


def build_ics_calendar_file(task_row: dict[str, Any], dest_path: Path) -> Path:
    due_raw = str(task_row.get("due_at") or task_row.get("remind_at") or "")
    try:
        start_dt = datetime.fromisoformat(due_raw.replace("Z", "+00:00"))
        if start_dt.tzinfo is None:
            start_dt = start_dt.replace(tzinfo=timezone.utc)
    except Exception:
        start_dt = datetime.now(timezone.utc)

    from datetime import timedelta

    start_utc = start_dt.astimezone(timezone.utc)
    end_utc = start_utc + timedelta(minutes=45)
    now_utc = datetime.now(timezone.utc)

    def _fmt(dt: datetime) -> str:
        return dt.strftime("%Y%m%dT%H%M%SZ")

    def _esc(s: str) -> str:
        return s.replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,").replace("\n", "\\n")

    uid = f"outlook-work-assistant-task-{task_row.get('id', int(now_utc.timestamp()))}@local"
    summary = _esc(str(task_row.get("title") or "Nhắc việc Outlook"))
    desc = _esc(str(task_row.get("description") or task_row.get("email_subject") or ""))

    ics_content = "\r\n".join(
        [
            "BEGIN:VCALENDAR",
            "VERSION:2.0",
            "PRODID:-//Outlook Work Assistant//VN",
            "CALSCALE:GREGORIAN",
            "METHOD:PUBLISH",
            "BEGIN:VEVENT",
            f"UID:{uid}",
            f"DTSTAMP:{_fmt(now_utc)}",
            f"DTSTART:{_fmt(start_utc)}",
            f"DTEND:{_fmt(end_utc)}",
            f"SUMMARY:{summary}",
            f"DESCRIPTION:{desc}",
            "BEGIN:VALARM",
            "TRIGGER:-PT30M",
            "ACTION:DISPLAY",
            f"DESCRIPTION:{summary}",
            "END:VALARM",
            "END:VEVENT",
            "END:VCALENDAR",
            "",
        ]
    )
    dest_path.parent.mkdir(parents=True, exist_ok=True)
    dest_path.write_text(ics_content, encoding="utf-8")
    return dest_path


def _safe_excel_str(val: Any) -> str:
    s = str(val if val is not None else "")
    if s and s[0] in ("=", "+", "-", "@"):
        return f"'{s}"
    return s


def batch_export_emails_to_xlsx(
    email_rows: list[dict[str, Any]],
    dest_path: Path,
    task_rows: list[dict[str, Any]] | None = None,
) -> Path:
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Danh sach Email"

    header_fill = PatternFill(start_color="0F766E", end_color="0F766E", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)

    cols = [
        "Thời gian",
        "Khách hàng",
        "Chiều mail",
        "Trạng thái phản hồi",
        "Mức ưu tiên",
        "Người gửi",
        "Email người gửi",
        "Tiêu đề",
        "Tóm tắt công việc",
        "Mã tham chiếu (PO)",
    ]
    ws.append(cols)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(vertical="center")

    for r in email_rows:
        refs = r.get("extracted_refs") or []
        ws.append(
            [
                _safe_excel_str(r.get("received_at") or ""),
                _safe_excel_str(r.get("customer_name") or "Chưa phân nhóm"),
                _safe_excel_str(r.get("direction") or ""),
                _safe_excel_str(r.get("reply_state") or ""),
                _safe_excel_str(r.get("ai_priority") or "normal"),
                _safe_excel_str(r.get("sender_name") or ""),
                _safe_excel_str(r.get("sender_email") or ""),
                _safe_excel_str(r.get("subject") or ""),
                _safe_excel_str(r.get("ai_summary") or r.get("preview_text") or ""),
                _safe_excel_str(", ".join(refs) if isinstance(refs, list) else str(refs)),
            ]
        )

    if task_rows is not None:
        ws_t = wb.create_sheet("Cong viec & Nhac hen")
        t_cols = ["ID", "Trạng thái", "Loại", "Ưu tiên", "Khách hàng", "Công việc / Lịch hẹn", "Hạn chót", "Giờ nhắc"]
        ws_t.append(t_cols)
        for cell in ws_t[1]:
            cell.fill = header_fill
            cell.font = header_font
        for t in task_rows:
            ws_t.append(
                [
                    t.get("id", ""),
                    _safe_excel_str(t.get("status") or ""),
                    _safe_excel_str(t.get("task_type") or ""),
                    _safe_excel_str(t.get("priority") or ""),
                    _safe_excel_str(t.get("customer_name") or ""),
                    _safe_excel_str(t.get("title") or ""),
                    _safe_excel_str(t.get("due_at") or ""),
                    _safe_excel_str(t.get("next_remind_at") or ""),
                ]
            )

    for sheet in wb.worksheets:
        for col_cells in sheet.columns:
            col_letter = col_cells[0].column_letter
            max_len = max((len(str(c.value or "")) for c in col_cells[:60]), default=12)
            sheet.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 52)

    dest_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(dest_path))
    return dest_path
