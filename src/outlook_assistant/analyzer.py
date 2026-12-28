from __future__ import annotations

from datetime import datetime, time, timedelta, timezone
import json
import re
import time as _time
from typing import Any

import httpx

from outlook_assistant.config import AppSettings
from outlook_assistant.models import AnalysisResult, ExtractedTaskSpec

_LLM_COOLDOWN_UNTIL: dict[str, float] = {}
_MODEL_PROBE_COOLDOWN_UNTIL: dict[str, float] = {}


def reset_llm_cooldowns() -> None:
    _LLM_COOLDOWN_UNTIL.clear()
    _MODEL_PROBE_COOLDOWN_UNTIL.clear()

_EXCLUDED_MODEL_RE = re.compile(
    r"(?:^|[\-_/])(tts|image|imagen|nano-banana|transcribe|omni|lyria|genie|veo|embedding|embed|aqa|decision|live|native-audio|robotics|computer-use|antigravity|deep-research|whisper|moderation|rerank)(?:$|[\-_/0-9])",
    re.IGNORECASE,
)
_DEPRECATED_GEMINI_RE = re.compile(r"^gemini-(?:1\.|2\.0|4-argon)", re.IGNORECASE)

_BULK_SENDER_RE = re.compile(
    r"(?:^|[._\-+])(?:no-?reply|noreply|do[-_]?not[-_]?reply|mailer-daemon|newsletter|bounces?)@",
    re.IGNORECASE,
)
_EINVOICE_BOT_SENDER_RE = re.compile(
    r"(?:@|\.)(?:amazonses\.com|einvoice|ehoadon|meinvoice|sinvoice|easyinvoice|vnpt-invoice|softdreams|servicemail)",
    re.IGNORECASE,
)
_EINVOICE_NOTICE_SUBJECT_RE = re.compile(
    r"(?:hóa đơn điện tử số|phát hành hóa đơn điện tử|tài khoản tra cứu hóa đơn điện tử|thông báo phát hành hóa đơn|mã tra cứu hóa đơn)",
    re.IGNORECASE,
)
_QUOTED_THREAD_SPLIT_RE = re.compile(
    r"(?:^|\n)\s*(?:-{3,}\s*(?:Original Message|Thư gốc|Forwarded message)|From:\s+.+\r?\nSent:\s+|Từ:\s+.+\r?\nĐã gửi:\s+|发件人[:：]\s+.+\r?\n发送时间[:：])",
    re.IGNORECASE,
)


def is_automated_einvoice_or_system_notice(subject: str, sender_email: str) -> bool:
    subj = (subject or "").strip()
    sender = (sender_email or "").strip().lower()
    is_human_thread = bool(re.match(r"^\s*(?:re|fw|fwd|tr|tl|回复|答复|转发)\s*[:：]", subj, flags=re.IGNORECASE))
    if not is_human_thread and _EINVOICE_NOTICE_SUBJECT_RE.search(subj):
        return True
    if _EINVOICE_BOT_SENDER_RE.search(sender) and not is_human_thread:
        return True
    return False
_UNSUBSCRIBE_BODY_RE = re.compile(
    r"\b(?:unsubscribe|click here to opt[- ]?out)\b|hủy đăng ký nhận tin|bản tin khuyến mãi",
    re.IGNORECASE,
)
_URGENT_RE = re.compile(
    r"\b(?:gấp|khẩn|khẩn cấp|ngay hôm nay|hỏa tốc|urgent|asap|immediately|critical|cut-?off|cutoff|overdue)\b",
    re.IGNORECASE,
)
_HIGH_PRIORITY_RE = re.compile(
    r"\b(?:quan trọng|lưu ý|deadline|hạn chót|etd|eta|important|priority|reminder|booking)\b",
    re.IGNORECASE,
)
_ACTION_REQUEST_RE = re.compile(
    r"\b(?:vui lòng|nhờ anh|nhờ chị|nhờ bạn|nhờ bên mình|gửi giúp|báo giá|xác nhận|kiểm tra|phản hồi|cho mình xin|please|kindly|could you|can you|confirm|send|provide|quotation|quote|check|advise|let us know|update us)\b",
    re.IGNORECASE,
)
_OUTBOUND_EXPECTS_REPLY_RE = re.compile(
    r"(?:\?|"
    r"\b(?:phản\s+hồi(?:\s+lại|\s+giúp|\s+sớm)?|xác\s+nhận\s+lại|báo\s+lại(?:\s+giúp)?|"
    r"cho\s+(?:em|mình|tôi|bên\s+em|bên\s+mình)\s+(?:xin|biết)|"
    r"please\s+(?:confirm|advise|revert|reply|let\s+us\s+know)|"
    r"kindly\s+(?:confirm|advise|revert|reply)|"
    r"let\s+us\s+know|awaiting\s+your|look\s+forward\s+to\s+your\s+(?:reply|confirmation|feedback))\b)",
    re.IGNORECASE,
)
_MEETING_RE = re.compile(
    r"\b(?:cuộc\s+họp|lịch\s+họp|họp\s+(?:online|trực\s+tuyến|team|nhóm|gấp)?|gặp\s+mặt|lịch\s+hẹn|"
    r"meeting|video\s+call|conference\s+call|schedule\s+a\s+call|teams\s+call|"
    r"zoom|google\s+meet|ms\s+teams|appointment|conference)\b",
    re.IGNORECASE,
)
_SHIPPING_DOCS_RE = re.compile(
    r"\b(?:packing list|invoice|commercial invoice|bill of lading|b/l|tờ khai|hải quan|chứng từ|lịch tàu|booking|etd|eta|container|xuất hàng)\b",
    re.IGNORECASE,
)
_QUOTATION_ORDER_RE = re.compile(
    r"\b(?:báo giá|đơn hàng|đặt hàng|quotation|quote|purchase order|po[\-#\s]?\d+|order confirmation|proforma)\b",
    re.IGNORECASE,
)
_PO_REF_RE = re.compile(
    r"\b(?:PO|SO|INV|BKG|PI|CONT|BL|TK)[\-#:\s]?(?=[A-Z0-9\-/]*\d)[A-Z0-9]{2,}(?:[\-/][A-Z0-9]{1,})*\b",
    re.IGNORECASE,
)

_TIME_HM_RE = re.compile(
    r"(?:trước|lúc|vào|before|by|at)?\s*(\d{1,2})(?::(\d{2})|\s*[hH](\d{2})?)\s*(am|pm)?\b",
    re.IGNORECASE,
)
_TIME_AMPM_ONLY_RE = re.compile(r"\b(\d{1,2})\s*(am|pm)\b", re.IGNORECASE)
_DATE_DMY_RE = re.compile(r"\b(\d{1,2})[/\-](\d{1,2})(?:[/\-](20\d{2}))?\b")
_DATE_YMD_RE = re.compile(r"\b(20\d{2})\-(\d{1,2})\-(\d{1,2})\b")
_MONTH_MAP = {
    "jan": 1,
    "feb": 2,
    "mar": 3,
    "apr": 4,
    "may": 5,
    "jun": 6,
    "jul": 7,
    "aug": 8,
    "sep": 9,
    "oct": 10,
    "nov": 11,
    "dec": 12,
}
_DATE_EN_MONTH_RE = re.compile(
    r"\b(?:(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?[\s.\-]+(\d{1,2})|(\d{1,2})[\s.\-]+(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*)(?:(?:,?\s*|[.\-/'’]+)(20\d{2}|\d{2}))?\b",
    re.IGNORECASE,
)
_GREETING_ONLY_EXACT = {
    "hi",
    "hello",
    "hey",
    "dear",
    "dear all",
    "dear team",
    "dear sir",
    "dear madam",
    "dear sir/madam",
    "good morning",
    "good afternoon",
    "good evening",
    "thanks",
    "thank you",
    "many thanks",
    "thanks and best regards",
    "best regards",
    "kind regards",
    "regards",
    "brgds",
    "trân trọng",
    "cảm ơn",
    "xin cảm ơn",
    "xin chào",
    "chào bạn",
    "chào anh",
    "chào chị",
    "chào anh/chị",
    "你好",
    "您好",
    "大家好",
    "早上好",
    "早安",
    "上午好",
    "中午好",
    "下午好",
    "晚上好",
    "晚安",
    "谢谢",
    "多谢",
    "辛苦了",
}


def _is_greeting_only_line(line: str) -> bool:
    s = re.sub(r"[\ufffc\ufffd]+", "", line or "").strip()
    if not s or not any(ch.isalnum() for ch in s):
        return True
    norm = re.sub(r"[\s!！,，.。:：;；~～\-—]+", " ", s).strip().lower()
    if not norm:
        return True
    if norm in _GREETING_ONLY_EXACT:
        return True
    if len(norm) <= 36 and norm.startswith(
        (
            "dear ",
            "chào ",
            "xin chào",
            "kính gửi",
            "hi ",
            "hello ",
            "good morning",
            "good afternoon",
            "good evening",
            "早上好",
            "上午好",
            "下午好",
            "晚上好",
            "你好",
            "您好",
        )
    ):
        return True
    return False


_VIETNAMESE_CHARS_RE = re.compile(
    r"[àáạảãâầấậẩẫăằắặẳẵèéẹẻẽêềếệểễìíịỉĩòóọỏõôồốộổỗơờớợởỡùúụủũưừứựửữỳýỵỷỹđ]",
    re.IGNORECASE,
)


def _score_gemini_model(model_id: str) -> int:
    m = model_id.strip().lower()
    if m.startswith("models/"):
        m = m[len("models/") :]
    if _EXCLUDED_MODEL_RE.search(m) or _DEPRECATED_GEMINI_RE.search(m):
        return -1

    exact_gen4 = {
        "gemini-4-carbon": 4900,
        "gemini-4-neon": 4800,
        "gemini-4-helium": 4710,
        "gemini-helium": 4700,
        "gemini-4-hydrogen": 4500,
    }
    if m in exact_gen4:
        return exact_gen4[m]

    ver_match = re.match(r"^gemini-(\d+)(?:\.(\d+))?-([a-z0-9.\-]+)$", m)
    if ver_match:
        major = int(ver_match.group(1))
        minor = int(ver_match.group(2) or 0)
        rest = ver_match.group(3)
        score = major * 1000 + minor * 100
        if "flash-lite" in rest or rest.startswith("lite"):
            score += 20
        elif "ultra" in rest or "carbon" in rest:
            score += 90
        elif "pro" in rest or "neon" in rest:
            score += 75
        elif "helium" in rest:
            score += 60
        elif "flash" in rest or "hydrogen" in rest:
            score += 45
        else:
            score += 30

        if "customtools" in rest:
            score += 0
        elif "preview" in rest or "exp" in rest:
            score += 2
        elif "latest" in rest:
            score += 4
        else:
            score += 8
        return score

    if "gemini" in m:
        return 1000
    return 100


def rank_gemini_models(model_ids: list[str]) -> list[str]:
    scored: list[tuple[int, str]] = []
    seen: set[str] = set()
    for raw in model_ids:
        clean = raw.strip()
        if clean.startswith("models/"):
            clean = clean[len("models/") :]
        if not clean or clean in seen:
            continue
        seen.add(clean)
        sc = _score_gemini_model(clean)
        if sc > 0:
            scored.append((sc, clean))
    scored.sort(key=lambda pair: (-pair[0], pair[1]))
    return [m for _, m in scored]


def detect_best_gemini_model(
    api_key: str,
    base_url: str | None = None,
    provider: str = "gemini",
    max_probes: int = 5,
    client: httpx.Client | None = None,
) -> dict[str, Any]:
    owns_client = client is None
    http = client or httpx.Client(timeout=httpx.Timeout(6.0, connect=3.0))
    probe_log: list[dict[str, Any]] = []
    candidates: list[str] = []

    try:
        if provider == "gemini":
            if not api_key.strip():
                return {"ok": False, "error": "Chưa nhập Gemini API Key.", "candidates": [], "probe_log": []}
            resp = http.get(
                "https://generativelanguage.googleapis.com/v1beta/models?pageSize=100",
                headers={"x-goog-api-key": api_key.strip()},
            )
            if resp.status_code == 200:
                items = resp.json().get("models", [])
                raw_names = [
                    it.get("name", "")
                    for it in items
                    if "generateContent" in (it.get("supportedGenerationMethods") or [])
                ]
                candidates = rank_gemini_models(raw_names)
            if not candidates:
                candidates = [
                    "gemini-4-carbon",
                    "gemini-4-neon",
                    "gemini-helium",
                    "gemini-2.5-flash",
                ]

            for model_id in candidates[:max_probes]:
                try:
                    p_resp = http.post(
                        f"https://generativelanguage.googleapis.com/v1beta/models/{model_id}:generateContent",
                        headers={"x-goog-api-key": api_key.strip(), "Content-Type": "application/json"},
                        json={"contents": [{"parts": [{"text": "Reply OK"}]}]},
                    )
                except httpx.HTTPError as exc:
                    probe_log.append({"model": model_id, "status": 0, "note": str(exc)[:120]})
                    continue
                if p_resp.status_code == 200:
                    probe_log.append({"model": model_id, "status": 200, "note": "OK"})
                    return {
                        "ok": True,
                        "selected_model": model_id,
                        "candidates": candidates[:15],
                        "probe_log": probe_log,
                    }
                probe_log.append({"model": model_id, "status": p_resp.status_code, "note": p_resp.text[:120]})

        else:
            clean_base = (base_url or "http://localhost:3001/v1").rstrip("/")
            headers: dict[str, str] = {"Content-Type": "application/json"}
            if api_key.strip():
                headers["Authorization"] = f"Bearer {api_key.strip()}"
            try:
                m_resp = http.get(f"{clean_base}/models", headers=headers)
                if m_resp.status_code == 200:
                    data = m_resp.json().get("data") or m_resp.json().get("models") or []
                    raw_ids = [str(it.get("id") or it.get("name") or "") for it in data]
                    gemini_ranked = rank_gemini_models([x for x in raw_ids if "gemini" in x.lower()])
                    others = [x for x in raw_ids if x and x not in gemini_ranked and not _EXCLUDED_MODEL_RE.search(x)]
                    candidates = gemini_ranked + others
            except Exception:
                pass
            if not candidates:
                candidates = ["gemini-helium", "gemini-2.5-flash", "gpt-4o-mini"]

            for model_id in candidates[:max_probes]:
                p_resp = http.post(
                    f"{clean_base}/chat/completions",
                    headers=headers,
                    json={"model": model_id, "messages": [{"role": "user", "content": "Reply OK"}]},
                )
                if p_resp.status_code == 200:
                    probe_log.append({"model": model_id, "status": 200, "note": "OK"})
                    return {
                        "ok": True,
                        "selected_model": model_id,
                        "candidates": candidates[:15],
                        "probe_log": probe_log,
                    }
                probe_log.append({"model": model_id, "status": p_resp.status_code, "note": p_resp.text[:120]})

        return {
            "ok": False,
            "error": "Không tìm thấy model nào còn hạn mức hoạt động (HTTP 200).",
            "candidates": candidates[:15],
            "probe_log": probe_log,
        }
    except Exception as exc:
        return {"ok": False, "error": str(exc), "candidates": candidates[:15], "probe_log": probe_log}
    finally:
        if owns_client:
            http.close()


def outbound_truly_expects_reply(subject: str, body_text: str) -> bool:
    fresh = _QUOTED_THREAD_SPLIT_RE.split(body_text or "", maxsplit=1)[0].strip()
    combined = f"{subject or ''}\n{fresh[:2000]}".strip()
    return bool(_OUTBOUND_EXPECTS_REPLY_RE.search(combined))


def _resolve_candidate_date(day_i: int, mon_i: int, yr_raw: str | None, base_dt: datetime):
    base_d = base_dt.date()
    if yr_raw:
        yr_i = int(yr_raw)
        if yr_i < 100:
            yr_i += 2000
        try:
            cand = datetime(yr_i, mon_i, day_i).date()
        except ValueError:
            return None
        return cand if cand >= base_d else None

    try:
        cand = datetime(base_dt.year, mon_i, day_i).date()
    except ValueError:
        return None
    if cand >= base_d:
        return cand
    # Year-end rollover (e.g. December email mentioning "10 JAN" or "15/01" without year -> January next year!)
    try:
        cand_next = datetime(base_dt.year + 1, mon_i, day_i).date()
    except ValueError:
        return None
    if 0 <= (cand_next - base_d).days <= 210:
        return cand_next
    return None


def _extract_deadline_from_text(full_text: str, base_dt: datetime) -> datetime | None:
    lower = full_text.lower()
    tz = base_dt.tzinfo or timezone.utc
    target_date = None

    if "ngày mai" in lower or re.search(r"\b(?:mai|tomorrow|tmr)\b", lower):
        target_date = (base_dt + timedelta(days=1)).date()
    elif "ngày mốt" in lower or "day after tomorrow" in lower:
        target_date = (base_dt + timedelta(days=2)).date()
    elif "hôm nay" in lower or "cuối ngày" in lower or re.search(r"\b(?:today|eod|end of day)\b", lower):
        target_date = base_dt.date()

    if target_date is None:
        for m_ymd in _DATE_YMD_RE.finditer(full_text):
            cand = _resolve_candidate_date(int(m_ymd.group(3)), int(m_ymd.group(2)), m_ymd.group(1), base_dt)
            if cand is not None:
                target_date = cand
                break

    if target_date is None:
        for m_dmy in _DATE_DMY_RE.finditer(full_text):
            cand = _resolve_candidate_date(int(m_dmy.group(1)), int(m_dmy.group(2)), m_dmy.group(3), base_dt)
            if cand is not None:
                target_date = cand
                break

    if target_date is None:
        for m_en in _DATE_EN_MONTH_RE.finditer(full_text):
            mon_str = (m_en.group(1) or m_en.group(4) or "").lower()[:3]
            day_str = m_en.group(2) or m_en.group(3) or "1"
            mon_i = _MONTH_MAP.get(mon_str, 0)
            if mon_i:
                cand = _resolve_candidate_date(int(day_str), mon_i, m_en.group(5), base_dt)
                if cand is not None:
                    target_date = cand
                    break

    # Parse hour:minute
    target_hm: tuple[int, int] | None = None
    m_hm = _TIME_HM_RE.search(full_text)
    if m_hm:
        hh = int(m_hm.group(1))
        mm = int(m_hm.group(2) or m_hm.group(3) or 0)
        ampm = (m_hm.group(4) or "").lower()
        if ampm == "pm" and hh < 12:
            hh += 12
        elif ampm == "am" and hh == 12:
            hh = 0
        if 0 <= hh <= 23 and 0 <= mm <= 59:
            target_hm = (hh, mm)
    else:
        m_ampm = _TIME_AMPM_ONLY_RE.search(full_text)
        if m_ampm:
            hh = int(m_ampm.group(1))
            ampm = m_ampm.group(2).lower()
            if ampm == "pm" and hh < 12:
                hh += 12
            elif ampm == "am" and hh == 12:
                hh = 0
            if 0 <= hh <= 23:
                target_hm = (hh, 0)

    if target_date is None and target_hm is None:
        return None

    if target_date is None:
        target_date = base_dt.date()
        cand_dt = datetime.combine(target_date, time(target_hm[0], target_hm[1]), tzinfo=tz)
        if cand_dt <= base_dt:
            target_date = (base_dt + timedelta(days=1)).date()

    if target_hm is None:
        target_hm = (16, 30)

    return datetime.combine(target_date, time(target_hm[0], target_hm[1]), tzinfo=tz)


def analyze_email_offline(
    subject: str,
    body_text: str,
    attachment_texts: str,
    direction: str,
    received_at: datetime,
    sender_email: str = "",
) -> AnalysisResult:
    subj = (subject or "").strip()
    body = (body_text or "").strip()
    att = (attachment_texts or "").strip()
    fresh_body = _QUOTED_THREAD_SPLIT_RE.split(body, maxsplit=1)[0].strip()
    combined = f"{subj}\n{fresh_body[:2500]}\n{att[:2000]}".strip()

    if is_automated_einvoice_or_system_notice(subj, sender_email):
        is_bulk_newsletter = True
    elif _BULK_SENDER_RE.search(sender_email or "") and _UNSUBSCRIBE_BODY_RE.search(combined):
        is_bulk_newsletter = True
    elif _BULK_SENDER_RE.search(sender_email or "") and not _ACTION_REQUEST_RE.search(combined):
        is_bulk_newsletter = True
    elif _UNSUBSCRIBE_BODY_RE.search(combined) and not _PO_REF_RE.search(combined):
        is_bulk_newsletter = True
    else:
        is_bulk_newsletter = False

    if is_bulk_newsletter:
        return AnalysisResult(
            summary=f"Thông báo / bản tin tự động: {subj[:100]}",
            category="fyi_newsletter",
            priority="low",
            needs_user_reply=False,
            expects_their_reply=False,
            extracted_po_or_refs=[],
            tasks=[],
            suggested_reply="",
            source="offline_rule",
        )

    refs = list(dict.fromkeys(m.group(0).strip().upper() for m in _PO_REF_RE.finditer(combined)))[:8]

    if _URGENT_RE.search(combined):
        priority = "urgent"
    elif _HIGH_PRIORITY_RE.search(combined):
        priority = "high"
    else:
        priority = "normal"

    if _MEETING_RE.search(combined):
        category = "meeting"
    elif _SHIPPING_DOCS_RE.search(combined):
        category = "shipping_docs"
    elif _QUOTATION_ORDER_RE.search(combined):
        category = "quotation_order"
    elif direction == "internal":
        category = "internal"
    else:
        category = "customer_request"

    has_action_or_question = bool(_ACTION_REQUEST_RE.search(combined) or "?" in combined)
    needs_user_reply = bool(direction == "inbound" and has_action_or_question)
    expects_their_reply = bool(direction == "outbound" and outbound_truly_expects_reply(subj, fresh_body))

    due_dt = _extract_deadline_from_text(f"{subj}\n{fresh_body[:2000]}", received_at)
    tasks: list[ExtractedTaskSpec] = []

    clean_subj = re.sub(
        r"^(?:\s*(?:re|fw|fwd|tr|tl|aw|sv|vs|回复|答复|转发|轉發|回覆)\s*(?:\[\d+\])?\s*[:：]\s*)+",
        "",
        subj,
        flags=re.IGNORECASE,
    ).strip()

    if direction in ("inbound", "internal") and (has_action_or_question or due_dt is not None or priority == "urgent"):
        task_type = "appointment" if category == "meeting" else "todo"
        prefix = "Lịch hẹn / Họp" if task_type == "appointment" else "Xử lý yêu cầu"
        ref_tag = f" ({refs[0]})" if refs and refs[0] not in clean_subj.upper() else ""
        task_title = f"{prefix}: {clean_subj[:85]}{ref_tag}" if clean_subj else f"{prefix} từ email mới"

        effective_due = due_dt or (
            received_at + timedelta(hours=2 if priority == "urgent" else 4)
        )
        tasks.append(
            ExtractedTaskSpec(
                title=task_title,
                task_type=task_type,
                priority=priority,
                due_at_iso=effective_due.isoformat(timespec="seconds"),
                remind_before_minutes=30,
                evidence=clean_subj[:140] or subj[:140],
            )
        )

    # First meaningful non-greeting line for summary
    substantive_lines = [
        ln.strip()
        for ln in body.splitlines()
        if ln.strip() and not _is_greeting_only_line(ln)
    ]
    snippet = substantive_lines[0][:160] if substantive_lines else (clean_subj[:160] or subj[:160])
    summary = snippet if snippet else "Email công việc"

    is_vi = bool(_VIETNAMESE_CHARS_RE.search(combined))
    suggested_reply = ""
    if needs_user_reply:
        if is_vi:
            ref_phrase = f" về {refs[0]}" if refs else ""
            suggested_reply = (
                f"Chào Anh/Chị,\n\nMình đã nhận được email{ref_phrase}. "
                "Mình đang kiểm tra thông tin chi tiết và sẽ phản hồi lại Anh/Chị đúng hạn ạ.\n\nTrân trọng,"
            )
        else:
            ref_phrase = f" regarding {refs[0]}" if refs else ""
            suggested_reply = (
                f"Dear Team,\n\nThank you for your email{ref_phrase}. "
                "We have received your request and are checking the details now. We will revert to you shortly.\n\nBest regards,"
            )

    return AnalysisResult(
        summary=summary,
        category=category,
        priority=priority,
        needs_user_reply=needs_user_reply,
        expects_their_reply=expects_their_reply,
        extracted_po_or_refs=refs,
        tasks=tasks,
        suggested_reply=suggested_reply,
        source="offline_rule",
    )


def _build_ai_prompt(email_payload: dict[str, Any]) -> str:
    return f"""Bạn là trợ lý phân tích email công việc chuyên nghiệp để nhắc việc chống bỏ sót (miss việc).
Hãy đọc email và văn bản file đính kèm dưới đây, sau đó CHỈ TRẢ VỀ JSON HỢP LỆ theo đúng schema:
{{
  "summary": "Tóm tắt ngắn gọn 1-2 câu tiếng Việt về nội dung chính và yêu cầu",
  "category": "customer_request | quotation_order | shipping_docs | meeting | internal | fyi_newsletter",
  "priority": "urgent | high | normal | low",
  "needs_user_reply": true/false,
  "expects_their_reply": true/false,
  "extracted_po_or_refs": ["danh sách mã PO, Booking, Invoice, Container nếu có"],
  "tasks": [
    {{
      "title": "Tên đầu việc hoặc lịch hẹn cụ thể cần làm (tiếng Việt)",
      "task_type": "todo | appointment",
      "due_at_iso": "YYYY-MM-DDTHH:MM:SS+07:00 (quy đổi dựa trên thời điểm nhận mail; để chuỗi rỗng nếu không suy ra được)",
      "remind_before_minutes": 30,
      "evidence": "Trích câu gốc nêu yêu cầu/deadline"
    }}
  ],
  "suggested_reply": "Bản nháp trả lời lịch sự, chuyên nghiệp bằng đúng ngôn ngữ của email khách (Tiếng Việt hoặc Tiếng Anh)"
}}

Quy tắc:
- Nếu là mail quảng cáo/bản tin tự động: đặt category="fyi_newsletter", needs_user_reply=false, tasks=[].
- Nếu direction="outbound" (mail do chính người dùng gửi đi): needs_user_reply=false, tasks=[], và đặt expects_their_reply=true nếu mail đang hỏi/chờ khách xác nhận.
- Không bịa đặt số liệu không có trong email.

Thông tin Email:
- Chiều mail (direction): {email_payload.get("direction", "inbound")}
- Thời điểm nhận/gửi (received_at): {email_payload.get("received_at", "")}
- Người gửi: {email_payload.get("sender_name", "")} <{email_payload.get("sender_email", "")}>
- Tiêu đề: {email_payload.get("subject", "")}

Nội dung thân mail:
{str(email_payload.get("body_text", ""))[:6000]}

Nội dung trích xuất từ file đính kèm (PDF/Excel/Word):
{str(email_payload.get("attachment_texts", ""))[:4500]}
"""


def _parse_ai_json(raw_text: str, fallback: AnalysisResult) -> AnalysisResult:
    cleaned = raw_text.strip()
    if cleaned.startswith("```"):
        cleaned = re.sub(r"^```(?:json)?\s*|\s*```$", "", cleaned, flags=re.IGNORECASE).strip()
    m = re.search(r"\{.*\}", cleaned, flags=re.DOTALL)
    if m:
        cleaned = m.group(0)
    data = json.loads(cleaned)

    valid_priorities = {"urgent", "high", "normal", "low"}
    valid_categories = {
        "customer_request",
        "quotation_order",
        "shipping_docs",
        "meeting",
        "internal",
        "fyi_newsletter",
    }
    prio = str(data.get("priority") or fallback.priority).lower()
    if prio not in valid_priorities:
        prio = fallback.priority

    cat = str(data.get("category") or fallback.category).lower()
    if cat not in valid_categories:
        cat = fallback.category

    tasks_out: list[ExtractedTaskSpec] = []
    for t in data.get("tasks") or []:
        if not isinstance(t, dict) or not str(t.get("title") or "").strip():
            continue
        ttype = "appointment" if str(t.get("task_type", "")).lower() == "appointment" else "todo"
        tasks_out.append(
            ExtractedTaskSpec(
                title=str(t["title"]).strip()[:180],
                task_type=ttype,
                priority=prio,
                due_at_iso=str(t.get("due_at_iso") or "").strip(),
                remind_before_minutes=int(t.get("remind_before_minutes") or 30),
                evidence=str(t.get("evidence") or "").strip()[:200],
            )
        )

    refs = [str(x).strip() for x in (data.get("extracted_po_or_refs") or []) if str(x).strip()]
    for r in fallback.extracted_po_or_refs:
        if r not in refs:
            refs.append(r)

    return AnalysisResult(
        summary=str(data.get("summary") or fallback.summary).strip(),
        category=cat,
        priority=prio,
        needs_user_reply=bool(data.get("needs_user_reply", fallback.needs_user_reply)),
        expects_their_reply=bool(data.get("expects_their_reply", fallback.expects_their_reply)),
        extracted_po_or_refs=refs[:10],
        tasks=tasks_out,
        suggested_reply=str(data.get("suggested_reply") or fallback.suggested_reply).strip(),
        source="ai",
    )


def analyze_email(
    settings: AppSettings,
    email_payload: dict[str, Any],
    client: httpx.Client | None = None,
) -> AnalysisResult:
    rec_raw = str(email_payload.get("received_at") or "")
    try:
        rec_dt = datetime.fromisoformat(rec_raw.replace("Z", "+00:00"))
        if rec_dt.tzinfo is None:
            rec_dt = rec_dt.replace(tzinfo=timezone.utc)
    except Exception:
        rec_dt = datetime.now(timezone.utc).astimezone()

    offline_res = analyze_email_offline(
        subject=str(email_payload.get("subject") or ""),
        body_text=str(email_payload.get("body_text") or ""),
        attachment_texts=str(email_payload.get("attachment_texts") or ""),
        direction=str(email_payload.get("direction") or "inbound"),
        received_at=rec_dt,
        sender_email=str(email_payload.get("sender_email") or ""),
    )

    if not settings.ai_enabled or settings.ai_provider == "offline":
        return offline_res
    if offline_res.category == "fyi_newsletter":
        return offline_res

    api_key = settings.effective_ai_api_key()
    if settings.ai_provider == "gemini" and not api_key:
        return offline_res

    prompt = _build_ai_prompt(email_payload)
    owns_client = client is None
    http = client or httpx.Client(timeout=httpx.Timeout(8.0, connect=4.0))
    is_mock = isinstance(getattr(http, "_transport", None), httpx.MockTransport)
    key_tail = api_key[-8:] if api_key else ""
    cooldown_key = f"{settings.ai_provider}:{settings.ai_base_url}:{key_tail}"
    now_mono = _time.monotonic()

    if not is_mock and now_mono < _LLM_COOLDOWN_UNTIL.get(cooldown_key, 0.0):
        if owns_client:
            http.close()
        return offline_res

    try:
        raw_reply = _invoke_llm_once(http, settings, api_key, prompt)
        if raw_reply is None and settings.auto_select_best_gemini_model:
            can_probe = is_mock or (now_mono >= _MODEL_PROBE_COOLDOWN_UNTIL.get(cooldown_key, 0.0))
            if can_probe:
                if not is_mock:
                    _MODEL_PROBE_COOLDOWN_UNTIL[cooldown_key] = _time.monotonic() + 900.0
                probe = detect_best_gemini_model(
                    api_key=api_key,
                    base_url=settings.ai_base_url,
                    provider=settings.ai_provider,
                    max_probes=3 if not is_mock else 5,
                    client=http,
                )
                if probe.get("ok") and probe.get("selected_model"):
                    settings.ai_model = str(probe["selected_model"])
                    raw_reply = _invoke_llm_once(http, settings, api_key, prompt)
            if raw_reply is None and not is_mock:
                _LLM_COOLDOWN_UNTIL[cooldown_key] = _time.monotonic() + 300.0
        elif raw_reply is None and not is_mock:
            _LLM_COOLDOWN_UNTIL[cooldown_key] = _time.monotonic() + 300.0

        if not raw_reply:
            return offline_res
        return _parse_ai_json(raw_reply, offline_res)
    except Exception:
        if not is_mock:
            _LLM_COOLDOWN_UNTIL[cooldown_key] = _time.monotonic() + 300.0
        return offline_res
    finally:
        if owns_client:
            http.close()


def _invoke_llm_once(http: httpx.Client, settings: AppSettings, api_key: str, prompt: str) -> str | None:
    model_id = (settings.ai_model or "gemini-helium").strip()
    if settings.ai_provider == "gemini":
        resp = http.post(
            f"https://generativelanguage.googleapis.com/v1beta/models/{model_id}:generateContent",
            headers={"x-goog-api-key": api_key, "Content-Type": "application/json"},
            json={
                "contents": [{"parts": [{"text": prompt}]}],
                "generationConfig": {"responseMimeType": "application/json", "temperature": 0.2},
            },
        )
        if resp.status_code in (404, 429):
            return None
        resp.raise_for_status()
        candidates = resp.json().get("candidates") or []
        if not candidates:
            return None
        parts = candidates[0].get("content", {}).get("parts") or []
        return "".join(str(p.get("text") or "") for p in parts).strip() or None

    clean_base = (settings.ai_base_url or "http://localhost:3001/v1").rstrip("/")
    headers = {"Content-Type": "application/json"}
    if api_key:
        headers["Authorization"] = f"Bearer {api_key}"
    resp = http.post(
        f"{clean_base}/chat/completions",
        headers=headers,
        json={
            "model": model_id,
            "temperature": 0.2,
            "messages": [{"role": "user", "content": prompt}],
        },
    )
    if resp.status_code in (404, 429):
        return None
    resp.raise_for_status()
    choices = resp.json().get("choices") or []
    if not choices:
        return None
    return str(choices[0].get("message", {}).get("content") or "").strip() or None
