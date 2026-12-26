from __future__ import annotations

import base64
from datetime import datetime, timezone
import email
from email import policy
from email.utils import getaddresses, parsedate_to_datetime
import hashlib
from pathlib import Path
import re
from typing import Any
from urllib.parse import unquote

from bs4 import BeautifulSoup

from outlook_assistant.attachment_reader import is_inline_signature_noise
from outlook_assistant.models import RawAttachmentMeta, RawMailDetail, RawMailHeader
from outlook_assistant.security import sanitize_email_html

_EXT_TO_RASTER_MIME: dict[str, str] = {
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".gif": "image/gif",
    ".webp": "image/webp",
    ".bmp": "image/bmp",
}
_SAFE_RASTER_MIMES = set(_EXT_TO_RASTER_MIME.values()) | {"image/jpg"}
_CID_SRC_RE = re.compile(r'(["\'])\s*cid:([^"\'>\s]+)\s*\1', re.IGNORECASE)
_LIVE_CID_SRC_RE = re.compile(r'\bsrc\s*=\s*(["\'])\s*cid:([^"\'>\s]+)\s*\1', re.IGNORECASE)
_TRANSPARENT_1PX_GIF_URI = "data:image/gif;base64,R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7"


def has_unresolved_cid_src(body_html: str) -> bool:
    """Return True only when an actual HTML src='cid:...' attribute remains (ignores Outlook alt='Description: cid:...')."""
    return bool(body_html and _LIVE_CID_SRC_RE.search(body_html))


def neutralize_orphan_cid_sources(body_html: str) -> str:
    """Replace unresolvable orphan src='cid:...' references (stripped from old quoted replies) with a 1x1 transparent GIF."""
    if not has_unresolved_cid_src(body_html):
        return body_html
    return _LIVE_CID_SRC_RE.sub(
        lambda m: f"src={m.group(1)}{_TRANSPARENT_1PX_GIF_URI}{m.group(1)}",
        body_html,
    )


def build_cid_data_uri_map(
    image_entries: list[tuple[str, str, str, bytes]],
    max_single_bytes: int = 5 * 1024 * 1024,
) -> dict[str, str]:
    """Build lookup keys (full cid, cid before @, filename) -> safe raster data:image/...;base64 URI."""
    cid_map: dict[str, str] = {}
    for cid_raw, fname_raw, mime_raw, data in image_entries:
        if not data or len(data) > max_single_bytes:
            continue
        ext = Path(fname_raw or "").suffix.lower()
        mime = (mime_raw or "").strip().lower()
        if mime == "image/jpg":
            mime = "image/jpeg"
        if mime not in _SAFE_RASTER_MIMES:
            mime = _EXT_TO_RASTER_MIME.get(ext, "")
        if not mime:
            continue
        b64 = base64.b64encode(data).decode("ascii")
        uri = f"data:{mime};base64,{b64}"

        clean_cid = (cid_raw or "").strip("<> \t\r\n").lower()
        clean_fname = (fname_raw or "").strip().lower()
        if clean_cid:
            cid_map[clean_cid] = uri
            short_cid = clean_cid.split("@", 1)[0].strip()
            if short_cid and short_cid not in cid_map:
                cid_map[short_cid] = uri
        if clean_fname and clean_fname not in cid_map:
            cid_map[clean_fname] = uri
    return cid_map


def replace_cid_sources_in_html(body_html: str, cid_map: dict[str, str]) -> str:
    """Replace <img src='cid:...'> references with inlined safe raster data URIs."""
    if not body_html or not cid_map or "cid:" not in body_html.lower():
        return body_html

    def _repl(match: re.Match[str]) -> str:
        quote_ch = match.group(1)
        raw_token = unquote(match.group(2) or "").strip("<> ").lower()
        uri = cid_map.get(raw_token)
        if not uri and "@" in raw_token:
            uri = cid_map.get(raw_token.split("@", 1)[0])
        if not uri:
            return match.group(0)
        return f"{quote_ch}{uri}{quote_ch}"

    return _CID_SRC_RE.sub(_repl, body_html)


def _clean_extracted_plain_text(text: str) -> str:
    cleaned = re.sub(r"[\ufffc\ufffd]+", "", text or "")
    return cleaned.strip()


def _decode_part_bytes(raw: bytes, declared_charset: str | None) -> str:
    candidates = []
    if declared_charset:
        candidates.append(declared_charset)
    candidates.extend(["utf-8", "utf-8-sig", "cp1258", "windows-1258", "gb18030", "cp1252", "iso-8859-1"])
    for enc in candidates:
        try:
            return raw.decode(enc)
        except (LookupError, UnicodeDecodeError):
            continue
    return raw.decode("utf-8", errors="replace")


_SENT_DIR_NAMES = {
    "sent",
    "sent items",
    "sent messages",
    "sent mail",
    "đã gửi",
    "mail gửi",
    "mail đã gửi",
    "outbox",
}
_INBOX_DIR_NAMES = {
    "received",
    "inbox",
    "hộp thư đến",
    "mail nhận",
    "mail đến",
}
_SENT_FILENAME_RE = re.compile(r"(?:^|[_\-\s])sent(?:[_\-\s.]|$)", re.IGNORECASE)
_RECV_FILENAME_RE = re.compile(r"(?:^|[_\-\s])received(?:[_\-\s.]|$)", re.IGNORECASE)
_BACKUP_FNAME_SUBJECT_RE = re.compile(
    r"^\d{4}-\d{2}-\d{2}[_\-]\d{2}-\d{2}-\d{2}_(?:SENT|RECEIVED)_(.+)$",
    re.IGNORECASE,
)
_MOJIBAKE_QMARK_RE = re.compile(r"(?:[A-Za-zÀ-ỹ]\?[A-Za-zÀ-ỹ]|\?{2,}|[A-Za-zÀ-ỹ]\?(?=\s|$))")
_SIMPLE_EMAIL_RE = re.compile(r"([a-zA-Z0-9_.+\-]+@[a-zA-Z0-9\-]+\.[a-zA-Z0-9.\-]+)")


def recover_unicode_subject_from_backup_filename(raw_subject: str, file_path: Path | str) -> str:
    """Restore full Vietnamese/CJK Unicode subject from backup filename when ANSI .msg replaced non-CP1252 chars with '?'."""
    subj = (raw_subject or "").strip()
    if not file_path:
        return subj
    m = _BACKUP_FNAME_SUBJECT_RE.match(Path(file_path).stem.strip())
    if not m:
        return subj
    fname_subj = m.group(1).strip()
    if not fname_subj or "?" in fname_subj:
        return subj
    if not subj:
        return re.sub(r"^(RE|FW|FWD)_(\s*)", r"\1: ", fname_subj, flags=re.IGNORECASE)
    if "?" not in subj or not _MOJIBAKE_QMARK_RE.search(subj):
        return subj
    restored = re.sub(r"^(RE|FW|FWD)_(\s*)", r"\1: ", fname_subj, flags=re.IGNORECASE)
    # Preserve leading 'RE: ' / 'FW: ' prefix punctuation from original subject if present
    lead_m = re.match(r"^((?:(?:RE|FW|FWD)\s*:\s*)+)", subj, flags=re.IGNORECASE)
    if lead_m:
        restored_body = re.sub(r"^(?:(?:RE|FW|FWD)\s*[:_]\s*)+", "", restored, flags=re.IGNORECASE)
        restored = f"{lead_m.group(1)}{restored_body}"
    return restored


def detect_local_mail_folder_role(file_path: Path | str) -> tuple[str, str]:
    """Infer ('sent', 'local_sent') or ('inbox', 'local_inbox') from local backup directory tree or filename."""
    if not file_path:
        return ("", "imported")
    p = Path(file_path)
    parent_parts = [part.strip().lower() for part in p.parts[:-1] if part.strip()]
    for part in reversed(parent_parts):
        if part in _SENT_DIR_NAMES:
            return ("sent", "local_sent")
        if part in _INBOX_DIR_NAMES:
            return ("inbox", "local_inbox")
    fname_low = p.name.lower()
    if _SENT_FILENAME_RE.search(fname_low):
        return ("sent", "local_sent")
    if _RECV_FILENAME_RE.search(fname_low):
        return ("inbox", "local_inbox")
    return ("", "imported")


def _normalize_addr_separators(raw: str) -> str:
    if not raw:
        return ""
    chars: list[str] = []
    in_quotes = False
    escape = False
    for ch in raw:
        if escape:
            chars.append(ch)
            escape = False
            continue
        if ch == "\\":
            chars.append(ch)
            escape = True
            continue
        if ch == '"':
            in_quotes = not in_quotes
            chars.append(ch)
            continue
        if not in_quotes and ch == ";":
            chars.append(",")
        elif not in_quotes and ch in "\t\r\n":
            chars.append(" ")
        else:
            chars.append(ch)
    return "".join(chars)


def _parse_addr_header(values: list[str]) -> list[dict[str, str]]:
    normalized = [_normalize_addr_separators(str(v or "")) for v in (values or []) if str(v or "").strip()]
    if not normalized:
        return []
    out: list[dict[str, str]] = []
    seen: set[tuple[str, str]] = set()
    for name, addr in getaddresses(normalized):
        clean_addr = (addr or "").strip().strip("'\"").lower()
        if clean_addr and "@" not in clean_addr:
            m = _SIMPLE_EMAIL_RE.search(clean_addr)
            clean_addr = m.group(1).lower() if m else ""
        clean_name = (name or "").strip().strip("'\"")
        if clean_name and not clean_addr:
            m_nm = _SIMPLE_EMAIL_RE.search(clean_name)
            if m_nm:
                clean_addr = m_nm.group(1).lower()
                if clean_name.strip("<> ").lower() == clean_addr:
                    clean_name = ""
        if clean_name and clean_addr and clean_name.lower() == clean_addr:
            clean_name = ""
        if clean_addr or clean_name:
            key = (clean_addr, clean_name.lower())
            if key not in seen:
                seen.add(key)
                out.append({"name": clean_name, "email": clean_addr})
    return out


def parse_eml_bytes(
    raw_bytes: bytes,
    message_uid: str = "",
    connector_type: str = "file_import",
    store_id: str = "local",
    folder_id: str = "imported",
    source_path: str = "",
    pre_sanitize_html: bool = False,
) -> RawMailDetail:
    msg = email.message_from_bytes(raw_bytes, policy=policy.default)
    subj = str(msg.get("Subject") or "").strip()
    from_parsed = _parse_addr_header(msg.get_all("From") or [])
    sender_name = from_parsed[0]["name"] if from_parsed else ""
    sender_email = from_parsed[0]["email"] if from_parsed else ""

    to_list = _parse_addr_header(msg.get_all("To") or [])
    cc_list = _parse_addr_header(msg.get_all("Cc") or [])

    internet_msg_id = str(msg.get("Message-ID") or "").strip()
    in_reply_to = str(msg.get("In-Reply-To") or "").strip()

    date_raw = str(msg.get("Date") or "").strip()
    received_iso = ""
    if date_raw:
        try:
            dt = parsedate_to_datetime(date_raw)
            if dt.tzinfo is None:
                dt = dt.replace(tzinfo=timezone.utc)
            received_iso = dt.astimezone().isoformat(timespec="seconds")
        except Exception:
            received_iso = ""
    if not received_iso:
        received_iso = datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds")

    plain_parts: list[str] = []
    html_parts: list[str] = []
    attachments: list[RawAttachmentMeta] = []
    cid_image_entries: list[tuple[str, str, str, bytes]] = []
    att_idx = 0

    for part in msg.walk():
        if part.is_multipart():
            continue
        cdisp = str(part.get_content_disposition() or "").lower()
        ctype = str(part.get_content_type() or "").lower()
        fname = part.get_filename()
        cid = str(part.get("Content-ID") or "").strip("<> ")
        payload_bytes = part.get_payload(decode=True) or b""

        is_attachment = bool(fname or cdisp == "attachment" or ((cid or cdisp == "inline") and not ctype.startswith("text/")))
        if is_attachment:
            safe_fname = str(fname or (cid.split("@", 1)[0] if cid else "") or f"attachment_{att_idx + 1}.bin").strip()
            ext = Path(safe_fname).suffix.lower()
            noise = is_inline_signature_noise(safe_fname, len(payload_bytes), cid)
            attachments.append(
                RawAttachmentMeta(
                    att_index=att_idx,
                    filename=safe_fname,
                    ext=ext,
                    size_bytes=len(payload_bytes),
                    content_id=cid,
                    is_inline_noise=noise,
                )
            )
            if ctype.startswith("image/") or ext in _EXT_TO_RASTER_MIME:
                cid_image_entries.append((cid, safe_fname, ctype, payload_bytes))
            att_idx += 1
        elif ctype == "text/plain":
            plain_parts.append(_decode_part_bytes(payload_bytes, part.get_content_charset()))
        elif ctype == "text/html":
            html_parts.append(_decode_part_bytes(payload_bytes, part.get_content_charset()))

    body_text = _clean_extracted_plain_text("\n".join(plain_parts))
    body_html = "\n".join(html_parts).strip()
    if not body_text and body_html:
        soup = BeautifulSoup(body_html, "html.parser")
        for bad in soup(["script", "style"]):
            bad.decompose()
        body_text = _clean_extracted_plain_text(soup.get_text("\n"))
    if pre_sanitize_html and body_html:
        body_html = sanitize_email_html(body_html)
    if body_html and cid_image_entries:
        body_html = replace_cid_sources_in_html(body_html, build_cid_data_uri_map(cid_image_entries))
    if body_html:
        body_html = neutralize_orphan_cid_sources(body_html)

    uid = message_uid or f"eml:{hashlib.sha1(raw_bytes).hexdigest()}"
    raw_meta: dict[str, Any] = {}
    eff_folder_id = folder_id
    if source_path:
        raw_meta["source_path"] = source_path
        f_role, det_fid = detect_local_mail_folder_role(source_path)
        if f_role:
            raw_meta["folder_role"] = f_role
        if eff_folder_id == "imported" and det_fid != "imported":
            eff_folder_id = det_fid

    hdr = RawMailHeader(
        message_uid=uid,
        connector_type=connector_type,
        store_id=store_id,
        folder_id=eff_folder_id,
        entry_id=source_path or uid,
        internet_msg_id=internet_msg_id,
        in_reply_to=in_reply_to,
        conversation_topic=subj,
        subject=subj,
        sender_name=sender_name,
        sender_email=sender_email,
        to_recipients=to_list,
        cc_recipients=cc_list,
        received_at_iso=received_iso,
        is_unread=False,
        importance=1,
        has_attachments=bool(attachments),
        preview_text=body_text[:255],
        raw_meta=raw_meta,
    )
    return RawMailDetail(
        header=hdr,
        body_text=body_text,
        body_html=body_html,
        body_status="hydrated",
        attachments=attachments,
    )


def save_attachment_from_eml(
    eml_source: Path | bytes,
    att_index: int,
    dest_path: Path,
) -> Path:
    raw_bytes = eml_source.read_bytes() if isinstance(eml_source, Path) else eml_source
    msg = email.message_from_bytes(raw_bytes, policy=policy.default)
    cur_idx = 0
    for part in msg.walk():
        if part.is_multipart():
            continue
        cdisp = str(part.get_content_disposition() or "").lower()
        ctype = str(part.get_content_type() or "").lower()
        fname = part.get_filename()
        cid = str(part.get("Content-ID") or "").strip("<> ")
        is_attachment = bool(fname or cdisp == "attachment" or ((cid or cdisp == "inline") and not ctype.startswith("text/")))
        if is_attachment:
            if cur_idx == att_index:
                dest_path.parent.mkdir(parents=True, exist_ok=True)
                dest_path.write_bytes(part.get_payload(decode=True) or b"")
                return dest_path
            cur_idx += 1
    raise FileNotFoundError(f"Attachment index {att_index} not found in EML message.")


def _safe_msg_str(msg: Any, attr_name: str) -> str:
    """Safely read an extract_msg string property even when upstream decodeRfc2047 hits GBK bytes declared as gb2312."""
    try:
        val = getattr(msg, attr_name, "")
        return str(val or "").strip()
    except (UnicodeDecodeError, LookupError):
        if attr_name == "sender":
            for fallback_attr in ("senderEmail",):
                try:
                    fb = str(getattr(msg, fallback_attr, "") or "").strip()
                    if fb:
                        return fb
                except Exception:
                    pass
        return ""
    except Exception:
        return ""


def parse_msg_file(
    msg_path: Path,
    message_uid: str = "",
    pre_sanitize_html: bool = False,
    defer_rtf_html: bool = False,
) -> RawMailDetail:
    import extract_msg

    msg = None
    last_exc: Exception | None = None
    for enc_override in (None, "gb18030", "utf-8", "cp1258", "latin1"):
        try:
            if enc_override is None:
                msg = extract_msg.openMsg(str(msg_path))
            else:
                msg = extract_msg.openMsg(str(msg_path), overrideEncoding=enc_override)
            break
        except (UnicodeDecodeError, LookupError) as exc:
            last_exc = exc
            continue
    if msg is None:
        if last_exc is not None:
            raise last_exc
        msg = extract_msg.openMsg(str(msg_path))

    try:
        subj = recover_unicode_subject_from_backup_filename(_safe_msg_str(msg, "subject"), msg_path)
        sender_raw = _safe_msg_str(msg, "sender")
        from_parsed = _parse_addr_header([sender_raw])
        s_name = from_parsed[0]["name"] if from_parsed else sender_raw.strip("'\" ")
        s_email = from_parsed[0]["email"] if (from_parsed and "@" in from_parsed[0]["email"]) else ""
        if not s_email:
            alt_sender_em = str(getattr(msg, "senderEmail", "") or "").strip()
            m_alt = _SIMPLE_EMAIL_RE.search(alt_sender_em)
            if m_alt:
                s_email = m_alt.group(1).lower()
        if not s_email:
            hdr_dict = getattr(msg, "headerDict", None) or {}
            if isinstance(hdr_dict, dict) and hdr_dict.get("From"):
                hp = _parse_addr_header([str(hdr_dict["From"])])
                if hp and hp[0]["email"]:
                    s_email = hp[0]["email"]
                    if not s_name:
                        s_name = hp[0]["name"]

        to_list: list[dict[str, str]] = []
        cc_list: list[dict[str, str]] = []
        seen_to: set[str] = set()
        seen_cc: set[str] = set()

        for r in getattr(msg, "recipients", None) or []:
            try:
                rtype = int(getattr(r, "type", 1) or 1) & 0x0F
            except Exception:
                rtype = 1
            r_em_raw = str(getattr(r, "email", "") or "").strip()
            r_nm_raw = str(getattr(r, "name", "") or "").strip().strip("'\" ")
            m_em = _SIMPLE_EMAIL_RE.search(r_em_raw) or _SIMPLE_EMAIL_RE.search(r_nm_raw)
            clean_em = m_em.group(1).lower() if m_em else ""
            disp_nm = "" if (r_nm_raw.lower() == clean_em or r_nm_raw.strip("<> ").lower() == clean_em) else r_nm_raw
            if not clean_em and not disp_nm:
                continue
            if rtype == 2:
                key = clean_em or f"name:{disp_nm.lower()}"
                if key not in seen_cc:
                    seen_cc.add(key)
                    cc_list.append({"name": disp_nm, "email": clean_em})
            elif rtype == 1:
                key = clean_em or f"name:{disp_nm.lower()}"
                if key not in seen_to:
                    seen_to.add(key)
                    to_list.append({"name": disp_nm, "email": clean_em})

        for item in _parse_addr_header([_safe_msg_str(msg, "to")]):
            key = item["email"] or f"name:{item['name'].lower()}"
            if key and key not in seen_to:
                seen_to.add(key)
                to_list.append(item)
        for item in _parse_addr_header([_safe_msg_str(msg, "cc")]):
            key = item["email"] or f"name:{item['name'].lower()}"
            if key and key not in seen_cc:
                seen_cc.add(key)
                cc_list.append(item)
        rec_dt = getattr(msg, "date", None)
        if isinstance(rec_dt, datetime):
            if rec_dt.tzinfo is None:
                rec_dt = rec_dt.replace(tzinfo=timezone.utc)
            rec_iso = rec_dt.astimezone().isoformat(timespec="seconds")
        else:
            rec_iso = datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds")

        body_text = _clean_extracted_plain_text(_safe_msg_str(msg, "body"))
        has_direct_html_stream = bool(
            hasattr(msg, "exists")
            and (msg.exists("__substg1.0_10130102") or msg.exists("__substg1.0_1013001F") or msg.exists("__substg1.0_1013001E"))
        )
        if defer_rtf_html and body_text and not has_direct_html_stream:
            body_html = ""
        else:
            try:
                html_raw = msg.htmlBody
            except Exception:
                html_raw = ""
            if isinstance(html_raw, bytes):
                body_html = _decode_part_bytes(html_raw, "utf-8")
            else:
                body_html = str(html_raw or "").strip()

        atts: list[RawAttachmentMeta] = []
        cid_image_entries: list[tuple[str, str, str, bytes]] = []
        need_cid_bytes = bool(body_html and "cid:" in body_html.lower())
        for idx, att in enumerate(msg.attachments):
            fname = str(att.longFilename or att.shortFilename or f"attachment_{idx + 1}.bin").strip()
            cid = str(getattr(att, "cid", "") or "").strip("<> ")
            ext = Path(fname).suffix.lower()
            is_raster = ext in _EXT_TO_RASTER_MIME
            if is_raster and need_cid_bytes:
                data = att.data if isinstance(att.data, bytes) else b""
                size_b = len(data)
                cid_image_entries.append((cid, fname, _EXT_TO_RASTER_MIME[ext], data))
            else:
                raw_len = getattr(att, "data", b"")
                size_b = len(raw_len) if isinstance(raw_len, bytes) else 0
            atts.append(
                RawAttachmentMeta(
                    att_index=idx,
                    filename=fname,
                    ext=ext,
                    size_bytes=size_b,
                    content_id=cid,
                    is_inline_noise=is_inline_signature_noise(fname, size_b, cid),
                )
            )

        if not body_text and body_html:
            soup = BeautifulSoup(body_html, "html.parser")
            for bad in soup(["script", "style"]):
                bad.decompose()
            body_text = _clean_extracted_plain_text(soup.get_text("\n"))
        if pre_sanitize_html and body_html:
            body_html = sanitize_email_html(body_html)
        if body_html and cid_image_entries:
            body_html = replace_cid_sources_in_html(body_html, build_cid_data_uri_map(cid_image_entries))
        if body_html:
            body_html = neutralize_orphan_cid_sources(body_html)

        uid = message_uid or f"msg:{hashlib.sha1(msg_path.read_bytes()).hexdigest()}"
        folder_role, detected_fid = detect_local_mail_folder_role(msg_path)
        raw_meta: dict[str, Any] = {"source_path": str(msg_path)}
        if folder_role:
            raw_meta["folder_role"] = folder_role
        hdr = RawMailHeader(
            message_uid=uid,
            connector_type="file_import",
            store_id="local",
            folder_id=detected_fid,
            entry_id=str(msg_path),
            internet_msg_id=str(getattr(msg, "messageId", "") or "").strip(),
            in_reply_to=str(getattr(msg, "inReplyTo", "") or "").strip(),
            conversation_topic=subj,
            subject=subj,
            sender_name=s_name,
            sender_email=s_email,
            to_recipients=to_list,
            cc_recipients=cc_list,
            received_at_iso=rec_iso,
            is_unread=False,
            importance=1,
            has_attachments=bool(atts),
            preview_text=body_text[:255],
            raw_meta=raw_meta,
        )
        return RawMailDetail(
            header=hdr,
            body_text=body_text,
            body_html=body_html,
            body_status="hydrated",
            attachments=atts,
        )
    finally:
        msg.close()


def save_attachment_from_msg(msg_path: Path, att_index: int, dest_path: Path) -> Path:
    import extract_msg

    msg = extract_msg.openMsg(str(msg_path))
    try:
        if att_index < 0 or att_index >= len(msg.attachments):
            raise FileNotFoundError(f"Attachment index {att_index} out of range in {msg_path}")
        att = msg.attachments[att_index]
        data = att.data if isinstance(att.data, bytes) else b""
        dest_path.parent.mkdir(parents=True, exist_ok=True)
        dest_path.write_bytes(data)
        return dest_path
    finally:
        msg.close()


def import_mail_files(paths: list[Path]) -> list[RawMailDetail]:
    results: list[RawMailDetail] = []
    for p in paths:
        path = Path(p)
        if not path.is_file():
            continue
        ext = path.suffix.lower()
        if ext == ".eml":
            results.append(parse_eml_bytes(path.read_bytes(), source_path=str(path)))
        elif ext == ".msg":
            results.append(parse_msg_file(path))
    return results
