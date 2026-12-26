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


def _parse_addr_header(values: list[str]) -> list[dict[str, str]]:
    out: list[dict[str, str]] = []
    for name, addr in getaddresses(values or []):
        clean_addr = (addr or "").strip().lower()
        clean_name = (name or "").strip()
        if clean_addr or clean_name:
            out.append({"name": clean_name, "email": clean_addr})
    return out


def parse_eml_bytes(
    raw_bytes: bytes,
    message_uid: str = "",
    connector_type: str = "file_import",
    store_id: str = "local",
    folder_id: str = "imported",
    source_path: str = "",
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

    body_html = "\n".join(html_parts).strip()
    if body_html and cid_image_entries:
        body_html = replace_cid_sources_in_html(body_html, build_cid_data_uri_map(cid_image_entries))
    if body_html:
        body_html = neutralize_orphan_cid_sources(body_html)

    body_text = _clean_extracted_plain_text("\n".join(plain_parts))
    if not body_text and body_html:
        soup = BeautifulSoup(body_html, "html.parser")
        for bad in soup(["script", "style"]):
            bad.decompose()
        body_text = _clean_extracted_plain_text(soup.get_text("\n"))

    uid = message_uid or f"eml:{hashlib.sha1(raw_bytes).hexdigest()}"
    raw_meta: dict[str, Any] = {}
    if source_path:
        raw_meta["source_path"] = source_path

    hdr = RawMailHeader(
        message_uid=uid,
        connector_type=connector_type,
        store_id=store_id,
        folder_id=folder_id,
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


def parse_msg_file(msg_path: Path, message_uid: str = "") -> RawMailDetail:
    import extract_msg

    msg = extract_msg.openMsg(str(msg_path))
    try:
        subj = str(msg.subject or "").strip()
        sender_raw = str(msg.sender or "").strip()
        from_parsed = _parse_addr_header([sender_raw])
        s_name = from_parsed[0]["name"] if from_parsed else sender_raw
        s_email = from_parsed[0]["email"] if from_parsed else ""

        to_list = _parse_addr_header([str(msg.to or "")])
        cc_list = _parse_addr_header([str(msg.cc or "")])
        rec_dt = msg.date
        if isinstance(rec_dt, datetime):
            if rec_dt.tzinfo is None:
                rec_dt = rec_dt.replace(tzinfo=timezone.utc)
            rec_iso = rec_dt.astimezone().isoformat(timespec="seconds")
        else:
            rec_iso = datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds")

        body_text = _clean_extracted_plain_text(str(msg.body or ""))
        html_raw = msg.htmlBody
        if isinstance(html_raw, bytes):
            body_html = _decode_part_bytes(html_raw, "utf-8")
        else:
            body_html = str(html_raw or "").strip()

        atts: list[RawAttachmentMeta] = []
        cid_image_entries: list[tuple[str, str, str, bytes]] = []
        for idx, att in enumerate(msg.attachments):
            fname = str(att.longFilename or att.shortFilename or f"attachment_{idx + 1}.bin").strip()
            data = att.data if isinstance(att.data, bytes) else b""
            cid = str(getattr(att, "cid", "") or "").strip("<> ")
            ext = Path(fname).suffix.lower()
            atts.append(
                RawAttachmentMeta(
                    att_index=idx,
                    filename=fname,
                    ext=ext,
                    size_bytes=len(data),
                    content_id=cid,
                    is_inline_noise=is_inline_signature_noise(fname, len(data), cid),
                )
            )
            if ext in _EXT_TO_RASTER_MIME:
                cid_image_entries.append((cid, fname, _EXT_TO_RASTER_MIME[ext], data))

        if body_html and cid_image_entries:
            body_html = replace_cid_sources_in_html(body_html, build_cid_data_uri_map(cid_image_entries))
        if body_html:
            body_html = neutralize_orphan_cid_sources(body_html)
        if not body_text and body_html:
            soup = BeautifulSoup(body_html, "html.parser")
            for bad in soup(["script", "style"]):
                bad.decompose()
            body_text = _clean_extracted_plain_text(soup.get_text("\n"))

        uid = message_uid or f"msg:{hashlib.sha1(msg_path.read_bytes()).hexdigest()}"
        hdr = RawMailHeader(
            message_uid=uid,
            connector_type="file_import",
            store_id="local",
            folder_id="imported",
            entry_id=str(msg_path),
            internet_msg_id=str(getattr(msg, "messageId", "") or ""),
            in_reply_to=str(getattr(msg, "inReplyTo", "") or ""),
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
            raw_meta={"source_path": str(msg_path)},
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
