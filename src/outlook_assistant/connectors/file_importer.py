from __future__ import annotations

import base64
from datetime import datetime, timezone
import email
from email import policy
from email.header import decode_header
from email.parser import HeaderParser
from email.utils import getaddresses, parsedate_to_datetime
import hashlib
import html as _html_mod
from pathlib import Path
import re
from typing import Any
import unicodedata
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


_C1_SRC_CHARS = "".join(chr(cp) for cp in range(0x80, 0xA0))
_C1_DST_CHARS = "".join(
    bytes([cp]).decode("cp1252", errors="replace").replace("\ufffd", " ")
    for cp in range(0x80, 0xA0)
)
_C1_TO_CP1252_TABLE = str.maketrans(_C1_SRC_CHARS, _C1_DST_CHARS)

_CHARSET_UPGRADE_MAP: dict[str, str] = {
    "gb2312": "gb18030",
    "gb_2312-80": "gb18030",
    "gbk": "gb18030",
    "cp936": "gb18030",
    "ms936": "gb18030",
    "big5": "cp950",
    "big5-hkscs": "cp950",
    "shift_jis": "cp932",
    "shift-jis": "cp932",
    "sjis": "cp932",
    "windows-31j": "cp932",
    "ms932": "cp932",
    "euc-kr": "cp949",
    "ks_c_5601-1987": "cp949",
    "ks_c_5601": "cp949",
    "windows-1258": "cp1258",
    "iso-8859-1": "cp1252",
    "iso-8859-15": "cp1252",
    "latin1": "cp1252",
    "latin-1": "cp1252",
}

_META_CHARSET_RE = re.compile(rb'charset\s*=\s*["\']?\s*([A-Za-z0-9_\-]+)', re.IGNORECASE)
_URL_STRIP_RE = re.compile(r"(?:https?://|mailto:)\S+", re.IGNORECASE)
_GARBLED_TEXT_RE = re.compile(
    r"(?:[aeiouyăâêôơưAEIOUYĂÂÊÔƠƯýÝ][ÌÒÞòì]"
    r"|[ðÐ][a-zà-ỹA-ZÀ-Ỹ]|[a-zà-ỹA-ZÀ-Ỹ]ð"
    r"|ý[ờởỡợớưừửữựứôồổỗộốăằẳẵặắâầẩẫậấêềểễệếàảãáạòỏõóọùủũúụìỉĩíị]"
    r"|\b(?:cảm\s+õn|caÒm\s+õn|nhý|chýa|Thýõng|[Ðð]õn)\b"
    r"|[\x80-\x9f\ufffd]"
    r"|=\?[^?\s]+\?[bBqQ]\?[^?\s]*\?=)",
    re.IGNORECASE,
)
_GARBLED_QMARK_RE = re.compile(
    r"(?:[A-Za-zÀ-ỹ]\?[A-Za-zÀ-ỹ]"
    r"|\?[a-zà-ỹ]{1,}"
    r"|(?:^|[\s(\[{\"'])\?{2,}(?=[\s)\]}\"',.:;!?\dA-Za-z\uff0c\u3002]|$))"
)

# Windows GDI LOGFONT lfCharSet & RTF \ansicpg -> Python codec ([MS-OXRTFEX])
_FCHARSET_TO_CODEC: dict[int, str] = {
    0: "cp1252",
    1: "cp1252",
    2: "cp1252",
    77: "mac_roman",
    128: "cp932",     # SHIFTJIS_CHARSET (Japanese)
    129: "cp949",     # HANGUL_CHARSET (Korean)
    130: "johab",     # JOHAB_CHARSET
    134: "gb18030",   # GB2312_CHARSET (Simplified Chinese + GBK superset)
    136: "cp950",     # CHINESEBIG5_CHARSET (Traditional Chinese)
    161: "cp1253",    # GREEK_CHARSET
    162: "cp1254",    # TURKISH_CHARSET
    163: "cp1258",    # VIETNAMESE_CHARSET
    177: "cp1255",    # HEBREW_CHARSET
    178: "cp1256",    # ARABIC_CHARSET
    186: "cp1257",    # BALTIC_CHARSET
    204: "cp1251",    # RUSSIAN_CHARSET
    222: "cp874",     # THAI_CHARSET
    238: "cp1250",    # EASTEUROPE_CHARSET
    254: "cp437",
}
_ANSICPG_TO_CODEC: dict[int, str] = {
    65001: "utf-8",
    1258: "cp1258",
    1252: "cp1252",
    1250: "cp1250",
    1251: "cp1251",
    1253: "cp1253",
    1254: "cp1254",
    1255: "cp1255",
    1256: "cp1256",
    1257: "cp1257",
    932: "cp932",
    936: "gb18030",
    949: "cp949",
    950: "cp950",
    54936: "gb18030",
    20866: "koi8_r",
    21866: "koi8_u",
    28591: "cp1252",
    28592: "iso8859_2",
    28605: "cp1252",
    874: "cp874",
}
_ANSICPG_RE = re.compile(rb"\\ansicpg(\d+)")
_DEFF_RE = re.compile(rb"\\deff(\d+)")
_FONTTBL_ENTRY_RE = re.compile(rb"\{\\f(\d+)\b[^{}]*?\\fcharset(\d+)\b[^{}]*\}")
_FONTTBL_CPG_RE = re.compile(rb"\{\\f(\d+)\b[^{}]*?\\cpg(\d+)\b[^{}]*\}")
_RTF_TOKEN_RE = re.compile(
    rb"\\'[0-9a-fA-F]{2}"
    rb"|\\[\\{}~_-]"
    rb"|\\(?:\r\n|\r|\n)"
    rb"|\\[a-zA-Z]+(?:-?\d+)?[ ]?"
    rb"|\\\*?"
    rb"|[{}]"
    rb"|[\r\n]+"
    rb"|[^\\{}\r\n]+"
)
_CW_PARSE_RE = re.compile(rb"^\\([a-zA-Z]+)(-?\d+)? ?$")
_RTF_SKIP_DESTS = {
    b"fonttbl",
    b"colortbl",
    b"stylesheet",
    b"info",
    b"pict",
    b"object",
    b"themedata",
    b"colorschememapping",
    b"datastore",
    b"latentstyles",
    b"listtable",
    b"listoverridetable",
    b"revtbl",
    b"rsidtbl",
    b"generator",
    b"xmlnstbl",
}
_STYLE_SCRIPT_HEAD_RE = re.compile(
    r"<(?:style|script|head|xml)\b[^>]*>[\s\S]*?</(?:style|script|head|xml)>|<!--[\s\S]*?-->",
    re.IGNORECASE,
)
_BLOCK_TAG_RE = re.compile(
    r"</?(?:p|div|br|tr|li|h[1-6]|table|blockquote|hr)\b[^>]*>",
    re.IGNORECASE,
)
_ANY_TAG_RE = re.compile(r"<[^>]+>")
_MULTI_BLANK_RE = re.compile(r"[ \t\f\v]+")
_MULTI_NL_RE = re.compile(r"(?:\s*\n\s*){3,}")


def repair_c1_cp1252_chars(text: str) -> str:
    """Translate C1 control characters (U+0080..U+009F from ISO-8859-1/15 mis-decode) into proper CP1252 punctuation."""
    if not text:
        return ""
    s = text.translate(_C1_TO_CP1252_TABLE)
    return unicodedata.normalize("NFC", s)


def has_garbled_mail_text(text: str, check_qmark: bool = True) -> bool:
    """Detect CP1258-as-1252 mojibake (ThaÒo, ðýợc, cảm õn, ngýời, Ðon), C1/replacement chars, unresolved RFC2047, or ANSI '?' loss."""
    if not text:
        return False
    if _GARBLED_TEXT_RE.search(text):
        return True
    if check_qmark and "?" in text:
        stripped = _URL_STRIP_RE.sub(" ", text)
        if "<" in stripped and ">" in stripped:
            stripped = _ANY_TAG_RE.sub(" ", stripped)
        if _GARBLED_QMARK_RE.search(stripped):
            return True
    return False


def fast_html_to_text(raw_html: str) -> str:
    """Convert email HTML to clean readable Unicode plain text in <0.5ms."""
    if not raw_html:
        return ""
    s = _STYLE_SCRIPT_HEAD_RE.sub(" ", raw_html)
    s = _BLOCK_TAG_RE.sub("\n", s)
    s = _ANY_TAG_RE.sub(" ", s)
    s = _html_mod.unescape(s).replace("\xa0", " ")
    s = repair_c1_cp1252_chars(s)
    lines = [_MULTI_BLANK_RE.sub(" ", ln).strip() for ln in s.splitlines()]
    out = "\n".join(ln for ln in lines if ln)
    return _clean_extracted_plain_text(_MULTI_NL_RE.sub("\n\n", out))


def decode_rfc2047_robust(raw_val: str) -> str:
    """Decode RFC-2047 MIME encoded words with GB2312->GB18030, CP1258, CJK, and C1 CP1252 recovery."""
    if not raw_val:
        return ""
    s = repair_c1_cp1252_chars(str(raw_val))
    if "=?" not in s:
        return s.strip()
    s_spaced = re.sub(r"(=\?[^?\s]+\?[bBqQ]\?[^?\s]*\?=)", r" \1 ", s)
    parts: list[str] = []
    try:
        decoded_pairs = decode_header(s_spaced)
    except Exception:
        return s.strip()
    for chunk, enc in decoded_pairs:
        if isinstance(chunk, str):
            parts.append(chunk)
            continue
        cands: list[str] = []
        if enc:
            low = enc.strip().lower()
            cands.append(_CHARSET_UPGRADE_MAP.get(low, low))
        cands.extend(["utf-8", "gb18030", "cp932", "cp950", "cp949", "cp1258", "cp1252"])
        decoded: str | None = None
        for c in cands:
            try:
                decoded = chunk.decode(c)
                break
            except (LookupError, UnicodeDecodeError):
                continue
        if decoded is None:
            decoded = chunk.decode("utf-8", errors="replace")
        parts.append(decoded)
    joined = re.sub(r"\s{2,}", " ", "".join(parts)).strip()
    return repair_c1_cp1252_chars(joined)


def decode_rtf_stream(rtf_bytes: bytes) -> tuple[str, str]:
    """De-encapsulate [MS-OXRTFEX] RTF bytes into (body_html, plain_text) with per-font \\fcharset (CP1258/GB18030/CJK) fidelity."""
    if not rtf_bytes:
        return ("", "")
    is_from_html = b"\\fromhtml" in rtf_bytes[:600]
    default_codec = "cp1252"
    m_cpg = _ANSICPG_RE.search(rtf_bytes[:600])
    if m_cpg:
        cpg_num = int(m_cpg.group(1))
        cand = _ANSICPG_TO_CODEC.get(cpg_num, f"cp{cpg_num}")
        try:
            b"a".decode(cand)
            default_codec = cand
        except LookupError:
            default_codec = "cp1252"

    default_font = 0
    m_deff = _DEFF_RE.search(rtf_bytes[:600])
    if m_deff:
        default_font = int(m_deff.group(1))

    font_codecs: dict[int, str] = {}
    ft_pos = rtf_bytes.find(b"{\\fonttbl")
    if ft_pos >= 0:
        depth = 0
        end_pos = min(len(rtf_bytes), ft_pos + 32768)
        for i in range(ft_pos, end_pos):
            b_ch = rtf_bytes[i]
            if b_ch == 123:
                depth += 1
            elif b_ch == 125:
                depth -= 1
                if depth <= 0:
                    end_pos = i + 1
                    break
        ft_slice = rtf_bytes[ft_pos:end_pos]
        for fm in _FONTTBL_ENTRY_RE.finditer(ft_slice):
            fcs = int(fm.group(2))
            if fcs in _FCHARSET_TO_CODEC:
                font_codecs[int(fm.group(1))] = _FCHARSET_TO_CODEC[fcs]
        for fm in _FONTTBL_CPG_RE.finditer(ft_slice):
            fcpg = int(fm.group(2))
            cand = _ANSICPG_TO_CODEC.get(fcpg, f"cp{fcpg}")
            try:
                b"a".decode(cand)
                font_codecs[int(fm.group(1))] = cand
            except LookupError:
                pass

    cur_codec = font_codecs.get(default_font, default_codec)
    cur_uc = 1
    html_ignore = False
    stack: list[tuple[str, int, str]] = []
    mode = "normal"
    last_mhtml_id: bytes | None = None

    out_parts: list[str] = []
    byte_buf = bytearray()
    byte_buf_codec = cur_codec

    def flush_bytes() -> None:
        if not byte_buf:
            return
        raw_b = bytes(byte_buf)
        byte_buf.clear()
        for enc in (byte_buf_codec, default_codec, "utf-8", "gb18030", "cp1258", "cp1252"):
            try:
                out_parts.append(raw_b.decode(enc))
                return
            except UnicodeDecodeError:
                continue
        out_parts.append(raw_b.decode("cp1252", errors="replace"))

    skip_chars_after_u = 0
    pending_star = False

    for tok in _RTF_TOKEN_RE.findall(rtf_bytes):
        b0 = tok[0]
        if mode == "skip":
            if b0 == 123:
                stack.append((cur_codec, cur_uc, mode))
            elif b0 == 125 and stack:
                cur_codec, cur_uc, mode = stack.pop()
            continue

        if skip_chars_after_u > 0:
            if b0 == 92 and len(tok) == 4 and tok[1] == 39:
                skip_chars_after_u -= 1
                continue
            if b0 not in (92, 123, 125, 10, 13):
                if len(tok) <= skip_chars_after_u:
                    skip_chars_after_u -= len(tok)
                    continue
                tok = tok[skip_chars_after_u:]
                b0 = tok[0]
                skip_chars_after_u = 0
            elif b0 in (10, 13):
                continue
            else:
                skip_chars_after_u = 0

        if b0 == 123:
            stack.append((cur_codec, cur_uc, mode))
            pending_star = False
            continue
        if b0 == 125:
            pending_star = False
            if stack:
                cur_codec, cur_uc, mode = stack.pop()
            continue
        if b0 in (10, 13):
            continue

        suppress = is_from_html and html_ignore and mode != "htmltag"
        if b0 != 92:
            pending_star = False
            if suppress:
                continue
            if not byte_buf and tok.isascii():
                out_parts.append(tok.decode("latin1"))
            else:
                if byte_buf and byte_buf_codec != cur_codec:
                    flush_bytes()
                byte_buf_codec = cur_codec
                byte_buf.extend(tok)
                flush_bytes()
            continue

        tlen = len(tok)
        b1 = tok[1] if tlen > 1 else 0
        if tlen == 4 and b1 == 39:  # \'hh
            pending_star = False
            if not suppress:
                if byte_buf and byte_buf_codec != cur_codec:
                    flush_bytes()
                byte_buf_codec = cur_codec
                byte_buf.append(int(tok[2:4], 16))
            continue
        if tlen == 2:
            if b1 == 42:  # \*
                pending_star = True
                continue
            if b1 in (92, 123, 125):
                pending_star = False
                if not suppress:
                    flush_bytes()
                    out_parts.append(chr(b1))
                continue
            if b1 == 126:  # \~
                pending_star = False
                if not suppress:
                    flush_bytes()
                    out_parts.append("\u00a0")
                continue
            if b1 in (45, 95):  # \- \_
                pending_star = False
                if not suppress:
                    flush_bytes()
                    out_parts.append("-")
                continue
        if b1 in (10, 13):
            pending_star = False
            if not suppress:
                flush_bytes()
                out_parts.append("\n")
            continue

        m_cw = _CW_PARSE_RE.match(tok)
        if not m_cw:
            pending_star = False
            continue
        word, param_bytes = m_cw.group(1), m_cw.group(2)

        if pending_star:
            pending_star = False
            if is_from_html and word == b"mhtmltag":
                last_mhtml_id = param_bytes
                mode = "htmltag"
            elif is_from_html and word == b"htmltag":
                if last_mhtml_id is not None and param_bytes == last_mhtml_id:
                    last_mhtml_id = None
                    mode = "skip"
                else:
                    last_mhtml_id = None
                    mode = "htmltag"
            else:
                mode = "skip"
            continue

        if word in _RTF_SKIP_DESTS:
            mode = "skip"
            continue
        if is_from_html and word == b"htmlrtf":
            html_ignore = (param_bytes != b"0")
            continue
        if word == b"f" and param_bytes:
            cur_codec = font_codecs.get(int(param_bytes), default_codec)
            continue
        if word == b"plain":
            cur_codec = font_codecs.get(default_font, default_codec)
            continue
        if word == b"uc" and param_bytes:
            cur_uc = max(0, int(param_bytes))
            continue

        if suppress:
            continue

        if word == b"u" and param_bytes:
            flush_bytes()
            code_pt = int(param_bytes)
            if code_pt < 0:
                code_pt += 65536
            out_parts.append(chr(code_pt))
            skip_chars_after_u = cur_uc
        elif word in (b"par", b"line"):
            flush_bytes()
            out_parts.append("\n")
        elif word == b"tab":
            flush_bytes()
            out_parts.append("\t")
        elif word == b"lquote":
            flush_bytes()
            out_parts.append("\u2018")
        elif word == b"rquote":
            flush_bytes()
            out_parts.append("\u2019")
        elif word == b"ldblquote":
            flush_bytes()
            out_parts.append("\u201c")
        elif word == b"rdblquote":
            flush_bytes()
            out_parts.append("\u201d")
        elif word == b"endash":
            flush_bytes()
            out_parts.append("\u2013")
        elif word == b"emdash":
            flush_bytes()
            out_parts.append("\u2014")
        elif word == b"bullet":
            flush_bytes()
            out_parts.append("\u2022")

    flush_bytes()
    text_res = "".join(out_parts)
    text_res = text_res.encode("utf-16", "surrogatepass").decode("utf-16", "replace")
    text_res = repair_c1_cp1252_chars(text_res)
    if is_from_html:
        return (text_res.strip(), "")
    return ("", _clean_extracted_plain_text(text_res))


def _clean_extracted_plain_text(text: str) -> str:
    cleaned = repair_c1_cp1252_chars(re.sub(r"[\ufffc\ufffd]+", "", text or ""))
    return cleaned.strip()


def _decode_part_bytes(raw: bytes, declared_charset: str | None) -> str:
    if not raw:
        return ""
    candidates: list[str] = []
    if declared_charset:
        low = declared_charset.strip().lower()
        candidates.append(_CHARSET_UPGRADE_MAP.get(low, low))
    else:
        m_meta = _META_CHARSET_RE.search(raw[:2048])
        if m_meta:
            m_low = m_meta.group(1).decode("ascii", errors="ignore").strip().lower()
            if m_low:
                candidates.append(_CHARSET_UPGRADE_MAP.get(m_low, m_low))
    # Always try multi-byte strict encodings (utf-8, gb18030) BEFORE permissive single-byte encodings (cp1258, cp1252)
    candidates.extend(["utf-8", "utf-8-sig", "gb18030", "cp932", "cp950", "cp949", "cp1258", "cp1252"])
    seen: set[str] = set()
    for enc in candidates:
        if not enc or enc in seen:
            continue
        seen.add(enc)
        try:
            return repair_c1_cp1252_chars(raw.decode(enc))
        except (LookupError, UnicodeDecodeError):
            continue
    return repair_c1_cp1252_chars(raw.decode("utf-8", errors="replace"))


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


def _count_rich_unicode_chars(text: str) -> int:
    return sum(1 for ch in (text or "") if ord(ch) > 0x00FF)


def recover_unicode_subject_from_backup_filename(raw_subject: str, file_path: Path | str) -> str:
    """Restore full Vietnamese/CJK Unicode subject from backup filename when ANSI .msg stripped or mangled diacritics."""
    subj = repair_c1_cp1252_chars((raw_subject or "").strip())
    if not file_path:
        return subj
    m = _BACKUP_FNAME_SUBJECT_RE.match(Path(file_path).stem.strip())
    if not m:
        return subj
    fname_subj = repair_c1_cp1252_chars(m.group(1).strip())
    if not fname_subj or "?" in fname_subj:
        return subj
    if not subj:
        return re.sub(r"^(RE|FW|FWD)_(\s*)", r"\1: ", fname_subj, flags=re.IGNORECASE)

    subj_is_damaged = bool(
        ("?" in subj and _MOJIBAKE_QMARK_RE.search(subj))
        or has_garbled_mail_text(subj)
        or (_count_rich_unicode_chars(fname_subj) > _count_rich_unicode_chars(subj))
    )
    if not subj_is_damaged:
        return subj

    if len(fname_subj) == len(subj):
        merged_chars = [
            subj[i] if (fc == "_" and subj[i] in ":/\\|") else fc
            for i, fc in enumerate(fname_subj)
        ]
        return "".join(merged_chars)

    restored = re.sub(r"^(RE|FW|FWD)_(\s*)", r"\1: ", fname_subj, flags=re.IGNORECASE)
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
    normalized = [
        _normalize_addr_separators(decode_rfc2047_robust(str(v or "")))
        for v in (values or [])
        if str(v or "").strip()
    ]
    if not normalized:
        return []
    out: list[dict[str, str]] = []
    seen: set[tuple[str, str]] = set()
    for name, addr in getaddresses(normalized):
        clean_addr = (addr or "").strip().strip("'\"").lower()
        if clean_addr and "@" not in clean_addr:
            m = _SIMPLE_EMAIL_RE.search(clean_addr)
            clean_addr = m.group(1).lower() if m else ""
        clean_name = decode_rfc2047_robust((name or "").strip().strip("'\"")).strip("'\" ")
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


def _parse_transport_headers_bytes(raw_hdr_bytes: bytes) -> dict[str, Any]:
    """Parse raw RFC-2822 PidTagTransportMessageHeaders (007D001E) into clean Unicode subject, from, to, cc."""
    if not raw_hdr_bytes:
        return {}
    hdr_str = raw_hdr_bytes.decode("utf-8", errors="surrogateescape")
    parsed = HeaderParser().parsestr(hdr_str)

    def _clean_hdr_values(field_name: str) -> list[str]:
        vals = parsed.get_all(field_name) or []
        out_v: list[str] = []
        for raw_v in vals:
            v = str(raw_v or "")
            try:
                vb = v.encode("utf-8", errors="surrogateescape")
                for enc in ("utf-8", "gb18030", "cp932", "cp950", "cp949", "cp1258", "cp1252"):
                    try:
                        v = vb.decode(enc)
                        break
                    except UnicodeDecodeError:
                        continue
            except Exception:
                pass
            cleaned = decode_rfc2047_robust(v)
            if cleaned:
                out_v.append(cleaned)
        return out_v

    subj_vals = _clean_hdr_values("Subject")
    return {
        "subject": subj_vals[0] if subj_vals else "",
        "from": _parse_addr_header(_clean_hdr_values("From")),
        "to": _parse_addr_header(_clean_hdr_values("To")),
        "cc": _parse_addr_header(_clean_hdr_values("Cc")),
    }


def _upgrade_recipient_names_from_transport(
    target_list: list[dict[str, str]],
    transport_list: list[dict[str, str]],
) -> None:
    if not transport_list:
        return
    best_name_by_email: dict[str, str] = {}
    for item in transport_list:
        em = (item.get("email") or "").strip().lower()
        nm = (item.get("name") or "").strip().strip("'\" ")
        if em and nm and not has_garbled_mail_text(nm):
            best_name_by_email[em] = nm
    if not best_name_by_email:
        return
    for item in target_list:
        em = (item.get("email") or "").strip().lower()
        cur_nm = (item.get("name") or "").strip()
        better = best_name_by_email.get(em, "")
        if better and (
            not cur_nm
            or has_garbled_mail_text(cur_nm)
            or _count_rich_unicode_chars(better) > _count_rich_unicode_chars(cur_nm)
        ):
            item["name"] = better


def parse_eml_bytes(
    raw_bytes: bytes,
    message_uid: str = "",
    connector_type: str = "file_import",
    store_id: str = "local",
    folder_id: str = "imported",
    source_path: str = "",
    pre_sanitize_html: bool = False,
) -> RawMailDetail:
    raw_hdr_info = _parse_transport_headers_bytes(raw_bytes.split(b"\r\n\r\n", 1)[0].split(b"\n\n", 1)[0])
    msg = email.message_from_bytes(raw_bytes, policy=policy.default)
    subj = decode_rfc2047_robust(str(msg.get("Subject") or "").strip())
    if raw_hdr_info.get("subject") and (not subj or has_garbled_mail_text(subj)):
        subj = raw_hdr_info["subject"]
    from_parsed = raw_hdr_info.get("from") or _parse_addr_header(msg.get_all("From") or [])
    sender_name = from_parsed[0]["name"] if from_parsed else ""
    sender_email = from_parsed[0]["email"] if from_parsed else ""

    to_list = raw_hdr_info.get("to") or _parse_addr_header(msg.get_all("To") or [])
    cc_list = raw_hdr_info.get("cc") or _parse_addr_header(msg.get_all("Cc") or [])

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
            safe_fname = decode_rfc2047_robust(
                str(fname or (cid.split("@", 1)[0] if cid else "") or f"attachment_{att_idx + 1}.bin").strip()
            )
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
        transport_info: dict[str, Any] = {}
        if hasattr(msg, "exists") and hasattr(msg, "getStream"):
            try:
                if msg.exists("__substg1.0_007D001F"):
                    raw_th = msg.getStream("__substg1.0_007D001F")
                    if isinstance(raw_th, bytes):
                        transport_info = _parse_transport_headers_bytes(
                            raw_th.decode("utf-16-le", errors="ignore").encode("utf-8")
                        )
                elif msg.exists("__substg1.0_007D001E"):
                    raw_th = msg.getStream("__substg1.0_007D001E")
                    if isinstance(raw_th, bytes):
                        transport_info = _parse_transport_headers_bytes(raw_th)
            except Exception:
                transport_info = {}

        raw_msg_subj = decode_rfc2047_robust(_safe_msg_str(msg, "subject"))
        if transport_info.get("subject") and (
            not raw_msg_subj
            or has_garbled_mail_text(raw_msg_subj)
            or _count_rich_unicode_chars(transport_info["subject"]) > _count_rich_unicode_chars(raw_msg_subj)
        ):
            raw_msg_subj = str(transport_info["subject"])
        subj = recover_unicode_subject_from_backup_filename(raw_msg_subj, msg_path)

        sender_raw = decode_rfc2047_robust(_safe_msg_str(msg, "sender"))
        from_parsed = _parse_addr_header([sender_raw])
        s_name = from_parsed[0]["name"] if from_parsed else sender_raw.strip("'\" ")
        s_email = from_parsed[0]["email"] if (from_parsed and "@" in from_parsed[0]["email"]) else ""
        if transport_info.get("from"):
            tf0 = transport_info["from"][0]
            if not s_email and tf0.get("email"):
                s_email = tf0["email"]
            if tf0.get("name") and (
                not s_name
                or has_garbled_mail_text(s_name)
                or _count_rich_unicode_chars(tf0["name"]) > _count_rich_unicode_chars(s_name)
            ):
                s_name = tf0["name"].strip("'\" ")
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
            r_nm_raw = decode_rfc2047_robust(str(getattr(r, "name", "") or "").strip()).strip("'\" ")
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

        _upgrade_recipient_names_from_transport(to_list, transport_info.get("to") or [])
        _upgrade_recipient_names_from_transport(cc_list, transport_info.get("cc") or [])

        rec_dt = getattr(msg, "date", None)
        if isinstance(rec_dt, datetime):
            if rec_dt.tzinfo is None:
                rec_dt = rec_dt.replace(tzinfo=timezone.utc)
            rec_iso = rec_dt.astimezone().isoformat(timespec="seconds")
        else:
            rec_iso = datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds")

        body_text = _clean_extracted_plain_text(_safe_msg_str(msg, "body"))
        is_unicode_msg = bool(getattr(msg, "areStringsUnicode", True))
        body_needs_rtf_unicode = bool(
            not body_text or not is_unicode_msg or has_garbled_mail_text(body_text)
        )
        has_direct_html_stream = bool(
            hasattr(msg, "exists")
            and (msg.exists("__substg1.0_10130102") or msg.exists("__substg1.0_1013001F") or msg.exists("__substg1.0_1013001E"))
        )
        has_compressed_rtf_stream = bool(
            hasattr(msg, "exists") and hasattr(msg, "getStream") and msg.exists("__substg1.0_10090102")
        )

        rtf_html = ""
        rtf_plain = ""
        if has_compressed_rtf_stream and (not defer_rtf_html or body_needs_rtf_unicode):
            try:
                import compressed_rtf

                comp_bytes = msg.getStream("__substg1.0_10090102")
                if isinstance(comp_bytes, bytes) and comp_bytes:
                    rtf_html, rtf_plain = decode_rtf_stream(compressed_rtf.decompress(comp_bytes))
            except Exception:
                rtf_html, rtf_plain = ("", "")

        if body_needs_rtf_unicode and (rtf_html or rtf_plain):
            recovered_txt = fast_html_to_text(rtf_html) if rtf_html else rtf_plain
            if recovered_txt:
                body_text = recovered_txt

        if defer_rtf_html and body_text and not has_direct_html_stream:
            body_html = ""
        elif rtf_html and not has_direct_html_stream:
            body_html = rtf_html
        else:
            try:
                html_raw = msg.htmlBody
            except Exception:
                html_raw = ""
            if isinstance(html_raw, bytes):
                body_html = _decode_part_bytes(html_raw, None)
            else:
                body_html = repair_c1_cp1252_chars(str(html_raw or "").strip())
            if rtf_html and (not body_html or has_garbled_mail_text(body_html, check_qmark=False)):
                body_html = rtf_html

        atts: list[RawAttachmentMeta] = []
        cid_image_entries: list[tuple[str, str, str, bytes]] = []
        need_cid_bytes = bool(body_html and "cid:" in body_html.lower())
        for idx, att in enumerate(msg.attachments):
            fname = repair_c1_cp1252_chars(
                decode_rfc2047_robust(str(att.longFilename or att.shortFilename or f"attachment_{idx + 1}.bin").strip())
            )
            if "Ð" in fname or "ð" in fname:
                try:
                    p_fn = f"__attach_version1.0_#{idx:08X}/__substg1.0_3707001E"
                    if hasattr(msg, "exists") and hasattr(msg, "getStream") and msg.exists(p_fn):
                        raw_fn = msg.getStream(p_fn)
                        if isinstance(raw_fn, bytes) and raw_fn:
                            fname = repair_c1_cp1252_chars(raw_fn.rstrip(b"\x00").decode("cp1258", errors="replace"))
                except Exception:
                    pass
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
            body_text = fast_html_to_text(body_html)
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


def extract_msg_unicode_repair_fast(msg_path: Path | str, current_subject: str = "") -> dict[str, Any]:
    """Lightweight olefile + [MS-OXRTFEX] extractor for fast bulk database repair of ANSI .msg rows."""
    import compressed_rtf
    import olefile

    sp = Path(msg_path)
    out: dict[str, Any] = {
        "subject": recover_unicode_subject_from_backup_filename(current_subject, sp),
        "sender_name": "",
        "transport_to": [],
        "transport_cc": [],
        "body_text": "",
    }
    if not sp.is_file():
        return out
    with olefile.OleFileIO(str(sp)) as ole:
        if ole.exists("__substg1.0_007D001F"):
            raw_th = ole.openstream("__substg1.0_007D001F").read()
            th = _parse_transport_headers_bytes(raw_th.decode("utf-16-le", errors="ignore").encode("utf-8"))
        elif ole.exists("__substg1.0_007D001E"):
            th = _parse_transport_headers_bytes(ole.openstream("__substg1.0_007D001E").read())
        else:
            th = {}

        if th.get("subject"):
            t_subj = str(th["subject"])
            if not out["subject"] or has_garbled_mail_text(out["subject"]) or (
                _count_rich_unicode_chars(t_subj) > _count_rich_unicode_chars(out["subject"])
            ):
                out["subject"] = recover_unicode_subject_from_backup_filename(t_subj, sp)
        if th.get("from") and th["from"][0].get("name"):
            out["sender_name"] = th["from"][0]["name"].strip("'\" ")
        out["transport_to"] = th.get("to") or []
        out["transport_cc"] = th.get("cc") or []

        if ole.exists("__substg1.0_10090102"):
            comp = ole.openstream("__substg1.0_10090102").read()
            if comp:
                rtf_html, rtf_plain = decode_rtf_stream(compressed_rtf.decompress(comp))
                out["body_text"] = fast_html_to_text(rtf_html) if rtf_html else rtf_plain
    return out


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
