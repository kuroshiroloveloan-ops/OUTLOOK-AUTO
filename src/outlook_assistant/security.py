from __future__ import annotations

import base64
import re
from bs4 import BeautifulSoup, Comment

_DPAPI_PREFIX = "dpapi:"

_FORBIDDEN_TAGS = {
    "script",
    "style",
    "svg",
    "math",
    "iframe",
    "frame",
    "frameset",
    "object",
    "embed",
    "applet",
    "form",
    "input",
    "button",
    "select",
    "textarea",
    "meta",
    "base",
    "link",
    "noscript",
}

_URL_ATTRS = {"href", "src", "srcset", "action", "formaction", "xlink:href", "background", "poster"}
_SAFE_SCHEME_RE = re.compile(
    r"^(?:https?://|mailto:|tel:|cid:|#|/|data:image/(?:png|jpeg|jpg|gif|webp|bmp);base64,[a-z0-9+/=\s]+$)",
    re.IGNORECASE,
)
_DANGEROUS_STYLE_RE = re.compile(r"expression\s*\(|javascript\s*:|vbscript\s*:|@import|url\s*\(", re.IGNORECASE)


def dpapi_encrypt(plaintext: str) -> str:
    """Encrypt secret string with Windows DPAPI bound to current Windows user."""
    if not plaintext:
        return ""
    import win32crypt

    raw_bytes = plaintext.encode("utf-8")
    encrypted_blob = win32crypt.CryptProtectData(raw_bytes, "OutlookWorkAssistant", None, None, None, 0)
    b64 = base64.b64encode(encrypted_blob).decode("ascii")
    return f"{_DPAPI_PREFIX}{b64}"


def dpapi_decrypt(token: str) -> str:
    """Decrypt DPAPI token produced by dpapi_encrypt."""
    if not token:
        return ""
    if not token.startswith(_DPAPI_PREFIX):
        return token
    import win32crypt

    b64 = token[len(_DPAPI_PREFIX) :]
    try:
        blob = base64.b64decode(b64.encode("ascii"))
        _desc, raw_bytes = win32crypt.CryptUnprotectData(blob, None, None, None, 0)
        return raw_bytes.decode("utf-8")
    except Exception:
        return ""


def _is_safe_url_value(attr_name: str, raw_val: str) -> bool:
    compact = re.sub(r"[\x00-\x20]+", "", raw_val or "")
    if not compact:
        return True
    if attr_name == "srcset":
        for candidate in raw_val.split(","):
            tok = candidate.strip().split()[0] if candidate.strip() else ""
            tok_compact = re.sub(r"[\x00-\x20]+", "", tok)
            if tok_compact and ":" in tok_compact and not tok_compact.lower().startswith(("http://", "https://")):
                return False
        return True
    if ":" not in compact:
        return True
    return bool(_SAFE_SCHEME_RE.match(compact))


def sanitize_email_html(raw_html: str) -> str:
    """Sanitize untrusted email HTML by stripping scripts, styles, SVGs, iframes, event handlers, and unsafe URLs."""
    if not raw_html or not raw_html.strip():
        return ""

    soup = BeautifulSoup(raw_html, "html.parser")

    for comment in soup.find_all(string=lambda t: isinstance(t, Comment)):
        comment.extract()

    for tag_name in _FORBIDDEN_TAGS:
        for bad_tag in soup.find_all(tag_name):
            bad_tag.decompose()

    for tag in soup.find_all(True):
        attrs_to_remove: list[str] = []
        for attr_name, attr_val in list(tag.attrs.items()):
            lower_attr = attr_name.lower()
            if lower_attr.startswith("on") or lower_attr in {"srcdoc"}:
                attrs_to_remove.append(attr_name)
                continue

            val_str = " ".join(attr_val) if isinstance(attr_val, list) else str(attr_val or "")
            if lower_attr in _URL_ATTRS and not _is_safe_url_value(lower_attr, val_str):
                attrs_to_remove.append(attr_name)
                continue

            if lower_attr == "style" and _DANGEROUS_STYLE_RE.search(re.sub(r"[\x00-\x20]+", "", val_str)):
                attrs_to_remove.append(attr_name)
                continue

        for attr_name in attrs_to_remove:
            del tag.attrs[attr_name]

        if tag.name and tag.name.lower() == "a" and tag.has_attr("href"):
            tag.attrs["target"] = "_blank"
            tag.attrs["rel"] = "noopener noreferrer"
        elif tag.name and tag.name.lower() == "img":
            tag.attrs["referrerpolicy"] = "no-referrer"

    return str(soup)
