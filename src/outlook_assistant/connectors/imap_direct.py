from __future__ import annotations

import base64
from datetime import datetime, timedelta, timezone
import imaplib
from pathlib import Path
import re
import socket
import sys
from typing import Any
from urllib.parse import quote

from outlook_assistant.connectors.base import MailConnector, open_file_or_url_on_windows
from outlook_assistant.connectors.file_importer import parse_eml_bytes, save_attachment_from_eml
from outlook_assistant.customer_resolver import PUBLIC_FREEMAIL_DOMAINS, extract_domain, normalize_email
from outlook_assistant.exporters import (
    build_eml_bytes_from_record,
    build_html_export_from_record,
    build_ics_calendar_file,
)
from outlook_assistant.models import (
    ConnectionStatus,
    MailFolderInfo,
    RawMailDetail,
    RawMailHeader,
)

_LIST_LINE_RE = re.compile(r'\((?P<flags>[^)]*)\)\s+"?(?P<delim>[^"\s]+)"?\s+(?P<name>.+)$')


def decode_imap_utf7(s: str) -> str:
    """Decode IMAP Modified UTF-7 folder names (RFC 3501) into readable Unicode."""
    out: list[str] = []
    i = 0
    n = len(s)
    while i < n:
        if s[i] == "&":
            end = s.find("-", i + 1)
            if end == -1:
                out.append(s[i:])
                break
            if end == i + 1:
                out.append("&")
            else:
                b64 = s[i + 1 : end].replace(",", "/")
                pad = (-len(b64)) % 4
                try:
                    raw = base64.b64decode(b64 + ("=" * pad))
                    out.append(raw.decode("utf-16-be", errors="replace"))
                except Exception:
                    out.append(s[i : end + 1])
            i = end + 1
        else:
            out.append(s[i])
            i += 1
    return "".join(out)


_KNOWN_IMAP_PROVIDERS: dict[str, tuple[str, int, bool]] = {
    "gmail.com": ("imap.gmail.com", 993, True),
    "googlemail.com": ("imap.gmail.com", 993, True),
    "outlook.com": ("outlook.office365.com", 993, True),
    "hotmail.com": ("outlook.office365.com", 993, True),
    "live.com": ("outlook.office365.com", 993, True),
    "msn.com": ("outlook.office365.com", 993, True),
    "office365.com": ("outlook.office365.com", 993, True),
    "yahoo.com": ("imap.mail.yahoo.com", 993, True),
    "yahoo.com.vn": ("imap.mail.yahoo.com", 993, True),
    "zoho.com": ("imap.zoho.com", 993, True),
    "yandex.com": ("imap.yandex.com", 993, True),
    "icloud.com": ("imap.mail.me.com", 993, True),
}


def _read_hkcu_outlook_imap_profiles() -> list[dict[str, Any]]:
    """Read non-secret IMAP hostname/port/email configured in the current user's HKCU Outlook profile."""
    if sys.platform != "win32":
        return []
    found: list[dict[str, Any]] = []
    try:
        import winreg

        for ver in ("16.0", "15.0"):
            base = rf"Software\Microsoft\Office\{ver}\Outlook\Profiles"
            try:
                k_prof = winreg.OpenKey(winreg.HKEY_CURRENT_USER, base)
            except OSError:
                continue
            with k_prof:
                i = 0
                while True:
                    try:
                        prof_name = winreg.EnumKey(k_prof, i)
                        i += 1
                    except OSError:
                        break
                    acct_root = rf"{base}\{prof_name}\9375CFF0413111d3B88A00104B2A6676"
                    try:
                        k_accts = winreg.OpenKey(winreg.HKEY_CURRENT_USER, acct_root)
                    except OSError:
                        continue
                    with k_accts:
                        j = 0
                        while True:
                            try:
                                sub = winreg.EnumKey(k_accts, j)
                                j += 1
                            except OSError:
                                break
                            try:
                                with winreg.OpenKey(winreg.HKEY_CURRENT_USER, rf"{acct_root}\{sub}") as k_sub:
                                    vals: dict[str, Any] = {}
                                    m = 0
                                    while True:
                                        try:
                                            vn, vv, _vt = winreg.EnumValue(k_sub, m)
                                            m += 1
                                            if "pass" in vn.lower() or "pwd" in vn.lower():
                                                continue
                                            if isinstance(vv, bytes):
                                                try:
                                                    vv = vv.decode("utf-16-le").rstrip("\x00")
                                                except Exception:
                                                    vv = ""
                                            vals[vn] = vv
                                        except OSError:
                                            break
                                    host = str(vals.get("IMAP Server") or "").strip()
                                    em = normalize_email(str(vals.get("Email") or ""))
                                    if host:
                                        port = int(vals.get("IMAP Port") or 993)
                                        use_ssl = bool(vals.get("IMAP Use SSL", 1))
                                        found.append(
                                            {
                                                "email_address": em,
                                                "host": host,
                                                "port": port,
                                                "use_ssl": use_ssl,
                                            }
                                        )
                            except OSError:
                                continue
    except Exception:
        pass
    return found


def _probe_tcp_port(host: str, port: int, timeout: float = 1.8) -> bool:
    try:
        with socket.create_connection((host, port), timeout=timeout):
            return True
    except OSError:
        return False


def discover_imap_settings(email_hint: str = "") -> dict[str, Any]:
    """Auto-discover IMAP server host, port & SSL for any user email without requiring technical setup."""
    clean_email = normalize_email(email_hint)
    profiles = _read_hkcu_outlook_imap_profiles()

    if clean_email:
        for p in profiles:
            if p["email_address"] == clean_email:
                return {"ok": True, **p, "source": "outlook_profile"}
    elif profiles:
        return {"ok": True, **profiles[0], "source": "outlook_profile"}

    dom = extract_domain(clean_email)
    if dom in _KNOWN_IMAP_PROVIDERS:
        host, port, use_ssl = _KNOWN_IMAP_PROVIDERS[dom]
        return {
            "ok": True,
            "email_address": clean_email,
            "host": host,
            "port": port,
            "use_ssl": use_ssl,
            "source": "provider_preset",
        }

    if dom:
        for cand_host in (f"imap.{dom}", f"mail.{dom}", dom):
            if _probe_tcp_port(cand_host, 993, timeout=1.8):
                return {
                    "ok": True,
                    "email_address": clean_email,
                    "host": cand_host,
                    "port": 993,
                    "use_ssl": True,
                    "source": "dns_probe",
                }
        return {
            "ok": True,
            "email_address": clean_email,
            "host": f"mail.{dom}",
            "port": 993,
            "use_ssl": True,
            "source": "domain_guess",
        }

    if profiles:
        return {"ok": True, **profiles[0], "source": "outlook_profile"}

    return {"ok": False, "email_address": clean_email, "host": "", "port": 993, "use_ssl": True, "source": "none"}


class DirectImapConnector(MailConnector):
    connector_type = "imap_direct"

    def __init__(
        self,
        host: str,
        email_address: str,
        password: str,
        port: int = 993,
        use_ssl: bool = True,
    ) -> None:
        self.host = host.strip()
        self.email_address = normalize_email(email_address) or email_address.strip()
        self.password = password
        self.port = int(port or 993)
        self.use_ssl = bool(use_ssl)

    def _connect(self) -> imaplib.IMAP4:
        if self.use_ssl or self.port == 993:
            conn: imaplib.IMAP4 = imaplib.IMAP4_SSL(self.host, self.port, timeout=20)
        else:
            conn = imaplib.IMAP4(self.host, self.port, timeout=20)
            conn.starttls()
        conn.login(self.email_address, self.password)
        return conn

    def test_connection(self) -> ConnectionStatus:
        if not self.host or not self.email_address or not self.password:
            return ConnectionStatus(
                ok=False,
                connector_type=self.connector_type,
                message="Vui lòng nhập đầy đủ Máy chủ IMAP, Email và Mật khẩu / App Password.",
            )
        try:
            conn = self._connect()
            try:
                conn.noop()
            finally:
                try:
                    conn.logout()
                except Exception:
                    pass
            dom = extract_domain(self.email_address)
            doms = [dom] if dom and dom not in PUBLIC_FREEMAIL_DOMAINS else []
            return ConnectionStatus(
                ok=True,
                connector_type=self.connector_type,
                message=f"Kết nối IMAP thành công tới {self.host}:{self.port} ({self.email_address})",
                detected_emails=[self.email_address],
                detected_domains=doms,
            )
        except Exception as exc:
            return ConnectionStatus(
                ok=False,
                connector_type=self.connector_type,
                message=f"Đăng nhập IMAP thất bại: {exc}",
            )

    def list_mail_folders(self) -> list[MailFolderInfo]:
        conn = self._connect()
        try:
            typ, lines = conn.list()
            if typ != "OK" or not lines:
                return []
            folders: list[MailFolderInfo] = []
            for raw_line in lines:
                if not isinstance(raw_line, bytes):
                    continue
                line = raw_line.decode("utf-8", errors="replace").strip()
                m = _LIST_LINE_RE.match(line)
                if not m:
                    continue
                flags = m.group("flags").lower()
                if "\\noselect" in flags:
                    continue
                raw_name = m.group("name").strip().strip('"')
                readable = decode_imap_utf7(raw_name)
                low = readable.lower()
                if "\\trash" in flags or "\\junk" in flags or any(x in low for x in ("trash", "junk", "spam", "deleted")):
                    continue
                if "\\sent" in flags or low in {"sent", "sent items", "sent messages"} or low.endswith("/sent"):
                    role = "sent"
                elif "\\archive" in flags or "archive" in low:
                    role = "archive"
                elif low == "inbox":
                    role = "inbox"
                else:
                    role = "other"

                cnt = 0
                try:
                    st_typ, _ = conn.select(f'"{raw_name}"', readonly=True)
                    if st_typ == "OK":
                        _, uid_data = conn.uid("SEARCH", None, "ALL")
                        if uid_data and uid_data[0]:
                            cnt = len(uid_data[0].split())
                except Exception:
                    cnt = 0

                folders.append(
                    MailFolderInfo(
                        store_id=self.email_address,
                        store_name=self.email_address,
                        folder_id=raw_name,
                        folder_path=f"{self.email_address} / {readable}",
                        folder_role=role,
                        item_count=cnt,
                    )
                )
            return folders
        finally:
            try:
                conn.logout()
            except Exception:
                pass

    @staticmethod
    def _extract_uid_header_map(msg_data: list[Any], fallback_single_uid: str = "") -> dict[str, tuple[bytes, bool]]:
        extracted: dict[str, tuple[bytes, bool]] = {}
        for part in msg_data or []:
            if not (isinstance(part, tuple) and len(part) >= 2 and isinstance(part[1], (bytes, bytearray))):
                continue
            meta_bytes = bytes(part[0]) if isinstance(part[0], (bytes, bytearray)) else b""
            hdr_bytes = bytes(part[1])
            if not hdr_bytes:
                continue
            is_unread = b"\\Seen" not in meta_bytes
            m_uid = re.search(rb"\bUID\s+(\d+)\b", meta_bytes, flags=re.IGNORECASE)
            if m_uid:
                extracted[m_uid.group(1).decode("ascii")] = (hdr_bytes, is_unread)
            elif fallback_single_uid and fallback_single_uid not in extracted:
                extracted[fallback_single_uid] = (hdr_bytes, is_unread)
        return extracted

    def fetch_headers(
        self,
        store_id: str,
        folder_id: str,
        since_iso: str = "",
        limit: int = 200,
        known_entry_ids: list[str] | set[str] | None = None,
    ) -> list[RawMailHeader]:
        conn = self._connect()
        try:
            typ, _ = conn.select(f'"{folder_id}"', readonly=True)
            if typ != "OK":
                return []

            if since_iso:
                try:
                    dt = datetime.fromisoformat(since_iso.replace("Z", "+00:00"))
                except Exception:
                    dt = datetime.now(timezone.utc) - timedelta(days=90)
            else:
                dt = datetime.now(timezone.utc) - timedelta(days=90)

            imap_date = dt.strftime("%d-%b-%Y")
            s_typ, data = conn.uid("SEARCH", None, f"(SINCE {imap_date})")
            if s_typ != "OK" or not data or not data[0]:
                return []

            uids = [u.decode("ascii") for u in data[0].split()]
            recent_uids = list(reversed(uids[-limit:]))
            if known_entry_ids:
                known_set = {str(x) for x in known_entry_ids if x}
                target_uids = [u for u in recent_uids if u not in known_set]
            else:
                target_uids = recent_uids

            if not target_uids:
                return []

            fetched_map: dict[str, tuple[bytes, bool]] = {}
            chunk_size = 25
            for start in range(0, len(target_uids), chunk_size):
                chunk = target_uids[start : start + chunk_size]
                uid_spec = ",".join(chunk)
                f_typ, msg_data = conn.uid("FETCH", uid_spec, "(BODY.PEEK[HEADER] FLAGS)")
                if f_typ == "OK" and msg_data:
                    fetched_map.update(
                        self._extract_uid_header_map(msg_data, fallback_single_uid=chunk[0] if len(chunk) == 1 else "")
                    )
                missing = [u for u in chunk if u not in fetched_map]
                if missing and len(chunk) > 1:
                    for uid in missing:
                        s_ftyp, s_mdata = conn.uid("FETCH", uid, "(BODY.PEEK[HEADER] FLAGS)")
                        if s_ftyp == "OK" and s_mdata:
                            fetched_map.update(self._extract_uid_header_map(s_mdata, fallback_single_uid=uid))

            headers: list[RawMailHeader] = []
            for uid in target_uids:
                item = fetched_map.get(uid)
                if not item:
                    continue
                hdr_bytes, is_unread = item
                parsed = parse_eml_bytes(
                    hdr_bytes,
                    message_uid=f"imap:{self.email_address}:{folder_id}:{uid}",
                    connector_type=self.connector_type,
                    store_id=self.email_address,
                    folder_id=folder_id,
                )
                parsed.header.entry_id = uid
                parsed.header.is_unread = is_unread
                headers.append(parsed.header)
            return headers
        finally:
            try:
                conn.logout()
            except Exception:
                pass

    def fetch_full_details_batch(
        self,
        message_refs: list[dict[str, Any]],
    ) -> dict[int, RawMailDetail]:
        """Hydrate multiple IMAP messages over a single authenticated connection grouped by folder."""
        if not message_refs:
            return {}
        by_folder: dict[str, list[dict[str, Any]]] = {}
        for ref in message_refs:
            fid = str(ref.get("folder_id") or "INBOX")
            by_folder.setdefault(fid, []).append(ref)

        results: dict[int, RawMailDetail] = {}
        conn = self._connect()
        try:
            for folder_id, items in by_folder.items():
                typ, _ = conn.select(f'"{folder_id}"', readonly=True)
                if typ != "OK":
                    continue
                for ref in items:
                    eid = int(ref["id"])
                    uid = str(ref.get("entry_id") or "")
                    if not uid:
                        continue
                    f_typ, msg_data = conn.uid("FETCH", uid, "(BODY.PEEK[])")
                    if f_typ != "OK" or not msg_data:
                        continue
                    raw_bytes = b""
                    for part in msg_data:
                        if isinstance(part, tuple) and len(part) >= 2 and isinstance(part[1], (bytes, bytearray)):
                            raw_bytes = bytes(part[1])
                            break
                    if not raw_bytes:
                        continue
                    detail = parse_eml_bytes(
                        raw_bytes,
                        message_uid=str(ref.get("message_uid") or f"imap:{self.email_address}:{folder_id}:{uid}"),
                        connector_type=self.connector_type,
                        store_id=self.email_address,
                        folder_id=folder_id,
                    )
                    detail.header.entry_id = uid
                    results[eid] = detail
            return results
        finally:
            try:
                conn.logout()
            except Exception:
                pass

    def _fetch_raw_rfc822(self, folder_id: str, uid: str) -> bytes:
        conn = self._connect()
        try:
            typ, _ = conn.select(f'"{folder_id}"', readonly=True)
            if typ != "OK":
                raise RuntimeError(f"Cannot select IMAP folder {folder_id}")
            f_typ, msg_data = conn.uid("FETCH", uid, "(BODY.PEEK[])")
            if f_typ != "OK" or not msg_data:
                raise RuntimeError(f"Cannot fetch IMAP UID {uid}")
            for part in msg_data:
                if isinstance(part, tuple) and len(part) >= 2 and isinstance(part[1], bytes):
                    return part[1]
            raise RuntimeError(f"Empty RFC822 body for UID {uid}")
        finally:
            try:
                conn.logout()
            except Exception:
                pass

    def fetch_full_detail(
        self,
        message_ref: dict[str, Any],
        is_background: bool = False,
    ) -> RawMailDetail:
        folder_id = str(message_ref.get("folder_id") or "INBOX")
        uid = str(message_ref.get("entry_id") or "")
        raw_bytes = self._fetch_raw_rfc822(folder_id, uid)
        detail = parse_eml_bytes(
            raw_bytes,
            message_uid=str(message_ref.get("message_uid") or f"imap:{self.email_address}:{folder_id}:{uid}"),
            connector_type=self.connector_type,
            store_id=self.email_address,
            folder_id=folder_id,
        )
        detail.header.entry_id = uid
        return detail

    def save_attachment_to(
        self,
        message_ref: dict[str, Any],
        att_index: int,
        dest_path: Path,
    ) -> Path:
        folder_id = str(message_ref.get("folder_id") or "INBOX")
        uid = str(message_ref.get("entry_id") or "")
        raw_bytes = self._fetch_raw_rfc822(folder_id, uid)
        return save_attachment_from_eml(raw_bytes, att_index=att_index, dest_path=dest_path)

    def export_message_to(
        self,
        message_ref: dict[str, Any],
        fmt: str,
        dest_path: Path,
    ) -> Path:
        fmt_low = fmt.lower().lstrip(".")
        dest_path.parent.mkdir(parents=True, exist_ok=True)
        if fmt_low == "msg":
            raise ValueError("Định dạng .msg chỉ hỗ trợ khi máy có Outlook Classic. Vui lòng chọn .eml (mở được trên mọi bản Outlook).")
        if fmt_low == "html":
            dest_path.write_text(build_html_export_from_record(message_ref), encoding="utf-8")
            return dest_path

        folder_id = str(message_ref.get("folder_id") or "")
        uid = str(message_ref.get("entry_id") or "")
        if folder_id and uid:
            try:
                raw_bytes = self._fetch_raw_rfc822(folder_id, uid)
                dest_path.write_bytes(raw_bytes)
                return dest_path
            except Exception:
                pass
        dest_path.write_bytes(build_eml_bytes_from_record(message_ref))
        return dest_path

    def open_in_client(
        self,
        message_ref: dict[str, Any],
        action: str = "view",
        draft_body: str = "",
    ) -> dict[str, Any]:
        sender = str(message_ref.get("sender_email") or "")
        subj = str(message_ref.get("subject") or "")
        if not subj.lower().startswith("re:"):
            subj = f"RE: {subj}"
        body_q = quote(draft_body[:1500]) if draft_body else ""
        mailto_url = f"mailto:{quote(sender)}?subject={quote(subj)}&body={body_q}"
        open_file_or_url_on_windows(mailto_url)
        return {"ok": True, "mode": "mailto"}

    def push_reminder_to_client(self, task_row: dict[str, Any], temp_dir: Path) -> dict[str, Any]:
        ics_file = build_ics_calendar_file(task_row, temp_dir / f"reminder_{task_row.get('id', 0)}.ics")
        open_file_or_url_on_windows(str(ics_file))
        return {"ok": True, "mode": "ics", "path": str(ics_file)}
