from __future__ import annotations

import base64
from pathlib import Path
from typing import Any
from urllib.parse import quote

import httpx

from outlook_assistant.attachment_reader import is_inline_signature_noise
from outlook_assistant.connectors.base import MailConnector, open_file_or_url_on_windows
from outlook_assistant.customer_resolver import PUBLIC_FREEMAIL_DOMAINS, extract_domain, normalize_email
from outlook_assistant.exporters import build_html_export_from_record, build_ics_calendar_file
from outlook_assistant.models import (
    ConnectionStatus,
    MailFolderInfo,
    RawAttachmentMeta,
    RawMailDetail,
    RawMailHeader,
)

GRAPH_SCOPES = "offline_access User.Read Mail.Read"


def start_microsoft_device_code_flow(client_id: str, tenant: str = "common") -> dict[str, Any]:
    with httpx.Client(timeout=15.0) as http:
        resp = http.post(
            f"https://login.microsoftonline.com/{tenant}/oauth2/v2.0/devicecode",
            data={"client_id": client_id.strip(), "scope": GRAPH_SCOPES},
        )
        resp.raise_for_status()
        return resp.json()


def exchange_microsoft_device_code(client_id: str, device_code: str, tenant: str = "common") -> dict[str, Any]:
    with httpx.Client(timeout=15.0) as http:
        resp = http.post(
            f"https://login.microsoftonline.com/{tenant}/oauth2/v2.0/token",
            data={
                "grant_type": "urn:ietf:params:oauth:grant-type:device_code",
                "client_id": client_id.strip(),
                "device_code": device_code.strip(),
            },
        )
        return {"status_code": resp.status_code, **resp.json()}


class GraphOAuthConnector(MailConnector):
    connector_type = "graph_oauth"

    def __init__(
        self,
        client_id: str,
        token_bundle_json: str,
        tenant: str = "common",
        on_token_refreshed: Any = None,
    ) -> None:
        import json
        import time

        self.client_id = client_id.strip()
        self.tenant = (tenant or "common").strip()
        self._on_token_refreshed = on_token_refreshed
        self._verified_until: float = 0.0
        try:
            self._tokens = json.loads(token_bundle_json) if token_bundle_json else {}
        except Exception:
            self._tokens = {"access_token": token_bundle_json}
        if self._tokens.get("expires_at"):
            try:
                self._verified_until = float(self._tokens["expires_at"]) - 60.0
            except Exception:
                self._verified_until = 0.0

    def _access_token(self, http: httpx.Client) -> str:
        import json
        import time

        acc = str(self._tokens.get("access_token") or "")
        ref = str(self._tokens.get("refresh_token") or "")
        now_m = time.time()
        if acc and now_m < self._verified_until:
            return acc
        if acc:
            probe = http.get(
                "https://graph.microsoft.com/v1.0/me?$select=mail,userPrincipalName",
                headers={"Authorization": f"Bearer {acc}"},
            )
            if probe.status_code == 200:
                self._verified_until = now_m + 300.0
                return acc
        if ref and self.client_id:
            t_resp = http.post(
                f"https://login.microsoftonline.com/{self.tenant}/oauth2/v2.0/token",
                data={
                    "client_id": self.client_id,
                    "grant_type": "refresh_token",
                    "refresh_token": ref,
                    "scope": GRAPH_SCOPES,
                },
            )
            if t_resp.status_code == 200:
                new_t = t_resp.json()
                new_t["expires_at"] = now_m + float(new_t.get("expires_in") or 3600)
                self._tokens.update(new_t)
                self._verified_until = float(new_t["expires_at"]) - 60.0
                if callable(self._on_token_refreshed):
                    try:
                        self._on_token_refreshed(json.dumps(self._tokens, ensure_ascii=False))
                    except Exception:
                        pass
                return str(new_t.get("access_token") or "")
        return acc

    def test_connection(self) -> ConnectionStatus:
        try:
            with httpx.Client(timeout=15.0) as http:
                tok = self._access_token(http)
                if not tok:
                    return ConnectionStatus(
                        ok=False,
                        connector_type=self.connector_type,
                        message="Chưa có phiên đăng nhập Microsoft 365 OAuth hợp lệ.",
                    )
                me = http.get(
                    "https://graph.microsoft.com/v1.0/me?$select=displayName,mail,userPrincipalName",
                    headers={"Authorization": f"Bearer {tok}"},
                )
                me.raise_for_status()
                info = me.json()
                addr = normalize_email(str(info.get("mail") or info.get("userPrincipalName") or ""))
                dom = extract_domain(addr)
                doms = [dom] if dom and dom not in PUBLIC_FREEMAIL_DOMAINS else []
                return ConnectionStatus(
                    ok=True,
                    connector_type=self.connector_type,
                    message=f"Đã kết nối Microsoft 365 Graph ({addr})",
                    detected_emails=[addr] if addr else [],
                    detected_domains=doms,
                )
        except Exception as exc:
            return ConnectionStatus(
                ok=False,
                connector_type=self.connector_type,
                message=f"Lỗi kết nối Microsoft Graph: {exc}",
            )

    def list_mail_folders(self) -> list[MailFolderInfo]:
        with httpx.Client(timeout=15.0) as http:
            tok = self._access_token(http)
            resp = http.get(
                "https://graph.microsoft.com/v1.0/me/mailFolders?$top=50",
                headers={"Authorization": f"Bearer {tok}"},
            )
            resp.raise_for_status()
            out: list[MailFolderInfo] = []
            for f in resp.json().get("value") or []:
                dname = str(f.get("displayName") or "")
                low = dname.lower()
                if low in {"deleted items", "junk email", "drafts", "outbox"}:
                    continue
                role = "sent" if "sent" in low else ("archive" if "archive" in low else ("inbox" if low == "inbox" else "other"))
                out.append(
                    MailFolderInfo(
                        store_id="m365",
                        store_name="Microsoft 365",
                        folder_id=str(f["id"]),
                        folder_path=f"Microsoft 365 / {dname}",
                        folder_role=role,
                        item_count=int(f.get("totalItemCount") or 0),
                    )
                )
            return out

    def fetch_headers(
        self,
        store_id: str,
        folder_id: str,
        since_iso: str = "",
        limit: int = 200,
    ) -> list[RawMailHeader]:
        with httpx.Client(timeout=20.0) as http:
            tok = self._access_token(http)
            url = (
                f"https://graph.microsoft.com/v1.0/me/mailFolders/{folder_id}/messages"
                f"?$top={min(limit, 200)}&$orderby=receivedDateTime desc"
                "&$select=id,internetMessageId,subject,from,toRecipients,ccRecipients,receivedDateTime,isRead,importance,hasAttachments,bodyPreview"
            )
            resp = http.get(url, headers={"Authorization": f"Bearer {tok}"})
            resp.raise_for_status()
            headers: list[RawMailHeader] = []
            for m in resp.json().get("value") or []:
                fr = (m.get("from") or {}).get("emailAddress") or {}
                to_l = [
                    {
                        "name": str((r.get("emailAddress") or {}).get("name") or ""),
                        "email": normalize_email(str((r.get("emailAddress") or {}).get("address") or "")),
                    }
                    for r in (m.get("toRecipients") or [])
                ]
                cc_l = [
                    {
                        "name": str((r.get("emailAddress") or {}).get("name") or ""),
                        "email": normalize_email(str((r.get("emailAddress") or {}).get("address") or "")),
                    }
                    for r in (m.get("ccRecipients") or [])
                ]
                mid = str(m["id"])
                headers.append(
                    RawMailHeader(
                        message_uid=f"graph:{mid}",
                        connector_type=self.connector_type,
                        store_id="m365",
                        folder_id=folder_id,
                        entry_id=mid,
                        internet_msg_id=str(m.get("internetMessageId") or ""),
                        in_reply_to="",
                        conversation_topic=str(m.get("subject") or ""),
                        subject=str(m.get("subject") or ""),
                        sender_name=str(fr.get("name") or ""),
                        sender_email=normalize_email(str(fr.get("address") or "")),
                        to_recipients=to_l,
                        cc_recipients=cc_l,
                        received_at_iso=str(m.get("receivedDateTime") or ""),
                        is_unread=not bool(m.get("isRead", True)),
                        importance=2 if str(m.get("importance", "")).lower() == "high" else 1,
                        has_attachments=bool(m.get("hasAttachments")),
                        preview_text=str(m.get("bodyPreview") or ""),
                    )
                )
            return headers

    def fetch_full_detail(
        self,
        message_ref: dict[str, Any],
        is_background: bool = False,
    ) -> RawMailDetail:
        from bs4 import BeautifulSoup

        mid = str(message_ref.get("entry_id") or "")
        with httpx.Client(timeout=20.0) as http:
            tok = self._access_token(http)
            m_resp = http.get(
                f"https://graph.microsoft.com/v1.0/me/messages/{mid}",
                headers={"Authorization": f"Bearer {tok}"},
            )
            m_resp.raise_for_status()
            m = m_resp.json()
            body_obj = m.get("body") or {}
            ctype = str(body_obj.get("contentType") or "text").lower()
            content = str(body_obj.get("content") or "")
            if ctype == "html":
                body_html = content
                soup = BeautifulSoup(content, "html.parser")
                for b in soup(["script", "style"]):
                    b.decompose()
                body_text = soup.get_text("\n").strip()
            else:
                body_text = content
                body_html = ""

            atts: list[RawAttachmentMeta] = []
            if m.get("hasAttachments"):
                a_resp = http.get(
                    f"https://graph.microsoft.com/v1.0/me/messages/{mid}/attachments?$select=id,name,size,isInline,contentId",
                    headers={"Authorization": f"Bearer {tok}"},
                )
                if a_resp.status_code == 200:
                    for idx, a in enumerate(a_resp.json().get("value") or []):
                        fname = str(a.get("name") or f"attachment_{idx + 1}.bin")
                        sz = int(a.get("size") or 0)
                        cid = str(a.get("contentId") or "")
                        atts.append(
                            RawAttachmentMeta(
                                att_index=idx,
                                filename=fname,
                                ext=Path(fname).suffix.lower(),
                                size_bytes=sz,
                                content_id=cid,
                                is_inline_noise=is_inline_signature_noise(fname, sz, cid),
                            )
                        )

            fr = (m.get("from") or {}).get("emailAddress") or {}
            hdr = RawMailHeader(
                message_uid=str(message_ref.get("message_uid") or f"graph:{mid}"),
                connector_type=self.connector_type,
                store_id="m365",
                folder_id=str(message_ref.get("folder_id") or ""),
                entry_id=mid,
                internet_msg_id=str(m.get("internetMessageId") or ""),
                in_reply_to="",
                conversation_topic=str(m.get("subject") or ""),
                subject=str(m.get("subject") or ""),
                sender_name=str(fr.get("name") or ""),
                sender_email=normalize_email(str(fr.get("address") or "")),
                to_recipients=[
                    {
                        "name": str((r.get("emailAddress") or {}).get("name") or ""),
                        "email": normalize_email(str((r.get("emailAddress") or {}).get("address") or "")),
                    }
                    for r in (m.get("toRecipients") or [])
                ],
                cc_recipients=[
                    {
                        "name": str((r.get("emailAddress") or {}).get("name") or ""),
                        "email": normalize_email(str((r.get("emailAddress") or {}).get("address") or "")),
                    }
                    for r in (m.get("ccRecipients") or [])
                ],
                received_at_iso=str(m.get("receivedDateTime") or ""),
                preview_text=str(m.get("bodyPreview") or ""),
            )
            return RawMailDetail(
                header=hdr,
                body_text=body_text,
                body_html=body_html,
                body_status="hydrated",
                attachments=atts,
            )

    def save_attachment_to(
        self,
        message_ref: dict[str, Any],
        att_index: int,
        dest_path: Path,
    ) -> Path:
        mid = str(message_ref.get("entry_id") or "")
        with httpx.Client(timeout=25.0) as http:
            tok = self._access_token(http)
            a_resp = http.get(
                f"https://graph.microsoft.com/v1.0/me/messages/{mid}/attachments",
                headers={"Authorization": f"Bearer {tok}"},
            )
            a_resp.raise_for_status()
            items = a_resp.json().get("value") or []
            if att_index < 0 or att_index >= len(items):
                raise FileNotFoundError("Attachment index out of range")
            b64 = str(items[att_index].get("contentBytes") or "")
            dest_path.parent.mkdir(parents=True, exist_ok=True)
            dest_path.write_bytes(base64.b64decode(b64))
            return dest_path

    def export_message_to(
        self,
        message_ref: dict[str, Any],
        fmt: str,
        dest_path: Path,
    ) -> Path:
        fmt_low = fmt.lower().lstrip(".")
        dest_path.parent.mkdir(parents=True, exist_ok=True)
        if fmt_low == "msg":
            raise ValueError("Định dạng .msg chỉ hỗ trợ khi máy có Outlook Classic. Vui lòng chọn .eml.")
        if fmt_low == "html":
            dest_path.write_text(build_html_export_from_record(message_ref), encoding="utf-8")
            return dest_path

        mid = str(message_ref.get("entry_id") or "")
        with httpx.Client(timeout=25.0) as http:
            tok = self._access_token(http)
            resp = http.get(
                f"https://graph.microsoft.com/v1.0/me/messages/{mid}/$value",
                headers={"Authorization": f"Bearer {tok}"},
            )
            resp.raise_for_status()
            dest_path.write_bytes(resp.content)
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
        mailto_url = f"mailto:{quote(sender)}?subject={quote(subj)}&body={quote(draft_body[:1500])}"
        open_file_or_url_on_windows(mailto_url)
        return {"ok": True, "mode": "mailto"}

    def push_reminder_to_client(self, task_row: dict[str, Any], temp_dir: Path) -> dict[str, Any]:
        ics_file = build_ics_calendar_file(task_row, temp_dir / f"reminder_{task_row.get('id', 0)}.ics")
        open_file_or_url_on_windows(str(ics_file))
        return {"ok": True, "mode": "ics", "path": str(ics_file)}
