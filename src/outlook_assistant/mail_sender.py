from __future__ import annotations

import base64
from datetime import datetime, timezone
from email.message import EmailMessage
from email.utils import formatdate, getaddresses, make_msgid
import html
import imaplib
import json
import mimetypes
from pathlib import Path
import re
import smtplib
import socket
import sys
import time
from typing import Any

import httpx

from outlook_assistant.config import AppSettings
from outlook_assistant.customer_resolver import (
    classify_participants_and_resolve_customer,
    extract_domain,
    normalize_email,
)
from outlook_assistant.db import Database
from outlook_assistant.followup_tracker import normalize_thread_key
from outlook_assistant.models import RawAttachmentMeta, RawMailDetail, RawMailHeader

_KNOWN_SMTP_PROVIDERS: dict[str, tuple[str, int, bool]] = {
    "gmail.com": ("smtp.gmail.com", 587, False),
    "googlemail.com": ("smtp.gmail.com", 587, False),
    "outlook.com": ("smtp.office365.com", 587, False),
    "hotmail.com": ("smtp.office365.com", 587, False),
    "live.com": ("smtp.office365.com", 587, False),
    "office365.com": ("smtp.office365.com", 587, False),
    "yahoo.com": ("smtp.mail.yahoo.com", 465, True),
    "yahoo.com.vn": ("smtp.mail.yahoo.com", 465, True),
    "zoho.com": ("smtp.zoho.com", 465, True),
    "yandex.com": ("smtp.yandex.com", 465, True),
    "icloud.com": ("smtp.mail.me.com", 587, False),
}


def _read_hkcu_outlook_smtp_profiles() -> list[dict[str, Any]]:
    """Read non-secret SMTP Server & Port from the current user's HKCU Outlook profile."""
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
                                            vn, vv, _ = winreg.EnumValue(k_sub, m)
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
                                    smtp_host = str(vals.get("SMTP Server") or "").strip()
                                    em = normalize_email(str(vals.get("Email") or ""))
                                    if smtp_host:
                                        port = int(vals.get("SMTP Port") or 587)
                                        found.append(
                                            {
                                                "email_address": em,
                                                "smtp_host": smtp_host,
                                                "smtp_port": port,
                                                "use_implicit_ssl": port == 465,
                                            }
                                        )
                            except OSError:
                                continue
    except Exception:
        pass
    return found


def _probe_tcp(host: str, port: int, timeout: float = 1.6) -> bool:
    try:
        with socket.create_connection((host, port), timeout=timeout):
            return True
    except OSError:
        return False


def discover_smtp_settings(email_hint: str = "", imap_host_hint: str = "") -> dict[str, Any]:
    clean_em = normalize_email(email_hint)
    profiles = _read_hkcu_outlook_smtp_profiles()
    if clean_em:
        for p in profiles:
            if p["email_address"] == clean_em:
                return {"ok": True, **p, "source": "outlook_profile"}
    elif profiles:
        return {"ok": True, **profiles[0], "source": "outlook_profile"}

    dom = extract_domain(clean_em)
    if dom in _KNOWN_SMTP_PROVIDERS:
        h, pt, ssl_imp = _KNOWN_SMTP_PROVIDERS[dom]
        return {"ok": True, "email_address": clean_em, "smtp_host": h, "smtp_port": pt, "use_implicit_ssl": ssl_imp, "source": "preset"}

    candidates: list[str] = []
    if imap_host_hint.strip():
        ih = imap_host_hint.strip()
        if ih.lower().startswith("imap."):
            candidates.append("smtp." + ih[5:])
        candidates.append(ih)
    if dom:
        for ch in (f"smtp.{dom}", f"mail.{dom}", dom):
            if ch not in candidates:
                candidates.append(ch)

    for ch in candidates:
        for pt in (587, 465):
            if _probe_tcp(ch, pt):
                return {
                    "ok": True,
                    "email_address": clean_em,
                    "smtp_host": ch,
                    "smtp_port": pt,
                    "use_implicit_ssl": pt == 465,
                    "source": "probe",
                }

    fallback_host = candidates[0] if candidates else ""
    return {
        "ok": bool(fallback_host),
        "email_address": clean_em,
        "smtp_host": fallback_host,
        "smtp_port": 587,
        "use_implicit_ssl": False,
        "source": "fallback",
    }


def parse_recipient_input(raw_str: str, db: Database | None = None) -> tuple[list[dict[str, str]], list[dict[str, str]]]:
    """Parse To/CC input supporting 'Name <a@b.com>; c@d.com' AND '[Nhóm: TÊN NHÓM]' / '@TÊN NHÓM' group expansion."""
    direct: list[dict[str, str]] = []
    extra_cc_from_groups: list[dict[str, str]] = []
    if not raw_str or not raw_str.strip():
        return direct, extra_cc_from_groups

    groups_by_name: dict[str, dict[str, Any]] = {}
    if db is not None:
        for g in db.list_contact_groups():
            groups_by_name[str(g["group_name"]).strip().lower()] = g

    cleaned_chunks: list[str] = []
    for token in re.split(r"[;\n]+", raw_str):
        t = token.strip()
        if not t:
            continue
        g_key = t.lstrip("@").strip("[] ").lower()
        if g_key.startswith("nhóm:"):
            g_key = g_key[5:].strip()
        if g_key in groups_by_name:
            for m in groups_by_name[g_key].get("members") or []:
                entry = {"name": str(m.get("name") or ""), "email": normalize_email(str(m.get("email") or ""))}
                if entry["email"]:
                    if m.get("role") == "cc":
                        extra_cc_from_groups.append(entry)
                    else:
                        direct.append(entry)
        else:
            cleaned_chunks.append(t)

    for name, addr in getaddresses(cleaned_chunks):
        em = normalize_email(addr)
        if em:
            direct.append({"name": (name or "").strip(), "email": em})
    return direct, extra_cc_from_groups


def _deliver_via_smtp(smtp_cfg: dict[str, Any], mime_bytes: bytes, from_addr: str, rcpt_addrs: list[str]) -> None:
    host = str(smtp_cfg["host"]).strip()
    port = int(smtp_cfg.get("port") or 587)
    user = str(smtp_cfg["username"]).strip()
    password = str(smtp_cfg["password"])

    attempts = [(port, port == 465)]
    alt_port = 465 if port != 465 else 587
    attempts.append((alt_port, alt_port == 465))

    last_err: Exception | None = None
    for try_port, implicit_ssl in attempts:
        try:
            if implicit_ssl:
                with smtplib.SMTP_SSL(host, try_port, timeout=25) as server:
                    server.ehlo()
                    server.login(user, password)
                    server.sendmail(from_addr, rcpt_addrs, mime_bytes)
                    return
            else:
                with smtplib.SMTP(host, try_port, timeout=25) as server:
                    server.ehlo()
                    try:
                        server.starttls()
                        server.ehlo()
                    except smtplib.SMTPNotSupportedError:
                        pass
                    server.login(user, password)
                    server.sendmail(from_addr, rcpt_addrs, mime_bytes)
                    return
        except smtplib.SMTPAuthenticationError:
            raise
        except Exception as exc:
            last_err = exc
            continue
    if last_err is not None:
        raise last_err


def _try_append_to_imap_sent(account_row: dict[str, Any], mime_bytes: bytes, msg_id: str) -> bool:
    """Append sent message to IMAP Sent folder if server didn't auto-save it (standard for cPanel/Dovecot/Postfix)."""
    cfg = account_row.get("config") or {}
    host = str(cfg.get("host") or "").strip()
    user = str(account_row.get("email_address") or "").strip()
    pw = str(account_row.get("secret") or "")
    port = int(cfg.get("port") or 993)
    if not host or not user or not pw or any(p in host.lower() for p in ("gmail.com", "office365.com")):
        return False
    try:
        conn = imaplib.IMAP4_SSL(host, port, timeout=12) if port == 993 else imaplib.IMAP4(host, port, timeout=12)
        if port != 993:
            conn.starttls()
        conn.login(user, pw)
        try:
            sent_candidates = ["Sent", "INBOX.Sent", "Sent Items", "Sent Messages"]
            target_sent = ""
            typ, lines = conn.list()
            if typ == "OK" and lines:
                for raw in lines:
                    if not isinstance(raw, bytes):
                        continue
                    s = raw.decode("utf-8", errors="replace")
                    if "\\Sent" in s or '"Sent"' in s or "INBOX.Sent" in s or "Sent Items" in s:
                        parts = s.rsplit('"', 2)
                        if len(parts) >= 2 and parts[-2].strip():
                            target_sent = parts[-2].strip()
                            break
            for cand in ([target_sent] if target_sent else []) + sent_candidates:
                if not cand:
                    continue
                st, _ = conn.select(f'"{cand}"', readonly=True)
                if st == "OK":
                    if msg_id:
                        _, existing = conn.uid("SEARCH", None, f'(HEADER Message-ID "{msg_id}")')
                        if existing and existing[0]:
                            return True
                    conn.append(f'"{cand}"', "\\Seen", imaplib.Time2Internaldate(time.time()), mime_bytes)
                    return True
        finally:
            try:
                conn.logout()
            except Exception:
                pass
    except Exception:
        pass
    return False


def send_email_from_app(
    db: Database,
    settings: AppSettings,
    to_raw: str,
    cc_raw: str = "",
    bcc_raw: str = "",
    subject: str = "",
    body_text: str = "",
    attachments: list[tuple[str, bytes, str]] | None = None,
    reply_to_email_id: int | None = None,
    contact_group_id: int | None = None,
) -> dict[str, Any]:
    to_list, grp_cc1 = parse_recipient_input(to_raw, db=db)
    cc_list, grp_cc2 = parse_recipient_input(cc_raw, db=db)
    bcc_list, _ = parse_recipient_input(bcc_raw, db=db)
    cc_list.extend(grp_cc1 + grp_cc2)

    if contact_group_id:
        grp = db.get_contact_group(int(contact_group_id))
        if grp:
            for m in grp.get("members") or []:
                entry = {"name": str(m.get("name") or ""), "email": normalize_email(str(m.get("email") or ""))}
                if entry["email"]:
                    if m.get("role") == "cc":
                        cc_list.append(entry)
                    else:
                        to_list.append(entry)

    # Deduplicate recipients while preserving order
    def _dedup(items: list[dict[str, str]]) -> list[dict[str, str]]:
        seen: set[str] = set()
        out: list[dict[str, str]] = []
        for it in items:
            em = it["email"]
            if em and em not in seen:
                seen.add(em)
                out.append(it)
        return out

    to_list = _dedup(to_list)
    to_set = {x["email"] for x in to_list}
    cc_list = [x for x in _dedup(cc_list) if x["email"] not in to_set]
    bcc_list = [x for x in _dedup(bcc_list) if x["email"] not in to_set and x["email"] not in {c["email"] for c in cc_list}]

    all_rcpts = [x["email"] for x in (to_list + cc_list + bcc_list)]
    if not all_rcpts:
        raise ValueError("Vui lòng nhập ít nhất 1 người nhận (Đến / To) hoặc chọn Nhóm liên hệ.")

    accounts = db.list_accounts(only_enabled=True) or db.list_accounts(only_enabled=False)
    imap_acc = next((a for a in accounts if a["connector_type"] == "imap_direct" and a.get("secret")), None)
    graph_acc = next((a for a in accounts if a["connector_type"] == "graph_oauth" and a.get("secret")), None)
    classic_acc = next((a for a in accounts if a["connector_type"] == "classic_com"), None)

    active_acc = imap_acc or graph_acc or classic_acc
    if not active_acc:
        raise ValueError("Chưa thiết lập tài khoản gửi mail. Vui lòng kết nối Hộp thư trước.")

    from_addr = normalize_email(str(active_acc.get("email_address") or "")) or (
        settings.my_emails[0] if settings.my_emails else ""
    )
    if not from_addr and imap_acc:
        from_addr = normalize_email(str(imap_acc.get("email_address") or ""))

    orig_email = db.get_email(int(reply_to_email_id)) if reply_to_email_id else None
    in_reply_to_id = str((orig_email or {}).get("internet_msg_id") or "").strip()

    clean_body = (body_text or "").strip()
    html_lines = "<br>".join(html.escape(line) for line in clean_body.splitlines())
    quoted_html = ""
    quoted_plain = ""
    if orig_email:
        orig_sender = f"{orig_email.get('sender_name') or ''} <{orig_email.get('sender_email') or ''}>".strip()
        orig_date = str(orig_email.get("received_at") or "")
        orig_subj = str(orig_email.get("subject") or "")
        orig_body_txt = str(orig_email.get("body_text") or orig_email.get("preview_text") or "")
        quoted_plain = (
            f"\n\n-----Original Message-----\n"
            f"From: {orig_sender}\nSent: {orig_date}\nSubject: {orig_subj}\n\n{orig_body_txt}"
        )
        orig_inner_html = orig_email.get("body_html") or (
            "<pre style='font-family:inherit;white-space:pre-wrap;'>" + html.escape(orig_body_txt) + "</pre>"
        )
        quoted_html = (
            f"<hr style='border:none;border-top:1px solid #cbd5e1;margin:16px 0 10px;'>"
            f"<div style='font-size:12px;color:#475569;margin-bottom:8px;'>"
            f"<b>From:</b> {html.escape(orig_sender)}<br>"
            f"<b>Sent:</b> {html.escape(orig_date)}<br>"
            f"<b>Subject:</b> {html.escape(orig_subj)}</div>"
            f"<blockquote style='margin:0;padding-left:12px;border-left:3px solid #cbd5e1;'>{orig_inner_html}</blockquote>"
        )

    final_html = (
        "<!doctype html><html><body style='font-family:Segoe UI,Arial,sans-serif;font-size:14px;color:#0f172a;line-height:1.55;'>"
        f"<div>{html_lines}</div>{quoted_html}</body></html>"
    )
    final_plain = clean_body + quoted_plain

    dom_for_msgid = extract_domain(from_addr) or "outlook-assistant.local"
    generated_msg_id = make_msgid(domain=dom_for_msgid)

    msg = EmailMessage()
    msg["Subject"] = subject.strip() or "(Không tiêu đề)"
    if from_addr:
        msg["From"] = from_addr
    if to_list:
        msg["To"] = ", ".join(f"{r['name']} <{r['email']}>" if r["name"] else r["email"] for r in to_list)
    if cc_list:
        msg["Cc"] = ", ".join(f"{r['name']} <{r['email']}>" if r["name"] else r["email"] for r in cc_list)
    msg["Date"] = formatdate(localtime=True)
    msg["Message-ID"] = generated_msg_id
    if in_reply_to_id:
        msg["In-Reply-To"] = in_reply_to_id
        msg["References"] = in_reply_to_id

    msg.set_content(final_plain)
    msg.add_alternative(final_html, subtype="html")

    att_metas: list[RawAttachmentMeta] = []
    for idx, (fname, fbytes, fmime) in enumerate(attachments or []):
        if not fbytes and not fname:
            continue
        guessed = fmime or mimetypes.guess_type(fname)[0] or "application/octet-stream"
        maintype, _, subtype = guessed.partition("/")
        msg.add_attachment(fbytes, maintype=maintype or "application", subtype=subtype or "octet-stream", filename=fname)
        att_metas.append(
            RawAttachmentMeta(
                att_index=idx,
                filename=fname,
                ext=Path(fname).suffix.lower(),
                size_bytes=len(fbytes),
            )
        )

    mime_bytes = msg.as_bytes()
    delivery_mode = ""

    if imap_acc is not None:
        cfg = imap_acc.get("config") or {}
        smtp_host = str(cfg.get("smtp_host") or "").strip()
        smtp_port = int(cfg.get("smtp_port") or 0)
        if not smtp_host:
            disc = discover_smtp_settings(from_addr, imap_host_hint=str(cfg.get("host") or ""))
            smtp_host = str(disc.get("smtp_host") or cfg.get("host") or "")
            smtp_port = int(disc.get("smtp_port") or 587)
        _deliver_via_smtp(
            {
                "host": smtp_host,
                "port": smtp_port or 587,
                "username": str(imap_acc.get("email_address") or from_addr),
                "password": str(imap_acc.get("secret") or ""),
            },
            mime_bytes=mime_bytes,
            from_addr=from_addr,
            rcpt_addrs=all_rcpts,
        )
        _try_append_to_imap_sent(imap_acc, mime_bytes, generated_msg_id)
        delivery_mode = "smtp_direct"

    elif graph_acc is not None:
        bundle = json.loads(str(graph_acc.get("secret") or "{}"))
        token = str(bundle.get("access_token") or "")
        g_msg: dict[str, Any] = {
            "subject": subject.strip() or "(Không tiêu đề)",
            "body": {"contentType": "HTML", "content": final_html},
            "toRecipients": [{"emailAddress": {"name": r["name"], "address": r["email"]}} for r in to_list],
            "ccRecipients": [{"emailAddress": {"name": r["name"], "address": r["email"]}} for r in cc_list],
            "bccRecipients": [{"emailAddress": {"name": r["name"], "address": r["email"]}} for r in bcc_list],
            "attachments": [
                {
                    "@odata.type": "#microsoft.graph.fileAttachment",
                    "name": fn,
                    "contentBytes": base64.b64encode(fb).decode("ascii"),
                }
                for fn, fb, _ in (attachments or [])
            ],
        }
        resp = httpx.post(
            "https://graph.microsoft.com/v1.0/me/sendMail",
            headers={"Authorization": f"Bearer {token}", "Content-Type": "application/json"},
            json={"message": g_msg, "saveToSentItems": True},
            timeout=25.0,
        )
        resp.raise_for_status()
        delivery_mode = "graph_api"

    else:
        # Classic Outlook COM fallback when user hasn't connected Direct IMAP/SMTP yet
        import pythoncom
        import win32com.client

        pythoncom.CoInitialize()
        try:
            ol = win32com.client.Dispatch("Outlook.Application")
            mail_item = ol.CreateItem(0)
            mail_item.To = "; ".join(r["email"] for r in to_list)
            if cc_list:
                mail_item.CC = "; ".join(r["email"] for r in cc_list)
            if bcc_list:
                mail_item.BCC = "; ".join(r["email"] for r in bcc_list)
            mail_item.Subject = subject.strip() or "(Không tiêu đề)"
            mail_item.HTMLBody = final_html
            tmp_files: list[Path] = []
            try:
                for fn, fb, _ in attachments or []:
                    tp = Path.home() / "AppData" / "Local" / "Temp" / f"owa_send_{int(time.time()*1000)}_{Path(fn).name}"
                    tp.write_bytes(fb)
                    tmp_files.append(tp)
                    mail_item.Attachments.Add(str(tp))
                mail_item.Send()
                delivery_mode = "classic_com"
            finally:
                for tp in tmp_files:
                    tp.unlink(missing_ok=True)
        finally:
            pythoncom.CoUninitialize()

    # Record outbound sent email immediately in local SQLite & resolve replied thread!
    now_iso = datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds")
    ident = classify_participants_and_resolve_customer(
        db=db,
        sender_email=from_addr,
        sender_name=from_addr,
        to_list=to_list,
        cc_list=cc_list,
        subject=subject,
        my_emails=settings.my_emails or ([from_addr] if from_addr else []),
        internal_domains=settings.internal_domains,
        folder_role="sent",
    )
    tkey = normalize_thread_key(subject, ident.customer_id)
    hdr = RawMailHeader(
        message_uid=f"sent:{generated_msg_id}",
        connector_type=str(active_acc["connector_type"]),
        store_id=from_addr,
        folder_id="Sent",
        entry_id=generated_msg_id,
        internet_msg_id=generated_msg_id,
        in_reply_to=in_reply_to_id,
        conversation_topic=subject.strip(),
        subject=subject.strip() or "(Không tiêu đề)",
        sender_name=from_addr,
        sender_email=from_addr,
        to_recipients=to_list,
        cc_recipients=cc_list,
        received_at_iso=now_iso,
        is_unread=False,
        has_attachments=bool(att_metas),
        preview_text=clean_body[:250],
    )
    sent_eid = db.upsert_email_header(
        account_id=int(active_acc["id"]),
        header=hdr,
        customer_id=ident.customer_id,
        direction=ident.direction,
        is_direct_to_me=False,
        thread_key=tkey,
        department=ident.department,
    )
    db.save_email_detail(
        email_id=sent_eid,
        detail=RawMailDetail(header=hdr, body_text=clean_body, body_html=final_html, body_status="hydrated", attachments=att_metas),
        customer_id=ident.customer_id,
        direction=ident.direction,
        is_direct_to_me=False,
        thread_key=tkey,
        department=ident.department,
    )

    closed_task_ids: list[int] = []
    if reply_to_email_id:
        closed_task_ids = db.mark_email_work_handled(int(reply_to_email_id), include_manual=False)

    db.harvest_contacts_from_emails(settings.my_emails)
    return {
        "ok": True,
        "delivery_mode": delivery_mode,
        "sent_email_id": sent_eid,
        "message_id": generated_msg_id,
        "closed_task_ids": closed_task_ids,
    }


def _suggest_members_from_sent_history(db: Database, group_name: str) -> list[dict[str, str]]:
    """Infer historical To/CC members from synced Sent/Inbox emails matching a Contact Group's workflow name."""
    tokens = [tok.lower() for tok in re.split(r"[\s+/,\-_]+", group_name.strip()) if len(tok.strip()) >= 3]
    if not tokens:
        return []
    with db._lock:
        rows = db._conn.execute(
            """
            SELECT subject, recipients_json
            FROM emails
            WHERE direction IN ('outbound', 'outbound_teammate', 'inbound')
            ORDER BY received_at DESC LIMIT 400
            """
        ).fetchall()
    best_score = 0
    best_recips: dict[str, Any] = {}
    for r in rows:
        subj_low = str(r["subject"] or "").lower()
        score = sum(1 for t in tokens if t in subj_low)
        if score > best_score and score >= min(2, len(tokens)):
            try:
                parsed = json.loads(r["recipients_json"] or "{}")
            except Exception:
                continue
            if (parsed.get("to") or []) or (parsed.get("cc") or []):
                best_score = score
                best_recips = parsed
    members: list[dict[str, str]] = []
    for role in ("to", "cc"):
        for p in best_recips.get(role) or []:
            em = normalize_email(str(p.get("email") or ""))
            if em:
                members.append({"name": str(p.get("name") or em.split("@", 1)[0]), "email": em, "role": role})
    return members


def sync_outlook_contacts_and_quicksteps(
    db: Database,
    my_emails: list[str] | None = None,
    read_outlook_members_with_confirm: bool = False,
) -> dict[str, Any]:
    """Sync contacts from mail history + import Contact Groups (IPM.DistList) & Quick Steps from Classic Outlook."""
    harvested = db.harvest_contacts_from_emails(my_emails)
    groups_synced = 0
    qs_synced = 0
    contacts_com = 0

    if sys.platform == "win32":
        try:
            import pythoncom
            import win32com.client

            pythoncom.CoInitialize()
            try:
                try:
                    ol = win32com.client.GetActiveObject("Outlook.Application")
                except Exception:
                    ol = win32com.client.Dispatch("Outlook.Application")
                ns = ol.GetNamespace("MAPI")

                seen_group_entries: set[str] = set()
                stores = ns.Stores
                for s_idx in range(1, int(stores.Count) + 1):
                    st = stores.Item(s_idx)
                    sid = str(getattr(st, "StoreID", "") or "")
                    root = st.GetRootFolder()
                    for f_idx in range(1, int(root.Folders.Count) + 1):
                        sub = root.Folders.Item(f_idx)
                        fname = str(getattr(sub, "Name", "") or "")
                        low_fn = fname.lower()
                        try:
                            d_type = int(getattr(sub, "DefaultItemType", -1))
                        except Exception:
                            d_type = -1

                        # 1. Contacts & Distribution Lists (Contact Groups) via unguarded default GetTable()
                        if d_type == 2 or low_fn in ("contacts", "danh bạ"):
                            tbl = sub.GetTable()
                            while not tbl.EndOfTable:
                                row = tbl.GetNextRow()
                                if row is None:
                                    break
                                vals = row.GetValues()
                                if not vals or len(vals) < 5:
                                    continue
                                entry_id = str(vals[0] or "")
                                subj_name = str(vals[1] or "").strip()
                                msg_cls = str(vals[4] or "")
                                if not subj_name or entry_id in seen_group_entries:
                                    continue

                                if msg_cls.upper().startswith("IPM.DISTLIST"):
                                    seen_group_entries.add(entry_id)
                                    members: list[dict[str, str]] = []
                                    if read_outlook_members_with_confirm:
                                        try:
                                            dl = ns.GetItemFromID(entry_id, sid) if sid else ns.GetItemFromID(entry_id)
                                            mcnt = int(getattr(dl, "MemberCount", 0) or 0)
                                            for m_i in range(1, mcnt + 1):
                                                mem = dl.GetMember(m_i)
                                                m_name = str(getattr(mem, "Name", "") or "").strip()
                                                m_addr = normalize_email(str(getattr(mem, "Address", "") or ""))
                                                if not m_addr:
                                                    try:
                                                        ae = mem.AddressEntry
                                                        exu = ae.GetExchangeUser()
                                                        if exu:
                                                            m_addr = normalize_email(str(exu.PrimarySmtpAddress or ""))
                                                    except Exception:
                                                        pass
                                                if m_addr:
                                                    members.append({"name": m_name or m_addr, "email": m_addr, "role": "to"})
                                        except Exception:
                                            pass
                                    if not members:
                                        members = _suggest_members_from_sent_history(db, subj_name)

                                    gid = db.upsert_contact_group(
                                        group_name=subj_name,
                                        members=members,
                                        outlook_entry_id=entry_id,
                                    )
                                    groups_synced += 1
                                    db.upsert_quick_step(
                                        title=subj_name,
                                        action_type="compose",
                                        contact_group_id=gid,
                                        subject_template=subj_name,
                                        source="outlook_sync",
                                    )
                                    qs_synced += 1

                                elif read_outlook_members_with_confirm and msg_cls.upper().startswith("IPM.CONTACT"):
                                    try:
                                        ct = ns.GetItemFromID(entry_id, sid) if sid else ns.GetItemFromID(entry_id)
                                        c_em = normalize_email(str(getattr(ct, "Email1Address", "") or ""))
                                        if c_em:
                                            db.upsert_contact(
                                                email=c_em,
                                                name=str(getattr(ct, "FullName", "") or subj_name),
                                                company_name=str(getattr(ct, "CompanyName", "") or ""),
                                                department=str(getattr(ct, "Department", "") or ""),
                                                source="outlook_sync",
                                            )
                                            contacts_com += 1
                                    except Exception:
                                        pass

                        # 2. Outlook Quick Step Settings folder via unguarded default GetTable()
                        elif low_fn == "quick step settings":
                            tbl_qs = sub.GetTable()
                            while not tbl_qs.EndOfTable:
                                row = tbl_qs.GetNextRow()
                                if row is None:
                                    break
                                vals = row.GetValues()
                                if not vals or len(vals) < 2:
                                    continue
                                qs_name = str(vals[1] or "").strip()
                                if qs_name:
                                    db.upsert_quick_step(
                                        title=qs_name,
                                        action_type="compose",
                                        subject_template=qs_name,
                                        source="outlook_sync",
                                    )
                                    qs_synced += 1
            finally:
                pythoncom.CoUninitialize()
        except Exception:
            pass

    return {
        "ok": True,
        "harvested_contacts": harvested,
        "outlook_contacts_imported": contacts_com,
        "contact_groups_synced": groups_synced,
        "quick_steps_synced": qs_synced,
    }
