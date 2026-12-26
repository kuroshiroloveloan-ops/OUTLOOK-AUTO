from __future__ import annotations

from concurrent.futures import Future, TimeoutError as FuturesTimeoutError
from datetime import datetime, timezone
import html
import json
from pathlib import Path
import queue
import subprocess
import sys
import threading
import time
from typing import Any, Callable

from outlook_assistant.attachment_reader import is_inline_signature_noise
from outlook_assistant.connectors.base import MailConnector, open_file_or_url_on_windows
from outlook_assistant.customer_resolver import PUBLIC_FREEMAIL_DOMAINS, extract_domain, normalize_email
from outlook_assistant.exporters import (
    build_eml_bytes_from_record,
    build_html_export_from_record,
    build_ics_calendar_file,
)
from outlook_assistant.models import (
    ConnectionStatus,
    MailFolderInfo,
    RawAttachmentMeta,
    RawMailDetail,
    RawMailHeader,
)

_SKIP_SYSTEM_FOLDERS = {
    "sync issues",
    "local failures",
    "conflicts",
    "server failures",
    "conversation action settings",
    "quick step settings",
    "rss feeds",
    "rss subscriptions",
    "journal",
    "notes",
    "outbox",
    "calendar",
    "contacts",
    "tasks",
    "suggested contacts",
    "externalcontacts",
    "files",
    "yammer root",
    "trash",
    "deleted items",
    "thùng rác",
    "spam",
    "junk",
    "junk email",
    "junk e-mail",
    "drafts",
    "nháp",
}

_PROP_HASATTACH = "http://schemas.microsoft.com/mapi/proptag/0x0E1B000B"
_PROP_SENDER_EMAIL = "http://schemas.microsoft.com/mapi/proptag/0x0C1F001F"
_PROP_SENDER_SMTP = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F"
_PROP_DISPLAY_TO = "http://schemas.microsoft.com/mapi/proptag/0x0E04001F"
_PROP_DISPLAY_CC = "http://schemas.microsoft.com/mapi/proptag/0x0E03001F"
_PROP_INTERNET_MSG_ID = "http://schemas.microsoft.com/mapi/proptag/0x1035001F"
_PROP_IN_REPLY_TO = "http://schemas.microsoft.com/mapi/proptag/0x1042001F"
_PROP_TEXT_PREVIEW = "urn:schemas:httpmail:textdescription"
_PROP_RECIP_SMTP = "http://schemas.microsoft.com/mapi/proptag/0x39FE001F"
_PROP_ATTACH_CID = "http://schemas.microsoft.com/mapi/proptag/0x3712001F"

_CREATE_NO_WINDOW = 0x08000000 if sys.platform == "win32" else 0


def _com_dt_to_iso(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, datetime):
        # pywintypes.datetime often carries UTC tzinfo even when representing local MAPI table time or proper tz
        try:
            dt = datetime(
                val.year,
                val.month,
                val.day,
                val.hour,
                val.minute,
                val.second,
                tzinfo=datetime.now(timezone.utc).astimezone().tzinfo,
            )
            return dt.isoformat(timespec="seconds")
        except Exception:
            return str(val)
    return str(val)


def _classify_folder_role(folder_name: str, store_name: str) -> str:
    fn = folder_name.strip().lower()
    sn = store_name.strip().lower()
    if fn in {"sent", "sent items", "sent mail", "sent messages", "đã gửi", "thư đã gửi"}:
        return "sent"
    if fn in {"deleted items", "trash", "junk", "junk email", "junk e-mail", "spam", "drafts", "nháp", "thùng rác"}:
        return "other"
    if "archive" in fn or "lưu trữ" in fn or ("archive" in sn and fn not in {"inbox", "hộp thư đến"}):
        return "archive"
    if fn in {"inbox", "hộp thư đến"}:
        return "inbox"
    return "other"


def _should_skip_folder(folder_name: str) -> bool:
    fn = folder_name.strip().lower()
    for prefix in _SKIP_SYSTEM_FOLDERS:
        if fn == prefix or fn.startswith(f"{prefix} (") or fn.startswith(f"{prefix}1"):
            return True
    return False


def _iter_com_table_rows(tbl: Any, max_rows: int = 500):
    """Safely iterate Outlook MAPI Table rows using 1D GetNextRow().GetValues() across all dynamic IDispatch bindings."""
    yielded = 0
    while not tbl.EndOfTable and yielded < max_rows:
        row = tbl.GetNextRow()
        if row is None:
            break
        vals = row.GetValues()
        if vals is not None:
            yield tuple(vals)
            yielded += 1


def _get_outlook_app_and_ns():
    import win32com.client

    try:
        ol = win32com.client.GetActiveObject("Outlook.Application")
    except Exception:
        ol = win32com.client.Dispatch("Outlook.Application")
    ns = ol.GetNamespace("MAPI")
    return ol, ns


def execute_com_operation_in_process(cmd: str, payload: dict[str, Any]) -> dict[str, Any]:
    """Execute a single Outlook COM operation inside an STA-initialized context."""
    import pythoncom

    pythoncom.CoInitialize()
    try:
        ol, ns = _get_outlook_app_and_ns()

        if cmd == "test_connection":
            version = str(getattr(ol, "Version", "") or "")
            emails: list[str] = []
            domains: list[str] = []
            try:
                accounts = ns.Accounts
                for i in range(1, int(accounts.Count) + 1):
                    acc = accounts.Item(i)
                    # IMPORTANT: Never touch Account.SmtpAddress here because Outlook Object Model Guard
                    # prompts/blocks on SmtpAddress when Windows SecurityCenter2 marks AV out-of-date!
                    # Account.DisplayName is 100% unguarded.
                    smtp = normalize_email(str(getattr(acc, "DisplayName", "") or ""))
                    if smtp and smtp not in emails:
                        emails.append(smtp)
                        dom = extract_domain(smtp)
                        if dom and dom not in PUBLIC_FREEMAIL_DOMAINS and dom not in domains:
                            domains.append(dom)
            except Exception:
                pass

            stores_info = []
            stores = ns.Stores
            for i in range(1, int(stores.Count) + 1):
                st = stores.Item(i)
                dname = str(getattr(st, "DisplayName", "") or "")
                stores_info.append(dname)
                maybe_email = normalize_email(dname)
                if maybe_email and maybe_email not in emails:
                    emails.append(maybe_email)
                    dom = extract_domain(maybe_email)
                    if dom and dom not in PUBLIC_FREEMAIL_DOMAINS and dom not in domains:
                        domains.append(dom)

            # Unguarded fallback for Exchange accounts whose DisplayName is a person's name rather than email:
            if not emails:
                try:
                    sent_f = ns.GetDefaultFolder(5)  # olFolderSentMail = 5
                    stbl = sent_f.GetTable()
                    stbl.Columns.RemoveAll()
                    stbl.Columns.Add(_PROP_SENDER_SMTP)
                    stbl.Columns.Add(_PROP_SENDER_EMAIL)
                    if not stbl.EndOfTable:
                        srow = stbl.GetNextRow()
                        if srow is not None:
                            svals = srow.GetValues()
                            cand_addr = normalize_email(str(svals[0] or "")) or normalize_email(str(svals[1] or ""))
                            if cand_addr:
                                emails.append(cand_addr)
                                dom = extract_domain(cand_addr)
                                if dom and dom not in PUBLIC_FREEMAIL_DOMAINS:
                                    domains.append(dom)
                except Exception:
                    pass

            return {
                "ok": True,
                "version": version,
                "detected_emails": emails,
                "detected_domains": domains,
                "stores": stores_info,
            }

        if cmd == "list_folders":
            folders_out: list[dict[str, Any]] = []

            def walk(folder, store_id: str, store_name: str, path_parts: list[str], depth: int) -> None:
                if depth > 4:
                    return
                fname = str(getattr(folder, "Name", "") or "")
                if depth > 0 and _should_skip_folder(fname):
                    return
                try:
                    default_item_type = int(getattr(folder, "DefaultItemType", 0) or 0)
                except Exception:
                    default_item_type = 0
                try:
                    cnt = int(folder.Items.Count)
                except Exception:
                    cnt = 0

                cur_parts = path_parts + ([fname] if depth > 0 else [store_name])
                if default_item_type == 0 and (depth > 0 or cnt > 0):
                    role = _classify_folder_role(fname if depth > 0 else store_name, store_name)
                    folders_out.append(
                        {
                            "store_id": store_id,
                            "store_name": store_name,
                            "folder_id": str(folder.EntryID),
                            "folder_path": " / ".join(cur_parts),
                            "folder_role": role,
                            "item_count": cnt,
                        }
                    )

                try:
                    subs = folder.Folders
                    sub_cnt = int(subs.Count)
                except Exception:
                    sub_cnt = 0
                for idx in range(1, sub_cnt + 1):
                    try:
                        walk(subs.Item(idx), store_id, store_name, cur_parts if depth > 0 else [store_name], depth + 1)
                    except Exception:
                        continue

            stores = ns.Stores
            for i in range(1, int(stores.Count) + 1):
                try:
                    st = stores.Item(i)
                    sid = str(st.StoreID)
                    sname = str(st.DisplayName)
                    root = st.GetRootFolder()
                    walk(root, sid, sname, [], 0)
                except Exception:
                    continue
            return {"ok": True, "folders": folders_out}

        if cmd == "fetch_headers":
            store_id = str(payload.get("store_id") or "")
            folder_id = str(payload.get("folder_id") or "")
            since_iso = str(payload.get("since_iso") or "")
            limit = int(payload.get("limit") or 300)
            known_entry_ids = {str(x) for x in (payload.get("known_entry_ids") or []) if x}
            no_popup_mode = bool(payload.get("no_popup_mode", False))

            folder = ns.GetFolderFromID(folder_id, store_id) if store_id else ns.GetFolderFromID(folder_id)
            since_utc = ""
            if since_iso:
                from outlook_assistant.db import normalize_iso_utc

                since_utc = normalize_iso_utc(since_iso)

            # Fast Unguarded Pre-Check using ONLY Outlook's default Table columns (zero Columns.Add calls!).
            # When polling in the background and no new EntryIDs arrived, this finishes in ~30ms with 0 OOM Guard risk.
            def_headers_fallback: list[dict[str, Any]] = []
            if known_entry_ids or no_popup_mode:
                tbl_def = folder.GetTable()
                try:
                    tbl_def.Sort("[CreationTime]", True)
                except Exception:
                    pass
                try:
                    def_col_names = [
                        str(tbl_def.Columns.Item(idx).Name)
                        for idx in range(1, int(tbl_def.Columns.Count) + 1)
                    ]
                except Exception:
                    def_col_names = ["EntryID", "Subject", "CreationTime", "LastModificationTime", "MessageClass"]

                has_unknown_entry = False
                for row_vals in _iter_com_table_rows(tbl_def, max_rows=min(limit, 80)):
                    rmap = dict(zip(def_col_names, row_vals))
                    mcls = str(rmap.get("MessageClass") or "IPM.Note")
                    if not mcls.upper().startswith("IPM.NOTE"):
                        continue
                    eid_val = str(rmap.get("EntryID") or "")
                    if not eid_val:
                        continue
                    ctime_iso = _com_dt_to_iso(rmap.get("CreationTime") or rmap.get("LastModificationTime"))
                    if since_utc and ctime_iso:
                        from outlook_assistant.db import normalize_iso_utc

                        if normalize_iso_utc(ctime_iso) < since_utc:
                            break
                    if eid_val not in known_entry_ids:
                        has_unknown_entry = True
                        def_headers_fallback.append(
                            {
                                "message_uid": f"com:{store_id[-24:]}:{eid_val}",
                                "connector_type": "classic_com",
                                "store_id": store_id,
                                "folder_id": folder_id,
                                "entry_id": eid_val,
                                "internet_msg_id": "",
                                "in_reply_to": "",
                                "conversation_topic": str(rmap.get("Subject") or ""),
                                "subject": str(rmap.get("Subject") or ""),
                                "sender_name": "",
                                "sender_email": "",
                                "to_recipients": [],
                                "cc_recipients": [],
                                "received_at_iso": ctime_iso,
                                "is_unread": False,
                                "importance": 1,
                                "has_attachments": False,
                                "preview_text": "",
                            }
                        )
                if known_entry_ids and not has_unknown_entry:
                    return {"ok": True, "headers": []}
                if no_popup_mode and payload.get("strict_unguarded_headers", False):
                    return {"ok": True, "headers": def_headers_fallback[:limit]}

            optional_props = [
                _PROP_HASATTACH,
                _PROP_SENDER_EMAIL,
                _PROP_SENDER_SMTP,
                _PROP_DISPLAY_TO,
                _PROP_DISPLAY_CC,
                _PROP_INTERNET_MSG_ID,
                _PROP_IN_REPLY_TO,
                _PROP_TEXT_PREVIEW,
            ]

            tbl2 = folder.GetTable()
            tbl2.Columns.RemoveAll()
            base_cols = [
                "EntryID",
                "Subject",
                "ReceivedTime",
                "CreationTime",
                "SenderName",
                "ConversationTopic",
                "UnRead",
                "Importance",
                "MessageClass",
            ]
            col_names: list[str] = []
            for bc in base_cols:
                try:
                    tbl2.Columns.Add(bc)
                    col_names.append(bc)
                except Exception:
                    pass
            for prop in optional_props:
                try:
                    tbl2.Columns.Add(prop)
                    col_names.append(prop)
                except Exception:
                    pass
            try:
                tbl2.Sort("[ReceivedTime]", True)
            except Exception:
                pass

            headers: list[dict[str, Any]] = []
            for row_vals in _iter_com_table_rows(tbl2, max_rows=limit + 50):
                row_map = dict(zip(col_names, row_vals))
                msg_cls = str(row_map.get("MessageClass") or "IPM.Note")
                if not msg_cls.upper().startswith("IPM.NOTE"):
                    continue
                entry_id = str(row_map.get("EntryID") or "")
                if not entry_id:
                    continue
                raw_smtp = str(row_map.get(_PROP_SENDER_SMTP) or "").strip()
                raw_sender_addr = str(row_map.get(_PROP_SENDER_EMAIL) or "").strip()
                sender_email = normalize_email(raw_smtp) or normalize_email(raw_sender_addr)
                rec_iso = _com_dt_to_iso(row_map.get("ReceivedTime") or row_map.get("CreationTime"))
                if since_utc and rec_iso:
                    from outlook_assistant.db import normalize_iso_utc

                    if normalize_iso_utc(rec_iso) < since_utc:
                        break
                disp_to = str(row_map.get(_PROP_DISPLAY_TO) or "").strip()
                disp_cc = str(row_map.get(_PROP_DISPLAY_CC) or "").strip()

                to_recips = [
                    {"name": p.strip(), "email": normalize_email(p)}
                    for p in disp_to.split(";")
                    if p.strip()
                ]
                cc_recips = [
                    {"name": p.strip(), "email": normalize_email(p)}
                    for p in disp_cc.split(";")
                    if p.strip()
                ]
                inet_id = str(row_map.get(_PROP_INTERNET_MSG_ID) or "").strip()
                uid = f"com:{inet_id}" if inet_id else f"com:{store_id[-24:]}:{entry_id}"
                headers.append(
                    {
                        "message_uid": uid,
                        "connector_type": "classic_com",
                        "store_id": store_id,
                        "folder_id": folder_id,
                        "entry_id": entry_id,
                        "internet_msg_id": inet_id,
                        "in_reply_to": str(row_map.get(_PROP_IN_REPLY_TO) or "").strip(),
                        "conversation_topic": str(row_map.get("ConversationTopic") or ""),
                        "subject": str(row_map.get("Subject") or ""),
                        "sender_name": str(row_map.get("SenderName") or ""),
                        "sender_email": sender_email,
                        "to_recipients": to_recips,
                        "cc_recipients": cc_recips,
                        "received_at_iso": rec_iso,
                        "is_unread": bool(row_map.get("UnRead")),
                        "importance": int(row_map.get("Importance") or 1),
                        "has_attachments": bool(row_map.get(_PROP_HASATTACH)),
                        "preview_text": str(row_map.get(_PROP_TEXT_PREVIEW) or "").strip(),
                    }
                )
                if len(headers) >= limit:
                    break

            return {"ok": True, "headers": headers}

        if cmd == "fetch_detail":
            store_id = str(payload.get("store_id") or "")
            entry_id = str(payload.get("entry_id") or "")
            item = ns.GetItemFromID(entry_id, store_id) if store_id else ns.GetItemFromID(entry_id)

            # Read unguarded Attachments metadata FIRST without touching guarded PropertyAccessor
            atts_out: list[dict[str, Any]] = []
            try:
                atts = item.Attachments
                for i in range(1, int(atts.Count) + 1):
                    a = atts.Item(i)
                    fname = str(getattr(a, "FileName", "") or f"attachment_{i}.bin")
                    fsize = int(getattr(a, "Size", 0) or 0)
                    atts_out.append(
                        {
                            "att_index": i,
                            "filename": fname,
                            "ext": Path(fname).suffix.lower(),
                            "size_bytes": fsize,
                            "content_id": "",
                            "is_inline_noise": is_inline_signature_noise(fname, fsize, ""),
                        }
                    )
            except Exception:
                pass

            body_text = str(getattr(item, "Body", "") or "")
            body_html = str(getattr(item, "HTMLBody", "") or "")

            sender_email = normalize_email(str(getattr(item, "SenderEmailAddress", "") or ""))
            if not sender_email:
                try:
                    sender_email = normalize_email(str(item.PropertyAccessor.GetProperty(_PROP_SENDER_SMTP) or ""))
                except Exception:
                    pass
            if not sender_email:
                try:
                    ex_user = item.Sender.GetExchangeUser()
                    if ex_user:
                        sender_email = normalize_email(str(ex_user.PrimarySmtpAddress or ""))
                except Exception:
                    pass

            to_recips: list[dict[str, str]] = []
            cc_recips: list[dict[str, str]] = []
            try:
                recips = item.Recipients
                for i in range(1, int(recips.Count) + 1):
                    r = recips.Item(i)
                    r_name = str(getattr(r, "Name", "") or "").strip()
                    r_addr = normalize_email(str(getattr(r, "Address", "") or ""))
                    if not r_addr:
                        try:
                            r_addr = normalize_email(str(r.PropertyAccessor.GetProperty(_PROP_RECIP_SMTP) or ""))
                        except Exception:
                            pass
                    rtype = int(getattr(r, "Type", 1) or 1)
                    entry_dict = {"name": r_name, "email": r_addr}
                    if rtype == 2:
                        cc_recips.append(entry_dict)
                    elif rtype == 1:
                        to_recips.append(entry_dict)
            except Exception:
                pass

            return {
                "ok": True,
                "body_text": body_text,
                "body_html": body_html,
                "sender_email": sender_email,
                "to_recipients": to_recips,
                "cc_recipients": cc_recips,
                "attachments": atts_out,
            }

        if cmd == "save_attachment":
            store_id = str(payload.get("store_id") or "")
            entry_id = str(payload.get("entry_id") or "")
            att_index = int(payload["att_index"])
            dest_path = Path(payload["dest_path"])
            dest_path.parent.mkdir(parents=True, exist_ok=True)
            item = ns.GetItemFromID(entry_id, store_id) if store_id else ns.GetItemFromID(entry_id)
            att = item.Attachments.Item(att_index)
            att.SaveAsFile(str(dest_path))
            return {"ok": True, "dest_path": str(dest_path)}

        if cmd == "export_msg":
            store_id = str(payload.get("store_id") or "")
            entry_id = str(payload.get("entry_id") or "")
            dest_path = Path(payload["dest_path"])
            dest_path.parent.mkdir(parents=True, exist_ok=True)
            item = ns.GetItemFromID(entry_id, store_id) if store_id else ns.GetItemFromID(entry_id)
            item.SaveAs(str(dest_path), 3)  # olMSG = 3
            return {"ok": True, "dest_path": str(dest_path)}

        if cmd == "open_in_client":
            store_id = str(payload.get("store_id") or "")
            entry_id = str(payload.get("entry_id") or "")
            action = str(payload.get("action") or "view")
            draft_body = str(payload.get("draft_body") or "").strip()
            item = ns.GetItemFromID(entry_id, store_id) if store_id else ns.GetItemFromID(entry_id)

            if action in ("reply", "reply_all"):
                rep = item.ReplyAll() if action == "reply_all" else item.Reply()
                if draft_body:
                    draft_html = (
                        "<div style='font-family:Segoe UI,Arial,sans-serif;font-size:11pt;color:#111827;'>"
                        + "<br>".join(html.escape(line) for line in draft_body.splitlines())
                        + "</div><br>"
                    )
                    try:
                        existing_html = str(rep.HTMLBody or "")
                        rep.HTMLBody = draft_html + existing_html
                    except Exception:
                        rep.Body = draft_body + "\n\n" + str(rep.Body or "")
                rep.Display(False)
            else:
                item.Display(False)
            return {"ok": True}

        if cmd == "push_reminder":
            title = str(payload.get("title") or "Nhắc việc Outlook")
            desc = str(payload.get("description") or "")
            task_type = str(payload.get("task_type") or "todo")
            due_iso = str(payload.get("due_at") or "")
            try:
                due_dt = datetime.fromisoformat(due_iso.replace("Z", "+00:00")).astimezone().replace(tzinfo=None)
            except Exception:
                due_dt = datetime.now()

            if task_type == "appointment":
                appt = ol.CreateItem(1)  # olAppointmentItem
                appt.Subject = title
                appt.Body = desc
                appt.Start = due_dt
                appt.Duration = 45
                appt.ReminderSet = True
                appt.ReminderMinutesBeforeStart = 30
                appt.Save()
            else:
                tsk = ol.CreateItem(3)  # olTaskItem
                tsk.Subject = title
                tsk.Body = desc
                tsk.StartDate = due_dt
                tsk.DueDate = due_dt
                tsk.ReminderSet = True
                tsk.ReminderTime = due_dt
                tsk.Save()
            return {"ok": True}

        if cmd == "attach_pst":
            pst_path = str(payload.get("pst_path") or "").strip()
            if not pst_path or not Path(pst_path).is_file():
                return {"ok": False, "error": f"Không tìm thấy file PST: {pst_path}"}
            ns.AddStore(pst_path)
            return {"ok": True, "pst_path": pst_path}

        return {"ok": False, "error": f"Unknown COM command: {cmd}"}
    finally:
        pythoncom.CoUninitialize()


_BUSY_COM_CODES = ("-2147418111", "-2147417846", "0x80010001", "0x8001010a", "call was rejected by callee")


def _format_friendly_com_error(exc: Exception) -> str:
    msg = str(exc)
    low = msg.lower()
    if "-2146959355" in low or "0x80080005" in low or "server execution failed" in low:
        return (
            "Outlook và Trợ Lý đang chạy khác quyền Windows (một bên chạy Run as Administrator, bên kia chạy thường). "
            "Hãy mở cả hai ở cùng mức quyền thông thường."
        )
    if any(code in low for code in _BUSY_COM_CODES):
        return "Outlook Classic đang bận đồng bộ hoặc đang mở hộp thoại. Vui lòng đóng hộp thoại trên Outlook rồi bấm Thử lại."
    return msg


class PersistentStaComRunner:
    """In-process dedicated STA COM worker thread with busy-retry and non-blocking timeout recovery."""

    def __init__(self) -> None:
        self._lock = threading.Lock()
        self._queue: queue.Queue[tuple[str, dict[str, Any], Future] | None] | None = None
        self._thread: threading.Thread | None = None

    def _ensure_worker(self) -> queue.Queue[tuple[str, dict[str, Any], Future] | None]:
        with self._lock:
            if self._thread is not None and self._thread.is_alive() and self._queue is not None:
                return self._queue
            q: queue.Queue[tuple[str, dict[str, Any], Future] | None] = queue.Queue()
            t = threading.Thread(target=self._worker_loop, args=(q,), name="owa-sta-com-worker", daemon=True)
            self._queue = q
            self._thread = t
            t.start()
            return q

    def _detach_stuck_worker(self, stuck_q: queue.Queue) -> None:
        with self._lock:
            if self._queue is stuck_q:
                self._queue = None
                self._thread = None

    def _worker_loop(self, q: queue.Queue[tuple[str, dict[str, Any], Future] | None]) -> None:
        while True:
            item = q.get()
            if item is None:
                break
            cmd, payload, fut = item
            if fut.cancelled():
                continue
            delays = (0.35, 0.7, 1.2)
            last_exc: Exception | None = None
            for attempt in range(len(delays) + 1):
                try:
                    res = execute_com_operation_in_process(cmd, payload)
                    if not res.get("ok"):
                        raise RuntimeError(str(res.get("error") or "COM command failed"))
                    fut.set_result(res)
                    last_exc = None
                    break
                except Exception as exc:
                    last_exc = exc
                    err_low = str(exc).lower()
                    if attempt < len(delays) and any(code in err_low for code in _BUSY_COM_CODES):
                        time.sleep(delays[attempt])
                        continue
                    break
            if last_exc is not None and not fut.done():
                fut.set_exception(RuntimeError(_format_friendly_com_error(last_exc)))

    def __call__(self, cmd: str, payload: dict[str, Any], timeout: float = 15.0) -> dict[str, Any]:
        q = self._ensure_worker()
        fut: Future = Future()
        q.put((cmd, payload, fut))
        try:
            return fut.result(timeout=timeout)
        except FuturesTimeoutError as exc:
            self._detach_stuck_worker(q)
            raise TimeoutError(
                f"Outlook Classic đang bận đồng bộ IMAP/PST hoặc đang mở hộp thoại chờ xác nhận (quá {timeout:g}s). "
                "Vui lòng kiểm tra cửa sổ Outlook rồi bấm Thử lại."
            ) from exc

    def shutdown(self) -> None:
        with self._lock:
            q = self._queue
            self._queue = None
            self._thread = None
        if q is not None:
            q.put(None)


_GLOBAL_STA_COM_RUNNER = PersistentStaComRunner()


class ClassicOutlookComConnector(MailConnector):
    connector_type = "classic_com"

    def __init__(
        self,
        rpc_runner: Callable[[str, dict[str, Any], float], dict[str, Any]] | None = None,
        oom_strike_threshold: int = 2,
    ) -> None:
        self._rpc = rpc_runner or _GLOBAL_STA_COM_RUNNER
        self._oom_strike_threshold = max(1, int(oom_strike_threshold))
        self.oom_guarded: bool = False
        self._consecutive_oom_strikes: int = 0

    def reset_circuit_breaker(self) -> None:
        self.oom_guarded = False
        self._consecutive_oom_strikes = 0

    def test_connection(self) -> ConnectionStatus:
        try:
            res = self._rpc("test_connection", {}, 40.0)
            stores = res.get("stores") or []
            ver = res.get("version") or "Classic"
            return ConnectionStatus(
                ok=True,
                connector_type=self.connector_type,
                message=f"Đã kết nối Outlook Classic (v{ver}) • {len(stores)} kho dữ liệu",
                detected_emails=res.get("detected_emails") or [],
                detected_domains=res.get("detected_domains") or [],
                details={"version": ver, "stores": stores},
            )
        except Exception as exc:
            return ConnectionStatus(
                ok=False,
                connector_type=self.connector_type,
                message=f"Không thể kết nối Outlook Classic: {exc}",
            )

    def list_mail_folders(self) -> list[MailFolderInfo]:
        res = self._rpc("list_folders", {}, 45.0)
        return [
            MailFolderInfo(
                store_id=f["store_id"],
                store_name=f["store_name"],
                folder_id=f["folder_id"],
                folder_path=f["folder_path"],
                folder_role=f["folder_role"],
                item_count=int(f.get("item_count") or 0),
            )
            for f in (res.get("folders") or [])
        ]

    def attach_pst_store(self, pst_path: Path) -> list[MailFolderInfo]:
        self._rpc("attach_pst", {"pst_path": str(pst_path)}, 20.0)
        return self.list_mail_folders()

    def fetch_headers(
        self,
        store_id: str,
        folder_id: str,
        since_iso: str = "",
        limit: int = 300,
        known_entry_ids: list[str] | None = None,
        no_popup_mode: bool = False,
    ) -> list[RawMailHeader]:
        res = self._rpc(
            "fetch_headers",
            {
                "store_id": store_id,
                "folder_id": folder_id,
                "since_iso": since_iso,
                "limit": limit,
                "known_entry_ids": known_entry_ids or [],
                "no_popup_mode": bool(no_popup_mode),
            },
            30.0,
        )
        return [RawMailHeader(**h) for h in (res.get("headers") or [])]

    def fetch_full_detail(
        self,
        message_ref: dict[str, Any],
        is_background: bool = False,
        force_com_prompt: bool = False,
    ) -> RawMailDetail:
        base_hdr = RawMailHeader(
            message_uid=str(message_ref.get("message_uid") or ""),
            connector_type="classic_com",
            store_id=str(message_ref.get("store_id") or ""),
            folder_id=str(message_ref.get("folder_id") or ""),
            entry_id=str(message_ref.get("entry_id") or ""),
            internet_msg_id=str(message_ref.get("internet_msg_id") or ""),
            in_reply_to=str(message_ref.get("in_reply_to") or ""),
            conversation_topic=str(message_ref.get("subject") or ""),
            subject=str(message_ref.get("subject") or ""),
            sender_name=str(message_ref.get("sender_name") or ""),
            sender_email=str(message_ref.get("sender_email") or ""),
            to_recipients=(message_ref.get("recipients") or {}).get("to") or [],
            cc_recipients=(message_ref.get("recipients") or {}).get("cc") or [],
            received_at_iso=str(message_ref.get("received_at") or ""),
            preview_text=str(message_ref.get("preview_text") or ""),
        )

        if self.oom_guarded and (is_background or not force_com_prompt):
            return RawMailDetail(
                header=base_hdr,
                body_text=base_hdr.preview_text,
                body_html="",
                body_status="oom_guarded",
                attachments=[],
            )

        timeout_s = 4.0 if is_background else 15.0
        try:
            res = self._rpc(
                "fetch_detail",
                {"store_id": base_hdr.store_id, "entry_id": base_hdr.entry_id},
                timeout_s,
            )
            self._consecutive_oom_strikes = 0
            self.oom_guarded = False

            if res.get("sender_email"):
                base_hdr.sender_email = str(res["sender_email"])
            if res.get("to_recipients"):
                base_hdr.to_recipients = res["to_recipients"]
            if res.get("cc_recipients"):
                base_hdr.cc_recipients = res["cc_recipients"]

            atts = [RawAttachmentMeta(**a) for a in (res.get("attachments") or [])]
            return RawMailDetail(
                header=base_hdr,
                body_text=str(res.get("body_text") or base_hdr.preview_text),
                body_html=str(res.get("body_html") or ""),
                body_status="hydrated",
                attachments=atts,
            )
        except (TimeoutError, subprocess.TimeoutExpired, RuntimeError) as exc:
            err_msg = str(exc)
            # Treat timeout or E_ABORT (-2147467260 / 0x80004004) as OOM Guard block
            if isinstance(exc, (TimeoutError, subprocess.TimeoutExpired)) or "-2147467260" in err_msg or "0x80004004" in err_msg or "blocked" in err_msg.lower():
                self._consecutive_oom_strikes += 1
                if self._consecutive_oom_strikes >= self._oom_strike_threshold:
                    self.oom_guarded = True
            return RawMailDetail(
                header=base_hdr,
                body_text=base_hdr.preview_text,
                body_html="",
                body_status="oom_guarded",
                attachments=[],
            )

    def save_attachment_to(
        self,
        message_ref: dict[str, Any],
        att_index: int,
        dest_path: Path,
    ) -> Path:
        self._rpc(
            "save_attachment",
            {
                "store_id": str(message_ref.get("store_id") or ""),
                "entry_id": str(message_ref.get("entry_id") or ""),
                "att_index": int(att_index),
                "dest_path": str(dest_path),
            },
            20.0,
        )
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
            self._rpc(
                "export_msg",
                {
                    "store_id": str(message_ref.get("store_id") or ""),
                    "entry_id": str(message_ref.get("entry_id") or ""),
                    "dest_path": str(dest_path),
                },
                15.0,
            )
            return dest_path
        if fmt_low == "html":
            dest_path.write_text(build_html_export_from_record(message_ref), encoding="utf-8")
            return dest_path

        # .eml export: gather attachments inside an isolated temporary directory with sanitized filenames
        import tempfile
        import uuid
        from outlook_assistant.exporters import sanitize_windows_filename

        atts_bytes: list[tuple[str, bytes]] = []
        with tempfile.TemporaryDirectory(prefix="owa_eml_att_") as tmp_dir_str:
            tmp_dir = Path(tmp_dir_str)
            for att in message_ref.get("attachments") or []:
                if att.get("is_inline_noise"):
                    continue
                raw_fname = str(att.get("filename") or f"attachment_{att.get('att_index', 1)}.bin")
                safe_fname = sanitize_windows_filename(raw_fname)
                tmp_att = tmp_dir / f"tmp_{uuid.uuid4().hex}_{safe_fname}"
                try:
                    self.save_attachment_to(message_ref, int(att["att_index"]), tmp_att)
                    if tmp_att.is_file():
                        atts_bytes.append((safe_fname, tmp_att.read_bytes()))
                except Exception:
                    pass
                finally:
                    tmp_att.unlink(missing_ok=True)

        eml_data = build_eml_bytes_from_record(message_ref, atts_bytes)
        dest_path.write_bytes(eml_data)
        return dest_path

    def open_in_client(
        self,
        message_ref: dict[str, Any],
        action: str = "view",
        draft_body: str = "",
    ) -> dict[str, Any]:
        return self._rpc(
            "open_in_client",
            {
                "store_id": str(message_ref.get("store_id") or ""),
                "entry_id": str(message_ref.get("entry_id") or ""),
                "action": action,
                "draft_body": draft_body,
            },
            15.0,
        )

    def push_reminder_to_client(self, task_row: dict[str, Any], temp_dir: Path) -> dict[str, Any]:
        try:
            return self._rpc("push_reminder", task_row, 12.0)
        except Exception:
            ics_file = build_ics_calendar_file(task_row, temp_dir / f"reminder_{task_row.get('id', 0)}.ics")
            open_file_or_url_on_windows(str(ics_file))
            return {"ok": True, "fallback": "ics", "path": str(ics_file)}


def run_com_worker_cli(argv: list[str] | None = None) -> int:
    args = argv if argv is not None else sys.argv[1:]
    req_path: Path | None = None
    resp_path: Path | None = None
    for idx, tok in enumerate(args):
        if tok == "--req-file" and idx + 1 < len(args):
            req_path = Path(args[idx + 1])
        elif tok == "--resp-file" and idx + 1 < len(args):
            resp_path = Path(args[idx + 1])

    try:
        if req_path is not None:
            raw_in = req_path.read_text(encoding="utf-8-sig")
        elif sys.stdin is not None:
            raw_in = sys.stdin.buffer.read().decode("utf-8")
        else:
            raise RuntimeError("No --req-file and sys.stdin is None")

        req = json.loads(raw_in)
        res = execute_com_operation_in_process(str(req["cmd"]), req.get("payload") or {})
        out_str = json.dumps(res, ensure_ascii=False)
        if resp_path is not None:
            resp_path.write_text(out_str, encoding="utf-8")
        elif sys.stdout is not None:
            sys.stdout.buffer.write((out_str + "\n").encode("utf-8"))
            sys.stdout.buffer.flush()
        return 0
    except Exception as exc:
        err_str = json.dumps({"ok": False, "error": str(exc)}, ensure_ascii=False)
        if resp_path is not None:
            try:
                resp_path.write_text(err_str, encoding="utf-8")
            except Exception:
                pass
        elif sys.stdout is not None:
            try:
                sys.stdout.buffer.write((err_str + "\n").encode("utf-8"))
                sys.stdout.buffer.flush()
            except Exception:
                pass
        return 1


if __name__ == "__main__":
    if "--com-worker" in sys.argv:
        raise SystemExit(run_com_worker_cli())
