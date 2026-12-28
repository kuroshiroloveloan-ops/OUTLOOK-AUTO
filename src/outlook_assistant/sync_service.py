from __future__ import annotations

from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timedelta, timezone
import hashlib
import json
import os
from pathlib import Path
import threading
from typing import Any, Callable

import httpx

from outlook_assistant.analyzer import analyze_email
from outlook_assistant.attachment_reader import SUPPORTED_DOC_EXTS, extract_with_temp_cleanup
from outlook_assistant.config import AppSettings, load_settings, save_settings
from outlook_assistant.connectors.base import MailConnector, detect_outlook_environment
from outlook_assistant.connectors.classic_com import ClassicOutlookComConnector
from outlook_assistant.connectors.file_importer import (
    _EXT_TO_RASTER_MIME,
    _upgrade_recipient_names_from_transport,
    build_cid_data_uri_map,
    decode_rfc2047_robust,
    detect_local_mail_folder_role,
    extract_msg_unicode_repair_fast,
    has_garbled_mail_text,
    has_unresolved_cid_src,
    neutralize_orphan_cid_sources,
    parse_eml_bytes,
    parse_msg_file,
    repair_c1_cp1252_chars,
    replace_cid_sources_in_html,
    save_attachment_from_eml,
    save_attachment_from_msg,
)
from outlook_assistant.connectors.graph_oauth import GraphOAuthConnector
from outlook_assistant.connectors.imap_direct import DirectImapConnector
from outlook_assistant.customer_resolver import (
    PUBLIC_FREEMAIL_DOMAINS,
    classify_participants_and_resolve_customer,
    extract_domain,
    normalize_email,
)
from outlook_assistant.db import Database, normalize_iso_utc
from outlook_assistant.security import sanitize_email_html
from outlook_assistant.exporters import (
    batch_export_emails_to_xlsx,
    build_eml_bytes_from_record,
    build_html_export_from_record,
    resolve_collision_safe_path,
    sanitize_windows_filename,
)
from outlook_assistant.followup_tracker import (
    normalize_subject_base,
    normalize_thread_key,
    recompute_thread_states_and_sla_tasks,
)
from outlook_assistant.models import BatchExportReport, RawMailDetail


class SyncService:
    def __init__(
        self,
        data_dir: Path,
        db: Database,
        connector_factory: Callable[[dict[str, Any]], MailConnector | None] | None = None,
        event_emitter: Callable[[str, dict[str, Any]], None] | None = None,
    ) -> None:
        self.data_dir = Path(data_dir)
        self.db = db
        self._custom_factory = connector_factory
        self._emit = event_emitter or (lambda _ev, _data: None)
        self._sync_lock = threading.Lock()
        self._local_backup_lock = threading.Lock()
        self._cid_heal_attempted: set[int] = set()
        self._local_html_attempted: set[int] = set()
        self._classic_com = ClassicOutlookComConnector(oom_strike_threshold=1)
        init_settings = load_settings(self.data_dir)
        if init_settings.classic_com_no_popup_mode:
            self._classic_com.oom_guarded = True
        else:
            with self.db._lock:
                has_oom_row = self.db._conn.execute(
                    "SELECT 1 FROM emails WHERE body_status = 'oom_guarded' LIMIT 1"
                ).fetchone()
            if has_oom_row:
                self._classic_com.oom_guarded = True
                init_settings.classic_com_no_popup_mode = True
                save_settings(self.data_dir, init_settings)
        self.is_syncing: bool = False
        self.last_sync_at: str = ""
        self.last_sync_error: str = ""
        self.last_report: dict[str, Any] = {}
        self.import_status: dict[str, Any] = {
            "is_importing": False,
            "phase": "idle",
            "folder_path": "",
            "total_files": 0,
            "scanned_files": 0,
            "imported_count": 0,
            "deduplicated_count": 0,
            "skipped_existing": 0,
            "progress_pct": 0,
            "message": "",
            "errors": [],
        }

    @property
    def oom_guarded(self) -> bool:
        return self._classic_com.oom_guarded

    def reset_oom_guard(self) -> None:
        self._classic_com.reset_circuit_breaker()
        s = load_settings(self.data_dir)
        if s.classic_com_no_popup_mode:
            s.classic_com_no_popup_mode = False
            save_settings(self.data_dir, s)

    def enable_no_popup_mode(self) -> None:
        self._classic_com.oom_guarded = True
        s = load_settings(self.data_dir)
        if not s.classic_com_no_popup_mode:
            s.classic_com_no_popup_mode = True
            save_settings(self.data_dir, s)

    def get_connector_for_account(self, account_row: dict[str, Any] | None) -> MailConnector | None:
        if not account_row:
            return None
        if self._custom_factory is not None:
            return self._custom_factory(account_row)
        ctype = str(account_row.get("connector_type") or "")
        cfg = account_row.get("config") or {}
        secret = str(account_row.get("secret") or "")
        if ctype == "classic_com":
            return self._classic_com
        if ctype == "imap_direct":
            return DirectImapConnector(
                host=str(cfg.get("host") or ""),
                email_address=str(account_row.get("email_address") or ""),
                password=secret,
                port=int(cfg.get("port") or 993),
                use_ssl=bool(cfg.get("use_ssl", True)),
            )
        if ctype == "graph_oauth":
            acc_id = int(account_row["id"])
            return GraphOAuthConnector(
                client_id=str(cfg.get("client_id") or ""),
                token_bundle_json=secret,
                tenant=str(cfg.get("tenant") or "common"),
                on_token_refreshed=lambda new_secret: self.db.upsert_account(
                    account_name=str(account_row.get("account_name") or "Microsoft 365"),
                    connector_type="graph_oauth",
                    email_address=str(account_row.get("email_address") or ""),
                    config=cfg,
                    secret=new_secret,
                    account_id=acc_id,
                ),
            )
        return None

    LOCAL_BACKUP_LAST_SCAN_DATE_META = "last_local_backup_scan_date"
    LOCAL_BACKUP_LAST_SCAN_AT_META = "last_local_backup_scan_at"

    def should_scan_local_backups_today(self, now_dt: datetime | None = None) -> bool:
        settings = load_settings(self.data_dir)
        watched = [p for p in (settings.watched_backup_dirs or []) if str(p).strip() and Path(p).is_dir()]
        if not watched:
            return False
        now = now_dt or datetime.now(timezone.utc).astimezone()
        today_str = now.strftime("%Y-%m-%d")
        return self.db.get_meta(self.LOCAL_BACKUP_LAST_SCAN_DATE_META) != today_str

    def run_daily_local_backup_scan_if_due(
        self,
        now_dt: datetime | None = None,
        force: bool = False,
    ) -> dict[str, Any]:
        """Scan watched local backup directories at most ONCE per calendar day unless forced."""
        if not self._local_backup_lock.acquire(blocking=False):
            return {"ok": True, "scanned": False, "skipped_busy": True, "imported_count": 0}
        try:
            now = now_dt or datetime.now(timezone.utc).astimezone()
            today_str = now.strftime("%Y-%m-%d")
            settings = load_settings(self.data_dir)
            watched = [Path(p) for p in (settings.watched_backup_dirs or []) if str(p).strip() and Path(p).is_dir()]
            if not watched:
                return {"ok": True, "scanned": False, "reason": "no_watched_dirs", "imported_count": 0}
            last_date = self.db.get_meta(self.LOCAL_BACKUP_LAST_SCAN_DATE_META)
            if not force and last_date == today_str:
                return {
                    "ok": True,
                    "scanned": False,
                    "skipped_already_scanned_today": True,
                    "last_scan_date": last_date,
                    "imported_count": 0,
                }

            backup_imported = 0
            errors: list[str] = []
            for bp in watched:
                try:
                    b_rep = self.import_local_directory(
                        bp,
                        max_files=0,
                        run_ai=False,
                        save_watch=False,
                        _inside_sync_cycle=True,
                    )
                    backup_imported += int(b_rep.get("imported_count") or 0)
                except Exception as exc:
                    errors.append(f"backup {bp}: {exc}")

            self.db.set_meta(self.LOCAL_BACKUP_LAST_SCAN_DATE_META, today_str)
            self.db.set_meta(self.LOCAL_BACKUP_LAST_SCAN_AT_META, now.isoformat(timespec="seconds"))
            return {
                "ok": True,
                "scanned": True,
                "scan_date": today_str,
                "imported_count": backup_imported,
                "errors": errors,
            }
        finally:
            self._local_backup_lock.release()

    def run_periodic_sync_tick(self, now_dt: datetime | None = None) -> dict[str, Any]:
        """Periodic scheduler entrypoint: fast Outlook/IMAP sync every tick + local archive scan at most 1x/day."""
        sync_rep = self.run_sync_cycle(now_dt=now_dt, force_full=False, include_local_backups=False)
        backup_rep = self.run_daily_local_backup_scan_if_due(now_dt=now_dt, force=False)
        return {"ok": True, "sync": sync_rep, "daily_backup": backup_rep}

    def run_sync_cycle(
        self,
        now_dt: datetime | None = None,
        force_full: bool = False,
        include_local_backups: bool = False,
    ) -> dict[str, Any]:
        if not self._sync_lock.acquire(blocking=False):
            return {"ok": True, "skipped_busy": True, **self.last_report}

        self.is_syncing = True
        now = now_dt or datetime.now(timezone.utc).astimezone()
        settings = load_settings(self.data_dir)
        headers_synced = 0
        details_hydrated = 0
        analyzed_count = 0
        errors: list[str] = []

        try:
            self._emit("sync_started", {"at": now.isoformat(timespec="seconds")})
            accounts = {int(a["id"]): a for a in self.db.list_accounts(only_enabled=True)}
            folders = self.db.list_monitored_folders(only_enabled=True)

            # Tier 1: Fast Header Sync (Outlook / IMAP / Graph only)
            for f in folders:
                acc = accounts.get(int(f["account_id"]))
                conn = self.get_connector_for_account(acc)
                if conn is None:
                    continue
                since_iso = "" if (force_full or not f.get("last_sync_at")) else str(f["last_sync_at"])
                try:
                    if isinstance(conn, ClassicOutlookComConnector):
                        known_ids = (
                            self.db.list_recent_folder_entry_ids(int(f["account_id"]), str(f["folder_id"]), limit=250)
                            if since_iso
                            else []
                        )
                        raw_headers = conn.fetch_headers(
                            store_id=str(f["store_id"]),
                            folder_id=str(f["folder_id"]),
                            since_iso=since_iso,
                            limit=500 if not since_iso else 250,
                            known_entry_ids=known_ids,
                            no_popup_mode=bool(conn.oom_guarded or settings.classic_com_no_popup_mode),
                        )
                    elif isinstance(conn, DirectImapConnector):
                        known_ids = (
                            self.db.list_recent_folder_entry_ids(int(f["account_id"]), str(f["folder_id"]), limit=600)
                            if since_iso
                            else []
                        )
                        raw_headers = conn.fetch_headers(
                            store_id=str(f["store_id"]),
                            folder_id=str(f["folder_id"]),
                            since_iso=since_iso,
                            limit=500 if not since_iso else 250,
                            known_entry_ids=known_ids,
                        )
                    else:
                        raw_headers = conn.fetch_headers(
                            store_id=str(f["store_id"]),
                            folder_id=str(f["folder_id"]),
                            since_iso=since_iso,
                            limit=500 if not since_iso else 250,
                        )
                    for hdr in raw_headers:
                        ident = classify_participants_and_resolve_customer(
                            db=self.db,
                            sender_email=hdr.sender_email,
                            sender_name=hdr.sender_name,
                            to_list=hdr.to_recipients,
                            cc_list=hdr.cc_recipients,
                            subject=hdr.subject,
                            my_emails=settings.my_emails,
                            internal_domains=settings.internal_domains,
                            folder_role=str(f.get("folder_role") or ""),
                        )
                        tkey = normalize_thread_key(hdr.conversation_topic or hdr.subject, ident.customer_id)
                        self.db.upsert_email_header(
                            account_id=int(f["account_id"]),
                            header=hdr,
                            customer_id=ident.customer_id,
                            direction=ident.direction,
                            is_direct_to_me=ident.is_direct_to_me,
                            thread_key=tkey,
                            department=ident.department,
                        )
                        headers_synced += 1
                    # Subtract 15 minutes overlap so clock skew never drops an email
                    cursor_iso = (now - timedelta(minutes=15)).isoformat(timespec="seconds")
                    self.db.update_folder_sync_state(int(f["id"]), cursor_iso)
                except Exception as exc:
                    errors.append(f"{f.get('folder_path')}: {exc}")

            if headers_synced > 0:
                from outlook_assistant.customer_resolver import reapply_all_classification_rules
                from outlook_assistant.shared_rules import sync_shared_org_rules_with_db

                if sync_shared_org_rules_with_db(self.db) > 0:
                    reapply_all_classification_rules(self.db, settings.my_emails, settings.internal_domains)

            # Tier 2a: Non-AI Detail Hydration (default 90 days; plus progressive archive hydration on idle cycles for IMAP/Graph)
            hydration_cutoff = (now - timedelta(days=max(1, int(settings.detail_hydration_days)))).isoformat(
                timespec="seconds"
            )
            hydration_cutoff_utc = normalize_iso_utc(hydration_cutoff)
            to_hydrate = self.db.list_emails_needing_hydration(hydration_cutoff, limit=60)
            if not to_hydrate and headers_synced == 0:
                to_hydrate = self.db.list_emails_needing_hydration("", limit=25)

            imap_batches: dict[int, tuple[DirectImapConnector, list[dict[str, Any]]]] = {}
            other_hydrate: list[tuple[dict[str, Any], MailConnector]] = []
            for em in to_hydrate:
                acc = accounts.get(int(em["account_id"]))
                conn = self.get_connector_for_account(acc)
                if conn is None:
                    continue
                if isinstance(conn, DirectImapConnector):
                    acc_id_key = int(em["account_id"])
                    if acc_id_key not in imap_batches:
                        imap_batches[acc_id_key] = (conn, [])
                    imap_batches[acc_id_key][1].append(em)
                else:
                    other_hydrate.append((em, conn))

            for _acc_id, (imap_conn, batch_ems) in imap_batches.items():
                try:
                    batch_details = imap_conn.fetch_full_details_batch(batch_ems)
                except Exception as exc:
                    errors.append(f"hydrate IMAP: {exc}")
                    batch_details = {}
                for em in batch_ems:
                    eid = int(em["id"])
                    detail = batch_details.get(eid)
                    if detail is None:
                        continue
                    self._persist_hydrated_detail(eid, detail, settings)
                    details_hydrated += 1

            for em, conn in other_hydrate:
                if getattr(conn, "oom_guarded", False):
                    break
                detail = conn.fetch_full_detail(em, is_background=True)
                if detail.body_status == "oom_guarded":
                    self.db.mark_email_body_status(int(em["id"]), "oom_guarded")
                    if getattr(conn, "oom_guarded", False):
                        self.enable_no_popup_mode()
                        break
                    continue
                self._persist_hydrated_detail(int(em["id"]), detail, settings)
                details_hydrated += 1

            if headers_synced > 0 or details_hydrated > 0:
                self._emit("counts_updated", self.db.get_dashboard_counts(now.isoformat(timespec="seconds")))

            # Backfill extracted text for newly supported formats on active IMAP/Graph accounts only (skip local archive & already-cached files)
            if headers_synced == 0:
                with self.db._lock:
                    backfill_eids = [
                        int(r["email_id"])
                        for r in self.db._conn.execute(
                            """
                            SELECT DISTINCT a.email_id
                            FROM attachments a
                            JOIN emails e ON e.id = a.email_id
                            JOIN accounts acc ON acc.id = e.account_id
                            WHERE acc.enabled = 1
                              AND a.is_inline_noise = 0
                              AND a.extracted_text = ''
                              AND lower(a.ext) IN ('.xls', '.pptx', '.xml', '.eml', '.msg')
                              AND e.connector_type IN ('imap_direct', 'graph_oauth')
                              AND e.received_at >= ?
                              AND NOT EXISTS (
                                  SELECT 1 FROM attachment_text_cache c
                                  WHERE c.cache_key = (e.message_uid || ':' || a.att_index || ':' || a.filename || ':' || a.size_bytes)
                              )
                            ORDER BY a.email_id DESC
                            LIMIT 12
                            """,
                            (hydration_cutoff_utc,),
                        ).fetchall()
                    ]
                for bf_eid in backfill_eids:
                    bf_em = self.db.get_email(bf_eid)
                    if bf_em:
                        bf_conn = self.get_connector_for_account(accounts.get(int(bf_em["account_id"])))
                        self._extract_attachments_text_for_email(bf_em, bf_conn)

            # Tier 2b: Attachment Text + AI / Offline Analysis (default 7 days, shared HTTP client + circuit-breaker)
            ai_cutoff = (now - timedelta(days=max(1, int(settings.ai_scan_days)))).isoformat(timespec="seconds")
            to_analyze = self.db.list_emails_needing_analysis(ai_cutoff, limit=30)
            model_before = settings.ai_model
            if to_analyze:
                with httpx.Client(timeout=httpx.Timeout(8.0, connect=4.0)) as batch_http:
                    for em in to_analyze:
                        try:
                            self._analyze_email_row(int(em["id"]), settings, accounts, now, http_client=batch_http)
                            analyzed_count += 1
                        except Exception as exc:
                            errors.append(f"analyze #{em.get('id')}: {exc}")
            if settings.ai_model != model_before:
                latest_settings = load_settings(self.data_dir)
                latest_settings.ai_model = settings.ai_model
                save_settings(self.data_dir, latest_settings)

            # Step 3b: Local backup directories are NOT scanned during normal Outlook sync cycles
            # (they run automatically at most once per day via run_daily_local_backup_scan_if_due, or when include_local_backups=True)
            backup_scanned = False
            if include_local_backups:
                b_res = self.run_daily_local_backup_scan_if_due(now_dt=now, force=True)
                backup_scanned = bool(b_res.get("scanned"))
                headers_synced += int(b_res.get("imported_count") or 0)
                errors.extend(b_res.get("errors") or [])

            # Step 4: Bidirectional SLA & Follow-up Tracker + Auto-harvest Contacts
            sla_stats = recompute_thread_states_and_sla_tasks(self.db, settings, now_dt=now)
            if headers_synced > 0 or details_hydrated > 0:
                self.db.harvest_contacts_from_emails(settings.my_emails)

            self.last_sync_at = now.isoformat(timespec="seconds")
            self.last_sync_error = "; ".join(errors)
            report = {
                "ok": True,
                "synced_at": self.last_sync_at,
                "headers_synced": headers_synced,
                "details_hydrated": details_hydrated,
                "analyzed_count": analyzed_count,
                "backup_scanned": backup_scanned,
                "oom_guarded": self.oom_guarded,
                "sla": sla_stats,
                "errors": errors,
            }
            self.last_report = report
            self._emit("sync_completed", report)
            return report
        finally:
            self.is_syncing = False
            self._sync_lock.release()

    def _persist_hydrated_detail(self, email_id: int, detail: RawMailDetail, settings: AppSettings) -> None:
        ident = classify_participants_and_resolve_customer(
            db=self.db,
            sender_email=detail.header.sender_email,
            sender_name=detail.header.sender_name,
            to_list=detail.header.to_recipients,
            cc_list=detail.header.cc_recipients,
            subject=detail.header.subject,
            my_emails=settings.my_emails,
            internal_domains=settings.internal_domains,
        )
        tkey = normalize_thread_key(detail.header.conversation_topic or detail.header.subject, ident.customer_id)
        self.db.save_email_detail(
            email_id=email_id,
            detail=detail,
            customer_id=ident.customer_id,
            direction=ident.direction,
            is_direct_to_me=ident.is_direct_to_me,
            thread_key=tkey,
            department=ident.department,
        )

    def _extract_attachments_text_for_email(
        self,
        email_full: dict[str, Any],
        conn: MailConnector | None,
    ) -> str:
        temp_dir = self.data_dir / "temp_extract"
        collected: list[str] = []
        raw_meta = json.loads(email_full.get("raw_meta_json") or "{}")
        source_path = raw_meta.get("source_path", "")

        for att in email_full.get("attachments") or []:
            if att.get("is_inline_noise"):
                continue
            ext = str(att.get("ext") or Path(att.get("filename", "")).suffix).lower()
            if ext not in SUPPORTED_DOC_EXTS:
                continue
            if att.get("extracted_text"):
                collected.append(f"[{att['filename']}]\n{att['extracted_text']}")
                continue

            cache_key = f"{email_full['message_uid']}:{att['att_index']}:{att['filename']}:{att.get('size_bytes', 0)}"
            cached = self.db.get_cached_attachment_text(cache_key)
            if cached is not None:
                self.db.update_attachment_extracted_text(int(email_full["id"]), int(att["att_index"]), cached)
                if cached:
                    collected.append(f"[{att['filename']}]\n{cached}")
                continue

            att_idx = int(att["att_index"])
            fname = str(att["filename"])

            def _loader(dest: Path) -> None:
                if source_path and Path(source_path).is_file():
                    sp = Path(source_path)
                    if sp.suffix.lower() == ".eml":
                        save_attachment_from_eml(sp, att_idx, dest)
                    elif sp.suffix.lower() == ".msg":
                        save_attachment_from_msg(sp, att_idx, dest)
                elif conn is not None and not getattr(conn, "oom_guarded", False):
                    conn.save_attachment_to(email_full, att_idx, dest)

            try:
                txt = extract_with_temp_cleanup(temp_dir=temp_dir, filename=fname, loader_fn=_loader, max_chars=8000)
            except Exception:
                txt = ""
            self.db.set_cached_attachment_text(cache_key, txt)
            self.db.update_attachment_extracted_text(int(email_full["id"]), att_idx, txt)
            if txt:
                collected.append(f"[{fname}]\n{txt}")

        return "\n\n".join(collected)

    def _analyze_email_row(
        self,
        email_id: int,
        settings: AppSettings,
        accounts: dict[int, dict[str, Any]],
        now_dt: datetime,
        http_client: httpx.Client | None = None,
    ) -> dict[str, Any] | None:
        em = self.db.get_email(email_id)
        if not em:
            return None
        acc = accounts.get(int(em["account_id"]))
        conn = self.get_connector_for_account(acc)

        if em["body_status"] == "preview_only" and conn is not None and not getattr(conn, "oom_guarded", False):
            detail = conn.fetch_full_detail(em, is_background=True)
            if detail.body_status == "hydrated":
                self._persist_hydrated_detail(email_id, detail, settings)
                em = self.db.get_email(email_id) or em

        att_texts = self._extract_attachments_text_for_email(em, conn)
        result = analyze_email(
            settings,
            {
                "subject": em.get("subject", ""),
                "sender_name": em.get("sender_name", ""),
                "sender_email": em.get("sender_email", ""),
                "direction": em.get("direction", "inbound"),
                "received_at": em.get("received_at", ""),
                "body_text": em.get("body_text") or em.get("preview_text") or "",
                "attachment_texts": att_texts,
            },
            client=http_client,
        )
        self.db.save_email_analysis(
            email_id=email_id,
            ai_status="analyzed",
            summary=result.summary,
            category=result.category,
            priority=result.priority,
            extracted_refs=result.extracted_po_or_refs,
            suggested_reply=result.suggested_reply,
            needs_user_reply=result.needs_user_reply,
            expects_their_reply=result.expects_their_reply,
        )

        em_rec_raw = str(em.get("received_at") or "")
        try:
            em_rec_dt = datetime.fromisoformat(em_rec_raw.replace("Z", "+00:00"))
            if em_rec_dt.tzinfo is None:
                em_rec_dt = em_rec_dt.replace(tzinfo=timezone.utc)
        except Exception:
            em_rec_dt = now_dt

        active_task_cutoff = now_dt - timedelta(days=max(14, int(settings.ai_scan_days or 7) * 2))
        is_eligible_recipient = (
            em.get("direction") != "inbound"
            or bool(em.get("is_direct_to_me"))
            or bool(settings.alert_on_cc)
        )
        is_already_replied = em.get("reply_state") in ("replied", "teammate_replied")

        if (
            not bool(em.get("user_handled"))
            and is_eligible_recipient
            and not is_already_replied
            and em_rec_dt >= active_task_cutoff
        ):
            for tspec in result.tasks:
                due_iso = tspec.due_at_iso
                remind_iso = due_iso
                if due_iso:
                    try:
                        due_parsed = datetime.fromisoformat(due_iso.replace("Z", "+00:00"))
                        if due_parsed.tzinfo is None:
                            due_parsed = due_parsed.replace(tzinfo=timezone.utc)
                        if due_parsed < em_rec_dt:
                            due_parsed = em_rec_dt + timedelta(hours=4)
                            due_iso = due_parsed.isoformat(timespec="seconds")
                        rem_dt = due_parsed - timedelta(minutes=max(0, int(tspec.remind_before_minutes)))
                        remind_iso = rem_dt.isoformat(timespec="seconds")
                    except Exception:
                        remind_iso = due_iso
                else:
                    remind_iso = (now_dt + timedelta(hours=2)).isoformat(timespec="seconds")

                self.db.upsert_auto_task(
                    email_id=email_id,
                    customer_id=em.get("customer_id"),
                    title=tspec.title,
                    task_type=tspec.task_type,
                    priority=tspec.priority,
                    due_at=due_iso,
                    remind_at=remind_iso,
                    description=tspec.evidence,
                    source=result.source,
                )

        return self.db.get_email(email_id)

    def ensure_local_backup_html_loaded(self, email_id: int) -> str:
        """Lazily decompress rich RTF-encapsulated HTML & heal garbled CP1258/ANSI fields from local .msg/.eml on click."""
        em = self.db.get_email(email_id)
        if not em:
            return ""
        existing_html = str(em.get("body_html") or "").strip()
        html_is_garbled = bool(existing_html and has_garbled_mail_text(existing_html, check_qmark=False))
        meta_is_garbled = bool(
            has_garbled_mail_text(str(em.get("subject") or ""))
            or has_garbled_mail_text(str(em.get("sender_name") or ""))
            or has_garbled_mail_text(str(em.get("preview_text") or ""))
            or has_garbled_mail_text(str(em.get("body_text") or ""))
        )
        if existing_html and not html_is_garbled and not meta_is_garbled:
            return existing_html
        if email_id in self._local_html_attempted:
            return existing_html
        self._local_html_attempted.add(email_id)
        try:
            raw_meta = json.loads(em.get("raw_meta_json") or "{}")
        except Exception:
            raw_meta = {}
        cand_paths = [str(raw_meta.get("source_path") or "")] + [str(p or "") for p in (raw_meta.get("backup_paths") or [])]
        if em.get("connector_type") == "file_import" and em.get("entry_id"):
            cand_paths.append(str(em["entry_id"]))

        for p_str in cand_paths:
            if not p_str:
                continue
            sp = Path(p_str)
            if not sp.is_file():
                continue
            try:
                if sp.suffix.lower() == ".msg":
                    det = parse_msg_file(sp, message_uid=str(em["message_uid"]), pre_sanitize_html=True, defer_rtf_html=False)
                elif sp.suffix.lower() == ".eml":
                    det = parse_eml_bytes(sp.read_bytes(), message_uid=str(em["message_uid"]), source_path=str(sp), pre_sanitize_html=True)
                else:
                    continue
                new_html = (det.body_html or "").strip() or existing_html
                with self.db._lock:
                    if new_html:
                        self.db._conn.execute(
                            """
                            INSERT INTO email_bodies(email_id, body_html)
                            VALUES (?, ?)
                            ON CONFLICT(email_id) DO UPDATE SET body_html = excluded.body_html
                            """,
                            (email_id, new_html),
                        )
                    if meta_is_garbled:
                        next_subj = det.header.subject or str(em.get("subject") or "")
                        next_sbase = normalize_subject_base(next_subj)
                        next_sname = det.header.sender_name or decode_rfc2047_robust(str(em.get("sender_name") or ""))
                        next_btxt = det.body_text or str(em.get("body_text") or "")
                        next_prev = next_btxt[:255] if next_btxt else str(em.get("preview_text") or "")
                        next_recips = json.dumps(
                            {"to": det.header.to_recipients, "cc": det.header.cc_recipients},
                            ensure_ascii=False,
                        )
                        next_sum = str(em.get("ai_summary") or "")
                        if not next_sum or has_garbled_mail_text(next_sum):
                            off_cfg = AppSettings(ai_provider="offline", ai_enabled=False)
                            next_sum = analyze_email(
                                off_cfg,
                                {
                                    "subject": next_subj,
                                    "sender_name": next_sname,
                                    "sender_email": str(em.get("sender_email") or ""),
                                    "direction": str(em.get("direction") or "inbound"),
                                    "body_text": next_btxt,
                                },
                            ).summary
                        self.db._conn.execute(
                            """
                            UPDATE emails
                            SET subject = ?, subject_base = ?, sender_name = ?, recipients_json = ?,
                                body_text = ?, preview_text = ?, ai_summary = ?
                            WHERE id = ?
                            """,
                            (
                                next_subj,
                                next_sbase,
                                next_sname,
                                next_recips,
                                next_btxt,
                                next_prev,
                                next_sum,
                                email_id,
                            ),
                        )
                        self.db._refresh_email_fts(email_id)
                    self.db._conn.commit()
                return new_html
            except Exception:
                continue
        return existing_html

    def repair_garbled_local_emails(self, batch_size: int = 150) -> dict[str, int]:
        """Repair garbled ANSI/CP1258/RFC2047 subjects, recipients, bodies, previews, summaries, and cached HTML across SQLite."""
        rconn = self.db._get_read_conn()
        rows = rconn.execute(
            """
            SELECT e.id, e.connector_type, e.entry_id, e.direction, e.sender_email,
                   e.subject, e.sender_name, e.recipients_json, e.preview_text,
                   e.body_text, e.ai_summary, e.raw_meta_json,
                   COALESCE(eb.body_html, '') AS cached_html
            FROM emails e
            LEFT JOIN email_bodies eb ON eb.email_id = e.id
            ORDER BY e.received_at DESC
            """
        ).fetchall()

        candidates: list[dict[str, Any]] = []
        for r in rows:
            subj = str(r["subject"] or "")
            sname = str(r["sender_name"] or "")
            rec_j = str(r["recipients_json"] or "")
            prev = str(r["preview_text"] or "")
            btxt = str(r["body_text"] or "")
            aisum = str(r["ai_summary"] or "")
            chtml = str(r["cached_html"] or "")
            bad_html = bool(chtml and has_garbled_mail_text(chtml, check_qmark=False))
            bad_meta = bool(
                has_garbled_mail_text(subj)
                or has_garbled_mail_text(sname)
                or has_garbled_mail_text(rec_j)
                or has_garbled_mail_text(prev)
                or has_garbled_mail_text(btxt)
                or has_garbled_mail_text(aisum)
            )
            if bad_html or bad_meta:
                candidates.append(
                    {
                        "id": int(r["id"]),
                        "connector_type": str(r["connector_type"] or ""),
                        "entry_id": str(r["entry_id"] or ""),
                        "direction": str(r["direction"] or "inbound"),
                        "sender_email": str(r["sender_email"] or ""),
                        "subject": subj,
                        "sender_name": sname,
                        "recipients_json": rec_j,
                        "preview_text": prev,
                        "body_text": btxt,
                        "ai_summary": aisum,
                        "raw_meta_json": str(r["raw_meta_json"] or "{}"),
                        "bad_html": bad_html,
                        "bad_meta": bad_meta,
                    }
                )

        if not candidates:
            self.db.set_meta("repaired_msg_encoding_v1", "1")
            return {"repaired_emails": 0, "cleared_html": 0}

        off_cfg = AppSettings(ai_provider="offline", ai_enabled=False)
        repaired_emails = 0
        cleared_html = 0
        first_batch_emitted = False

        for start in range(0, len(candidates), max(1, batch_size)):
            chunk = candidates[start : start + max(1, batch_size)]
            updates: list[tuple[Any, ...]] = []
            clear_html_ids: list[int] = []

            for it in chunk:
                eid = it["id"]
                try:
                    raw_meta = json.loads(it["raw_meta_json"])
                except Exception:
                    raw_meta = {}
                cand_paths = [str(raw_meta.get("source_path") or "")] + [
                    str(p or "") for p in (raw_meta.get("backup_paths") or [])
                ]
                if it["connector_type"] == "file_import" and it["entry_id"]:
                    cand_paths.append(it["entry_id"])

                local_msg_path: Path | None = None
                for p_str in cand_paths:
                    if p_str and Path(p_str).is_file():
                        local_msg_path = Path(p_str)
                        break

                if it["bad_html"] and local_msg_path is not None:
                    clear_html_ids.append(eid)

                if not it["bad_meta"]:
                    continue

                next_subj = repair_c1_cp1252_chars(decode_rfc2047_robust(it["subject"]))
                next_sname = repair_c1_cp1252_chars(decode_rfc2047_robust(it["sender_name"]))
                next_btxt = repair_c1_cp1252_chars(it["body_text"])
                try:
                    rec_obj = json.loads(it["recipients_json"] or '{"to":[],"cc":[]}')
                except Exception:
                    rec_obj = {"to": [], "cc": []}
                for bucket in ("to", "cc"):
                    for person in rec_obj.get(bucket) or []:
                        if person.get("name"):
                            person["name"] = repair_c1_cp1252_chars(decode_rfc2047_robust(str(person["name"])))

                if local_msg_path is not None and local_msg_path.suffix.lower() == ".msg":
                    try:
                        ext_info = extract_msg_unicode_repair_fast(local_msg_path, next_subj)
                        if ext_info.get("subject"):
                            next_subj = str(ext_info["subject"])
                        if ext_info.get("sender_name") and (
                            not next_sname or has_garbled_mail_text(next_sname)
                        ):
                            next_sname = str(ext_info["sender_name"])
                        _upgrade_recipient_names_from_transport(
                            rec_obj.get("to") or [], ext_info.get("transport_to") or []
                        )
                        _upgrade_recipient_names_from_transport(
                            rec_obj.get("cc") or [], ext_info.get("transport_cc") or []
                        )
                        if ext_info.get("body_text") and (
                            not next_btxt or has_garbled_mail_text(next_btxt)
                        ):
                            next_btxt = str(ext_info["body_text"])
                    except Exception:
                        pass
                elif local_msg_path is not None and local_msg_path.suffix.lower() == ".eml":
                    try:
                        edet = parse_eml_bytes(local_msg_path.read_bytes(), source_path=str(local_msg_path))
                        next_subj = edet.header.subject or next_subj
                        next_sname = edet.header.sender_name or next_sname
                        next_btxt = edet.body_text or next_btxt
                        rec_obj = {"to": edet.header.to_recipients, "cc": edet.header.cc_recipients}
                    except Exception:
                        pass

                next_prev = next_btxt[:255] if next_btxt else repair_c1_cp1252_chars(it["preview_text"])
                next_sum = repair_c1_cp1252_chars(it["ai_summary"])
                if next_btxt and (not next_sum or has_garbled_mail_text(next_sum)):
                    next_sum = analyze_email(
                        off_cfg,
                        {
                            "subject": next_subj,
                            "sender_name": next_sname,
                            "sender_email": it["sender_email"],
                            "direction": it["direction"],
                            "body_text": next_btxt,
                        },
                    ).summary
                next_recips_json = json.dumps(rec_obj, ensure_ascii=False)
                if (
                    next_subj != it["subject"]
                    or next_sname != it["sender_name"]
                    or next_recips_json != it["recipients_json"]
                    or next_btxt != it["body_text"]
                    or next_prev != it["preview_text"]
                    or next_sum != it["ai_summary"]
                ):
                    updates.append(
                        (
                            next_subj,
                            normalize_subject_base(next_subj),
                            next_sname,
                            next_recips_json,
                            next_btxt,
                            next_prev,
                            next_sum,
                            eid,
                        )
                    )

            if updates or clear_html_ids:
                with self.db._lock:
                    if clear_html_ids:
                        ph = ",".join("?" for _ in clear_html_ids)
                        self.db._conn.execute(f"DELETE FROM email_bodies WHERE email_id IN ({ph})", clear_html_ids)
                        for cid_clear in clear_html_ids:
                            self._local_html_attempted.discard(cid_clear)
                        cleared_html += len(clear_html_ids)
                    for upd in updates:
                        self.db._conn.execute(
                            """
                            UPDATE emails
                            SET subject = ?, subject_base = ?, sender_name = ?, recipients_json = ?,
                                body_text = ?, preview_text = ?, ai_summary = ?
                            WHERE id = ?
                            """,
                            upd,
                        )
                        self.db._refresh_email_fts(int(upd[-1]))
                        repaired_emails += 1
                    self.db._conn.commit()

                if not first_batch_emitted:
                    first_batch_emitted = True
                    self._emit("sync_completed", {"ok": True, "headers_synced": len(updates)})

        self.db.set_meta("repaired_msg_encoding_v1", "1")
        if repaired_emails > 0 or cleared_html > 0:
            self._emit("sync_completed", {"ok": True, "headers_synced": repaired_emails})
        return {"repaired_emails": repaired_emails, "cleared_html": cleared_html}

    def start_background_encoding_repair(self) -> None:
        if self.db.get_meta("repaired_msg_encoding_v1") == "1":
            return

        def _bg_worker() -> None:
            try:
                self.repair_garbled_local_emails(batch_size=150)
            except Exception:
                pass

        threading.Thread(target=_bg_worker, name="owa-encoding-repair", daemon=True).start()

    def heal_inline_cid_images(self, email_id: int) -> dict[str, Any] | None:
        """Resolve <img src='cid:...'> in already-hydrated emails into safe raster data URIs and cache in SQLite."""
        em = self.db.get_email(email_id)
        if not em:
            return None
        cur_html = str(em.get("body_html") or "")
        if not has_unresolved_cid_src(cur_html) or email_id in self._cid_heal_attempted:
            return em
        self._cid_heal_attempted.add(email_id)

        # Fast path: if an IMAP/imported email already has embedded data:image/ URIs, any leftover src='cid:...'
        # is an orphan image stripped from an older quoted reply — neutralize locally in 1ms without network re-fetch!
        if em.get("connector_type") in ("imap_direct", "file_import") and "data:image/" in cur_html:
            cleaned = neutralize_orphan_cid_sources(cur_html)
            if cleaned != cur_html:
                self.db.update_email_body_html(email_id, cleaned)
                return self.db.get_email(email_id)
            return em

        raw_meta = json.loads(em.get("raw_meta_json") or "{}")
        source_path = str(raw_meta.get("source_path") or "")

        try:
            if source_path and Path(source_path).is_file():
                sp = Path(source_path)
                if sp.suffix.lower() == ".eml":
                    reparsed = parse_eml_bytes(sp.read_bytes(), message_uid=str(em["message_uid"]), source_path=source_path)
                    if reparsed.body_html:
                        self.db.update_email_body_html(email_id, neutralize_orphan_cid_sources(reparsed.body_html))
                        return self.db.get_email(email_id)
                elif sp.suffix.lower() == ".msg":
                    reparsed = parse_msg_file(sp, message_uid=str(em["message_uid"]))
                    if reparsed.body_html:
                        self.db.update_email_body_html(email_id, neutralize_orphan_cid_sources(reparsed.body_html))
                        return self.db.get_email(email_id)

            acc = self.db.get_account(int(em["account_id"]))
            conn = self.get_connector_for_account(acc)
            if isinstance(conn, DirectImapConnector):
                raw_rfc822 = conn._fetch_raw_rfc822(str(em.get("folder_id") or "INBOX"), str(em.get("entry_id") or ""))
                reparsed = parse_eml_bytes(
                    raw_rfc822,
                    message_uid=str(em["message_uid"]),
                    connector_type="imap_direct",
                    store_id=str(em.get("store_id") or ""),
                    folder_id=str(em.get("folder_id") or "INBOX"),
                )
                if reparsed.body_html:
                    self.db.update_email_body_html(email_id, neutralize_orphan_cid_sources(reparsed.body_html))
                    return self.db.get_email(email_id)

            if conn is not None and not getattr(conn, "oom_guarded", False):
                temp_dir = self.data_dir / "temp_extract"
                temp_dir.mkdir(parents=True, exist_ok=True)
                img_entries: list[tuple[str, str, str, bytes]] = []
                for att in em.get("attachments") or []:
                    fname = str(att.get("filename") or "")
                    ext = str(att.get("ext") or Path(fname).suffix).lower()
                    fsize = int(att.get("size_bytes") or 0)
                    if ext not in _EXT_TO_RASTER_MIME or fsize > 5 * 1024 * 1024:
                        continue
                    tmp_file = temp_dir / f"cid_{email_id}_{att['att_index']}{ext}"
                    try:
                        conn.save_attachment_to(em, int(att["att_index"]), tmp_file)
                        if tmp_file.is_file():
                            img_entries.append(
                                (
                                    str(att.get("content_id") or ""),
                                    fname,
                                    _EXT_TO_RASTER_MIME[ext],
                                    tmp_file.read_bytes(),
                                )
                            )
                    finally:
                        tmp_file.unlink(missing_ok=True)
                replaced = cur_html
                if img_entries:
                    replaced = replace_cid_sources_in_html(cur_html, build_cid_data_uri_map(img_entries))
                replaced = neutralize_orphan_cid_sources(replaced)
                if replaced != cur_html:
                    self.db.update_email_body_html(email_id, replaced)
                    return self.db.get_email(email_id)
        except Exception:
            pass
        return em

    def hydrate_email_on_demand(self, email_id: int, force_com_prompt: bool = False) -> dict[str, Any] | None:
        em = self.db.get_email(email_id)
        if not em:
            return None
        if em["body_status"] == "hydrated":
            return em
        acc = self.db.get_account(int(em["account_id"]))
        conn = self.get_connector_for_account(acc)
        if conn is None:
            return em
        settings = load_settings(self.data_dir)
        if isinstance(conn, ClassicOutlookComConnector):
            if (conn.oom_guarded or settings.classic_com_no_popup_mode) and not force_com_prompt:
                conn.oom_guarded = True
                return em
            detail = conn.fetch_full_detail(em, is_background=False, force_com_prompt=force_com_prompt)
            if getattr(conn, "oom_guarded", False):
                self.enable_no_popup_mode()
        else:
            detail = conn.fetch_full_detail(em, is_background=False)
        if detail.body_status == "hydrated":
            self._persist_hydrated_detail(email_id, detail, settings)
        else:
            self.db.mark_email_body_status(email_id, detail.body_status)
        return self.db.get_email(email_id)

    def batch_analyze_emails(self, email_ids: list[int]) -> dict[str, Any]:
        settings = load_settings(self.data_dir)
        accounts = {int(a["id"]): a for a in self.db.list_accounts(only_enabled=False)}
        now = datetime.now(timezone.utc).astimezone()
        analyzed = 0
        for eid in email_ids:
            if self._analyze_email_row(int(eid), settings, accounts, now):
                analyzed += 1
        recompute_thread_states_and_sla_tasks(self.db, settings, now_dt=now)
        self._emit("counts_updated", self.db.get_dashboard_counts())
        return {"ok": True, "analyzed_count": analyzed}

    def import_uploaded_files(self, files: list[tuple[str, bytes]]) -> dict[str, Any]:
        settings = load_settings(self.data_dir)
        store_dir = self.data_dir / "imported_mails"
        store_dir.mkdir(parents=True, exist_ok=True)

        accounts = self.db.list_accounts(only_enabled=False)
        file_acc = next((a for a in accounts if a["connector_type"] == "file_import"), None)
        acc_id = (
            int(file_acc["id"])
            if file_acc
            else self.db.upsert_account("File Mail Nhập Cục Bộ", "file_import", "", {}, "")
        )

        imported_ids: list[int] = []
        now = datetime.now(timezone.utc).astimezone()

        for orig_name, raw_bytes in files:
            if not raw_bytes:
                continue
            ext = Path(orig_name or "mail.eml").suffix.lower()
            if ext not in {".eml", ".msg"}:
                continue
            sha = hashlib.sha1(raw_bytes).hexdigest()
            stored_path = store_dir / f"{sha}{ext}"
            stored_path.write_bytes(raw_bytes)

            if ext == ".eml":
                detail = parse_eml_bytes(raw_bytes, message_uid=f"file:{sha}", source_path=str(stored_path))
            else:
                detail = parse_msg_file(stored_path, message_uid=f"file:{sha}")

            ident = classify_participants_and_resolve_customer(
                db=self.db,
                sender_email=detail.header.sender_email,
                sender_name=detail.header.sender_name,
                to_list=detail.header.to_recipients,
                cc_list=detail.header.cc_recipients,
                subject=detail.header.subject,
                my_emails=settings.my_emails,
                internal_domains=settings.internal_domains,
            )
            tkey = normalize_thread_key(detail.header.subject, ident.customer_id)
            eid = self.db.upsert_email_header(
                account_id=acc_id,
                header=detail.header,
                customer_id=ident.customer_id,
                direction=ident.direction,
                is_direct_to_me=ident.is_direct_to_me,
                thread_key=tkey,
            )
            self.db.save_email_detail(
                email_id=eid,
                detail=detail,
                customer_id=ident.customer_id,
                direction=ident.direction,
                is_direct_to_me=ident.is_direct_to_me,
                thread_key=tkey,
            )
            self._analyze_email_row(eid, settings, {acc_id: self.db.get_account(acc_id) or {}}, now)
            imported_ids.append(eid)

        recompute_thread_states_and_sla_tasks(self.db, settings, now_dt=now)
        self._emit("counts_updated", self.db.get_dashboard_counts())
        return {"ok": True, "imported_count": len(imported_ids), "email_ids": imported_ids}

    @staticmethod
    def _parse_local_mail_file_worker(arg: tuple[str, bool] | str) -> dict[str, Any]:
        if isinstance(arg, tuple):
            path_str, defer_rtf = arg
        else:
            path_str, defer_rtf = (arg, False)
        candidate = Path(path_str)
        resolved_src = os.path.abspath(str(candidate))
        norm_src = os.path.normcase(resolved_src)
        ext = candidate.suffix.lower()
        raw_bytes = candidate.read_bytes()
        if not raw_bytes:
            return {"empty": True, "resolved_src": resolved_src, "norm_src": norm_src}
        sha = hashlib.sha1(raw_bytes).hexdigest()
        uid = f"localfile:{sha}"
        if ext == ".eml":
            detail = parse_eml_bytes(raw_bytes, message_uid=uid, source_path=resolved_src, pre_sanitize_html=True)
        else:
            detail = parse_msg_file(
                Path(resolved_src),
                message_uid=uid,
                pre_sanitize_html=True,
                defer_rtf_html=defer_rtf,
            )
            detail.header.entry_id = resolved_src
            detail.header.raw_meta["source_path"] = resolved_src
        return {
            "empty": False,
            "resolved_src": resolved_src,
            "norm_src": norm_src,
            "sha": sha,
            "uid": uid,
            "detail": detail,
            "clean_html": detail.body_html or "",
        }

    def _update_import_status(self, **kwargs: Any) -> None:
        self.import_status.update(kwargs)
        self._emit("import_progress", dict(self.import_status))

    def import_local_directory(
        self,
        folder_path: Path,
        max_files: int = 0,
        run_ai: bool = False,
        save_watch: bool = True,
        _inside_sync_cycle: bool = False,
    ) -> dict[str, Any]:
        """Recursively index .eml and .msg backup files stored anywhere inside folder_path without duplicating disk space."""
        root = Path(folder_path)
        if not root.is_dir():
            raise FileNotFoundError(f"Thư mục không tồn tại: {root}")

        resolved_root = str(root.resolve())
        settings = load_settings(self.data_dir)
        if save_watch:
            existing_resolved = {str(Path(p).resolve()) for p in (settings.watched_backup_dirs or []) if str(p).strip()}
            if resolved_root not in existing_resolved:
                settings.watched_backup_dirs.append(resolved_root)
                save_settings(self.data_dir, settings)

        offline_settings = load_settings(self.data_dir)
        if not run_ai:
            offline_settings.ai_provider = "offline"
            offline_settings.ai_enabled = False

        accounts = self.db.list_accounts(only_enabled=False)
        file_acc = next((a for a in accounts if a["connector_type"] == "file_import"), None)
        acc_id = (
            int(file_acc["id"])
            if file_acc
            else self.db.upsert_account("Kho Mail Lưu Trên Máy", "file_import", "", {}, "")
        )

        # Fast directory walk using os.walk (orders SENT files ahead of RECEIVED so owner auto-detection works on fresh profiles)
        sent_candidates: list[str] = []
        other_candidates: list[str] = []
        for dirpath, _dirnames, filenames in os.walk(resolved_root):
            dir_role, _ = detect_local_mail_folder_role(Path(dirpath) / "probe.msg")
            for fn in filenames:
                low_fn = fn.lower()
                if not (low_fn.endswith(".msg") or low_fn.endswith(".eml")):
                    continue
                full_p = os.path.join(dirpath, fn)
                if dir_role == "sent" or "_sent_" in low_fn or low_fn.startswith("sent_"):
                    sent_candidates.append(full_p)
                else:
                    other_candidates.append(full_p)

        all_candidates = sent_candidates + other_candidates
        if max_files and max_files > 0:
            all_candidates = all_candidates[:max_files]

        total_found = len(all_candidates)
        known_uids, known_paths, by_inet_id, by_envelope_key = self.db.list_existing_mail_dedup_index()

        to_process: list[str] = []
        skipped_existing = 0
        for p_str in all_candidates:
            norm_p = os.path.normcase(os.path.abspath(p_str))
            if norm_p in known_paths:
                skipped_existing += 1
            else:
                to_process.append(p_str)

        if not _inside_sync_cycle:
            self._update_import_status(
                is_importing=True,
                phase="importing" if to_process else "done",
                folder_path=resolved_root,
                total_files=total_found,
                scanned_files=skipped_existing,
                imported_count=0,
                deduplicated_count=0,
                skipped_existing=skipped_existing,
                progress_pct=100 if total_found == 0 or not to_process else int((skipped_existing * 100) / max(1, total_found)),
                message=(
                    f"Đang đồng bộ {len(to_process)} file mail mới từ {resolved_root}..."
                    if to_process
                    else f"Tất cả {total_found} file mail trong thư mục đã được đồng bộ sẵn."
                ),
                errors=[],
            )

        imported_ids: list[int] = []
        hydrated_ids: list[int] = []
        deduplicated_count = 0
        errors: list[str] = []
        now = datetime.now(timezone.utc).astimezone()
        active_task_cutoff = now - timedelta(days=max(14, int(settings.ai_scan_days or 7) * 2))

        active_my_emails = list(self.db.get_active_user_emails(settings.my_emails))
        active_internal_domains = list(settings.internal_domains or [])

        if to_process:
            from outlook_assistant.shared_rules import sync_shared_org_rules_with_db

            sync_shared_org_rules_with_db(self.db)
            cached_rules = self.db.list_customer_rules()
            cached_int_doms = self.db.list_internal_org_domains()
            batch_size = 200
            max_workers = min(8, max(1, (os.cpu_count() or 4)))

            defer_rtf_for_bulk = len(to_process) > 40
            try:
                with ThreadPoolExecutor(max_workers=max_workers) as pool:
                    for start_idx in range(0, len(to_process), batch_size):
                        chunk_paths = to_process[start_idx : start_idx + batch_size]
                        future_pairs = [
                            (p, pool.submit(self._parse_local_mail_file_worker, (p, defer_rtf_for_bulk)))
                            for p in chunk_paths
                        ]
                        parsed_items: list[dict[str, Any]] = []
                        for p_str, fut in future_pairs:
                            try:
                                res_item = fut.result()
                                if not res_item.get("empty"):
                                    parsed_items.append(res_item)
                            except Exception as exc:
                                errors.append(f"{Path(p_str).name}: {exc}")

                        # If profile had no my_emails configured yet, auto-infer owner email from SENT folder items
                        if not active_my_emails:
                            sent_sender_counts: dict[str, int] = {}
                            for pit in parsed_items:
                                det: RawMailDetail = pit["detail"]
                                if det.header.folder_id == "local_sent" and det.header.sender_email:
                                    sem = normalize_email(det.header.sender_email)
                                    if sem:
                                        sent_sender_counts[sem] = sent_sender_counts.get(sem, 0) + 1
                            if sent_sender_counts:
                                top_owner = max(sent_sender_counts.items(), key=lambda kv: kv[1])[0]
                                active_my_emails.append(top_owner)
                                owner_dom = extract_domain(top_owner)
                                if owner_dom and owner_dom not in PUBLIC_FREEMAIL_DOMAINS and owner_dom not in active_internal_domains:
                                    active_internal_domains.append(owner_dom)
                                if not settings.my_emails:
                                    settings.my_emails = list(active_my_emails)
                                    if not settings.internal_domains and active_internal_domains:
                                        settings.internal_domains = list(active_internal_domains)
                                    save_settings(self.data_dir, settings)
                                if sync_shared_org_rules_with_db(self.db) > 0:
                                    cached_rules = self.db.list_customer_rules()
                                    cached_int_doms = self.db.list_internal_org_domains()

                        batch_actions: list[dict[str, Any]] = []
                        recent_new_specs: list[tuple[int, RawMailDetail]] = []
                        prev_cust_cnt = len(cached_rules)

                        for pit in parsed_items:
                            uid = pit["uid"]
                            sha = pit["sha"]
                            resolved_src = pit["resolved_src"]
                            norm_src = pit["norm_src"]
                            det = pit["detail"]
                            clean_html = pit["clean_html"]
                            inet_id = (det.header.internet_msg_id or "").strip()
                            f_role = str(det.header.raw_meta.get("folder_role") or ("sent" if det.header.folder_id == "local_sent" else ""))

                            if uid in known_uids or f"file:{sha}" in known_uids:
                                skipped_existing += 1
                                known_paths.add(norm_src)
                                continue

                            env_key = (
                                (det.header.sender_email or "").strip().lower(),
                                normalize_subject_base(det.header.subject or ""),
                                normalize_iso_utc(det.header.received_at_iso)[:16],
                            )
                            matched_existing = by_inet_id.get(inet_id) if inet_id else None
                            if matched_existing is None and not inet_id and all(env_key):
                                matched_existing = by_envelope_key.get(env_key)

                            if matched_existing is not None:
                                ex_info = matched_existing
                                known_paths.add(norm_src)
                                if ex_info["body_status"] != "hydrated":
                                    ident = classify_participants_and_resolve_customer(
                                        db=self.db,
                                        sender_email=det.header.sender_email,
                                        sender_name=det.header.sender_name,
                                        to_list=det.header.to_recipients,
                                        cc_list=det.header.cc_recipients,
                                        subject=det.header.subject,
                                        my_emails=active_my_emails,
                                        internal_domains=active_internal_domains,
                                        folder_role=f_role,
                                        _preloaded_rules=cached_rules,
                                        _preloaded_internal_domains=cached_int_doms,
                                    )
                                    tkey = normalize_thread_key(det.header.subject, ident.customer_id)
                                    batch_actions.append(
                                        {
                                            "kind": "hydrate_existing",
                                            "email_id": ex_info["id"],
                                            "detail": det,
                                            "clean_html": clean_html,
                                            "source_path": resolved_src,
                                            "ident": ident,
                                            "thread_key": tkey,
                                        }
                                    )
                                    ex_info["body_status"] = "hydrated"
                                    deduplicated_count += 1
                                else:
                                    batch_actions.append(
                                        {
                                            "kind": "link_path",
                                            "email_id": ex_info["id"],
                                            "source_path": resolved_src,
                                        }
                                    )
                                    skipped_existing += 1
                                continue

                            ident = classify_participants_and_resolve_customer(
                                db=self.db,
                                sender_email=det.header.sender_email,
                                sender_name=det.header.sender_name,
                                to_list=det.header.to_recipients,
                                cc_list=det.header.cc_recipients,
                                subject=det.header.subject,
                                my_emails=active_my_emails,
                                internal_domains=active_internal_domains,
                                folder_role=f_role,
                                _preloaded_rules=cached_rules,
                                _preloaded_internal_domains=cached_int_doms,
                            )
                            # Refresh cached rules if auto-customer creation added a new domain/email rule
                            with self.db._lock:
                                cur_rule_cnt = self.db._conn.execute("SELECT COUNT(*) FROM customer_rules").fetchone()[0]
                            if cur_rule_cnt != prev_cust_cnt:
                                cached_rules = self.db.list_customer_rules()
                                prev_cust_cnt = cur_rule_cnt

                            tkey = normalize_thread_key(det.header.subject, ident.customer_id)
                            att_names_hint = " ".join(a.filename for a in det.attachments if not a.is_inline_noise)
                            analysis = analyze_email(
                                offline_settings,
                                {
                                    "subject": det.header.subject,
                                    "sender_name": det.header.sender_name,
                                    "sender_email": det.header.sender_email,
                                    "direction": ident.direction,
                                    "received_at": det.header.received_at_iso,
                                    "body_text": det.body_text or det.header.preview_text or "",
                                    "attachment_texts": att_names_hint,
                                },
                            )
                            batch_actions.append(
                                {
                                    "kind": "insert_new",
                                    "detail": det,
                                    "clean_html": clean_html,
                                    "ident": ident,
                                    "thread_key": tkey,
                                    "analysis": analysis,
                                }
                            )
                            known_uids.add(uid)
                            known_paths.add(norm_src)
                            if inet_id:
                                by_inet_id[inet_id] = {
                                    "id": 0,
                                    "connector_type": "file_import",
                                    "body_status": "hydrated",
                                    "manual_lock": 0,
                                }
                            if all(env_key) and env_key not in by_envelope_key:
                                by_envelope_key[env_key] = {
                                    "id": 0,
                                    "connector_type": "file_import",
                                    "body_status": "hydrated",
                                    "manual_lock": 0,
                                }
                            recent_new_specs.append((len(batch_actions) - 1, det))

                        persisted = self.db.bulk_persist_local_import_batch(acc_id, batch_actions)
                        new_eids = persisted["inserted_ids"]
                        hyd_eids = persisted["hydrated_ids"]
                        imported_ids.extend(new_eids)
                        hydrated_ids.extend(hyd_eids)

                        # Extract full attachment texts / active tasks synchronously only for explicit AI runs or small imports (<= 40 files)
                        if run_ai or len(to_process) <= 40:
                            acc_map = {acc_id: self.db.get_account(acc_id) or {}}
                            for eid in new_eids:
                                em_row = self.db.get_email(eid)
                                if em_row and (run_ai or em_row.get("has_attachments")):
                                    self._analyze_email_row(eid, offline_settings, acc_map, now)

                        done_so_far = skipped_existing + len(imported_ids) + deduplicated_count + len(errors)
                        if not _inside_sync_cycle:
                            pct = min(99, int((done_so_far * 100) / max(1, total_found)))
                            self._update_import_status(
                                is_importing=True,
                                phase="importing",
                                scanned_files=min(total_found, done_so_far),
                                imported_count=len(imported_ids),
                                deduplicated_count=deduplicated_count,
                                skipped_existing=skipped_existing,
                                progress_pct=pct,
                                message=f"Đang đồng bộ {min(total_found, done_so_far)} / {total_found} file mail (mới: {len(imported_ids)})...",
                                errors=errors[:20],
                            )
            except Exception as exc:
                if not _inside_sync_cycle:
                    self._update_import_status(
                        is_importing=False,
                        phase="error",
                        message=f"Lỗi đồng bộ thư mục: {exc}",
                        errors=(errors + [str(exc)])[:20],
                    )
                raise

        if imported_ids or hydrated_ids:
            recompute_thread_states_and_sla_tasks(self.db, settings, now_dt=now)
            self.db.harvest_contacts_from_emails(active_my_emails)
            self._emit("counts_updated", self.db.get_dashboard_counts())

        if not _inside_sync_cycle:
            if max_files == 0:
                watched_resolved = {
                    os.path.normcase(str(Path(p).resolve()))
                    for p in (settings.watched_backup_dirs or [])
                    if str(p).strip() and Path(p).is_dir()
                }
                if not watched_resolved or watched_resolved == {os.path.normcase(resolved_root)}:
                    self.db.set_meta(self.LOCAL_BACKUP_LAST_SCAN_DATE_META, now.strftime("%Y-%m-%d"))
                    self.db.set_meta(self.LOCAL_BACKUP_LAST_SCAN_AT_META, now.isoformat(timespec="seconds"))
            self._update_import_status(
                is_importing=False,
                phase="done",
                folder_path=resolved_root,
                total_files=total_found,
                scanned_files=total_found,
                imported_count=len(imported_ids),
                deduplicated_count=deduplicated_count,
                skipped_existing=skipped_existing,
                progress_pct=100,
                message=(
                    f"Hoàn tất! Đã quét {total_found} file → đồng bộ mới {len(imported_ids)} mail"
                    + (f", ghép nội dung {deduplicated_count} mail" if deduplicated_count else "")
                    + (f" ({skipped_existing} mail đã có sẵn)." if skipped_existing else ".")
                ),
                errors=errors[:20],
            )

        return {
            "ok": True,
            "folder_path": resolved_root,
            "scanned_files": total_found,
            "imported_count": len(imported_ids),
            "deduplicated_count": deduplicated_count,
            "skipped_existing": skipped_existing,
            "errors": errors[:20],
        }

    def manual_download_attachments(
        self,
        attachment_ids: list[int],
        target_dir: Path,
        organize_by_customer: bool = True,
        hide_noise: bool = False,
    ) -> BatchExportReport:
        rows = self.db.get_attachments_by_ids(attachment_ids)
        saved: list[str] = []
        skipped: list[str] = []
        errors: list[str] = []
        accounts = {int(a["id"]): a for a in self.db.list_accounts(only_enabled=False)}

        for r in rows:
            if hide_noise and r.get("is_inline_noise"):
                skipped.append(str(r["filename"]))
                continue
            sub_dir = target_dir
            if organize_by_customer:
                cust_folder = sanitize_windows_filename(str(r.get("customer_name") or "Chung"), fallback="Chung")
                sub_dir = target_dir / cust_folder

            dest_path = resolve_collision_safe_path(sub_dir, str(r["filename"]))
            raw_meta = json.loads(r.get("raw_meta_json") or "{}")
            source_path = raw_meta.get("source_path", "")

            try:
                if source_path and Path(source_path).is_file():
                    sp = Path(source_path)
                    if sp.suffix.lower() == ".eml":
                        save_attachment_from_eml(sp, int(r["att_index"]), dest_path)
                    elif sp.suffix.lower() == ".msg":
                        save_attachment_from_msg(sp, int(r["att_index"]), dest_path)
                else:
                    conn = self.get_connector_for_account(accounts.get(int(r["account_id"])))
                    if conn is None:
                        raise RuntimeError("Không tìm thấy kết nối gốc để tải file đính kèm.")
                    conn.save_attachment_to(r, int(r["att_index"]), dest_path)
                saved.append(str(dest_path))
            except Exception as exc:
                errors.append(f"{r.get('filename')}: {exc}")

        return BatchExportReport(
            ok=len(errors) == 0 or len(saved) > 0,
            saved_files=saved,
            skipped_items=skipped,
            errors=errors,
            target_dir=str(target_dir),
        )

    def load_attachment_bytes(self, attachment_id: int) -> tuple[dict[str, Any], bytes]:
        rows = self.db.get_attachments_by_ids([attachment_id])
        if not rows:
            raise FileNotFoundError("Không tìm thấy tệp đính kèm.")
        r = rows[0]
        fname = str(r.get("filename") or "attachment.bin")
        ext = Path(fname).suffix.lower() or str(r.get("ext") or "").lower()
        temp_dir = self.data_dir / "temp_extract"
        temp_dir.mkdir(parents=True, exist_ok=True)
        tmp_dest = resolve_collision_safe_path(temp_dir, f"preview_{attachment_id}_{sanitize_windows_filename(fname)}")

        raw_meta = json.loads(r.get("raw_meta_json") or "{}")
        source_path = str(raw_meta.get("source_path") or "")
        accounts = {int(a["id"]): a for a in self.db.list_accounts(only_enabled=False)}

        try:
            if source_path and Path(source_path).is_file():
                sp = Path(source_path)
                if sp.suffix.lower() == ".eml":
                    save_attachment_from_eml(sp, int(r["att_index"]), tmp_dest)
                elif sp.suffix.lower() == ".msg":
                    save_attachment_from_msg(sp, int(r["att_index"]), tmp_dest)
                else:
                    raise RuntimeError("Định dạng tệp nguồn không hỗ trợ.")
            else:
                conn = self.get_connector_for_account(accounts.get(int(r["account_id"])))
                if conn is None:
                    raise RuntimeError("Không tìm thấy kết nối hộp thư để đọc tệp đính kèm.")
                conn.save_attachment_to(r, int(r["att_index"]), tmp_dest)

            if not tmp_dest.is_file():
                raise FileNotFoundError("Không thể trích xuất dữ liệu tệp đính kèm.")

            if ext in SUPPORTED_DOC_EXTS and not str(r.get("extracted_text") or "").strip():
                from outlook_assistant.attachment_reader import extract_text_from_file

                extracted = extract_text_from_file(tmp_dest, max_chars=8000)
                if extracted:
                    self.db.update_attachment_extracted_text(int(r["email_id"]), int(r["att_index"]), extracted)
                    r["extracted_text"] = extracted

            return (r, tmp_dest.read_bytes())
        finally:
            tmp_dest.unlink(missing_ok=True)

    def manual_export_emails(
        self,
        email_ids: list[int],
        fmt: str,
        target_dir: Path,
        organize_by_customer: bool = False,
    ) -> BatchExportReport:
        fmt_low = fmt.strip().lower().lstrip(".")
        if fmt_low not in {"eml", "msg", "html", "xlsx"}:
            return BatchExportReport(
                ok=False,
                errors=[f"Định dạng xuất không hợp lệ: {fmt}"],
                target_dir=str(target_dir),
            )
        target_dir.mkdir(parents=True, exist_ok=True)
        email_rows = [e for eid in email_ids if (e := self.db.get_email(int(eid))) is not None]
        if not email_rows:
            return BatchExportReport(ok=False, errors=["Chưa chọn email nào để xuất."], target_dir=str(target_dir))

        if fmt_low == "xlsx":
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            out_xlsx = resolve_collision_safe_path(target_dir, f"Bao_Cao_Email_Cong_Viec_{stamp}.xlsx")
            tasks = self.db.list_tasks(status_filter="all", limit=500)
            batch_export_emails_to_xlsx(email_rows, out_xlsx, task_rows=tasks)
            return BatchExportReport(ok=True, saved_files=[str(out_xlsx)], target_dir=str(target_dir))

        accounts = {int(a["id"]): a for a in self.db.list_accounts(only_enabled=False)}
        saved: list[str] = []
        errors: list[str] = []
        env_info = detect_outlook_environment()

        for em in email_rows:
            if em["body_status"] == "preview_only":
                em = self.hydrate_email_on_demand(int(em["id"])) or em

            sub_dir = target_dir
            if organize_by_customer:
                cust_folder = sanitize_windows_filename(str(em.get("customer_name") or "Chung"), fallback="Chung")
                sub_dir = target_dir / cust_folder

            rec_prefix = str(em.get("received_at") or "")[:10].replace(":", "-")
            subj_part = sanitize_windows_filename(str(em.get("subject") or "Email")[:75], fallback="Email")
            fname = f"{rec_prefix}_{subj_part}.{fmt_low}" if rec_prefix else f"{subj_part}.{fmt_low}"
            dest_path = resolve_collision_safe_path(sub_dir, fname)

            raw_meta = json.loads(em.get("raw_meta_json") or "{}")
            source_path = raw_meta.get("source_path", "")

            try:
                conn = self.get_connector_for_account(accounts.get(int(em["account_id"])))
                if fmt_low == "html":
                    dest_path.write_text(build_html_export_from_record(em), encoding="utf-8")
                elif fmt_low == "msg":
                    if conn is not None and em.get("connector_type") == "classic_com":
                        conn.export_message_to(em, "msg", dest_path)
                    elif source_path and Path(source_path).suffix.lower() == ".msg":
                        dest_path.write_bytes(Path(source_path).read_bytes())
                    elif not env_info.get("classic_outlook_installed"):
                        raise ValueError("Máy không có Outlook Classic để xuất .msg — vui lòng chọn chuẩn .eml.")
                    else:
                        raise ValueError("Email này không thuộc kho Outlook Classic COM — vui lòng xuất định dạng .eml.")
                else:  # eml
                    if source_path and Path(source_path).suffix.lower() == ".eml" and Path(source_path).is_file():
                        dest_path.write_bytes(Path(source_path).read_bytes())
                    elif conn is not None:
                        conn.export_message_to(em, "eml", dest_path)
                    else:
                        dest_path.write_bytes(build_eml_bytes_from_record(em))
                saved.append(str(dest_path))
            except Exception as exc:
                errors.append(f"{em.get('subject', 'Email')[:40]}: {exc}")

        return BatchExportReport(
            ok=len(saved) > 0,
            saved_files=saved,
            errors=errors,
            target_dir=str(target_dir),
        )
