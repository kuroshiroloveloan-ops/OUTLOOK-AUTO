from __future__ import annotations

import asyncio
from dataclasses import asdict, fields
from datetime import datetime, timezone
import json
import os
from pathlib import Path
import queue
import re
import threading
from typing import Any, Callable
from urllib.parse import urlparse

from fastapi import FastAPI, File, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse, Response, StreamingResponse
from fastapi.staticfiles import StaticFiles

from outlook_assistant.analyzer import detect_best_gemini_model
from outlook_assistant.config import AppSettings, load_settings, save_settings
from outlook_assistant.connectors.base import detect_outlook_environment, open_file_or_url_on_windows
from outlook_assistant.connectors.classic_com import ClassicOutlookComConnector
from outlook_assistant.connectors.file_importer import has_garbled_mail_text, has_unresolved_cid_src
from outlook_assistant.connectors.graph_oauth import (
    GraphOAuthConnector,
    exchange_microsoft_device_code,
    start_microsoft_device_code_flow,
)
from outlook_assistant.connectors.imap_direct import DirectImapConnector, discover_imap_settings
from outlook_assistant.customer_resolver import merge_customers, reapply_all_classification_rules
from outlook_assistant.db import Database
from outlook_assistant.exporters import build_ics_calendar_file
from outlook_assistant.followup_tracker import recompute_thread_states_and_sla_tasks
from outlook_assistant.mail_sender import (
    discover_smtp_settings,
    send_email_from_app,
    sync_outlook_contacts_and_quicksteps,
)
from outlook_assistant.scheduler import ReminderScheduler, compute_snooze_until
from outlook_assistant.shared_rules import sync_shared_org_rules_with_db, try_auto_export_repo_shared_rules
from outlook_assistant.sync_service import SyncService
from outlook_assistant.updater import AppUpdater
from outlook_assistant.version import APP_VERSION, GITHUB_REPO


class EventBus:
    def __init__(self) -> None:
        self._lock = threading.Lock()
        self._subscribers: list[queue.Queue[str]] = []

    def publish(self, event_name: str, payload: dict[str, Any]) -> None:
        msg = f"event: {event_name}\ndata: {json.dumps(payload, ensure_ascii=False)}\n\n"
        with self._lock:
            dead: list[queue.Queue[str]] = []
            for q in self._subscribers:
                try:
                    q.put_nowait(msg)
                except queue.Full:
                    dead.append(q)
            for d in dead:
                self._subscribers.remove(d)

    def subscribe(self) -> queue.Queue[str]:
        q: queue.Queue[str] = queue.Queue(maxsize=100)
        with self._lock:
            self._subscribers.append(q)
        return q

    def unsubscribe(self, q: queue.Queue[str]) -> None:
        with self._lock:
            if q in self._subscribers:
                self._subscribers.remove(q)


def create_app(
    data_dir: Path,
    static_dir: Path | None = None,
    pick_folder_fn: Callable[[str], str] | None = None,
    pick_pst_fn: Callable[[str], str] | None = None,
    show_popup_fn: Callable[[list[dict[str, Any]]], None] | None = None,
    focus_main_fn: Callable[[int | None], None] | None = None,
    quit_app_fn: Callable[[], None] | None = None,
    host_pid: int = 0,
    start_background_scheduler: bool = False,
) -> FastAPI:
    data_dir = Path(data_dir)
    data_dir.mkdir(parents=True, exist_ok=True)
    resolved_static = static_dir or (Path(__file__).resolve().parent / "static")
    resolved_static.mkdir(parents=True, exist_ok=True)

    db = Database(data_dir / "assistant.db")
    s_boot = load_settings(data_dir)
    unlocked_shared = sync_shared_org_rules_with_db(db)
    if db.get_meta("reapplied_ext_priority_v2") != "1" or unlocked_shared > 0:
        reapply_all_classification_rules(db, s_boot.my_emails, s_boot.internal_domains)
        recompute_thread_states_and_sla_tasks(db, s_boot)
        db.set_meta("reapplied_ext_priority_v2", "1")

    bus = EventBus()

    sync_service = SyncService(
        data_dir=data_dir,
        db=db,
        event_emitter=bus.publish,
    )

    def _on_due(items: list[dict[str, Any]]) -> None:
        bus.publish("reminder_due", {"items": items})
        if show_popup_fn is not None:
            try:
                show_popup_fn(items)
            except Exception:
                pass

    scheduler = ReminderScheduler(
        data_dir=data_dir,
        db=db,
        on_due_reminders=_on_due,
        on_periodic_sync=lambda: threading.Thread(target=sync_service.run_periodic_sync_tick, daemon=True).start(),
    )

    app = FastAPI(title="Outlook Work Assistant API", version=APP_VERSION)
    is_portable_env = os.environ.get("OWA_IS_PORTABLE") == "1"
    host_exe_env = os.environ.get("OWA_HOST_EXE", "").strip()
    portable_exe_p = Path(host_exe_env) if (is_portable_env and host_exe_env) else None
    updater = AppUpdater(
        current_version=APP_VERSION,
        repo=os.environ.get("OWA_UPDATE_REPO", GITHUB_REPO),
        electron_pid=host_pid,
        backend_pid=os.getpid(),
        is_portable=is_portable_env,
        portable_exe_path=portable_exe_p,
        quit_app_fn=quit_app_fn,
        event_emitter=bus.publish,
    )
    app.state.db = db
    app.state.sync_service = sync_service
    app.state.scheduler = scheduler
    app.state.updater = updater
    app.state.event_bus = bus
    app.state.data_dir = data_dir

    _ALLOWED_LOCAL_HOSTS = {"127.0.0.1", "localhost", "testserver"}

    @app.middleware("http")
    async def _loopback_csrf_guard(request: Request, call_next):
        if request.method in {"POST", "PUT", "DELETE", "PATCH"}:
            if request.headers.get("sec-fetch-site", "").lower() == "cross-site":
                return JSONResponse({"ok": False, "error": "Blocked cross-site request"}, status_code=403)
            origin = request.headers.get("origin", "").strip()
            if origin:
                parsed_host = (urlparse(origin).hostname or "").lower()
                if parsed_host not in _ALLOWED_LOCAL_HOSTS:
                    return JSONResponse({"ok": False, "error": "Blocked untrusted Origin"}, status_code=403)
            referer = request.headers.get("referer", "").strip()
            if referer and not origin:
                ref_host = (urlparse(referer).hostname or "").lower()
                if ref_host and ref_host not in _ALLOWED_LOCAL_HOSTS:
                    return JSONResponse({"ok": False, "error": "Blocked untrusted Referer"}, status_code=403)
        response = await call_next(request)
        req_path = request.url.path
        if req_path in {"/", "/popup"} or req_path.startswith("/static/"):
            response.headers["Cache-Control"] = "no-cache, no-store, must-revalidate"
            response.headers["Pragma"] = "no-cache"
            response.headers["Expires"] = "0"
        return response

    if start_background_scheduler:
        scheduler.start()
        sync_service.start_background_encoding_repair()

    app.mount("/static", StaticFiles(directory=str(resolved_static)), name="static")

    @app.get("/", response_class=HTMLResponse)
    def serve_index() -> Any:
        idx = resolved_static / "index.html"
        if idx.is_file():
            return FileResponse(str(idx))
        return HTMLResponse("<!doctype html><html><body><h1>Outlook Work Assistant</h1></body></html>")

    @app.get("/popup", response_class=HTMLResponse)
    def serve_popup() -> Any:
        pop = resolved_static / "popup.html"
        if pop.is_file():
            return FileResponse(str(pop))
        return HTMLResponse("<!doctype html><html><body><h1>Nhắc việc</h1></body></html>")

    @app.get("/api/health")
    def api_health() -> dict[str, Any]:
        settings = load_settings(data_dir)
        enabled_accs = db.list_accounts(only_enabled=True)
        has_active_classic = any(a.get("connector_type") == "classic_com" for a in enabled_accs)
        return {
            "ok": True,
            "app_version": APP_VERSION,
            "onboarding_completed": settings.onboarding_completed,
            "is_syncing": sync_service.is_syncing,
            "last_sync_at": sync_service.last_sync_at,
            "oom_guarded": bool(has_active_classic and (sync_service.oom_guarded or settings.classic_com_no_popup_mode)),
            "classic_com_no_popup_mode": settings.classic_com_no_popup_mode,
            "settings": {
                "minimize_to_tray_on_close": settings.minimize_to_tray_on_close,
            },
            "active_connectors": [a.get("connector_type") for a in enabled_accs],
            "counts": db.get_dashboard_counts(),
        }

    @app.get("/api/environment")
    def api_environment() -> dict[str, Any]:
        env_info = detect_outlook_environment()
        settings = load_settings(data_dir)
        accounts = db.list_accounts(only_enabled=False)
        safe_accounts = [{k: v for k, v in a.items() if k != "secret"} for a in accounts]
        return {
            "ok": True,
            "environment": env_info,
            "onboarding_completed": settings.onboarding_completed,
            "accounts": safe_accounts,
            "monitored_folders": db.list_monitored_folders(only_enabled=False),
        }

    @app.get("/api/events")
    async def api_events() -> StreamingResponse:
        q = bus.subscribe()

        async def _gen():
            try:
                yield f"event: connected\ndata: {json.dumps({'ok': True})}\n\n"
                while True:
                    try:
                        msg = await asyncio.to_thread(q.get, True, 20.0)
                        yield msg
                    except queue.Empty:
                        yield ": keep-alive\n\n"
            finally:
                bus.unsubscribe(q)

        return StreamingResponse(_gen(), media_type="text/event-stream")

    # ---------------- Onboarding & Connector Probing ----------------
    def _build_temp_connector(payload: dict[str, Any]):
        ctype = str(payload.get("connector_type") or "classic_com")
        if ctype == "classic_com":
            return ClassicOutlookComConnector()
        if ctype == "imap_direct":
            return DirectImapConnector(
                host=str(payload.get("host") or ""),
                email_address=str(payload.get("email_address") or ""),
                password=str(payload.get("password") or ""),
                port=int(payload.get("port") or 993),
                use_ssl=bool(payload.get("use_ssl", True)),
            )
        if ctype == "graph_oauth":
            return GraphOAuthConnector(
                client_id=str(payload.get("client_id") or ""),
                token_bundle_json=str(payload.get("token_bundle") or ""),
                tenant=str(payload.get("tenant") or "common"),
            )
        return None

    @app.post("/api/connectors/discover-imap")
    def api_discover_imap(payload: dict[str, Any] | None = None) -> dict[str, Any]:
        body = payload or {}
        settings = load_settings(data_dir)
        hint = str(body.get("email_address") or "").strip().lower()
        if not hint and settings.my_emails:
            hint = settings.my_emails[0]
        return discover_imap_settings(hint)

    @app.post("/api/connectors/enable-no-popup-mode")
    def api_enable_no_popup_mode() -> dict[str, Any]:
        sync_service.enable_no_popup_mode()
        return {"ok": True, "oom_guarded": True, "classic_com_no_popup_mode": True}
    @app.post("/api/connectors/test")
    def api_test_connector(payload: dict[str, Any]) -> dict[str, Any]:
        ctype = str(payload.get("connector_type") or "classic_com")
        if ctype == "file_import":
            return {
                "ok": True,
                "connector_type": "file_import",
                "message": "Chế độ nhập file .eml / .msg sẵn sàng.",
                "detected_emails": [],
                "detected_domains": [],
            }
        conn = _build_temp_connector(payload)
        if conn is None:
            raise HTTPException(400, "Loại kết nối không hợp lệ.")
        st = conn.test_connection()
        return asdict(st)

    @app.post("/api/connectors/folders")
    def api_discover_folders(payload: dict[str, Any]) -> dict[str, Any]:
        acc_id = payload.get("account_id")
        if acc_id is not None:
            acc = db.get_account(int(acc_id))
            conn = sync_service.get_connector_for_account(acc)
        else:
            conn = _build_temp_connector(payload)
        if conn is None:
            return {"ok": True, "folders": []}
        try:
            folders = [asdict(f) for f in conn.list_mail_folders()]
            return {"ok": True, "folders": folders}
        except Exception as exc:
            return {"ok": False, "error": str(exc), "folders": []}

    @app.post("/api/connectors/graph/device-code")
    def api_graph_device_code(payload: dict[str, Any]) -> dict[str, Any]:
        cid = str(payload.get("client_id") or "").strip()
        if not cid:
            raise HTTPException(400, "Vui lòng nhập Entra Public Client ID.")
        return start_microsoft_device_code_flow(cid, str(payload.get("tenant") or "common"))

    @app.post("/api/connectors/graph/poll-token")
    def api_graph_poll_token(payload: dict[str, Any]) -> dict[str, Any]:
        cid = str(payload.get("client_id") or "").strip()
        dcode = str(payload.get("device_code") or "").strip()
        res = exchange_microsoft_device_code(cid, dcode, str(payload.get("tenant") or "common"))
        return res

    @app.post("/api/onboarding/complete")
    def api_complete_onboarding(payload: dict[str, Any]) -> dict[str, Any]:
        settings = load_settings(data_dir)
        ctype = str(payload.get("connector_type") or "classic_com")
        acc_name = str(payload.get("account_name") or ("Outlook Classic" if ctype == "classic_com" else "Hộp thư công việc"))
        email_addr = str(payload.get("email_address") or "").strip().lower()

        cfg: dict[str, Any] = {}
        secret = ""
        if ctype == "imap_direct":
            cfg = {
                "host": str(payload.get("host") or "").strip(),
                "port": int(payload.get("port") or 993),
                "use_ssl": bool(payload.get("use_ssl", True)),
            }
            secret = str(payload.get("password") or "")
        elif ctype == "graph_oauth":
            cfg = {
                "client_id": str(payload.get("client_id") or "").strip(),
                "tenant": str(payload.get("tenant") or "common").strip(),
            }
            secret = str(payload.get("token_bundle") or "")

        acc_id = db.upsert_account(
            account_name=acc_name,
            connector_type=ctype,
            email_address=email_addr,
            config=cfg,
            secret=secret,
        )

        selected_folders = list(payload.get("selected_folders") or [])
        my_emails_in = [str(e).strip().lower() for e in (payload.get("my_emails") or []) if str(e).strip()]
        internal_doms_in = [
            str(d).strip().lower().lstrip("@") for d in (payload.get("internal_domains") or []) if str(d).strip()
        ]

        if ctype in {"classic_com", "imap_direct", "graph_oauth"} and not selected_folders:
            temp_conn = _build_temp_connector(payload)
            if temp_conn is not None:
                if not my_emails_in and hasattr(temp_conn, "test_connection"):
                    try:
                        st = temp_conn.test_connection()
                        if st.ok:
                            my_emails_in = list(st.detected_emails or [])
                            if not internal_doms_in:
                                internal_doms_in = list(st.detected_domains or [])
                    except Exception:
                        pass
                try:
                    discovered = temp_conn.list_mail_folders()
                    selected_folders = [
                        asdict(f) for f in discovered if f.folder_role in {"inbox", "sent"}
                    ]
                except Exception:
                    selected_folders = []

        if selected_folders:
            db.replace_monitored_folders(acc_id, ctype, selected_folders)

        if ctype in {"imap_direct", "graph_oauth"}:
            db.disable_accounts_by_type("classic_com", except_account_id=acc_id)
            settings.classic_com_no_popup_mode = False
            sync_service._classic_com.reset_circuit_breaker()

        settings.my_emails = my_emails_in
        if email_addr and email_addr not in settings.my_emails:
            settings.my_emails.append(email_addr)
        settings.internal_domains = internal_doms_in

        if "ai_provider" in payload:
            settings.ai_provider = str(payload["ai_provider"])
            settings.ai_enabled = settings.ai_provider != "offline"
        if payload.get("ai_api_key"):
            settings.ai_api_key = str(payload["ai_api_key"]).strip()
        if payload.get("ai_base_url"):
            settings.ai_base_url = str(payload["ai_base_url"]).strip()
        if payload.get("ai_model"):
            settings.ai_model = str(payload["ai_model"]).strip()

        settings.onboarding_completed = True
        save_settings(data_dir, settings)

        if payload.get("run_initial_sync", False):
            threading.Thread(target=sync_service.run_sync_cycle, daemon=True).start()

        return {"ok": True, "account_id": acc_id}

    # ---------------- Settings & AI Discovery ----------------
    @app.get("/api/settings")
    def api_get_settings() -> dict[str, Any]:
        settings = load_settings(data_dir)
        d = asdict(settings)
        d.pop("ai_api_key", None)
        d["masked_api_key"] = settings.masked_api_key()
        d["has_effective_api_key"] = bool(settings.effective_ai_api_key())
        d["active_user_emails"] = db.get_active_user_emails(settings.my_emails)
        return {"ok": True, "settings": d}

    _SETTINGS_MUTABLE_FIELDS = {f.name for f in fields(AppSettings)} - {"ai_api_key"}

    @app.put("/api/settings")
    def api_update_settings(payload: dict[str, Any]) -> dict[str, Any]:
        settings = load_settings(data_dir)
        for key, val in payload.items():
            if key == "ai_api_key":
                if str(val).strip():
                    settings.ai_api_key = str(val).strip()
                elif payload.get("clear_api_key"):
                    settings.ai_api_key = ""
            elif key in _SETTINGS_MUTABLE_FIELDS:
                setattr(settings, key, val)

        settings.detail_hydration_days = max(1, int(settings.detail_hydration_days or 90))
        settings.ai_scan_days = max(1, int(settings.ai_scan_days or 7))
        settings.sync_interval_seconds = max(30, int(settings.sync_interval_seconds or 60))
        settings.default_sla_reply_hours = max(0.25, float(settings.default_sla_reply_hours or 4.0))
        settings.default_followup_hours = max(0.5, float(settings.default_followup_hours or 24.0))
        settings.reminder_repeat_minutes = max(5, int(settings.reminder_repeat_minutes or 30))
        settings.ai_enabled = settings.ai_provider != "offline"
        if "classic_com_no_popup_mode" in payload:
            if settings.classic_com_no_popup_mode:
                sync_service._classic_com.oom_guarded = True
            else:
                sync_service._classic_com.reset_circuit_breaker()
        save_settings(data_dir, settings)
        from outlook_assistant.analyzer import reset_llm_cooldowns

        reset_llm_cooldowns()
        recompute_thread_states_and_sla_tasks(db, settings)
        return api_get_settings()

    @app.post("/api/connectors/reset-oom-guard")
    def api_reset_oom_guard() -> dict[str, Any]:
        sync_service.reset_oom_guard()
        return {"ok": True, "oom_guarded": sync_service.oom_guarded}

    @app.post("/api/ai/detect-best-model")
    def api_detect_best_model(payload: dict[str, Any]) -> dict[str, Any]:
        from outlook_assistant.analyzer import reset_llm_cooldowns

        reset_llm_cooldowns()
        settings = load_settings(data_dir)
        provider = str(payload.get("ai_provider") or settings.ai_provider)
        raw_key = str(payload.get("ai_api_key") or "").strip()
        api_key = raw_key or settings.effective_ai_api_key()
        base_url = str(payload.get("ai_base_url") or settings.ai_base_url)
        res = detect_best_gemini_model(api_key=api_key, base_url=base_url, provider=provider)
        if res.get("ok") and res.get("selected_model") and payload.get("save_if_found", True):
            settings.ai_model = str(res["selected_model"])
            if raw_key:
                settings.ai_api_key = raw_key
            settings.ai_provider = provider
            settings.ai_base_url = base_url
            save_settings(data_dir, settings)
        return res

    @app.post("/api/profile/reset")
    def api_reset_profile() -> dict[str, Any]:
        db.reset_profile()
        save_settings(data_dir, AppSettings())
        scheduler.clear_active_alerts()
        return {"ok": True}

    # ---------------- Sync, Import & Desktop Dialogs ----------------
    @app.post("/api/sync/run")
    def api_run_sync(payload: dict[str, Any] | None = None) -> dict[str, Any]:
        body = payload or {}
        sync_kwargs = {
            "force_full": bool(body.get("force_full", False)),
            "include_local_backups": bool(body.get("include_local_backups", False)),
        }
        if body.get("async_run", False):
            threading.Thread(
                target=sync_service.run_sync_cycle,
                kwargs=sync_kwargs,
                daemon=True,
            ).start()
            return {"ok": True, "started": True}
        return sync_service.run_sync_cycle(**sync_kwargs)

    @app.post("/api/import/files")
    async def api_import_files(files: list[UploadFile] = File(...)) -> dict[str, Any]:
        items: list[tuple[str, bytes]] = []
        for uf in files:
            raw = await uf.read()
            items.append((uf.filename or "mail.eml", raw))
        return sync_service.import_uploaded_files(items)

    @app.get("/api/import/status")
    def api_import_status() -> dict[str, Any]:
        settings = load_settings(data_dir)
        candidate_roots = [
            r"D:\OUTLOOK BACKUP",
            r"D:\Outlook Backup",
            r"E:\OUTLOOK BACKUP",
            r"C:\OUTLOOK BACKUP",
        ]
        suggested: list[str] = []
        seen_r: set[str] = set()
        for p_str in list(settings.watched_backup_dirs or []) + candidate_roots:
            p = Path(p_str)
            if p.is_dir():
                res_s = str(p.resolve())
                key_s = os.path.normcase(res_s)
                if key_s not in seen_r:
                    seen_r.add(key_s)
                    suggested.append(res_s)
        return {
            "ok": True,
            "status": dict(sync_service.import_status),
            "watched_backup_dirs": list(settings.watched_backup_dirs or []),
            "suggested_backup_dirs": suggested,
            "last_local_backup_scan_date": db.get_meta(sync_service.LOCAL_BACKUP_LAST_SCAN_DATE_META),
            "last_local_backup_scan_at": db.get_meta(sync_service.LOCAL_BACKUP_LAST_SCAN_AT_META),
        }

    @app.post("/api/import/local-folder")
    def api_import_local_folder(payload: dict[str, Any]) -> dict[str, Any]:
        folder_str = str(payload.get("folder_path") or "").strip()
        if not folder_str:
            raise HTTPException(400, "Vui lòng chọn thư mục chứa mail lưu trên máy.")
        folder_p = Path(folder_str)
        if not folder_p.is_dir():
            raise HTTPException(404, f"Không tìm thấy thư mục: {folder_str}")
        max_f = int(payload.get("max_files") or 0)
        run_ai_flag = bool(payload.get("run_ai", False))
        if bool(payload.get("async_run", False)):
            if sync_service.import_status.get("is_importing"):
                return {"ok": True, "started": False, "already_running": True, "status": dict(sync_service.import_status)}
            threading.Thread(
                target=sync_service.import_local_directory,
                kwargs={"folder_path": folder_p, "max_files": max_f, "run_ai": run_ai_flag},
                daemon=True,
            ).start()
            return {"ok": True, "started": True, "status": dict(sync_service.import_status)}
        return sync_service.import_local_directory(
            folder_path=folder_p,
            max_files=max_f,
            run_ai=run_ai_flag,
        )

    @app.post("/api/connectors/attach-pst")
    def api_attach_pst(payload: dict[str, Any]) -> dict[str, Any]:
        pst_str = str(payload.get("pst_path") or "").strip()
        if not pst_str or not Path(pst_str).is_file():
            raise HTTPException(400, "Vui lòng chọn đúng đường dẫn file .PST trên máy.")
        conn = ClassicOutlookComConnector()
        folders = [asdict(f) for f in conn.attach_pst_store(Path(pst_str))]
        return {"ok": True, "pst_path": pst_str, "folders": folders}

    @app.post("/api/desktop/pick-pst")
    def api_pick_pst() -> dict[str, Any]:
        if pick_pst_fn is not None:
            chosen = pick_pst_fn(str(Path.home()))
            if chosen:
                return {"ok": True, "pst_path": chosen}
            return {"ok": False, "cancelled": True, "pst_path": ""}
        return {"ok": False, "pst_path": ""}

    @app.post("/api/desktop/create-shortcut")
    def api_create_desktop_shortcut() -> dict[str, Any]:
        from outlook_assistant.desktop_shell import create_desktop_shortcut

        lnk = create_desktop_shortcut()
        return {"ok": True, "shortcut_path": str(lnk)}

    @app.post("/api/desktop/pick-folder")
    def api_pick_folder() -> dict[str, Any]:
        settings = load_settings(data_dir)
        default_dir = settings.last_download_dir or str(Path.home() / "Downloads")
        if pick_folder_fn is not None:
            chosen = pick_folder_fn(default_dir)
            if chosen:
                settings.last_download_dir = chosen
                save_settings(data_dir, settings)
                return {"ok": True, "folder": chosen}
            return {"ok": False, "cancelled": True, "folder": ""}
        return {"ok": True, "folder": default_dir, "fallback": True}

    @app.post("/api/desktop/open-folder")
    def api_open_folder(payload: dict[str, Any]) -> dict[str, Any]:
        target = str(payload.get("path") or "").strip()
        if not target:
            raise HTTPException(400, "Đường dẫn thư mục trống.")
        p = Path(target)
        if not p.exists():
            raise HTTPException(404, "Thư mục không tồn tại.")
        if not p.is_dir():
            raise HTTPException(400, "Chỉ cho phép mở thư mục, không mở trực tiếp file thực thi.")
        open_file_or_url_on_windows(str(p))
        return {"ok": True}

    @app.post("/api/desktop/focus-email")
    def api_focus_email(payload: dict[str, Any]) -> dict[str, Any]:
        eid = payload.get("email_id")
        email_id = int(eid) if eid is not None else None
        bus.publish("focus_email", {"email_id": email_id})
        if focus_main_fn is not None:
            focus_main_fn(email_id)
        return {"ok": True}

    # ---------------- Emails & Manual Batch Export ----------------
    @app.get("/api/emails")
    def api_list_emails(
        view: str = "all",
        customer_id: int | None = None,
        q: str = "",
        date_from: str = "",
        date_to: str = "",
        limit: int = 150,
        offset: int = 0,
        group_threads: bool = False,
        entity_type: str = "",
        department: str = "",
        sender: str = "",
        recipient: str = "",
        direction_filter: str = "",
        attachment_filter: str = "",
        search_scope: str = "all",
    ) -> dict[str, Any]:
        emails = db.list_emails(
            view=view,
            customer_id=customer_id,
            search_query=q,
            date_from=date_from,
            date_to=date_to,
            limit=limit,
            offset=offset,
            group_threads=group_threads,
            entity_type=entity_type,
            department=department,
            sender=sender,
            recipient=recipient,
            direction_filter=direction_filter,
            attachment_filter=attachment_filter,
            search_scope=search_scope,
        )
        return {"ok": True, "emails": emails, "counts": db.get_dashboard_counts()}

    _HTML_TAG_OR_ENTITY_SPLIT_RE = re.compile(
        r"(<script\b[^>]*>[\s\S]*?</script>|<style\b[^>]*>[\s\S]*?</style>|<[^>]+>|&[a-zA-Z0-9#]+;)",
        re.IGNORECASE,
    )

    def _highlight_html_text_segments(raw_html: str, query: str) -> str:
        from outlook_assistant.db import _fold_vi_text, _parse_search_tokens
        import html as _html_mod

        tokens = [
            t.strip(",;:|()[]{}<>'`")
            for t in _parse_search_tokens(query)
        ]
        tokens = [t for t in tokens if len(t) >= 2 or any(ch.isdigit() for ch in t)]
        if not tokens or not raw_html:
            return raw_html

        token_specs = []
        for tok in dict.fromkeys(tokens):
            t_low = tok.lower()
            t_fold = _fold_vi_text(t_low)
            if t_fold:
                token_specs.append((tok, t_low, t_fold, t_low != t_fold))
        if not token_specs:
            return raw_html

        parts = _HTML_TAG_OR_ENTITY_SPLIT_RE.split(raw_html)
        for idx in range(0, len(parts), 2):
            seg = parts[idx]
            if not seg or not seg.strip():
                continue
            seg_low = seg.lower()
            seg_fold = _fold_vi_text(seg_low)
            ranges: list[tuple[int, int]] = []
            for _tok, t_low, t_fold, has_diacritic in token_specs:
                if has_diacritic:
                    pos = 0
                    while True:
                        found = seg_low.find(t_low, pos)
                        if found < 0:
                            break
                        ranges.append((found, found + len(t_low)))
                        pos = found + max(1, len(t_low))
                else:
                    # 1-to-1 length-preserving fold when seg has no combining marks
                    if len(seg_fold) == len(seg):
                        pos = 0
                        while True:
                            found = seg_fold.find(t_fold, pos)
                            if found < 0:
                                break
                            ranges.append((found, found + len(t_fold)))
                            pos = found + max(1, len(t_fold))
                    else:
                        pos = 0
                        while True:
                            found = seg_low.find(t_low, pos)
                            if found < 0:
                                break
                            ranges.append((found, found + len(t_low)))
                            pos = found + max(1, len(t_low))
            if not ranges:
                continue
            ranges.sort(key=lambda r: (r[0], -r[1]))
            merged = [list(ranges[0])]
            for s_i, e_i in ranges[1:]:
                if s_i <= merged[-1][1]:
                    merged[-1][1] = max(merged[-1][1], e_i)
                else:
                    merged.append([s_i, e_i])
            out_seg: list[str] = []
            cur = 0
            for s_i, e_i in merged[:120]:
                if s_i > cur:
                    out_seg.append(_html_mod.escape(seg[cur:s_i], quote=False))
                out_seg.append(f'<mark class="owa-hl">{_html_mod.escape(seg[s_i:e_i], quote=False)}</mark>')
                cur = e_i
            if cur < len(seg):
                out_seg.append(_html_mod.escape(seg[cur:], quote=False))
            parts[idx] = "".join(out_seg)
        return "".join(parts)

    @app.get("/api/emails/{email_id}")
    def api_get_email(
        email_id: int,
        hydrate: bool = True,
        force_com_prompt: bool = False,
        include_html: bool = True,
    ) -> dict[str, Any]:
        em = db.get_email(email_id)
        if not em:
            raise HTTPException(404, "Không tìm thấy email.")
        did_hydrate_or_heal = False
        if hydrate and em.get("body_status") in ("preview_only", "oom_guarded"):
            em = sync_service.hydrate_email_on_demand(email_id, force_com_prompt=force_com_prompt) or em
            did_hydrate_or_heal = True
        if hydrate and (
            has_garbled_mail_text(str(em.get("subject") or ""))
            or has_garbled_mail_text(str(em.get("sender_name") or ""))
            or has_garbled_mail_text(str(em.get("preview_text") or ""))
            or has_garbled_mail_text(str(em.get("body_html") or ""), check_qmark=False)
        ):
            sync_service.ensure_local_backup_html_loaded(email_id)
            em = db.get_email(email_id) or em
            did_hydrate_or_heal = True
        if hydrate and has_unresolved_cid_src(str(em.get("body_html") or "")):
            em = sync_service.heal_inline_cid_images(email_id) or em
            did_hydrate_or_heal = True
        thread_emails = db.list_thread_emails(email_id)
        em["thread_emails"] = thread_emails
        em["thread_count"] = max(1, len(thread_emails))
        raw_html = str(em.get("body_html") or "")
        em["has_body_html"] = bool(raw_html.strip())
        em["did_hydrate_or_heal"] = did_hydrate_or_heal
        if not include_html:
            em["body_html"] = ""
            em.pop("raw_meta_json", None)
        return {"ok": True, "email": em}

    @app.get("/api/emails/{email_id}/body-html", response_class=HTMLResponse)
    def api_get_email_body_html(email_id: int, q: str = "") -> HTMLResponse:
        import html as _html_mod

        row = db.get_email_body_for_viewer(email_id)
        if not row:
            raise HTTPException(404, "Không tìm thấy email.")
        cur_viewer_html = str(row.get("body_html") or "").strip()
        if not cur_viewer_html or has_garbled_mail_text(cur_viewer_html, check_qmark=False):
            lazy_html = sync_service.ensure_local_backup_html_loaded(email_id)
            if lazy_html:
                row["body_html"] = lazy_html
        if has_unresolved_cid_src(str(row.get("body_html") or "")):
            healed = sync_service.heal_inline_cid_images(email_id)
            if healed is not None:
                row["body_html"] = str(healed.get("body_html") or "")

        hl_css = (
            "mark.owa-hl{background:#fef08a;color:#0f172a;padding:0 2px;border-radius:2px;"
            "box-shadow:0 0 0 1px rgba(202,138,4,0.28);}"
        )
        body_html = str(row.get("body_html") or "").strip()
        if body_html:
            rendered = _highlight_html_text_segments(body_html, q) if q.strip() else body_html
            doc = (
                "<!doctype html><html><head><meta charset=\"utf-8\"><style>"
                "body{font-family:'Segoe UI',system-ui,Arial,sans-serif;font-size:13.5px;line-height:1.58;"
                "color:#0f172a;margin:16px 18px;word-break:break-word;}"
                "img{max-width:100%;height:auto;}table{border-collapse:collapse;max-width:100%;}"
                "td,th{padding:4px 8px;}blockquote{margin:8px 0;padding-left:12px;"
                f"border-left:3px solid #cbd5e1;color:#475569;}}{hl_css}"
                f"</style></head><body>{rendered}</body></html>"
            )
        else:
            s_cur = load_settings(data_dir)
            is_silent = row.get("body_status") == "oom_guarded" or (
                row.get("body_status") == "preview_only" and s_cur.classic_com_no_popup_mode
            )
            raw_txt = (
                row.get("body_text")
                or row.get("preview_text")
                or '(Chưa tải chi tiết thân mail — bấm "Mở Outlook" hoặc "Kết nối Trực tiếp" để tải đầy đủ)'
            )
            escaped = _html_mod.escape(str(raw_txt))
            rendered_txt = _highlight_html_text_segments(escaped, q) if q.strip() else escaped
            banner = (
                '<div style="margin-bottom:12px;padding:8px 11px;border-radius:6px;background:#f0fdfa;'
                'border:1px solid #99f6e4;color:#0f766e;font-size:12px;">'
                "<strong>Chế độ Êm đang bật:</strong> Đang hiển thị bản xem trước không chạm vùng bảo mật Outlook.</div>"
                if is_silent
                else ""
            )
            doc = (
                "<!doctype html><html><head><meta charset=\"utf-8\"><style>"
                "body{font-family:'Segoe UI',system-ui,Arial,sans-serif;font-size:13.5px;line-height:1.58;"
                f"color:#0f172a;margin:16px 18px;word-break:break-word;}}.txt{{white-space:pre-wrap;}}{hl_css}"
                f"</style></head><body>{banner}<div class=\"txt\">{rendered_txt}</div></body></html>"
            )
        return HTMLResponse(
            content=doc,
            headers={"X-Content-Type-Options": "nosniff"},
        )

    @app.post("/api/emails/{email_id}/mark-handled")
    def api_mark_email_handled(email_id: int) -> dict[str, Any]:
        em = db.get_email(email_id)
        if not em:
            raise HTTPException(404, "Không tìm thấy email.")
        closed_ids = db.mark_email_work_handled(email_id, include_manual=True)
        scheduler.remove_active_alerts(closed_ids)
        counts = db.get_dashboard_counts()
        bus.publish("counts_updated", counts)
        bus.publish("reminder_updated", {"items": scheduler.get_active_alerts()})
        return {"ok": True, "completed_task_ids": closed_ids, "counts": counts}

    @app.post("/api/emails/batch-mark-handled")
    def api_batch_mark_emails_handled(payload: dict[str, Any]) -> dict[str, Any]:
        ids = [int(x) for x in (payload.get("email_ids") or []) if int(x) > 0]
        if not ids:
            raise HTTPException(400, "Chưa chọn email nào.")
        include_thread = bool(payload.get("include_thread", True))
        res = db.mark_emails_work_handled_batch(
            email_ids=ids,
            include_thread=include_thread,
            include_manual=True,
        )
        scheduler.remove_active_alerts(res["completed_task_ids"])
        counts = db.get_dashboard_counts()
        bus.publish("counts_updated", counts)
        bus.publish("reminder_updated", {"items": scheduler.get_active_alerts()})
        return {
            "ok": True,
            "updated_emails": res["updated_emails"],
            "completed_task_ids": res["completed_task_ids"],
            "counts": counts,
        }

    @app.post("/api/emails/{email_id}/star")
    def api_toggle_or_set_star(email_id: int, payload: dict[str, Any] | None = None) -> dict[str, Any]:
        em = db.get_email(email_id)
        if not em:
            raise HTTPException(404, "Không tìm thấy email.")
        body = payload or {}
        if "starred" in body and body["starred"] is not None:
            next_starred = bool(body["starred"])
        else:
            next_starred = not bool(em.get("is_starred"))
        apply_thread = bool(body.get("apply_to_thread", False))
        updated = db.set_emails_starred([email_id], next_starred, apply_to_thread=apply_thread)
        counts = db.get_dashboard_counts()
        bus.publish("counts_updated", counts)
        return {"ok": True, "is_starred": next_starred, "updated_count": updated, "counts": counts}

    @app.post("/api/emails/batch-star")
    def api_batch_star_emails(payload: dict[str, Any]) -> dict[str, Any]:
        ids = [int(x) for x in (payload.get("email_ids") or []) if int(x) > 0]
        if not ids:
            raise HTTPException(400, "Chưa chọn email nào.")
        starred = bool(payload.get("starred", True))
        apply_thread = bool(payload.get("apply_to_thread", False))
        updated = db.set_emails_starred(ids, starred, apply_to_thread=apply_thread)
        counts = db.get_dashboard_counts()
        bus.publish("counts_updated", counts)
        return {"ok": True, "is_starred": starred, "updated_count": updated, "counts": counts}

    @app.post("/api/emails/analyze")
    def api_analyze_selected_emails(payload: dict[str, Any]) -> dict[str, Any]:
        ids = [int(x) for x in (payload.get("email_ids") or [])]
        if not ids:
            raise HTTPException(400, "Chưa chọn email nào.")
        return sync_service.batch_analyze_emails(ids)

    @app.post("/api/emails/{email_id}/open-outlook")
    def api_open_in_outlook(email_id: int, payload: dict[str, Any] | None = None) -> dict[str, Any]:
        em = db.get_email(email_id)
        if not em:
            raise HTTPException(404, "Không tìm thấy email.")
        body = payload or {}
        action = str(body.get("action") or "view")
        draft = str(body.get("draft_body") or "")
        acc = db.get_account(int(em["account_id"]))
        conn = sync_service.get_connector_for_account(acc)
        if conn is None:
            raw_meta = json.loads(em.get("raw_meta_json") or "{}")
            sp = raw_meta.get("source_path", "")
            if sp and Path(sp).is_file():
                open_file_or_url_on_windows(sp)
                return {"ok": True, "mode": "local_file"}
            raise HTTPException(400, "Không có trình kết nối Outlook trực tiếp cho email này.")
        return conn.open_in_client(em, action=action, draft_body=draft)

    @app.post("/api/emails/export")
    def api_export_emails(payload: dict[str, Any]) -> dict[str, Any]:
        ids = [int(x) for x in (payload.get("email_ids") or [])]
        fmt = str(payload.get("format") or "eml")
        settings = load_settings(data_dir)
        target_str = str(payload.get("target_dir") or settings.last_download_dir or (Path.home() / "Downloads")).strip()
        organize = bool(payload.get("organize_by_customer", settings.organize_downloads_by_customer))
        report = sync_service.manual_export_emails(
            email_ids=ids,
            fmt=fmt,
            target_dir=Path(target_str),
            organize_by_customer=organize,
        )
        if target_str != settings.last_download_dir:
            settings.last_download_dir = target_str
            save_settings(data_dir, settings)
        return asdict(report)

    # ---------------- Attachments Gallery & Manual Batch Download ----------------
    @app.get("/api/attachments")
    def api_list_attachments(
        customer_id: int | None = None,
        ext_filter: str = "",
        hide_noise: bool = True,
        q: str = "",
        email_ids: str = "",
    ) -> dict[str, Any]:
        eids = [int(x) for x in email_ids.split(",") if x.strip().isdigit()] if email_ids else None
        atts = db.list_attachments_gallery(
            customer_id=customer_id,
            ext_filter=ext_filter,
            hide_noise=hide_noise,
            search_query=q,
            email_ids=eids,
        )
        return {"ok": True, "attachments": atts}

    @app.get("/api/attachments/{attachment_id}/raw")
    def api_get_attachment_raw(attachment_id: int) -> Response:
        try:
            row, raw_bytes = sync_service.load_attachment_bytes(attachment_id)
        except FileNotFoundError as exc:
            raise HTTPException(404, str(exc)) from exc
        except Exception as exc:
            raise HTTPException(400, f"Không thể đọc file đính kèm: {exc}") from exc

        fname = str(row.get("filename") or "attachment.bin")
        ext = Path(fname).suffix.lower()
        safe_inline_mimes = {
            ".pdf": "application/pdf",
            ".png": "image/png",
            ".jpg": "image/jpeg",
            ".jpeg": "image/jpeg",
            ".gif": "image/gif",
            ".webp": "image/webp",
            ".bmp": "image/bmp",
        }
        ascii_name = re.sub(r"[^a-zA-Z0-9._\- ]", "_", fname) or "attachment"
        if ext in safe_inline_mimes:
            media_type = safe_inline_mimes[ext]
            disp = f'inline; filename="{ascii_name}"'
        else:
            media_type = "application/octet-stream"
            disp = f'attachment; filename="{ascii_name}"'
        return Response(
            content=raw_bytes,
            media_type=media_type,
            headers={
                "Content-Disposition": disp,
                "X-Content-Type-Options": "nosniff",
            },
        )

    @app.get("/api/attachments/{attachment_id}/preview")
    def api_preview_attachment(attachment_id: int) -> dict[str, Any]:
        from outlook_assistant.attachment_reader import build_attachment_preview_payload
        import uuid

        try:
            row, raw_bytes = sync_service.load_attachment_bytes(attachment_id)
        except FileNotFoundError as exc:
            raise HTTPException(404, str(exc)) from exc
        except Exception as exc:
            raise HTTPException(400, f"Không thể xem nhanh file đính kèm: {exc}") from exc

        fname = str(row.get("filename") or "attachment.bin")
        ext = Path(fname).suffix.lower()
        temp_dir = data_dir / "temp_extract"
        temp_dir.mkdir(parents=True, exist_ok=True)
        tmp_file = temp_dir / f"prev_{uuid.uuid4().hex}{ext}"
        try:
            tmp_file.write_bytes(raw_bytes)
            payload = build_attachment_preview_payload(
                file_path=tmp_file,
                filename=fname,
                raw_url=f"/api/attachments/{attachment_id}/raw",
            )
            payload["attachment_id"] = attachment_id
            payload["size_bytes"] = len(raw_bytes)
            payload["customer_name"] = row.get("customer_name") or ""
            payload["email_subject"] = row.get("email_subject") or ""
            return payload
        finally:
            tmp_file.unlink(missing_ok=True)

    @app.post("/api/attachments/download")
    def api_download_attachments(payload: dict[str, Any]) -> dict[str, Any]:
        att_ids = [int(x) for x in (payload.get("attachment_ids") or [])]
        email_ids = [int(x) for x in (payload.get("email_ids") or [])]
        hide_noise = bool(payload.get("hide_noise", True))
        if not att_ids and email_ids:
            # Hydrate any unhydrated selected email first so attachments are populated!
            for eid in email_ids:
                em = db.get_email(eid)
                if em and em.get("body_status") == "preview_only":
                    sync_service.hydrate_email_on_demand(eid)
            gallery = db.list_attachments_gallery(email_ids=email_ids, hide_noise=hide_noise, limit=1000)
            att_ids = [int(a["id"]) for a in gallery]

        if not att_ids:
            return asdict(
                sync_service.manual_download_attachments([], Path(str(payload.get("target_dir") or ".")))
            )

        settings = load_settings(data_dir)
        target_str = str(payload.get("target_dir") or settings.last_download_dir or (Path.home() / "Downloads")).strip()
        organize = bool(payload.get("organize_by_customer", settings.organize_downloads_by_customer))
        report = sync_service.manual_download_attachments(
            attachment_ids=att_ids,
            target_dir=Path(target_str),
            organize_by_customer=organize,
            hide_noise=hide_noise,
        )
        if target_str != settings.last_download_dir:
            settings.last_download_dir = target_str
            save_settings(data_dir, settings)
        return asdict(report)

    # ---------------- Customers & Grouping Rules ----------------
    @app.get("/api/customers")
    def api_list_customers() -> dict[str, Any]:
        return {"ok": True, "customers": db.list_customers_with_stats()}

    @app.get("/api/customers/{customer_id}")
    def api_get_customer(customer_id: int) -> dict[str, Any]:
        cust = db.get_customer(customer_id)
        if not cust:
            raise HTTPException(404, "Không tìm thấy khách hàng.")
        s = load_settings(data_dir)
        cand_emails, cand_domains = db.list_customer_candidate_emails(
            customer_id=customer_id,
            internal_domains=s.internal_domains,
            my_emails=s.my_emails,
        )
        cust["candidate_emails"] = cand_emails
        cust["candidate_domains"] = cand_domains
        cust["excluded_candidates"] = db.list_excluded_customer_candidates(customer_id)
        return {"ok": True, "customer": cust}

    @app.post("/api/customers/{customer_id}/exclude-candidates")
    def api_exclude_customer_candidates(customer_id: int, payload: dict[str, Any]) -> dict[str, Any]:
        cust = db.get_customer(customer_id)
        if not cust:
            raise HTTPException(404, "Không tìm thấy đơn vị.")
        itype = str(payload.get("item_type") or "email").strip().lower()
        raw_vals = payload.get("values") or []
        if isinstance(raw_vals, str):
            raw_vals = [s.strip() for s in re.split(r"[;,\n]+", raw_vals) if s.strip()]
        removed = db.exclude_customer_candidates(customer_id, itype, list(raw_vals))
        s = load_settings(data_dir)
        reapply_all_classification_rules(db, s.my_emails, s.internal_domains)
        recompute_thread_states_and_sla_tasks(db, s)
        counts = db.get_dashboard_counts()
        bus.publish("counts_updated", counts)
        return {"ok": True, "removed_count": removed, "counts": counts}

    @app.post("/api/customers")
    def api_create_customer(payload: dict[str, Any]) -> dict[str, Any]:
        cid = db.upsert_customer(
            display_name=str(payload.get("display_name") or ""),
            primary_domain=str(payload.get("primary_domain") or ""),
            is_vip=bool(payload.get("is_vip", False)),
            sla_reply_hours=float(payload.get("sla_reply_hours") or 0),
            notes=str(payload.get("notes") or ""),
            entity_type=str(payload.get("entity_type") or "customer"),
            default_department=str(payload.get("default_department") or ""),
        )
        if payload.get("reapply", True) and payload.get("primary_domain"):
            s = load_settings(data_dir)
            reapply_all_classification_rules(db, s.my_emails, s.internal_domains)
            recompute_thread_states_and_sla_tasks(db, s)
        try_auto_export_repo_shared_rules(db, data_dir)
        return {"ok": True, "customer_id": cid}

    @app.put("/api/customers/{customer_id}")
    def api_update_customer(customer_id: int, payload: dict[str, Any]) -> dict[str, Any]:
        new_name = str(payload.get("display_name") or "").strip() if payload.get("display_name") is not None else None
        merged_into_id: int | None = None
        effective_cid = customer_id

        if new_name:
            existing_same_name = db.find_customer_by_name(new_name)
            if existing_same_name is not None and existing_same_name != customer_id:
                merge_customers(db, target_customer_id=existing_same_name, source_customer_id=customer_id)
                merged_into_id = existing_same_name
                effective_cid = existing_same_name
                new_name = None

        db.update_customer(
            customer_id=effective_cid,
            display_name=new_name,
            is_vip=payload.get("is_vip"),
            ignore_sla=payload.get("ignore_sla"),
            sla_reply_hours=payload.get("sla_reply_hours"),
            notes=payload.get("notes"),
            color_tag=payload.get("color_tag"),
            entity_type=payload.get("entity_type"),
            default_department=payload.get("default_department"),
        )
        s = load_settings(data_dir)
        if merged_into_id is not None or payload.get("reapply") or "entity_type" in payload or "default_department" in payload:
            reapply_all_classification_rules(db, s.my_emails, s.internal_domains)
        recompute_thread_states_and_sla_tasks(db, s)
        try_auto_export_repo_shared_rules(db, data_dir)
        counts = db.get_dashboard_counts()
        bus.publish("counts_updated", counts)
        return {
            "ok": True,
            "customer": db.get_customer(effective_cid),
            "merged_into_id": merged_into_id,
            "counts": counts,
        }

    @app.delete("/api/customers/{customer_id}")
    def api_delete_customer(customer_id: int) -> dict[str, Any]:
        cust = db.get_customer(customer_id)
        if not cust:
            raise HTTPException(404, "Không tìm thấy đơn vị.")
        db.delete_customer(customer_id)
        s = load_settings(data_dir)
        recompute_thread_states_and_sla_tasks(db, s)
        counts = db.get_dashboard_counts()
        bus.publish("counts_updated", counts)
        return {"ok": True, "counts": counts}

    @app.post("/api/emails/assign-customer")
    def api_assign_emails_to_customer(payload: dict[str, Any]) -> dict[str, Any]:
        email_ids = [int(x) for x in (payload.get("email_ids") or []) if int(x) > 0]
        if not email_ids:
            raise HTTPException(400, "Chưa chọn email nào để gán.")
        new_name = str(payload.get("new_customer_name") or "").strip()
        new_type = str(payload.get("new_customer_type") or "customer").strip()
        if new_name:
            target_cid = db.upsert_customer(display_name=new_name, entity_type=new_type)
        elif payload.get("customer_id"):
            target_cid = int(payload["customer_id"])
        else:
            raise HTTPException(400, "Vui lòng chọn hoặc nhập tên Đơn vị đích.")

        dept = str(payload.get("department") or "").strip()
        scope = str(payload.get("scope") or "thread").strip()
        res = db.assign_emails_to_customer(
            email_ids=email_ids,
            customer_id=target_cid,
            department=dept,
            scope=scope,
        )
        s = load_settings(data_dir)
        if res.get("needs_reapply"):
            reapply_all_classification_rules(db, s.my_emails, s.internal_domains)
        else:
            db.harvest_contacts_from_emails(s.my_emails)
        recompute_thread_states_and_sla_tasks(db, s)
        counts = db.get_dashboard_counts()
        bus.publish("counts_updated", counts)
        return {"ok": True, "customer_id": target_cid, **res, "counts": counts}

    @app.post("/api/customers/{customer_id}/mark-all-replied")
    def api_mark_customer_all_replied(customer_id: int) -> dict[str, Any]:
        cust = db.get_customer(customer_id)
        if not cust:
            raise HTTPException(404, "Không tìm thấy khách hàng.")
        updated = db.mark_customer_emails_replied(customer_id)
        counts = db.get_dashboard_counts()
        bus.publish("counts_updated", counts)
        return {"ok": True, "updated_count": updated, "counts": counts}

    @app.post("/api/customers/{customer_id}/move-to-internal")
    def api_move_customer_to_internal(customer_id: int) -> dict[str, Any]:
        cust = db.get_customer(customer_id)
        if not cust:
            raise HTTPException(404, "Không tìm thấy khách hàng.")
        added_domains = db.move_customer_to_internal(customer_id)
        settings = load_settings(data_dir)
        existing_doms = [str(d).strip().lower().lstrip("@") for d in (settings.internal_domains or []) if str(d).strip()]
        for d in added_domains:
            if d not in existing_doms:
                existing_doms.append(d)
        settings.internal_domains = existing_doms
        save_settings(data_dir, settings)
        recompute_thread_states_and_sla_tasks(db, settings)
        counts = db.get_dashboard_counts()
        bus.publish("counts_updated", counts)
        return {"ok": True, "added_domains": added_domains, "counts": counts}

    @app.post("/api/customers/merge")
    def api_merge_customers(payload: dict[str, Any]) -> dict[str, Any]:
        target_id = int(payload["target_customer_id"])
        source_id = int(payload["source_customer_id"])
        merge_customers(db, target_customer_id=target_id, source_customer_id=source_id)
        recompute_thread_states_and_sla_tasks(db, load_settings(data_dir))
        bus.publish("counts_updated", db.get_dashboard_counts())
        return {"ok": True}

    @app.post("/api/customers/{customer_id}/rules")
    def api_add_customer_rule(customer_id: int, payload: dict[str, Any]) -> dict[str, Any]:
        mtype = str(payload.get("match_type") or "email")
        raw_val = str(payload.get("match_value") or "").strip()
        extra_vals = [str(v).strip() for v in (payload.get("match_values") or []) if str(v).strip()]
        dept = str(payload.get("department") or "").strip()

        values: list[str] = []
        if mtype in ("email", "domain"):
            tokens = [t.strip().lower() for t in re.split(r"[;,]+", raw_val) if t.strip()]
            tokens.extend([v.lower() for v in extra_vals])
            for tok in tokens:
                if tok not in values:
                    values.append(tok)
        else:
            if raw_val:
                values.append(raw_val.lower())
            for v in extra_vals:
                if v.lower() not in values:
                    values.append(v.lower())

        if not values:
            raise HTTPException(400, "Giá trị quy tắc không được để trống.")

        rule_ids = [db.add_customer_rule(customer_id, mtype, val, department=dept) for val in values]
        if payload.get("reapply", True):
            s = load_settings(data_dir)
            reapply_all_classification_rules(db, s.my_emails, s.internal_domains)
            recompute_thread_states_and_sla_tasks(db, s)
            bus.publish("counts_updated", db.get_dashboard_counts())
        try_auto_export_repo_shared_rules(db, data_dir)
        return {"ok": True, "rule_id": rule_ids[0], "rule_ids": rule_ids, "added_count": len(rule_ids)}

    @app.delete("/api/customer-rules/{rule_id}")
    def api_delete_customer_rule(rule_id: int) -> dict[str, Any]:
        db.delete_customer_rule(rule_id)
        s = load_settings(data_dir)
        reapply_all_classification_rules(db, s.my_emails, s.internal_domains)
        recompute_thread_states_and_sla_tasks(db, s)
        try_auto_export_repo_shared_rules(db, data_dir)
        return {"ok": True}

    @app.post("/api/classification/reapply")
    def api_reapply_classification() -> dict[str, Any]:
        s = load_settings(data_dir)
        updated = reapply_all_classification_rules(db, s.my_emails, s.internal_domains)
        recompute_thread_states_and_sla_tasks(db, s)
        counts = db.get_dashboard_counts()
        bus.publish("counts_updated", counts)
        return {"ok": True, "updated_emails": updated, "counts": counts}

    # ---------------- Tasks, Appointments & Reminders ----------------
    @app.get("/api/tasks")
    def api_list_tasks(
        status: str = "open",
        customer_id: int | None = None,
        task_type: str = "",
    ) -> dict[str, Any]:
        return {
            "ok": True,
            "tasks": db.list_tasks(status_filter=status, customer_id=customer_id, task_type=task_type),
        }

    @app.post("/api/tasks")
    def api_create_task(payload: dict[str, Any]) -> dict[str, Any]:
        title = str(payload.get("title") or "").strip()
        if not title:
            raise HTTPException(400, "Vui lòng nhập tiêu đề công việc / nhắc hẹn.")
        tid = db.create_task(
            title=title,
            task_type=str(payload.get("task_type") or "todo"),
            priority=str(payload.get("priority") or "normal"),
            due_at=str(payload.get("due_at") or ""),
            remind_at=str(payload.get("remind_at") or payload.get("due_at") or ""),
            description=str(payload.get("description") or ""),
            email_id=int(payload["email_id"]) if payload.get("email_id") else None,
            customer_id=int(payload["customer_id"]) if payload.get("customer_id") else None,
            source="manual",
        )
        bus.publish("counts_updated", db.get_dashboard_counts())
        return {"ok": True, "task": db.get_task(tid)}

    @app.put("/api/tasks/{task_id}")
    def api_update_task(task_id: int, payload: dict[str, Any]) -> dict[str, Any]:
        db.update_task(
            task_id=task_id,
            title=payload.get("title"),
            priority=payload.get("priority"),
            due_at=payload.get("due_at"),
            remind_at=payload.get("remind_at"),
            description=payload.get("description"),
        )
        return {"ok": True, "task": db.get_task(task_id)}

    @app.delete("/api/tasks/{task_id}")
    def api_delete_task(task_id: int) -> dict[str, Any]:
        db.delete_task(task_id)
        scheduler.remove_active_alert(task_id)
        bus.publish("counts_updated", db.get_dashboard_counts())
        return {"ok": True}

    @app.post("/api/tasks/{task_id}/complete")
    def api_complete_task(task_id: int) -> dict[str, Any]:
        closed_ids = db.complete_task(task_id)
        scheduler.remove_active_alerts(closed_ids)
        counts = db.get_dashboard_counts()
        bus.publish("counts_updated", counts)
        bus.publish("reminder_updated", {"items": scheduler.get_active_alerts()})
        return {"ok": True, "task": db.get_task(task_id), "completed_task_ids": closed_ids, "counts": counts}

    @app.post("/api/tasks/{task_id}/snooze")
    def api_snooze_task(task_id: int, payload: dict[str, Any]) -> dict[str, Any]:
        preset = str(payload.get("preset") or "30m")
        until_dt = compute_snooze_until(preset)
        db.snooze_task(task_id, until_dt.isoformat(timespec="seconds"))
        scheduler.remove_active_alert(task_id)
        bus.publish("reminder_updated", {"items": scheduler.get_active_alerts()})
        return {"ok": True, "next_remind_at": until_dt.isoformat(timespec="seconds")}

    @app.post("/api/tasks/{task_id}/push-outlook")
    def api_push_task_to_outlook(task_id: int) -> dict[str, Any]:
        task = db.get_task(task_id)
        if not task:
            raise HTTPException(404, "Không tìm thấy công việc.")
        accounts = db.list_accounts(only_enabled=True)
        classic_acc = next((a for a in accounts if a["connector_type"] == "classic_com"), None)
        if classic_acc:
            conn = sync_service.get_connector_for_account(classic_acc)
            if conn:
                res = conn.push_reminder_to_client(task, data_dir / "temp_extract")
                db.update_task(task_id, synced_to_outlook=True)
                return res
        ics_file = build_ics_calendar_file(task, data_dir / "temp_extract" / f"task_{task_id}.ics")
        open_file_or_url_on_windows(str(ics_file))
        db.update_task(task_id, synced_to_outlook=True)
        return {"ok": True, "mode": "ics", "path": str(ics_file)}

    @app.get("/api/reminders/active")
    def api_active_reminders() -> dict[str, Any]:
        return {"ok": True, "items": scheduler.get_active_alerts()}

    @app.post("/api/reminders/test-popup")
    def api_test_reminder_popup() -> dict[str, Any]:
        open_tasks = db.list_tasks(status_filter="open", limit=3)
        sample = open_tasks or [
            {
                "id": 0,
                "title": "Nhắc hẹn mẫu: Kiểm tra đơn hàng & phản hồi khách",
                "customer_name": "Khách hàng VIP",
                "email_subject": "Kiểm tra chuông & cửa sổ nhắc việc nổi",
                "priority": "urgent",
                "due_at": datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds"),
            }
        ]
        _on_due(sample)
        return {"ok": True, "count": len(sample)}

    # ---------------- Reply Templates & Daily Briefing ----------------
    @app.get("/api/templates")
    def api_list_templates() -> dict[str, Any]:
        return {"ok": True, "templates": db.list_reply_templates()}

    @app.post("/api/templates")
    def api_upsert_template(payload: dict[str, Any]) -> dict[str, Any]:
        tid = db.upsert_reply_template(
            title=str(payload.get("title") or "Mẫu câu mới"),
            language=str(payload.get("language") or "vi"),
            body_template=str(payload.get("body_template") or ""),
            template_id=int(payload["id"]) if payload.get("id") else None,
        )
        return {"ok": True, "template_id": tid, "templates": db.list_reply_templates()}

    @app.delete("/api/templates/{template_id}")
    def api_delete_template(template_id: int) -> dict[str, Any]:
        db.delete_reply_template(template_id)
        return {"ok": True}

    # ---------------- Contacts, Contact Groups, Quick Steps & Direct Mail Send ----------------
    @app.get("/api/contacts")
    def api_list_contacts(
        q: str = "",
        entity_type: str = "",
        customer_id: int | None = None,
        limit: int = 300,
    ) -> dict[str, Any]:
        items = db.list_contacts(q=q, entity_type=entity_type, customer_id=customer_id, limit=limit)
        if not items and not q and not entity_type and customer_id is None:
            s = load_settings(data_dir)
            db.harvest_contacts_from_emails(s.my_emails)
            items = db.list_contacts(limit=limit)
        return {"ok": True, "contacts": items}

    @app.post("/api/contacts")
    def api_upsert_contact(payload: dict[str, Any]) -> dict[str, Any]:
        cid = db.upsert_contact(
            email=str(payload.get("email") or ""),
            name=str(payload.get("name") or ""),
            company_name=str(payload.get("company_name") or ""),
            customer_id=int(payload["customer_id"]) if payload.get("customer_id") else None,
            entity_type=str(payload.get("entity_type") or "customer"),
            department=str(payload.get("department") or ""),
            source="manual",
        )
        return {"ok": True, "contact_id": cid}

    @app.delete("/api/contacts/{contact_id}")
    def api_delete_contact(contact_id: int) -> dict[str, Any]:
        db.delete_contact(contact_id)
        return {"ok": True}

    @app.get("/api/contact-groups")
    def api_list_contact_groups() -> dict[str, Any]:
        return {"ok": True, "contact_groups": db.list_contact_groups()}

    @app.post("/api/contact-groups")
    def api_upsert_contact_group(payload: dict[str, Any]) -> dict[str, Any]:
        gid = db.upsert_contact_group(
            group_name=str(payload.get("group_name") or ""),
            members=list(payload.get("members") or []),
            customer_id=int(payload["customer_id"]) if payload.get("customer_id") else None,
            department=str(payload.get("department") or ""),
            notes=str(payload.get("notes") or ""),
            group_id=int(payload["id"]) if payload.get("id") else None,
        )
        return {"ok": True, "group_id": gid, "contact_groups": db.list_contact_groups()}

    @app.delete("/api/contact-groups/{group_id}")
    def api_delete_contact_group(group_id: int) -> dict[str, Any]:
        db.delete_contact_group(group_id)
        return {"ok": True}

    @app.get("/api/quick-steps")
    def api_list_quick_steps() -> dict[str, Any]:
        return {"ok": True, "quick_steps": db.list_quick_steps()}

    @app.post("/api/quick-steps")
    def api_upsert_quick_step(payload: dict[str, Any]) -> dict[str, Any]:
        qid = db.upsert_quick_step(
            title=str(payload.get("title") or ""),
            action_type=str(payload.get("action_type") or "compose"),
            contact_group_id=int(payload["contact_group_id"]) if payload.get("contact_group_id") else None,
            to_emails=list(payload.get("to_emails") or []),
            cc_emails=list(payload.get("cc_emails") or []),
            subject_template=str(payload.get("subject_template") or ""),
            body_template=str(payload.get("body_template") or ""),
            mark_handled=bool(payload.get("mark_handled", True)),
            department_tag=str(payload.get("department_tag") or ""),
            quick_step_id=int(payload["id"]) if payload.get("id") else None,
        )
        return {"ok": True, "quick_step_id": qid, "quick_steps": db.list_quick_steps()}

    @app.delete("/api/quick-steps/{quick_step_id}")
    def api_delete_quick_step(quick_step_id: int) -> dict[str, Any]:
        db.delete_quick_step(quick_step_id)
        return {"ok": True}

    @app.post("/api/outlook/sync-contacts-quicksteps")
    def api_sync_outlook_contacts_quicksteps(payload: dict[str, Any] | None = None) -> dict[str, Any]:
        body = payload or {}
        s = load_settings(data_dir)
        report = sync_outlook_contacts_and_quicksteps(
            db=db,
            my_emails=s.my_emails,
            read_outlook_members_with_confirm=bool(body.get("read_outlook_members", False)),
        )
        return {
            **report,
            "contact_groups": db.list_contact_groups(),
            "quick_steps": db.list_quick_steps(),
            "contacts_count": len(db.list_contacts(limit=1000)),
        }

    @app.post("/api/mail/discover-smtp")
    def api_discover_smtp(payload: dict[str, Any] | None = None) -> dict[str, Any]:
        body = payload or {}
        s = load_settings(data_dir)
        hint = str(body.get("email_address") or (s.my_emails[0] if s.my_emails else ""))
        return discover_smtp_settings(hint)

    @app.post("/api/mail/send")
    async def api_send_mail(request: Request) -> dict[str, Any]:
        ctype = (request.headers.get("content-type") or "").lower()
        att_list: list[tuple[str, bytes, str]] = []
        if "multipart/form-data" in ctype or "application/x-www-form-urlencoded" in ctype:
            form = await request.form()
            to_raw = str(form.get("to") or "")
            cc_raw = str(form.get("cc") or "")
            bcc_raw = str(form.get("bcc") or "")
            subj = str(form.get("subject") or "")
            btxt = str(form.get("body_text") or "")
            rep_raw = str(form.get("reply_to_email_id") or "").strip()
            grp_raw = str(form.get("contact_group_id") or "").strip()
            reply_eid = int(rep_raw) if rep_raw.isdigit() else None
            group_id = int(grp_raw) if grp_raw.isdigit() else None
            for uf in form.getlist("attachments"):
                if hasattr(uf, "read"):
                    raw_b = await uf.read()
                    att_list.append((getattr(uf, "filename", "") or "attachment.bin", raw_b, getattr(uf, "content_type", "") or ""))
        else:
            payload = await request.json()
            to_raw = str(payload.get("to") or "")
            cc_raw = str(payload.get("cc") or "")
            bcc_raw = str(payload.get("bcc") or "")
            subj = str(payload.get("subject") or "")
            btxt = str(payload.get("body_text") or "")
            reply_eid = int(payload["reply_to_email_id"]) if payload.get("reply_to_email_id") else None
            group_id = int(payload["contact_group_id"]) if payload.get("contact_group_id") else None

        try:
            s = load_settings(data_dir)
            res = send_email_from_app(
                db=db,
                settings=s,
                to_raw=to_raw,
                cc_raw=cc_raw,
                bcc_raw=bcc_raw,
                subject=subj,
                body_text=btxt,
                attachments=att_list,
                reply_to_email_id=reply_eid,
                contact_group_id=group_id,
            )
            scheduler.remove_active_alerts(res.get("closed_task_ids") or [])
            counts = db.get_dashboard_counts()
            bus.publish("counts_updated", counts)
            bus.publish("reminder_updated", {"items": scheduler.get_active_alerts()})
            return {**res, "counts": counts}
        except ValueError as exc:
            raise HTTPException(400, str(exc)) from exc
        except Exception as exc:
            raise HTTPException(500, f"Gửi email thất bại: {exc}") from exc

    @app.get("/api/briefing")
    def api_daily_briefing() -> dict[str, Any]:
        from outlook_assistant.db import normalize_iso_utc

        now_utc = normalize_iso_utc(datetime.now(timezone.utc).isoformat())
        counts = db.get_dashboard_counts(now_utc)
        open_tasks = db.list_tasks(status_filter="open", limit=20)
        overdue = [t for t in open_tasks if t.get("due_at") and str(t["due_at"]) < now_utc]
        upcoming = [t for t in open_tasks if not (t.get("due_at") and str(t["due_at"]) < now_utc)][:10]
        unreplied_emails = db.list_emails(view="unreplied", limit=10)
        top_customers = db.list_customers_with_stats()[:8]
        return {
            "ok": True,
            "generated_at": now_utc,
            "counts": counts,
            "overdue_tasks": overdue,
            "upcoming_tasks": upcoming,
            "unreplied_emails": unreplied_emails,
            "top_customers": top_customers,
        }

    # ---------------- In-App Self-Update (GitHub Releases) ----------------
    @app.get("/api/update/check")
    def api_update_check() -> dict[str, Any]:
        try:
            return updater.check_latest_release()
        except Exception as exc:
            raise HTTPException(502, str(exc)) from exc

    @app.get("/api/update/status")
    def api_update_status() -> dict[str, Any]:
        return updater.get_status()

    @app.post("/api/update/install")
    def api_update_install(payload: dict[str, Any] | None = None) -> dict[str, Any]:
        force = bool((payload or {}).get("force", False))
        return updater.start_download_and_install(force_reinstall=force)

    return app
