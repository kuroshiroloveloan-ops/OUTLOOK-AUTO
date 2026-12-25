# Outlook Work Assistant Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Build a portable, multi-user, multi-Outlook-version Windows desktop application (`OutlookWorkAssistant.exe`) that reads & analyzes Outlook emails (without altering the user's mailbox), extracts tasks & appointments, prevents missed replies/follow-ups, groups emails by customer, provides manual batch attachment & email downloads, and delivers persistent floating Windows reminders.

**Architecture:** A Python 3.12 application embedding a loopback `FastAPI` + `SQLite (WAL + FTS5)` backend inside a `PyWebView (Edge WebView2)` desktop shell with `pystray` Windows System Tray and an Always-on-Top floating reminder window. Mail access goes through a unified `MailConnector` layer supporting Classic Outlook 2013–365 (32/64-bit late-bound STA COM worker with 3-tier sync and Object Model Guard circuit-breaker), New Outlook `olk.exe` / universal mailboxes (`DirectImapConnector` + optional `GraphOAuthConnector`), and local `.eml`/`.msg` file import.

**Tech Stack:** Python `>=3.12` (`uv`), `fastapi`, `uvicorn`, `pywebview`, `pywin32`, `pystray`, `pillow`, `openpyxl`, `pypdf`, `python-docx`, `extract-msg`, `httpx`, `pytest`, `pyinstaller`.

**Spec:** `docs/superpowers/specs/2026-12-25-outlook-work-assistant-design.md`

## Global Constraints

- Zero hardcoded user email addresses, company domains, PST paths, or drive letters anywhere in source code.
- Strictly non-invasive on user mailboxes: never automatically send, move, delete, or mutate `UnRead` state of source emails during background sync.
- Manual selection only for downloading attachments or exporting emails to user folders; temporary attachment text extraction must happen inside `temp_extract/` and delete the temporary file immediately in a `finally` block.
- Secrets (IMAP passwords, OAuth tokens, AI API keys) persisted on disk must be encrypted with Windows DPAPI (`CryptProtectData`) bound to the current Windows user.
- All HTTP endpoints bind strictly to `127.0.0.1` (loopback).
- Untrusted email HTML bodies must be sanitized server-side (stripping `<script>`, `<iframe>`, `<object>`, `<embed>`, `<form>`, `<meta http-equiv>`, `on*` handlers, and `javascript:`/`vbscript:`/`data:text/html` URLs) AND rendered inside `<iframe sandbox="">` on the client.
- Support both AI-assisted analysis (Google Gemini API with automatic highest-model quota discovery + OpenAI-compatible endpoints) and zero-key Offline Vietnamese/English NLP analysis.

## Review Focus

1. **Public freemail domains (`gmail.com`, `yahoo.com`, `outlook.com`, `hotmail.com`) vs. corporate domains:** Two unrelated customers emailing from `alice@gmail.com` and `bob@gmail.com` must never be merged into a single `GMAIL` customer profile, whereas `a@pioneer-corp.com` and `b@pioneer-corp.com` must group under `PIONEER CORP`. (Pinned in Task 3).
2. **Teammate replies on CC threads & weekend off-hours arrivals:** When a colleague (`colleague@mycompany.com`, not in `my_emails`) replies to an external customer thread where the user is CC'd, `reply_state` must transition to `teammate_replied` rather than raising a false `unreplied` alarm; and an email arriving Saturday 17:25 under `08:00–17:30 Mon–Sat` working hours must not become overdue on Sunday. (Pinned in Task 3).
3. **Malicious or malformed attachment filenames & duplicate filenames during manual batch download:** An attachment named `..\..\evil.exe` or `PO:2026/12*draft?.xlsx` or two emails containing `Invoice.pdf` downloaded into the same target folder must sanitize path traversal/illegal Windows characters (`<>:"/\|?*` and reserved `CON`/`NUL` names) and suffix `Invoice (1).pdf` without overwriting. (Pinned in Task 5).
4. **Outlook Classic COM Object Model Guard hang / `E_ABORT` (`-2147467260`) on PCs with expired antivirus:** When Tầng 2 detail hydration times out or receives `E_ABORT` twice consecutively, the circuit-breaker must trip `oom_guarded = True`, preserve Tầng 1 `GetTable()` headers/previews, and stop background detail polling without hanging the app. (Pinned in Task 4).
5. **Untrusted XSS payloads inside HTML email bodies (`<img src=x onerror=alert(1)>`, `<a href="javascript:alert(1)">`, `<script>`):** Server-side `sanitize_email_html` must strip every executable tag, event attribute, and `javascript:` URI while preserving readable tables and formatting. (Pinned in Task 1).

---

### Task 1: Project Scaffolding, Multi-User Config, DPAPI Security & HTML Sanitizer

**Files:**
- Create: `pyproject.toml`, `.gitignore`, `src/outlook_assistant/__init__.py`, `src/outlook_assistant/config.py`, `src/outlook_assistant/security.py`, `src/outlook_assistant/models.py`
- Test: `tests/test_config_and_security.py`

**Interfaces:**
- Produces:
  - `config.resolve_data_dir(exe_dir: Path | None = None, env: Mapping[str, str] | None = None) -> Path`
  - `config.AppSettings` dataclass with `load_settings(data_dir: Path) -> AppSettings` and `save_settings(data_dir: Path, settings: AppSettings) -> None`
  - `security.dpapi_encrypt(plaintext: str) -> str` (base64 token prefixed `dpapi:`) and `security.dpapi_decrypt(token: str) -> str`
  - `security.sanitize_email_html(raw_html: str) -> str`
  - `models`: `MailFolderInfo`, `RawMailHeader`, `RawAttachmentMeta`, `RawMailDetail`, `ExtractedTaskSpec`, `AnalysisResult`

- [ ] **Step 1: Initialize `pyproject.toml`, `.gitignore`, and install dependencies with `uv sync`**
- [ ] **Step 2: Write failing tests in `tests/test_config_and_security.py`** covering portable-flag vs `%LOCALAPPDATA%` data dir resolution, Windows DPAPI round-trip encryption (verifying ciphertext on disk does not contain plaintext secret), and `sanitize_email_html` against `<script>`, `onerror=`, `javascript:` links, and valid HTML tables.
- [ ] **Step 3: Run `uv run pytest tests/test_config_and_security.py -v` and confirm RED failure.**
- [ ] **Step 4: Implement `config.py`, `security.py`, and `models.py`.**
- [ ] **Step 5: Run `uv run pytest tests/test_config_and_security.py -v` and confirm GREEN pass.**
- [ ] **Step 6: Commit Task 1.**

---

### Task 2: SQLite WAL Storage, FTS5 Full-Text Index & Multi-Account Repository

**Files:**
- Create: `src/outlook_assistant/db.py`
- Test: `tests/test_db_and_fts.py`

**Interfaces:**
- Consumes: `models.*`, `security.dpapi_encrypt`, `security.dpapi_decrypt`
- Produces: `Database(db_path: Path)` with methods for `accounts`, `monitored_folders`, `customers`, `customer_rules`, `emails` (upsert header without wiping hydrated body/AI fields!), `attachments`, `tasks`, `reply_templates` (seeded bilingual Vietnamese/English defaults), `search_emails_fts(query: str, customer_id: int | None, limit: int)`, and `reset_profile()`.

- [ ] **Step 1: Write failing tests in `tests/test_db_and_fts.py`** verifying schema initialization, header upsert preserving already-hydrated `body_text` & `ai_summary`, FTS5 full-text search across Vietnamese diacritics in email body + `attachments.extracted_text`, encrypted account secret storage, and task snooze/completion state transitions.
- [ ] **Step 2: Run `uv run pytest tests/test_db_and_fts.py -v` and confirm RED failure.**
- [ ] **Step 3: Implement `src/outlook_assistant/db.py`.**
- [ ] **Step 4: Run `uv run pytest -v` and confirm GREEN pass.**
- [ ] **Step 5: Commit Task 2.**

---

### Task 3: Customer Grouping Engine, Business-Hours SLA Clock & Bidirectional Thread Follow-up Tracker

**Files:**
- Create: `src/outlook_assistant/customer_resolver.py`, `src/outlook_assistant/business_hours.py`, `src/outlook_assistant/followup_tracker.py`
- Test: `tests/test_customer_and_sla.py`

**Interfaces:**
- Consumes: `db.Database`, `config.AppSettings`
- Produces:
  - `customer_resolver.classify_participants_and_resolve_customer(db, sender_email, sender_name, to_list, cc_list, subject, my_emails, internal_domains) -> ResolvedMailIdentity` (`direction`, `is_direct_to_me`, `customer_id`, `external_emails`)
  - `customer_resolver.merge_customers(db, target_customer_id: int, source_customer_id: int) -> None`
  - `business_hours.add_working_hours(start_dt: datetime, hours: float, schedule: WorkingSchedule) -> datetime`
  - `business_hours.working_hours_elapsed(start_dt: datetime, now_dt: datetime, schedule: WorkingSchedule) -> float`
  - `followup_tracker.normalize_thread_key(subject: str, customer_id: int | None) -> str`
  - `followup_tracker.recompute_thread_states_and_sla_tasks(db: Database, settings: AppSettings, now_dt: datetime) -> dict[str, int]`

- [ ] **Step 1: Write failing tests in `tests/test_customer_and_sla.py`** pinning corporate domain grouping vs. public freemail isolation (`gmail.com`), manual subject/domain rules (forwarder mapped to customer), `outbound_teammate` reply clearing `unreplied`, CC-only non-alarm default, `Sent` mail triggering `waiting_reply` follow-up task, and Saturday evening -> Monday morning working-hours SLA calculation.
- [ ] **Step 2: Run `uv run pytest tests/test_customer_and_sla.py -v` and confirm RED failure.**
- [ ] **Step 3: Implement `customer_resolver.py`, `business_hours.py`, and `followup_tracker.py`.**
- [ ] **Step 4: Run `uv run pytest -v` and confirm GREEN pass.**
- [ ] **Step 5: Commit Task 3.**

---

### Task 4: Attachment Text Extractor, Offline Vietnamese/English NLP & Gemini/OpenAI AI Analyzer

**Files:**
- Create: `src/outlook_assistant/attachment_reader.py`, `src/outlook_assistant/analyzer.py`
- Test: `tests/test_attachment_and_analyzer.py`

**Interfaces:**
- Consumes: `models.ExtractedTaskSpec`, `models.AnalysisResult`, `config.AppSettings`
- Produces:
  - `attachment_reader.is_inline_signature_noise(filename: str, size_bytes: int, content_id: str | None) -> bool`
  - `attachment_reader.extract_text_from_file(file_path: Path, max_chars: int = 10000) -> str` (supports `.pdf`, `.xlsx`/`.xlsm`, `.docx`, `.txt`/`.csv`)
  - `attachment_reader.extract_with_temp_cleanup(temp_dir: Path, filename: str, loader_fn: Callable[[Path], None]) -> str` (guarantees file deletion in `finally`)
  - `analyzer.analyze_email_offline(subject: str, body_text: str, attachment_texts: str, direction: str, received_at: datetime) -> AnalysisResult`
  - `analyzer.detect_best_gemini_model(api_key: str, base_url: str | None = None, provider: str = "gemini", client: httpx.Client | None = None) -> dict`
  - `analyzer.analyze_email(settings: AppSettings, email_payload: dict, client: httpx.Client | None = None) -> AnalysisResult` (uses configured AI with automatic fallback to `analyze_email_offline` on missing key or network/quota error)

- [ ] **Step 1: Write failing tests in `tests/test_attachment_and_analyzer.py`** testing real generated `.xlsx`, `.docx`, and `.pdf` extraction + temp file cleanup verification, inline `<15KB` signature image detection, offline Vietnamese/English deadline & PO extraction (`"Vui lòng gửi báo giá đơn PO-2026-99 trước 16:00 ngày mai"`, newsletter skipping), and Gemini model ranking/quota fallback + JSON response parsing.
- [ ] **Step 2: Run `uv run pytest tests/test_attachment_and_analyzer.py -v` and confirm RED failure.**
- [ ] **Step 3: Implement `attachment_reader.py` and `analyzer.py`.**
- [ ] **Step 4: Run `uv run pytest -v` and confirm GREEN pass.**
- [ ] **Step 5: Commit Task 4.**

---

### Task 5: Multi-Version Mail Connectors (Classic COM Worker, Direct IMAP, Graph OAuth, File Import) & Manual Exporters

**Files:**
- Create: `src/outlook_assistant/connectors/__init__.py`, `src/outlook_assistant/connectors/base.py`, `src/outlook_assistant/connectors/classic_com.py`, `src/outlook_assistant/connectors/imap_direct.py`, `src/outlook_assistant/connectors/graph_oauth.py`, `src/outlook_assistant/connectors/file_importer.py`, `src/outlook_assistant/exporters.py`
- Test: `tests/test_connectors_and_exporters.py`

**Interfaces:**
- Consumes: `models.*`, `security.sanitize_email_html`
- Produces:
  - `base.detect_outlook_environment() -> dict` (probes Classic `Outlook.Application` availability, running `OUTLOOK.EXE`, and New Outlook `olk.exe` / Appx)
  - `base.MailConnector` base interface
  - `classic_com.ClassicOutlookComConnector` + `classic_com.run_com_worker_cli()` (persistent/timeout-guarded STA subprocess worker supporting `Outlook 2013–365` x86/x64, `Folder.GetTable()` Tầng 1, `GetItemFromID` Tầng 2 with 2-strike OOM Guard circuit-breaker, `.Display()`, Reply draft injection above signature, Calendar/Task creation, `.msg` save)
  - `imap_direct.DirectImapConnector` (IMAP4_SSL, `UID` sync, MIME UTF-8 / Windows-1258 / Quoted-Printable decoding, attachment streaming)
  - `graph_oauth.GraphOAuthConnector` (OAuth2 Device-Code/PKCE token exchange & Graph `/me/mailFolders` reader for M365 on New Outlook)
  - `file_importer.import_mail_files(paths: list[Path]) -> list[RawMailDetail]` (`.eml` and `.msg`)
  - `exporters.sanitize_windows_filename(name: str) -> str`
  - `exporters.resolve_collision_safe_path(dest_dir: Path, filename: str) -> Path`
  - `exporters.batch_download_attachments(...) -> BatchExportReport`
  - `exporters.batch_export_emails(..., fmt: Literal["eml", "msg", "html", "xlsx"]) -> BatchExportReport`
  - `exporters.build_ics_calendar_file(task: dict, dest_path: Path) -> Path`

- [ ] **Step 1: Write failing tests in `tests/test_connectors_and_exporters.py`** testing path-traversal/illegal-character filename sanitization & `(1)` collision numbering, `.eml` MIME parsing (Vietnamese UTF-8 + attachments) & `.eml`/`.html`/`.ics`/`.xlsx` export generation, IMAP MIME fetch parser, and Classic COM circuit-breaker tripping after 2 consecutive timeouts/`E_ABORT` errors without losing Tầng 1 data.
- [ ] **Step 2: Run `uv run pytest tests/test_connectors_and_exporters.py -v` and confirm RED failure.**
- [ ] **Step 3: Implement `connectors/*` and `exporters.py`.**
- [ ] **Step 4: Run `uv run pytest -v` and confirm GREEN pass.**
- [ ] **Step 5: Commit Task 5.**

---

### Task 6: 3-Tier Sync Orchestrator, Persistent Reminder Scheduler & FastAPI REST/SSE Server

**Files:**
- Create: `src/outlook_assistant/sync_service.py`, `src/outlook_assistant/scheduler.py`, `src/outlook_assistant/webapp/__init__.py`, `src/outlook_assistant/webapp/app.py`
- Test: `tests/test_sync_and_scheduler.py`, `tests/test_webapp_api.py`

**Interfaces:**
- Consumes: `db.Database`, `connectors.*`, `customer_resolver`, `attachment_reader`, `analyzer`, `followup_tracker`, `exporters`
- Produces:
  - `sync_service.SyncService`: executes Tầng 1 fast header sync, Tầng 2a bounded detail hydration (default 90 days, `0` AI tokens, respects OOM circuit-breaker), Tầng 2b AI/NLP analysis (default 7 days + manual batch scan), and `recompute_thread_states_and_sla_tasks`.
  - `scheduler.ReminderScheduler`: background loop evaluating `next_remind_at <= now`, emitting due/overdue escalation events (re-nudging overdue pending tasks every `repeat_minutes`), snooze (`15m`, `60m`, `tomorrow_morning`), complete, and optional Windows chime.
  - `webapp.app.create_app(data_dir: Path, desktop_bridge: DesktopBridge | None = None) -> FastAPI`: full REST API for onboarding wizard, environment detection, folder discovery, mail list/detail/search, customer merge/rules, attachment gallery & manual batch download, email batch export (`.eml`/`.msg`/`.html`/`.xlsx`), task/appointment CRUD + snooze + push to Outlook/ICS, AI model detection, reply templates & open-in-Outlook draft, daily briefing, and SSE `/api/events`.

- [ ] **Step 1: Write failing tests in `tests/test_sync_and_scheduler.py` and `tests/test_webapp_api.py`** exercising end-to-end 3-tier sync with a fake connector (verifying >7-day old emails are indexed & hydrated within 90 days without burning AI calls, while <=7-day emails get tasks extracted), overdue reminder escalation & snooze math, and FastAPI endpoints (`TestClient`) for onboarding, customer merge, manual attachment download to a chosen temp directory, email export, and task completion.
- [ ] **Step 2: Run `uv run pytest tests/test_sync_and_scheduler.py tests/test_webapp_api.py -v` and confirm RED failure.**
- [ ] **Step 3: Implement `sync_service.py`, `scheduler.py`, and `webapp/app.py`.**
- [ ] **Step 4: Run `uv run pytest -v` and confirm GREEN pass.**
- [ ] **Step 5: Commit Task 6.**

---

### Task 7: Modern Desktop UI (`index.html`, `popup.html`, `styles.css`, `app.js`) & Windows Desktop Shell (`PyWebView` + System Tray + Floating Reminder Popup)

**Files:**
- Create: `src/outlook_assistant/webapp/static/index.html`, `src/outlook_assistant/webapp/static/popup.html`, `src/outlook_assistant/webapp/static/styles.css`, `src/outlook_assistant/webapp/static/app.js`, `src/outlook_assistant/desktop_shell.py`, `outlook_assistant_launcher.py`, `Chay_Tro_Ly_Outlook.bat`
- Modify: `tests/test_webapp_api.py` (static asset & CSP/sandbox verification tests)

**Interfaces:**
- Consumes: `webapp.app.create_app`, `scheduler.ReminderScheduler`, `sync_service.SyncService`, `connectors.classic_com.run_com_worker_cli`
- Produces:
  - Complete Vietnamese productivity UI following **UI/UX Pro Max** tokens (Teal `#0F766E` / `#0D9488`, crisp slate cards, Light/Dark mode toggle, inline SVG icons, accessible focus rings) and **Modern Web Guidance** (native `<dialog closedby="any">` with coordinate-based light-dismiss fallback, `<iframe sandbox="">` email viewer):
    1. First-Run 3-Step Onboarding Wizard (Outlook Classic / Direct IMAP / Graph OAuth / `.eml`/`.msg` import, folder tree picker, auto-filled `my_emails` & `internal_domains`, AI or Offline mode).
    2. 3-Column Main Workspace: Left sidebar (Daily Overview, Unreplied, Waiting Follow-up, Calendar/Deadlines, All Attachments Gallery, Customer Profiles with search & merge dialog); Center pane (Search bar, filters, multi-select checkboxes + floating Manual Batch Download/Export/AI-Scan toolbar); Right pane (AI Summary & extracted POs, manual attachment checkboxes + download button, linked Tasks/Appointments + 1-click Outlook Calendar/ICS push, AI Reply Draft + bilingual Templates + 1-click Open Reply in Outlook, and sandboxed original mail reader).
    3. Daily Briefing Modal & Settings Modal (AI key + `"⚡ Tự dò Model Gemini cao nhất"`, working hours, sync windows, profile reset).
  - `popup.html` + Always-on-Top floating bottom-right Windows Reminder Popup window (`420x260`) with `✓ Đã xong`, `⏰ Hoãn 15p / 1h / Mai 08:30`, `✉ Mở Mail`, and chime sound.
  - `desktop_shell.py` + `outlook_assistant_launcher.py` supporting `--com-worker` subprocess mode, `--smoke-test` headless verification mode, single-instance focus restore, native Windows folder-picker dialog (`select_download_folder`), and `pystray` System Tray lifecycle.

- [ ] **Step 1: Add failing UI & desktop bridge tests in `tests/test_webapp_api.py`** verifying static routes (`/`, `/popup`, `/static/styles.css`, `/static/app.js`), native `<dialog` markup without anti-pattern `role="dialog"`, sandboxed `<iframe` viewer presence, and `--com-worker` CLI dispatch.
- [ ] **Step 2: Run `uv run pytest tests/test_webapp_api.py -v` and confirm RED failure.**
- [ ] **Step 3: Implement `static/styles.css`, `static/index.html`, `static/popup.html`, `static/app.js`, `desktop_shell.py`, `outlook_assistant_launcher.py`, and `Chay_Tro_Ly_Outlook.bat`.**
- [ ] **Step 4: Run `uv run pytest -v` and `--smoke-test` in source mode to verify live PyWebView window startup and DOM rendering.**
- [ ] **Step 5: Commit Task 7.**

---

### Task 8: Portable `.exe` Packaging (`PyInstaller`), Live Outlook Classic Verification, Whole-Branch Review & GitHub Push (`OUTLOOK-AUTO`)

**Files:**
- Create: `outlook_work_assistant.spec`, `Build_Portable_EXE.bat`, `README.md`

- [ ] **Step 1: Create `outlook_work_assistant.spec`, `Build_Portable_EXE.bat`, and bilingual/Vietnamese user & multi-machine deployment `README.md`.**
- [ ] **Step 2: Build the standalone Windows portable executable (`dist/OutlookWorkAssistant/OutlookWorkAssistant.exe`) via `uv run pyinstaller --noconfirm outlook_work_assistant.spec`.**
- [ ] **Step 3: Execute live verification against the active Classic Outlook on this machine** (testing non-invasive store & folder discovery across all stores, Tầng 1 `GetTable()` sync, customer resolution, task extraction, manual export to a temporary test directory, and running `dist/OutlookWorkAssistant/OutlookWorkAssistant.exe --smoke-test` to verify the frozen `.exe` boots its embedded server and renders WebView2 cleanly).
- [ ] **Step 4: Commit all packaging & documentation files, dispatch an independent whole-branch Code Reviewer subagent (`requesting-code-review`), fix any Critical/Important findings via RED->GREEN TDD, re-verify full test suite + `.exe` smoke test, and push `main` to `https://github.com/kuroshiroloveloan-ops/OUTLOOK-AUTO.git`.**
