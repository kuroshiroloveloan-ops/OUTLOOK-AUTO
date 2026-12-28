from __future__ import annotations

from datetime import datetime, timezone
import json
from pathlib import Path
import re
import sqlite3
import threading
from typing import Any
import unicodedata

from outlook_assistant.models import RawAttachmentMeta, RawMailDetail, RawMailHeader
from outlook_assistant.security import dpapi_decrypt, dpapi_encrypt, sanitize_email_html

_DEFAULT_TEMPLATES = [
    (
        "Xác nhận đã nhận yêu cầu (Tiếng Việt)",
        "vi",
        "Chào Anh/Chị,\n\nMình đã nhận được email và thông tin đính kèm của bên mình. Mình đang kiểm tra chi tiết với bộ phận liên quan và sẽ phản hồi lại Anh/Chị sớm nhất.\n\nTrân trọng,",
    ),
    (
        "Gửi báo giá / chứng từ (Tiếng Việt)",
        "vi",
        "Chào Anh/Chị,\n\nMình xin gửi đính kèm hồ sơ / báo giá theo yêu cầu của Quý công ty. Nhờ Anh/Chị kiểm tra và xác nhận lại giúp mình nhé.\n\nTrân trọng,",
    ),
    (
        "Nhắc xác nhận đơn / lịch hàng (Follow-up TV)",
        "vi",
        "Chào Anh/Chị,\n\nMình xin phép hỏi thăm tiến độ kiểm tra nội dung ở email trước để bên mình chủ động sắp xếp kế hoạch kịp tiến độ cho bên mình ạ.\n\nTrân trọng,",
    ),
    (
        "Acknowledge Receipt (English)",
        "en",
        "Dear Team,\n\nThank you for your email. We have safely received your message and documents, and we are reviewing the details now. We will get back to you with a confirmation shortly.\n\nBest regards,",
    ),
    (
        "Polite Follow-up on Pending Confirmation (English)",
        "en",
        "Dear Team,\n\nI hope you are having a great week. Just following up gently on our previous email regarding the schedule/documents below. Could you kindly confirm at your earliest convenience so we can lock in the arrangement on time?\n\nBest regards,",
    ),
]


def _now_iso() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


_COMBINING_MARKS_RE = re.compile(r"[\u0300-\u036f]+")


def _build_vi_fold_pair() -> tuple[str, str]:
    src_chars: list[str] = []
    dst_chars: list[str] = []
    for cp in list(range(0x0041, 0x005B)) + list(range(0x00C0, 0x0250)) + list(range(0x1E00, 0x1F00)):
        ch = chr(cp)
        low = ch.lower().replace("đ", "d")
        stripped = "".join(c for c in unicodedata.normalize("NFD", low) if unicodedata.category(c) != "Mn")
        if stripped != ch and len(stripped) == 1:
            src_chars.append(ch)
            dst_chars.append(stripped)
    return ("".join(src_chars), "".join(dst_chars))


_VI_FOLD_TABLE = str.maketrans(*_build_vi_fold_pair())


def _fold_vi_text(text: str) -> str:
    if not text:
        return ""
    if text.isascii():
        return text.lower()
    folded = text.translate(_VI_FOLD_TABLE)
    if folded.isascii():
        return folded
    return _COMBINING_MARKS_RE.sub("", folded)


def _parse_search_tokens(query: str) -> list[str]:
    if not query or not query.strip():
        return []
    tokens: list[str] = []

    def _consume_quote(m: re.Match[str]) -> str:
        phrase = m.group(1).strip()
        if phrase:
            tokens.append(phrase)
        return " "

    remainder = re.sub(r'"([^"]+)"', _consume_quote, query)
    for w in remainder.split():
        clean = w.strip()
        if clean:
            tokens.append(clean)
    return tokens


def _matches_all_word_tokens(haystack: str, tokens: list[str]) -> bool:
    if not tokens:
        return True
    if not haystack:
        return False
    hay_low = haystack.lower()
    hay_fold: str | None = None
    for tok in tokens:
        t_low = tok.lower()
        t_fold = _fold_vi_text(t_low)
        has_explicit_diacritic = t_low != t_fold
        if has_explicit_diacritic:
            if t_low not in hay_low:
                return False
        else:
            if hay_fold is None:
                hay_fold = _fold_vi_text(hay_low)
            if t_fold not in hay_fold:
                return False
    return True


def _build_search_snippet(
    body_text: str,
    att_names: str,
    att_texts: str,
    tokens: list[str],
    existing_preview: str,
) -> str:
    if not tokens:
        return ""
    if existing_preview and _matches_all_word_tokens(existing_preview, tokens):
        return ""
    for prefix, raw_src in (
        ("", body_text or ""),
        ("[Trong file] ", f"{att_names or ''} {att_texts or ''}"),
    ):
        src = raw_src[:65000]
        if not src or not src.strip():
            continue
        src_low = src.lower()
        src_fold: str | None = None
        best_idx = -1
        for tok in tokens:
            t_low = tok.lower()
            t_fold = _fold_vi_text(t_low)
            if t_low != t_fold:
                idx = src_low.find(t_low)
            else:
                idx = src_low.find(t_low)
                if idx < 0:
                    if src_fold is None:
                        src_fold = _fold_vi_text(src_low)
                    idx = src_fold.find(t_fold)
            if idx >= 0:
                best_idx = idx
                break
        if best_idx >= 0:
            approx = min(max(0, best_idx), max(0, len(src) - 1))
            win_start = max(0, approx - 52)
            win_end = min(len(src), approx + 115)
            window = re.sub(r"\s+", " ", src[win_start:win_end]).strip()
            if window:
                prefix_dots = "…" if win_start > 0 else ""
                suffix_dots = "…" if win_end < len(raw_src.rstrip()) else ""
                return f"{prefix}{prefix_dots}{window[:145].strip()}{suffix_dots}"
    return ""


def _matches_any_contact_token(haystack: str, raw_filter: str) -> bool:
    parts = [p.strip() for p in re.split(r"[;,]+", raw_filter or "") if p.strip()]
    if not parts:
        return True
    if not haystack:
        return False
    hay_low = haystack.lower()
    hay_fold = _fold_vi_text(hay_low)
    for p in parts:
        p_low = p.lower()
        p_fold = _fold_vi_text(p_low)
        if p_low != p_fold:
            if p_low in hay_low:
                return True
        elif p_fold in hay_fold:
            return True
    return False


def normalize_iso_utc(ts_str: str) -> str:
    """Canonicalize any ISO-8601 timestamp (Z, +07:00, .000Z, or naive local) to UTC YYYY-MM-DDTHH:MM:SSZ."""
    s = (ts_str or "").strip()
    if not s:
        return ""
    local_tz = datetime.now(timezone.utc).astimezone().tzinfo or timezone.utc
    try:
        if len(s) == 10 and s[4] == "-" and s[7] == "-":
            dt = datetime.fromisoformat(f"{s}T00:00:00").replace(tzinfo=local_tz)
        else:
            dt = datetime.fromisoformat(s.replace("Z", "+00:00"))
            if dt.tzinfo is None:
                dt = dt.replace(tzinfo=local_tz)
        return dt.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    except Exception:
        return s


def _local_day_bounds_utc(day_yyyy_mm_dd: str) -> tuple[str, str]:
    local_tz = datetime.now(timezone.utc).astimezone().tzinfo or timezone.utc
    start_local = datetime.fromisoformat(f"{day_yyyy_mm_dd[:10]}T00:00:00").replace(tzinfo=local_tz)
    end_local = datetime.fromisoformat(f"{day_yyyy_mm_dd[:10]}T23:59:59").replace(tzinfo=local_tz)
    return (
        start_local.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        end_local.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
    )


class Database:
    def __init__(self, db_path: Path) -> None:
        self.db_path = Path(db_path)
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self._lock = threading.RLock()
        self._read_local = threading.local()
        self._read_conns_lock = threading.Lock()
        self._read_conns: list[sqlite3.Connection] = []
        self._closed = False
        self._conn = sqlite3.connect(str(self.db_path), check_same_thread=False)
        self._conn.row_factory = sqlite3.Row
        with self._lock:
            self._conn.execute("PRAGMA journal_mode=WAL;")
            self._conn.execute("PRAGMA synchronous=NORMAL;")
            self._conn.execute("PRAGMA cache_size=-65536;")
            self._conn.execute("PRAGMA temp_store=MEMORY;")
            self._conn.execute("PRAGMA foreign_keys=ON;")
            self._conn.execute("PRAGMA busy_timeout=5000;")
            self._init_schema()
            self._seed_defaults()
            self._light_email_cols = ", ".join(
                f"e.{r[1]}"
                for r in self._conn.execute("PRAGMA table_info(emails)").fetchall()
                if r[1] not in ("body_text", "body_html", "raw_meta_json")
            )

    def _get_read_conn(self) -> sqlite3.Connection:
        if self._closed or str(self.db_path) == ":memory:":
            return self._conn
        conn = getattr(self._read_local, "conn", None)
        if conn is not None:
            return conn
        with self._read_conns_lock:
            if self._closed:
                return self._conn
            c = sqlite3.connect(str(self.db_path), check_same_thread=False)
            c.row_factory = sqlite3.Row
            c.execute("PRAGMA query_only=ON;")
            c.execute("PRAGMA cache_size=-65536;")
            c.execute("PRAGMA temp_store=MEMORY;")
            c.execute("PRAGMA busy_timeout=5000;")
            self._read_conns.append(c)
            self._read_local.conn = c
            return c

    def close(self) -> None:
        with self._read_conns_lock:
            self._closed = True
            for rc in self._read_conns:
                try:
                    rc.close()
                except Exception:
                    pass
            self._read_conns.clear()
            self._read_local.__dict__.clear()
        with self._lock:
            self._conn.close()

    def _init_schema(self) -> None:
        self._conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS accounts (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                account_name TEXT NOT NULL,
                connector_type TEXT NOT NULL,
                email_address TEXT NOT NULL DEFAULT '',
                config_json TEXT NOT NULL DEFAULT '{}',
                encrypted_secret_blob TEXT NOT NULL DEFAULT '',
                enabled INTEGER NOT NULL DEFAULT 1,
                created_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS monitored_folders (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                account_id INTEGER NOT NULL REFERENCES accounts(id) ON DELETE CASCADE,
                connector_type TEXT NOT NULL,
                store_id TEXT NOT NULL DEFAULT '',
                store_name TEXT NOT NULL DEFAULT '',
                folder_id TEXT NOT NULL,
                folder_path TEXT NOT NULL,
                folder_role TEXT NOT NULL DEFAULT 'inbox',
                enabled INTEGER NOT NULL DEFAULT 1,
                last_sync_at TEXT NOT NULL DEFAULT '',
                sync_cursor TEXT NOT NULL DEFAULT '',
                UNIQUE(account_id, store_id, folder_id)
            );

            CREATE TABLE IF NOT EXISTS customers (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                display_name TEXT NOT NULL,
                primary_domain TEXT NOT NULL DEFAULT '',
                entity_type TEXT NOT NULL DEFAULT 'customer',
                default_department TEXT NOT NULL DEFAULT '',
                is_vip INTEGER NOT NULL DEFAULT 0,
                ignore_sla INTEGER NOT NULL DEFAULT 0,
                sla_reply_hours REAL NOT NULL DEFAULT 0,
                notes TEXT NOT NULL DEFAULT '',
                color_tag TEXT NOT NULL DEFAULT '#0D9488',
                created_at TEXT NOT NULL
            );
            CREATE INDEX IF NOT EXISTS idx_customers_domain ON customers(primary_domain);

            CREATE TABLE IF NOT EXISTS customer_rules (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                customer_id INTEGER NOT NULL REFERENCES customers(id) ON DELETE CASCADE,
                match_type TEXT NOT NULL, -- 'email' | 'domain' | 'subject_keyword'
                match_value TEXT NOT NULL,
                department TEXT NOT NULL DEFAULT '',
                UNIQUE(match_type, match_value)
            );

            CREATE TABLE IF NOT EXISTS emails (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                account_id INTEGER NOT NULL REFERENCES accounts(id) ON DELETE CASCADE,
                message_uid TEXT NOT NULL UNIQUE,
                connector_type TEXT NOT NULL,
                store_id TEXT NOT NULL DEFAULT '',
                folder_id TEXT NOT NULL DEFAULT '',
                entry_id TEXT NOT NULL DEFAULT '',
                internet_msg_id TEXT NOT NULL DEFAULT '',
                in_reply_to TEXT NOT NULL DEFAULT '',
                thread_key TEXT NOT NULL DEFAULT '',
                customer_id INTEGER REFERENCES customers(id) ON DELETE SET NULL,
                department TEXT NOT NULL DEFAULT '',
                direction TEXT NOT NULL DEFAULT 'inbound',
                is_direct_to_me INTEGER NOT NULL DEFAULT 1,
                subject TEXT NOT NULL DEFAULT '',
                subject_base TEXT NOT NULL DEFAULT '',
                sender_name TEXT NOT NULL DEFAULT '',
                sender_email TEXT NOT NULL DEFAULT '',
                recipients_json TEXT NOT NULL DEFAULT '{}',
                received_at TEXT NOT NULL DEFAULT '',
                is_unread INTEGER NOT NULL DEFAULT 0,
                importance INTEGER NOT NULL DEFAULT 1,
                has_attachments INTEGER NOT NULL DEFAULT 0,
                real_attachment_count INTEGER NOT NULL DEFAULT 0,
                preview_text TEXT NOT NULL DEFAULT '',
                body_text TEXT NOT NULL DEFAULT '',
                body_html TEXT NOT NULL DEFAULT '',
                body_status TEXT NOT NULL DEFAULT 'preview_only',
                ai_status TEXT NOT NULL DEFAULT 'pending',
                ai_summary TEXT NOT NULL DEFAULT '',
                ai_category TEXT NOT NULL DEFAULT '',
                ai_priority TEXT NOT NULL DEFAULT 'normal',
                needs_user_reply INTEGER NOT NULL DEFAULT 0,
                expects_their_reply INTEGER NOT NULL DEFAULT 0,
                extracted_refs_json TEXT NOT NULL DEFAULT '[]',
                suggested_reply TEXT NOT NULL DEFAULT '',
                reply_state TEXT NOT NULL DEFAULT 'none',
                user_handled INTEGER NOT NULL DEFAULT 0,
                raw_meta_json TEXT NOT NULL DEFAULT '{}'
            );
            CREATE INDEX IF NOT EXISTS idx_emails_received ON emails(received_at DESC);
            CREATE INDEX IF NOT EXISTS idx_emails_customer ON emails(customer_id, received_at DESC);
            CREATE INDEX IF NOT EXISTS idx_emails_thread ON emails(thread_key, received_at ASC);
            CREATE INDEX IF NOT EXISTS idx_emails_reply_state ON emails(reply_state);

            CREATE TABLE IF NOT EXISTS attachments (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                email_id INTEGER NOT NULL REFERENCES emails(id) ON DELETE CASCADE,
                att_index INTEGER NOT NULL,
                filename TEXT NOT NULL,
                ext TEXT NOT NULL DEFAULT '',
                size_bytes INTEGER NOT NULL DEFAULT 0,
                content_id TEXT NOT NULL DEFAULT '',
                is_inline_noise INTEGER NOT NULL DEFAULT 0,
                extracted_text TEXT NOT NULL DEFAULT '',
                sha256 TEXT NOT NULL DEFAULT '',
                UNIQUE(email_id, att_index)
            );
            CREATE INDEX IF NOT EXISTS idx_attachments_email ON attachments(email_id);

            CREATE TABLE IF NOT EXISTS attachment_text_cache (
                cache_key TEXT PRIMARY KEY,
                extracted_text TEXT NOT NULL,
                created_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS tasks (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                email_id INTEGER REFERENCES emails(id) ON DELETE CASCADE,
                customer_id INTEGER REFERENCES customers(id) ON DELETE SET NULL,
                title TEXT NOT NULL,
                description TEXT NOT NULL DEFAULT '',
                task_type TEXT NOT NULL DEFAULT 'todo',
                priority TEXT NOT NULL DEFAULT 'normal',
                due_at TEXT NOT NULL DEFAULT '',
                remind_at TEXT NOT NULL DEFAULT '',
                next_remind_at TEXT NOT NULL DEFAULT '',
                status TEXT NOT NULL DEFAULT 'pending',
                source TEXT NOT NULL DEFAULT 'manual',
                synced_to_outlook INTEGER NOT NULL DEFAULT 0,
                completed_at TEXT NOT NULL DEFAULT '',
                created_at TEXT NOT NULL
            );
            CREATE INDEX IF NOT EXISTS idx_tasks_status_remind ON tasks(status, next_remind_at);
            CREATE INDEX IF NOT EXISTS idx_tasks_email ON tasks(email_id);

            CREATE TABLE IF NOT EXISTS reply_templates (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                title TEXT NOT NULL,
                language TEXT NOT NULL DEFAULT 'vi',
                body_template TEXT NOT NULL,
                created_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS contacts (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL DEFAULT '',
                email TEXT NOT NULL UNIQUE,
                company_name TEXT NOT NULL DEFAULT '',
                customer_id INTEGER REFERENCES customers(id) ON DELETE SET NULL,
                entity_type TEXT NOT NULL DEFAULT 'customer',
                department TEXT NOT NULL DEFAULT '',
                interaction_count INTEGER NOT NULL DEFAULT 1,
                source TEXT NOT NULL DEFAULT 'email_history',
                updated_at TEXT NOT NULL
            );
            CREATE INDEX IF NOT EXISTS idx_contacts_email ON contacts(email);

            CREATE TABLE IF NOT EXISTS contact_groups (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                group_name TEXT NOT NULL UNIQUE,
                members_json TEXT NOT NULL DEFAULT '[]',
                customer_id INTEGER REFERENCES customers(id) ON DELETE SET NULL,
                department TEXT NOT NULL DEFAULT '',
                outlook_entry_id TEXT NOT NULL DEFAULT '',
                notes TEXT NOT NULL DEFAULT '',
                updated_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS quick_steps (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                title TEXT NOT NULL,
                action_type TEXT NOT NULL DEFAULT 'compose',
                contact_group_id INTEGER REFERENCES contact_groups(id) ON DELETE SET NULL,
                to_emails_json TEXT NOT NULL DEFAULT '[]',
                cc_emails_json TEXT NOT NULL DEFAULT '[]',
                subject_template TEXT NOT NULL DEFAULT '',
                body_template TEXT NOT NULL DEFAULT '',
                mark_handled INTEGER NOT NULL DEFAULT 1,
                department_tag TEXT NOT NULL DEFAULT '',
                source TEXT NOT NULL DEFAULT 'manual',
                created_at TEXT NOT NULL
            );

            CREATE VIRTUAL TABLE IF NOT EXISTS emails_fts USING fts5(
                subject,
                sender_name,
                sender_email,
                body_text,
                ai_summary,
                attachment_names,
                attachment_texts,
                tokenize='unicode61'
            );

            CREATE TABLE IF NOT EXISTS email_bodies (
                email_id INTEGER PRIMARY KEY REFERENCES emails(id) ON DELETE CASCADE,
                body_html TEXT NOT NULL DEFAULT ''
            );

            CREATE TABLE IF NOT EXISTS email_search_index (
                email_id INTEGER PRIMARY KEY REFERENCES emails(id) ON DELETE CASCADE,
                fold_subject TEXT NOT NULL DEFAULT '',
                fold_body TEXT NOT NULL DEFAULT '',
                fold_att TEXT NOT NULL DEFAULT '',
                fold_all TEXT NOT NULL DEFAULT ''
            );

            CREATE TABLE IF NOT EXISTS schema_meta (
                meta_key TEXT PRIMARY KEY,
                meta_value TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS customer_excluded_candidates (
                customer_id INTEGER NOT NULL REFERENCES customers(id) ON DELETE CASCADE,
                item_type TEXT NOT NULL,
                item_value TEXT NOT NULL,
                PRIMARY KEY (customer_id, item_type, item_value)
            );
            """
        )
        cust_cols = {
            str(r["name"]).lower()
            for r in self._conn.execute("PRAGMA table_info(customers)").fetchall()
        }
        if "ignore_sla" not in cust_cols:
            self._conn.execute("ALTER TABLE customers ADD COLUMN ignore_sla INTEGER NOT NULL DEFAULT 0")
        if "entity_type" not in cust_cols:
            self._conn.execute("ALTER TABLE customers ADD COLUMN entity_type TEXT NOT NULL DEFAULT 'customer'")
        if "default_department" not in cust_cols:
            self._conn.execute("ALTER TABLE customers ADD COLUMN default_department TEXT NOT NULL DEFAULT ''")

        rule_cols = {
            str(r["name"]).lower()
            for r in self._conn.execute("PRAGMA table_info(customer_rules)").fetchall()
        }
        if "department" not in rule_cols:
            self._conn.execute("ALTER TABLE customer_rules ADD COLUMN department TEXT NOT NULL DEFAULT ''")

        email_cols = {
            str(r["name"]).lower()
            for r in self._conn.execute("PRAGMA table_info(emails)").fetchall()
        }
        if "subject_base" not in email_cols:
            self._conn.execute("ALTER TABLE emails ADD COLUMN subject_base TEXT NOT NULL DEFAULT ''")
        self._conn.execute("CREATE INDEX IF NOT EXISTS idx_emails_subject_base ON emails(subject_base, received_at ASC)")
        if "user_handled" not in email_cols:
            self._conn.execute("ALTER TABLE emails ADD COLUMN user_handled INTEGER NOT NULL DEFAULT 0")
        if "department" not in email_cols:
            self._conn.execute("ALTER TABLE emails ADD COLUMN department TEXT NOT NULL DEFAULT ''")
        self._conn.execute("CREATE INDEX IF NOT EXISTS idx_emails_department ON emails(department)")
        if "manual_customer_lock" not in email_cols:
            self._conn.execute("ALTER TABLE emails ADD COLUMN manual_customer_lock INTEGER NOT NULL DEFAULT 0")
        if "is_starred" not in email_cols:
            self._conn.execute("ALTER TABLE emails ADD COLUMN is_starred INTEGER NOT NULL DEFAULT 0")
        if "starred_at" not in email_cols:
            self._conn.execute("ALTER TABLE emails ADD COLUMN starred_at TEXT NOT NULL DEFAULT ''")
        self._conn.execute("CREATE INDEX IF NOT EXISTS idx_emails_starred ON emails(is_starred, received_at DESC)")
        self._conn.execute("CREATE INDEX IF NOT EXISTS idx_emails_internet_msg_id ON emails(internet_msg_id)")

        missing_esi = [
            int(r[0])
            for r in self._conn.execute(
                "SELECT e.id FROM emails e LEFT JOIN email_search_index esi ON esi.email_id = e.id WHERE esi.email_id IS NULL"
            ).fetchall()
        ]
        if missing_esi:
            for mid in missing_esi:
                self._refresh_email_fts(mid)
            self._conn.commit()

        has_inline_html = self._conn.execute(
            "SELECT 1 FROM emails WHERE body_html != '' LIMIT 1"
        ).fetchone()
        self._conn.commit()
        if has_inline_html:
            self._conn.execute(
                """
                INSERT INTO email_bodies(email_id, body_html)
                SELECT id, body_html FROM emails WHERE body_html != ''
                ON CONFLICT(email_id) DO UPDATE SET body_html = excluded.body_html
                """
            )
            self._conn.execute("UPDATE emails SET body_html = '' WHERE body_html != ''")
            self._conn.commit()
            try:
                self._conn.execute("VACUUM")
            except Exception:
                pass

    def _seed_defaults(self) -> None:
        cnt = self._conn.execute("SELECT COUNT(*) FROM reply_templates").fetchone()[0]
        if cnt == 0:
            now = _now_iso()
            self._conn.executemany(
                "INSERT INTO reply_templates(title, language, body_template, created_at) VALUES (?, ?, ?, ?)",
                [(title, lang, body, now) for title, lang, body in _DEFAULT_TEMPLATES],
            )
            self._conn.commit()

        qs_cnt = self._conn.execute("SELECT COUNT(*) FROM quick_steps").fetchone()[0]
        if qs_cnt == 0:
            now = _now_iso()
            default_qs = [
                (
                    "Phản hồi Đã nhận & Đang xử lý",
                    "reply_all",
                    "",
                    "Chào Anh/Chị,\n\nMình đã nhận được thông tin & chứng từ của bên mình, đang tiến hành kiểm tra và sẽ phản hồi kết quả sớm nhất ạ.\n\nTrân trọng,",
                    1,
                    "default",
                    now,
                ),
                (
                    "Chuyển tiếp Nội bộ xử lý",
                    "forward",
                    "[Nội bộ] Nhờ kiểm tra xử lý: ",
                    "Chào Anh/Chị,\n\nNhờ bộ phận mình kiểm tra và hỗ trợ xử lý giúp nội dung email bên dưới nhé.\n\nTrân trọng,",
                    0,
                    "default",
                    now,
                ),
                (
                    "Gửi Bộ chứng từ / Báo giá mới",
                    "compose",
                    "[Chứng từ / Báo giá] ",
                    "Chào Anh/Chị,\n\nMình xin gửi đính kèm bộ chứng từ / báo giá theo kế hoạch. Nhờ Anh/Chị kiểm tra và xác nhận giúp mình nhé.\n\nTrân trọng,",
                    1,
                    "default",
                    now,
                ),
            ]
            self._conn.executemany(
                """
                INSERT INTO quick_steps(title, action_type, subject_template, body_template, mark_handled, source, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                default_qs,
            )
            self._conn.commit()

        self._repair_legacy_greeting_summaries()
        c_cnt = self._conn.execute("SELECT COUNT(*) FROM contacts").fetchone()[0]
        if c_cnt == 0:
            self.harvest_contacts_from_emails()

    def _repair_legacy_greeting_summaries(self) -> None:
        from outlook_assistant.analyzer import _is_greeting_only_line, is_automated_einvoice_or_system_notice
        from outlook_assistant.followup_tracker import normalize_subject_base

        updated = False
        # Backfill subject_base for existing emails
        missing_sb = self._conn.execute(
            "SELECT id, subject FROM emails WHERE subject_base = '' AND subject != ''"
        ).fetchall()
        for r in missing_sb:
            sb = normalize_subject_base(str(r["subject"] or ""))
            if sb:
                self._conn.execute("UPDATE emails SET subject_base = ? WHERE id = ?", (sb, int(r["id"])))
                updated = True

        # Strip U+FFFD / U+FFFC placeholder characters from preview_text / body_text
        bad_chars = self._conn.execute(
            "SELECT id, preview_text, body_text FROM emails WHERE preview_text LIKE '%\ufffd%' OR preview_text LIKE '%\ufffc%' OR ai_summary LIKE '%\ufffd%' OR ai_summary LIKE '%\ufffc%'"
        ).fetchall()
        for r in bad_chars:
            p_clean = re.sub(r"[\ufffc\ufffd]+", "", str(r["preview_text"] or "")).strip()
            b_clean = re.sub(r"[\ufffc\ufffd]+", "", str(r["body_text"] or "")).strip()
            self._conn.execute(
                "UPDATE emails SET preview_text = ?, body_text = ? WHERE id = ?",
                (p_clean, b_clean, int(r["id"])),
            )
            updated = True

        rows = self._conn.execute(
            "SELECT id, subject, body_text, preview_text, ai_summary FROM emails WHERE ai_summary != '' AND length(ai_summary) <= 36"
        ).fetchall()
        for r in rows:
            cur_sum = str(r["ai_summary"] or "").strip()
            if not _is_greeting_only_line(cur_sum):
                continue
            body_txt = str(r["body_text"] or r["preview_text"] or "")
            sub_lines = [ln.strip() for ln in body_txt.splitlines() if ln.strip() and not _is_greeting_only_line(ln)]
            clean_subj = re.sub(
                r"^(?:\s*(?:re|fw|fwd|tr|tl|aw|sv|vs|回复|答复|转发|轉發|回覆)\s*(?:\[\d+\])?\s*[:：]\s*)+",
                "",
                str(r["subject"] or ""),
                flags=re.IGNORECASE,
            ).strip()
            new_sum = sub_lines[0][:160] if sub_lines else (clean_subj[:160] or cur_sum)
            if new_sum and new_sum != cur_sum:
                self._conn.execute("UPDATE emails SET ai_summary = ? WHERE id = ?", (new_sum, int(r["id"])))
                self._refresh_email_fts(int(r["id"]))
                updated = True

        # Strip non-digit false-positive PO tags (e.g. "SOPHIA", "SO TO") from cached extracted_refs_json
        ref_rows = self._conn.execute(
            "SELECT id, extracted_refs_json FROM emails WHERE extracted_refs_json != '[]' AND extracted_refs_json != ''"
        ).fetchall()
        for rr in ref_rows:
            try:
                old_refs = json.loads(rr["extracted_refs_json"] or "[]")
            except Exception:
                continue
            clean_refs = [x for x in old_refs if any(ch.isdigit() for ch in str(x))]
            if len(clean_refs) != len(old_refs):
                self._conn.execute(
                    "UPDATE emails SET extracted_refs_json = ? WHERE id = ?",
                    (json.dumps(clean_refs, ensure_ascii=False), int(rr["id"])),
                )
                updated = True

        # Reclassify automated e-invoice bot mails that were previously marked needs_user_reply
        cand_bots = self._conn.execute(
            "SELECT id, subject, sender_email FROM emails WHERE ai_category != 'fyi_newsletter'"
        ).fetchall()
        for b in cand_bots:
            if is_automated_einvoice_or_system_notice(str(b["subject"] or ""), str(b["sender_email"] or "")):
                self._conn.execute(
                    """
                    UPDATE emails
                    SET ai_category = 'fyi_newsletter',
                        needs_user_reply = 0,
                        reply_state = CASE WHEN reply_state = 'unreplied' THEN 'none' ELSE reply_state END
                    WHERE id = ?
                    """,
                    (int(b["id"]),),
                )
                updated = True

        # Sweep any orphaned sla_tracker or replied/newsletter auto-tasks on startup
        now_ts = _now_iso()
        cur1 = self._conn.execute(
            """
            UPDATE tasks
            SET status = 'completed', completed_at = ?
            WHERE source = 'sla_tracker'
              AND task_type = 'reply_sla'
              AND status IN ('pending', 'snoozed')
              AND (
                  email_id IS NULL
                  OR email_id NOT IN (SELECT id FROM emails WHERE reply_state = 'unreplied' AND direction != 'internal')
              )
            """,
            (now_ts,),
        )
        cur2 = self._conn.execute(
            """
            UPDATE tasks
            SET status = 'completed', completed_at = ?
            WHERE source IN ('offline_rule', 'ai')
              AND task_type = 'todo'
              AND status IN ('pending', 'snoozed')
              AND email_id IN (
                  SELECT e.id FROM emails e
                  LEFT JOIN customers c ON c.id = e.customer_id
                  WHERE e.reply_state IN ('replied', 'teammate_replied')
                     OR e.ai_category = 'fyi_newsletter'
                     OR COALESCE(c.ignore_sla, 0) = 1
              )
            """,
            (now_ts,),
        )
        if updated or (cur1.rowcount or 0) > 0 or (cur2.rowcount or 0) > 0:
            self._conn.commit()

    def reset_profile(self) -> None:
        with self._lock:
            self._conn.executescript(
                """
                DELETE FROM emails_fts;
                DELETE FROM quick_steps;
                DELETE FROM contact_groups;
                DELETE FROM contacts;
                DELETE FROM tasks;
                DELETE FROM attachments;
                DELETE FROM attachment_text_cache;
                DELETE FROM emails;
                DELETE FROM customer_rules;
                DELETE FROM customers;
                DELETE FROM monitored_folders;
                DELETE FROM accounts;
                """
            )
            self._conn.commit()

    # ---------------- Accounts & Folders ----------------
    def upsert_account(
        self,
        account_name: str,
        connector_type: str,
        email_address: str = "",
        config: dict[str, Any] | None = None,
        secret: str = "",
        account_id: int | None = None,
        enabled: bool = True,
    ) -> int:
        enc_secret = dpapi_encrypt(secret) if secret else ""
        cfg_json = json.dumps(config or {}, ensure_ascii=False)
        email_norm = email_address.strip().lower()
        with self._lock:
            if account_id is not None:
                existing = self._conn.execute(
                    "SELECT encrypted_secret_blob FROM accounts WHERE id = ?", (account_id,)
                ).fetchone()
                keep_secret = enc_secret if secret else (existing["encrypted_secret_blob"] if existing else "")
                self._conn.execute(
                    """
                    UPDATE accounts
                    SET account_name = ?, connector_type = ?, email_address = ?,
                        config_json = ?, encrypted_secret_blob = ?, enabled = ?
                    WHERE id = ?
                    """,
                    (account_name, connector_type, email_norm, cfg_json, keep_secret, int(enabled), account_id),
                )
                self._conn.commit()
                return account_id

            existing_same = self._conn.execute(
                "SELECT id, encrypted_secret_blob FROM accounts WHERE connector_type = ? AND email_address = ?",
                (connector_type, email_norm),
            ).fetchone()
            if existing_same:
                aid = int(existing_same["id"])
                keep_secret = enc_secret if secret else existing_same["encrypted_secret_blob"]
                self._conn.execute(
                    """
                    UPDATE accounts
                    SET account_name = ?, config_json = ?, encrypted_secret_blob = ?, enabled = ?
                    WHERE id = ?
                    """,
                    (account_name, cfg_json, keep_secret, int(enabled), aid),
                )
                self._conn.commit()
                return aid

            cur = self._conn.execute(
                """
                INSERT INTO accounts(account_name, connector_type, email_address, config_json, encrypted_secret_blob, enabled, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                (account_name, connector_type, email_norm, cfg_json, enc_secret, int(enabled), _now_iso()),
            )
            self._conn.commit()
            return int(cur.lastrowid)

    def get_account(self, account_id: int) -> dict[str, Any] | None:
        with self._lock:
            row = self._conn.execute("SELECT * FROM accounts WHERE id = ?", (account_id,)).fetchone()
            return self._account_row_to_dict(row) if row else None

    def list_accounts(self, only_enabled: bool = False) -> list[dict[str, Any]]:
        sql = "SELECT * FROM accounts"
        if only_enabled:
            sql += " WHERE enabled = 1"
        sql += " ORDER BY id ASC"
        with self._lock:
            rows = self._conn.execute(sql).fetchall()
            return [self._account_row_to_dict(r) for r in rows]

    def delete_account(self, account_id: int) -> None:
        with self._lock:
            email_ids = [
                r[0]
                for r in self._conn.execute("SELECT id FROM emails WHERE account_id = ?", (account_id,)).fetchall()
            ]
            for eid in email_ids:
                self._conn.execute("DELETE FROM emails_fts WHERE rowid = ?", (eid,))
            self._conn.execute("DELETE FROM accounts WHERE id = ?", (account_id,))
            self._conn.commit()

    def disable_accounts_by_type(self, connector_type: str, except_account_id: int | None = None) -> None:
        """Disable background polling on legacy connector accounts while keeping all historical emails intact."""
        with self._lock:
            if except_account_id is not None:
                self._conn.execute(
                    "UPDATE accounts SET enabled = 0 WHERE connector_type = ? AND id != ?",
                    (connector_type, except_account_id),
                )
                self._conn.execute(
                    "UPDATE monitored_folders SET enabled = 0 WHERE connector_type = ? AND account_id != ?",
                    (connector_type, except_account_id),
                )
            else:
                self._conn.execute("UPDATE accounts SET enabled = 0 WHERE connector_type = ?", (connector_type,))
                self._conn.execute("UPDATE monitored_folders SET enabled = 0 WHERE connector_type = ?", (connector_type,))
            self._conn.commit()

    def list_recent_folder_entry_ids(self, account_id: int, folder_id: str, limit: int = 250) -> list[str]:
        with self._lock:
            rows = self._conn.execute(
                """
                SELECT entry_id FROM emails
                WHERE (account_id = ? OR connector_type IN ('file_import', 'classic_com'))
                  AND folder_id = ?
                  AND entry_id != ''
                ORDER BY received_at DESC LIMIT ?
                """,
                (account_id, folder_id, limit),
            ).fetchall()
            return [str(r["entry_id"]) for r in rows if r["entry_id"]]

    def _account_row_to_dict(self, row: sqlite3.Row) -> dict[str, Any]:
        d = dict(row)
        d["config"] = json.loads(d.get("config_json") or "{}")
        enc = d.pop("encrypted_secret_blob", "")
        d["secret"] = dpapi_decrypt(enc) if enc else ""
        d["has_secret"] = bool(enc)
        return d

    def upsert_monitored_folder(
        self,
        account_id: int,
        connector_type: str,
        store_id: str,
        store_name: str,
        folder_id: str,
        folder_path: str,
        folder_role: str = "inbox",
        enabled: bool = True,
    ) -> int:
        with self._lock:
            self._conn.execute(
                """
                INSERT INTO monitored_folders(
                    account_id, connector_type, store_id, store_name, folder_id, folder_path, folder_role, enabled
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(account_id, store_id, folder_id) DO UPDATE SET
                    store_name = excluded.store_name,
                    folder_path = excluded.folder_path,
                    folder_role = excluded.folder_role,
                    enabled = excluded.enabled
                """,
                (account_id, connector_type, store_id, store_name, folder_id, folder_path, folder_role, int(enabled)),
            )
            row = self._conn.execute(
                "SELECT id FROM monitored_folders WHERE account_id = ? AND store_id = ? AND folder_id = ?",
                (account_id, store_id, folder_id),
            ).fetchone()
            self._conn.commit()
            return int(row["id"])

    def replace_monitored_folders(self, account_id: int, connector_type: str, folders: list[dict[str, Any]]) -> None:
        with self._lock:
            self._conn.execute("UPDATE monitored_folders SET enabled = 0 WHERE account_id = ?", (account_id,))
            for f in folders:
                self.upsert_monitored_folder(
                    account_id=account_id,
                    connector_type=connector_type,
                    store_id=str(f.get("store_id", "")),
                    store_name=str(f.get("store_name", "")),
                    folder_id=str(f.get("folder_id", "")),
                    folder_path=str(f.get("folder_path", "")),
                    folder_role=str(f.get("folder_role", "inbox")),
                    enabled=bool(f.get("enabled", True)),
                )

    def list_monitored_folders(self, account_id: int | None = None, only_enabled: bool = True) -> list[dict[str, Any]]:
        clauses: list[str] = []
        params: list[Any] = []
        if account_id is not None:
            clauses.append("account_id = ?")
            params.append(account_id)
        if only_enabled:
            clauses.append("enabled = 1")
        where = f"WHERE {' AND '.join(clauses)}" if clauses else ""
        with self._lock:
            rows = self._conn.execute(f"SELECT * FROM monitored_folders {where} ORDER BY id ASC", params).fetchall()
            return [dict(r) for r in rows]

    def update_folder_sync_state(self, folder_row_id: int, last_sync_at: str, sync_cursor: str = "") -> None:
        with self._lock:
            self._conn.execute(
                "UPDATE monitored_folders SET last_sync_at = ?, sync_cursor = ? WHERE id = ?",
                (last_sync_at, sync_cursor, folder_row_id),
            )
            self._conn.commit()

    # ---------------- Customers & Rules ----------------
    def upsert_customer(
        self,
        display_name: str,
        primary_domain: str = "",
        is_vip: bool = False,
        sla_reply_hours: float = 0.0,
        notes: str = "",
        color_tag: str = "#0D9488",
        entity_type: str = "customer",
        default_department: str = "",
    ) -> int:
        dom = primary_domain.strip().lower()
        etype = entity_type.strip().lower() if entity_type in {"customer", "supplier", "internal"} else "customer"
        dept = default_department.strip()
        clean_name = display_name.strip() or dom or "Đơn vị chưa đặt tên"
        with self._lock:
            existing = None
            if dom:
                existing = self._conn.execute(
                    "SELECT id, entity_type, default_department FROM customers WHERE lower(primary_domain) = ?",
                    (dom,),
                ).fetchone()
            if not existing:
                existing = self._conn.execute(
                    "SELECT id, entity_type, default_department FROM customers WHERE lower(display_name) = ?",
                    (clean_name.lower(),),
                ).fetchone()
            if existing:
                cid = int(existing["id"])
                if etype != "customer" or dept:
                    self._conn.execute(
                        "UPDATE customers SET entity_type = ?, default_department = COALESCE(NULLIF(?, ''), default_department) WHERE id = ?",
                        (etype if etype != "customer" else existing["entity_type"], dept, cid),
                    )
                    self._conn.commit()
                return cid

            cur = self._conn.execute(
                """
                INSERT INTO customers(
                    display_name, primary_domain, entity_type, default_department,
                    is_vip, sla_reply_hours, notes, color_tag, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (clean_name, dom, etype, dept, int(is_vip), float(sla_reply_hours), notes, color_tag, _now_iso()),
            )
            cid = int(cur.lastrowid)
            if dom:
                self._conn.execute(
                    """
                    INSERT INTO customer_rules(customer_id, match_type, match_value, department)
                    VALUES (?, 'domain', ?, ?)
                    ON CONFLICT(match_type, match_value) DO UPDATE SET
                        customer_id = excluded.customer_id,
                        department = COALESCE(NULLIF(excluded.department, ''), customer_rules.department)
                    """,
                    (cid, dom, dept),
                )
            self._conn.commit()
            return cid

    def get_customer(self, customer_id: int) -> dict[str, Any] | None:
        with self._lock:
            row = self._conn.execute("SELECT * FROM customers WHERE id = ?", (customer_id,)).fetchone()
            if not row:
                return None
            d = dict(row)
            d["rules"] = [
                dict(r)
                for r in self._conn.execute(
                    "SELECT * FROM customer_rules WHERE customer_id = ? ORDER BY id ASC", (customer_id,)
                ).fetchall()
            ]
            return d

    def list_customer_candidate_emails(
        self,
        customer_id: int,
        internal_domains: list[str] | None = None,
        my_emails: list[str] | None = None,
    ) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
        """Discover candidate email addresses and domains from synced mail history for rapid 1-click rule assignment."""
        my_set = {str(e).strip().lower() for e in (my_emails or []) if str(e).strip()}
        int_doms = {str(d).strip().lower().lstrip("@") for d in (internal_domains or []) if str(d).strip()}
        for me in my_set:
            if "@" in me:
                int_doms.add(me.split("@", 1)[1])
        for idom in self.list_internal_org_domains():
            if idom:
                int_doms.add(idom)

        with self._lock:
            c_row = self._conn.execute("SELECT * FROM customers WHERE id = ?", (customer_id,)).fetchone()
            if not c_row:
                return ([], [])
            etype = str(c_row["entity_type"] or "customer")
            pdom = str(c_row["primary_domain"] or "").strip().lower().lstrip("@")

            excluded_rows = self._conn.execute(
                "SELECT item_type, item_value FROM customer_excluded_candidates WHERE customer_id = ?",
                (customer_id,),
            ).fetchall()
            excluded_emails = {str(r["item_value"]).lower() for r in excluded_rows if r["item_type"] == "email"}
            excluded_domains = {str(r["item_value"]).lower().lstrip("@") for r in excluded_rows if r["item_type"] == "domain"}

            rule_rows = self._conn.execute(
                "SELECT r.*, COALESCE(c.entity_type, 'customer') AS c_etype FROM customer_rules r JOIN customers c ON c.id = r.customer_id"
            ).fetchall()
            target_doms: set[str] = set()
            if pdom:
                target_doms.add(pdom)
            email_rule_map: dict[str, tuple[int, str]] = {}
            for r in rule_rows:
                rcid = int(r["customer_id"])
                mtype = str(r["match_type"])
                mval = str(r["match_value"] or "").strip().lower()
                if str(r["c_etype"]) == "internal" and mtype == "domain" and mval:
                    int_doms.add(mval.lstrip("@"))
                if rcid == customer_id and mtype == "domain" and mval:
                    target_doms.add(mval.lstrip("@"))
                elif mtype == "email" and mval:
                    email_rule_map[mval] = (rcid, str(r["department"] or ""))

            if etype == "internal":
                target_doms |= int_doms

            cand_map: dict[str, dict[str, Any]] = {}
            dom_counts: dict[str, int] = {}

            def _add_candidate(addr_raw: str, name_raw: str, weight: int = 1, from_this_org: bool = False) -> None:
                addr = (addr_raw or "").strip().lower()
                if not addr or "@" not in addr:
                    return
                dom = addr.split("@", 1)[1]
                if addr in excluded_emails or dom in excluded_domains:
                    return
                dom_counts[dom] = dom_counts.get(dom, 0) + max(1, weight)

                if etype != "internal" and (addr in my_set or dom in int_doms):
                    # Do not suggest user's own internal colleagues under an external Customer/Supplier
                    return

                matches_org_dom = dom in target_doms
                ruled_info = email_rule_map.get(addr)
                ruled_for_this = ruled_info is not None and ruled_info[0] == customer_id
                if not (from_this_org or matches_org_dom or ruled_for_this):
                    return

                item = cand_map.get(addr)
                if item is None:
                    item = {
                        "email": addr,
                        "name": "",
                        "domain": dom,
                        "count": 0,
                        "department": ruled_info[1] if ruled_for_this else "",
                        "matches_domain": matches_org_dom,
                    }
                    cand_map[addr] = item
                item["count"] += max(1, weight)
                clean_n = (name_raw or "").strip().strip("'\"")
                if clean_n and clean_n.lower() != addr and len(clean_n) > len(item["name"]):
                    item["name"] = clean_n

            # 1. Pull from harvested contacts table
            for ct in self._conn.execute("SELECT * FROM contacts").fetchall():
                ct_cid = int(ct["customer_id"]) if ct["customer_id"] is not None else None
                _add_candidate(
                    str(ct["email"] or ""),
                    str(ct["name"] or ""),
                    weight=int(ct["interaction_count"] or 1),
                    from_this_org=(ct_cid == customer_id),
                )

            # 2. Pull directly from emails (sender + To/CC recipients) so even unharvested or internal colleagues appear
            if etype == "internal":
                em_rows = self._conn.execute(
                    "SELECT sender_name, sender_email, recipients_json, customer_id FROM emails"
                ).fetchall()
            else:
                em_rows = self._conn.execute(
                    "SELECT sender_name, sender_email, recipients_json, customer_id FROM emails WHERE customer_id = ?",
                    (customer_id,),
                ).fetchall()

            for er in em_rows:
                er_cid = int(er["customer_id"]) if er["customer_id"] is not None else None
                is_direct_org_mail = (er_cid == customer_id) and (etype != "internal")
                _add_candidate(
                    str(er["sender_email"] or ""),
                    str(er["sender_name"] or ""),
                    weight=1,
                    from_this_org=is_direct_org_mail,
                )
                try:
                    recips = json.loads(er["recipients_json"] or "{}")
                except Exception:
                    recips = {}
                for bucket in ("to", "cc"):
                    for p in recips.get(bucket) or []:
                        p_em = str(p.get("email") or "").strip().lower()
                        if not p_em or "@" not in p_em:
                            continue
                        p_dom = p_em.split("@", 1)[1]
                        # On external customer threads, include recipients matching target_doms (or all non-internal if no target_doms yet)
                        allow_recip = (p_dom in target_doms) or (not target_doms and etype != "internal" and p_dom not in int_doms)
                        _add_candidate(p_em, str(p.get("name") or ""), weight=1, from_this_org=allow_recip)

            candidates = sorted(
                cand_map.values(),
                key=lambda x: (
                    0 if not x["department"] else 1,
                    0 if x["matches_domain"] else 1,
                    -int(x["count"]),
                    x["email"],
                ),
            )
            domains_out = [
                {"domain": d, "count": cnt, "is_org_domain": d in target_doms}
                for d, cnt in sorted(
                    dom_counts.items(),
                    key=lambda kv: (0 if kv[0] in target_doms else 1, -kv[1], kv[0]),
                )
                if d not in excluded_domains and (etype == "internal" or d not in int_doms)
            ][:60]
            return (candidates[:120], domains_out)

    def update_customer(
        self,
        customer_id: int,
        display_name: str | None = None,
        is_vip: bool | None = None,
        ignore_sla: bool | None = None,
        sla_reply_hours: float | None = None,
        notes: str | None = None,
        color_tag: str | None = None,
        entity_type: str | None = None,
        default_department: str | None = None,
    ) -> None:
        with self._lock:
            cur_row = self._conn.execute("SELECT * FROM customers WHERE id = ?", (customer_id,)).fetchone()
            if not cur_row:
                return
            next_etype = (
                entity_type.strip().lower()
                if (entity_type is not None and entity_type.strip().lower() in {"customer", "supplier", "internal"})
                else str(cur_row["entity_type"] or "customer")
            )
            next_dept = default_department.strip() if default_department is not None else str(cur_row["default_department"] or "")
            next_ignore = int(ignore_sla) if ignore_sla is not None else int(cur_row["ignore_sla"])
            if next_etype == "internal" and ignore_sla is None:
                next_ignore = 1
            self._conn.execute(
                """
                UPDATE customers
                SET display_name = ?, entity_type = ?, default_department = ?,
                    is_vip = ?, ignore_sla = ?, sla_reply_hours = ?, notes = ?, color_tag = ?
                WHERE id = ?
                """,
                (
                    display_name.strip() if display_name is not None else cur_row["display_name"],
                    next_etype,
                    next_dept,
                    int(is_vip) if is_vip is not None else cur_row["is_vip"],
                    next_ignore,
                    float(sla_reply_hours) if sla_reply_hours is not None else cur_row["sla_reply_hours"],
                    notes if notes is not None else cur_row["notes"],
                    color_tag if color_tag is not None else cur_row["color_tag"],
                    customer_id,
                ),
            )
            if next_etype == "internal":
                self._conn.execute(
                    "UPDATE emails SET direction = 'internal', reply_state = 'none' WHERE customer_id = ?",
                    (customer_id,),
                )
            if next_ignore or next_etype == "internal":
                now_ts = _now_iso()
                self._conn.execute(
                    "UPDATE emails SET reply_state = 'none' WHERE customer_id = ? AND reply_state = 'unreplied'",
                    (customer_id,),
                )
                self._conn.execute(
                    """
                    UPDATE tasks
                    SET status = 'completed', completed_at = ?
                    WHERE (customer_id = ? OR email_id IN (SELECT id FROM emails WHERE customer_id = ?))
                      AND task_type = 'reply_sla'
                      AND status IN ('pending', 'snoozed')
                    """,
                    (now_ts, customer_id, customer_id),
                )
            self._conn.commit()

    def mark_customer_emails_replied(self, customer_id: int) -> int:
        now_ts = _now_iso()
        with self._lock:
            cur = self._conn.execute(
                "UPDATE emails SET reply_state = 'replied' WHERE customer_id = ? AND reply_state = 'unreplied'",
                (customer_id,),
            )
            self._conn.execute(
                """
                UPDATE tasks
                SET status = 'completed', completed_at = ?
                WHERE (customer_id = ? OR email_id IN (SELECT id FROM emails WHERE customer_id = ?))
                  AND task_type = 'reply_sla'
                  AND status IN ('pending', 'snoozed')
                """,
                (now_ts, customer_id, customer_id),
            )
            self._conn.commit()
            return int(cur.rowcount or 0)

    def move_customer_to_internal(self, customer_id: int) -> list[str]:
        _free_doms = {
            "gmail.com",
            "googlemail.com",
            "yahoo.com",
            "yahoo.com.vn",
            "outlook.com",
            "hotmail.com",
            "live.com",
            "icloud.com",
            "qq.com",
            "163.com",
            "126.com",
        }
        now_ts = _now_iso()
        domains: list[str] = []
        with self._lock:
            cur_row = self._conn.execute("SELECT * FROM customers WHERE id = ?", (customer_id,)).fetchone()
            if not cur_row:
                return []
            pdom = str(cur_row["primary_domain"] or "").strip().lower().lstrip("@")
            if pdom and pdom not in _free_doms:
                domains.append(pdom)
            rule_doms = self._conn.execute(
                "SELECT match_value FROM customer_rules WHERE customer_id = ? AND match_type = 'domain'",
                (customer_id,),
            ).fetchall()
            for r in rule_doms:
                d = str(r["match_value"] or "").strip().lower().lstrip("@")
                if d and d not in _free_doms and d not in domains:
                    domains.append(d)
            if not domains:
                sender_rows = self._conn.execute(
                    "SELECT DISTINCT sender_email FROM emails WHERE customer_id = ? AND direction = 'inbound'",
                    (customer_id,),
                ).fetchall()
                for sr in sender_rows:
                    em = str(sr["sender_email"] or "").strip().lower()
                    if "@" in em:
                        d = em.split("@", 1)[1]
                        if d and d not in _free_doms and d not in domains:
                            domains.append(d)

            self._conn.execute(
                """
                UPDATE tasks
                SET status = 'completed', completed_at = ?
                WHERE (customer_id = ? OR email_id IN (SELECT id FROM emails WHERE customer_id = ?))
                  AND source = 'sla_tracker'
                  AND status IN ('pending', 'snoozed')
                """,
                (now_ts, customer_id, customer_id),
            )
            self._conn.execute("UPDATE tasks SET customer_id = NULL WHERE customer_id = ?", (customer_id,))
            self._conn.execute(
                "UPDATE emails SET direction = 'internal', customer_id = NULL, reply_state = 'none' WHERE customer_id = ?",
                (customer_id,),
            )
            for dom in domains:
                self._conn.execute(
                    "UPDATE emails SET direction = 'internal', customer_id = NULL, reply_state = 'none' WHERE lower(sender_email) LIKE ?",
                    (f"%@{dom}",),
                )
            self._conn.execute("DELETE FROM customer_rules WHERE customer_id = ?", (customer_id,))
            self._conn.execute("DELETE FROM customers WHERE id = ?", (customer_id,))
            self._conn.commit()
        return domains

    def add_customer_rule(self, customer_id: int, match_type: str, match_value: str, department: str = "") -> int:
        val_norm = match_value.strip().lower().lstrip("@") if match_type == "domain" else match_value.strip().lower()
        dept_clean = department.strip()
        with self._lock:
            self._conn.execute(
                "DELETE FROM customer_excluded_candidates WHERE customer_id = ? AND item_type = ? AND item_value = ?",
                (customer_id, match_type, val_norm),
            )
            self._conn.execute(
                """
                INSERT INTO customer_rules(customer_id, match_type, match_value, department)
                VALUES (?, ?, ?, ?)
                ON CONFLICT(match_type, match_value) DO UPDATE SET
                    customer_id = excluded.customer_id,
                    department = excluded.department
                """,
                (customer_id, match_type, val_norm, dept_clean),
            )
            row = self._conn.execute(
                "SELECT id FROM customer_rules WHERE match_type = ? AND match_value = ?",
                (match_type, val_norm),
            ).fetchone()
            self._conn.commit()
            return int(row["id"])

    def list_excluded_customer_candidates(self, customer_id: int) -> dict[str, list[str]]:
        out: dict[str, list[str]] = {"email": [], "domain": [], "subject_keyword": []}
        with self._lock:
            rows = self._conn.execute(
                "SELECT item_type, item_value FROM customer_excluded_candidates WHERE customer_id = ?",
                (customer_id,),
            ).fetchall()
            for r in rows:
                itype = str(r["item_type"])
                if itype in out:
                    out[itype].append(str(r["item_value"]))
        return out

    def exclude_customer_candidates(
        self,
        customer_id: int,
        item_type: str,
        values: list[str],
    ) -> int:
        itype = item_type.strip().lower()
        if itype not in {"email", "domain", "subject_keyword"}:
            return 0
        clean_vals: list[str] = []
        for v in values:
            norm = v.strip().lower().lstrip("@") if itype == "domain" else v.strip().lower()
            if norm and norm not in clean_vals:
                clean_vals.append(norm)
        if not clean_vals:
            return 0

        with self._lock:
            for val in clean_vals:
                self._conn.execute(
                    """
                    INSERT INTO customer_excluded_candidates(customer_id, item_type, item_value)
                    VALUES (?, ?, ?)
                    ON CONFLICT(customer_id, item_type, item_value) DO NOTHING
                    """,
                    (customer_id, itype, val),
                )
                self._conn.execute(
                    "DELETE FROM customer_rules WHERE customer_id = ? AND match_type = ? AND match_value = ?",
                    (customer_id, itype, val),
                )
                if itype == "email":
                    self._conn.execute(
                        "UPDATE contacts SET customer_id = NULL, department = '' WHERE customer_id = ? AND lower(email) = ?",
                        (customer_id, val),
                    )
                    self._conn.execute(
                        """
                        UPDATE emails
                        SET manual_customer_lock = 0, customer_id = NULL, department = ''
                        WHERE customer_id = ?
                          AND (lower(sender_email) = ? OR lower(recipients_json) LIKE ?)
                        """,
                        (customer_id, val, f'%"{val}"%'),
                    )
                elif itype == "domain":
                    self._conn.execute(
                        "UPDATE contacts SET customer_id = NULL, department = '' WHERE customer_id = ? AND lower(email) LIKE ?",
                        (customer_id, f"%@{val}"),
                    )
                    self._conn.execute(
                        """
                        UPDATE emails
                        SET manual_customer_lock = 0, customer_id = NULL, department = ''
                        WHERE customer_id = ?
                          AND (lower(sender_email) LIKE ? OR lower(recipients_json) LIKE ?)
                        """,
                        (customer_id, f"%@{val}", f"%@{val}%"),
                    )
                elif itype == "subject_keyword":
                    self._conn.execute(
                        """
                        UPDATE emails
                        SET manual_customer_lock = 0, customer_id = NULL
                        WHERE customer_id = ? AND lower(subject) LIKE ?
                        """,
                        (customer_id, f"%{val}%"),
                    )
            self._conn.commit()
        return len(clean_vals)

    def delete_customer_rule(self, rule_id: int) -> None:
        with self._lock:
            self._conn.execute("DELETE FROM customer_rules WHERE id = ?", (rule_id,))
            self._conn.commit()

    def list_customer_rules(self) -> list[dict[str, Any]]:
        with self._lock:
            rows = self._conn.execute(
                """
                SELECT r.*, c.display_name AS customer_name,
                       c.entity_type AS entity_type,
                       c.default_department AS customer_default_department
                FROM customer_rules r
                JOIN customers c ON c.id = r.customer_id
                ORDER BY r.id ASC
                """
            ).fetchall()
            return [dict(r) for r in rows]

    def get_meta(self, key: str) -> str:
        with self._lock:
            row = self._conn.execute("SELECT meta_value FROM schema_meta WHERE meta_key = ?", (key,)).fetchone()
            return str(row["meta_value"]) if row else ""

    def set_meta(self, key: str, value: str) -> None:
        with self._lock:
            self._conn.execute(
                """
                INSERT INTO schema_meta(meta_key, meta_value)
                VALUES (?, ?)
                ON CONFLICT(meta_key) DO UPDATE SET meta_value = excluded.meta_value
                """,
                (key, value),
            )
            self._conn.commit()

    def list_internal_org_domains(self) -> list[str]:
        with self._lock:
            rows = self._conn.execute(
                "SELECT DISTINCT lower(primary_domain) AS dom FROM customers WHERE entity_type = 'internal' AND primary_domain != ''"
            ).fetchall()
            return [str(r["dom"]).strip().lstrip("@") for r in rows if str(r["dom"]).strip()]

    def find_customer_by_domain(self, domain: str, exclude_internal: bool = False) -> int | None:
        dom = domain.strip().lower().lstrip("@")
        with self._lock:
            if exclude_internal:
                row = self._conn.execute(
                    "SELECT id FROM customers WHERE lower(primary_domain) = ? AND COALESCE(entity_type, 'customer') != 'internal'",
                    (dom,),
                ).fetchone()
            else:
                row = self._conn.execute("SELECT id FROM customers WHERE lower(primary_domain) = ?", (dom,)).fetchone()
            return int(row["id"]) if row else None

    def find_customer_by_name(self, display_name: str) -> int | None:
        name_clean = display_name.strip()
        if not name_clean:
            return None
        with self._lock:
            row = self._conn.execute(
                "SELECT id FROM customers WHERE lower(display_name) = lower(?)",
                (name_clean,),
            ).fetchone()
            return int(row["id"]) if row else None

    def delete_customer(self, customer_id: int) -> None:
        now_ts = _now_iso()
        with self._lock:
            self._conn.execute(
                """
                UPDATE tasks
                SET status = 'completed', completed_at = ?
                WHERE (customer_id = ? OR email_id IN (SELECT id FROM emails WHERE customer_id = ?))
                  AND source = 'sla_tracker'
                  AND status IN ('pending', 'snoozed')
                """,
                (now_ts, customer_id, customer_id),
            )
            self._conn.execute("UPDATE tasks SET customer_id = NULL WHERE customer_id = ?", (customer_id,))
            self._conn.execute("UPDATE contacts SET customer_id = NULL WHERE customer_id = ?", (customer_id,))
            self._conn.execute("UPDATE contact_groups SET customer_id = NULL WHERE customer_id = ?", (customer_id,))
            self._conn.execute(
                """
                UPDATE emails
                SET customer_id = NULL,
                    manual_customer_lock = 0,
                    reply_state = CASE WHEN reply_state IN ('unreplied', 'waiting_reply') THEN 'none' ELSE reply_state END
                WHERE customer_id = ?
                """,
                (customer_id,),
            )
            self._conn.execute("DELETE FROM customer_rules WHERE customer_id = ?", (customer_id,))
            self._conn.execute("DELETE FROM customers WHERE id = ?", (customer_id,))
            self._conn.commit()

    def assign_emails_to_customer(
        self,
        email_ids: list[int],
        customer_id: int,
        department: str = "",
        scope: str = "thread",
    ) -> dict[str, Any]:
        from outlook_assistant.customer_resolver import PUBLIC_FREEMAIL_DOMAINS
        from outlook_assistant.followup_tracker import normalize_subject_base, normalize_thread_key

        clean_ids = [int(x) for x in email_ids if int(x) > 0]
        if not clean_ids:
            return {"updated_emails": 0, "added_rules": 0, "needs_reapply": False}

        cust = self.get_customer(customer_id)
        if not cust:
            raise ValueError("Không tìm thấy đơn vị đích.")
        dept_clean = department.strip() or str(cust.get("default_department") or "")
        etype = str(cust.get("entity_type") or "customer")

        target_eids: set[int] = set()
        added_rules = 0
        needs_reapply = False

        if scope == "thread":
            subj_bases: set[str] = set()
            for eid in clean_ids:
                th_list = self.list_thread_emails(eid)
                if th_list:
                    for m in th_list:
                        target_eids.add(int(m["id"]))
                        sb = normalize_subject_base(str(m.get("subject") or ""))
                        if sb and sb != "no-subject" and len(sb) >= 5:
                            subj_bases.add(sb)
                else:
                    target_eids.add(eid)
            for sb in subj_bases:
                self.add_customer_rule(customer_id, "subject_keyword", sb[:140], department=dept_clean)
                added_rules += 1

        elif scope == "sender_email":
            with self._lock:
                ph = ",".join("?" for _ in clean_ids)
                senders = {
                    str(r["sender_email"] or "").strip().lower()
                    for r in self._conn.execute(
                        f"SELECT sender_email FROM emails WHERE id IN ({ph})",
                        clean_ids,
                    ).fetchall()
                    if str(r["sender_email"] or "").strip()
                }
            for s_em in senders:
                self.add_customer_rule(customer_id, "email", s_em, department=dept_clean)
                added_rules += 1
            target_eids.update(clean_ids)
            needs_reapply = True

        elif scope == "domain":
            with self._lock:
                ph = ",".join("?" for _ in clean_ids)
                senders = {
                    str(r["sender_email"] or "").strip().lower()
                    for r in self._conn.execute(
                        f"SELECT sender_email FROM emails WHERE id IN ({ph})",
                        clean_ids,
                    ).fetchall()
                    if "@" in str(r["sender_email"] or "")
                }
            for s_em in senders:
                dom = s_em.split("@", 1)[1]
                if dom in PUBLIC_FREEMAIL_DOMAINS:
                    self.add_customer_rule(customer_id, "email", s_em, department=dept_clean)
                else:
                    self.add_customer_rule(customer_id, "domain", dom, department=dept_clean)
                added_rules += 1
            target_eids.update(clean_ids)
            needs_reapply = True

        else:
            # selected_only
            target_eids.update(clean_ids)

        lock_val = 1 if scope in ("selected_only", "thread") else 0
        with self._lock:
            for tid in target_eids:
                row = self._conn.execute("SELECT subject, direction, department FROM emails WHERE id = ?", (tid,)).fetchone()
                if not row:
                    continue
                new_tkey = normalize_thread_key(str(row["subject"] or ""), customer_id)
                eff_dept = dept_clean if department.strip() else (str(row["department"] or "") or dept_clean)
                next_dir = "internal" if etype == "internal" else (
                    "inbound" if str(row["direction"]) == "internal" else str(row["direction"])
                )
                self._conn.execute(
                    """
                    UPDATE emails
                    SET customer_id = ?, department = ?, direction = ?, thread_key = ?, manual_customer_lock = ?
                    WHERE id = ?
                    """,
                    (customer_id, eff_dept, next_dir, new_tkey, lock_val, tid),
                )
            self._conn.commit()

        return {
            "updated_emails": len(target_eids),
            "added_rules": added_rules,
            "needs_reapply": needs_reapply,
        }

    def list_customers_with_stats(self) -> list[dict[str, Any]]:
        with self._lock:
            rows = self._conn.execute(
                """
                SELECT
                    c.*,
                    COUNT(DISTINCT e.id) AS email_count,
                    SUM(CASE WHEN e.reply_state = 'unreplied' THEN 1 ELSE 0 END) AS unreplied_count,
                    SUM(CASE WHEN e.reply_state = 'waiting_reply' THEN 1 ELSE 0 END) AS waiting_count,
                    SUM(CASE WHEN COALESCE(e.is_starred, 0) = 1 THEN 1 ELSE 0 END) AS starred_count,
                    MAX(e.received_at) AS last_email_at,
                    (
                        SELECT COUNT(*) FROM tasks t
                        WHERE t.customer_id = c.id AND t.status IN ('pending', 'snoozed')
                    ) AS open_task_count
                FROM customers c
                LEFT JOIN emails e ON e.customer_id = c.id
                GROUP BY c.id
                ORDER BY c.is_vip DESC, unreplied_count DESC, last_email_at DESC, c.display_name ASC
                """
            ).fetchall()
            dept_rows = self._conn.execute(
                """
                SELECT customer_id, department, COUNT(*) AS cnt
                FROM emails
                WHERE customer_id IS NOT NULL AND department != ''
                GROUP BY customer_id, department
                ORDER BY cnt DESC
                """
            ).fetchall()
            rule_depts = self._conn.execute(
                "SELECT DISTINCT customer_id, department FROM customer_rules WHERE department != ''"
            ).fetchall()
            dept_map: dict[int, list[dict[str, Any]]] = {}
            seen_d: dict[int, set[str]] = {}
            for dr in dept_rows:
                cid = int(dr["customer_id"])
                dname = str(dr["department"])
                dept_map.setdefault(cid, []).append({"name": dname, "count": int(dr["cnt"])})
                seen_d.setdefault(cid, set()).add(dname)
            for rr in rule_depts:
                cid = int(rr["customer_id"])
                dname = str(rr["department"])
                if dname not in seen_d.get(cid, set()):
                    dept_map.setdefault(cid, []).append({"name": dname, "count": 0})
                    seen_d.setdefault(cid, set()).add(dname)

            out: list[dict[str, Any]] = []
            for r in rows:
                d = dict(r)
                d["departments"] = dept_map.get(int(d["id"]), [])
                out.append(d)
            return out

    # ---------------- Emails, Attachments & FTS5 ----------------
    def _refresh_email_fts(self, email_id: int) -> None:
        row = self._conn.execute(
            """
            SELECT e.subject, e.sender_name, e.sender_email, e.recipients_json,
                   e.body_text, e.preview_text, e.ai_summary, e.department,
                   COALESCE(c.display_name, '') AS customer_name
            FROM emails e
            LEFT JOIN customers c ON c.id = e.customer_id
            WHERE e.id = ?
            """,
            (email_id,),
        ).fetchone()
        self._conn.execute("DELETE FROM emails_fts WHERE rowid = ?", (email_id,))
        if not row:
            self._conn.execute("DELETE FROM email_search_index WHERE email_id = ?", (email_id,))
            return
        att_rows = self._conn.execute(
            "SELECT filename, extracted_text, is_inline_noise FROM attachments WHERE email_id = ?",
            (email_id,),
        ).fetchall()
        att_names = " ".join(r["filename"] for r in att_rows if r["filename"] and not r["is_inline_noise"])
        att_texts = "\n".join(r["extracted_text"] for r in att_rows if r["extracted_text"])
        searchable_body = row["body_text"] or row["preview_text"] or ""
        subj_str = row["subject"] or ""
        self._conn.execute(
            """
            INSERT INTO emails_fts(rowid, subject, sender_name, sender_email, body_text, ai_summary, attachment_names, attachment_texts)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                email_id,
                subj_str,
                row["sender_name"] or "",
                row["sender_email"] or "",
                searchable_body,
                row["ai_summary"] or "",
                att_names,
                att_texts,
            ),
        )
        f_subj = _fold_vi_text(subj_str)
        f_body = _fold_vi_text(f"{row['body_text'] or ''}\n{row['preview_text'] or ''}")
        f_att = _fold_vi_text(f"{att_names}\n{att_texts}")
        f_extra = _fold_vi_text(
            "\n".join(
                [
                    row["ai_summary"] or "",
                    row["sender_name"] or "",
                    row["sender_email"] or "",
                    row["recipients_json"] or "",
                    row["customer_name"] or "",
                    row["department"] or "",
                ]
            )
        )
        f_all = f"{f_subj}\n{f_body}\n{f_extra}\n{f_att}"
        self._conn.execute(
            """
            INSERT INTO email_search_index(email_id, fold_subject, fold_body, fold_att, fold_all)
            VALUES (?, ?, ?, ?, ?)
            ON CONFLICT(email_id) DO UPDATE SET
                fold_subject = excluded.fold_subject,
                fold_body = excluded.fold_body,
                fold_att = excluded.fold_att,
                fold_all = excluded.fold_all
            """,
            (email_id, f_subj, f_body, f_att, f_all),
        )

    def upsert_email_header(
        self,
        account_id: int,
        header: RawMailHeader,
        customer_id: int | None,
        direction: str,
        is_direct_to_me: bool,
        thread_key: str,
        department: str = "",
    ) -> int:
        recipients_payload = json.dumps(
            {"to": header.to_recipients, "cc": header.cc_recipients},
            ensure_ascii=False,
        )
        raw_meta_str = json.dumps(header.raw_meta or {}, ensure_ascii=False)
        from outlook_assistant.followup_tracker import normalize_subject_base

        rec_utc = normalize_iso_utc(header.received_at_iso)
        inet_id = (header.internet_msg_id or "").strip()
        subj_base = normalize_subject_base(header.subject)
        clean_preview = re.sub(r"[\ufffc\ufffd]+", "", header.preview_text or "").strip()
        with self._lock:
            if inet_id:
                existing = self._conn.execute(
                    """
                    SELECT id, account_id, message_uid, connector_type, store_id, body_status,
                           customer_id, department, direction, is_direct_to_me, thread_key, recipients_json
                    FROM emails
                    WHERE message_uid = ? OR internet_msg_id = ?
                    ORDER BY CASE WHEN message_uid = ? THEN 0 ELSE 1 END ASC
                    LIMIT 1
                    """,
                    (header.message_uid, inet_id, header.message_uid),
                ).fetchone()
            else:
                existing = self._conn.execute(
                    """
                    SELECT id, account_id, message_uid, connector_type, store_id, body_status,
                           customer_id, department, direction, is_direct_to_me, thread_key, recipients_json
                    FROM emails
                    WHERE message_uid = ?
                    """,
                    (header.message_uid,),
                ).fetchone()

            if existing:
                eid = int(existing["id"])
                is_hydrated = existing["body_status"] == "hydrated"
                keep_cust = existing["customer_id"] if (is_hydrated and existing["customer_id"] is not None) else (customer_id if customer_id is not None else existing["customer_id"])
                keep_dept = existing["department"] if (is_hydrated and existing["department"]) else (department or existing["department"] or "")
                keep_dir = existing["direction"] if is_hydrated else direction
                keep_direct = int(existing["is_direct_to_me"]) if is_hydrated else int(is_direct_to_me)
                keep_tkey = existing["thread_key"] if (is_hydrated and existing["thread_key"]) else thread_key
                keep_recips = existing["recipients_json"] if is_hydrated else recipients_payload

                upgrading_to_direct = (
                    existing["connector_type"] == "classic_com"
                    and header.connector_type in {"imap_direct", "graph_oauth"}
                )
                next_acc_id = account_id if upgrading_to_direct else int(existing["account_id"])
                next_uid = header.message_uid if upgrading_to_direct else str(existing["message_uid"])
                next_ctype = header.connector_type if upgrading_to_direct else str(existing["connector_type"])
                next_store = header.store_id if upgrading_to_direct else (header.store_id or str(existing["store_id"]))
                next_bstatus = (
                    "preview_only"
                    if (upgrading_to_direct and existing["body_status"] == "oom_guarded")
                    else str(existing["body_status"])
                )

                self._conn.execute(
                    """
                    UPDATE emails
                    SET account_id = ?, message_uid = ?, connector_type = ?, store_id = ?,
                        folder_id = ?, entry_id = ?, body_status = ?, subject_base = ?,
                        is_unread = ?, importance = ?, has_attachments = ?,
                        customer_id = ?, department = ?, direction = ?, is_direct_to_me = ?, thread_key = ?, recipients_json = ?
                    WHERE id = ?
                    """,
                    (
                        next_acc_id,
                        next_uid,
                        next_ctype,
                        next_store,
                        header.folder_id,
                        header.entry_id,
                        next_bstatus,
                        subj_base,
                        int(header.is_unread),
                        int(header.importance),
                        int(header.has_attachments),
                        keep_cust,
                        keep_dept,
                        keep_dir,
                        keep_direct,
                        keep_tkey,
                        keep_recips,
                        eid,
                    ),
                )
                self._refresh_email_fts(eid)
                self._conn.commit()
                return eid

            cur = self._conn.execute(
                """
                INSERT INTO emails(
                    account_id, message_uid, connector_type, store_id, folder_id, entry_id,
                    internet_msg_id, in_reply_to, thread_key, customer_id, department, direction, is_direct_to_me,
                    subject, subject_base, sender_name, sender_email, recipients_json, received_at,
                    is_unread, importance, has_attachments, preview_text, body_text,
                    body_status, ai_status, raw_meta_json
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'preview_only', 'pending', ?)
                """,
                (
                    account_id,
                    header.message_uid,
                    header.connector_type,
                    header.store_id,
                    header.folder_id,
                    header.entry_id,
                    header.internet_msg_id,
                    header.in_reply_to,
                    thread_key,
                    customer_id,
                    department,
                    direction,
                    int(is_direct_to_me),
                    header.subject,
                    subj_base,
                    header.sender_name,
                    header.sender_email.strip().lower(),
                    recipients_payload,
                    rec_utc,
                    int(header.is_unread),
                    int(header.importance),
                    int(header.has_attachments),
                    clean_preview,
                    clean_preview,
                    raw_meta_str,
                ),
            )
            eid = int(cur.lastrowid)
            self._refresh_email_fts(eid)
            self._conn.commit()
            return eid

    def update_email_body_html(self, email_id: int, raw_html: str) -> str:
        clean_html = sanitize_email_html(raw_html) if raw_html else ""
        with self._lock:
            self._conn.execute(
                """
                INSERT INTO email_bodies(email_id, body_html)
                VALUES (?, ?)
                ON CONFLICT(email_id) DO UPDATE SET body_html = excluded.body_html
                """,
                (email_id, clean_html),
            )
            self._conn.execute("UPDATE emails SET body_html = '' WHERE id = ? AND body_html != ''", (email_id,))
            self._conn.commit()
        return clean_html

    def save_email_detail(
        self,
        email_id: int,
        detail: RawMailDetail,
        customer_id: int | None = None,
        direction: str | None = None,
        is_direct_to_me: bool | None = None,
        thread_key: str | None = None,
        department: str | None = None,
    ) -> None:
        clean_html = sanitize_email_html(detail.body_html) if detail.body_html else ""
        real_att_count = sum(1 for a in detail.attachments if not a.is_inline_noise)
        recipients_payload = json.dumps(
            {"to": detail.header.to_recipients, "cc": detail.header.cc_recipients},
            ensure_ascii=False,
        )
        with self._lock:
            cur_row = self._conn.execute("SELECT * FROM emails WHERE id = ?", (email_id,)).fetchone()
            if not cur_row:
                return
            body_text = re.sub(r"[\ufffc\ufffd]+", "", detail.body_text or cur_row["body_text"] or cur_row["preview_text"] or "").strip()
            from outlook_assistant.followup_tracker import normalize_subject_base

            subj_base = normalize_subject_base(detail.header.subject or cur_row["subject"] or "")
            self._conn.execute(
                """
                UPDATE emails
                SET body_text = ?, body_html = '', body_status = ?, subject_base = ?,
                    has_attachments = ?, real_attachment_count = ?,
                    recipients_json = ?,
                    sender_email = COALESCE(NULLIF(?, ''), sender_email),
                    internet_msg_id = COALESCE(NULLIF(?, ''), internet_msg_id),
                    in_reply_to = COALESCE(NULLIF(?, ''), in_reply_to),
                    customer_id = ?, department = ?, direction = ?, is_direct_to_me = ?, thread_key = ?
                WHERE id = ?
                """,
                (
                    body_text,
                    detail.body_status,
                    subj_base,
                    int(bool(detail.attachments) or bool(cur_row["has_attachments"])),
                    real_att_count,
                    recipients_payload,
                    detail.header.sender_email.strip().lower(),
                    detail.header.internet_msg_id,
                    detail.header.in_reply_to,
                    customer_id if customer_id is not None else cur_row["customer_id"],
                    department if (department is not None and department != "") else (cur_row["department"] or ""),
                    direction if direction is not None else cur_row["direction"],
                    int(is_direct_to_me) if is_direct_to_me is not None else cur_row["is_direct_to_me"],
                    thread_key if thread_key is not None else cur_row["thread_key"],
                    email_id,
                ),
            )
            if clean_html:
                self._conn.execute(
                    """
                    INSERT INTO email_bodies(email_id, body_html)
                    VALUES (?, ?)
                    ON CONFLICT(email_id) DO UPDATE SET body_html = excluded.body_html
                    """,
                    (email_id, clean_html),
                )
            for att in detail.attachments:
                self._conn.execute(
                    """
                    INSERT INTO attachments(email_id, att_index, filename, ext, size_bytes, content_id, is_inline_noise)
                    VALUES (?, ?, ?, ?, ?, ?, ?)
                    ON CONFLICT(email_id, att_index) DO UPDATE SET
                        filename = excluded.filename,
                        ext = excluded.ext,
                        size_bytes = excluded.size_bytes,
                        content_id = excluded.content_id,
                        is_inline_noise = excluded.is_inline_noise
                    """,
                    (
                        email_id,
                        att.att_index,
                        att.filename,
                        att.ext.lower(),
                        att.size_bytes,
                        att.content_id,
                        int(att.is_inline_noise),
                    ),
                )
            self._refresh_email_fts(email_id)
            self._conn.commit()

    def mark_email_body_status(self, email_id: int, body_status: str) -> None:
        with self._lock:
            self._conn.execute("UPDATE emails SET body_status = ? WHERE id = ?", (body_status, email_id))
            self._conn.commit()

    def update_attachment_extracted_text(
        self, email_id: int, att_index: int, extracted_text: str, sha256: str = ""
    ) -> None:
        with self._lock:
            self._conn.execute(
                "UPDATE attachments SET extracted_text = ?, sha256 = COALESCE(NULLIF(?, ''), sha256) WHERE email_id = ? AND att_index = ?",
                (extracted_text, sha256, email_id, att_index),
            )
            self._refresh_email_fts(email_id)
            self._conn.commit()

    def get_cached_attachment_text(self, cache_key: str) -> str | None:
        with self._lock:
            row = self._conn.execute(
                "SELECT extracted_text FROM attachment_text_cache WHERE cache_key = ?", (cache_key,)
            ).fetchone()
            return str(row["extracted_text"]) if row else None

    def set_cached_attachment_text(self, cache_key: str, extracted_text: str) -> None:
        with self._lock:
            self._conn.execute(
                """
                INSERT INTO attachment_text_cache(cache_key, extracted_text, created_at)
                VALUES (?, ?, ?)
                ON CONFLICT(cache_key) DO UPDATE SET extracted_text = excluded.extracted_text
                """,
                (cache_key, extracted_text, _now_iso()),
            )
            self._conn.commit()

    def save_email_analysis(
        self,
        email_id: int,
        ai_status: str,
        summary: str,
        category: str,
        priority: str,
        extracted_refs: list[str],
        suggested_reply: str,
        needs_user_reply: bool = False,
        expects_their_reply: bool = False,
    ) -> None:
        with self._lock:
            self._conn.execute(
                """
                UPDATE emails
                SET ai_status = ?, ai_summary = ?, ai_category = ?, ai_priority = ?,
                    extracted_refs_json = ?, suggested_reply = ?,
                    needs_user_reply = ?, expects_their_reply = ?
                WHERE id = ?
                """,
                (
                    ai_status,
                    summary,
                    category,
                    priority,
                    json.dumps(extracted_refs, ensure_ascii=False),
                    suggested_reply,
                    int(needs_user_reply),
                    int(expects_their_reply),
                    email_id,
                ),
            )
            self._refresh_email_fts(email_id)
            self._conn.commit()

    def get_email_body_for_viewer(self, email_id: int) -> dict[str, Any] | None:
        with self._lock:
            row = self._conn.execute(
                """
                SELECT e.id, e.body_status, e.body_text, e.preview_text,
                       COALESCE(NULLIF(eb.body_html, ''), e.body_html) AS body_html
                FROM emails e
                LEFT JOIN email_bodies eb ON eb.email_id = e.id
                WHERE e.id = ?
                """,
                (email_id,),
            ).fetchone()
            return dict(row) if row else None

    def get_active_user_emails(
        self,
        explicit_my_emails: list[str] | None = None,
        _conn: sqlite3.Connection | None = None,
    ) -> list[str]:
        """Resolve all email addresses belonging to the active user on this machine (multi-user safe, zero hardcoding)."""
        email_re = re.compile(r"([a-zA-Z0-9_.+\-]+@[a-zA-Z0-9\-]+\.[a-zA-Z0-9.\-]+)")
        collected: list[str] = []
        seen: set[str] = set()

        def _push(raw_val: str) -> None:
            m = email_re.search((raw_val or "").strip())
            if m:
                addr = m.group(1).lower()
                if addr not in seen:
                    seen.add(addr)
                    collected.append(addr)

        if explicit_my_emails:
            for item in explicit_my_emails:
                _push(str(item or ""))
        else:
            settings_file = self.db_path.parent / "settings.json"
            if settings_file.is_file():
                try:
                    raw_cfg = json.loads(settings_file.read_text(encoding="utf-8"))
                    for item in raw_cfg.get("my_emails") or []:
                        _push(str(item or ""))
                except Exception:
                    pass

        def _query_accounts(conn_obj: sqlite3.Connection) -> None:
            acc_rows = conn_obj.execute(
                "SELECT email_address, enabled FROM accounts WHERE email_address != '' ORDER BY enabled DESC, id ASC"
            ).fetchall()
            has_enabled_email = any(int(r["enabled"] or 0) == 1 for r in acc_rows)
            for r in acc_rows:
                if has_enabled_email and int(r["enabled"] or 0) != 1:
                    continue
                _push(str(r["email_address"] or ""))

            if not collected:
                top_sent = conn_obj.execute(
                    """
                    SELECT lower(sender_email) AS se, COUNT(*) AS cnt
                    FROM emails
                    WHERE (folder_id = 'local_sent' OR direction = 'outbound')
                      AND sender_email LIKE '%@%'
                    GROUP BY lower(sender_email)
                    ORDER BY cnt DESC
                    LIMIT 1
                    """
                ).fetchone()
                if top_sent and top_sent["se"]:
                    _push(str(top_sent["se"]))

        if _conn is not None:
            _query_accounts(_conn)
        else:
            with self._lock:
                _query_accounts(self._conn)

        return collected

    def _get_sent_monitored_folder_pairs(
        self,
        _conn: sqlite3.Connection | None = None,
    ) -> set[tuple[int, str]]:
        if _conn is not None:
            rows = _conn.execute(
                "SELECT account_id, folder_id FROM monitored_folders WHERE folder_role = 'sent'"
            ).fetchall()
            return {(int(r["account_id"]), str(r["folder_id"])) for r in rows}
        with self._lock:
            rows = self._conn.execute(
                "SELECT account_id, folder_id FROM monitored_folders WHERE folder_role = 'sent'"
            ).fetchall()
            return {(int(r["account_id"]), str(r["folder_id"])) for r in rows}

    def _build_user_sent_sql_predicate(
        self,
        alias: str = "e",
        active_emails: list[str] | None = None,
    ) -> tuple[str, list[Any]]:
        active = active_emails if active_emails is not None else self.get_active_user_emails()
        parts = [
            f"{alias}.direction = 'outbound'",
            f"{alias}.folder_id = 'local_sent'",
            f"EXISTS (SELECT 1 FROM monitored_folders mf_sent WHERE mf_sent.account_id = {alias}.account_id AND mf_sent.folder_id = {alias}.folder_id AND mf_sent.folder_role = 'sent')",
        ]
        params: list[Any] = []
        if active:
            ph = ",".join("?" for _ in active)
            parts.append(f"lower({alias}.sender_email) IN ({ph})")
            params.extend(active)
        return (f"({' OR '.join(parts)})", params)

    @staticmethod
    def _is_row_user_sent(
        row_dict: dict[str, Any],
        active_set: set[str],
        sent_folder_pairs: set[tuple[int, str]],
    ) -> bool:
        if row_dict.get("direction") == "outbound" or row_dict.get("folder_id") == "local_sent":
            return True
        if (int(row_dict.get("account_id") or 0), str(row_dict.get("folder_id") or "")) in sent_folder_pairs:
            return True
        s_em = str(row_dict.get("sender_email") or "").strip().lower()
        return bool(s_em and s_em in active_set)

    def list_existing_mail_dedup_index(
        self,
    ) -> tuple[set[str], set[str], dict[str, dict[str, Any]], dict[tuple[str, str, str], dict[str, Any]]]:
        """Load O(1) in-memory deduplication sets (message_uid, normalized local path, internet_msg_id, fallback envelope key)."""
        import os
        from outlook_assistant.followup_tracker import normalize_subject_base

        known_uids: set[str] = set()
        known_paths: set[str] = set()
        by_inet_id: dict[str, dict[str, Any]] = {}
        by_envelope_key: dict[tuple[str, str, str], dict[str, Any]] = {}

        def _add_path(p_str: str) -> None:
            s = (p_str or "").strip()
            if s and (":" in s or s.startswith("\\") or s.startswith("/")):
                try:
                    known_paths.add(os.path.normcase(os.path.abspath(s)))
                except Exception:
                    pass

        with self._lock:
            rows = self._conn.execute(
                """
                SELECT id, message_uid, connector_type, entry_id, internet_msg_id,
                       sender_email, subject, subject_base, received_at,
                       body_status, raw_meta_json, COALESCE(manual_customer_lock, 0) AS manual_lock
                FROM emails
                """
            ).fetchall()

        for r in rows:
            uid = str(r["message_uid"] or "")
            if uid:
                known_uids.add(uid)
            if r["connector_type"] == "file_import":
                _add_path(str(r["entry_id"] or ""))
            raw_meta_str = str(r["raw_meta_json"] or "")
            if raw_meta_str and raw_meta_str != "{}":
                try:
                    meta = json.loads(raw_meta_str)
                    _add_path(str(meta.get("source_path") or ""))
                    for bp in meta.get("backup_paths") or []:
                        _add_path(str(bp or ""))
                except Exception:
                    pass
            info = {
                "id": int(r["id"]),
                "connector_type": str(r["connector_type"] or ""),
                "body_status": str(r["body_status"] or ""),
                "manual_lock": int(r["manual_lock"] or 0),
            }
            inet = str(r["internet_msg_id"] or "").strip()
            if inet and inet not in by_inet_id:
                by_inet_id[inet] = info
            s_em = str(r["sender_email"] or "").strip().lower()
            s_base = str(r["subject_base"] or "").strip() or normalize_subject_base(str(r["subject"] or ""))
            rec_min = str(r["received_at"] or "")[:16]
            if s_em and s_base and rec_min:
                env_k = (s_em, s_base, rec_min)
                if env_k not in by_envelope_key or r["connector_type"] != "file_import":
                    by_envelope_key[env_k] = info
        return (known_uids, known_paths, by_inet_id, by_envelope_key)

    def bulk_persist_local_import_batch(
        self,
        account_id: int,
        actions: list[dict[str, Any]],
    ) -> dict[str, list[int]]:
        """Persist a batch of local .msg/.eml actions (insert_new, hydrate_existing, link_path) inside a single transaction."""
        from outlook_assistant.followup_tracker import normalize_subject_base

        inserted_ids: list[int] = []
        hydrated_ids: list[int] = []
        if not actions:
            return {"inserted_ids": inserted_ids, "hydrated_ids": hydrated_ids}

        with self._lock:
            for act in actions:
                kind = act["kind"]
                if kind == "link_path":
                    eid = int(act["email_id"])
                    src_p = str(act["source_path"])
                    cur_row = self._conn.execute("SELECT raw_meta_json FROM emails WHERE id = ?", (eid,)).fetchone()
                    if not cur_row:
                        continue
                    try:
                        meta = json.loads(cur_row["raw_meta_json"] or "{}")
                    except Exception:
                        meta = {}
                    bpaths = list(meta.get("backup_paths") or [])
                    if src_p not in bpaths:
                        bpaths.append(src_p)
                    meta["backup_paths"] = bpaths
                    if not meta.get("source_path"):
                        meta["source_path"] = src_p
                    self._conn.execute(
                        "UPDATE emails SET raw_meta_json = ? WHERE id = ?",
                        (json.dumps(meta, ensure_ascii=False), eid),
                    )

                elif kind == "hydrate_existing":
                    eid = int(act["email_id"])
                    detail: RawMailDetail = act["detail"]
                    clean_html = str(act.get("clean_html") or "")
                    src_p = str(act["source_path"])
                    ident = act.get("ident")
                    tkey = act.get("thread_key")
                    cur_row = self._conn.execute("SELECT * FROM emails WHERE id = ?", (eid,)).fetchone()
                    if not cur_row:
                        continue
                    try:
                        meta = json.loads(cur_row["raw_meta_json"] or "{}")
                    except Exception:
                        meta = {}
                    if not meta.get("source_path"):
                        meta["source_path"] = src_p
                    bpaths = list(meta.get("backup_paths") or [])
                    if src_p not in bpaths:
                        bpaths.append(src_p)
                    meta["backup_paths"] = bpaths

                    real_att_count = sum(1 for a in detail.attachments if not a.is_inline_noise)
                    recips_payload = json.dumps(
                        {"to": detail.header.to_recipients, "cc": detail.header.cc_recipients},
                        ensure_ascii=False,
                    )
                    body_text = re.sub(
                        r"[\ufffc\ufffd]+",
                        "",
                        detail.body_text or cur_row["body_text"] or cur_row["preview_text"] or "",
                    ).strip()
                    subj_base = normalize_subject_base(detail.header.subject or cur_row["subject"] or "")
                    is_locked = int(cur_row["manual_customer_lock"] or 0) == 1
                    next_cid = (
                        cur_row["customer_id"]
                        if (is_locked and cur_row["customer_id"] is not None)
                        else (ident.customer_id if (ident and ident.customer_id is not None) else cur_row["customer_id"])
                    )
                    next_dept = (
                        cur_row["department"]
                        if (is_locked and cur_row["department"])
                        else ((ident.department if ident else "") or cur_row["department"] or "")
                    )
                    next_dir = cur_row["direction"] if is_locked else ((ident.direction if ident else None) or cur_row["direction"])
                    next_direct = int(ident.is_direct_to_me) if ident else int(cur_row["is_direct_to_me"])

                    self._conn.execute(
                        """
                        UPDATE emails
                        SET body_text = ?, body_html = '', body_status = 'hydrated', subject_base = ?,
                            has_attachments = ?, real_attachment_count = ?, recipients_json = ?,
                            sender_email = COALESCE(NULLIF(?, ''), sender_email),
                            internet_msg_id = COALESCE(NULLIF(?, ''), internet_msg_id),
                            in_reply_to = COALESCE(NULLIF(?, ''), in_reply_to),
                            customer_id = ?, department = ?, direction = ?, is_direct_to_me = ?,
                            thread_key = ?, raw_meta_json = ?
                        WHERE id = ?
                        """,
                        (
                            body_text,
                            subj_base,
                            int(bool(detail.attachments) or bool(cur_row["has_attachments"])),
                            real_att_count,
                            recips_payload,
                            detail.header.sender_email.strip().lower(),
                            detail.header.internet_msg_id,
                            detail.header.in_reply_to,
                            next_cid,
                            next_dept,
                            next_dir,
                            next_direct,
                            tkey or cur_row["thread_key"],
                            json.dumps(meta, ensure_ascii=False),
                            eid,
                        ),
                    )
                    if clean_html:
                        self._conn.execute(
                            """
                            INSERT INTO email_bodies(email_id, body_html)
                            VALUES (?, ?)
                            ON CONFLICT(email_id) DO UPDATE SET body_html = excluded.body_html
                            """,
                            (eid, clean_html),
                        )
                    for att in detail.attachments:
                        self._conn.execute(
                            """
                            INSERT INTO attachments(email_id, att_index, filename, ext, size_bytes, content_id, is_inline_noise)
                            VALUES (?, ?, ?, ?, ?, ?, ?)
                            ON CONFLICT(email_id, att_index) DO UPDATE SET
                                filename = excluded.filename,
                                ext = excluded.ext,
                                size_bytes = excluded.size_bytes,
                                content_id = excluded.content_id,
                                is_inline_noise = excluded.is_inline_noise
                            """,
                            (
                                eid,
                                att.att_index,
                                att.filename,
                                att.ext.lower(),
                                att.size_bytes,
                                att.content_id,
                                int(att.is_inline_noise),
                            ),
                        )
                    self._refresh_email_fts(eid)
                    hydrated_ids.append(eid)

                elif kind == "insert_new":
                    detail = act["detail"]
                    hdr = detail.header
                    clean_html = str(act.get("clean_html") or "")
                    ident = act["ident"]
                    tkey = str(act["thread_key"])
                    analysis = act["analysis"]

                    existing_uid = self._conn.execute(
                        "SELECT id FROM emails WHERE message_uid = ?",
                        (hdr.message_uid,),
                    ).fetchone()
                    if existing_uid:
                        continue

                    recips_payload = json.dumps(
                        {"to": hdr.to_recipients, "cc": hdr.cc_recipients},
                        ensure_ascii=False,
                    )
                    raw_meta_str = json.dumps(hdr.raw_meta or {}, ensure_ascii=False)
                    rec_utc = normalize_iso_utc(hdr.received_at_iso)
                    subj_base = normalize_subject_base(hdr.subject)
                    clean_preview = re.sub(r"[\ufffc\ufffd]+", "", hdr.preview_text or "").strip()
                    body_text = re.sub(r"[\ufffc\ufffd]+", "", detail.body_text or clean_preview).strip()
                    real_att_count = sum(1 for a in detail.attachments if not a.is_inline_noise)

                    cur = self._conn.execute(
                        """
                        INSERT INTO emails(
                            account_id, message_uid, connector_type, store_id, folder_id, entry_id,
                            internet_msg_id, in_reply_to, thread_key, customer_id, department, direction, is_direct_to_me,
                            subject, subject_base, sender_name, sender_email, recipients_json, received_at,
                            is_unread, importance, has_attachments, real_attachment_count, preview_text, body_text, body_html,
                            body_status, ai_status, ai_summary, ai_category, ai_priority,
                            extracted_refs_json, suggested_reply, needs_user_reply, expects_their_reply, raw_meta_json
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, '', 'hydrated', 'analyzed', ?, ?, ?, ?, ?, ?, ?, ?)
                        """,
                        (
                            account_id,
                            hdr.message_uid,
                            hdr.connector_type,
                            hdr.store_id,
                            hdr.folder_id,
                            hdr.entry_id,
                            hdr.internet_msg_id,
                            hdr.in_reply_to,
                            tkey,
                            ident.customer_id,
                            ident.department,
                            ident.direction,
                            int(ident.is_direct_to_me),
                            hdr.subject,
                            subj_base,
                            hdr.sender_name,
                            hdr.sender_email.strip().lower(),
                            recips_payload,
                            rec_utc,
                            int(hdr.is_unread),
                            int(hdr.importance),
                            int(bool(detail.attachments) or bool(hdr.has_attachments)),
                            real_att_count,
                            clean_preview,
                            body_text,
                            analysis.summary,
                            analysis.category,
                            analysis.priority,
                            json.dumps(analysis.extracted_po_or_refs, ensure_ascii=False),
                            analysis.suggested_reply,
                            int(analysis.needs_user_reply),
                            int(analysis.expects_their_reply),
                            raw_meta_str,
                        ),
                    )
                    eid = int(cur.lastrowid)
                    if clean_html:
                        self._conn.execute(
                            "INSERT OR REPLACE INTO email_bodies(email_id, body_html) VALUES (?, ?)",
                            (eid, clean_html),
                        )
                    for att in detail.attachments:
                        self._conn.execute(
                            """
                            INSERT INTO attachments(email_id, att_index, filename, ext, size_bytes, content_id, is_inline_noise)
                            VALUES (?, ?, ?, ?, ?, ?, ?)
                            """,
                            (
                                eid,
                                att.att_index,
                                att.filename,
                                att.ext.lower(),
                                att.size_bytes,
                                att.content_id,
                                int(att.is_inline_noise),
                            ),
                        )
                    self._refresh_email_fts(eid)
                    inserted_ids.append(eid)

            self._conn.commit()

        return {"inserted_ids": inserted_ids, "hydrated_ids": hydrated_ids}

    def get_email(self, email_id: int) -> dict[str, Any] | None:
        with self._lock:
            row = self._conn.execute(
                """
                SELECT e.*, COALESCE(NULLIF(eb.body_html, ''), e.body_html) AS _stored_body_html,
                       c.display_name AS customer_name, c.is_vip AS customer_is_vip,
                       c.color_tag AS customer_color, c.entity_type AS customer_entity_type,
                       c.default_department AS customer_default_department
                FROM emails e
                LEFT JOIN email_bodies eb ON eb.email_id = e.id
                LEFT JOIN customers c ON c.id = e.customer_id
                WHERE e.id = ?
                """,
                (email_id,),
            ).fetchone()
            if not row:
                return None
            d = self._email_row_to_dict(row)
            d["attachments"] = [
                dict(a)
                for a in self._conn.execute(
                    "SELECT * FROM attachments WHERE email_id = ? ORDER BY att_index ASC", (email_id,)
                ).fetchall()
            ]
            d["tasks"] = [
                dict(t)
                for t in self._conn.execute(
                    "SELECT * FROM tasks WHERE email_id = ? ORDER BY id ASC", (email_id,)
                ).fetchall()
            ]
            active_set = set(self.get_active_user_emails())
            sent_pairs = self._get_sent_monitored_folder_pairs()
            d["is_user_sent"] = self._is_row_user_sent(d, active_set, sent_pairs)
            return d

    def _email_row_to_dict(self, row: sqlite3.Row) -> dict[str, Any]:
        d = dict(row)
        if "_stored_body_html" in d:
            d["body_html"] = str(d.pop("_stored_body_html") or d.get("body_html") or "")
        d["recipients"] = json.loads(d.get("recipients_json") or '{"to":[],"cc":[]}')
        d["extracted_refs"] = json.loads(d.get("extracted_refs_json") or "[]")
        d["department"] = str(d.get("department") or d.get("customer_default_department") or "")
        if not d.get("customer_entity_type"):
            d["customer_entity_type"] = "internal" if d.get("direction") == "internal" else "customer"
        return d

    def set_emails_starred(
        self,
        email_ids: list[int],
        starred: bool,
        apply_to_thread: bool = False,
    ) -> int:
        target_ids = {int(x) for x in email_ids if int(x) > 0}
        if not target_ids:
            return 0
        if apply_to_thread:
            for eid in list(target_ids):
                for m in self.list_thread_emails(eid):
                    target_ids.add(int(m["id"]))
        id_list = list(target_ids)
        ph = ",".join("?" for _ in id_list)
        star_int = 1 if starred else 0
        ts = _now_iso() if starred else ""
        with self._lock:
            self._conn.execute(
                f"UPDATE emails SET is_starred = ?, starred_at = ? WHERE id IN ({ph})",
                [star_int, ts, *id_list],
            )
            self._conn.commit()
        return len(id_list)

    def search_emails_fts(
        self,
        query: str,
        customer_id: int | None = None,
        limit: int = 100,
        starred_only: bool = False,
    ) -> list[dict[str, Any]]:
        tokens = [t for t in re.findall(r"\w+", query.strip(), flags=re.UNICODE) if t]
        if not tokens:
            return self.list_emails(view="starred" if starred_only else "all", customer_id=customer_id, limit=limit)
        fts_expr = " AND ".join(f'"{t}"*' for t in tokens)
        sql = """
            SELECT e.*, c.display_name AS customer_name, c.is_vip AS customer_is_vip,
                   c.color_tag AS customer_color, c.entity_type AS customer_entity_type,
                   c.default_department AS customer_default_department
            FROM emails_fts f
            JOIN emails e ON e.id = f.rowid
            LEFT JOIN customers c ON c.id = e.customer_id
            WHERE emails_fts MATCH ?
        """
        params: list[Any] = [fts_expr]
        if customer_id is not None:
            sql += " AND e.customer_id = ?"
            params.append(customer_id)
        if starred_only:
            sql += " AND COALESCE(e.is_starred, 0) = 1"
        sql += " ORDER BY e.received_at DESC LIMIT ?"
        params.append(limit)
        with self._lock:
            rows = self._conn.execute(sql, params).fetchall()
            if rows:
                return [self._email_row_to_dict(r) for r in rows]
        return self.list_emails(
            view="starred" if starred_only else "all",
            customer_id=customer_id,
            search_query=query,
            limit=limit,
        )

    @staticmethod
    def _conversation_group_key(row_dict: dict[str, Any]) -> str:
        from outlook_assistant.followup_tracker import normalize_subject_base

        sb = str(row_dict.get("subject_base") or "").strip()
        if not sb and row_dict.get("subject"):
            sb = normalize_subject_base(str(row_dict.get("subject") or ""))
        if sb and sb != "no-subject" and (len(sb) >= 10 or any(ch.isdigit() for ch in sb)):
            return f"sb:{sb}"
        tkey = str(row_dict.get("thread_key") or "").strip()
        if tkey and not tkey.endswith(":no-subject"):
            return f"tk:{tkey}"
        return f"id:{row_dict.get('id')}"

    def list_thread_emails(self, email_id: int) -> list[dict[str, Any]]:
        from outlook_assistant.followup_tracker import normalize_subject_base

        with self._lock:
            target = self._conn.execute("SELECT * FROM emails WHERE id = ?", (email_id,)).fetchone()
            if not target:
                return []
            t_id = int(target["id"])
            t_key = str(target["thread_key"] or "").strip()
            s_base = str(target["subject_base"] or "").strip() or normalize_subject_base(str(target["subject"] or ""))
            c_id = target["customer_id"]
            inet_id = str(target["internet_msg_id"] or "").strip()
            reply_to = str(target["in_reply_to"] or "").strip()

            conds = ["e.id = ?"]
            params: list[Any] = [t_id]

            if t_key and not t_key.endswith(":no-subject"):
                conds.append("e.thread_key = ?")
                params.append(t_key)

            if s_base and s_base != "no-subject":
                if len(s_base) >= 10 or any(ch.isdigit() for ch in s_base):
                    conds.append("e.subject_base = ?")
                    params.append(s_base)
                else:
                    conds.append("(e.subject_base = ? AND (e.customer_id IS ? OR e.customer_id IS NULL))")
                    params.extend([s_base, c_id])

            if inet_id:
                conds.append("e.in_reply_to = ?")
                params.append(inet_id)
            if reply_to:
                conds.append("(e.internet_msg_id = ? OR e.in_reply_to = ?)")
                params.extend([reply_to, reply_to])

            sql = f"""
                SELECT e.*, c.display_name AS customer_name, c.is_vip AS customer_is_vip,
                       c.color_tag AS customer_color, c.entity_type AS customer_entity_type,
                       c.default_department AS customer_default_department
                FROM emails e
                LEFT JOIN customers c ON c.id = e.customer_id
                WHERE {' OR '.join(conds)}
                ORDER BY e.received_at ASC, e.id ASC
            """
            rows = self._conn.execute(sql, params).fetchall()
            active_set = set(self.get_active_user_emails())
            sent_pairs = self._get_sent_monitored_folder_pairs()
            out: list[dict[str, Any]] = []
            for r in rows:
                d = self._email_row_to_dict(r)
                d["is_user_sent"] = self._is_row_user_sent(d, active_set, sent_pairs)
                # Strip heavy full base64 HTML in thread summary list except keep body_text/preview_text & basic meta
                d.pop("body_html", None)
                out.append(d)
            return out

    def _attach_thread_counts_and_group(
        self,
        items: list[dict[str, Any]],
        group_threads: bool = False,
        limit: int = 150,
        _conn: sqlite3.Connection | None = None,
    ) -> list[dict[str, Any]]:
        if not items:
            return []

        sb_keys: set[str] = set()
        tk_keys: set[str] = set()
        for it in items:
            gk = self._conversation_group_key(it)
            it["_conv_key"] = gk
            if gk.startswith("sb:"):
                sb_keys.add(gk[3:])
            elif gk.startswith("tk:"):
                tk_keys.add(gk[3:])

        sb_counts: dict[str, int] = {}
        tk_counts: dict[str, int] = {}
        qconn = _conn if _conn is not None else self._get_read_conn()
        if sb_keys:
            sb_list = list(sb_keys)
            for i in range(0, len(sb_list), 450):
                chunk = sb_list[i : i + 450]
                ph = ",".join("?" for _ in chunk)
                for r in qconn.execute(
                    f"SELECT subject_base, COUNT(*) AS cnt FROM emails WHERE subject_base IN ({ph}) GROUP BY subject_base",
                    chunk,
                ).fetchall():
                    sb_counts[str(r["subject_base"])] = int(r["cnt"])
        if tk_keys:
            tk_list = list(tk_keys)
            for i in range(0, len(tk_list), 450):
                chunk = tk_list[i : i + 450]
                ph = ",".join("?" for _ in chunk)
                for r in qconn.execute(
                    f"SELECT thread_key, COUNT(*) AS cnt FROM emails WHERE thread_key IN ({ph}) GROUP BY thread_key",
                    chunk,
                ).fetchall():
                    tk_counts[str(r["thread_key"])] = int(r["cnt"])

        for it in items:
            gk = it["_conv_key"]
            if gk.startswith("sb:"):
                it["thread_count"] = max(1, sb_counts.get(gk[3:], 1))
            elif gk.startswith("tk:"):
                it["thread_count"] = max(1, tk_counts.get(gk[3:], 1))
            else:
                it["thread_count"] = 1

        if not group_threads:
            for it in items:
                it.pop("_conv_key", None)
            return items[:limit]

        grouped_out: list[dict[str, Any]] = []
        seen_groups: dict[str, dict[str, Any]] = {}
        for it in items:
            gk = it.pop("_conv_key")
            if gk not in seen_groups:
                seen_groups[gk] = it
                grouped_out.append(it)
            else:
                rep = seen_groups[gk]
                if it.get("reply_state") == "unreplied" and rep.get("reply_state") != "unreplied":
                    rep["reply_state"] = "unreplied"
                if (it.get("real_attachment_count") or 0) > 0 and not rep.get("has_attachments"):
                    rep["has_attachments"] = 1
                if it.get("is_starred") and not rep.get("is_starred"):
                    rep["thread_has_starred"] = 1
        return grouped_out[:limit]

    def list_emails(
        self,
        view: str = "all",
        customer_id: int | None = None,
        search_query: str = "",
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
    ) -> list[dict[str, Any]]:
        rconn = self._get_read_conn()
        scope = (search_scope or "all").strip().lower()
        word_tokens = _parse_search_tokens(search_query) if search_query.strip() else []
        has_person_filter = bool(sender.strip() or recipient.strip())
        has_text_or_person_filter = bool(word_tokens or has_person_filter)

        has_explicit_diacritic_tokens = any(t.lower() != _fold_vi_text(t.lower()) for t in word_tokens)
        has_json_key_overlap = scope == "all" and any(
            _fold_vi_text(t) in '{"to":[],"cc":[],"name":"","email":""}' for t in word_tokens if _fold_vi_text(t)
        )
        needs_python_token_verify = bool(
            word_tokens and (has_explicit_diacritic_tokens or has_json_key_overlap)
        )

        base_target = (limit * 3 if group_threads else limit) + offset
        if not has_text_or_person_filter:
            fetch_limit = limit * 3 if group_threads else limit
        elif not has_person_filter and not needs_python_token_verify:
            fetch_limit = min(5000, max(base_target + 60, 450))
        else:
            fetch_limit = min(5000, max(base_target * 4, 2200))

        clauses: list[str] = []
        params: list[Any] = []
        if customer_id is not None:
            clauses.append("e.customer_id = ?")
            params.append(customer_id)
        if entity_type:
            et = entity_type.strip().lower()
            if et == "internal":
                clauses.append("(e.direction = 'internal' OR c.entity_type = 'internal')")
            else:
                clauses.append("c.entity_type = ?")
                params.append(et)
        if department.strip():
            clauses.append("(lower(e.department) = lower(?) OR (e.department = '' AND lower(COALESCE(c.default_department, '')) = lower(?)))")
            params.extend([department.strip(), department.strip()])

        active_user_emails = self.get_active_user_emails(_conn=rconn)
        active_user_set = set(active_user_emails)
        sent_folder_pairs = self._get_sent_monitored_folder_pairs(_conn=rconn)
        user_sent_sql, user_sent_params = self._build_user_sent_sql_predicate("e", active_user_emails)

        df = direction_filter.strip().lower()
        if df in ("user_sent", "sent"):
            clauses.append(user_sent_sql)
            params.extend(user_sent_params)
        elif df in ("user_received", "received"):
            clauses.append(f"NOT {user_sent_sql}")
            params.extend(user_sent_params)
        elif df == "inbound":
            clauses.append("e.direction = 'inbound'")
        elif df == "direct_to_me":
            clauses.append("COALESCE(e.is_direct_to_me, 0) = 1")
        elif df == "cc_only":
            clauses.append("e.direction = 'inbound' AND COALESCE(e.is_direct_to_me, 0) = 0")
        elif df == "outbound":
            clauses.append(user_sent_sql)
            params.extend(user_sent_params)
        elif df == "outbound_teammate":
            clauses.append("e.direction = 'outbound_teammate'")
        elif df == "internal":
            clauses.append("(e.direction = 'internal' OR c.entity_type = 'internal')")

        af = attachment_filter.strip().lower()
        if af == "has_files":
            clauses.append("(e.real_attachment_count > 0 OR e.has_attachments = 1)")
        elif af == "no_files":
            clauses.append("(e.real_attachment_count = 0 AND e.has_attachments = 0)")
        elif af == "pdf":
            clauses.append("EXISTS (SELECT 1 FROM attachments a WHERE a.email_id = e.id AND a.is_inline_noise = 0 AND lower(a.ext) = '.pdf')")
        elif af == "excel":
            clauses.append("EXISTS (SELECT 1 FROM attachments a WHERE a.email_id = e.id AND a.is_inline_noise = 0 AND lower(a.ext) IN ('.xlsx', '.xls', '.xlsm', '.csv'))")
        elif af == "word":
            clauses.append("EXISTS (SELECT 1 FROM attachments a WHERE a.email_id = e.id AND a.is_inline_noise = 0 AND lower(a.ext) IN ('.docx', '.doc'))")
        elif af == "starred":
            clauses.append("COALESCE(e.is_starred, 0) = 1")

        if view == "sent" and df not in (
            "user_received",
            "received",
            "inbound",
            "direct_to_me",
            "cc_only",
            "outbound_teammate",
        ):
            clauses.append(user_sent_sql)
            params.extend(user_sent_params)
        elif view == "received" and df not in ("user_sent", "sent", "outbound"):
            clauses.append(f"NOT {user_sent_sql}")
            params.extend(user_sent_params)
        elif view == "unreplied":
            clauses.append("e.reply_state = 'unreplied'")
        elif view == "starred":
            clauses.append("COALESCE(e.is_starred, 0) = 1")
        elif view == "waiting_reply":
            clauses.append("e.reply_state = 'waiting_reply'")
        elif view == "internal":
            clauses.append("e.direction = 'internal'")
        elif view == "has_attachments":
            clauses.append("(e.real_attachment_count > 0 OR e.has_attachments = 1)")
        elif view == "urgent":
            clauses.append("(e.ai_priority IN ('urgent', 'high') OR e.importance = 2)")
        elif view == "today":
            start_u, end_u = _local_day_bounds_utc(datetime.now().strftime("%Y-%m-%d"))
            clauses.append("e.received_at >= ? AND e.received_at <= ?")
            params.extend([start_u, end_u])

        if date_from:
            s_from = _local_day_bounds_utc(date_from)[0] if len(date_from) == 10 else normalize_iso_utc(date_from)
            clauses.append("e.received_at >= ?")
            params.append(s_from)
        if date_to:
            s_to = _local_day_bounds_utc(date_to)[1] if len(date_to) == 10 else normalize_iso_utc(date_to)
            clauses.append("e.received_at <= ?")
            params.append(s_to)

        esi_join = ""
        esi_flag_col = ""
        if word_tokens:
            esi_join = "LEFT JOIN email_search_index esi ON esi.email_id = e.id"
            esi_flag_col = ", (esi.email_id IS NOT NULL) AS _has_esi"
            esi_col = {
                "subject": "esi.fold_subject",
                "body": "esi.fold_body",
                "attachment": "esi.fold_att",
            }.get(scope, "esi.fold_all")
            for tok in word_tokens:
                tf = _fold_vi_text(tok)
                if not tf:
                    continue
                esc = tf.replace("\\", "\\\\").replace("%", "\\%").replace("_", "\\_")
                like_pat = f"%{esc}%"
                if scope == "all":
                    clauses.append(
                        f"(esi.email_id IS NULL OR {esi_col} LIKE ? ESCAPE '\\' OR lower(COALESCE(c.display_name, '')) LIKE ? ESCAPE '\\' OR lower(COALESCE(e.department, '')) LIKE ? ESCAPE '\\')"
                    )
                    params.extend([like_pat, like_pat, like_pat])
                else:
                    clauses.append(f"(esi.email_id IS NULL OR {esi_col} LIKE ? ESCAPE '\\')")
                    params.append(like_pat)

        where = f"WHERE {' AND '.join(clauses)}" if clauses else ""
        sql = f"""
            SELECT {self._light_email_cols},
                   c.display_name AS customer_name, c.is_vip AS customer_is_vip,
                   c.color_tag AS customer_color, c.entity_type AS customer_entity_type,
                   c.default_department AS customer_default_department{esi_flag_col}
            FROM emails e
            LEFT JOIN customers c ON c.id = e.customer_id
            {esi_join}
            {where}
            ORDER BY e.received_at DESC
            LIMIT ? OFFSET ?
        """
        params.extend([fetch_limit, 0 if has_text_or_person_filter else offset])
        rows = rconn.execute(sql, params).fetchall()
        items: list[dict[str, Any]] = []
        for r in rows:
            d = self._email_row_to_dict(r)
            d["is_user_sent"] = self._is_row_user_sent(d, active_user_set, sent_folder_pairs)
            d.pop("body_html", None)
            items.append(d)

        body_cache: dict[int, str] = {}
        att_cache: dict[int, tuple[str, str]] = {}

        def _fetch_deep_text_for_ids(target_ids: list[int], want_body: bool, want_att: bool) -> None:
            if not target_ids:
                return
            if want_body:
                missing_b = [eid for eid in target_ids if eid not in body_cache]
                for i in range(0, len(missing_b), 450):
                    chunk = missing_b[i : i + 450]
                    ph = ",".join("?" for _ in chunk)
                    for br in rconn.execute(f"SELECT id, body_text FROM emails WHERE id IN ({ph})", chunk).fetchall():
                        body_cache[int(br["id"])] = str(br["body_text"] or "")
                    for eid in chunk:
                        body_cache.setdefault(eid, "")
            if want_att:
                missing_a = [eid for eid in target_ids if eid not in att_cache]
                for i in range(0, len(missing_a), 450):
                    chunk = missing_a[i : i + 450]
                    ph = ",".join("?" for _ in chunk)
                    for ar in rconn.execute(
                        f"""
                        SELECT email_id,
                               GROUP_CONCAT(CASE WHEN is_inline_noise = 0 THEN filename ELSE NULL END, ' ') AS _att_names,
                               GROUP_CONCAT(NULLIF(extracted_text, ''), char(10)) AS _att_texts
                        FROM attachments
                        WHERE email_id IN ({ph})
                        GROUP BY email_id
                        """,
                        chunk,
                    ).fetchall():
                        att_cache[int(ar["email_id"])] = (
                            str(ar["_att_names"] or ""),
                            str(ar["_att_texts"] or ""),
                        )
                    for eid in chunk:
                        att_cache.setdefault(eid, ("", ""))

        if has_text_or_person_filter:
            sender_q = sender.strip()
            recip_q = recipient.strip()
            person_passed: list[dict[str, Any]] = []
            for it in items:
                if sender_q:
                    s_hay = f"{it.get('sender_name') or ''} {it.get('sender_email') or ''}"
                    if not _matches_any_contact_token(s_hay, sender_q):
                        continue
                if recip_q:
                    rec_obj = it.get("recipients") or {}
                    r_parts: list[str] = []
                    for bucket in ("to", "cc"):
                        for p in rec_obj.get(bucket) or []:
                            r_parts.append(str(p.get("name") or ""))
                            r_parts.append(str(p.get("email") or ""))
                    if not _matches_any_contact_token(" ".join(r_parts), recip_q):
                        continue
                person_passed.append(it)

            if not word_tokens:
                items = person_passed[offset:]
            else:
                need_deep_verify: list[dict[str, Any]] = []
                verified_ids: set[int] = set()
                for it in person_passed:
                    has_esi = bool(it.pop("_has_esi", 1))
                    if has_esi and not needs_python_token_verify:
                        verified_ids.add(int(it["id"]))
                        continue
                    if scope == "subject":
                        if _matches_all_word_tokens(str(it.get("subject") or ""), word_tokens):
                            verified_ids.add(int(it["id"]))
                    elif scope == "body":
                        if _matches_all_word_tokens(str(it.get("preview_text") or ""), word_tokens):
                            verified_ids.add(int(it["id"]))
                        else:
                            need_deep_verify.append(it)
                    elif scope == "attachment":
                        need_deep_verify.append(it)
                    else:
                        rec_obj = it.get("recipients") or {}
                        rec_flat = " ".join(
                            f"{p.get('name') or ''} {p.get('email') or ''}"
                            for b in ("to", "cc")
                            for p in (rec_obj.get(b) or [])
                        )
                        fast_hay = "\n".join(
                            [
                                str(it.get("subject") or ""),
                                str(it.get("preview_text") or ""),
                                str(it.get("ai_summary") or ""),
                                str(it.get("sender_name") or ""),
                                str(it.get("sender_email") or ""),
                                rec_flat,
                                str(it.get("customer_name") or ""),
                                str(it.get("department") or ""),
                            ]
                        )
                        if _matches_all_word_tokens(fast_hay, word_tokens):
                            verified_ids.add(int(it["id"]))
                        else:
                            need_deep_verify.append(it)

                if need_deep_verify:
                    deep_ids = [int(it["id"]) for it in need_deep_verify]
                    _fetch_deep_text_for_ids(
                        deep_ids,
                        want_body=scope in ("all", "body"),
                        want_att=scope in ("all", "attachment"),
                    )
                    for it in need_deep_verify:
                        eid = int(it["id"])
                        b_txt = body_cache.get(eid, "")
                        a_names, a_texts = att_cache.get(eid, ("", ""))
                        if scope == "body":
                            hay = f"{b_txt}\n{it.get('preview_text') or ''}"
                        elif scope == "attachment":
                            hay = f"{a_names}\n{a_texts}"
                        else:
                            rec_obj = it.get("recipients") or {}
                            rec_flat = " ".join(
                                f"{p.get('name') or ''} {p.get('email') or ''}"
                                for b in ("to", "cc")
                                for p in (rec_obj.get(b) or [])
                            )
                            hay = "\n".join(
                                [
                                    str(it.get("subject") or ""),
                                    b_txt,
                                    str(it.get("preview_text") or ""),
                                    str(it.get("ai_summary") or ""),
                                    str(it.get("sender_name") or ""),
                                    str(it.get("sender_email") or ""),
                                    rec_flat,
                                    str(it.get("customer_name") or ""),
                                    str(it.get("department") or ""),
                                    a_names,
                                    a_texts,
                                ]
                            )
                        if _matches_all_word_tokens(hay, word_tokens):
                            verified_ids.add(eid)

                items = [it for it in person_passed if int(it["id"]) in verified_ids][offset:]

        final_items = self._attach_thread_counts_and_group(
            items,
            group_threads=group_threads,
            limit=limit,
            _conn=rconn,
        )

        if word_tokens and final_items and scope != "subject":
            snip_candidates = [
                int(it["id"])
                for it in final_items
                if not _matches_all_word_tokens(
                    str(it.get("ai_summary") or it.get("preview_text") or ""),
                    word_tokens,
                )
            ]
            if snip_candidates:
                _fetch_deep_text_for_ids(
                    snip_candidates,
                    want_body=scope in ("all", "body"),
                    want_att=scope in ("all", "attachment"),
                )
                for it in final_items:
                    eid = int(it["id"])
                    if eid not in body_cache and eid not in att_cache:
                        continue
                    a_names, a_texts = att_cache.get(eid, ("", ""))
                    snippet = _build_search_snippet(
                        body_cache.get(eid, "") if scope in ("all", "body") else "",
                        a_names if scope in ("all", "attachment") else "",
                        a_texts if scope in ("all", "attachment") else "",
                        word_tokens,
                        str(it.get("ai_summary") or it.get("preview_text") or ""),
                    )
                    if snippet:
                        it["search_snippet"] = snippet

        return final_items

    def _filter_emails_in_memory(
        self,
        items: list[dict[str, Any]],
        view: str,
        date_from: str,
        date_to: str,
        entity_type: str = "",
        department: str = "",
    ) -> list[dict[str, Any]]:
        out = []
        today_s, today_e = _local_day_bounds_utc(datetime.now().strftime("%Y-%m-%d"))
        s_from = (_local_day_bounds_utc(date_from)[0] if len(date_from) == 10 else normalize_iso_utc(date_from)) if date_from else ""
        s_to = (_local_day_bounds_utc(date_to)[1] if len(date_to) == 10 else normalize_iso_utc(date_to)) if date_to else ""
        et_low = entity_type.strip().lower()
        dept_low = department.strip().lower()
        for it in items:
            rec = str(it.get("received_at", ""))
            if et_low:
                it_et = str(it.get("customer_entity_type") or ("internal" if it.get("direction") == "internal" else "customer")).lower()
                if it_et != et_low:
                    continue
            if dept_low and str(it.get("department") or "").strip().lower() != dept_low:
                continue
            if view == "unreplied" and it.get("reply_state") != "unreplied":
                continue
            if view == "starred" and not it.get("is_starred"):
                continue
            if view == "waiting_reply" and it.get("reply_state") != "waiting_reply":
                continue
            if view == "internal" and it.get("direction") != "internal":
                continue
            if view == "urgent" and not (it.get("ai_priority") in ("urgent", "high") or it.get("importance") == 2):
                continue
            if view == "has_attachments" and not (it.get("real_attachment_count", 0) > 0 or it.get("has_attachments")):
                continue
            if view == "today" and not (today_s <= rec <= today_e):
                continue
            if s_from and rec < s_from:
                continue
            if s_to and rec > s_to:
                continue
            out.append(it)
        return out

    def list_emails_needing_hydration(self, since_iso: str, limit: int = 50) -> list[dict[str, Any]]:
        since_utc = normalize_iso_utc(since_iso) if since_iso else ""
        with self._lock:
            if since_utc:
                rows = self._conn.execute(
                    """
                    SELECT e.*
                    FROM emails e
                    JOIN accounts a ON a.id = e.account_id
                    WHERE a.enabled = 1
                      AND e.connector_type != 'file_import'
                      AND e.body_status = 'preview_only'
                      AND e.received_at >= ?
                    ORDER BY e.received_at DESC LIMIT ?
                    """,
                    (since_utc, limit),
                ).fetchall()
            else:
                rows = self._conn.execute(
                    """
                    SELECT e.*
                    FROM emails e
                    JOIN accounts a ON a.id = e.account_id
                    WHERE a.enabled = 1
                      AND e.body_status = 'preview_only'
                      AND e.connector_type IN ('imap_direct', 'graph_oauth')
                    ORDER BY e.received_at DESC LIMIT ?
                    """,
                    (limit,),
                ).fetchall()
            return [self._email_row_to_dict(r) for r in rows]

    def list_emails_needing_analysis(self, since_iso: str, limit: int = 30) -> list[dict[str, Any]]:
        since_utc = normalize_iso_utc(since_iso)
        with self._lock:
            rows = self._conn.execute(
                """
                SELECT e.*
                FROM emails e
                LEFT JOIN accounts a ON a.id = e.account_id
                WHERE e.ai_status = 'pending'
                  AND e.connector_type != 'file_import'
                  AND (a.id IS NULL OR a.enabled = 1)
                  AND e.received_at >= ?
                ORDER BY e.received_at DESC LIMIT ?
                """,
                (since_utc, limit),
            ).fetchall()
            return [self._email_row_to_dict(r) for r in rows]

    def list_attachments_gallery(
        self,
        customer_id: int | None = None,
        ext_filter: str = "",
        hide_noise: bool = True,
        search_query: str = "",
        email_ids: list[int] | None = None,
        limit: int = 300,
    ) -> list[dict[str, Any]]:
        clauses: list[str] = []
        params: list[Any] = []
        if hide_noise:
            clauses.append("a.is_inline_noise = 0")
        if customer_id is not None:
            clauses.append("e.customer_id = ?")
            params.append(customer_id)
        if email_ids:
            placeholders = ",".join("?" for _ in email_ids)
            clauses.append(f"a.email_id IN ({placeholders})")
            params.extend(email_ids)
        if ext_filter:
            ext_map = {
                "excel": [".xlsx", ".xls", ".xlsm", ".csv"],
                "pdf": [".pdf"],
                "word": [".docx", ".doc"],
                "image": [".png", ".jpg", ".jpeg", ".webp", ".bmp"],
                "archive": [".zip", ".rar", ".7z"],
            }
            exts = ext_map.get(ext_filter.lower(), [ext_filter.lower()])
            placeholders = ",".join("?" for _ in exts)
            clauses.append(f"lower(a.ext) IN ({placeholders})")
            params.extend(exts)
        att_tokens = _parse_search_tokens(search_query) if search_query.strip() else []
        esi_join = ""
        if att_tokens:
            esi_join = "LEFT JOIN email_search_index esi ON esi.email_id = e.id"
            for tok in att_tokens:
                tf = _fold_vi_text(tok)
                if not tf:
                    continue
                esc = tf.replace("\\", "\\\\").replace("%", "\\%").replace("_", "\\_")
                lp = f"%{esc}%"
                clauses.append(
                    "(esi.email_id IS NULL OR esi.fold_all LIKE ? ESCAPE '\\' OR lower(a.filename) LIKE ? ESCAPE '\\' OR lower(COALESCE(c.display_name, '')) LIKE ? ESCAPE '\\')"
                )
                params.extend([lp, lp, lp])

        where = f"WHERE {' AND '.join(clauses)}" if clauses else ""
        att_ext_txt_col = ", a.extracted_text" if att_tokens else ""
        sql = f"""
            SELECT
                a.id, a.email_id, a.att_index, a.filename, a.ext, a.size_bytes,
                a.content_id, a.is_inline_noise, a.sha256{att_ext_txt_col},
                e.subject AS email_subject,
                e.received_at AS email_received_at,
                e.sender_name AS sender_name,
                e.sender_email AS sender_email,
                e.customer_id AS customer_id,
                e.account_id AS account_id,
                e.connector_type AS connector_type,
                e.store_id AS store_id,
                e.folder_id AS folder_id,
                e.entry_id AS entry_id,
                e.message_uid AS message_uid,
                COALESCE(c.display_name, 'Chưa phân nhóm') AS customer_name
            FROM attachments a
            JOIN emails e ON e.id = a.email_id
            LEFT JOIN customers c ON c.id = e.customer_id
            {esi_join}
            {where}
            ORDER BY e.received_at DESC, a.att_index ASC
            LIMIT ?
        """
        params.append(limit * 4 if att_tokens else limit)
        rconn = self._get_read_conn()
        rows = rconn.execute(sql, params).fetchall()
        if not att_tokens:
            return [dict(r) for r in rows]
        out_atts: list[dict[str, Any]] = []
        for r in rows:
            d = dict(r)
            ext_txt = str(d.pop("extracted_text", "") or "")
            hay = f"{d.get('filename') or ''}\n{d.get('email_subject') or ''}\n{d.get('customer_name') or ''}\n{ext_txt}"
            if _matches_all_word_tokens(hay, att_tokens):
                out_atts.append(d)
                if len(out_atts) >= limit:
                    break
        return out_atts

    def get_attachments_by_ids(self, attachment_ids: list[int]) -> list[dict[str, Any]]:
        if not attachment_ids:
            return []
        placeholders = ",".join("?" for _ in attachment_ids)
        sql = f"""
            SELECT
                a.*,
                e.subject AS email_subject,
                e.received_at AS email_received_at,
                e.customer_id AS customer_id,
                e.account_id AS account_id,
                e.connector_type AS connector_type,
                e.store_id AS store_id,
                e.folder_id AS folder_id,
                e.entry_id AS entry_id,
                e.message_uid AS message_uid,
                e.raw_meta_json AS raw_meta_json,
                COALESCE(c.display_name, 'Chung') AS customer_name
            FROM attachments a
            JOIN emails e ON e.id = a.email_id
            LEFT JOIN customers c ON c.id = e.customer_id
            WHERE a.id IN ({placeholders})
            ORDER BY e.received_at DESC, a.att_index ASC
        """
        with self._lock:
            rows = self._conn.execute(sql, attachment_ids).fetchall()
            return [dict(r) for r in rows]

    # ---------------- Tasks & Reminders ----------------
    def create_task(
        self,
        title: str,
        task_type: str = "todo",
        priority: str = "normal",
        due_at: str = "",
        remind_at: str = "",
        description: str = "",
        email_id: int | None = None,
        customer_id: int | None = None,
        source: str = "manual",
    ) -> int:
        due_utc = normalize_iso_utc(due_at)
        effective_remind = normalize_iso_utc(remind_at) or due_utc
        with self._lock:
            cur = self._conn.execute(
                """
                INSERT INTO tasks(
                    email_id, customer_id, title, description, task_type, priority,
                    due_at, remind_at, next_remind_at, status, source, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 'pending', ?, ?)
                """,
                (
                    email_id,
                    customer_id,
                    title.strip(),
                    description.strip(),
                    task_type,
                    priority,
                    due_utc,
                    effective_remind,
                    effective_remind,
                    source,
                    _now_iso(),
                ),
            )
            self._conn.commit()
            return int(cur.lastrowid)

    def upsert_auto_task(
        self,
        email_id: int,
        customer_id: int | None,
        title: str,
        task_type: str,
        priority: str,
        due_at: str,
        remind_at: str,
        description: str = "",
        source: str = "ai",
    ) -> int:
        with self._lock:
            if source != "manual" and email_id:
                em_row = self._conn.execute(
                    "SELECT user_handled FROM emails WHERE id = ?",
                    (email_id,),
                ).fetchone()
                if em_row and int(em_row["user_handled"] or 0) == 1:
                    return 0
                existing = self._conn.execute(
                    """
                    SELECT id FROM tasks
                    WHERE email_id = ?
                      AND (lower(title) = ? OR (task_type = ? AND source != 'manual'))
                    LIMIT 1
                    """,
                    (email_id, title.strip().lower(), task_type),
                ).fetchone()
            else:
                existing = self._conn.execute(
                    "SELECT id FROM tasks WHERE email_id = ? AND task_type = ? AND lower(title) = ?",
                    (email_id, task_type, title.strip().lower()),
                ).fetchone()
            if existing:
                return int(existing["id"])
            return self.create_task(
                title=title,
                task_type=task_type,
                priority=priority,
                due_at=due_at,
                remind_at=remind_at,
                description=description,
                email_id=email_id,
                customer_id=customer_id,
                source=source,
            )

    def get_task(self, task_id: int) -> dict[str, Any] | None:
        with self._lock:
            row = self._conn.execute(
                """
                SELECT t.*, c.display_name AS customer_name, e.subject AS email_subject
                FROM tasks t
                LEFT JOIN customers c ON c.id = t.customer_id
                LEFT JOIN emails e ON e.id = t.email_id
                WHERE t.id = ?
                """,
                (task_id,),
            ).fetchone()
            return dict(row) if row else None

    def list_tasks(
        self,
        status_filter: str = "open",
        customer_id: int | None = None,
        task_type: str = "",
        limit: int = 200,
    ) -> list[dict[str, Any]]:
        clauses: list[str] = []
        params: list[Any] = []
        if status_filter == "open":
            clauses.append("t.status IN ('pending', 'snoozed')")
        elif status_filter == "overdue":
            clauses.append("t.status IN ('pending', 'snoozed') AND t.due_at != '' AND t.due_at < ?")
            params.append(_now_iso())
        elif status_filter == "completed":
            clauses.append("t.status = 'completed'")
        if customer_id is not None:
            clauses.append("t.customer_id = ?")
            params.append(customer_id)
        if task_type:
            clauses.append("t.task_type = ?")
            params.append(task_type)

        where = f"WHERE {' AND '.join(clauses)}" if clauses else ""
        sql = f"""
            SELECT t.*, c.display_name AS customer_name, e.subject AS email_subject,
                   e.entry_id AS email_entry_id, e.received_at AS email_received_at
            FROM tasks t
            LEFT JOIN customers c ON c.id = t.customer_id
            LEFT JOIN emails e ON e.id = t.email_id
            {where}
            ORDER BY
                CASE t.priority WHEN 'urgent' THEN 0 WHEN 'high' THEN 1 WHEN 'normal' THEN 2 ELSE 3 END ASC,
                CASE WHEN t.due_at = '' THEN '9999' ELSE t.due_at END ASC,
                t.id DESC
            LIMIT ?
        """
        params.append(limit)
        rconn = self._get_read_conn()
        rows = rconn.execute(sql, params).fetchall()
        return [dict(r) for r in rows]

    def list_due_reminders(self, now_iso: str) -> list[dict[str, Any]]:
        now_utc = normalize_iso_utc(now_iso)
        with self._lock:
            rows = self._conn.execute(
                """
                SELECT t.*, c.display_name AS customer_name, e.subject AS email_subject
                FROM tasks t
                LEFT JOIN customers c ON c.id = t.customer_id
                LEFT JOIN emails e ON e.id = t.email_id
                WHERE t.status IN ('pending', 'snoozed')
                  AND t.next_remind_at != ''
                  AND t.next_remind_at <= ?
                ORDER BY t.next_remind_at ASC
                """,
                (now_utc,),
            ).fetchall()
            return [dict(r) for r in rows]

    def snooze_task(self, task_id: int, next_remind_iso: str) -> None:
        next_utc = normalize_iso_utc(next_remind_iso)
        with self._lock:
            self._conn.execute(
                "UPDATE tasks SET status = 'snoozed', next_remind_at = ? WHERE id = ?",
                (next_utc, task_id),
            )
            self._conn.commit()

    def advance_task_nudge(self, task_id: int, next_remind_iso: str) -> None:
        next_utc = normalize_iso_utc(next_remind_iso)
        with self._lock:
            self._conn.execute(
                "UPDATE tasks SET status = 'pending', next_remind_at = ? WHERE id = ? AND status IN ('pending', 'snoozed')",
                (next_utc, task_id),
            )
            self._conn.commit()

    def mark_email_work_handled(
        self,
        email_id: int,
        completed_iso: str | None = None,
        include_manual: bool = False,
    ) -> list[int]:
        res = self.mark_emails_work_handled_batch(
            email_ids=[email_id],
            completed_iso=completed_iso,
            include_thread=True,
            only_up_to_selected_time=True,
            include_manual=include_manual,
        )
        return res["completed_task_ids"]

    def mark_emails_work_handled_batch(
        self,
        email_ids: list[int],
        completed_iso: str | None = None,
        include_thread: bool = True,
        only_up_to_selected_time: bool = False,
        include_manual: bool = True,
    ) -> dict[str, Any]:
        clean_ids = [int(x) for x in email_ids if int(x) > 0]
        if not clean_ids:
            return {"updated_emails": 0, "completed_task_ids": []}
        ts = normalize_iso_utc(completed_iso) if completed_iso else _now_iso()
        target_eids: set[int] = set()

        for eid in clean_ids:
            with self._lock:
                em = self._conn.execute(
                    "SELECT id, thread_key, received_at FROM emails WHERE id = ?",
                    (eid,),
                ).fetchone()
            if not em:
                continue
            target_eids.add(int(em["id"]))
            t_rec = str(em["received_at"] or "")
            if include_thread:
                for tm in self.list_thread_emails(int(em["id"])):
                    tm_rec = str(tm.get("received_at") or "")
                    if not only_up_to_selected_time or not t_rec or not tm_rec or tm_rec <= t_rec:
                        target_eids.add(int(tm["id"]))

        if not target_eids:
            return {"updated_emails": 0, "completed_task_ids": []}

        completed_ids: list[int] = []
        with self._lock:
            ph = ",".join("?" for _ in target_eids)
            eid_list = list(target_eids)
            self._conn.execute(
                f"""
                UPDATE emails
                SET user_handled = 1,
                    reply_state = CASE
                        WHEN reply_state = 'unreplied' THEN 'replied'
                        WHEN reply_state = 'waiting_reply' THEN 'followed_up'
                        WHEN direction = 'inbound' AND reply_state = 'none' THEN 'replied'
                        ELSE reply_state
                    END
                WHERE id IN ({ph})
                """,
                eid_list,
            )

            task_sql = f"""
                SELECT id FROM tasks
                WHERE email_id IN ({ph})
                  AND status IN ('pending', 'snoozed')
            """
            if not include_manual:
                task_sql += " AND source != 'manual'"
            rows_to_close = self._conn.execute(task_sql, eid_list).fetchall()
            for tr in rows_to_close:
                completed_ids.append(int(tr["id"]))

            if completed_ids:
                tph = ",".join("?" for _ in completed_ids)
                self._conn.execute(
                    f"UPDATE tasks SET status = 'completed', completed_at = ? WHERE id IN ({tph})",
                    [ts, *completed_ids],
                )
            self._conn.commit()
        return {"updated_emails": len(target_eids), "completed_task_ids": completed_ids}

    def complete_task(self, task_id: int, completed_iso: str | None = None) -> list[int]:
        ts = normalize_iso_utc(completed_iso) if completed_iso else _now_iso()
        closed_ids = [int(task_id)]
        with self._lock:
            row = self._conn.execute("SELECT email_id FROM tasks WHERE id = ?", (task_id,)).fetchone()
            self._conn.execute(
                "UPDATE tasks SET status = 'completed', completed_at = ? WHERE id = ?",
                (ts, task_id),
            )
            self._conn.commit()
            linked_eid = int(row["email_id"]) if (row and row["email_id"] is not None) else None
        if linked_eid is not None:
            sibling_closed = self.mark_email_work_handled(linked_eid, completed_iso=ts, include_manual=False)
            for sid in sibling_closed:
                if sid not in closed_ids:
                    closed_ids.append(sid)
        return closed_ids

    def update_task(
        self,
        task_id: int,
        title: str | None = None,
        priority: str | None = None,
        due_at: str | None = None,
        remind_at: str | None = None,
        description: str | None = None,
        synced_to_outlook: bool | None = None,
    ) -> None:
        with self._lock:
            cur = self._conn.execute("SELECT * FROM tasks WHERE id = ?", (task_id,)).fetchone()
            if not cur:
                return
            norm_due = normalize_iso_utc(due_at) if due_at is not None else cur["due_at"]
            norm_rem = normalize_iso_utc(remind_at) if remind_at is not None else None
            new_remind = norm_rem if norm_rem is not None else cur["remind_at"]
            new_next = norm_rem if norm_rem is not None else cur["next_remind_at"]
            self._conn.execute(
                """
                UPDATE tasks
                SET title = ?, priority = ?, due_at = ?, remind_at = ?, next_remind_at = ?,
                    description = ?, synced_to_outlook = ?
                WHERE id = ?
                """,
                (
                    title.strip() if title is not None else cur["title"],
                    priority if priority is not None else cur["priority"],
                    norm_due,
                    new_remind,
                    new_next,
                    description if description is not None else cur["description"],
                    int(synced_to_outlook) if synced_to_outlook is not None else cur["synced_to_outlook"],
                    task_id,
                ),
            )
            self._conn.commit()

    def delete_task(self, task_id: int) -> None:
        with self._lock:
            self._conn.execute("DELETE FROM tasks WHERE id = ?", (task_id,))
            self._conn.commit()

    # ---------------- Templates & Dashboard ----------------
    def list_reply_templates(self) -> list[dict[str, Any]]:
        with self._lock:
            rows = self._conn.execute("SELECT * FROM reply_templates ORDER BY id ASC").fetchall()
            return [dict(r) for r in rows]

    def upsert_reply_template(
        self, title: str, language: str, body_template: str, template_id: int | None = None
    ) -> int:
        with self._lock:
            if template_id is not None:
                self._conn.execute(
                    "UPDATE reply_templates SET title = ?, language = ?, body_template = ? WHERE id = ?",
                    (title.strip(), language, body_template, template_id),
                )
                self._conn.commit()
                return template_id
            cur = self._conn.execute(
                "INSERT INTO reply_templates(title, language, body_template, created_at) VALUES (?, ?, ?, ?)",
                (title.strip(), language, body_template, _now_iso()),
            )
            self._conn.commit()
            return int(cur.lastrowid)

    def delete_reply_template(self, template_id: int) -> None:
        with self._lock:
            self._conn.execute("DELETE FROM reply_templates WHERE id = ?", (template_id,))
            self._conn.commit()

    # ---------------- Contacts, Contact Groups & Quick Steps ----------------
    def harvest_contacts_from_emails(self, my_emails: list[str] | None = None) -> int:
        my_set = {str(e).strip().lower() for e in (my_emails or []) if str(e).strip()}
        now_ts = _now_iso()
        with self._lock:
            email_rule_depts = {
                str(r["match_value"]).lower(): (int(r["customer_id"]), str(r["department"] or ""))
                for r in self._conn.execute(
                    "SELECT customer_id, match_value, department FROM customer_rules WHERE match_type = 'email'"
                ).fetchall()
            }
            cust_meta = {
                int(r["id"]): (
                    str(r["display_name"] or ""),
                    str(r["entity_type"] or "customer"),
                    str(r["default_department"] or ""),
                    str(r["primary_domain"] or "").lower(),
                )
                for r in self._conn.execute("SELECT id, display_name, entity_type, default_department, primary_domain FROM customers").fetchall()
            }
            dom_to_cust = {meta[3]: cid for cid, meta in cust_meta.items() if meta[3]}
            for dr in self._conn.execute(
                "SELECT customer_id, match_value FROM customer_rules WHERE match_type = 'domain'"
            ).fetchall():
                dval = str(dr["match_value"] or "").strip().lower().lstrip("@")
                if dval:
                    dom_to_cust[dval] = int(dr["customer_id"])

            rows = self._conn.execute(
                "SELECT sender_name, sender_email, recipients_json, customer_id, department, direction FROM emails"
            ).fetchall()

            agg: dict[str, dict[str, Any]] = {}

            def _record(addr_raw: str, name_raw: str, hint_cid: int | None, hint_dept: str, hint_dir: str) -> None:
                addr = (addr_raw or "").strip().lower()
                if not addr or "@" not in addr or addr in my_set:
                    return
                entry = agg.get(addr)
                if entry is None:
                    entry = {"name": "", "count": 0, "cid": None, "dept": "", "etype": ""}
                    agg[addr] = entry
                entry["count"] += 1
                clean_n = (name_raw or "").strip().strip("'\"")
                if clean_n and clean_n.lower() != addr and len(clean_n) > len(entry["name"]):
                    entry["name"] = clean_n
                if addr in email_rule_depts:
                    rcid, rdept = email_rule_depts[addr]
                    entry["cid"] = rcid
                    if rdept:
                        entry["dept"] = rdept
                else:
                    dom = addr.split("@", 1)[1]
                    if dom in dom_to_cust:
                        entry["cid"] = dom_to_cust[dom]
                    elif hint_cid and entry["cid"] is None and hint_dir == "inbound":
                        entry["cid"] = hint_cid
                if hint_dept and not entry["dept"] and hint_dir in ("inbound", "internal"):
                    entry["dept"] = hint_dept
                if hint_dir == "internal" and not entry["etype"]:
                    entry["etype"] = "internal"

            for r in rows:
                s_em = str(r["sender_email"] or "").strip().lower()
                s_nm = str(r["sender_name"] or "")
                rcid = int(r["customer_id"]) if r["customer_id"] is not None else None
                rdept = str(r["department"] or "")
                rdir = str(r["direction"] or "inbound")
                if s_em:
                    _record(s_em, s_nm, rcid, rdept, rdir)
                try:
                    recips = json.loads(r["recipients_json"] or "{}")
                except Exception:
                    recips = {}
                for bucket in ("to", "cc"):
                    for p in recips.get(bucket) or []:
                        _record(str(p.get("email") or ""), str(p.get("name") or ""), None, "", "")

            upserted = 0
            for addr, info in agg.items():
                cid = info["cid"]
                comp_name, etype, def_dept = ("", info["etype"] or "customer", "")
                if cid and cid in cust_meta:
                    comp_name, etype, def_dept, _ = cust_meta[cid]
                dept = info["dept"] or def_dept
                disp_name = info["name"] or addr.split("@", 1)[0]
                self._conn.execute(
                    """
                    INSERT INTO contacts(name, email, company_name, customer_id, entity_type, department, interaction_count, source, updated_at)
                    VALUES (?, ?, ?, ?, ?, ?, ?, 'email_history', ?)
                    ON CONFLICT(email) DO UPDATE SET
                        name = CASE WHEN contacts.source = 'manual' AND contacts.name != '' THEN contacts.name ELSE excluded.name END,
                        company_name = COALESCE(NULLIF(excluded.company_name, ''), contacts.company_name),
                        customer_id = COALESCE(excluded.customer_id, contacts.customer_id),
                        entity_type = CASE WHEN contacts.source = 'manual' THEN contacts.entity_type ELSE excluded.entity_type END,
                        department = COALESCE(NULLIF(excluded.department, ''), contacts.department),
                        interaction_count = excluded.interaction_count,
                        updated_at = excluded.updated_at
                    """,
                    (disp_name, addr, comp_name, cid, etype, dept, int(info["count"]), now_ts),
                )
                upserted += 1
            self._conn.commit()
            return upserted

    def upsert_contact(
        self,
        email: str,
        name: str = "",
        company_name: str = "",
        customer_id: int | None = None,
        entity_type: str = "customer",
        department: str = "",
        source: str = "manual",
    ) -> int:
        addr = email.strip().lower()
        if not addr or "@" not in addr:
            raise ValueError("Địa chỉ email liên hệ không hợp lệ.")
        now_ts = _now_iso()
        with self._lock:
            self._conn.execute(
                """
                INSERT INTO contacts(name, email, company_name, customer_id, entity_type, department, interaction_count, source, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, 1, ?, ?)
                ON CONFLICT(email) DO UPDATE SET
                    name = COALESCE(NULLIF(excluded.name, ''), contacts.name),
                    company_name = COALESCE(NULLIF(excluded.company_name, ''), contacts.company_name),
                    customer_id = COALESCE(excluded.customer_id, contacts.customer_id),
                    entity_type = excluded.entity_type,
                    department = COALESCE(NULLIF(excluded.department, ''), contacts.department),
                    source = excluded.source,
                    updated_at = excluded.updated_at
                """,
                (name.strip() or addr.split("@", 1)[0], addr, company_name.strip(), customer_id, entity_type, department.strip(), source, now_ts),
            )
            row = self._conn.execute("SELECT id FROM contacts WHERE email = ?", (addr,)).fetchone()
            self._conn.commit()
            return int(row["id"])

    def list_contacts(
        self,
        q: str = "",
        entity_type: str = "",
        customer_id: int | None = None,
        limit: int = 300,
    ) -> list[dict[str, Any]]:
        clauses: list[str] = []
        params: list[Any] = []
        if q.strip():
            like = f"%{q.strip()}%"
            clauses.append("(ct.name LIKE ? OR ct.email LIKE ? OR ct.company_name LIKE ? OR ct.department LIKE ?)")
            params.extend([like, like, like, like])
        if entity_type.strip():
            clauses.append("ct.entity_type = ?")
            params.append(entity_type.strip().lower())
        if customer_id is not None:
            clauses.append("ct.customer_id = ?")
            params.append(customer_id)
        where = f"WHERE {' AND '.join(clauses)}" if clauses else ""
        with self._lock:
            rows = self._conn.execute(
                f"""
                SELECT ct.*, COALESCE(c.display_name, ct.company_name) AS resolved_company
                FROM contacts ct
                LEFT JOIN customers c ON c.id = ct.customer_id
                {where}
                ORDER BY ct.interaction_count DESC, ct.name ASC
                LIMIT ?
                """,
                [*params, limit],
            ).fetchall()
            return [dict(r) for r in rows]

    def delete_contact(self, contact_id: int) -> None:
        with self._lock:
            self._conn.execute("DELETE FROM contacts WHERE id = ?", (contact_id,))
            self._conn.commit()

    def upsert_contact_group(
        self,
        group_name: str,
        members: list[dict[str, str]] | None = None,
        customer_id: int | None = None,
        department: str = "",
        outlook_entry_id: str = "",
        notes: str = "",
        group_id: int | None = None,
    ) -> int:
        gname = group_name.strip()
        if not gname:
            raise ValueError("Tên Nhóm liên hệ không được để trống.")
        norm_members: list[dict[str, str]] = []
        seen_m: set[tuple[str, str]] = set()
        for m in members or []:
            em = str(m.get("email") or "").strip().lower()
            nm = str(m.get("name") or "").strip()
            role = "cc" if str(m.get("role") or "to").lower() == "cc" else "to"
            if em and (em, role) not in seen_m:
                seen_m.add((em, role))
                norm_members.append({"name": nm or em.split("@", 1)[0], "email": em, "role": role})
        m_json = json.dumps(norm_members, ensure_ascii=False)
        now_ts = _now_iso()

        with self._lock:
            if group_id is not None:
                self._conn.execute(
                    """
                    UPDATE contact_groups
                    SET group_name = ?, members_json = ?, customer_id = ?, department = ?, notes = ?, updated_at = ?
                    WHERE id = ?
                    """,
                    (gname, m_json, customer_id, department.strip(), notes.strip(), now_ts, group_id),
                )
                self._conn.commit()
                return group_id

            existing = self._conn.execute(
                "SELECT id, members_json FROM contact_groups WHERE lower(group_name) = lower(?)",
                (gname,),
            ).fetchone()
            if existing:
                gid = int(existing["id"])
                keep_json = m_json if norm_members else str(existing["members_json"] or "[]")
                self._conn.execute(
                    """
                    UPDATE contact_groups
                    SET group_name = ?, members_json = ?,
                        customer_id = COALESCE(?, customer_id),
                        department = COALESCE(NULLIF(?, ''), department),
                        outlook_entry_id = COALESCE(NULLIF(?, ''), outlook_entry_id),
                        notes = COALESCE(NULLIF(?, ''), notes),
                        updated_at = ?
                    WHERE id = ?
                    """,
                    (gname, keep_json, customer_id, department.strip(), outlook_entry_id, notes.strip(), now_ts, gid),
                )
                self._conn.commit()
                return gid

            cur = self._conn.execute(
                """
                INSERT INTO contact_groups(group_name, members_json, customer_id, department, outlook_entry_id, notes, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                (gname, m_json, customer_id, department.strip(), outlook_entry_id, notes.strip(), now_ts),
            )
            self._conn.commit()
            return int(cur.lastrowid)

    def list_contact_groups(self) -> list[dict[str, Any]]:
        with self._lock:
            rows = self._conn.execute(
                """
                SELECT g.*, COALESCE(c.display_name, '') AS customer_name
                FROM contact_groups g
                LEFT JOIN customers c ON c.id = g.customer_id
                ORDER BY g.group_name ASC
                """
            ).fetchall()
            out: list[dict[str, Any]] = []
            for r in rows:
                d = dict(r)
                d["members"] = json.loads(d.get("members_json") or "[]")
                out.append(d)
            return out

    def get_contact_group(self, group_id: int) -> dict[str, Any] | None:
        with self._lock:
            row = self._conn.execute("SELECT * FROM contact_groups WHERE id = ?", (group_id,)).fetchone()
            if not row:
                return None
            d = dict(row)
            d["members"] = json.loads(d.get("members_json") or "[]")
            return d

    def delete_contact_group(self, group_id: int) -> None:
        with self._lock:
            self._conn.execute("DELETE FROM contact_groups WHERE id = ?", (group_id,))
            self._conn.commit()

    def upsert_quick_step(
        self,
        title: str,
        action_type: str = "compose",
        contact_group_id: int | None = None,
        to_emails: list[str] | None = None,
        cc_emails: list[str] | None = None,
        subject_template: str = "",
        body_template: str = "",
        mark_handled: bool = True,
        department_tag: str = "",
        source: str = "manual",
        quick_step_id: int | None = None,
    ) -> int:
        clean_title = title.strip()
        if not clean_title:
            raise ValueError("Tên Quick Step không được để trống.")
        to_json = json.dumps([e.strip().lower() for e in (to_emails or []) if e.strip()], ensure_ascii=False)
        cc_json = json.dumps([e.strip().lower() for e in (cc_emails or []) if e.strip()], ensure_ascii=False)
        with self._lock:
            if quick_step_id is not None:
                self._conn.execute(
                    """
                    UPDATE quick_steps
                    SET title = ?, action_type = ?, contact_group_id = ?,
                        to_emails_json = ?, cc_emails_json = ?,
                        subject_template = ?, body_template = ?,
                        mark_handled = ?, department_tag = ?
                    WHERE id = ?
                    """,
                    (
                        clean_title,
                        action_type,
                        contact_group_id,
                        to_json,
                        cc_json,
                        subject_template,
                        body_template,
                        int(mark_handled),
                        department_tag.strip(),
                        quick_step_id,
                    ),
                )
                self._conn.commit()
                return quick_step_id

            existing = self._conn.execute(
                "SELECT id FROM quick_steps WHERE lower(title) = lower(?)",
                (clean_title,),
            ).fetchone()
            if existing:
                qid = int(existing["id"])
                self._conn.execute(
                    """
                    UPDATE quick_steps
                    SET action_type = ?, contact_group_id = COALESCE(?, contact_group_id),
                        to_emails_json = CASE WHEN ? != '[]' THEN ? ELSE to_emails_json END,
                        cc_emails_json = CASE WHEN ? != '[]' THEN ? ELSE cc_emails_json END,
                        subject_template = COALESCE(NULLIF(?, ''), subject_template),
                        body_template = COALESCE(NULLIF(?, ''), body_template),
                        mark_handled = ?, department_tag = COALESCE(NULLIF(?, ''), department_tag)
                    WHERE id = ?
                    """,
                    (
                        action_type,
                        contact_group_id,
                        to_json,
                        to_json,
                        cc_json,
                        cc_json,
                        subject_template,
                        body_template,
                        int(mark_handled),
                        department_tag.strip(),
                        qid,
                    ),
                )
                self._conn.commit()
                return qid

            cur = self._conn.execute(
                """
                INSERT INTO quick_steps(
                    title, action_type, contact_group_id, to_emails_json, cc_emails_json,
                    subject_template, body_template, mark_handled, department_tag, source, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    clean_title,
                    action_type,
                    contact_group_id,
                    to_json,
                    cc_json,
                    subject_template,
                    body_template,
                    int(mark_handled),
                    department_tag.strip(),
                    source,
                    _now_iso(),
                ),
            )
            self._conn.commit()
            return int(cur.lastrowid)

    def list_quick_steps(self) -> list[dict[str, Any]]:
        with self._lock:
            rows = self._conn.execute(
                """
                SELECT q.*, g.group_name AS contact_group_name, g.members_json AS group_members_json
                FROM quick_steps q
                LEFT JOIN contact_groups g ON g.id = q.contact_group_id
                ORDER BY q.id ASC
                """
            ).fetchall()
            out: list[dict[str, Any]] = []
            for r in rows:
                d = dict(r)
                d["to_emails"] = json.loads(d.get("to_emails_json") or "[]")
                d["cc_emails"] = json.loads(d.get("cc_emails_json") or "[]")
                d["group_members"] = json.loads(d.get("group_members_json") or "[]")
                out.append(d)
            return out

    def delete_quick_step(self, quick_step_id: int) -> None:
        with self._lock:
            self._conn.execute("DELETE FROM quick_steps WHERE id = ?", (quick_step_id,))
            self._conn.commit()

    def get_dashboard_counts(self, now_iso: str | None = None) -> dict[str, int]:
        ts_utc = normalize_iso_utc(now_iso) if now_iso else _now_iso()
        local_day = datetime.now().strftime("%Y-%m-%d")
        today_s, today_e = _local_day_bounds_utc(local_day)
        rconn = self._get_read_conn()
        total_emails = rconn.execute("SELECT COUNT(*) FROM emails").fetchone()[0]
        today_emails = rconn.execute(
            "SELECT COUNT(*) FROM emails WHERE received_at >= ? AND received_at <= ?",
            (today_s, today_e),
        ).fetchone()[0]
        unreplied = rconn.execute(
            "SELECT COUNT(*) FROM emails WHERE reply_state = 'unreplied'"
        ).fetchone()[0]
        waiting_reply = rconn.execute(
            "SELECT COUNT(*) FROM emails WHERE reply_state = 'waiting_reply'"
        ).fetchone()[0]
        open_tasks = rconn.execute(
            "SELECT COUNT(*) FROM tasks WHERE status IN ('pending', 'snoozed')"
        ).fetchone()[0]
        overdue_tasks = rconn.execute(
            "SELECT COUNT(*) FROM tasks WHERE status IN ('pending', 'snoozed') AND due_at != '' AND due_at < ?",
            (ts_utc,),
        ).fetchone()[0]
        appointments = rconn.execute(
            "SELECT COUNT(*) FROM tasks WHERE status IN ('pending', 'snoozed') AND task_type = 'appointment'"
        ).fetchone()[0]
        attachments_cnt = rconn.execute(
            "SELECT COUNT(*) FROM attachments WHERE is_inline_noise = 0"
        ).fetchone()[0]
        starred_cnt = rconn.execute(
            "SELECT COUNT(*) FROM emails WHERE COALESCE(is_starred, 0) = 1"
        ).fetchone()[0]
        customers_cnt = rconn.execute("SELECT COUNT(*) FROM customers").fetchone()[0]
        active_emails = self.get_active_user_emails(_conn=rconn)
        sent_sql, sent_params = self._build_user_sent_sql_predicate("e", active_emails)
        sent_cnt = rconn.execute(
            f"SELECT COUNT(*) FROM emails e WHERE {sent_sql}",
            sent_params,
        ).fetchone()[0]
        total_int = int(total_emails)
        sent_int = int(sent_cnt)
        received_int = max(0, total_int - sent_int)
        return {
            "total_emails": total_int,
            "received_emails": received_int,
            "sent_emails": sent_int,
            "today_emails": int(today_emails),
            "starred": int(starred_cnt),
            "unreplied": int(unreplied),
            "waiting_reply": int(waiting_reply),
            "open_tasks": int(open_tasks),
            "overdue_tasks": int(overdue_tasks),
            "appointments": int(appointments),
            "attachments": int(attachments_cnt),
            "customers": int(customers_cnt),
        }
