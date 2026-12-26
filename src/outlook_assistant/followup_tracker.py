from __future__ import annotations

from datetime import datetime, timezone
import re

from outlook_assistant.business_hours import WorkingSchedule, add_working_hours, working_hours_elapsed
from outlook_assistant.config import AppSettings
from outlook_assistant.db import Database

_SUBJECT_PREFIX_RE = re.compile(
    r"^(?:\s*(?:re|fw|fwd|tr|tl|aw|sv|vs|回复|答复|转发|轉發|回覆)\s*(?:\[\d+\])?\s*[:：]\s*|\s*(?:\[(?:external|ext|spam)\]|\*{2,}\s*spam\s*\*{2,})\s*)+",
    re.IGNORECASE,
)


def strip_subject_prefixes(subject: str) -> str:
    cleaned = _SUBJECT_PREFIX_RE.sub("", (subject or "").strip())
    return re.sub(r"\s+", " ", cleaned).strip()


def normalize_subject_base(subject: str) -> str:
    return strip_subject_prefixes(subject).lower()


def normalize_thread_key(subject: str, customer_id: int | None) -> str:
    base = strip_subject_prefixes(subject).lower()
    if not base:
        base = "no-subject"
    return f"cust:{customer_id or 0}:{base[:120]}"


def _parse_iso_dt(iso_str: str, fallback_dt: datetime) -> datetime:
    if not iso_str:
        return fallback_dt
    target_tz = fallback_dt.tzinfo or timezone.utc
    try:
        dt = datetime.fromisoformat(iso_str.replace("Z", "+00:00"))
        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=target_tz)
        return dt.astimezone(target_tz)
    except Exception:
        return fallback_dt


def recompute_thread_states_and_sla_tasks(
    db: Database,
    settings: AppSettings,
    now_dt: datetime | None = None,
) -> dict[str, int]:
    now = now_dt or datetime.now(timezone.utc).astimezone()
    schedule = WorkingSchedule.from_settings(settings)

    with db._lock:
        cust_sla_map = {
            int(r["id"]): (float(r["sla_reply_hours"]), bool(r["is_vip"]), bool(r["ignore_sla"]))
            for r in db._conn.execute("SELECT id, sla_reply_hours, is_vip, ignore_sla FROM customers").fetchall()
        }
        rows = db._conn.execute(
            """
            SELECT id, thread_key, customer_id, direction, is_direct_to_me, subject,
                   received_at, ai_status, ai_category, needs_user_reply, expects_their_reply,
                   reply_state, user_handled
            FROM emails
            WHERE direction != 'internal' AND thread_key != ''
            ORDER BY thread_key ASC, received_at ASC, id ASC
            """
        ).fetchall()

    threads: dict[str, list[dict]] = {}
    for r in rows:
        threads.setdefault(r["thread_key"], []).append(dict(r))

    unreplied_count = 0
    waiting_count = 0
    resolved_count = 0

    for _tkey, msgs in threads.items():
        # Pass 1: resolve earlier messages superseded by newer activity in the thread
        for idx, m in enumerate(msgs[:-1]):
            newer = msgs[idx + 1 :]
            if m["direction"] == "inbound":
                teammate_rep = any(n["direction"] == "outbound_teammate" for n in newer)
                my_rep = any(n["direction"] == "outbound" for n in newer)
                if my_rep or teammate_rep:
                    new_state = "replied" if my_rep else "teammate_replied"
                    if m["reply_state"] != new_state:
                        _set_email_reply_state(db, m["id"], new_state)
                    _complete_auto_tasks_for_email(db, m["id"], "reply_sla", now.isoformat(timespec="seconds"))
                    _complete_auto_todo_tasks_for_replied_email(db, m["id"], now.isoformat(timespec="seconds"))
                    resolved_count += 1
            elif m["direction"] == "outbound":
                if any(n["direction"] == "inbound" for n in newer):
                    if m["reply_state"] == "waiting_reply":
                        _set_email_reply_state(db, m["id"], "followed_up")
                    _complete_auto_tasks_for_email(db, m["id"], "followup", now.isoformat(timespec="seconds"))

        # Pass 2: evaluate the latest message on the thread
        latest = msgs[-1]
        if bool(latest.get("user_handled")):
            if latest["reply_state"] == "unreplied":
                _set_email_reply_state(db, latest["id"], "replied")
            elif latest["reply_state"] == "waiting_reply":
                _set_email_reply_state(db, latest["id"], "followed_up")
            _complete_auto_tasks_for_email(db, latest["id"], "reply_sla", now.isoformat(timespec="seconds"))
            _complete_auto_tasks_for_email(db, latest["id"], "followup", now.isoformat(timespec="seconds"))
            continue

        rec_dt = _parse_iso_dt(latest["received_at"], now)
        cust_id = latest["customer_id"]
        cust_sla, is_vip, ignore_sla = cust_sla_map.get(cust_id, (0.0, False, False)) if cust_id else (0.0, False, False)
        target_sla_h = cust_sla if cust_sla > 0 else float(settings.default_sla_reply_hours)

        from datetime import timedelta

        ai_window_cutoff = now - timedelta(days=max(1, int(settings.ai_scan_days or 7)))
        if latest["direction"] == "inbound":
            eligible_recipient = bool(latest["is_direct_to_me"]) or bool(settings.alert_on_cc)
            is_newsletter = latest["ai_category"] == "fyi_newsletter"
            needs_reply = bool(latest["needs_user_reply"]) or (
                latest["ai_status"] == "pending" and rec_dt >= ai_window_cutoff and not is_newsletter
            )
            if not ignore_sla and eligible_recipient and needs_reply and not is_newsletter:
                elapsed_h = working_hours_elapsed(rec_dt, now, schedule)
                if elapsed_h >= target_sla_h:
                    if latest["reply_state"] != "unreplied":
                        _set_email_reply_state(db, latest["id"], "unreplied")
                    due_iso = add_working_hours(rec_dt, target_sla_h, schedule).isoformat(timespec="seconds")
                    db.upsert_auto_task(
                        email_id=latest["id"],
                        customer_id=cust_id,
                        title=f"Chưa phản hồi khách: {strip_subject_prefixes(latest['subject'])[:90]}",
                        task_type="reply_sla",
                        priority="urgent" if is_vip else "high",
                        due_at=due_iso,
                        remind_at=due_iso,
                        description=f"Đã quá hạn phản hồi {target_sla_h:g} giờ làm việc.",
                        source="sla_tracker",
                    )
                    unreplied_count += 1
                else:
                    if latest["reply_state"] == "unreplied":
                        _set_email_reply_state(db, latest["id"], "none")
                    _complete_auto_tasks_for_email(db, latest["id"], "reply_sla", now.isoformat(timespec="seconds"))
            else:
                if latest["reply_state"] == "unreplied":
                    _set_email_reply_state(db, latest["id"], "none")
                _complete_auto_tasks_for_email(db, latest["id"], "reply_sla", now.isoformat(timespec="seconds"))

        elif latest["direction"] == "outbound":
            if bool(latest["expects_their_reply"]):
                elapsed_h = working_hours_elapsed(rec_dt, now, schedule)
                if elapsed_h >= float(settings.default_followup_hours):
                    if latest["reply_state"] != "waiting_reply":
                        _set_email_reply_state(db, latest["id"], "waiting_reply")
                    due_iso = add_working_hours(
                        rec_dt, float(settings.default_followup_hours), schedule
                    ).isoformat(timespec="seconds")
                    db.upsert_auto_task(
                        email_id=latest["id"],
                        customer_id=cust_id,
                        title=f"Follow-up hỏi lại khách: {strip_subject_prefixes(latest['subject'])[:90]}",
                        task_type="followup",
                        priority="normal",
                        due_at=due_iso,
                        remind_at=due_iso,
                        description="Khách chưa phản hồi sau thời gian chờ dự kiến.",
                        source="sla_tracker",
                    )
                    waiting_count += 1
            else:
                if latest["reply_state"] == "waiting_reply":
                    _set_email_reply_state(db, latest["id"], "none")
                _complete_auto_tasks_for_email(db, latest["id"], "followup", now.isoformat(timespec="seconds"))

    _sweep_stale_auto_tasks(db, now.isoformat(timespec="seconds"))

    return {
        "unreplied": unreplied_count,
        "waiting_reply": waiting_count,
        "resolved": resolved_count,
    }


def _set_email_reply_state(db: Database, email_id: int, state: str) -> None:
    with db._lock:
        db._conn.execute("UPDATE emails SET reply_state = ? WHERE id = ?", (state, email_id))
        db._conn.commit()


def _complete_auto_tasks_for_email(db: Database, email_id: int, task_type: str, completed_iso: str) -> None:
    from outlook_assistant.db import normalize_iso_utc

    ts = normalize_iso_utc(completed_iso)
    with db._lock:
        db._conn.execute(
            """
            UPDATE tasks
            SET status = 'completed', completed_at = ?
            WHERE email_id = ? AND task_type = ? AND status IN ('pending', 'snoozed')
            """,
            (ts, email_id, task_type),
        )
        db._conn.commit()


def _complete_auto_todo_tasks_for_replied_email(db: Database, email_id: int, completed_iso: str) -> None:
    from outlook_assistant.db import normalize_iso_utc

    ts = normalize_iso_utc(completed_iso)
    with db._lock:
        db._conn.execute(
            """
            UPDATE tasks
            SET status = 'completed', completed_at = ?
            WHERE email_id = ?
              AND task_type = 'todo'
              AND source IN ('offline_rule', 'ai')
              AND status IN ('pending', 'snoozed')
            """,
            (ts, email_id),
        )
        db._conn.commit()


def _sweep_stale_auto_tasks(db: Database, completed_iso: str) -> None:
    from outlook_assistant.db import normalize_iso_utc

    ts = normalize_iso_utc(completed_iso)
    with db._lock:
        # 1. Any sla_tracker reply_sla task whose email is NOT currently 'unreplied' must be completed
        db._conn.execute(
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
            (ts,),
        )
        # 2. Any sla_tracker followup task whose email is NOT currently 'waiting_reply' must be completed
        db._conn.execute(
            """
            UPDATE tasks
            SET status = 'completed', completed_at = ?
            WHERE source = 'sla_tracker'
              AND task_type = 'followup'
              AND status IN ('pending', 'snoozed')
              AND (
                  email_id IS NULL
                  OR email_id NOT IN (SELECT id FROM emails WHERE reply_state = 'waiting_reply' AND direction != 'internal')
              )
            """,
            (ts,),
        )
        # 3. Auto-extracted tasks on already-replied threads, user-handled mails, newsletters, or muted-SLA customers
        db._conn.execute(
            """
            UPDATE tasks
            SET status = 'completed', completed_at = ?
            WHERE source IN ('offline_rule', 'ai')
              AND status IN ('pending', 'snoozed')
              AND email_id IN (
                  SELECT e.id FROM emails e
                  LEFT JOIN customers c ON c.id = e.customer_id
                  WHERE COALESCE(e.user_handled, 0) = 1
                     OR (t_type_check.task_type = 'todo' AND e.reply_state IN ('replied', 'teammate_replied'))
              )
            """.replace("t_type_check.", "tasks."),
            (ts,),
        )
        db._conn.execute(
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
                     OR COALESCE(e.user_handled, 0) = 1
              )
            """,
            (ts,),
        )
        db._conn.commit()
