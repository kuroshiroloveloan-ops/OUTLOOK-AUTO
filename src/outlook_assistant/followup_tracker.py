from __future__ import annotations

from datetime import datetime, timedelta, timezone
import re

from outlook_assistant.analyzer import outbound_truly_expects_reply
from outlook_assistant.business_hours import WorkingSchedule, add_working_hours, working_hours_elapsed
from outlook_assistant.config import AppSettings
from outlook_assistant.db import Database, normalize_iso_utc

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
    ai_window_cutoff = now - timedelta(days=max(1, int(settings.ai_scan_days or 7)))
    active_task_cutoff = now - timedelta(days=max(14, int(settings.ai_scan_days or 7) * 2))
    active_cutoff_utc = normalize_iso_utc(active_task_cutoff.isoformat())

    with db._lock:
        cust_sla_map = {
            int(r["id"]): (float(r["sla_reply_hours"]), bool(r["is_vip"]), bool(r["ignore_sla"]))
            for r in db._conn.execute("SELECT id, sla_reply_hours, is_vip, ignore_sla FROM customers").fetchall()
        }
        open_task_email_ids = {
            int(r["email_id"])
            for r in db._conn.execute(
                "SELECT DISTINCT email_id FROM tasks WHERE email_id IS NOT NULL AND status IN ('pending', 'snoozed')"
            ).fetchall()
        }
        rows = db._conn.execute(
            """
            SELECT id, thread_key, customer_id, direction, is_direct_to_me, subject,
                   received_at, ai_status, ai_category, needs_user_reply, expects_their_reply,
                   reply_state, user_handled,
                   substr(COALESCE(NULLIF(body_text, ''), preview_text, ''), 1, 2000) AS body_sample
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
    now_iso = now.isoformat(timespec="seconds")
    completed_utc = normalize_iso_utc(now_iso)

    reply_state_updates: list[tuple[str, int]] = []
    expects_reply_clears: list[int] = []
    complete_task_pairs: set[tuple[int, str]] = set()
    complete_extracted_eids: set[int] = set()
    pending_auto_tasks: list[dict[str, object]] = []

    def _queue_complete_type(eid: int, ttype: str) -> None:
        if eid in open_task_email_ids:
            complete_task_pairs.add((eid, ttype))

    def _queue_complete_extracted(eid: int) -> None:
        if eid in open_task_email_ids:
            complete_extracted_eids.add(eid)

    for _tkey, msgs in threads.items():
        # Pass 1: resolve earlier messages superseded by newer activity in the thread
        for idx, m in enumerate(msgs[:-1]):
            newer = msgs[idx + 1 :]
            mid = int(m["id"])
            if m["direction"] == "inbound":
                teammate_rep = any(n["direction"] == "outbound_teammate" for n in newer)
                my_rep = any(n["direction"] == "outbound" for n in newer)
                newer_inbound = any(n["direction"] == "inbound" for n in newer)
                if my_rep or teammate_rep:
                    new_state = "replied" if my_rep else "teammate_replied"
                    if m["reply_state"] != new_state:
                        reply_state_updates.append((new_state, mid))
                    _queue_complete_type(mid, "reply_sla")
                    _queue_complete_extracted(mid)
                    resolved_count += 1
                elif newer_inbound:
                    if m["reply_state"] == "unreplied":
                        reply_state_updates.append(("none", mid))
                    _queue_complete_type(mid, "reply_sla")
                    _queue_complete_extracted(mid)
            elif m["direction"] == "outbound":
                has_inbound_reply = any(n["direction"] == "inbound" for n in newer)
                has_newer_outbound = any(n["direction"] in ("outbound", "outbound_teammate") for n in newer)
                if has_inbound_reply or has_newer_outbound:
                    if m["reply_state"] == "waiting_reply":
                        reply_state_updates.append(("followed_up" if has_inbound_reply else "none", mid))
                    _queue_complete_type(mid, "followup")

        # Pass 2: evaluate the latest message on the thread
        latest = msgs[-1]
        lid = int(latest["id"])
        if bool(latest.get("user_handled")):
            if latest["reply_state"] == "unreplied":
                reply_state_updates.append(("replied", lid))
            elif latest["reply_state"] == "waiting_reply":
                reply_state_updates.append(("followed_up", lid))
            _queue_complete_type(lid, "reply_sla")
            _queue_complete_type(lid, "followup")
            continue

        rec_dt = _parse_iso_dt(latest["received_at"], now)
        is_within_active_window = rec_dt >= active_task_cutoff
        cust_id = latest["customer_id"]
        cust_sla, is_vip, ignore_sla = cust_sla_map.get(cust_id, (0.0, False, False)) if cust_id else (0.0, False, False)
        target_sla_h = cust_sla if cust_sla > 0 else float(settings.default_sla_reply_hours)

        if latest["direction"] == "inbound":
            eligible_recipient = bool(latest["is_direct_to_me"]) or bool(settings.alert_on_cc)
            is_newsletter = latest["ai_category"] == "fyi_newsletter"
            needs_reply = is_within_active_window and (
                bool(latest["needs_user_reply"])
                or (latest["ai_status"] == "pending" and rec_dt >= ai_window_cutoff and not is_newsletter)
            )
            if not ignore_sla and eligible_recipient and needs_reply and not is_newsletter:
                elapsed_h = working_hours_elapsed(rec_dt, now, schedule)
                if elapsed_h >= target_sla_h:
                    if latest["reply_state"] != "unreplied":
                        reply_state_updates.append(("unreplied", lid))
                    due_iso = add_working_hours(rec_dt, target_sla_h, schedule).isoformat(timespec="seconds")
                    pending_auto_tasks.append(
                        {
                            "email_id": lid,
                            "customer_id": cust_id,
                            "title": f"Chưa phản hồi khách: {strip_subject_prefixes(latest['subject'])[:90]}",
                            "task_type": "reply_sla",
                            "priority": "urgent" if is_vip else "high",
                            "due_at": due_iso,
                            "remind_at": due_iso,
                            "description": f"Đã quá hạn phản hồi {target_sla_h:g} giờ làm việc.",
                            "source": "sla_tracker",
                        }
                    )
                    unreplied_count += 1
                else:
                    if latest["reply_state"] == "unreplied":
                        reply_state_updates.append(("none", lid))
                    _queue_complete_type(lid, "reply_sla")
            else:
                if latest["reply_state"] == "unreplied":
                    reply_state_updates.append(("none", lid))
                _queue_complete_type(lid, "reply_sla")

        elif latest["direction"] == "outbound":
            sample_txt = str(latest.get("body_sample") or "").strip()
            expects_reply = bool(latest["expects_their_reply"]) and is_within_active_window
            if expects_reply and sample_txt and not outbound_truly_expects_reply(str(latest["subject"] or ""), sample_txt):
                expects_reply = False
                expects_reply_clears.append(lid)
            if expects_reply:
                elapsed_h = working_hours_elapsed(rec_dt, now, schedule)
                if elapsed_h >= float(settings.default_followup_hours):
                    if latest["reply_state"] != "waiting_reply":
                        reply_state_updates.append(("waiting_reply", lid))
                    due_iso = add_working_hours(
                        rec_dt, float(settings.default_followup_hours), schedule
                    ).isoformat(timespec="seconds")
                    pending_auto_tasks.append(
                        {
                            "email_id": lid,
                            "customer_id": cust_id,
                            "title": f"Follow-up hỏi lại khách: {strip_subject_prefixes(latest['subject'])[:90]}",
                            "task_type": "followup",
                            "priority": "normal",
                            "due_at": due_iso,
                            "remind_at": due_iso,
                            "description": "Khách chưa phản hồi sau thời gian chờ dự kiến.",
                            "source": "sla_tracker",
                        }
                    )
                    waiting_count += 1
            else:
                if latest["reply_state"] == "waiting_reply":
                    reply_state_updates.append(("none", lid))
                _queue_complete_type(lid, "followup")

    if reply_state_updates or expects_reply_clears or complete_task_pairs or complete_extracted_eids:
        with db._lock:
            if reply_state_updates:
                db._conn.executemany(
                    "UPDATE emails SET reply_state = ? WHERE id = ?",
                    reply_state_updates,
                )
            if expects_reply_clears:
                db._conn.executemany(
                    "UPDATE emails SET expects_their_reply = 0 WHERE id = ?",
                    [(eid,) for eid in expects_reply_clears],
                )
            if complete_task_pairs:
                db._conn.executemany(
                    """
                    UPDATE tasks
                    SET status = 'completed', completed_at = ?
                    WHERE email_id = ? AND task_type = ? AND status IN ('pending', 'snoozed')
                    """,
                    [(completed_utc, eid, ttype) for eid, ttype in complete_task_pairs],
                )
            if complete_extracted_eids:
                db._conn.executemany(
                    """
                    UPDATE tasks
                    SET status = 'completed', completed_at = ?
                    WHERE email_id = ?
                      AND source IN ('offline_rule', 'ai')
                      AND status IN ('pending', 'snoozed')
                    """,
                    [(completed_utc, eid) for eid in complete_extracted_eids],
                )
            db._conn.commit()

    for tkwargs in pending_auto_tasks:
        db.upsert_auto_task(**tkwargs)  # type: ignore[arg-type]

    _sweep_stale_auto_tasks(
        db=db,
        completed_iso=now_iso,
        alert_on_cc=bool(settings.alert_on_cc),
        active_cutoff_utc=active_cutoff_utc,
    )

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


def _complete_auto_extracted_tasks_for_email(db: Database, email_id: int, completed_iso: str) -> None:
    ts = normalize_iso_utc(completed_iso)
    with db._lock:
        db._conn.execute(
            """
            UPDATE tasks
            SET status = 'completed', completed_at = ?
            WHERE email_id = ?
              AND source IN ('offline_rule', 'ai')
              AND status IN ('pending', 'snoozed')
            """,
            (ts, email_id),
        )
        db._conn.commit()


def _sweep_stale_auto_tasks(
    db: Database,
    completed_iso: str,
    alert_on_cc: bool = False,
    active_cutoff_utc: str = "",
) -> None:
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
        # 3. Auto-extracted tasks (both todo & appointment) on user-handled, replied, newsletter, muted-SLA,
        #    impossible past-year due_at (< email.received_at), archived emails older than active_cutoff_utc,
        #    or CC-only inbound emails when alert_on_cc is disabled!
        cc_clause = "OR (e.direction = 'inbound' AND COALESCE(e.is_direct_to_me, 0) = 0)" if not alert_on_cc else ""
        cutoff_clause = "OR (e.received_at != '' AND e.received_at < ?)" if active_cutoff_utc else ""
        sweep_params: list[str] = [ts]
        if active_cutoff_utc:
            sweep_params.append(active_cutoff_utc)

        db._conn.execute(
            f"""
            UPDATE tasks
            SET status = 'completed', completed_at = ?
            WHERE source IN ('offline_rule', 'ai')
              AND status IN ('pending', 'snoozed')
              AND email_id IN (
                  SELECT e.id FROM emails e
                  LEFT JOIN customers c ON c.id = e.customer_id
                  WHERE COALESCE(e.user_handled, 0) = 1
                     OR e.reply_state IN ('replied', 'teammate_replied')
                     OR e.ai_category = 'fyi_newsletter'
                     OR COALESCE(c.ignore_sla, 0) = 1
                     OR (tasks.due_at != '' AND e.received_at != '' AND tasks.due_at < e.received_at)
                     {cc_clause}
                     {cutoff_clause}
              )
            """,
            sweep_params,
        )

        # 4. Deduplicate any legacy duplicate auto-tasks sharing the same (email_id, task_type), keeping only newest row
        db._conn.execute(
            """
            UPDATE tasks
            SET status = 'completed', completed_at = ?
            WHERE source != 'manual'
              AND status IN ('pending', 'snoozed')
              AND email_id IS NOT NULL
              AND id NOT IN (
                  SELECT MAX(id)
                  FROM tasks
                  WHERE source != 'manual'
                    AND status IN ('pending', 'snoozed')
                    AND email_id IS NOT NULL
                  GROUP BY email_id, task_type
              )
            """,
            (ts,),
        )
        db._conn.commit()
