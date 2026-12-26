from __future__ import annotations

from datetime import datetime, time, timedelta, timezone
from pathlib import Path
import sys
import threading
from typing import Any, Callable

from outlook_assistant.config import load_settings
from outlook_assistant.db import Database


def compute_snooze_until(preset: str, now_dt: datetime | None = None) -> datetime:
    now = now_dt or datetime.now(timezone.utc).astimezone()
    p = preset.strip().lower()
    if p in ("15m", "15"):
        return now + timedelta(minutes=15)
    if p in ("30m", "30"):
        return now + timedelta(minutes=30)
    if p in ("1h", "60m", "60"):
        return now + timedelta(hours=1)
    if p in ("3h", "180m"):
        return now + timedelta(hours=3)
    if p == "tomorrow_morning":
        tmr = (now + timedelta(days=1)).date()
        return datetime.combine(tmr, time(8, 30), tzinfo=now.tzinfo)
    try:
        parsed = datetime.fromisoformat(preset.replace("Z", "+00:00"))
        if parsed.tzinfo is None:
            parsed = parsed.replace(tzinfo=now.tzinfo)
        return parsed
    except Exception:
        return now + timedelta(minutes=30)


def _default_windows_chime() -> None:
    if sys.platform == "win32":
        try:
            import winsound

            winsound.MessageBeep(winsound.MB_ICONASTERISK)
        except Exception:
            pass


class ReminderScheduler:
    def __init__(
        self,
        data_dir: Path,
        db: Database,
        on_due_reminders: Callable[[list[dict[str, Any]]], None] | None = None,
        on_periodic_sync: Callable[[], None] | None = None,
        play_sound_fn: Callable[[], None] | None = None,
    ) -> None:
        self.data_dir = Path(data_dir)
        self.db = db
        self._on_due = on_due_reminders or (lambda _items: None)
        self._on_sync = on_periodic_sync
        self._play_sound = play_sound_fn or _default_windows_chime
        self._stop_event = threading.Event()
        self._thread: threading.Thread | None = None
        self._lock = threading.Lock()
        self._active_alerts: list[dict[str, Any]] = []
        self._last_sync_monotonic: float = 0.0

    def get_active_alerts(self) -> list[dict[str, Any]]:
        with self._lock:
            snapshot = list(self._active_alerts)
        if not snapshot:
            return []
        ids = [int(a["id"]) for a in snapshot if int(a.get("id") or 0) > 0]
        if not ids:
            return snapshot
        placeholders = ",".join("?" for _ in ids)
        with self.db._lock:
            still_open = {
                int(r[0])
                for r in self.db._conn.execute(
                    f"SELECT id FROM tasks WHERE id IN ({placeholders}) AND status IN ('pending', 'snoozed')",
                    ids,
                ).fetchall()
            }
        with self._lock:
            self._active_alerts = [a for a in self._active_alerts if int(a.get("id") or 0) == 0 or int(a["id"]) in still_open]
            return list(self._active_alerts)

    def remove_active_alerts(self, task_ids: list[int]) -> None:
        drop = {int(x) for x in task_ids}
        if not drop:
            return
        with self._lock:
            self._active_alerts = [a for a in self._active_alerts if int(a.get("id") or 0) not in drop]

    def remove_active_alert(self, task_id: int) -> None:
        with self._lock:
            self._active_alerts = [a for a in self._active_alerts if int(a["id"]) != int(task_id)]

    def clear_active_alerts(self) -> None:
        with self._lock:
            self._active_alerts = []

    def check_once(self, now_dt: datetime | None = None) -> list[dict[str, Any]]:
        now = now_dt or datetime.now(timezone.utc).astimezone()
        settings = load_settings(self.data_dir)
        now_iso = now.isoformat(timespec="seconds")
        due_items = self.db.list_due_reminders(now_iso)
        if not due_items:
            return []

        repeat_mins = max(5, int(settings.reminder_repeat_minutes or 30))
        next_nudge_iso = (now + timedelta(minutes=repeat_mins)).isoformat(timespec="seconds")
        for item in due_items:
            self.db.advance_task_nudge(int(item["id"]), next_nudge_iso)

        with self._lock:
            existing_ids = {int(a["id"]) for a in self._active_alerts}
            for it in due_items:
                if int(it["id"]) not in existing_ids:
                    self._active_alerts.append(it)
                else:
                    self._active_alerts = [
                        it if int(a["id"]) == int(it["id"]) else a for a in self._active_alerts
                    ]

        if settings.reminder_sound_enabled:
            self._play_sound()

        self._on_due(due_items)
        return due_items

    def start(self, tick_seconds: float = 15.0) -> None:
        if self._thread and self._thread.is_alive():
            return
        self._stop_event.clear()
        import time

        self._last_sync_monotonic = time.monotonic()

        def _loop() -> None:
            while not self._stop_event.wait(tick_seconds):
                try:
                    self.check_once()
                except Exception:
                    pass
                if self._on_sync is not None:
                    settings = load_settings(self.data_dir)
                    interval = max(30, int(settings.sync_interval_seconds or 60))
                    if settings.onboarding_completed and (time.monotonic() - self._last_sync_monotonic) >= interval:
                        self._last_sync_monotonic = time.monotonic()
                        try:
                            self._on_sync()
                        except Exception:
                            pass

        self._thread = threading.Thread(target=_loop, name="outlook-reminder-scheduler", daemon=True)
        self._thread.start()

    def stop(self) -> None:
        self._stop_event.set()
        if self._thread and self._thread.is_alive():
            self._thread.join(timeout=3.0)
