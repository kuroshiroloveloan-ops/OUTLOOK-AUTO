from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime, time, timedelta

from outlook_assistant.config import AppSettings


def _parse_hm(hm_str: str, fallback: tuple[int, int]) -> tuple[int, int]:
    try:
        parts = hm_str.strip().split(":")
        h, m = int(parts[0]), int(parts[1])
        if 0 <= h <= 23 and 0 <= m <= 59:
            return (h, m)
    except Exception:
        pass
    return fallback


@dataclass
class WorkingSchedule:
    enabled: bool = True
    start_hm: tuple[int, int] = (8, 0)
    end_hm: tuple[int, int] = (17, 30)
    work_days: set[int] = field(default_factory=lambda: {0, 1, 2, 3, 4, 5})

    @classmethod
    def from_settings(cls, settings: AppSettings) -> "WorkingSchedule":
        start_hm = _parse_hm(settings.work_start_time, (8, 0))
        end_hm = _parse_hm(settings.work_end_time, (17, 30))
        days = {int(d) for d in settings.work_days if 0 <= int(d) <= 6}
        return cls(
            enabled=bool(settings.use_business_hours and days and end_hm > start_hm),
            start_hm=start_hm,
            end_hm=end_hm,
            work_days=days or {0, 1, 2, 3, 4, 5},
        )


def working_hours_elapsed(start_dt: datetime, now_dt: datetime, schedule: WorkingSchedule) -> float:
    if now_dt <= start_dt:
        return 0.0
    if not schedule.enabled or not schedule.work_days or schedule.end_hm <= schedule.start_hm:
        return (now_dt - start_dt).total_seconds() / 3600.0

    tz = start_dt.tzinfo
    now_local = now_dt.astimezone(tz) if (tz and now_dt.tzinfo) else now_dt
    cur_date = start_dt.date()
    end_date = now_local.date()

    total_seconds = 0.0
    while cur_date <= end_date:
        if cur_date.weekday() in schedule.work_days:
            win_start = datetime.combine(cur_date, time(schedule.start_hm[0], schedule.start_hm[1]), tzinfo=tz)
            win_end = datetime.combine(cur_date, time(schedule.end_hm[0], schedule.end_hm[1]), tzinfo=tz)
            seg_start = max(start_dt, win_start)
            seg_end = min(now_local, win_end)
            if seg_end > seg_start:
                total_seconds += (seg_end - seg_start).total_seconds()
        cur_date += timedelta(days=1)

    return round(total_seconds / 3600.0, 4)


def add_working_hours(start_dt: datetime, hours: float, schedule: WorkingSchedule) -> datetime:
    if hours <= 0:
        return start_dt
    if not schedule.enabled or not schedule.work_days or schedule.end_hm <= schedule.start_hm:
        return start_dt + timedelta(hours=hours)

    tz = start_dt.tzinfo
    remaining = hours * 3600.0
    cursor = start_dt

    for _ in range(400):
        cur_date = cursor.date()
        if cur_date.weekday() in schedule.work_days:
            win_start = datetime.combine(cur_date, time(schedule.start_hm[0], schedule.start_hm[1]), tzinfo=tz)
            win_end = datetime.combine(cur_date, time(schedule.end_hm[0], schedule.end_hm[1]), tzinfo=tz)
            if cursor < win_start:
                cursor = win_start
            if cursor < win_end:
                avail = (win_end - cursor).total_seconds()
                if remaining <= avail:
                    return cursor + timedelta(seconds=remaining)
                remaining -= avail
        next_day = cur_date + timedelta(days=1)
        cursor = datetime.combine(next_day, time(schedule.start_hm[0], schedule.start_hm[1]), tzinfo=tz)

    return start_dt + timedelta(hours=hours)
