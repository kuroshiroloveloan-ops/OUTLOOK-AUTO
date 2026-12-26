from __future__ import annotations

from dataclasses import asdict, dataclass, field
import json
import os
from pathlib import Path
import sys
from typing import Mapping

from outlook_assistant.security import dpapi_decrypt, dpapi_encrypt


def resolve_app_bundle_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parents[2]


def resolve_data_dir(
    exe_dir: Path | None = None,
    env: Mapping[str, str] | None = None,
) -> Path:
    """Resolve isolated per-user data directory (%LOCALAPPDATA% or portable_data if portable.flag exists)."""
    bundle_dir = exe_dir if exe_dir is not None else resolve_app_bundle_dir()
    environ = env if env is not None else os.environ

    if (bundle_dir / "portable.flag").exists():
        target = bundle_dir / "portable_data"
    else:
        local_app = environ.get("LOCALAPPDATA", "").strip()
        if local_app:
            target = Path(local_app) / "OutlookWorkAssistant"
        else:
            target = Path.home() / "AppData" / "Local" / "OutlookWorkAssistant"

    target.mkdir(parents=True, exist_ok=True)
    (target / "logs").mkdir(parents=True, exist_ok=True)
    (target / "temp_extract").mkdir(parents=True, exist_ok=True)
    return target


@dataclass
class AppSettings:
    onboarding_completed: bool = False
    my_emails: list[str] = field(default_factory=list)
    internal_domains: list[str] = field(default_factory=list)
    ai_enabled: bool = True
    ai_provider: str = "gemini"  # "gemini" | "openai_compat" | "offline"
    ai_api_key: str = ""
    use_system_env_key: bool = True
    ai_base_url: str = "http://localhost:3001/v1"
    ai_model: str = "gemini-helium"
    auto_select_best_gemini_model: bool = True
    detail_hydration_days: int = 90
    ai_scan_days: int = 7
    sync_interval_seconds: int = 60
    default_sla_reply_hours: float = 4.0
    default_followup_hours: float = 24.0
    alert_on_cc: bool = False
    use_business_hours: bool = True
    work_start_time: str = "08:00"
    work_end_time: str = "17:30"
    work_days: list[int] = field(default_factory=lambda: [0, 1, 2, 3, 4, 5])
    reminder_sound_enabled: bool = True
    reminder_repeat_minutes: int = 30
    minimize_to_tray_on_close: bool = True
    classic_com_no_popup_mode: bool = False
    hide_inline_noise_attachments: bool = True
    last_download_dir: str = ""
    organize_downloads_by_customer: bool = True
    watched_backup_dirs: list[str] = field(default_factory=list)
    theme: str = "light"

    def effective_ai_api_key(self) -> str:
        if self.ai_api_key.strip():
            return self.ai_api_key.strip()
        if self.use_system_env_key and self.ai_provider == "gemini":
            return os.environ.get("GEMINI_API_KEY", "").strip()
        return ""

    def masked_api_key(self) -> str:
        key = self.effective_ai_api_key()
        if not key:
            return ""
        if len(key) <= 8:
            return "••••"
        return f"••••{key[-4:]}"


def load_settings(data_dir: Path) -> AppSettings:
    settings_path = data_dir / "settings.json"
    if not settings_path.is_file():
        return AppSettings()

    try:
        raw = json.loads(settings_path.read_text(encoding="utf-8"))
    except Exception:
        return AppSettings()

    enc_key = str(raw.pop("ai_api_key_encrypted", "") or "")
    plain_key = dpapi_decrypt(enc_key) if enc_key else str(raw.pop("ai_api_key", "") or "")

    defaults = AppSettings()
    valid_fields = set(asdict(defaults).keys())
    filtered = {k: v for k, v in raw.items() if k in valid_fields}
    filtered["ai_api_key"] = plain_key

    # Normalize email & domain lists
    if "my_emails" in filtered and isinstance(filtered["my_emails"], list):
        filtered["my_emails"] = [str(e).strip().lower() for e in filtered["my_emails"] if str(e).strip()]
    if "internal_domains" in filtered and isinstance(filtered["internal_domains"], list):
        filtered["internal_domains"] = [
            str(d).strip().lower().lstrip("@") for d in filtered["internal_domains"] if str(d).strip()
        ]
    if "watched_backup_dirs" in filtered and isinstance(filtered["watched_backup_dirs"], list):
        filtered["watched_backup_dirs"] = list(
            dict.fromkeys(str(p).strip() for p in filtered["watched_backup_dirs"] if str(p).strip())
        )
    return AppSettings(**filtered)


def save_settings(data_dir: Path, settings: AppSettings) -> None:
    data_dir.mkdir(parents=True, exist_ok=True)
    payload = asdict(settings)
    plain_key = str(payload.pop("ai_api_key", "") or "")
    payload["ai_api_key_encrypted"] = dpapi_encrypt(plain_key) if plain_key else ""
    payload["my_emails"] = [str(e).strip().lower() for e in settings.my_emails if str(e).strip()]
    payload["internal_domains"] = [
        str(d).strip().lower().lstrip("@") for d in settings.internal_domains if str(d).strip()
    ]
    payload["watched_backup_dirs"] = list(
        dict.fromkeys(str(p).strip() for p in settings.watched_backup_dirs if str(p).strip())
    )
    (data_dir / "settings.json").write_text(
        json.dumps(payload, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
