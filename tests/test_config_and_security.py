from __future__ import annotations

from pathlib import Path
import pytest

from outlook_assistant.config import AppSettings, load_settings, resolve_data_dir, save_settings
from outlook_assistant.security import dpapi_decrypt, dpapi_encrypt, sanitize_email_html
from outlook_assistant.models import ExtractedTaskSpec, AnalysisResult


def test_resolve_data_dir_prefers_portable_flag_when_present(tmp_path: Path) -> None:
    exe_dir = tmp_path / "app_bundle"
    exe_dir.mkdir()
    (exe_dir / "portable.flag").write_text("", encoding="utf-8")

    resolved = resolve_data_dir(exe_dir=exe_dir, env={"LOCALAPPDATA": str(tmp_path / "localapp")})
    assert resolved == exe_dir / "portable_data"
    assert resolved.is_dir()


def test_resolve_data_dir_uses_localappdata_by_default(tmp_path: Path) -> None:
    exe_dir = tmp_path / "app_bundle"
    exe_dir.mkdir()
    local_app = tmp_path / "LocalAppData"

    resolved = resolve_data_dir(exe_dir=exe_dir, env={"LOCALAPPDATA": str(local_app)})
    assert resolved == local_app / "OutlookWorkAssistant"
    assert resolved.is_dir()


def test_dpapi_encrypt_decrypt_roundtrip_hides_plaintext() -> None:
    secret = "MySuperSecret-AppPassword-2026!@#TiếngViệt"
    encrypted = dpapi_encrypt(secret)

    assert encrypted.startswith("dpapi:")
    assert secret not in encrypted
    assert dpapi_decrypt(encrypted) == secret
    assert dpapi_decrypt("") == ""


def test_settings_persist_with_encrypted_api_key_and_no_hardcoded_domains(tmp_path: Path) -> None:
    settings = load_settings(tmp_path)
    assert settings.onboarding_completed is False
    assert settings.my_emails == []
    assert settings.internal_domains == []
    assert settings.detail_hydration_days == 90
    assert settings.ai_scan_days == 7

    settings.my_emails = ["user@example-company.com"]
    settings.internal_domains = ["example-company.com"]
    settings.ai_api_key = "AIzaSyTestSecretKey123456"
    settings.onboarding_completed = True
    save_settings(tmp_path, settings)

    raw_json = (tmp_path / "settings.json").read_text(encoding="utf-8")
    assert "AIzaSyTestSecretKey123456" not in raw_json
    assert "dpapi:" in raw_json

    reloaded = load_settings(tmp_path)
    assert reloaded.onboarding_completed is True
    assert reloaded.ai_api_key == "AIzaSyTestSecretKey123456"
    assert reloaded.my_emails == ["user@example-company.com"]
    assert reloaded.internal_domains == ["example-company.com"]


def test_sanitize_email_html_strips_xss_vectors_and_keeps_safe_tables() -> None:
    untrusted = """
    <html><head><style>body{font-family:Arial}</style><script>alert('xss')</script></head>
    <body onload="evil()">
      <p onclick="steal()">Xin chào <strong>Anh Việt</strong>,</p>
      <table><tr><td>PO-2026-01</td><td>1,200 PCS</td></tr></table>
      <img src="x" onerror="alert(1)" alt="logo">
      <a href="javascript:alert(2)">Click bad</a>
      <a href="https://example.com/order?id=1">Valid link</a>
      <iframe src="https://evil.example"></iframe>
    </body></html>
    """
    cleaned = sanitize_email_html(untrusted)

    assert "<script" not in cleaned.lower()
    assert "<iframe" not in cleaned.lower()
    assert "onerror" not in cleaned.lower()
    assert "onclick" not in cleaned.lower()
    assert "onload" not in cleaned.lower()
    assert "javascript:" not in cleaned.lower()
    assert "PO-2026-01" in cleaned
    assert "<strong>Anh Việt</strong>" in cleaned
    assert "https://example.com/order?id=1" in cleaned
    assert 'target="_blank"' in cleaned
    assert 'rel="noopener noreferrer"' in cleaned
