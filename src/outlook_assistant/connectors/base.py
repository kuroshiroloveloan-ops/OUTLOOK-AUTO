from __future__ import annotations

from abc import ABC, abstractmethod
import ctypes
from pathlib import Path
import sys
from typing import Any

from outlook_assistant.models import (
    ConnectionStatus,
    MailFolderInfo,
    RawMailDetail,
    RawMailHeader,
)


def detect_outlook_environment() -> dict[str, Any]:
    """Non-invasively detect installed/running Classic Outlook vs New Outlook (olk.exe) on Windows."""
    classic_installed = False
    classic_prog_id = ""
    new_outlook_installed = False

    if sys.platform == "win32":
        import winreg

        for subkey in (r"Outlook.Application\CurVer", r"Outlook.Application"):
            try:
                with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, subkey) as key:
                    val, _ = winreg.QueryValueEx(key, "")
                    classic_installed = True
                    if val:
                        classic_prog_id = str(val)
                    break
            except OSError:
                continue

        # Check AppX repository for New Outlook (Microsoft.OutlookForWindows)
        appx_path = (
            r"Software\Classes\Local Settings\Software\Microsoft\Windows\CurrentVersion\AppModel\Repository\Packages"
        )
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, appx_path) as pkg_key:
                idx = 0
                while True:
                    try:
                        sub_name = winreg.EnumKey(pkg_key, idx)
                        if "OutlookForWindows" in sub_name:
                            new_outlook_installed = True
                            break
                        idx += 1
                    except OSError:
                        break
        except OSError:
            pass

    recommended = "classic_com" if classic_installed else "imap_direct"
    if classic_installed and new_outlook_installed:
        summary = "Phát hiện cả Outlook Classic (hỗ trợ kết nối COM tự động 0 mật khẩu) và New Outlook trên máy."
    elif classic_installed:
        summary = f"Phát hiện Outlook Classic ({classic_prog_id or 'Office Desktop'}) — hỗ trợ kết nối tự động không cần mật khẩu."
    elif new_outlook_installed:
        summary = (
            "Máy đang dùng New Outlook (Windows 11) không có Outlook Classic — "
            "hệ thống khuyến nghị dùng Kết nối Hộp thư Trực tiếp (IMAP hoặc Microsoft 365 OAuth)."
        )
    else:
        summary = "Chưa phát hiện Outlook Classic trên máy — vui lòng chọn Kết nối Hộp thư Trực tiếp (IMAP) hoặc Nhập file .eml/.msg."

    return {
        "classic_outlook_installed": classic_installed,
        "classic_prog_id": classic_prog_id,
        "new_outlook_installed": new_outlook_installed,
        "recommended_connector": recommended,
        "summary": summary,
    }


def open_file_or_url_on_windows(target: str) -> bool:
    if sys.platform == "win32":
        import os

        try:
            os.startfile(target)  # type: ignore[attr-defined]
            return True
        except OSError:
            pass
    import webbrowser

    return bool(webbrowser.open(target))


class MailConnector(ABC):
    connector_type: str = "base"

    @abstractmethod
    def test_connection(self) -> ConnectionStatus:
        raise NotImplementedError

    @abstractmethod
    def list_mail_folders(self) -> list[MailFolderInfo]:
        raise NotImplementedError

    @abstractmethod
    def fetch_headers(
        self,
        store_id: str,
        folder_id: str,
        since_iso: str = "",
        limit: int = 300,
    ) -> list[RawMailHeader]:
        raise NotImplementedError

    @abstractmethod
    def fetch_full_detail(
        self,
        message_ref: dict[str, Any],
        is_background: bool = False,
    ) -> RawMailDetail:
        raise NotImplementedError

    @abstractmethod
    def save_attachment_to(
        self,
        message_ref: dict[str, Any],
        att_index: int,
        dest_path: Path,
    ) -> Path:
        raise NotImplementedError

    @abstractmethod
    def export_message_to(
        self,
        message_ref: dict[str, Any],
        fmt: str,
        dest_path: Path,
    ) -> Path:
        raise NotImplementedError

    @abstractmethod
    def open_in_client(
        self,
        message_ref: dict[str, Any],
        action: str = "view",
        draft_body: str = "",
    ) -> dict[str, Any]:
        raise NotImplementedError

    @abstractmethod
    def push_reminder_to_client(self, task_row: dict[str, Any], temp_dir: Path) -> dict[str, Any]:
        raise NotImplementedError
