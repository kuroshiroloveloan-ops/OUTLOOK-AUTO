from __future__ import annotations

import hashlib
import os
from pathlib import Path
import re
import subprocess
import sys
import tempfile
import threading
import time
from typing import Any, Callable

import httpx

from outlook_assistant.version import APP_VERSION, GITHUB_REPO, PORTABLE_ASSET_NAME, SETUP_ASSET_NAME

_SHA256_RE = re.compile(r"SHA-256\s*:\s*\*{0,2}\s*`?([0-9a-fA-F]{64})`?", re.IGNORECASE)
_TAG_IN_URL_RE = re.compile(r"/releases/tag/([^/?#]+)")


def parse_semver_tuple(ver_str: str) -> tuple[int, ...]:
    cleaned = str(ver_str or "").strip().lstrip("vV")
    parts: list[int] = []
    for token in re.split(r"[.\-+_]", cleaned):
        m = re.match(r"^(\d+)", token)
        if m:
            parts.append(int(m.group(1)))
        elif not parts:
            continue
        else:
            break
    while len(parts) < 3:
        parts.append(0)
    return tuple(parts)


def is_newer_version(latest: str, current: str) -> bool:
    if not str(latest or "").strip():
        return False
    return parse_semver_tuple(latest) > parse_semver_tuple(current)


def spawn_windows_upgrade_trampoline(
    installer_path: Path,
    electron_pid: int = 0,
    backend_pid: int = 0,
) -> None:
    """Spawn a detached Windows PowerShell trampoline that waits for file locks to release, runs Setup, and auto-restarts."""
    work_dir = installer_path.parent
    work_dir.mkdir(parents=True, exist_ok=True)
    script_path = work_dir / "run_owa_upgrade.ps1"

    ps_script = """param(
    [int]$ElectronPid,
    [int]$BackendPid,
    [string]$InstallerPath
)
$ErrorActionPreference = "SilentlyContinue"
$pids = @($ElectronPid, $BackendPid) | Where-Object { $_ -gt 0 }
$deadline = (Get-Date).AddSeconds(12)
while ((Get-Date) -lt $deadline) {
    $alive = $false
    foreach ($pidVal in $pids) {
        if (Get-Process -Id $pidVal -ErrorAction SilentlyContinue) {
            $alive = $true
        }
    }
    if (-not $alive) { break }
    Start-Sleep -Milliseconds 250
}
Stop-Process -Name "OutlookWorkAssistant" -Force -ErrorAction SilentlyContinue
Stop-Process -Name "Outlook Work Assistant" -Force -ErrorAction SilentlyContinue
Start-Sleep -Milliseconds 600
if (Test-Path -LiteralPath $InstallerPath) {
    Start-Process -FilePath $InstallerPath -ArgumentList @("--updated", "--force-run")
}
"""
    script_path.write_text(ps_script, encoding="utf-8")

    creationflags = 0
    if sys.platform == "win32":
        DETACHED_PROCESS = 0x00000008
        CREATE_NEW_PROCESS_GROUP = 0x00000200
        CREATE_NO_WINDOW = 0x08000000
        creationflags = DETACHED_PROCESS | CREATE_NEW_PROCESS_GROUP | CREATE_NO_WINDOW

    subprocess.Popen(
        [
            "powershell.exe",
            "-NoProfile",
            "-ExecutionPolicy",
            "Bypass",
            "-WindowStyle",
            "Hidden",
            "-File",
            str(script_path),
            "-ElectronPid",
            str(int(electron_pid or 0)),
            "-BackendPid",
            str(int(backend_pid or 0)),
            "-InstallerPath",
            str(installer_path),
        ],
        cwd=str(work_dir),
        stdin=subprocess.DEVNULL,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        close_fds=True,
        creationflags=creationflags,
    )


def spawn_windows_portable_swap_trampoline(
    downloaded_exe: Path,
    target_portable_exe: Path,
    electron_pid: int = 0,
    backend_pid: int = 0,
) -> None:
    """Wait for running Portable EXE & backend to exit, replace target_portable_exe in place, and relaunch."""
    work_dir = downloaded_exe.parent
    work_dir.mkdir(parents=True, exist_ok=True)
    script_path = work_dir / "run_owa_portable_swap.ps1"

    ps_script = """param(
    [int]$ElectronPid,
    [int]$BackendPid,
    [string]$SourceExe,
    [string]$TargetExe
)
$ErrorActionPreference = "SilentlyContinue"
$pids = @($ElectronPid, $BackendPid) | Where-Object { $_ -gt 0 }
$deadline = (Get-Date).AddSeconds(14)
while ((Get-Date) -lt $deadline) {
    $alive = $false
    foreach ($pidVal in $pids) {
        if (Get-Process -Id $pidVal -ErrorAction SilentlyContinue) {
            $alive = $true
        }
    }
    if (-not $alive) { break }
    Start-Sleep -Milliseconds 250
}
Stop-Process -Name "OutlookWorkAssistant" -Force -ErrorAction SilentlyContinue
Stop-Process -Name "Outlook Work Assistant" -Force -ErrorAction SilentlyContinue
Start-Sleep -Milliseconds 700
for ($k = 0; $k -lt 20; $k++) {
    Copy-Item -LiteralPath $SourceExe -Destination $TargetExe -Force -ErrorAction SilentlyContinue
    if ($?) { break }
    Start-Sleep -Milliseconds 300
}
Remove-Item -LiteralPath $SourceExe -Force -ErrorAction SilentlyContinue
if (Test-Path -LiteralPath $TargetExe) {
    Start-Process -FilePath $TargetExe -WorkingDirectory (Split-Path -Parent $TargetExe)
}
"""
    script_path.write_text(ps_script, encoding="utf-8")

    creationflags = 0
    if sys.platform == "win32":
        DETACHED_PROCESS = 0x00000008
        CREATE_NEW_PROCESS_GROUP = 0x00000200
        CREATE_NO_WINDOW = 0x08000000
        creationflags = DETACHED_PROCESS | CREATE_NEW_PROCESS_GROUP | CREATE_NO_WINDOW

    subprocess.Popen(
        [
            "powershell.exe",
            "-NoProfile",
            "-ExecutionPolicy",
            "Bypass",
            "-WindowStyle",
            "Hidden",
            "-File",
            str(script_path),
            "-ElectronPid",
            str(int(electron_pid or 0)),
            "-BackendPid",
            str(int(backend_pid or 0)),
            "-SourceExe",
            str(downloaded_exe),
            "-TargetExe",
            str(target_portable_exe),
        ],
        cwd=str(work_dir),
        stdin=subprocess.DEVNULL,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        close_fds=True,
        creationflags=creationflags,
    )


class AppUpdater:
    def __init__(
        self,
        current_version: str = APP_VERSION,
        repo: str = GITHUB_REPO,
        download_dir: Path | None = None,
        electron_pid: int = 0,
        backend_pid: int = 0,
        is_portable: bool = False,
        portable_exe_path: Path | None = None,
        quit_app_fn: Callable[[], None] | None = None,
        trampoline_launcher: Callable[[Path, int, int], None] | None = None,
        portable_swap_launcher: Callable[[Path, Path, int, int], None] | None = None,
        event_emitter: Callable[[str, dict[str, Any]], None] | None = None,
        transport: httpx.BaseTransport | None = None,
    ) -> None:
        self.current_version = str(current_version or APP_VERSION).lstrip("vV")
        self.repo = str(repo or GITHUB_REPO).strip("/")
        self._download_dir = Path(download_dir) if download_dir else (Path(tempfile.gettempdir()) / "owa_update")
        self.electron_pid = int(electron_pid or 0)
        self.backend_pid = int(backend_pid or os.getpid())
        self.is_portable = bool(is_portable)
        self.portable_exe_path = Path(portable_exe_path) if portable_exe_path else None
        self._quit_app_fn = quit_app_fn
        self._trampoline_launcher = trampoline_launcher or spawn_windows_upgrade_trampoline
        self._portable_swap_launcher = portable_swap_launcher or spawn_windows_portable_swap_trampoline
        self._emit = event_emitter
        self._transport = transport
        self._quit_delay_sec = 0.45
        self._lock = threading.Lock()
        self._status: dict[str, Any] = {
            "ok": True,
            "phase": "idle",
            "current_version": self.current_version,
            "target_version": "",
            "progress_pct": 0,
            "downloaded_bytes": 0,
            "total_bytes": 0,
            "message": "",
            "error": "",
        }

    def _set_status(self, **kwargs: Any) -> dict[str, Any]:
        with self._lock:
            self._status.update(kwargs)
            snap = dict(self._status)
        if self._emit is not None:
            try:
                self._emit("update_progress", snap)
            except Exception:
                pass
        return snap

    def get_status(self) -> dict[str, Any]:
        with self._lock:
            return dict(self._status)

    def _build_client(self, timeout_sec: float = 25.0, follow_redirects: bool = True) -> httpx.Client:
        return httpx.Client(
            timeout=httpx.Timeout(timeout_sec, connect=12.0),
            follow_redirects=follow_redirects,
            transport=self._transport,
            headers={
                "User-Agent": f"OutlookWorkAssistant/{self.current_version}",
            },
        )

    def check_latest_release(self) -> dict[str, Any]:
        api_url = f"https://api.github.com/repos/{self.repo}/releases/latest"
        with self._build_client(timeout_sec=20.0, follow_redirects=True) as client:
            resp = client.get(api_url, headers={"Accept": "application/vnd.github+json"})
            if resp.status_code == 200:
                data = resp.json()
                tag_name = str(data.get("tag_name") or "").strip()
                latest_ver = tag_name.lstrip("vV") or self.current_version
                body_md = str(data.get("body") or "")
                sha_m = _SHA256_RE.search(body_md)
                expected_sha = sha_m.group(1).upper() if sha_m else ""

                preferred_name = PORTABLE_ASSET_NAME if self.is_portable else SETUP_ASSET_NAME
                fallback_name = SETUP_ASSET_NAME if self.is_portable else PORTABLE_ASSET_NAME
                assets = data.get("assets") or []
                chosen_asset: dict[str, Any] | None = None
                for target_name in (preferred_name, fallback_name):
                    for a in assets:
                        if str(a.get("name") or "").lower() == target_name.lower():
                            chosen_asset = a
                            break
                    if chosen_asset is not None:
                        break
                if chosen_asset is None:
                    for a in assets:
                        if str(a.get("name") or "").lower().endswith(".exe"):
                            chosen_asset = a
                            break

                dl_url = (
                    str(chosen_asset.get("browser_download_url") or "")
                    if chosen_asset
                    else f"https://github.com/{self.repo}/releases/latest/download/{preferred_name}"
                )
                asset_name = str(chosen_asset.get("name") or preferred_name) if chosen_asset else preferred_name
                asset_size = int(chosen_asset.get("size") or 0) if chosen_asset else 0

                return {
                    "ok": True,
                    "current_version": self.current_version,
                    "latest_version": latest_ver,
                    "tag_name": tag_name,
                    "update_available": is_newer_version(latest_ver, self.current_version),
                    "download_url": dl_url,
                    "asset_name": asset_name,
                    "asset_size_bytes": asset_size,
                    "published_at": str(data.get("published_at") or ""),
                    "release_url": str(data.get("html_url") or f"https://github.com/{self.repo}/releases/latest"),
                    "release_notes": body_md,
                    "expected_sha256": expected_sha,
                }

            # Fallback when shared office NAT IP hits GitHub's 60 req/hr unauthenticated API limit
            if resp.status_code in (403, 429):
                with self._build_client(timeout_sec=15.0, follow_redirects=False) as redir_client:
                    r_web = redir_client.get(f"https://github.com/{self.repo}/releases/latest")
                    loc = str(r_web.headers.get("Location") or "")
                    m_tag = _TAG_IN_URL_RE.search(loc)
                    if m_tag:
                        tag_name = m_tag.group(1)
                        latest_ver = tag_name.lstrip("vV")
                        pref_name = PORTABLE_ASSET_NAME if self.is_portable else SETUP_ASSET_NAME
                        return {
                            "ok": True,
                            "current_version": self.current_version,
                            "latest_version": latest_ver,
                            "tag_name": tag_name,
                            "update_available": is_newer_version(latest_ver, self.current_version),
                            "download_url": f"https://github.com/{self.repo}/releases/download/{tag_name}/{pref_name}",
                            "asset_name": pref_name,
                            "asset_size_bytes": 0,
                            "published_at": "",
                            "release_url": f"https://github.com/{self.repo}/releases/tag/{tag_name}",
                            "release_notes": "",
                            "expected_sha256": "",
                        }

            raise RuntimeError(f"Không thể kiểm tra bản mới trên GitHub (HTTP {resp.status_code}).")

    def start_download_and_install(self, force_reinstall: bool = False) -> dict[str, Any]:
        cur = self.get_status()
        if cur.get("phase") in ("checking", "downloading", "verifying", "launching_installer"):
            return cur

        self._set_status(
            phase="checking",
            progress_pct=2,
            downloaded_bytes=0,
            total_bytes=0,
            error="",
            message="Đang kiểm tra bản dựng mới nhất trên GitHub Releases...",
        )
        t = threading.Thread(
            target=self._download_and_install_worker,
            args=(bool(force_reinstall),),
            name="owa-self-updater",
            daemon=True,
        )
        t.start()
        return self.get_status()

    def _download_and_install_worker(self, force_reinstall: bool) -> None:
        part_path: Path | None = None
        try:
            rel = self.check_latest_release()
            latest_ver = str(rel.get("latest_version") or "")
            dl_url = str(rel.get("download_url") or "")
            expected_sha = str(rel.get("expected_sha256") or "").strip().upper()
            expected_size = int(rel.get("asset_size_bytes") or 0)

            if not rel.get("update_available") and not force_reinstall:
                self._set_status(
                    phase="idle",
                    target_version=latest_ver,
                    progress_pct=100,
                    message=f"Bạn đang sử dụng phiên bản mới nhất (v{self.current_version}).",
                )
                return

            if not dl_url:
                raise RuntimeError("Không tìm thấy tệp cài đặt .exe trong bản phát hành mới nhất.")

            self._download_dir.mkdir(parents=True, exist_ok=True)
            safe_ver = re.sub(r"[^0-9A-Za-z._-]", "_", latest_ver or "latest")
            final_exe = self._download_dir / f"OutlookWorkAssistant-Setup-{safe_ver}.exe"
            part_path = self._download_dir / f"OutlookWorkAssistant-Setup-{safe_ver}.exe.part"
            part_path.unlink(missing_ok=True)

            self._set_status(
                phase="downloading",
                target_version=latest_ver,
                progress_pct=3,
                downloaded_bytes=0,
                total_bytes=expected_size,
                message=f"Đang tải bản cập nhật v{latest_ver}...",
            )

            hasher = hashlib.sha256()
            downloaded = 0
            first_two_bytes = b""

            with self._build_client(timeout_sec=600.0, follow_redirects=True) as client:
                with client.stream("GET", dl_url) as resp:
                    if resp.status_code != 200:
                        raise RuntimeError(f"Tải tệp cài đặt thất bại (HTTP {resp.status_code}).")
                    cl_hdr = int(resp.headers.get("Content-Length") or 0)
                    total = cl_hdr or expected_size
                    with part_path.open("wb") as fh:
                        for chunk in resp.iter_bytes(chunk_size=262144):
                            if not chunk:
                                continue
                            if len(first_two_bytes) < 2:
                                first_two_bytes = (first_two_bytes + chunk)[:2]
                            fh.write(chunk)
                            hasher.update(chunk)
                            downloaded += len(chunk)
                            pct = (
                                min(97, max(4, int((downloaded * 95) / total) + 3))
                                if total > 0
                                else 50
                            )
                            mb_done = downloaded / (1024 * 1024)
                            mb_tot = f" / {total / (1024 * 1024):.1f} MB" if total > 0 else " MB"
                            self._set_status(
                                phase="downloading",
                                progress_pct=pct,
                                downloaded_bytes=downloaded,
                                total_bytes=total,
                                message=f"Đang tải v{latest_ver}... ({mb_done:.1f}{mb_tot})",
                            )

            self._set_status(
                phase="verifying",
                progress_pct=98,
                message="Đang kiểm tra tính toàn vẹn của gói cài đặt...",
            )
            if first_two_bytes != b"MZ":
                raise RuntimeError("Tệp tải về không phải gói cài đặt Windows .exe hợp lệ.")

            actual_sha = hasher.hexdigest().upper()
            if expected_sha and actual_sha != expected_sha:
                raise RuntimeError("Mã kiểm tra SHA-256 không khớp — đã hủy cài đặt để bảo vệ dữ liệu.")

            part_path.replace(final_exe)
            part_path = None

            chosen_asset_name = str(rel.get("asset_name") or "").lower()
            if (
                self.is_portable
                and self.portable_exe_path is not None
                and "portable" in chosen_asset_name
            ):
                self._portable_swap_launcher(final_exe, self.portable_exe_path, self.electron_pid, self.backend_pid)
            else:
                self._trampoline_launcher(final_exe, self.electron_pid, self.backend_pid)
            self._set_status(
                phase="launching_installer",
                progress_pct=100,
                message=f"Đã tải xong v{latest_ver}! Đang nâng cấp và tự khởi động lại ứng dụng...",
            )

            if self._quit_app_fn is not None:
                time.sleep(self._quit_delay_sec)
                self._set_status(phase="done")
                self._quit_app_fn()
        except Exception as exc:
            if part_path is not None:
                part_path.unlink(missing_ok=True)
            self._set_status(
                phase="error",
                error=str(exc),
                message=f"Lỗi cập nhật: {exc}",
            )
