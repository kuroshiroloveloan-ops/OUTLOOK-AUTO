from __future__ import annotations

import argparse
import ctypes
import json
import os
from pathlib import Path
import socket
import sys
import threading
import time
from typing import Any
import urllib.request

from PIL import Image, ImageDraw
import uvicorn

from outlook_assistant.config import load_settings, resolve_app_bundle_dir, resolve_data_dir
from outlook_assistant.connectors.classic_com import run_com_worker_cli
from outlook_assistant.webapp.app import create_app

WINDOW_TITLE = "Outlook Work Assistant — Trợ Lý Mail & Nhắc Việc"
_STDIO_HANDLES: list[Any] = []
_LOOPBACK_OPENER = urllib.request.build_opener(urllib.request.ProxyHandler({}))


def build_tray_icon_image(size: int = 64) -> Image.Image:
    """Load the high-craft Fluent 3D app logo (with proportional vector fallback)."""
    logo_candidates = [
        resolve_static_dir() / "logo.png",
        resolve_app_bundle_dir() / "assets" / "outlook-ai-logo.ico",
    ]
    for cand in logo_candidates:
        if cand.is_file():
            try:
                with Image.open(cand) as loaded:
                    return loaded.convert("RGBA").resize((size, size), Image.Resampling.LANCZOS)
            except Exception:
                continue

    # Proportional fallback scaled cleanly to any requested size
    s = max(16, int(size))
    img = Image.new("RGBA", (s, s), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)
    pad = max(1, int(s * 0.04))
    draw.rounded_rectangle((pad, pad, s - pad - 1, s - pad - 1), radius=int(s * 0.22), fill=(10, 77, 140, 255))
    ex0, ey0, ex1, ey1 = int(s * 0.18), int(s * 0.27), int(s * 0.82), int(s * 0.77)
    draw.rounded_rectangle((ex0, ey0, ex1, ey1), radius=max(2, int(s * 0.08)), fill=(255, 255, 255, 255))
    draw.line(
        [(ex0 + 2, ey0 + 3), (s // 2, int(s * 0.55)), (ex1 - 2, ey0 + 3)],
        fill=(13, 148, 136, 255),
        width=max(2, int(s * 0.05)),
    )
    bx0, by0, bx1, by1 = int(s * 0.62), int(s * 0.12), int(s * 0.90), int(s * 0.40)
    draw.ellipse((bx0, by0, bx1, by1), fill=(234, 88, 12, 255), outline=(255, 255, 255, 255), width=max(1, int(s * 0.03)))
    return img


def _resolve_bundled_ico() -> Path | None:
    bundle_dir = resolve_app_bundle_dir()
    candidates = [
        bundle_dir / "outlook-ai-logo.ico",
        bundle_dir / "assets" / "outlook-ai-logo.ico",
    ]
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        mp = Path(meipass)
        candidates.extend([mp / "assets" / "outlook-ai-logo.ico", mp / "outlook-ai-logo.ico"])
    for c in candidates:
        if c.is_file():
            return c
    return None


def ensure_ico_file(data_dir: Path) -> Path:
    import shutil

    data_dir.mkdir(parents=True, exist_ok=True)
    ico_path = data_dir / "outlook-ai-logo.ico"
    bundled = _resolve_bundled_ico()
    if bundled is not None:
        try:
            if not ico_path.is_file() or ico_path.stat().st_size != bundled.stat().st_size:
                shutil.copy2(bundled, ico_path)
            return ico_path
        except Exception:
            pass
    img = build_tray_icon_image(256)
    img.save(str(ico_path), format="ICO", sizes=[(256, 256), (128, 128), (64, 64), (48, 48), (32, 32), (16, 16)])
    return ico_path


def refresh_windows_icon_cache() -> None:
    if sys.platform == "win32":
        try:
            ctypes.windll.shell32.SHChangeNotify(0x08000000, 0x0000, None, None)
        except Exception:
            pass
        try:
            import subprocess

            subprocess.run(
                ["ie4uinit.exe", "-show"],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                timeout=3,
                check=False,
            )
        except Exception:
            pass


def create_desktop_shortcut(
    target_path: Path | None = None,
    ico_path: Path | None = None,
    shortcut_name: str = "Trợ Lý Outlook AI.lnk",
    desktop_dir_override: Path | None = None,
) -> Path:
    """Create a Windows Desktop shortcut (.lnk) supporting full Vietnamese Unicode names on non-UTF8 ANSI locales."""
    import uuid
    import win32com.client

    bundle_dir = resolve_app_bundle_dir()
    if target_path is None:
        host_exe_env = os.environ.get("OWA_HOST_EXE", "").strip()
        if host_exe_env and Path(host_exe_env).is_file():
            target_path = Path(host_exe_env).resolve()
        elif getattr(sys, "frozen", False):
            target_path = Path(sys.executable).resolve()
        else:
            cand_exe = bundle_dir / "dist" / "OutlookWorkAssistant" / "OutlookWorkAssistant.exe"
            target_path = cand_exe if cand_exe.is_file() else (bundle_dir / "Chay_Tro_Ly_Outlook.bat")

    data_dir = resolve_data_dir()
    persisted_ico = ensure_ico_file(data_dir)
    icon_file = ico_path if (ico_path and ico_path.is_file()) else persisted_ico

    shell = win32com.client.Dispatch("WScript.Shell")
    desktop_dir = Path(desktop_dir_override) if desktop_dir_override else Path(str(shell.SpecialFolders("Desktop")))
    desktop_dir.mkdir(parents=True, exist_ok=True)

    # Save to temporary ASCII .lnk first so WshShortcut.Save never mangles non-CP1252 Vietnamese chars ('ợ', 'ư'),
    # then atomically rename with Win32 MoveFileExW (Path.replace) to full Unicode name!
    ascii_tmp_lnk = desktop_dir / f"OutlookWorkAssistant_{uuid.uuid4().hex[:8]}.lnk"
    final_lnk = desktop_dir / shortcut_name
    try:
        shortcut = shell.CreateShortCut(str(ascii_tmp_lnk))
        shortcut.Targetpath = str(target_path)
        shortcut.WorkingDirectory = str(target_path.parent)
        shortcut.Description = "Outlook Work Assistant - Tro Ly Mail & Nhac Viec"
        shortcut.IconLocation = f"{icon_file},0"
        shortcut.save()
        ascii_tmp_lnk.replace(final_lnk)
    finally:
        ascii_tmp_lnk.unlink(missing_ok=True)
    refresh_windows_icon_cache()
    return final_lnk


def ensure_windowed_stdio(log_dir: Path) -> Path:
    log_dir.mkdir(parents=True, exist_ok=True)
    log_file = log_dir / "desktop_app.log"
    if not log_file.exists():
        log_file.write_text("", encoding="utf-8")
    if sys.stdout is None or sys.stderr is None:
        fh = log_file.open("a", encoding="utf-8", buffering=1)
        _STDIO_HANDLES.append(fh)
        if sys.stdout is None:
            sys.stdout = fh
        if sys.stderr is None:
            sys.stderr = fh
    return log_file


def pick_server_port(preferred_port: int = 8788) -> int:
    if preferred_port > 0:
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            try:
                s.bind(("127.0.0.1", preferred_port))
                return preferred_port
            except OSError:
                pass
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return int(s.getsockname()[1])


def resolve_static_dir() -> Path:
    if getattr(sys, "frozen", False):
        meipass = getattr(sys, "_MEIPASS", None)
        if meipass:
            cand = Path(meipass) / "outlook_assistant" / "webapp" / "static"
            if cand.is_dir():
                return cand
        cand2 = resolve_app_bundle_dir() / "_internal" / "outlook_assistant" / "webapp" / "static"
        if cand2.is_dir():
            return cand2
    return Path(__file__).resolve().parent / "webapp" / "static"


class BackgroundUvicornServer:
    def __init__(self, app: Any, port: int, host: str = "127.0.0.1") -> None:
        self.host = host
        self.port = port
        self.base_url = f"http://{host}:{port}"
        self._config = uvicorn.Config(app=app, host=host, port=port, log_config=None, access_log=False)
        self._server = uvicorn.Server(self._config)
        self._thread = threading.Thread(target=self._server.run, name="outlook-assistant-api", daemon=True)

    def start(self, timeout_sec: float = 20.0) -> None:
        self._thread.start()
        deadline = time.monotonic() + timeout_sec
        health_url = f"{self.base_url}/api/health"
        last_err: Exception | None = None
        while time.monotonic() < deadline:
            try:
                with _LOOPBACK_OPENER.open(health_url, timeout=2.5) as resp:
                    if resp.status == 200:
                        return
            except Exception as exc:
                last_err = exc
                if not self._thread.is_alive():
                    break
                time.sleep(0.1)
        raise RuntimeError(f"Local server failed to start at {health_url}: {last_err}")

    def stop(self, timeout_sec: float = 4.0) -> None:
        self._server.should_exit = True
        if self._thread.is_alive():
            self._thread.join(timeout=timeout_sec)


def _focus_existing_instance(data_dir: Path) -> bool:
    inst_file = data_dir / "desktop_instance.json"
    if not inst_file.is_file():
        return False
    try:
        info = json.loads(inst_file.read_text(encoding="utf-8"))
        port = int(info.get("port", 0))
        if port <= 0:
            return False
        req = urllib.request.Request(
            f"http://127.0.0.1:{port}/api/desktop/focus-email",
            data=b"{}",
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        with _LOOPBACK_OPENER.open(req, timeout=2.5) as resp:
            return resp.status == 200
    except Exception:
        return False


def _bottom_right_popup_coords(width: int = 430, height: int = 330) -> tuple[int, int]:
    if sys.platform == "win32":
        try:
            user32 = ctypes.windll.user32
            screen_w = int(user32.GetSystemMetrics(0))
            screen_h = int(user32.GetSystemMetrics(1))
            return (max(20, screen_w - width - 24), max(20, screen_h - height - 64))
        except Exception:
            pass
    return (880, 420)


def build_electron_bridge_callbacks(
    bridge_port: int,
    bridge_token: str,
) -> dict[str, Any]:
    """Build native dialog/window callbacks backed by Electron's local main-process HTTP bridge."""
    base = f"http://127.0.0.1:{int(bridge_port)}"

    def _call_bridge(path: str, payload: dict[str, Any], timeout: float = 120.0) -> dict[str, Any]:
        if bridge_port <= 0:
            return {}
        data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        req = urllib.request.Request(
            f"{base}{path}",
            data=data,
            headers={
                "Content-Type": "application/json",
                "X-Bridge-Token": bridge_token,
            },
            method="POST",
        )
        try:
            with _LOOPBACK_OPENER.open(req, timeout=timeout) as resp:
                raw = resp.read().decode("utf-8")
                return json.loads(raw) if raw else {}
        except Exception:
            return {}

    def _pick_folder(default_dir: str) -> str:
        res = _call_bridge("/pick-folder", {"default_dir": default_dir}, timeout=300.0)
        return str(res.get("path") or "")

    def _pick_pst(default_dir: str) -> str:
        res = _call_bridge("/pick-pst", {"default_dir": default_dir}, timeout=300.0)
        return str(res.get("path") or "")

    def _show_popup(items: list[dict[str, Any]]) -> None:
        if items:
            _call_bridge("/show-popup", {"count": len(items)}, timeout=5.0)

    def _focus_main(email_id: int | None = None) -> None:
        _call_bridge("/focus-main", {"email_id": email_id}, timeout=5.0)

    def _quit_for_update() -> None:
        _call_bridge("/quit-for-update", {}, timeout=3.0)

    return {
        "pick_folder_fn": _pick_folder,
        "pick_pst_fn": _pick_pst,
        "show_popup_fn": _show_popup,
        "focus_main_fn": _focus_main,
        "quit_app_fn": _quit_for_update,
    }


def _is_win32_pid_alive(pid: int) -> bool:
    if pid <= 0:
        return False
    if sys.platform != "win32":
        try:
            os.kill(pid, 0)
            return True
        except OSError:
            return False
    SYNCHRONIZE = 0x00100000
    WAIT_OBJECT_0 = 0x00000000
    kernel32 = ctypes.windll.kernel32
    handle = kernel32.OpenProcess(SYNCHRONIZE, False, int(pid))
    if not handle:
        return False
    try:
        res = kernel32.WaitForSingleObject(handle, 0)
        return res != WAIT_OBJECT_0
    finally:
        kernel32.CloseHandle(handle)


def _run_headless_backend_for_electron(
    data_dir: Path,
    preferred_port: int,
    parent_pid: int,
    bridge_port: int,
    bridge_token: str,
    smoke_mode: bool = False,
) -> int:
    import signal

    stop_event = threading.Event()

    cbs = (
        build_electron_bridge_callbacks(bridge_port, bridge_token)
        if bridge_port > 0
        else {
            "pick_folder_fn": None,
            "pick_pst_fn": None,
            "show_popup_fn": None,
            "focus_main_fn": None,
            "quit_app_fn": None,
        }
    )

    def _quit_both_for_update() -> None:
        qfn = cbs.get("quit_app_fn")
        if qfn is not None:
            try:
                qfn()
            except Exception:
                pass
        stop_event.set()

    app = create_app(
        data_dir=data_dir,
        static_dir=resolve_static_dir(),
        pick_folder_fn=cbs["pick_folder_fn"],
        pick_pst_fn=cbs["pick_pst_fn"],
        show_popup_fn=cbs["show_popup_fn"],
        focus_main_fn=cbs["focus_main_fn"],
        quit_app_fn=_quit_both_for_update,
        host_pid=parent_pid,
        start_background_scheduler=not smoke_mode,
    )
    port = pick_server_port(preferred_port)
    bg_server = BackgroundUvicornServer(app=app, port=port)
    bg_server.start(timeout_sec=25.0)

    inst_file = data_dir / "desktop_instance.json"
    if not smoke_mode:
        inst_file.write_text(
            json.dumps(
                {
                    "pid": parent_pid if parent_pid > 0 else os.getpid(),
                    "backend_pid": os.getpid(),
                    "port": port,
                    "url": bg_server.base_url,
                    "shell": "electron",
                }
            ),
            encoding="utf-8",
        )

    def _handle_sig(_signum: int, _frame: Any) -> None:
        stop_event.set()

    for sig_name in ("SIGINT", "SIGTERM", "SIGBREAK"):
        sig = getattr(signal, sig_name, None)
        if sig is not None:
            try:
                signal.signal(sig, _handle_sig)
            except Exception:
                pass

    try:
        while not stop_event.is_set():
            if parent_pid > 0 and not _is_win32_pid_alive(parent_pid):
                break
            stop_event.wait(2.0)
        return 0
    finally:
        app.state.scheduler.stop()
        if not smoke_mode:
            inst_file.unlink(missing_ok=True)
        bg_server.stop()
        try:
            app.state.db.close()
        except Exception:
            pass


def main(argv: list[str] | None = None) -> int:
    raw_args = argv if argv is not None else sys.argv[1:]
    if "--com-worker" in raw_args:
        return run_com_worker_cli()

    parser = argparse.ArgumentParser(description="Outlook Work Assistant Desktop App")
    parser.add_argument("--smoke-test", action="store_true", help="Verify startup, WebView2 DOM, and exit cleanly")
    parser.add_argument("--data-dir", type=str, default="", help="Optional custom data directory")
    parser.add_argument("--backend-server", action="store_true", help="Run embedded FastAPI backend for Electron shell")
    parser.add_argument("--port", type=int, default=8788, help="Preferred loopback port for backend server")
    parser.add_argument("--parent-pid", type=int, default=0, help="Parent Electron PID for lifecycle watchdog")
    parser.add_argument("--electron-bridge-port", type=int, default=0, help="Local Electron RPC bridge port")
    parser.add_argument("--electron-bridge-token", type=str, default="", help="Local Electron RPC bridge auth token")
    args = parser.parse_args(raw_args)

    data_dir = Path(args.data_dir) if args.data_dir else resolve_data_dir()
    ensure_windowed_stdio(data_dir / "logs")
    app_ico_path = ensure_ico_file(data_dir)

    if args.backend_server:
        return _run_headless_backend_for_electron(
            data_dir=data_dir,
            preferred_port=args.port,
            parent_pid=args.parent_pid,
            bridge_port=args.electron_bridge_port,
            bridge_token=args.electron_bridge_token,
            smoke_mode=args.smoke_test,
        )

    if sys.platform == "win32":
        try:
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("OutlookWorkAssistant.Desktop.App.v2")
        except Exception:
            pass

    if not args.smoke_test and _focus_existing_instance(data_dir):
        return 0

    import webview

    state_holder: dict[str, Any] = {
        "main_window": None,
        "popup_window": None,
        "is_quitting": False,
        "tray_icon": None,
    }

    def pick_folder_dialog(default_dir: str) -> str:
        win = state_holder.get("main_window")
        if win is not None:
            try:
                folder_mode = getattr(webview, "FOLDER_DIALOG", 20)
                result = win.create_file_dialog(folder_mode, directory=default_dir or "")
                if result:
                    return str(result[0]) if isinstance(result, (list, tuple)) else str(result)
            except Exception:
                pass
        return ""

    def show_main_window(_email_id: int | None = None) -> None:
        win = state_holder.get("main_window")
        if win is not None:
            try:
                win.show()
                win.restore()
                win.maximize()
            except Exception:
                pass

    def show_reminder_popup(items: list[dict[str, Any]]) -> None:
        if not items or args.smoke_test:
            return
        pop = state_holder.get("popup_window")
        if pop is not None:
            try:
                pop.show()
                return
            except Exception:
                state_holder["popup_window"] = None

        px, py = _bottom_right_popup_coords(430, 330)
        try:
            new_pop = webview.create_window(
                title="⏰ Nhắc Việc & Lịch Hẹn Outlook",
                url=f"{bg_server.base_url}/popup",
                width=430,
                height=330,
                x=px,
                y=py,
                resizable=True,
                on_top=True,
            )

            def _on_pop_closing():
                if not state_holder["is_quitting"]:
                    new_pop.hide()
                    return False
                return True

            new_pop.events.closing += _on_pop_closing
            state_holder["popup_window"] = new_pop
        except Exception:
            pass

    def pick_pst_dialog(default_dir: str) -> str:
        win = state_holder.get("main_window")
        if win is not None:
            try:
                open_mode = getattr(webview, "OPEN_DIALOG", 10)
                result = win.create_file_dialog(
                    open_mode,
                    directory=default_dir or "",
                    file_types=("Outlook Data Files (*.pst)", "All files (*.*)"),
                )
                if result:
                    return str(result[0]) if isinstance(result, (list, tuple)) else str(result)
            except Exception:
                pass
        return ""

    def _quit_webview_for_update() -> None:
        state_holder["is_quitting"] = True
        pop = state_holder.get("popup_window")
        if pop is not None:
            try:
                pop.destroy()
            except Exception:
                pass
        win = state_holder.get("main_window")
        if win is not None:
            try:
                win.destroy()
            except Exception:
                pass

    app = create_app(
        data_dir=data_dir,
        static_dir=resolve_static_dir(),
        pick_folder_fn=pick_folder_dialog,
        pick_pst_fn=pick_pst_dialog,
        show_popup_fn=show_reminder_popup,
        focus_main_fn=show_main_window,
        quit_app_fn=_quit_webview_for_update,
        start_background_scheduler=not args.smoke_test,
    )
    port = pick_server_port(0 if args.smoke_test else 8788)
    bg_server = BackgroundUvicornServer(app=app, port=port)
    bg_server.start(timeout_sec=20.0)

    inst_file = data_dir / "desktop_instance.json"
    if not args.smoke_test:
        inst_file.write_text(
            json.dumps({"pid": os.getpid(), "port": port, "url": bg_server.base_url}),
            encoding="utf-8",
        )

    def _start_system_tray() -> None:
        if args.smoke_test:
            return
        try:
            import pystray

            def _tray_open(_icon, _item):
                show_main_window(None)

            def _tray_sync(_icon, _item):
                threading.Thread(target=app.state.sync_service.run_sync_cycle, daemon=True).start()

            def _tray_test_popup(_icon, _item):
                req = urllib.request.Request(
                    f"{bg_server.base_url}/api/reminders/test-popup",
                    data=b"{}",
                    headers={"Content-Type": "application/json"},
                    method="POST",
                )
                try:
                    _LOOPBACK_OPENER.open(req, timeout=3.0).close()
                except Exception:
                    pass

            def _tray_quit(icon, _item):
                state_holder["is_quitting"] = True
                try:
                    icon.stop()
                except Exception:
                    pass
                pop = state_holder.get("popup_window")
                if pop is not None:
                    try:
                        pop.destroy()
                    except Exception:
                        pass
                win = state_holder.get("main_window")
                if win is not None:
                    try:
                        win.destroy()
                    except Exception:
                        pass

            menu = pystray.Menu(
                pystray.MenuItem("Mở Trợ Lý Outlook AI", _tray_open, default=True),
                pystray.MenuItem("Quét mail mới ngay", _tray_sync),
                pystray.MenuItem("Hiện cửa sổ Nhắc hẹn", _tray_test_popup),
                pystray.Menu.SEPARATOR,
                pystray.MenuItem("Thoát hẳn phần mềm", _tray_quit),
            )
            tray = pystray.Icon(
                "OutlookWorkAssistant",
                build_tray_icon_image(64),
                "Outlook Work Assistant — Đang canh mail & nhắc hẹn",
                menu,
            )
            state_holder["tray_icon"] = tray
            threading.Thread(target=tray.run, name="outlook-tray", daemon=True).start()
        except Exception:
            pass

    try:
        webview.settings["ALLOW_DOWNLOADS"] = True
        main_win = webview.create_window(
            title=WINDOW_TITLE,
            url=f"{bg_server.base_url}/",
            width=1440,
            height=900,
            min_size=(1020, 650),
            maximized=not args.smoke_test,
            text_select=True,
        )
        state_holder["main_window"] = main_win

        def _on_main_closing():
            if args.smoke_test or state_holder["is_quitting"]:
                return True
            settings = load_settings(data_dir)
            if settings.minimize_to_tray_on_close and state_holder.get("tray_icon") is not None:
                main_win.hide()
                return False
            state_holder["is_quitting"] = True
            return True

        main_win.events.closing += _on_main_closing

        if args.smoke_test:
            def _smoke_worker(win) -> None:
                time.sleep(1.8)
                with _LOOPBACK_OPENER.open(f"{bg_server.base_url}/api/health", timeout=5.0) as resp:
                    health = json.loads(resp.read().decode("utf-8"))
                title_js = win.evaluate_js("document.title")
                has_sync_btn = bool(win.evaluate_js("Boolean(document.getElementById('btnSyncNow'))"))
                has_dialog = bool(win.evaluate_js("Boolean(document.getElementById('onboardingDialog'))"))
                (data_dir / "smoke_test_ok.json").write_text(
                    json.dumps(
                        {
                            "ok": True,
                            "frozen": bool(getattr(sys, "frozen", False)),
                            "port": port,
                            "title": title_js,
                            "has_sync_btn": has_sync_btn,
                            "has_dialog": has_dialog,
                            "health": health,
                        },
                        ensure_ascii=False,
                        indent=2,
                    ),
                    encoding="utf-8",
                )
                state_holder["is_quitting"] = True
                win.destroy()

            webview.start(_smoke_worker, main_win, gui="edgechromium", icon=str(app_ico_path))
        else:
            _start_system_tray()
            webview.start(gui="edgechromium", icon=str(app_ico_path))
        return 0
    finally:
        state_holder["is_quitting"] = True
        tray = state_holder.get("tray_icon")
        if tray is not None:
            try:
                tray.stop()
            except Exception:
                pass
        app.state.scheduler.stop()
        if not args.smoke_test:
            inst_file.unlink(missing_ok=True)
        bg_server.stop()
        try:
            app.state.db.close()
        except Exception:
            pass
