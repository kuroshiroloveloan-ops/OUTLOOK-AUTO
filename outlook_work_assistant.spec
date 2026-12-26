# -*- mode: python ; coding: utf-8 -*-
from pathlib import Path
import shutil
from PyInstaller.utils.hooks import collect_data_files, collect_submodules

project_root = Path(SPECPATH)
static_src = project_root / "src" / "outlook_assistant" / "webapp" / "static"
icon_file = project_root / "assets" / "outlook-ai-logo.ico"

datas = [
    (str(static_src), "outlook_assistant/webapp/static"),
]
rules_src = project_root / "rules"
if rules_src.is_dir():
    datas.append((str(rules_src), "rules"))
if icon_file.is_file():
    datas.append((str(icon_file), "assets"))
datas += collect_data_files("webview")
datas += collect_data_files("pythonnet")
datas += collect_data_files("clr_loader")

hiddenimports = [
    "win32com",
    "win32com.client",
    "pythoncom",
    "pywintypes",
    "win32crypt",
    "win32timezone",
    "pystray._win32",
    "webview.platforms.edgechromium",
    "webview.platforms.winforms",
    "clr",
    "uvicorn.logging",
    "uvicorn.loops.auto",
    "uvicorn.protocols.http.auto",
    "uvicorn.protocols.websockets.auto",
    "uvicorn.lifespan.on",
    "multipart",
    "python_multipart",
    "openpyxl",
    "xlrd",
    "pypdf",
    "docx",
    "extract_msg",
    "bs4",
]
hiddenimports += collect_submodules("pystray")

a = Analysis(
    [str(project_root / "outlook_assistant_launcher.py")],
    pathex=[str(project_root / "src")],
    binaries=[],
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=["tkinter", "matplotlib", "scipy", "numpy", "pandas"],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

icon_file = project_root / "assets" / "outlook-ai-logo.ico"

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="OutlookWorkAssistant",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
    disable_windowed_traceback=True,
    icon=str(icon_file) if icon_file.is_file() else None,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name="OutlookWorkAssistant",
)

dist_bundle = Path(DISTPATH) / "OutlookWorkAssistant"
if dist_bundle.is_dir():
    if icon_file.is_file():
        shutil.copy2(icon_file, dist_bundle / "outlook-ai-logo.ico")
        (dist_bundle / "assets").mkdir(parents=True, exist_ok=True)
        shutil.copy2(icon_file, dist_bundle / "assets" / "outlook-ai-logo.ico")
    shortcut_bat = project_root / "Tao_Icon_Desktop.bat"
    if shortcut_bat.is_file():
        shutil.copy2(shortcut_bat, dist_bundle / "Tao_Icon_Desktop.bat")
