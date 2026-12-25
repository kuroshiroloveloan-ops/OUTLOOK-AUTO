@echo off
chcp 65001 >nul
cd /d "%~dp0"
if exist "dist\OutlookWorkAssistant\OutlookWorkAssistant.exe" (
    start "" "dist\OutlookWorkAssistant\OutlookWorkAssistant.exe"
    exit /b 0
)
if exist ".venv\Scripts\pythonw.exe" (
    start "" ".venv\Scripts\pythonw.exe" "outlook_assistant_launcher.py"
    exit /b 0
)
uv run python outlook_assistant_launcher.py
