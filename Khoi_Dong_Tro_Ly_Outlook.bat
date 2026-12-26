@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo [Tro Ly Outlook AI] Dang mo khoa bao mat file va khoi dong ung dung...
powershell -NoProfile -ExecutionPolicy Bypass -Command "Get-ChildItem -Path '%~dp0' -Recurse -File -ErrorAction SilentlyContinue | Unblock-File -ErrorAction SilentlyContinue"

if exist "electron\release\OutlookWorkAssistant-Portable.exe" (
    start "" "electron\release\OutlookWorkAssistant-Portable.exe"
    exit /b 0
)
if exist "dist\OutlookWorkAssistant\OutlookWorkAssistant.exe" (
    start "" "dist\OutlookWorkAssistant\OutlookWorkAssistant.exe"
    exit /b 0
)
call Chay_Tro_Ly_Outlook.bat
