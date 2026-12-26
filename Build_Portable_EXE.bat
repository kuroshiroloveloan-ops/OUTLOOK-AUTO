@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo [1/2] Dang kiem tra bo test tu dong...
uv run pytest -v
if errorlevel 1 (
    echo Loi kiem thu! Huy dong goi EXE.
    pause
    exit /b 1
)
echo [2/2] Dang dong goi bo chay Portable EXE cho nhieu may Windows...
uv run pyinstaller --noconfirm --clean outlook_work_assistant.spec
if exist "assets\outlook-ai-logo.ico" (
    copy /Y "assets\outlook-ai-logo.ico" "dist\OutlookWorkAssistant\outlook-ai-logo.ico" >nul
    if not exist "dist\OutlookWorkAssistant\assets" mkdir "dist\OutlookWorkAssistant\assets"
    copy /Y "assets\outlook-ai-logo.ico" "dist\OutlookWorkAssistant\assets\outlook-ai-logo.ico" >nul
)
if exist "Tao_Icon_Desktop.bat" copy /Y "Tao_Icon_Desktop.bat" "dist\OutlookWorkAssistant\Tao_Icon_Desktop.bat" >nul
echo.
echo Hoan tat! Thu muc phan phoi nam tai: dist\OutlookWorkAssistant\OutlookWorkAssistant.exe
pause
