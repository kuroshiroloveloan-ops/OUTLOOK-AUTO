@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "TARGET=%~dp0dist\OutlookWorkAssistant\OutlookWorkAssistant.exe"
if not exist "%TARGET%" set "TARGET=%~dp0OutlookWorkAssistant.exe"
if not exist "%TARGET%" set "TARGET=%~dp0Chay_Tro_Ly_Outlook.bat"
powershell -NoProfile -Command "$d=[Environment]::GetFolderPath('Desktop'); $tmp=Join-Path $d 'OutlookAI_tmp.lnk'; $dst=Join-Path $d ('Tr' + [char]0x1EE3 + ' L' + [char]0x00FD + ' Outlook AI.lnk'); $s=(New-Object -COM WScript.Shell).CreateShortcut($tmp); $s.TargetPath='%TARGET%'; $s.WorkingDirectory=[System.IO.Path]::GetDirectoryName('%TARGET%'); $s.Description='Outlook Work Assistant'; $s.Save(); if(Test-Path $dst){Remove-Item $dst -Force}; Move-Item -LiteralPath $tmp -Destination $dst -Force"
echo Da tao bieu tuong "Tro Ly Outlook AI" ngoai man hinh Desktop!
pause
