$ErrorActionPreference = "Stop"
$repoRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $repoRoot

Write-Host "[1/3] Stopping any running OutlookWorkAssistant instance..."
Stop-Process -Name "OutlookWorkAssistant" -Force -ErrorAction SilentlyContinue
Start-Sleep -Seconds 1

Write-Host "[2/3] Building self-contained Python/Outlook backend bundle via PyInstaller..."
& ".\.venv\Scripts\pyinstaller.exe" --noconfirm outlook_work_assistant.spec
if ($LASTEXITCODE -ne 0) { throw "PyInstaller build failed with exit code $LASTEXITCODE" }

Write-Host "[3/3] Installing Electron dependencies & building single-file Setup .EXE..."
Set-Location (Join-Path $repoRoot "electron")
$env:CSC_IDENTITY_AUTO_DISCOVERY = "false"
& npm.cmd install
if ($LASTEXITCODE -ne 0) { throw "npm install failed with exit code $LASTEXITCODE" }

if (Test-Path "release") {
    Remove-Item -Recurse -Force "release" -ErrorAction SilentlyContinue
}
& npm.cmd run dist
if ($LASTEXITCODE -ne 0) { throw "electron-builder dist failed with exit code $LASTEXITCODE" }

$exeOut = Get-Item "release\OutlookWorkAssistant-Setup-*.exe" | Select-Object -First 1
if (-not $exeOut) { throw "Single-file Setup .exe not found in electron\release!" }
$mb = [math]::Round($exeOut.Length / 1MB, 2)
Write-Host "SUCCESS: Built single-file installer $($exeOut.FullName) ($mb MB)"
