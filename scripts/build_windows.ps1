# Windows one-click build script -> dist\DocxFormatter\DocxFormatter.exe
# Usage (PowerShell in project root):
#   powershell -ExecutionPolicy Bypass -File scripts\build_windows.ps1

$ErrorActionPreference = "Stop"

$RootDir = Split-Path -Parent $PSScriptRoot
Set-Location $RootDir

if (-not (Test-Path ".venv")) {
    Write-Host "[1/4] Creating Python virtual environment (.venv)..." -ForegroundColor Cyan
    python -m venv .venv
}

$Py = Join-Path $RootDir ".venv\Scripts\python.exe"

Write-Host "[2/4] Installing Windows desktop + packaging dependencies..." -ForegroundColor Cyan
& $Py -m pip install --upgrade pip
& $Py -m pip install -r requirements.txt pyinstaller

Write-Host "[3/4] Running core unit tests..." -ForegroundColor Cyan
& $Py -m unittest discover -s tests -v

Write-Host "[4/4] Packaging Windows GUI executable via PyInstaller..." -ForegroundColor Cyan
& $Py -m PyInstaller `
    --noconfirm `
    --clean `
    --windowed `
    --name "DocxFormatter" `
    --collect-submodules "docx_formatter" `
    --hidden-import "win32com.client" `
    --hidden-import "pythoncom" `
    --hidden-import "pywintypes" `
    --hidden-import "fitz" `
    app.py

Write-Host ""
Write-Host "Build finished! Executable: dist\DocxFormatter\DocxFormatter.exe" -ForegroundColor Green
