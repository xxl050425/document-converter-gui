$ErrorActionPreference = "Stop"

$root = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location -LiteralPath $root

$env:PYINSTALLER_CONFIG_DIR = Join-Path $root "_pyinstaller_cache"
$distDir = Join-Path $root "release"
$buildDir = Join-Path $root "build"
$specFile = Join-Path $root "DocumentConverter.spec"

if (-not (Test-Path -LiteralPath $env:PYINSTALLER_CONFIG_DIR)) {
    New-Item -ItemType Directory -Path $env:PYINSTALLER_CONFIG_DIR | Out-Null
}

if (Test-Path -LiteralPath $distDir) {
    Remove-Item -LiteralPath $distDir -Recurse -Force
}

pyinstaller `
  --noconfirm `
  --clean `
  --windowed `
  --name "DocumentConverter" `
  --icon "document_converter.ico" `
  --distpath $distDir `
  --workpath $buildDir `
  --specpath $root `
  --hidden-import pythoncom `
  --hidden-import pywintypes `
  --hidden-import win32com `
  --hidden-import win32com.client `
  --add-data "document_converter.ico;." `
  --add-data "document_converter.png;." `
  --add-data "ui_theme.json;." `
  app.py

$launcherPath = Join-Path $root "launch_document_converter.bat"
$launcherContent = @"
@echo off
setlocal
cd /d "%~dp0"
start "" "%~dp0release\DocumentConverter\DocumentConverter.exe"
"@
[System.IO.File]::WriteAllText($launcherPath, $launcherContent, [System.Text.Encoding]::ASCII)

Write-Host ""
Write-Host "Build completed:"
Get-ChildItem -LiteralPath $distDir -Force | Select-Object Name,Length,LastWriteTime
