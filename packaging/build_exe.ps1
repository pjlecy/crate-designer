param(
    [switch]$OneFile,
    [string]$DistPath = "dist"
)

$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $PSScriptRoot
Set-Location $Root

Write-Host "1. Generating application icon..."
python packaging\make_icon.py
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

Write-Host "2. Building CrateDesigner executable via PyInstaller..."
if ($OneFile) {
    python -m PyInstaller --noconfirm --clean --onefile --noconsole `
        --distpath $DistPath `
        --name CrateDesigner `
        --icon crate_app\static\icon.ico `
        --add-data "crate_engine\data;crate_engine\data" `
        --add-data "crate_engine\cad\_freecad_worker.py;crate_engine\cad" `
        --add-data "crate_app\static;crate_app\static" `
        --hidden-import openpyxl `
        --hidden-import win32com.client `
        --hidden-import pythoncom `
        --hidden-import pywintypes `
        --collect-submodules fastapi `
        --collect-submodules starlette `
        --collect-submodules uvicorn `
        --collect-submodules webview `
        --collect-all rhino3dm `
        --exclude-module pygame `
        --exclude-module matplotlib `
        --exclude-module scipy `
        --exclude-module pytest `
        --exclude-module numpy `
        --exclude-module PIL `
        --exclude-module Pillow `
        --exclude-module cryptography `
        --exclude-module pandas `
        --exclude-module IPython `
        --exclude-module pydoc `
        --exclude-module unittest `
        crate_app\__main__.py
} else {
    python -m PyInstaller --noconfirm --clean --distpath $DistPath packaging\crate_designer.spec
}

if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
Write-Host "Build complete in $Root\$DistPath\"
