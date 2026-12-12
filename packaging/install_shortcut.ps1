param(
    [string]$SourceDir = "",
    [string]$InstallDir = "$env:LOCALAPPDATA\CrateDesigner"
)

$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $PSScriptRoot

if (-not $SourceDir) {
    $candidates = @()
    foreach ($cand in @("dist\CrateDesigner", "dist_fc\CrateDesigner", "dist_xp\CrateDesigner", "dist_latest\CrateDesigner")) {
        $p = Join-Path $Root $cand
        $exe = Join-Path $p "CrateDesigner.exe"
        if (Test-Path $exe) {
            $candidates += [pscustomobject]@{
                Dir = $p
                Stamp = (Get-Item $exe).LastWriteTimeUtc
            }
        }
    }
    if ($candidates.Count -gt 0) {
        $SourceDir = ($candidates | Sort-Object Stamp -Descending | Select-Object -First 1).Dir
    }
}

if (-not $SourceDir -or -not (Test-Path (Join-Path $SourceDir "CrateDesigner.exe"))) {
    throw "Could not find CrateDesigner.exe in $SourceDir. Run packaging\build_exe.ps1 first."
}

Write-Host "Installing Crate Designer Studio from $SourceDir -> $InstallDir"
$running = Get-Process -Name "CrateDesigner" -ErrorAction SilentlyContinue | Where-Object {
    try { $_.Path -and (Split-Path -Parent $_.Path) -eq $InstallDir } catch { $true }
}
if ($running) {
    $pids = ($running | Select-Object -ExpandProperty Id) -join ", "
    Write-Host "Cannot update installed app while Crate Designer Studio is running (PID: $pids). Please close the app window first and re-run install_shortcut.ps1." -ForegroundColor Yellow
    exit 2
}

New-Item -ItemType Directory -Force -Path $InstallDir | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $InstallDir "Jobs") | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $InstallDir "Exports") | Out-Null

# Replace executable and _internal bundle while preserving user Jobs/Exports/settings JSONs
Copy-Item -Path (Join-Path $SourceDir "CrateDesigner.exe") -Destination (Join-Path $InstallDir "CrateDesigner.exe") -Force
$internalSrc = Join-Path $SourceDir "_internal"
$internalDst = Join-Path $InstallDir "_internal"
if (Test-Path $internalSrc) {
    if (Test-Path $internalDst) {
        Remove-Item -Path $internalDst -Recurse -Force
    }
    Copy-Item -Path $internalSrc -Destination $internalDst -Recurse -Force
}

$exePath = Join-Path $InstallDir "CrateDesigner.exe"
$iconSrc = Join-Path $Root "crate_app\static\icon.ico"
$iconDst = Join-Path $InstallDir "icon.ico"
if (Test-Path $iconSrc) {
    Copy-Item -Path $iconSrc -Destination $iconDst -Force
    $iconLoc = "$iconDst,0"
} else {
    $iconLoc = "$exePath,0"
}
$wsh = New-Object -ComObject WScript.Shell

$desktopDir = [Environment]::GetFolderPath("Desktop")
$startMenuDir = Join-Path $env:APPDATA "Microsoft\Windows\Start Menu\Programs"
New-Item -ItemType Directory -Force -Path $startMenuDir | Out-Null

$targets = @(
    (Join-Path $desktopDir "Crate Designer Studio.lnk"),
    (Join-Path $startMenuDir "Crate Designer Studio.lnk")
)

foreach ($lnkPath in $targets) {
    $sc = $wsh.CreateShortcut($lnkPath)
    $sc.TargetPath = $exePath
    $sc.WorkingDirectory = $InstallDir
    $sc.IconLocation = $iconLoc
    $sc.Description = "Crate Designer Studio - Shipping Crate & Pallet Engineering"
    $sc.Save()
    Write-Host "Created shortcut: $lnkPath"
}

try {
    Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public static class ShellRefresh {
    [DllImport("shell32.dll")]
    public static extern void SHChangeNotify(int wEventId, uint uFlags, IntPtr dwItem1, IntPtr dwItem2);
}
"@ -ErrorAction SilentlyContinue
    [ShellRefresh]::SHChangeNotify(0x08000000, 0x0000, [IntPtr]::Zero, [IntPtr]::Zero)
} catch {
}

Write-Host "DONE"
