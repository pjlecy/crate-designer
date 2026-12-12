@echo off
setlocal
cd /d "%~dp0"
where pythonw >nul 2>&1
if %ERRORLEVEL% EQU 0 (
    start "" pythonw -m crate_app --desktop
) else (
    python -m crate_app --desktop
)
