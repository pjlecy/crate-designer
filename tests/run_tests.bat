@echo off
rem Crate Designer regression tests: opens a temporary copy of the Rev T workbook,
rem runs every case in tests\cases.csv (house-style hand calculations in its # rows)
rem and writes tests\results\<timestamp>.md.
rem Needs Windows, desktop Excel (Microsoft 365 / 2024) and Python 3 with pywin32.
setlocal
cd /d "%~dp0.."
set PY=
rem Try every python.exe on PATH (via where, which tolerates a malformed PATH) until one has pywin32.
for /f "delims=" %%P in ('where python 2^>nul') do (
    if not defined PY "%%P" -c "import win32com.client" >nul 2>nul && set PY="%%P"
)
if not defined PY py -3 -c "import win32com.client" >nul 2>nul && set PY=py -3
if not defined PY (
    echo Python 3 with pywin32 not found. Install Python 3, then run: python -m pip install pywin32
    if not defined NOPAUSE pause
    exit /b 2
)
%PY% tests\build\make_sw_excel_module.py check
if errorlevel 1 (
    echo SWDirectBuild.bas is out of date - run: python tests\build\make_sw_excel_module.py
    if not defined NOPAUSE pause
    exit /b 1
)
%PY% tests\run_crate_tests.py %*
set RC=%ERRORLEVEL%
if "%RC%"=="0" (echo ALL PASS) else (echo SOME TESTS FAILED - see the newest file in tests\results)
if not defined NOPAUSE pause
exit /b %RC%
