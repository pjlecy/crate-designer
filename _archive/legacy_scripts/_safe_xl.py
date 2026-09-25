"""Safety wrapper for the legacy _inject_* / _fix_* / _patch_* workbook scripts.

- The target workbook is a required command-line argument (no hardcoded Rev).
- RevR is always refused. RevS (the current build) is refused unless --force,
  because these scripts carry older VBA and would revert later fixes.
- A timestamped backup is written before the workbook is opened.
- The workbook is saved only if the whole edit block succeeds; otherwise Close(False).
- HKCU Excel\\Security AccessVBOM / VBAWarnings are read first and restored in finally.
"""
from __future__ import annotations

import argparse
import contextlib
import shutil
import time
import winreg
from datetime import datetime
from pathlib import Path

HERE = Path(__file__).resolve().parent
PROTECTED = {"lumber_efficiency_designer_calculator_revr.xlsm"}
CURRENT = {"lumber_efficiency_designer_calculator_revs.xlsm"}
_KEYS = [rf"Software\Microsoft\Office\{v}\Excel\Security" for v in ("16.0", "15.0", "14.0")]
_NAMES = ("AccessVBOM", "VBAWarnings")
_MISSING = object()


def _get(path, name):
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path, 0, winreg.KEY_READ) as k:
            return winreg.QueryValueEx(k, name)[0]
    except OSError:
        return _MISSING


def _set(path, name, value):
    try:
        with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, path, 0, winreg.KEY_SET_VALUE) as k:
            if value is _MISSING:
                with contextlib.suppress(OSError):
                    winreg.DeleteValue(k, name)
            else:
                winreg.SetValueEx(k, name, 0, winreg.REG_DWORD, int(value))
    except OSError:
        pass


def target_path(description: str | None = None) -> Path:
    ap = argparse.ArgumentParser(description=description)
    ap.add_argument("target", help="workbook to operate on (.xlsm)")
    ap.add_argument("--force", action="store_true", help="allow the current RevS build as target")
    a = ap.parse_args()
    p = Path(a.target).resolve()
    if p.name.lower() in PROTECTED:
        raise SystemExit(f"Refusing: {p.name} is a protected release file.")
    if p.name.lower() in CURRENT and not a.force:
        raise SystemExit(f"Refusing: {p.name} is the current build; these legacy scripts would revert it. Use --force.")
    if not p.exists():
        raise SystemExit(f"Not found: {p}")
    return p


def backup(path: Path) -> Path:
    d = HERE / "_backups"
    d.mkdir(exist_ok=True)
    dst = d / f"{path.stem}_{datetime.now():%Y%m%d_%H%M%S}{path.suffix}"
    shutil.copy2(path, dst)
    print("backup:", dst)
    return dst


@contextlib.contextmanager
def _excel(need_vbom: bool):
    import pythoncom
    import win32com.client as win32
    snap = {(p, n): _get(p, n) for p in _KEYS for n in _NAMES}
    pythoncom.CoInitialize()
    excel = None
    try:
        if need_vbom:
            _set(_KEYS[0], "AccessVBOM", 1)
        excel = win32.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        with contextlib.suppress(Exception):
            excel.AutomationSecurity = 1  # session only, no registry change
        time.sleep(1)
        yield excel
    finally:
        if excel is not None:
            with contextlib.suppress(Exception):
                for i in range(excel.Workbooks.Count, 0, -1):
                    excel.Workbooks(i).Close(False)
            with contextlib.suppress(Exception):
                excel.Quit()
        for (p, n), v in snap.items():
            if _get(p, n) != v:
                _set(p, n, v)
        pythoncom.CoUninitialize()


@contextlib.contextmanager
def open_for_edit(path: Path, need_vbom: bool = True):
    """Yield (excel, wb). Saves only when the block completes without error."""
    backup(path)
    with _excel(need_vbom) as excel:
        wb = excel.Workbooks.Open(str(path))
        try:
            yield excel, wb
        except BaseException:
            wb.Close(False)
            print("FAILED - workbook closed without saving")
            raise
        wb.Save()
        wb.Close(False)
        print("Saved", path.name)


@contextlib.contextmanager
def open_readonly(path: Path, need_vbom: bool = False):
    with _excel(need_vbom) as excel:
        wb = excel.Workbooks.Open(str(path), ReadOnly=True)
        try:
            yield excel, wb
        finally:
            wb.Close(False)
