"""Safe Excel COM helpers shared by the build scripts and the test harness.

Rules enforced here:
- A timestamped backup is written before a workbook is opened for editing.
- The workbook is saved only when the caller's block finishes without error;
  on any exception it is closed with SaveChanges=False.
- HKCU AccessVBOM / VBAWarnings are never written. Scripts that need the VBA project
  (``need_vbom``) only check that AccessVBOM is already 1 and stop otherwise; the values
  are snapshotted and compared again at the end so any outside change is reported.
- RevR, RevS and RevT are refused as edit targets.
"""
from __future__ import annotations

import contextlib
import shutil
import time
import winreg
from datetime import datetime
from pathlib import Path

import pythoncom
import win32com.client as win32

ROOT = Path(__file__).resolve().parent.parent
PROTECTED = {"lumber_efficiency_designer_calculator_revr.xlsm", "lumber_efficiency_designer_calculator_revs.xlsm",
             "lumber_efficiency_designer_calculator_revt.xlsm", "lumber_efficiency_designer_calculator_revu.xlsm",
             "lumber_efficiency_designer_calculator_revv.xlsm",
             "lumber_efficiency_designer_calculator_revw.xlsm",
             "lumber_efficiency_designer_calculator_revx.xlsm",
             "lumber_efficiency_designer_calculator_revy.xlsm",
             "lumber_efficiency_designer_calculator_revz.xlsm",
             "lumber_efficiency_designer_calculator_revaa.xlsm",
             "lumber_efficiency_designer_calculator_revab.xlsm",
             "lumber_efficiency_designer_calculator_revac.xlsm",
             "lumber_efficiency_designer_calculator_revad.xlsm",
             "lumber_efficiency_designer_calculator_revae.xlsm"}
SEC_KEYS = [rf"Software\Microsoft\Office\{v}\Excel\Security" for v in ("16.0", "15.0")]
_MISSING = object()


def _read_reg(path: str, name: str):
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path, 0, winreg.KEY_READ) as k:
            return winreg.QueryValueEx(k, name)[0]
    except OSError:
        return _MISSING


def snapshot_security() -> dict:
    return {(p, n): _read_reg(p, n) for p in SEC_KEYS for n in ("AccessVBOM", "VBAWarnings")}


def check_security_unchanged(snap: dict) -> None:
    changed = [f"{p}\\{n}" for (p, n), v in snap.items() if _read_reg(p, n) != v]
    if changed:
        print("WARNING: Excel security values changed during the run (not by this script): " + ", ".join(changed))


def require_vbom() -> None:
    if _read_reg(SEC_KEYS[0], "AccessVBOM") != 1:
        raise SystemExit("Trust access to the VBA project object model is off (AccessVBOM is not 1). "
                         "This script does not change it; turn it on in Excel's Trust Center first.")


def backup(path: Path, tag: str = "bak") -> Path:
    bdir = ROOT / "_archive" / "backups"
    bdir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    dst = bdir / f"{path.stem}_{tag}_{stamp}{path.suffix}"
    shutil.copy2(path, dst)
    return dst


def check_target(path: Path) -> Path:
    path = Path(path).resolve()
    if path.name.lower() in PROTECTED:
        raise SystemExit(f"Refusing to edit protected file {path.name}")
    if not path.exists():
        raise SystemExit(f"Not found: {path}")
    return path


@contextlib.contextmanager
def excel_app(need_vbom: bool = False, visible: bool = False):
    snap = snapshot_security()
    pythoncom.CoInitialize()
    xl = None
    try:
        if need_vbom:
            require_vbom()
        xl = win32.DispatchEx("Excel.Application")
        xl.Visible = visible
        xl.DisplayAlerts = False
        xl.ScreenUpdating = visible
        xl.AutomationSecurity = 1  # macros enabled for this automation session only
        yield xl
    finally:
        try:
            if xl is not None:
                for i in range(xl.Workbooks.Count, 0, -1):
                    try:
                        xl.Workbooks(i).Close(False)
                    except Exception:
                        pass
                xl.Quit()
        except Exception:
            pass
        xl = None
        check_security_unchanged(snap)
        pythoncom.CoUninitialize()


@contextlib.contextmanager
def edit_workbook(path, need_vbom: bool = True, tag: str = "bak"):
    """Open ``path`` for editing; Save only if the with-block succeeds."""
    path = check_target(Path(path))
    bk = backup(path, tag)
    print(f"backup: {bk.name}")
    with excel_app(need_vbom=need_vbom) as xl:
        wb = xl.Workbooks.Open(str(path), UpdateLinks=0)
        try:
            yield xl, wb
        except BaseException:
            wb.Close(False)
            print("FAILED: closed without saving")
            raise
        wb.Save()
        wb.Close(False)
        print(f"saved: {path.name}")


@contextlib.contextmanager
def open_readonly(path, need_vbom: bool = False):
    path = Path(path).resolve()
    with excel_app(need_vbom=need_vbom) as xl:
        wb = xl.Workbooks.Open(str(path), ReadOnly=True, UpdateLinks=0)
        try:
            yield xl, wb
        finally:
            wb.Close(False)


def module_code(wb, name: str) -> str:
    cm = wb.VBProject.VBComponents(name).CodeModule
    n = cm.CountOfLines
    return cm.Lines(1, n) if n else ""


def set_module_code(wb, name: str, code: str) -> None:
    """Replace a standard module's body (Attribute lines stripped)."""
    lines = [ln for ln in code.replace("\r\n", "\n").split("\n") if not ln.startswith("Attribute VB_")]
    body = "\r\n".join(lines).strip("\r\n") + "\r\n"
    comps = wb.VBProject.VBComponents
    try:
        comp = comps(name)
    except Exception:
        comp = comps.Add(1)
        comp.Name = name
    cm = comp.CodeModule
    if cm.CountOfLines:
        cm.DeleteLines(1, cm.CountOfLines)
    cm.AddFromString(body)
    got = cm.Lines(1, cm.CountOfLines) if cm.CountOfLines else ""
    # The VBE re-cases identifiers project-wide and trims trailing blanks, so compare loosely.
    norm = lambda s: [ln.rstrip().lower() for ln in s.replace("\r\n", "\n").strip().split("\n")]
    a, b = norm(body), norm(got)
    if a != b:
        for i, (x, y) in enumerate(zip(a, b)):
            if x != y:
                raise RuntimeError(f"module {name} did not round-trip at line {i + 1}:\n  sent: {x}\n  got:  {y}")
        raise RuntimeError(f"module {name} did not round-trip: {len(a)} lines sent, {len(b)} back")


def export_modules(wb, out_dir: Path) -> list[Path]:
    out_dir.mkdir(parents=True, exist_ok=True)
    out = []
    for i in range(1, wb.VBProject.VBComponents.Count + 1):
        c = wb.VBProject.VBComponents(i)
        cm = c.CodeModule
        text = cm.Lines(1, cm.CountOfLines) if cm.CountOfLines else ""
        ext = {1: ".bas", 2: ".cls", 3: ".frm"}.get(c.Type, ".cls")
        p = out_dir / f"{c.Name}{ext}"
        p.write_text(text.replace("\r\n", "\n"), encoding="utf-8")
        out.append(p)
    return out


def wait(sec: float) -> None:
    time.sleep(sec)


def excel_pid(xl) -> int:
    import win32process
    return win32process.GetWindowThreadProcessId(xl.Hwnd)[1]


def run_macro(xl, name: str, *args, timeout: float = 180):
    """xl.Run with a watchdog: a modal VBA dialog (compile error, MsgBox) would
    otherwise block forever; if it exceeds ``timeout`` seconds, raise TimeoutError
    when the call eventually returns (Excel is not killed)."""
    import threading
    done = threading.Event()
    timed_out = []

    def dog():
        if not done.wait(timeout):
            timed_out.append(True)

    t = threading.Thread(target=dog, daemon=True)
    t.start()
    try:
        result = xl.Run(name, *args)
    except Exception as e:
        done.set()
        if timed_out:
            raise TimeoutError(f"macro {name} hung >{timeout}s (modal dialog?)") from e
        raise
    done.set()
    if timed_out:
        raise TimeoutError(f"macro {name} hung >{timeout}s (modal dialog?)")
    return result
