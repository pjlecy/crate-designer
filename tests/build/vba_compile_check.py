"""Compile the VBA master modules inside a TEMP copy of the workbook and report the first compile error
(dialog text, module, line) instead of hanging on the modal dialog. Never touches the real workbook.
Usage: python vba_compile_check.py <RevS.xlsm> [macro-to-run]"""
from __future__ import annotations

import shutil
import sys
import tempfile
import threading
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))
from xl_safe import ROOT, excel_app, excel_pid, set_module_code  # noqa: E402

VBA = ROOT / "vba"
MODULES = [(m.stem, m.name) for m in sorted(VBA.iterdir()) if m.suffix.lower() in (".bas", ".cls")]


def dialog_watch(pid: int, stop: threading.Event, found: list) -> None:
    import win32con
    import win32gui
    import win32process

    def texts(h):
        out = []
        win32gui.EnumChildWindows(h, lambda c, _: out.append(win32gui.GetWindowText(c)) or True, None)
        return out

    while not stop.is_set():
        def cb(h, _):
            if win32gui.GetClassName(h) == "#32770" and win32gui.IsWindowVisible(h):
                if win32process.GetWindowThreadProcessId(h)[1] == pid:
                    found.append((win32gui.GetWindowText(h), [t for t in texts(h) if t]))
                    win32gui.PostMessage(h, win32con.WM_CLOSE, 0, 0)
            return True
        try:
            win32gui.EnumWindows(cb, None)
        except Exception:
            pass
        time.sleep(0.5)


def main() -> None:
    src = Path(sys.argv[1]).resolve()
    macro = sys.argv[2] if len(sys.argv) > 2 else ""
    tmp = Path(tempfile.mkdtemp()) / src.name
    shutil.copy2(src, tmp)
    with excel_app(need_vbom=True) as xl:
        wb = xl.Workbooks.Open(str(tmp), UpdateLinks=0)
        try:
            for name, fn in MODULES:
                set_module_code(wb, name, (VBA / fn).read_text(encoding="utf-8"))
            stop, found = threading.Event(), []
            t = threading.Thread(target=dialog_watch, args=(excel_pid(xl), stop, found), daemon=True)
            t.start()
            try:
                ctl = xl.VBE.CommandBars.FindControl(1, 578)
                ctl.Execute()
                time.sleep(1.5)
                for spec in filter(None, macro.split(",")):
                    name, _, arg = spec.partition(":")
                    args = [] if not arg else [arg == "True" if arg in ("True", "False") else arg]
                    try:
                        print("run:", name, xl.Run(name, *args))
                    except Exception as e:
                        print("run error:", name, e)
                if macro:
                    ws = wb.Worksheets("Designer Calculator")
                    print("T10:", ws.Range("T10").Value)
                    print("P7:", ws.Range("P7").Value, "| E6:", ws.Range("E6").Value, "| P10:", ws.Range("P10").Value)
                    for r in range(13, 43):
                        if ws.Cells(r, 2).Value:
                            print("  L", r, [ws.Cells(r, c).Value for c in range(2, 7)], ws.Cells(r, 7).Value, ws.Cells(r, 9).Value)
                    for r in range(13, 43):
                        if ws.Cells(r, 15).Value:
                            print("  P", r, [ws.Cells(r, c).Value for c in range(15, 21)])
                    for r in range(27, 33):
                        if ws.Cells(r, 30).Value:
                            print("  H", r, ws.Cells(r, 30).Value, ws.Cells(r, 32).Value, ws.Cells(r, 33).Value)
            finally:
                time.sleep(1.0)
                stop.set()
            for title, txt in found:
                print("DIALOG:", title, txt)
            try:
                pane = xl.VBE.ActiveCodePane
                sel = pane.GetSelection()
                cm = pane.CodeModule
                line = sel[0]
                print("AT:", cm.Parent.Name, "line", line, ":", cm.Lines(line, 1).strip())
            except Exception as e:
                print("no active pane:", e)
            if not found:
                print("COMPILE OK")
        finally:
            wb.Close(False)
    print("temp copy left in place:", tmp)


if __name__ == "__main__":
    main()
