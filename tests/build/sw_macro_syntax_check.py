"""Compile sw_macros/ExportCrateWeldment.bas in a new, never-saved Excel workbook: a VBA syntax / declaration
check only. SolidWorks is not started; Application.SldWorks (which Excel does not have) is compiled as Nothing.
Usage: python sw_macro_syntax_check.py [macro.bas]"""
from __future__ import annotations

import sys
import threading
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))
from vba_compile_check import dialog_watch  # noqa: E402
from xl_safe import ROOT, excel_app, excel_pid, set_module_code  # noqa: E402


def main() -> int:
    src = Path(sys.argv[1]) if len(sys.argv) > 1 else ROOT / "sw_macros" / "ExportCrateWeldment.bas"
    code = src.read_text(encoding="utf-8-sig").replace("Application.SldWorks", "Nothing")
    with excel_app(need_vbom=True) as xl:
        wb = xl.Workbooks.Add()
        try:
            set_module_code(wb, src.stem, code)
            stop, found = threading.Event(), []
            t = threading.Thread(target=dialog_watch, args=(excel_pid(xl), stop, found), daemon=True)
            t.start()
            try:
                xl.VBE.CommandBars.FindControl(1, 578).Execute()
                time.sleep(2.0)
            finally:
                stop.set()
            for title, txt in found:
                print("DIALOG:", title, txt)
            if found:
                try:
                    pane = xl.VBE.ActiveCodePane
                    line = pane.GetSelection()[0]
                    print("AT line", line, ":", pane.CodeModule.Lines(line, 1).strip())
                except Exception as e:
                    print("no active pane:", e)
                return 1
            print("COMPILE OK:", src.name)
            return 0
        finally:
            wb.Close(False)


if __name__ == "__main__":
    sys.exit(main())
