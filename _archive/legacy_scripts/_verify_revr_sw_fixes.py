"""Verify Rev R SW fixes after inject."""
from pathlib import Path

import win32com.client as win32

ROOT = Path(__file__).resolve().parents[2]
DST = ROOT / "_archive" / "old_revs" / "Lumber_Efficiency_Designer_Calculator_RevR.xlsm"


def main() -> None:
    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        excel.AutomationSecurity = 1
    except Exception:
        pass

    wb = excel.Workbooks.Open(str(DST.resolve()))
    try:
        vp = wb.VBProject
        sw = vp.VBComponents("SWExport").CodeModule
        ui = vp.VBComponents("UIHelpers").CodeModule
        swtxt = sw.Lines(1, sw.CountOfLines)
        uitxt = ui.Lines(1, ui.CountOfLines)

        checks = [
            ("HideSWExportSheet" in swtxt, "SWExport has HideSWExportSheet"),
            ("WriteRootPointers" in swtxt, "SWExport has WriteRootPointers"),
            ('Array("main"' in uitxt or "Array(\"main\"" in uitxt, "UIHelpers tries main"),
            ("RunMacro2" in uitxt, "UIHelpers RunMacro2"),
            ("HideSWExportSheet" in uitxt, "UIHelpers Finish hides SW Export"),
        ]
        for ok, name in checks:
            print(("OK" if ok else "FAIL"), name)

        ws = wb.Worksheets("Designer Calculator")
        try:
            ws.Unprotect("")
        except Exception:
            pass
        ws.Range("AI2").Value = "SILENT"
        for addr, val in (("K2", 48), ("M2", 40), ("K3", 0), ("M3", 0)):
            try:
                ws.Range(addr).Value = val
            except Exception:
                pass

        try:
            excel.Run("GenerateCrateFromSize")
            print("Generate ran")
        except Exception as ex:
            print("Generate fail:", ex)

        try:
            n = excel.Run("SWExportMemberCount")
            print("members", n)
        except Exception as ex:
            print("count fail:", ex)

        try:
            sh = wb.Worksheets("SW Export")
            print("SW Export Visible=", sh.Visible, "(0=hidden, -1=visible)")
        except Exception as ex:
            print("no SW Export:", ex)

        print("exports root:", (ROOT / "Exports" / "crate_root.txt").read_text(encoding="utf-8").strip())
        macro_root = ROOT / "sw_macros" / "crate_root.txt"
        print("macros root:", macro_root.read_text(encoding="utf-8").strip() if macro_root.exists() else "MISSING")
        print("csv exists:", (ROOT / "Exports" / "sw_placement.csv").exists())
    finally:
        wb.Close(False)
        excel.Quit()


if __name__ == "__main__":
    main()
