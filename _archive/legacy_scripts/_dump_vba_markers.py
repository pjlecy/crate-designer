"""Dump live VBA markers from Rev R to see what is actually injected."""
from pathlib import Path
import win32com.client as win32

ROOT = Path(__file__).resolve().parents[2]
DST = ROOT / "_archive" / "old_revs" / "Lumber_Efficiency_Designer_Calculator_RevR.xlsm"

excel = win32.DispatchEx("Excel.Application")
excel.Visible = False
excel.DisplayAlerts = False
try:
    excel.AutomationSecurity = 1
except Exception:
    pass

wb = excel.Workbooks.Open(str(DST.resolve()))
try:
    vb = wb.VBProject
    for name in ("UIHelpers", "SWExport", "CrateLayout"):
        cm = vb.VBComponents(name).CodeModule
        text = cm.Lines(1, cm.CountOfLines)
        markers = [
            "needDiags",
            "SHEATHED",
            "PanelWall",
            "hasWalls",
            "InferStyleFromExport",
            "If Not hasWalls Then",
            'If Len(wallMat) = 0 Then wallMat = "Plywood',
            "WriteSWExportPlacement L, W, H",
        ]
        print(f"=== {name} lines={cm.CountOfLines} ===")
        for m in markers:
            print(f"  {m!r}: {text.count(m)}")
        # show N4 wall read and WriteSW call snippet
        if name == "UIHelpers":
            for needle in ["wallMat = Trim", "WriteSWExportPlacement", "needDiags"]:
                i = text.find(needle)
                if i >= 0:
                    print("---", needle, "---")
                    print(text[i : i + 200].replace("\r", ""))
        if name == "SWExport":
            i = text.find("Optional ByVal hasWalls")
            print("hasWalls optional:", i >= 0)
            i = text.find("PanelWall")
            if i >= 0:
                print(text[i : i + 180].replace("\r", ""))
finally:
    wb.Close(False)
    excel.Quit()
