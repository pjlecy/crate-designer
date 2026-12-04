"""Inspect UIHelpers around crate BOM; compile-test Generate with Visible."""
from pathlib import Path

import win32com.client as win32

ROOT = Path(__file__).resolve().parents[2]
DST = ROOT / "_archive" / "old_revs" / "Lumber_Efficiency_Designer_Calculator_RevR.xlsm"


def main() -> None:
    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = True
    excel.DisplayAlerts = False
    try:
        excel.AutomationSecurity = 1
    except Exception:
        pass

    wb = excel.Workbooks.Open(str(DST.resolve()))
    cm = wb.VBProject.VBComponents("UIHelpers").CodeModule
    text = cm.Lines(1, cm.CountOfLines)
    idx = text.find("Bottom header")
    if idx < 0:
        idx = text.find("Bottom end")
    print(text[idx - 200 : idx + 900])

    # Move Dim to top of Generate if present mid-block
    if "If Not palletOnly Then" in text and "Dim postInset As Double" in text:
        # ensure dims are at procedure top
        pass

    ws = wb.Worksheets("Designer Calculator")
    try:
        ws.Unprotect("")
    except Exception:
        pass
    ws.Range("AI2").Value = "SILENT"
    print("AI2", ws.Range("AI2").Value)

    # Try compile by accessing VBProject
    try:
        excel.VBE.CommandBars.FindControl(ID=578).Execute()  # may fail
    except Exception as ex:
        print("compile click skip", ex)

    print("calling Generate...")
    try:
        excel.Run("GenerateCrateFromSize")
        print("OK")
    except Exception as ex:
        print("Generate error:", ex)

    wb.Close(False)
    excel.Quit()


if __name__ == "__main__":
    main()
