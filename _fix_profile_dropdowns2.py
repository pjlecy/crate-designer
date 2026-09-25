"""Fix ApplyBomProfileDropdowns and restore Profile DV on Rev R."""
from pathlib import Path

import win32com.client as win32

DST = Path(r"c:\Users\fp6016aa\Documents\crate designer\Lumber_Efficiency_Designer_Calculator_RevR.xlsm")
UI_SRC = Path(r"c:\Users\fp6016aa\Documents\crate designer\_review_vba\UIHelpers.bas")

NEW_SUB = r'''Public Sub ApplyBomProfileDropdowns(Optional ByVal ws As Worksheet)
    Dim rng As Range
    Dim ok As Boolean
    If ws Is Nothing Then Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    Set rng = ws.Range("C13:C42")

    On Error Resume Next
    rng.Validation.Delete
    Err.Clear
    ' Type 3 = xlValidateList, AlertStyle 1 = xlValidAlertStop (omit Operator for lists)
    rng.Validation.Add Type:=3, AlertStyle:=1, Formula1:="=StockProfiles"
    ok = (Err.Number = 0)
    Err.Clear
    If Not ok Then
        rng.Validation.Add Type:=3, AlertStyle:=1, Formula1:="1x2,1x3,1x4,1x6,1x8,1x10,1x12,2x2,2x3,2x4,2x6,2x8,2x10,2x12,4x4,4x6"
        ok = (Err.Number = 0)
        Err.Clear
    End If
    If ok Then
        rng.Validation.IgnoreBlank = True
        rng.Validation.InCellDropdown = True
        rng.Validation.ShowError = False
    End If
    On Error GoTo 0
End Sub
'''


def replace_sub(cm, name: str, new_code: str) -> None:
    text = cm.Lines(1, cm.CountOfLines)
    start = end = None
    for i, line in enumerate(text.splitlines(), start=1):
        if line.startswith(f"Public Sub {name}") or line.startswith(f"Private Sub {name}"):
            start = i
        elif start is not None and end is None and line.strip() == "End Sub":
            end = i
            break
    if start is None or end is None:
        raise RuntimeError(f"sub {name} not found")
    cm.DeleteLines(start, end - start + 1)
    cm.InsertLines(start, new_code)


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
        cm = wb.VBProject.VBComponents("UIHelpers").CodeModule
        replace_sub(cm, "ApplyBomProfileDropdowns", NEW_SUB)
        print("VBA sub replaced")

        ws = wb.Worksheets("Designer Calculator")
        try:
            ws.Unprotect("")
        except Exception:
            pass

        # Apply via macro (same path as Protect)
        excel.Run("ApplyBomProfileDropdowns")
        print(
            "after ApplyBom:",
            ws.Range("C13").Validation.Formula1,
            "dropdown",
            ws.Range("C13").Validation.InCellDropdown,
        )

        excel.Run("ProtectDesignerSheet")
        try:
            ws.Unprotect("")
        except Exception:
            pass
        print(
            "after Protect:",
            ws.Range("C13").Validation.Formula1,
            "dropdown",
            ws.Range("C13").Validation.InCellDropdown,
        )
        print("C42:", ws.Range("C42").Validation.Formula1)

        excel.Run("ProtectDesignerSheet")
        UI_SRC.write_text(cm.Lines(1, cm.CountOfLines).replace("\r\n", "\n"), encoding="utf-8")
        wb.Save()
        print("Saved", DST.name)
    finally:
        wb.Close(True)
        excel.Quit()


if __name__ == "__main__":
    main()
