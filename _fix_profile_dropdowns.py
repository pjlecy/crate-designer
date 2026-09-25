"""Restore lumber Profile dropdowns (=StockProfiles) on Rev R."""
from pathlib import Path

import win32com.client as win32

DST = Path(r"c:\Users\fp6016aa\Documents\crate designer\Lumber_Efficiency_Designer_Calculator_RevR.xlsm")
UI_SRC = Path(r"c:\Users\fp6016aa\Documents\crate designer\_review_vba\UIHelpers.bas")

XL_VALIDATE_LIST = 3
XL_VALID_ALERT_STOP = 1


def ensure_protect_unlocks_bom(cm) -> None:
    """Make ProtectDesignerSheet always unlock lumber/panel BOM inputs."""
    text = cm.Lines(1, cm.CountOfLines)
    needle = 'ws.Range("K2:K7").Locked = False'
    inject = (
        'ws.Range("K2:K7").Locked = False\r\n'
        '    ws.Range("B13:F42").Locked = False\r\n'
        '    ws.Range("O13:T42").Locked = False\r\n'
        '    ApplyBomProfileDropdowns ws'
    )
    if "ApplyBomProfileDropdowns" in text and 'ws.Range("B13:F42").Locked = False' in text:
        return
    if needle not in text:
        raise RuntimeError("ProtectDesignerSheet unlock block not found")
    # Replace only first occurrence inside ProtectDesignerSheet
    start = text.find("Public Sub ProtectDesignerSheet")
    if start < 0:
        raise RuntimeError("ProtectDesignerSheet missing")
    end = text.find("End Sub", start)
    block = text[start:end]
    if 'ws.Range("B13:F42").Locked = False' not in block:
        block2 = block.replace(needle, inject, 1)
        # rewrite whole module is safer via delete+add for the sub only
        # Find line numbers
        lines = text.splitlines()
        sub_start = None
        sub_end = None
        for i, line in enumerate(lines, start=1):
            if line.startswith("Public Sub ProtectDesignerSheet"):
                sub_start = i
            elif sub_start and line.strip() == "End Sub" and sub_end is None:
                # first End Sub after start — but ShadePooledRows also has End Sub;
                # ProtectDesignerSheet is short; take first End Sub
                sub_end = i
                break
        if not sub_start or not sub_end:
            raise RuntimeError("could not bound ProtectDesignerSheet")
        new_sub = (
            "Public Sub ProtectDesignerSheet(Optional ByVal ws As Worksheet)\r\n"
            "    On Error Resume Next\r\n"
            '    If ws Is Nothing Then Set ws = ThisWorkbook.Worksheets("Designer Calculator")\r\n'
            '    ws.Range("K2:K7").Locked = False\r\n'
            '    ws.Range("M2:M6").Locked = False\r\n'
            '    ws.Range("B13:F42").Locked = False\r\n'
            '    ws.Range("O13:T42").Locked = False\r\n'
            '    ws.Range("D3").Locked = False\r\n'
            '    ws.Range("M7").Locked = True\r\n'
            '    If Val(ws.Range("K3").Value & "") > 0 Then\r\n'
            '        ws.Range("N4:N5").Locked = False\r\n'
            "    Else\r\n"
            '        ws.Range("N4:N5").Locked = True\r\n'
            "    End If\r\n"
            "    ApplyBomProfileDropdowns ws\r\n"
            '    ws.Protect Password:="", DrawingObjects:=False, Contents:=True, Scenarios:=True\r\n'
            "    On Error GoTo 0\r\n"
            "End Sub\r\n"
        )
        cm.DeleteLines(sub_start, sub_end - sub_start + 1)
        cm.InsertLines(sub_start, new_sub)


def ensure_apply_dropdowns_proc(cm) -> None:
    text = cm.Lines(1, cm.CountOfLines)
    if "Public Sub ApplyBomProfileDropdowns" in text:
        return
    proc = """
Public Sub ApplyBomProfileDropdowns(Optional ByVal ws As Worksheet)
    Dim rng As Range
    On Error Resume Next
    If ws Is Nothing Then Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    Set rng = ws.Range("C13:C42")
    rng.Validation.Delete
    rng.Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:="=StockProfiles"
    rng.Validation.IgnoreBlank = True
    rng.Validation.InCellDropdown = True
    rng.Validation.ErrorTitle = "Profile"
    rng.Validation.ErrorMessage = "Pick a lumber profile from the list (Stock Lumber), or clear the cell."
    rng.Validation.ShowError = True
    On Error GoTo 0
End Sub
"""
    cm.AddFromString(proc)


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
        ws = wb.Worksheets("Designer Calculator")
        try:
            ws.Unprotect("")
        except Exception:
            pass

        # Confirm named range exists
        names = [n.Name for n in wb.Names]
        if "StockProfiles" not in names:
            raise RuntimeError("StockProfiles named range missing")

        rng = ws.Range("C13:C42")
        try:
            rng.Validation.Delete()
        except Exception:
            pass
        rng.Validation.Add(
            Type=XL_VALIDATE_LIST,
            AlertStyle=XL_VALID_ALERT_STOP,
            Operator=1,
            Formula1="=StockProfiles",
        )
        rng.Validation.IgnoreBlank = True
        rng.Validation.InCellDropdown = True
        try:
            rng.Validation.ErrorTitle = "Profile"
            rng.Validation.ErrorMessage = (
                "Pick a lumber profile from the list (Stock Lumber), or clear the cell."
            )
            rng.Validation.ShowError = True
        except Exception:
            pass
        print("DV applied to C13:C42 =StockProfiles")

        # Keep BOM editable
        ws.Range("B13:F42").Locked = False
        ws.Range("O13:T42").Locked = False

        # VBA helpers so Generate/Protect re-applies dropdowns
        cm = wb.VBProject.VBComponents("UIHelpers").CodeModule
        ensure_apply_dropdowns_proc(cm)
        ensure_protect_unlocks_bom(cm)
        print("VBA ApplyBomProfileDropdowns + ProtectDesignerSheet updated")

        # Sync review copy Protect + new sub into _review_vba for consistency
        # (optional — write from workbook)
        full = cm.Lines(1, cm.CountOfLines)
        UI_SRC.write_text(full.replace("\r\n", "\n"), encoding="utf-8")

        # Re-protect
        excel.Run("ProtectDesignerSheet")
        # Verify
        f = ws.Range("C13").Validation.Formula1
        print("verify C13", f, "dropdown", ws.Range("C13").Validation.InCellDropdown)
        print("verify C42", ws.Range("C42").Validation.Formula1)
        wb.Save()
        print("Saved", DST.name)
    finally:
        wb.Close(True)
        excel.Quit()


if __name__ == "__main__":
    main()
