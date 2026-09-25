import sys
import time
from pathlib import Path
import win32com.client as w

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
DST = Path(r"c:\Users\fp6016aa\Documents\crate designer\Lumber_Efficiency_Designer_Calculator_RevP.xlsm")

# Stripped + nest + OD/gap + simple orient (no separate functions)
BODY = r'''
Public Sub GenerateCrateFromSize()
    Dim ws As Worksheet
    Dim prodL As Double, prodW As Double, prodH As Double, gap As Double
    Dim L As Double, W As Double, H As Double
    Dim wallMat As String, floorMat As String, lidMat As String
    Dim silent As Boolean
    Dim ans As VbMsgBoxResult
    Dim t As Double

    Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    On Error Resume Next
    ws.Unprotect Password:=""
    On Error GoTo 0

    prodL = Val(ws.Range("AE3").Value & "")
    prodW = Val(ws.Range("AE4").Value & "")
    prodH = Val(ws.Range("AE5").Value & "")
    gap = Val(ws.Range("AE6").Value & "")
    If gap < 0 Then gap = 0

    wallMat = Trim$(CStr(ws.Range("AE7").Value & ""))
    floorMat = Trim$(CStr(ws.Range("AE8").Value & ""))
    lidMat = Trim$(CStr(ws.Range("AE9").Value & ""))
    If Len(wallMat) = 0 Then wallMat = "Plywood 3/4"
    If Len(floorMat) = 0 Then floorMat = "OSB 23/32"
    If Len(lidMat) = 0 Then lidMat = "Plywood 1/2"

    silent = (Not Application.UserControl)
    If UCase$(Trim$(CStr(ws.Range("AI2").Value & ""))) = "SILENT" Then silent = True

    If prodL <= 0 Or prodW <= 0 Or prodH <= 0 Then
        If Not silent Then MsgBox "Enter product OD Length, Width, and Height (inches) in AE3:AE5.", vbExclamation, "Generate Crate"
        Exit Sub
    End If

    ' Clear opening = OD + gap on all sides
    L = prodL + 2 * gap
    W = prodW + 2 * gap
    H = prodH + 2 * gap

    ' Prefer longest axis as length for skids (simple efficiency heuristic)
    If W > L Then t = L: L = W: W = t
    If H > L Then t = L: L = H: H = t
    If H > W Then t = W: W = H: H = t

    ws.Range("AG6").Value = "-"
    ws.Range("AH6").Value = "Used clear " & Format(L, "0.##") & "x" & Format(W, "0.##") & "x" & Format(H, "0.##")

    If Not silent Then
        ans = MsgBox("Build crate for product OD " & Format(prodL, "0.##") & "x" & Format(prodW, "0.##") & "x" & Format(prodH, "0.##") & _
                     " with " & Format(gap, "0.##") & """ air gap each side?" & vbCrLf & vbCrLf & _
                     "Clear opening: " & Format(L, "0.##") & "x" & Format(W, "0.##") & "x" & Format(H, "0.##") & vbCrLf & vbCrLf & _
                     "This replaces the current lumber + panel BOM.", _
                     vbOKCancel + vbQuestion, "Generate Crate from OD")
        If ans <> vbOK Then Exit Sub
    End If

    Application.EnableEvents = False
    gNestRefreshing = True

    ws.Range("B13:F42").ClearContents
    ws.Range(ws.Cells(13, 15), ws.Cells(42, 17)).ClearContents
    ws.Range(ws.Cells(13, 18), ws.Cells(42, 20)).ClearContents

    ws.Range("B13").Value = "Skid 4x4": ws.Range("C13").Value = "4x4": ws.Range("D13").Value = L: ws.Range("E13").Value = 2
    ws.Range("B14").Value = "End skid 4x4": ws.Range("C14").Value = "4x4": ws.Range("D14").Value = W: ws.Range("E14").Value = 2
    ws.Range("B15").Value = "Bottom rail 2x4": ws.Range("C15").Value = "2x4": ws.Range("D15").Value = L: ws.Range("E15").Value = 2
    ws.Range("B16").Value = "Bottom stile 2x4": ws.Range("C16").Value = "2x4": ws.Range("D16").Value = W: ws.Range("E16").Value = 2
    ws.Range("B17").Value = "Top rail 2x4": ws.Range("C17").Value = "2x4": ws.Range("D17").Value = L: ws.Range("E17").Value = 2
    ws.Range("B18").Value = "Top stile 2x4": ws.Range("C18").Value = "2x4": ws.Range("D18").Value = W: ws.Range("E18").Value = 2
    ws.Range("B19").Value = "Corner post 2x4": ws.Range("C19").Value = "2x4": ws.Range("D19").Value = H: ws.Range("E19").Value = 4
    ws.Range("B20").Value = "Side cleat 1x4": ws.Range("C20").Value = "1x4": ws.Range("D20").Value = H: ws.Range("E20").Value = 4
    ws.Range("B21").Value = "End cleat 1x4": ws.Range("C21").Value = "1x4": ws.Range("D21").Value = W: ws.Range("E21").Value = 4
    ws.Range("B22").Value = "Lid brace 2x3": ws.Range("C22").Value = "2x3": ws.Range("D22").Value = W: ws.Range("E22").Value = 2
    ws.Range("B23").Value = "Floor board 1x6": ws.Range("C23").Value = "1x6": ws.Range("D23").Value = L: ws.Range("E23").Value = Application.Max(2, Int(W / 5.5))

    ws.Cells(13, 15).Value = "Left side wall": ws.Cells(13, 16).Value = wallMat: ws.Cells(13, 17).Value = L: ws.Cells(13, 18).Value = H: ws.Cells(13, 19).Value = 1
    ws.Cells(14, 15).Value = "Right side wall": ws.Cells(14, 16).Value = wallMat: ws.Cells(14, 17).Value = L: ws.Cells(14, 18).Value = H: ws.Cells(14, 19).Value = 1
    ws.Cells(15, 15).Value = "Front wall": ws.Cells(15, 16).Value = wallMat: ws.Cells(15, 17).Value = W: ws.Cells(15, 18).Value = H: ws.Cells(15, 19).Value = 1
    ws.Cells(16, 15).Value = "Back wall": ws.Cells(16, 16).Value = wallMat: ws.Cells(16, 17).Value = W: ws.Cells(16, 18).Value = H: ws.Cells(16, 19).Value = 1
    ws.Cells(17, 15).Value = "Lid panel": ws.Cells(17, 16).Value = lidMat: ws.Cells(17, 17).Value = L: ws.Cells(17, 18).Value = W: ws.Cells(17, 19).Value = 1
    ws.Cells(18, 15).Value = "Floor panel": ws.Cells(18, 16).Value = floorMat: ws.Cells(18, 17).Value = L: ws.Cells(18, 18).Value = W: ws.Cells(18, 19).Value = 1

    gNestRefreshing = False
    Application.EnableEvents = True
    Application.Calculate
    RefreshPanelNest
    On Error Resume Next
    ws.Range("AG6").Value = Val(ws.Cells(6, 20).Value & "")
    On Error GoTo 0
    ShowViewBoth
    On Error Resume Next
    ws.Range("N13").Select
    On Error GoTo 0

    If Not silent Then
        MsgBox "Crate generated from product OD." & vbCrLf & _
               "Clear opening " & Format(L, "0.##") & "x" & Format(W, "0.##") & "x" & Format(H, "0.##") & _
               " (gap " & Format(gap, "0.##") & """ each side)." & vbCrLf & _
               "Review yellow cells, Cut List, and Nest Map.", vbInformation, "Generate Crate"
    End If
End Sub
'''

INPUT = 252 + (245 << 8) + (228 << 16)
WHITE = 255 + (255 << 8) + (255 << 16)
MUTED = 100 + (116 << 8) + (139 << 16)
BANNER = 52 + (78 << 8) + (96 << 16)


def replace_generate(ui, body: str) -> None:
    start = shade = None
    for i in range(1, ui.CountOfLines + 1):
        line = ui.Lines(i, 1)
        if start is None and "Public Sub GenerateCrateFromSize" in line:
            start = i
        if start and line.startswith("Public Sub ShadePooledRows"):
            shade = i
            break
    end = shade - 1
    while end > start and ui.Lines(end, 1).strip() == "":
        end -= 1
    ui.DeleteLines(start, end - start + 1)
    # purge orphan helpers
    again = True
    while again:
        again = False
        for i in range(1, ui.CountOfLines + 1):
            line = ui.Lines(i, 1)
            if line.startswith("Public Function SheetsNeeded") or line.startswith("Private Function"):
                j = i
                while j <= ui.CountOfLines and "End Function" not in ui.Lines(j, 1):
                    j += 1
                ui.DeleteLines(i, j - i + 1)
                again = True
                break
    insert_at = start
    for i in range(1, ui.CountOfLines + 1):
        if ui.Lines(i, 1).startswith("Public Sub ShadePooledRows"):
            insert_at = i
            break
    block = body.strip().replace("\r\n", "\n").replace("\n", "\r\n") + "\r\n\r\n"
    ui.InsertLines(insert_at, block)


def redesign_ui(ws) -> None:
    ws.Range("AD1:AH9").UnMerge()
    ws.Range("AD1:AH9").ClearContents()
    ws.Range("AD1").Value = "PRODUCT OD -> GENERATE CRATE"
    ws.Range("AD1").Font.Bold = True
    ws.Range("AD1").Font.Color = WHITE
    ws.Range("AD1:AH1").Merge()
    ws.Range("AD1:AH1").Interior.Color = BANNER
    for r, lab, val in [
        (3, "Product Length OD (in)", 48),
        (4, "Product Width OD (in)", 36),
        (5, "Product Height OD (in)", 30),
        (6, "Air gap / side (in)", 1),
        (7, "Wall material", "Plywood 3/4"),
        (8, "Floor material", "OSB 23/32"),
        (9, "Lid material", "Plywood 1/2"),
    ]:
        ws.Cells(r, 30).Value = lab
        ws.Cells(r, 30).Font.Size = 9
        ws.Cells(r, 30).Font.Color = MUTED
        ws.Cells(r, 31).Value = val
        ws.Cells(r, 31).Interior.Color = INPUT
    ws.Range("AE6").NumberFormat = "0.00"
    for r in (3, 4, 5):
        ws.Cells(r, 31).NumberFormat = "0.00"
    ws.Range("AF3").Value = "Clear L"
    ws.Range("AF4").Value = "Clear W"
    ws.Range("AF5").Value = "Clear H"
    ws.Range("AF6").Value = "Est. sheets*"
    for r in range(3, 7):
        ws.Cells(r, 32).Font.Size = 8
        ws.Cells(r, 32).Font.Color = MUTED
    ws.Range("AG3").Formula = "=N(AE3)+2*N(AE6)"
    ws.Range("AG4").Formula = "=N(AE4)+2*N(AE6)"
    ws.Range("AG5").Formula = "=N(AE5)+2*N(AE6)"
    ws.Range("AG3:AG5").NumberFormat = "0.00"
    ws.Range("AG6").Value = "-"
    ws.Range("AH3").Value = "OD + 2x gap"
    ws.Range("AH3").Font.Size = 8
    ws.Range("AH3").Font.Color = MUTED
    ws.Range("AH6").Value = ""
    ws.Range("AI2").Value = ""
    if not ws.Range("AD10").MergeCells:
        ws.Range("AD10").Value = "NEST MAP (from last nest)"
        try:
            ws.Range("AD10:AH10").Merge()
        except Exception:
            pass
    ws.Range("AD2").Value = "Enter product outside dims + air gap, then Generate..."
    ws.Range("AD2").Font.Size = 8
    ws.Range("AD2").Font.Color = MUTED
    ws.Columns(30).ColumnWidth = 22
    ws.Columns(31).ColumnWidth = 14
    ws.Columns(32).ColumnWidth = 11
    ws.Columns(33).ColumnWidth = 10
    ws.Columns(34).ColumnWidth = 18
    ws.Range("E10").Value = (
        "Generate: product OD + air gap -> clear opening (OD+2x gap), oriented BOM + nest."
    )


def main() -> None:
    print("start", flush=True)
    xl = w.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    xl.AutomationSecurity = 1
    xl.Interactive = False
    wb = xl.Workbooks.Open(str(DST))
    ws = wb.Worksheets("Designer Calculator")
    ws.Unprotect("")
    redesign_ui(ws)
    ui = wb.VBProject.VBComponents("UIHelpers").CodeModule
    replace_generate(ui, BODY)
    wb.Save()
    print("saved", flush=True)
    ws.Range("AE3").Value = 48
    ws.Range("AE4").Value = 36
    ws.Range("AE5").Value = 30
    ws.Range("AE6").Value = 1
    print("UserControl", xl.UserControl, "Interactive", xl.Interactive, flush=True)
    t0 = time.time()
    xl.Run("GenerateCrateFromSize")
    print("done", round(time.time() - t0, 3), flush=True)
    print("clear formulas", ws.Range("AG3").Text, ws.Range("AG4").Text, ws.Range("AG5").Text, flush=True)
    print("used", ws.Range("AH6").Text, flush=True)
    print(
        "BOM",
        ws.Range("B13").Text,
        ws.Range("D13").Text,
        "wall",
        f"{ws.Cells(13, 17).Text}x{ws.Cells(13, 18).Text}",
        "sheets",
        ws.Cells(6, 20).Text,
        "$",
        ws.Range("C7").Text,
        flush=True,
    )
    wb.Save()
    wb.Close(True)
    xl.Quit()
    print("ok", flush=True)


if __name__ == "__main__":
    main()
