Option Explicit

Public Sub ApplyBomProfileDropdowns(Optional ByVal ws As Worksheet)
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


Public Sub ExportPlacementCsvNow()
    Dim sh As Worksheet
    Dim fso As Object, ts As Object, folder As String, path As String
    Dim r As Long, last As Long, c As Long, line As String, s As String
    On Error Resume Next
    Set sh = ThisWorkbook.Worksheets("SW Export")
    If sh Is Nothing Then Exit Sub
    folder = ThisWorkbook.path & "\Exports"
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(folder) Then fso.CreateFolder folder
    path = folder & "\sw_placement.csv"
    Set ts = fso.CreateTextFile(path, True, False)
    last = sh.Cells(sh.Rows.Count, 1).End(xlUp).row
    For r = 1 To last
        line = ""
        For c = 1 To 12
            If c > 1 Then line = line & ","
            s = CStr(sh.Cells(r, c).Value & "")
            s = Replace(s, """", """""")
            If InStr(s, ",") > 0 Or InStr(s, """") > 0 Then s = """" & s & """"
            line = line & s
        Next c
        ts.WriteLine line
    Next r
    ts.Close
    ' root pointers for SolidWorks macros (Exports + sw_macros)
    Set ts = fso.CreateTextFile(folder & "\crate_root.txt", True, False)
    ts.WriteLine ThisWorkbook.path
    ts.Close
    folder = ThisWorkbook.path & "\sw_macros"
    If Not fso.FolderExists(folder) Then fso.CreateFolder folder
    Set ts = fso.CreateTextFile(folder & "\crate_root.txt", True, False)
    ts.WriteLine ThisWorkbook.path
    ts.Close
    HideSWExportSheet sh
    On Error GoTo 0
End Sub


Public Sub ExportToSolidWorks()
    Dim ws As Worksheet
    Dim swApp As Object
    Dim n As Long
    Dim root As String, csvPath As String, macroPath As String, exePath As String
    Dim fso As Object
    Dim silent As Boolean
    Dim i As Long, j As Long
    Dim statusCell As Range
    Dim runErr As Long
    Dim modules As Variant, procs As Variant
    Dim launched As Boolean

    Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    Set statusCell = ws.Range("P8")
    silent = (UCase$(Trim$(CStr(ws.Range("AI2").Value & ""))) = "SILENT") Or (Not Application.UserControl)

    On Error Resume Next
    ws.Unprotect Password:=""
    On Error GoTo 0

    n = SWExportMemberCount()
    If n <= 0 Then
        statusCell.Value = "Export: run Generate first"
        statusCell.Font.Color = RGB(185, 28, 28)
        statusCell.Font.Size = 8
        If Not silent Then MsgBox "Run Generate first so the lumber layout is ready to export.", vbExclamation, "Export to SolidWorks"
        GoTo Finish
    End If

    ExportPlacementCsvNow

    Set fso = CreateObject("Scripting.FileSystemObject")
    root = ThisWorkbook.path
    csvPath = root & "\Exports\sw_placement.csv"
    macroPath = root & "\sw_macros\ExportCrateWeldment.swp"
    If Not fso.FileExists(csvPath) Then
        statusCell.Value = "Export: could not write CSV"
        statusCell.Font.Color = RGB(185, 28, 28)
        statusCell.Font.Size = 8
        If Not silent Then MsgBox "Could not write:" & vbCrLf & csvPath, vbExclamation, "Export to SolidWorks"
        GoTo Finish
    End If

    statusCell.Value = "Export: " & n & " members written to sw_placement.csv"
    statusCell.Font.Color = RGB(22, 101, 52)
    statusCell.Font.Size = 8

    On Error Resume Next
    Set swApp = GetObject(, "SldWorks.Application")
    On Error GoTo 0

    If swApp Is Nothing Then
        exePath = FindSolidWorksExe()
        If Len(exePath) = 0 Then
            statusCell.Value = "CSV ready — SolidWorks not installed on this PC"
            If Not silent Then
                MsgBox "Layout exported (" & n & " members)." & vbCrLf & vbCrLf & _
                       csvPath & vbCrLf & vbCrLf & _
                       "SolidWorks was not found on this PC." & vbCrLf & _
                       "On a PC with SolidWorks:" & vbCrLf & _
                       "  1. Optional: run CreateLumberProfiles once" & vbCrLf & _
                       "  2. Tools > Macro > Run > ExportCrateWeldment.swp (main)" & vbCrLf & _
                       "     (builds solids even without weldment profiles)", _
                       vbInformation, "Export to SolidWorks"
            End If
            GoTo Finish
        End If

        statusCell.Value = "Starting SolidWorks..."
        On Error Resume Next
        Shell """" & exePath & """", vbNormalFocus
        On Error GoTo 0
        For i = 1 To 40
            Application.Wait Now + TimeSerial(0, 0, 1)
            On Error Resume Next
            Set swApp = GetObject(, "SldWorks.Application")
            On Error GoTo 0
            If Not swApp Is Nothing Then Exit For
        Next i
    End If

    If swApp Is Nothing Then
        statusCell.Value = "CSV ready — open SolidWorks, then click Export again"
        If Not silent Then
            MsgBox "Layout exported (" & n & " members)." & vbCrLf & vbCrLf & _
                   csvPath & vbCrLf & vbCrLf & _
                   "Open SolidWorks, then click Export to SolidWorks again.", _
                   vbInformation, "Export to SolidWorks"
        End If
        GoTo Finish
    End If

    swApp.Visible = True
    launched = False
    ' Try common module/proc names; preferred entry is main
    modules = Array("ExportCrateWeldment", "Macro1", "")
    procs = Array("main", "ExportCrateWeldment")
    For i = LBound(modules) To UBound(modules)
        For j = LBound(procs) To UBound(procs)
            On Error Resume Next
            Err.Clear
            swApp.RunMacro2 macroPath, CStr(modules(i)), CStr(procs(j)), 1, runErr
            If Err.Number = 0 And runErr = 0 Then
                launched = True
                On Error GoTo 0
                GoTo AfterRun
            End If
            Err.Clear
            On Error GoTo 0
        Next j
    Next i

AfterRun:
    If Not launched Then
        statusCell.Value = "CSV ready — run ExportCrateWeldment.swp (main) in SolidWorks"
        If Not silent Then
            MsgBox "SolidWorks is open. Layout CSV is ready." & vbCrLf & vbCrLf & _
                   "Tools > Macro > Run > sw_macros\ExportCrateWeldment.swp" & vbCrLf & _
                   "(runs main ? builds solids; profiles optional)." & vbCrLf & vbCrLf & _
                   "Optional first time: run CreateLumberProfiles in that file.", _
                   vbInformation, "Export to SolidWorks"
        End If
    Else
        statusCell.Value = "SolidWorks macro launched (" & n & " members)"
        If Not silent Then
            MsgBox "Sent " & n & " members to SolidWorks." & vbCrLf & _
                   "Check SolidWorks for the new part (weldment and/or solid boxes).", _
                   vbInformation, "Export to SolidWorks"
        End If
    End If

Finish:
    On Error Resume Next
    HideSWExportSheet
    ProtectDesignerSheet ws
    On Error GoTo 0
End Sub

Private Function FindSolidWorksExe() As String
    Dim fso As Object, p As String
    Dim cands As Variant, i As Long
    Set fso = CreateObject("Scripting.FileSystemObject")
    cands = Array( _
        "C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS\SLDWORKS.exe", _
        "C:\Program Files\SolidWorks Corp\SolidWorks\SLDWORKS.exe", _
        "C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS 2024\SLDWORKS.exe", _
        "C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS 2023\SLDWORKS.exe", _
        "C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS 2022\SLDWORKS.exe", _
        "C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS 2021\SLDWORKS.exe", _
        "C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS 2020\SLDWORKS.exe")
    For i = LBound(cands) To UBound(cands)
        p = CStr(cands(i))
        If fso.FileExists(p) Then
            FindSolidWorksExe = p
            Exit Function
        End If
    Next i
    FindSolidWorksExe = ""
End Function



Public Sub ShowViewBoth()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    On Error Resume Next
    ws.Unprotect Password:=""
    ws.Range("A:L").EntireColumn.Hidden = False
    ws.Range("N:AA").EntireColumn.Hidden = False
    ws.Range("AD:AH").EntireColumn.Hidden = False
    ws.Range("B8").Value = "View: Both"
    On Error Resume Next
    ws.Range("K2:K7").Locked = False: ws.Range("M2:M6").Locked = False: ws.Range("D3").Locked = False
    On Error GoTo 0

    ws.Protect Password:="", DrawingObjects:=False, Contents:=True, Scenarios:=True
End Sub

Public Sub ShowViewLumber()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    On Error Resume Next
    ws.Unprotect Password:=""
    ws.Range("A:L").EntireColumn.Hidden = False
    ws.Range("N:AA").EntireColumn.Hidden = True
    ws.Range("AD:AH").EntireColumn.Hidden = True
    ws.Range("B8").Value = "View: Lumber"
    On Error Resume Next
    ws.Range("K2:K7").Locked = False: ws.Range("M2:M6").Locked = False: ws.Range("D3").Locked = False
    On Error GoTo 0

    ws.Protect Password:="", DrawingObjects:=False, Contents:=True, Scenarios:=True
End Sub

Public Sub ShowViewPanels()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    On Error Resume Next
    ws.Unprotect Password:=""
    ws.Range("A:L").EntireColumn.Hidden = True
    ws.Range("N:AA").EntireColumn.Hidden = False
    ws.Range("AD:AH").EntireColumn.Hidden = False
    ws.Range("B8").Value = "View: Panels"
    On Error Resume Next
    ws.Range("K2:K7").Locked = False: ws.Range("M2:M6").Locked = False: ws.Range("D3").Locked = False
    On Error GoTo 0

    ws.Protect Password:="", DrawingObjects:=False, Contents:=True, Scenarios:=True
End Sub

Public Sub OpenCutList()
    ThisWorkbook.Worksheets("Cut List").Activate
    On Error Resume Next
    ThisWorkbook.Worksheets("Cut List").Range("A1").Select
End Sub

Public Sub OpenPurchaseSummary()
    ThisWorkbook.Worksheets("Purchase Summary").Activate
End Sub

Public Sub RecalcNestManual()
    RefreshPanelNest
End Sub

' Build a standard open-top-style crate BOM from Length x Width x Height (outside, in).
































Public Sub GenerateCrateFromSize()
    Dim ws As Worksheet
    Dim prodL As Double, prodW As Double, prodH As Double, gap As Double
    Dim L As Double, W As Double, H As Double
    Dim wallMat As String, floorMat As String, lidMat As String
    Dim topDeck As String, botDeck As String
    Dim stringerProf As String
    Dim stringerQty As Long
    Dim stringerQtyIn As Double
    Dim topQtyIn As Double, botQtyIn As Double
    Dim silent As Boolean
    Dim ans As VbMsgBoxResult
    Dim t As Double
    Dim topFace As Double, botFace As Double
    Dim topQty As Long, botQty As Long
    Dim palletOnly As Boolean
    Dim panelRow As Long
    Dim modeMsg As String
    Dim lumberRow As Long
    Dim hasFloorSheet As Boolean
    Dim hasWalls As Boolean, hasLid As Boolean
    Dim hasTopDeck As Boolean
    Dim hasBotDeck As Boolean
    Dim postInset As Double
    Dim railCut As Double, stileCut As Double
    Dim sideDiagCut As Double, endDiagCut As Double
    Dim styleName As String
    Dim needDiags As Boolean

    needDiags = False
    Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    On Error Resume Next
    ws.Unprotect Password:=""
    On Error GoTo 0

    prodL = Val(ws.Range("K2").Value & "")
    prodW = Val(ws.Range("M2").Value & "")
    prodH = Val(ws.Range("K3").Value & "")
    gap = Val(ws.Range("M3").Value & "")
    If gap < 0 Then gap = 0

    wallMat = Trim$(CStr(ws.Range("N4").Value & ""))
    floorMat = Trim$(CStr(ws.Range("K7").Value & ""))
    lidMat = Trim$(CStr(ws.Range("N5").Value & ""))
    topDeck = Trim$(CStr(ws.Range("K5").Value & ""))
    botDeck = Trim$(CStr(ws.Range("K6").Value & ""))
    topQtyIn = Val(ws.Range("M5").Value & "")
    botQtyIn = Val(ws.Range("M6").Value & "")
    stringerProf = Trim$(CStr(ws.Range("K4").Value & ""))
    stringerQtyIn = Val(ws.Range("M4").Value & "")
    If Len(stringerProf) = 0 Then stringerProf = "4x4"
    stringerProf = Replace(Replace(LCase$(stringerProf), " ", ""), ChrW(215), "x")
    If stringerProf <> "4x4" And stringerProf <> "2x6" And stringerProf <> "2x4" And stringerProf <> "4x6" Then stringerProf = "4x4"
    If stringerQtyIn >= 2 Then
        stringerQty = CLng(Int(stringerQtyIn + 0.0000001))
    Else
        stringerQty = 2
    End If


    If Len(wallMat) = 0 Then wallMat = "Plywood 3/4"
    If Len(lidMat) = 0 Then lidMat = "Plywood 1/2"
    If Len(topDeck) = 0 Then topDeck = "2x6"

    floorMat = NormNone(floorMat)
    wallMat = NormNone(wallMat)
    lidMat = NormNone(lidMat)
    topDeck = NormDeck(topDeck, "2x6")
    botDeck = NormDeck(botDeck, "(none)")

    hasFloorSheet = (Len(floorMat) > 0)
    hasWalls = (Len(wallMat) > 0)
    hasLid = (Len(lidMat) > 0)
    hasTopDeck = (Len(topDeck) > 0)
    hasBotDeck = (Len(botDeck) > 0)

    topFace = DeckFace(topDeck)
    botFace = DeckFace(botDeck)

    silent = (Not Application.UserControl)
    If UCase$(Trim$(CStr(ws.Range("AI2").Value & ""))) = "SILENT" Then silent = True

    palletOnly = (prodH <= 0)

    If prodL <= 0 Or prodW <= 0 Then
        If Not silent Then MsgBox "Enter Length (K2) and Width (M2). Height 0 = pallet only.", vbExclamation, "Generate"
        On Error Resume Next
        ws.Unprotect Password:=""
        ws.Range("B13:F42").ClearContents
        ws.Range(ws.Cells(13, 15), ws.Cells(42, 17)).ClearContents
        ws.Range(ws.Cells(13, 18), ws.Cells(42, 20)).ClearContents
    ws.Range("AJ13:AN40").ClearContents
        ClearSWExport

        On Error GoTo 0
        ProtectDesignerSheet ws
        Exit Sub
    End If

    L = prodL + 2 * gap
    W = prodW + 2 * gap
    If palletOnly Then
        H = 0
    Else
        H = prodH + 2 * gap
    End If

    If W > L Then t = L: L = W: W = t
    If Not palletOnly Then
        If H > L Then t = L: L = H: H = t
        If H > W Then t = W: W = H: H = t
    End If

    If hasTopDeck Then
        If topQtyIn >= 1 Then
            topQty = CLng(Int(topQtyIn + 0.0000001))
        Else
            ' Boards run across stringers (cut = W); space them along length
            topQty = Application.Max(2, Int(L / topFace + 0.0000001))
        End If
    Else
        topQty = 0
    End If
    If hasBotDeck Then
        If botQtyIn >= 1 Then
            botQty = CLng(Int(botQtyIn + 0.0000001))
        Else
            botQty = Application.Max(3, Int(L / botFace + 0.0000001))
        End If
    Else
        botQty = 0
    End If


    If palletOnly Then
        styleName = "STRINGER PALLET"
        modeMsg = styleName & vbCrLf & _
                  "Footprint " & Format(L, "0.##") & " x " & Format(W, "0.##") & vbCrLf & _
                  "Stringers: " & stringerQty & " x " & stringerProf & " along length" & vbCrLf & _
                  "Top deck: " & IIf(hasTopDeck, topDeck & " x" & topQty & " across stringers (cut " & Format(W, "0.##") & ")", "(none)") & vbCrLf & _
                  "Bottom deck: " & IIf(hasBotDeck, botDeck & " x" & botQty & " across stringers", "(none) — skid-style") & vbCrLf & _
                  "Floor sheet: " & IIf(hasFloorSheet, floorMat, "(none)")
    Else
        needDiags = Not hasWalls
        If hasWalls And hasLid Then
            styleName = "SHEATHED / COVERED CRATE"
        ElseIf hasWalls Then
            styleName = "SHEATHED-SIDE CRATE"
        ElseIf hasLid Then
            styleName = "OPEN CRATE WITH LID"
        Else
            styleName = "OPEN CRATE"
        End If
        modeMsg = styleName & vbCrLf & _
                  "Clear " & Format(L, "0.##") & "x" & Format(W, "0.##") & "x" & Format(H, "0.##") & vbCrLf & _
                  "Stringers: " & stringerQty & " x " & stringerProf & vbCrLf & _
                  "Top deck: " & IIf(hasTopDeck, topDeck & " x" & topQty & " across (cut W)", "(none)") & vbCrLf & _
                  "Bottom deck: " & IIf(hasBotDeck, botDeck & " x" & botQty & " across (cut W)", "(none)") & vbCrLf & _
                  "Walls: " & IIf(hasWalls, wallMat & " (racking from sheathing — no lumber diagonals)", "(none) — lumber diagonals") & vbCrLf & _
                  "Lid: " & IIf(hasLid, lidMat, "(none)") & vbCrLf & _
                  "Floor sheet: " & IIf(hasFloorSheet, floorMat, "(none)")
    End If

    If Not silent Then
        ans = MsgBox(modeMsg & vbCrLf & vbCrLf & "Replace current lumber + panel BOM?", _
                     vbOKCancel + vbQuestion, "Generate")
        If ans <> vbOK Then
            ProtectDesignerSheet ws
            Exit Sub
        End If
    End If

    Application.EnableEvents = False
    gNestRefreshing = True

    ws.Range("B13:F42").ClearContents
    ws.Range(ws.Cells(13, 15), ws.Cells(42, 17)).ClearContents
    ws.Range(ws.Cells(13, 18), ws.Cells(42, 20)).ClearContents

    lumberRow = 13
    ws.Range("B" & lumberRow).Value = "Stringer " & stringerProf
    ws.Range("C" & lumberRow).Value = stringerProf
    ws.Range("D" & lumberRow).Value = L
    ws.Range("E" & lumberRow).Value = stringerQty
    lumberRow = lumberRow + 1

    If hasTopDeck Then
        ws.Range("B" & lumberRow).Value = "Top deck board " & topDeck
        ws.Range("C" & lumberRow).Value = topDeck
        ws.Range("D" & lumberRow).Value = W
        ws.Range("E" & lumberRow).Value = topQty
        lumberRow = lumberRow + 1
    End If

    If hasBotDeck Then
        ws.Range("B" & lumberRow).Value = "Bottom deck board " & botDeck
        ws.Range("C" & lumberRow).Value = botDeck
        ws.Range("D" & lumberRow).Value = W
        ws.Range("E" & lumberRow).Value = botQty
        lumberRow = lumberRow + 1
    End If

    If Not palletOnly Then
        postInset = 1.5
        railCut = L - 2# * postInset
        stileCut = W - 2# * postInset
        If railCut < 1 Then railCut = L
        If stileCut < 1 Then stileCut = W
        sideDiagCut = Round(Sqr(railCut ^ 2 + H ^ 2), 2)
        endDiagCut = Round(Sqr(stileCut ^ 2 + H ^ 2), 2)

        ws.Range("B" & lumberRow).Value = "Bottom header " & stringerProf: ws.Range("C" & lumberRow).Value = stringerProf: ws.Range("D" & lumberRow).Value = W: ws.Range("E" & lumberRow).Value = 2
        lumberRow = lumberRow + 1
        ws.Range("B" & lumberRow).Value = "Bottom rail 2x4": ws.Range("C" & lumberRow).Value = "2x4": ws.Range("D" & lumberRow).Value = railCut: ws.Range("E" & lumberRow).Value = 2
        lumberRow = lumberRow + 1
        ws.Range("B" & lumberRow).Value = "Bottom stile 2x4": ws.Range("C" & lumberRow).Value = "2x4": ws.Range("D" & lumberRow).Value = stileCut: ws.Range("E" & lumberRow).Value = 2
        lumberRow = lumberRow + 1
        ws.Range("B" & lumberRow).Value = "Top rail 2x4": ws.Range("C" & lumberRow).Value = "2x4": ws.Range("D" & lumberRow).Value = railCut: ws.Range("E" & lumberRow).Value = 2
        lumberRow = lumberRow + 1
        ws.Range("B" & lumberRow).Value = "Top stile 2x4": ws.Range("C" & lumberRow).Value = "2x4": ws.Range("D" & lumberRow).Value = stileCut: ws.Range("E" & lumberRow).Value = 2
        lumberRow = lumberRow + 1
        ws.Range("B" & lumberRow).Value = "Corner post 2x4": ws.Range("C" & lumberRow).Value = "2x4": ws.Range("D" & lumberRow).Value = H: ws.Range("E" & lumberRow).Value = 4
        lumberRow = lumberRow + 1
        If needDiags Then
            ws.Range("B" & lumberRow).Value = "Side diagonal 2x4": ws.Range("C" & lumberRow).Value = "2x4": ws.Range("D" & lumberRow).Value = sideDiagCut: ws.Range("E" & lumberRow).Value = 2
            lumberRow = lumberRow + 1
            ws.Range("B" & lumberRow).Value = "End diagonal 2x4": ws.Range("C" & lumberRow).Value = "2x4": ws.Range("D" & lumberRow).Value = endDiagCut: ws.Range("E" & lumberRow).Value = 2
            lumberRow = lumberRow + 1
        End If
        ws.Range("B" & lumberRow).Value = "Side cleat 1x4": ws.Range("C" & lumberRow).Value = "1x4": ws.Range("D" & lumberRow).Value = H: ws.Range("E" & lumberRow).Value = 4
        lumberRow = lumberRow + 1
        ws.Range("B" & lumberRow).Value = "End cleat 1x4": ws.Range("C" & lumberRow).Value = "1x4": ws.Range("D" & lumberRow).Value = W: ws.Range("E" & lumberRow).Value = 4
        lumberRow = lumberRow + 1
        ws.Range("B" & lumberRow).Value = "Lid brace 2x3": ws.Range("C" & lumberRow).Value = "2x3": ws.Range("D" & lumberRow).Value = W: ws.Range("E" & lumberRow).Value = 2

        panelRow = 13
        If hasWalls Then
            ws.Cells(panelRow, 15).Value = "Left side wall": ws.Cells(panelRow, 16).Value = wallMat: ws.Cells(panelRow, 17).Value = L: ws.Cells(panelRow, 18).Value = H: ws.Cells(panelRow, 19).Value = 1
            panelRow = panelRow + 1
            ws.Cells(panelRow, 15).Value = "Right side wall": ws.Cells(panelRow, 16).Value = wallMat: ws.Cells(panelRow, 17).Value = L: ws.Cells(panelRow, 18).Value = H: ws.Cells(panelRow, 19).Value = 1
            panelRow = panelRow + 1
            ws.Cells(panelRow, 15).Value = "Front wall": ws.Cells(panelRow, 16).Value = wallMat: ws.Cells(panelRow, 17).Value = W: ws.Cells(panelRow, 18).Value = H: ws.Cells(panelRow, 19).Value = 1
            panelRow = panelRow + 1
            ws.Cells(panelRow, 15).Value = "Back wall": ws.Cells(panelRow, 16).Value = wallMat: ws.Cells(panelRow, 17).Value = W: ws.Cells(panelRow, 18).Value = H: ws.Cells(panelRow, 19).Value = 1
            panelRow = panelRow + 1
        End If
        If hasLid Then
            ws.Cells(panelRow, 15).Value = "Lid panel": ws.Cells(panelRow, 16).Value = lidMat: ws.Cells(panelRow, 17).Value = L: ws.Cells(panelRow, 18).Value = W: ws.Cells(panelRow, 19).Value = 1
            panelRow = panelRow + 1
        End If
        If hasFloorSheet Then
            ws.Cells(panelRow, 15).Value = "Floor panel": ws.Cells(panelRow, 16).Value = floorMat: ws.Cells(panelRow, 17).Value = L: ws.Cells(panelRow, 18).Value = W: ws.Cells(panelRow, 19).Value = 1
        End If
    Else
        ' Pallet: optional panel top deck only if floor sheet selected
        If hasFloorSheet Then
            ws.Cells(13, 15).Value = "Top deck panel"
            ws.Cells(13, 16).Value = floorMat
            ws.Cells(13, 17).Value = L
            ws.Cells(13, 18).Value = W
            ws.Cells(13, 19).Value = 1
        End If
    End If

    gNestRefreshing = False
    Application.EnableEvents = True
    Application.Calculate
    WriteSWExportPlacement L, W, H, palletOnly, stringerProf, stringerQty, topDeck, topQty, botDeck, botQty, _
        hasWalls, hasLid, hasFloorSheet, wallMat, lidMat, floorMat

    RefreshPanelNest
    ShowViewBoth
    On Error Resume Next
    ws.Range("K2").Select
    On Error GoTo 0

    If Not silent Then
        If palletOnly Then
            MsgBox "Pallet generated." & vbCrLf & modeMsg, vbInformation, "Generate Pallet"
        Else
            MsgBox "Crate generated." & vbCrLf & modeMsg, vbInformation, "Generate Crate"
        End If
    End If
    UpdatePalletModeUI ws
End Sub

Private Function NormNone(ByVal s As String) As String
    Dim u As String
    u = LCase$(Trim$(s))
    u = Replace(u, " ", "")
    If u = "" Or u = "(none)" Or u = "none" Or u = "-" Or u = "n/a" Then
        NormNone = ""
    Else
        NormNone = Trim$(s)
    End If
End Function

Private Function NormDeck(ByVal s As String, ByVal defaultProf As String) As String
    Dim u As String
    u = LCase$(Trim$(s))
    u = Replace(Replace(u, " ", ""), "×", "x")
    ' Explicit none from dropdown
    If u = "(none)" Or u = "none" Or u = "-" Or u = "n/a" Then
        NormDeck = ""
        Exit Function
    End If
    ' Blank cell -> default
    If u = "" Then
        If LCase$(defaultProf) = "(none)" Or LCase$(defaultProf) = "none" Then
            NormDeck = ""
        Else
            NormDeck = defaultProf
        End If
        Exit Function
    End If
    If u = "2x6" Or u = "1x6" Or u = "1x4" Or u = "2x4" Then
        NormDeck = u
    Else
        If LCase$(defaultProf) = "(none)" Or LCase$(defaultProf) = "none" Then
            NormDeck = ""
        Else
            NormDeck = defaultProf
        End If
    End If
End Function

Private Function DeckFace(ByVal prof As String) As Double
    If Len(prof) = 0 Then
        DeckFace = 5.5
    ElseIf prof = "1x4" Or prof = "2x4" Then
        DeckFace = 3.5
    Else
        DeckFace = 5.5
    End If
End Function









Public Sub UpdatePalletModeUI(Optional ByVal ws As Worksheet)
    Dim pallet As Boolean
    Dim wasProt As Boolean
    On Error Resume Next
    If ws Is Nothing Then Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    wasProt = ws.ProtectContents
    ws.Unprotect Password:=""
    pallet = (Val(ws.Range("K3").Value & "") <= 0)

    If pallet Then
        ws.Range("N3").Value = "Wall (crate only)"
        ws.Range("N3").Font.Color = RGB(100, 116, 139)
        ws.Range("N3").Font.Size = 8
        ws.Range("N3").Interior.Color = RGB(226, 232, 240)
        ws.Range("N6").Value = "Lid (crate only)"
        ws.Range("N6").Font.Color = RGB(100, 116, 139)
        ws.Range("N6").Font.Size = 8
        ws.Range("N6").Interior.Color = RGB(226, 232, 240)
        ws.Range("N4").Interior.Color = RGB(236, 239, 244)
        ws.Range("N4").Font.Color = RGB(100, 116, 139)
        ws.Range("N4").Locked = True
        ws.Range("N5").Interior.Color = RGB(236, 239, 244)
        ws.Range("N5").Font.Color = RGB(100, 116, 139)
        ws.Range("N5").Locked = True
    Else
        ws.Range("N3").Value = "Wall material"
        ws.Range("N3").Font.Color = RGB(100, 116, 139)
        ws.Range("N3").Font.Size = 8
        ws.Range("N3").Interior.Color = RGB(226, 232, 240)
        ws.Range("N6").Value = "Lid material"
        ws.Range("N6").Font.Color = RGB(100, 116, 139)
        ws.Range("N6").Font.Size = 8
        ws.Range("N6").Interior.Color = RGB(226, 232, 240)
        ws.Range("N4").Interior.Color = RGB(252, 245, 228)
        ws.Range("N4").Font.Color = RGB(0, 0, 0)
        ws.Range("N4").Font.Bold = True
        ws.Range("N4").Locked = False
        ws.Range("N5").Interior.Color = RGB(252, 245, 228)
        ws.Range("N5").Font.Color = RGB(0, 0, 0)
        ws.Range("N5").Font.Bold = True
        ws.Range("N5").Locked = False
    End If

    ws.Range("K2:K7").Locked = False
    ws.Range("M2:M6").Locked = False
    ws.Range("D3").Locked = False
    ws.Range("M7").Locked = True
    If wasProt Then
        ws.Protect Password:="", DrawingObjects:=False, Contents:=True, Scenarios:=True
    End If
    On Error GoTo 0
End Sub


Public Sub ProtectDesignerSheet(Optional ByVal ws As Worksheet)
    On Error Resume Next
    If ws Is Nothing Then Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    ws.Range("K2:K7").Locked = False
    ws.Range("M2:M6").Locked = False
    ws.Range("B13:F42").Locked = False
    ws.Range("O13:T42").Locked = False
    ws.Range("D3").Locked = False
    ws.Range("M7").Locked = True
    If Val(ws.Range("K3").Value & "") > 0 Then
        ws.Range("N4:N5").Locked = False
    Else
        ws.Range("N4:N5").Locked = True
    End If
    ApplyBomProfileDropdowns ws
    ws.Protect Password:="", DrawingObjects:=False, Contents:=True, Scenarios:=True
    On Error GoTo 0
End Sub




Public Sub ShadePooledRows()
    Dim ws As Worksheet, r As Long
    Dim g As Long, inp As Long
    Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    On Error Resume Next
    ws.Unprotect Password:=""
    g = RGB(226, 232, 240)
    inp = RGB(252, 245, 228)
    For r = 13 To 42
        If CStr(ws.Cells(r, 7).Value & "") = "pooled" Or CStr(ws.Cells(r, 7).Value & "") = "(pooled)" Then
            ws.Range(ws.Cells(r, 1), ws.Cells(r, 12)).Interior.Color = g
        ElseIf Len(Trim$(CStr(ws.Cells(r, 2).Value & ""))) > 0 Or Len(Trim$(CStr(ws.Cells(r, 3).Value & ""))) > 0 Then
            ws.Range(ws.Cells(r, 2), ws.Cells(r, 6)).Interior.Color = inp
            ws.Cells(r, 1).Interior.ColorIndex = -4142
            ws.Range(ws.Cells(r, 7), ws.Cells(r, 12)).Interior.ColorIndex = -4142
        End If
        If CStr(ws.Cells(r, 21).Value & "") = "pooled" Or CStr(ws.Cells(r, 21).Value & "") = "(pooled)" Then
            ws.Range(ws.Cells(r, 14), ws.Cells(r, 26)).Interior.Color = g
        ElseIf Len(Trim$(CStr(ws.Cells(r, 15).Value & ""))) > 0 Or Len(Trim$(CStr(ws.Cells(r, 16).Value & ""))) > 0 Then
            ws.Range(ws.Cells(r, 15), ws.Cells(r, 17)).Interior.Color = inp
            ws.Range(ws.Cells(r, 18), ws.Cells(r, 20)).Interior.Color = inp
            ws.Cells(r, 14).Interior.ColorIndex = -4142
            ws.Range(ws.Cells(r, 21), ws.Cells(r, 26)).Interior.ColorIndex = -4142
        End If
    Next r
End Sub





