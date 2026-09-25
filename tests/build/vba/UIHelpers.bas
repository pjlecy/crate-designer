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
    On Error Resume Next
    Set sh = ThisWorkbook.Worksheets("SW Export")
    If sh Is Nothing Then Exit Sub
    On Error GoTo 0
    WritePlacementCsv sh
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
































Private Sub PutLumber(ByVal ws As Worksheet, ByRef r As Long, ByVal desc As String, ByVal prof As String, ByVal cutIn As Double, ByVal qty As Long)
    If qty <= 0 Or r > 42 Then Exit Sub
    ws.Range("B" & r).Value = desc
    ws.Range("C" & r).Value = prof
    ws.Range("D" & r).Value = Round(cutIn, 3)
    ws.Range("E" & r).Value = qty
    r = r + 1
End Sub

Private Sub PutPanel(ByVal ws As Worksheet, ByRef r As Long, ByVal desc As String, ByVal mat As String, ByVal w As Double, ByVal h As Double, ByVal qty As Long)
    If qty <= 0 Or r > 42 Then Exit Sub
    ws.Cells(r, 15).Value = desc
    ws.Cells(r, 16).Value = mat
    ws.Cells(r, 17).Value = Round(w, 3)
    ws.Cells(r, 18).Value = Round(h, 3)
    ws.Cells(r, 19).Value = qty
    r = r + 1
End Sub

Private Function Dims3(ByVal a As Double, ByVal b As Double, ByVal c As Double) As String
    Dims3 = NumTxt(a) & "x" & NumTxt(b) & "x" & NumTxt(c)
End Function

Private Function IsYesCell(ByVal v As Variant) As Boolean
    Dim s As String
    s = UCase$(Trim$(CStr(v & "")))
    IsYesCell = (s = "YES" Or s = "Y" Or s = "TRUE" Or s = "ON" Or s = "1")
End Function

' Marks the derived outside/clear outputs as stale after an input edit (until the next Generate).
Public Sub MarkGeometryStale(Optional ByVal ws As Worksheet)
    Dim wasProt As Boolean
    On Error Resume Next
    If ws Is Nothing Then Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    If Len(CStr(ws.Range("P10").Value & "")) = 0 Then Exit Sub
    If left$(CStr(ws.Range("P10").Value & ""), 5) = "STALE" Then Exit Sub
    wasProt = ws.ProtectContents
    ws.Unprotect Password:=""
    ws.Range("P10").Value = "STALE - inputs changed, press Generate"
    ws.Range("P10:S11").Interior.Color = RGB(254, 243, 199)
    If wasProt Then ws.Protect Password:="", DrawingObjects:=False, Contents:=True, Scenarios:=True
    On Error GoTo 0
End Sub

Private Sub WriteGeometryOutputs(ByVal ws As Worksheet, ByRef g As CrateGeom, ByVal warnText As String)
    If g.palletOnly Then
        ws.Range("P10").Value = Format(g.Lo, "0.00") & " x " & Format(g.Wo, "0.00") & " x " & Format(g.Ho, "0.00") & " (pallet)"
    Else
        ws.Range("P10").Value = Format(g.Lo, "0.00") & " x " & Format(g.Wo, "0.00") & " x " & Format(g.Ho, "0.00")
    End If
    ws.Range("Q10").Value = Round(g.Lo, 4): ws.Range("R10").Value = Round(g.Wo, 4): ws.Range("S10").Value = Round(g.Ho, 4)
    ws.Range("P11").Value = Format(g.cL, "0.00") & " x " & Format(g.cW, "0.00") & IIf(g.palletOnly, "", " x " & Format(g.cH, "0.00"))
    ws.Range("Q11").Value = Round(g.cL, 4): ws.Range("R11").Value = Round(g.cW, 4): ws.Range("S11").Value = Round(g.cH, 4)
    ws.Range("P10:S11").Interior.Color = RGB(236, 253, 245)
    If Len(warnText) = 0 Then
        ws.Range("T10").Value = "Geometry OK - no warnings"
        ws.Range("T10").Interior.Color = RGB(220, 252, 231)
        ws.Range("T10").Font.Color = RGB(22, 101, 52)
    Else
        ws.Range("T10").Value = "WARNING: " & warnText
        ws.Range("T10").Interior.Color = RGB(254, 226, 226)
        ws.Range("T10").Font.Color = RGB(153, 27, 27)
    End If
End Sub

Public Sub GenerateCrateFromSize()
    Dim ws As Worksheet
    Dim g As CrateGeom
    Dim prodL As Double, prodW As Double, prodH As Double, gap As Double, t As Double
    Dim stringerQtyIn As Double, topQtyIn As Double, botQtyIn As Double
    Dim silent As Boolean, ans As VbMsgBoxResult
    Dim modeMsg As String, styleName As String, reorientMsg As String, warnText As String
    Dim lumberRow As Long, panelRow As Long
    Dim layDown As Boolean

    Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    On Error Resume Next
    ws.Unprotect Password:=""
    On Error GoTo 0

    prodL = Val(ws.Range("K2").Value & "")
    prodW = Val(ws.Range("M2").Value & "")
    prodH = Val(ws.Range("K3").Value & "")
    gap = Val(ws.Range("M3").Value & "")
    If gap < 0 Then gap = 0

    g.wallMat = NormNone(Trim$(CStr(ws.Range("N4").Value & "")))
    g.lidMat = NormNone(Trim$(CStr(ws.Range("N5").Value & "")))
    g.floorMat = NormNone(Trim$(CStr(ws.Range("K7").Value & "")))
    If Len(Trim$(CStr(ws.Range("N4").Value & ""))) = 0 Then g.wallMat = "Plywood 3/4"
    If Len(Trim$(CStr(ws.Range("N5").Value & ""))) = 0 Then g.lidMat = "Plywood 1/2"
    g.topDeck = NormDeck(Trim$(CStr(ws.Range("K5").Value & "")), "2x6")
    g.botDeck = NormDeck(Trim$(CStr(ws.Range("K6").Value & "")), "(none)")
    topQtyIn = Val(ws.Range("M5").Value & "")
    botQtyIn = Val(ws.Range("M6").Value & "")
    If topQtyIn >= 1 Then g.topQtyIn = CLng(Int(topQtyIn + 0.0000001))
    If botQtyIn >= 1 Then g.botQtyIn = CLng(Int(botQtyIn + 0.0000001))

    g.stringerProf = Trim$(CStr(ws.Range("K4").Value & ""))
    If Len(g.stringerProf) = 0 Then g.stringerProf = "4x4"
    g.stringerProf = Replace(Replace(LCase$(g.stringerProf), " ", ""), ChrW(215), "x")
    If g.stringerProf <> "4x4" And g.stringerProf <> "2x6" And g.stringerProf <> "2x4" And g.stringerProf <> "4x6" Then g.stringerProf = "4x4"
    stringerQtyIn = Val(ws.Range("M4").Value & "")
    If stringerQtyIn >= 2 Then g.stringerQty = CLng(Int(stringerQtyIn + 0.0000001)) Else g.stringerQty = 2

    g.maxHdrSp = 0
    If IsNumeric(ws.Range("K10").Value) And Len(CStr(ws.Range("K10").Value & "")) > 0 Then
        If CDbl(ws.Range("K10").Value) > 0 Then g.maxHdrSp = CDbl(ws.Range("K10").Value)
    End If
    layDown = IsYesCell(ws.Range("M10").Value)
    If IsNumeric(ws.Range("K11").Value) And Len(CStr(ws.Range("K11").Value & "")) > 0 Then
        g.topGap = Application.Max(0, CDbl(ws.Range("K11").Value))
    Else
        g.topGap = gap
    End If
    g.botGap = Application.Max(0, Val(ws.Range("M11").Value & ""))

    silent = (Not Application.UserControl)
    If UCase$(Trim$(CStr(ws.Range("AI2").Value & ""))) = "SILENT" Then silent = True

    g.palletOnly = (prodH <= 0)

    If prodL <= 0 Or prodW <= 0 Then
        If Not silent Then MsgBox "Enter Length (K2) and Width (M2). Height 0 = pallet only.", vbExclamation, "Generate"
        On Error Resume Next
        ws.Range("B13:F42").ClearContents
        ws.Range(ws.Cells(13, 15), ws.Cells(42, 17)).ClearContents
        ws.Range(ws.Cells(13, 18), ws.Cells(42, 20)).ClearContents
        ws.Range("AJ13:AN40").ClearContents
        ws.Range("P10:S11").ClearContents
        ws.Range("T10").ClearContents
        ClearSWExport
        On Error GoTo 0
        ProtectDesignerSheet ws
        Exit Sub
    End If

    ' Orientation: keep L/W/H as entered (H up) unless lay-down is allowed.
    reorientMsg = ""
    If layDown And Not g.palletOnly Then
        If prodL < prodH And prodL <= prodW Then
            reorientMsg = Dims3(prodL, prodW, prodH)
            t = prodL: prodL = prodH: prodH = t
        ElseIf prodW < prodH Then
            reorientMsg = Dims3(prodL, prodW, prodH)
            t = prodW: prodW = prodH: prodH = t
        End If
        If Len(reorientMsg) > 0 Then reorientMsg = reorientMsg & " reoriented to " & Dims3(prodL, prodW, prodH) & " - part lies on side"
    End If
    g.prodL = prodL: g.prodW = prodW: g.prodH = prodH: g.gap = gap

    g.hasWalls = (Len(g.wallMat) > 0)
    g.hasLid = (Len(g.lidMat) > 0)
    g.hasFloor = (Len(g.floorMat) > 0)
    ComputeCrateGeom g

    warnText = reorientMsg
    If Len(g.warn) > 0 Then warnText = warnText & IIf(Len(warnText) > 0, " | ", "") & g.warn

    If g.palletOnly Then
        styleName = "STRINGER PALLET"
        modeMsg = styleName & vbCrLf & _
                  "Footprint " & NumTxt(g.Lo) & " x " & NumTxt(g.Wo) & " (product + 2 x gap)" & vbCrLf & _
                  "Stringers: " & g.stringerQty & " x " & g.stringerProf & " along the long side" & vbCrLf & _
                  "Top deck: " & IIf(Len(g.topDeck) > 0, g.topDeck & " x" & g.topQty & " across stringers (cut " & NumTxt(g.B) & ")", "(none)") & vbCrLf & _
                  "Bottom deck: " & IIf(Len(g.botDeck) > 0, g.botDeck & " x" & g.botQty & " across stringers", "(none) - skid-style") & vbCrLf & _
                  "Floor sheet: " & IIf(g.hasFloor, g.floorMat, "(none)")
    Else
        If g.hasWalls And g.hasLid Then
            styleName = "SHEATHED / COVERED CRATE"
        ElseIf g.hasWalls Then
            styleName = "SHEATHED-SIDE CRATE"
        ElseIf g.hasLid Then
            styleName = "OPEN CRATE WITH LID"
        Else
            styleName = "OPEN CRATE"
        End If
        modeMsg = styleName & vbCrLf & _
                  "Product " & Dims3(g.prodL, g.prodW, g.prodH) & vbCrLf & _
                  "Clear inside " & Dims3(g.cL, g.cW, g.cH) & vbCrLf & _
                  "Outside " & Dims3(g.Lo, g.Wo, g.Ho) & vbCrLf & _
                  "Skids: " & g.stringerQty & " x " & g.stringerProf & ", floor headers: " & g.nHdr & " across the short side" & vbCrLf & _
                  "Top deck: " & IIf(Len(g.topDeck) > 0, g.topDeck & " x" & g.topQty & " along the long side", "(none)") & vbCrLf & _
                  "Walls: " & IIf(g.hasWalls, g.wallMat, "(none) - lumber diagonals") & vbCrLf & _
                  "Lid: " & IIf(g.hasLid, g.lidMat & " on " & g.nLid & " lid headers", "(none)") & vbCrLf & _
                  "Floor sheet: " & IIf(g.hasFloor, g.floorMat, "(none)")
    End If
    If Len(warnText) > 0 Then modeMsg = modeMsg & vbCrLf & vbCrLf & "WARNING: " & Replace(warnText, " | ", vbCrLf & "WARNING: ")

    If Not silent Then
        ans = MsgBox(modeMsg & vbCrLf & vbCrLf & "Replace current lumber + panel BOM?", vbOKCancel + vbQuestion, "Generate")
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
    PutLumber ws, lumberRow, "Stringer " & g.stringerProf, g.stringerProf, g.A, g.stringerQty
    If g.palletOnly Then
        PutLumber ws, lumberRow, "Top deck board " & g.topDeck, g.topDeck, g.B, g.topQty
    Else
        PutLumber ws, lumberRow, "Top deck board " & g.topDeck, g.topDeck, g.A, g.topQty
    End If
    PutLumber ws, lumberRow, "Bottom deck board " & g.botDeck, g.botDeck, g.B, g.botQty

    panelRow = 13
    If Not g.palletOnly Then
        PutLumber ws, lumberRow, "Floor header " & g.stringerProf, g.stringerProf, g.B, g.nHdr
        PutLumber ws, lumberRow, "Bottom rail " & FRAME_PROF, FRAME_PROF, g.railCut, 2
        PutLumber ws, lumberRow, "Bottom stile " & FRAME_PROF, FRAME_PROF, g.stileCut, 2
        PutLumber ws, lumberRow, "Top rail " & FRAME_PROF, FRAME_PROF, g.railCut, 2
        PutLumber ws, lumberRow, "Top stile " & FRAME_PROF, FRAME_PROF, g.stileCut, 2
        PutLumber ws, lumberRow, "Corner post " & FRAME_PROF, FRAME_PROF, g.postCut, 4
        If g.frameOk Then
            If Not g.hasWalls Then
                PutLumber ws, lumberRow, "Side diagonal " & FRAME_PROF, FRAME_PROF, g.sideDiagCut, 2
                PutLumber ws, lumberRow, "End diagonal " & FRAME_PROF, FRAME_PROF, g.endDiagCut, 2
            Else
                PutLumber ws, lumberRow, "Side cleat " & CLEAT_PROF, CLEAT_PROF, g.sideCleatCut, 4
                PutLumber ws, lumberRow, "End cleat " & CLEAT_PROF, CLEAT_PROF, g.endCleatCut, 4
            End If
        End If
        If g.hasLid Then PutLumber ws, lumberRow, "Lid header " & LID_HDR_PROF, LID_HDR_PROF, g.lidHdrCut, g.nLid

        If g.hasWalls Then
            PutPanel ws, panelRow, "Side wall", g.wallMat, g.Lo, g.Hf, 2
            PutPanel ws, panelRow, "End wall", g.wallMat, g.Wo - 2# * g.s, g.Hf, 2
        End If
        If g.hasLid Then PutPanel ws, panelRow, "Lid panel", g.lidMat, g.Lo, g.Wo, 1
        If g.hasFloor Then PutPanel ws, panelRow, "Floor panel", g.floorMat, g.Lo, g.Wo, 1
    Else
        If g.hasFloor Then PutPanel ws, panelRow, "Top deck panel", g.floorMat, g.Lo, g.Wo, 1
    End If

    WriteGeometryOutputs ws, g, warnText

    gNestRefreshing = False
    Application.EnableEvents = True
    Application.Calculate
    WriteSWExportPlacement g

    RefreshPanelNest
    ShowViewBoth
    On Error Resume Next
    ws.Range("K2").Select
    On Error GoTo 0

    If Not silent Then
        If g.palletOnly Then
            MsgBox "Pallet generated." & vbCrLf & modeMsg, IIf(Len(warnText) > 0, vbExclamation, vbInformation), "Generate Pallet"
        Else
            MsgBox "Crate generated." & vbCrLf & modeMsg, IIf(Len(warnText) > 0, vbExclamation, vbInformation), "Generate Crate"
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
    ws.Range("K10:K11").Locked = False
    ws.Range("M10:M11").Locked = False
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
    ws.Range("K10:K11").Locked = False
    ws.Range("M10:M11").Locked = False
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





