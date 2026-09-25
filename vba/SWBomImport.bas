
Option Explicit

Public Sub ImportSolidWorksBOM()
    Dim path As Variant
    path = Application.GetOpenFilename( _
        FileFilter:="SolidWorks export (*.xlsx;*.xlsm;*.xls;*.csv;*.txt),*.xlsx;*.xlsm;*.xls;*.csv;*.txt", _
        title:="Select SolidWorks BOM (auto-routes lumber + panels)")
    If path = False Then Exit Sub
    ImportSolidWorksBOMFromFile CStr(path)
End Sub

Public Sub ImportSolidWorksBOMFromFile(ByVal filePath As String, Optional ByVal silent As Boolean = False)
    Dim ws As Worksheet, srcWb As Workbook, srcWs As Worksheet, ur As Range
    Dim hdrRow As Long, lastRow As Long, lastCol As Long, startRow As Long
    Dim colDesc As Long, colProf As Long, colLen As Long, colQty As Long, colNotes As Long
    Dim colW As Long, colH As Long, colMat As Long, colType As Long
    Dim unitIsMm As Boolean, isPanel As Boolean, mtry As String
    Dim r As Long, outL As Long, outP As Long, nL As Long, nP As Long
    Dim desc As String, prof As String, mat As String, notes As String, typ As String
    Dim rawLen As Variant, rawQty As Variant, rawW As Variant, rawH As Variant
    Dim cutIn As Double, qty As Double, wIn As Double, hIn As Double
    Dim nDropL As Long, nDropP As Long, nSkip As Long, summary As String, spl As String, nSp As Long

    Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    If Not silent Then
        If Application.WorksheetFunction.CountA(ws.Range("B13:F42"), ws.Range("O13:T42")) > 0 Then
            If MsgBox("Importing replaces the current lumber and panel BOM on Designer Calculator." & vbCrLf & _
                      "Continue?", vbOKCancel + vbQuestion, "SW Import") <> vbOK Then Exit Sub
        End If
    End If

    On Error GoTo Fail
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    gNestRefreshing = True
    If LCase$(Right$(filePath, 4)) = ".csv" Or LCase$(Right$(filePath, 4)) = ".txt" Then
        Workbooks.OpenText Filename:=filePath, Origin:=xlWindows, DataType:=1, Comma:=True
        Set srcWb = Application.ActiveWorkbook
    Else
        Set srcWb = Workbooks.Open(Filename:=filePath, ReadOnly:=True)
    End If
    Set srcWs = srcWb.Worksheets(1)
    Set ur = srcWs.UsedRange
    If ur Is Nothing Then
        If Not silent Then MsgBox "The selected file looks empty.", vbExclamation, "SW Import"
        GoTo Done
    End If
    lastRow = ur.row + ur.Rows.Count - 1
    lastCol = ur.Column + ur.Columns.Count - 1
    If lastCol > 40 Then lastCol = 40
    DetectMapping srcWs, ur.row, lastRow, lastCol, hdrRow, colDesc, colProf, colLen, colQty, colNotes, colW, colH, colMat, colType, unitIsMm
    If Not unitIsMm Then unitIsMm = (ImportUnitsSetting() = "mm")
    On Error Resume Next
    ws.Unprotect Password:=""
    On Error GoTo Fail
    ws.Range("B13:F42").ClearContents
    ws.Range(ws.Cells(13, 15), ws.Cells(42, 17)).ClearContents
    ws.Range(ws.Cells(13, 18), ws.Cells(42, 20)).ClearContents
    If hdrRow > 0 Then startRow = hdrRow + 1 Else startRow = ur.row
    outL = 13: outP = 13: nL = 0: nP = 0
    For r = startRow To lastRow
        desc = "": prof = "": mat = "": notes = "": typ = ""
        If colDesc > 0 Then desc = Trim$(CStr(srcWs.Cells(r, colDesc).Value & ""))
        If colProf > 0 Then prof = NormalizeProfile(CStr(srcWs.Cells(r, colProf).Value & ""))
        If colMat > 0 Then mat = Trim$(CStr(srcWs.Cells(r, colMat).Value & ""))
        If colNotes > 0 Then notes = Trim$(CStr(srcWs.Cells(r, colNotes).Value & ""))
        If colType > 0 Then typ = UCase$(Trim$(CStr(srcWs.Cells(r, colType).Value & "")))
        rawLen = Empty: rawW = Empty: rawH = Empty: rawQty = Empty
        If colLen > 0 Then rawLen = srcWs.Cells(r, colLen).Value
        If colW > 0 Then rawW = srcWs.Cells(r, colW).Value
        If colH > 0 Then rawH = srcWs.Cells(r, colH).Value
        If colQty > 0 Then rawQty = srcWs.Cells(r, colQty).Value
        qty = CoerceQty(rawQty): cutIn = 0: wIn = 0: hIn = 0
        If colLen > 0 Then cutIn = CoerceLengthInches(rawLen, unitIsMm)
        If colW > 0 Then wIn = CoerceLengthInches(rawW, unitIsMm)
        If colH > 0 Then hIn = CoerceLengthInches(rawH, unitIsMm)
        isPanel = False
        If InStr(typ, "PANEL") > 0 Or InStr(typ, "SHEET") > 0 Or InStr(typ, "PLY") > 0 Then
            isPanel = True
        ElseIf InStr(typ, "LUMBER") > 0 Or InStr(typ, "STICK") > 0 Then
            isPanel = False
        ElseIf wIn > 0 And hIn > 0 And cutIn <= 0 Then
            isPanel = True
        ElseIf cutIn > 0 And (wIn <= 0 Or hIn <= 0) Then
            isPanel = False
        ElseIf wIn > 0 And hIn > 0 And cutIn > 0 Then
            If Len(prof) > 0 And InStr(prof, "x") > 0 And Len(prof) <= 8 Then
                isPanel = False
            Else
                isPanel = True
            End If
        End If
        If qty <= 0 Then
            If Len(desc & prof & mat) > 0 Or cutIn > 0 Or wIn > 0 Then nSkip = nSkip + 1
            GoTo NextR
        End If
        If isPanel Then
            If wIn <= 0 Or hIn <= 0 Then nSkip = nSkip + 1: GoTo NextR
            If outP > 42 Then nDropP = nDropP + 1: GoTo NextR
            If Len(mat) = 0 And colProf > 0 Then mat = Trim$(CStr(srcWs.Cells(r, colProf).Value & ""))
            If Len(mat) = 0 Then mat = "Plywood 3/4"
            If Len(desc) = 0 Then desc = mat & " panel"
            ws.Cells(outP, 15).Value = desc
            ws.Cells(outP, 16).Value = mat
            ws.Cells(outP, 17).Value = wIn
            ws.Cells(outP, 18).Value = hIn
            ws.Cells(outP, 19).Value = qty
            ws.Cells(outP, 20).Value = notes
            outP = outP + 1: nP = nP + 1
        Else
            If Len(prof) = 0 Then prof = ExtractProfile(desc)
            If Len(prof) = 0 And colMat > 0 Then
                mtry = NormalizeProfile(mat)
                If Len(mtry) > 0 And Len(mtry) <= 8 And InStr(mtry, "x") > 0 Then prof = mtry
            End If
            If Len(prof) = 0 Or cutIn <= 0 Then nSkip = nSkip + 1: GoTo NextR
            If outL > 42 Then nDropL = nDropL + 1: GoTo NextR
            If Len(desc) = 0 Then desc = prof
            nSp = SplicePieces(prof, cutIn)
            If nSp > 1 Then
                spl = spl & IIf(Len(spl) > 0, " | ", "") & SpliceMsg(desc, prof, cutIn)
                desc = desc & " (splice: " & nSp & " pcs each)"
                cutIn = Round(cutIn / nSp, 3)
                qty = qty * nSp
            End If
            ws.Cells(outL, 2).Value = desc
            ws.Cells(outL, 3).Value = prof
            ws.Cells(outL, 4).Value = cutIn
            ws.Cells(outL, 5).Value = qty
            ws.Cells(outL, 6).Value = notes
            outL = outL + 1: nL = nL + 1
        End If
NextR:
    Next r
    gNestRefreshing = False
    Application.EnableEvents = True
    Application.CalculateFullRebuild
    RefreshPanelNest
    ResetSWExport "No layout: BOM imported from SolidWorks (Generate would replace it with a sized crate)"
    SetBomSource "imported"
    On Error Resume Next
    ws.Unprotect Password:=""
    ws.Range("AD27:AH32").ClearContents
    ShowViewBoth
    On Error GoTo Fail

    summary = "Imported " & nL & " lumber row(s) and " & nP & " panel row(s) (units: " & IIf(unitIsMm, "mm", "in") & ")."
    If nDropL + nDropP > 0 Then
        summary = summary & " | DROPPED " & nDropL & " lumber and " & nDropP & " panel line(s): the Designer table holds 30 of each"
    End If
    If nSkip > 0 Then summary = summary & " | Skipped " & nSkip & " line(s) with no quantity, profile or size"
    If Len(spl) > 0 Then summary = summary & " | " & spl
    ws.Unprotect Password:=""
    ws.Range("T10").Value = IIf(nDropL + nDropP + nSkip > 0 Or Len(spl) > 0, "WARNING: ", "") & summary
    If nDropL + nDropP + nSkip > 0 Or Len(spl) > 0 Then
        ws.Range("T10").Interior.Color = RGB(254, 226, 226)
        ws.Range("T10").Font.Color = RGB(153, 27, 27)
    Else
        ws.Range("T10").Interior.Color = RGB(220, 252, 231)
        ws.Range("T10").Font.Color = RGB(22, 101, 52)
    End If
    If Not silent Then MsgBox Replace(summary, " | ", vbCrLf & vbCrLf), _
        IIf(nDropL + nDropP + nSkip > 0 Or Len(spl) > 0, vbExclamation, vbInformation), "SW Import"
Done:
    On Error Resume Next
    If Not srcWb Is Nothing Then srcWb.Close SaveChanges:=False
    gNestRefreshing = False
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    On Error Resume Next
    ws.Range("K2:K3").Locked = False: ws.Range("M2:M3").Locked = False: ws.Range("D3").Locked = False
    On Error GoTo 0

    ws.Protect Password:="", DrawingObjects:=False, Contents:=True, Scenarios:=True
    Exit Sub
Fail:
    On Error Resume Next
    If Not srcWb Is Nothing Then srcWb.Close SaveChanges:=False
    gNestRefreshing = False
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    If Not silent Then MsgBox "Import failed: " & Err.Description, vbExclamation, "SW Import"
    On Error Resume Next
    ProtectDesignerSheet ws
    On Error GoTo 0

End Sub

Private Sub DetectMapping(ByVal srcWs As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, ByVal lastCol As Long, _
    ByRef hdrRow As Long, ByRef colDesc As Long, ByRef colProf As Long, ByRef colLen As Long, ByRef colQty As Long, _
    ByRef colNotes As Long, ByRef colW As Long, ByRef colH As Long, ByRef colMat As Long, ByRef colType As Long, _
    ByRef unitIsMm As Boolean)
    Dim r As Long, c As Long, H As String, bestScore As Long, score As Long
    Dim d As Long, p As Long, L As Long, q As Long, nt As Long, ww As Long, hh As Long, m As Long, ty As Long, mm As Boolean
    hdrRow = 0: colDesc = 0: colProf = 0: colLen = 0: colQty = 0
    colNotes = 0: colW = 0: colH = 0: colMat = 0: colType = 0: unitIsMm = False: bestScore = -1
    For r = firstRow To Application.Min(firstRow + 15, lastRow)
        d = 0: p = 0: L = 0: q = 0: nt = 0: ww = 0: hh = 0: m = 0: ty = 0: mm = False: score = 0
        For c = 1 To lastCol
            H = UCase$(Trim$(CStr(srcWs.Cells(r, c).Value & "")))
            If Len(H) = 0 Then GoTo NextC
            If InStr(H, "DESC") > 0 Or H = "DESCRIPTION" Or H = "ITEM" Or H = "PART" Or H = "COMPONENT" Then
                If d = 0 And InStr(H, "ITEM NO") = 0 And H <> "ITEM NO." Then d = c: score = score + 2
            ElseIf InStr(H, "NOTE") > 0 Then
                If nt = 0 Then nt = c: score = score + 1
            ElseIf InStr(H, "TYPE") > 0 Then
                If ty = 0 Then ty = c: score = score + 1
            ElseIf InStr(H, "WIDTH") > 0 Or H = "W" Then
                If ww = 0 Then ww = c: score = score + 3
            ElseIf InStr(H, "HEIGHT") > 0 Or H = "H" Then
                If hh = 0 Then hh = c: score = score + 3
            ElseIf InStr(H, "PROFILE") > 0 Or H = "SIZE" Or InStr(H, "CROSS") > 0 Or InStr(H, "SECTION") > 0 Then
                If p = 0 Then p = c: score = score + 2
                If InStr(H, "MATERIAL") > 0 And m = 0 Then m = c
            ElseIf H = "MATERIAL" Or H = "MAT" Then
                If m = 0 Then m = c: score = score + 2
            ElseIf InStr(H, "LENGTH") > 0 Or H = "LEN" Or InStr(H, "CUT LENGTH") > 0 Then
                If L = 0 Then
                    L = c: score = score + 3
                    If InStr(H, "MM") > 0 Then mm = True
                End If
            ElseIf InStr(H, "QTY") > 0 Or InStr(H, "QUANTITY") > 0 Or H = "Q" Or H = "COUNT" Then
                If q = 0 Then q = c: score = score + 3
            End If
NextC:
        Next c
        If (L > 0 Or (ww > 0 And hh > 0)) And q > 0 And score > bestScore Then
            bestScore = score: hdrRow = r
            colDesc = d: colProf = p: colLen = L: colQty = q
            colNotes = nt: colW = ww: colH = hh: colMat = m: colType = ty: unitIsMm = mm
        End If
    Next r
    If colQty = 0 Or (colLen = 0 And (colW = 0 Or colH = 0)) Then
        hdrRow = 0: colDesc = 1: colProf = 2: colLen = 3: colQty = 4
        colNotes = 5: colW = 0: colH = 0: colMat = 0: colType = 0
    End If
End Sub

Private Function NormalizeProfile(ByVal raw As String) As String
    Dim s As String
    s = Trim$(raw)
    If Len(s) = 0 Then NormalizeProfile = "": Exit Function
    s = Replace(s, ChrW(215), "x"): s = Replace(s, "X", "x")
    s = Replace(s, " x ", "x"): s = Replace(s, " x", "x"): s = Replace(s, "x ", "x"): s = Replace(s, " ", "")
    NormalizeProfile = s
End Function

Private Function ExtractProfile(ByVal text As String) As String
    Dim s As String, i As Long, CH As String, buf As String, found As String
    s = LCase$(Trim$(text)): s = Replace(s, ChrW(215), "x"): buf = "": found = ""
    For i = 1 To Len(s)
        CH = Mid$(s, i, 1)
        If (CH >= "0" And CH <= "9") Or CH = "." Or CH = "x" Or CH = " " Then
            buf = buf & CH
        Else
            If InStr(buf, "x") > 0 Then
                found = NormalizeProfile(buf)
                If Len(found) > 0 Then Exit For
            End If
            buf = ""
        End If
    Next i
    If Len(found) = 0 And InStr(buf, "x") > 0 Then found = NormalizeProfile(buf)
    ExtractProfile = found
End Function

Private Function CoerceLengthInches(ByVal raw As Variant, ByVal unitIsMm As Boolean) As Double
    Dim s As String, n As Double, mm As Boolean
    If IsError(raw) Or IsEmpty(raw) Or raw = "" Then CoerceLengthInches = 0: Exit Function
    If IsNumeric(raw) Then
        n = CDbl(raw)
        If unitIsMm Then CoerceLengthInches = n / 25.4 Else CoerceLengthInches = n
        Exit Function
    End If
    s = LCase$(Trim$(CStr(raw & "")))
    If Len(s) = 0 Then CoerceLengthInches = 0: Exit Function
    mm = unitIsMm Or InStr(s, "mm") > 0
    s = Replace(s, "inches", ""): s = Replace(s, "inch", ""): s = Replace(s, "in", "")
    s = Replace(s, """", ""): s = Replace(s, "mm", ""): s = Replace(s, " ", "")
    If Not IsNumeric(s) Then CoerceLengthInches = 0: Exit Function
    n = CDbl(s)
    If mm Then CoerceLengthInches = n / 25.4 Else CoerceLengthInches = n
End Function

Private Function CoerceQty(ByVal raw As Variant) As Double
    Dim s As String
    If IsError(raw) Then CoerceQty = 0: Exit Function
    If IsNumeric(raw) Then CoerceQty = CDbl(raw): Exit Function
    s = Trim$(CStr(raw & ""))
    If IsNumeric(s) Then CoerceQty = CDbl(s) Else CoerceQty = 0
End Function

' "in" unless the Designer import-units cell says "mm" (a BOM's own unit header/suffix still wins).
Public Function ImportUnitsSetting() As String
    Dim s As String
    On Error Resume Next
    s = LCase$(Trim$(CStr(ThisWorkbook.Names("ImportUnits").RefersToRange.Value & "")))
    If s = "mm" Then ImportUnitsSetting = "mm" Else ImportUnitsSetting = "in"
End Function

Public Sub ClearEntireDesignerBOM()
    Dim ws As Worksheet, cutWs As Worksheet
    On Error Resume Next
    Application.EnableEvents = False
    gNestRefreshing = True
    Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    Set cutWs = ThisWorkbook.Worksheets("Cut List")
    ws.Unprotect Password:=""
    cutWs.Unprotect Password:=""
    ws.Range("B13:F42").ClearContents
    ws.Range("B13:F42").Interior.Color = RGB(252, 245, 228)
    ws.Range(ws.Cells(13, 15), ws.Cells(42, 17)).ClearContents
    ws.Range(ws.Cells(13, 18), ws.Cells(42, 20)).ClearContents
    ws.Range(ws.Cells(13, 15), ws.Cells(42, 17)).Interior.Color = RGB(252, 245, 228)
    ws.Range(ws.Cells(13, 18), ws.Cells(42, 20)).Interior.Color = RGB(252, 245, 228)
    ws.Range(ws.Cells(13, 21), ws.Cells(42, 25)).ClearContents
    ws.Range(ws.Cells(13, 27), ws.Cells(42, 27)).Value = 0
    ws.Range("AJ13:AN40").ClearContents
    ws.Range("AD27:AH32").ClearContents
    ws.Range("T10").ClearContents
    SetBomSource "cleared"
    ClearNestDiagrams ws
    ClearPanelCutList cutWs

    ' RefreshPanelNest exits at once while gNestRefreshing is set, so drop the flag first.
    gNestRefreshing = False
    RefreshPanelNest
    Application.EnableEvents = False
    ws.Unprotect Password:=""
    ws.Range("P7").Value = "Cleared — import or enter BOM"
    ws.Range("P7").Interior.Color = RGB(255, 243, 205)
    ResetSWExport "Cleared - press Generate to rebuild the layout"
    Application.CalculateFullRebuild
    On Error Resume Next
    ws.Range("K2:K3").Locked = False: ws.Range("M2:M3").Locked = False: ws.Range("D3").Locked = False
    On Error GoTo 0

    ws.Protect Password:="", DrawingObjects:=False, Contents:=True, Scenarios:=True
    gNestRefreshing = False
    Application.EnableEvents = True
End Sub

Public Sub ClearDesignerBOM()
    Dim ans As VbMsgBoxResult
    ans = MsgBox("Clear EVERYTHING on Designer Calculator?" & vbCrLf & _
                 "Lumber + panels, Cut List, and Purchase buys will go empty.", _
                 vbOKCancel + vbQuestion, "Clear All")
    If ans <> vbOK Then Exit Sub
    ClearEntireDesignerBOM
End Sub

Public Sub ClearDesignerBOMSilent()
    ClearEntireDesignerBOM
End Sub





