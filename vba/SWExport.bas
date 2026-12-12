Option Explicit

' SW Export sheet + Exports\sw_placement.csv: one row per piece of the generated crate (members after
' splicing, then sheathing panel pieces). Coordinates (inches): X = long plan side, Y = short plan side,
' Z = up; origin = outside corner at the floor. Geometry comes from HouseStyle (same lists as the BOM).

Public Const MAX_STOCK_LEN As Double = 144

Private Function SW_MACRO_FALLBACK() As String
    SW_MACRO_FALLBACK = Environ$("LOCALAPPDATA") & "\CrateDesigner"
End Function

' --- actual lumber sizes (inches) ---
Public Function ProfThick(ByVal key As String) As Double
    Dim t As Double, w As Double
    If LumberSize(key, t, w) Then ProfThick = t Else ProfThick = 1.5
End Function

Public Function ProfFace(ByVal key As String) As Double
    Dim t As Double, w As Double
    If LumberSize(key, t, w) Then ProfFace = w Else ProfFace = 3.5
End Function

' Sheet thickness from the material name ("Plywood 3/4", "OSB 23/32", "MDF 0.75"); nominal size.
Public Function PanelThick(ByVal mat As String) As Double
    Dim parts() As String, i As Long, tok As String, p As Long
    PanelThick = 0
    If Len(Trim$(mat)) = 0 Then Exit Function
    parts = Split(Trim$(mat), " ")
    For i = UBound(parts) To LBound(parts) Step -1
        tok = Trim$(parts(i))
        p = InStr(tok, "/")
        If p > 1 Then
            If IsNumeric(left$(tok, p - 1)) And IsNumeric(Mid$(tok, p + 1)) Then
                If Val(Mid$(tok, p + 1)) > 0 Then PanelThick = Val(left$(tok, p - 1)) / Val(Mid$(tok, p + 1)): Exit Function
            End If
        ElseIf IsNumeric(tok) Then
            If Val(tok) > 0 And Val(tok) < 3 Then PanelThick = Val(tok): Exit Function
        End If
    Next i
    PanelThick = 0.75
End Function

' Longest side of the largest active stock sheet for a material (0 if none).
Public Function SheetLongSide(ByVal mat As String) As Double
    Dim st As Worksheet, best As Double
    On Error Resume Next
    Set st = ThisWorkbook.Worksheets("Stock Sheets")
    If st Is Nothing Then Exit Function
    mat = CanonicalSheet(mat)
    best = SheetLongSideScan(st, mat, True)
    If best <= 0 Then best = SheetLongSideScan(st, mat, False)
    SheetLongSide = best
End Function

Private Function SheetLongSideScan(ByVal st As Worksheet, ByVal mat As String, ByVal skipAlias As Boolean) As Double
    Dim r As Long, a As Double, b As Double, best As Double
    For r = 5 To 54
        If UCase$(CanonicalSheet(CStr(st.Cells(r, 1).Value & ""))) = UCase$(Trim$(mat)) And _
           UCase$(Trim$(CStr(st.Cells(r, 4).Value & ""))) = "YES" Then
            If skipAlias And IsPlyAlias(CStr(st.Cells(r, 1).Value & "")) Then GoTo NextSide
            a = Val(st.Cells(r, 2).Value & ""): b = Val(st.Cells(r, 3).Value & "")
            If a * b > 0 Then
                If Application.WorksheetFunction.Max(a, b) > best Then best = Application.WorksheetFunction.Max(a, b)
            End If
        End If
NextSide:
    Next r
    SheetLongSideScan = best
End Function

' Up to 4 decimals without a dangling decimal point (Format "0.##" leaves "24.").
Public Function NumTxt(ByVal v As Double) As String
    Dim t As String
    t = Format(v, "0.####")
    If Right$(t, 1) = "." Or Right$(t, 1) = "," Then t = Left$(t, Len(t) - 1)
    NumTxt = t
End Function

Private Function CsvEscape(ByVal s As String) As String
    s = Replace(s, """", """""")
    If InStr(s, ",") > 0 Or InStr(s, """") > 0 Then
        CsvEscape = """" & s & """"
    Else
        CsvEscape = s
    End If
End Function

Private Sub EnsureSWExportSheet(ByRef sh As Worksheet)
    Dim hdr As Variant, i As Long
    On Error Resume Next
    Set sh = ThisWorkbook.Worksheets("SW Export")
    On Error GoTo 0
    If sh Is Nothing Then
        Set sh = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        sh.Name = "SW Export"
    End If
    sh.Cells.Clear
    hdr = Array("MemberID", "Group", "ProfileKey", "QtyInstance", "X1", "Y1", "Z1", "X2", "Y2", "Z2", _
                "Length", "Description", "FaceIn", "ThickIn", "ThickAxis", "SpliceID", "Color")
    For i = 0 To UBound(hdr)
        sh.Cells(1, i + 1).Value = hdr(i)
    Next i
    If NameExists("SWColorTable") Then sh.Range("A1:Q1").Font.Bold = True Else sh.Cells(1, 17).ClearContents: sh.Range("A1:P1").Font.Bold = True
    HideSWExportSheet sh
End Sub

Public Sub HideSWExportSheet(Optional ByVal sh As Worksheet)
    On Error Resume Next
    If sh Is Nothing Then Set sh = ThisWorkbook.Worksheets("SW Export")
    If Not sh Is Nothing Then sh.Visible = xlSheetHidden
    On Error GoTo 0
End Sub

Private Sub WriteRootPointers(ByVal fso As Object)
    Dim root As String, folder As String, ts As Object
    root = ThisWorkbook.path
    If Len(root) = 0 Then Exit Sub
    On Error GoTo PtrFail
    folder = root & "\Exports"
    If Not fso.FolderExists(folder) Then fso.CreateFolder folder
    Set ts = fso.CreateTextFile(folder & "\crate_root.txt", True, False)
    ts.WriteLine root
    ts.Close
    folder = root & "\sw_macros"
    If Not fso.FolderExists(folder) Then fso.CreateFolder folder
    Set ts = fso.CreateTextFile(folder & "\crate_root.txt", True, False)
    ts.WriteLine root
    ts.Close
    folder = SW_MACRO_FALLBACK()
    If Not fso.FolderExists(folder) Then fso.CreateFolder folder
    Set ts = fso.CreateTextFile(folder & "\crate_root.txt", True, False)
    ts.WriteLine root
    ts.Close
    Exit Sub
PtrFail:
    UpdateStatusLine , "Export pointer write failed: " & Err.Description & " (" & folder & ")"
End Sub

Private Sub AddMember(ByRef sh As Worksheet, ByRef row As Long, ByRef seq As Long, _
    ByVal group As String, ByVal prof As String, _
    ByVal x1 As Double, ByVal y1 As Double, ByVal z1 As Double, _
    ByVal x2 As Double, ByVal y2 As Double, ByVal z2 As Double, _
    ByVal desc As String, ByVal faceIn As Double, ByVal thickIn As Double, ByVal thickAxis As String, _
    Optional ByVal spliceId As String = "", Optional ByVal colr As String = "")
    Dim length As Double
    length = Sqr((x2 - x1) ^ 2 + (y2 - y1) ^ 2 + (z2 - z1) ^ 2)
    seq = seq + 1
    sh.Cells(row, 1).Value = left$(UCase$(group), 3) & "-" & Format(seq, "000")
    sh.Cells(row, 2).Value = group
    sh.Cells(row, 3).Value = LCase$(Replace(Replace(prof, " ", ""), ChrW(215), "x"))
    sh.Cells(row, 4).Value = 1
    sh.Cells(row, 5).Value = Round(x1, 6)
    sh.Cells(row, 6).Value = Round(y1, 6)
    sh.Cells(row, 7).Value = Round(z1, 6)
    sh.Cells(row, 8).Value = Round(x2, 6)
    sh.Cells(row, 9).Value = Round(y2, 6)
    sh.Cells(row, 10).Value = Round(z2, 6)
    sh.Cells(row, 11).Value = Round(length, 6)
    sh.Cells(row, 12).Value = desc
    sh.Cells(row, 13).Value = Round(faceIn, 6)
    sh.Cells(row, 14).Value = Round(thickIn, 6)
    sh.Cells(row, 15).Value = thickAxis
    If Len(spliceId) > 0 Then sh.Cells(row, 16).Value = spliceId
    If Len(colr) > 0 Then sh.Cells(row, 17).NumberFormat = "@": sh.Cells(row, 17).Value = colr
    row = row + 1
End Sub

' Member idx of BOM line key; a spliced member (Splices.SpliceJoint) is written as its two cut pieces.
Private Sub AddM(ByRef sh As Worksheet, ByRef row As Long, ByRef seq As Long, _
    ByVal key As String, ByVal idx As Long, ByVal group As String, ByVal prof As String, _
    ByVal x1 As Double, ByVal y1 As Double, ByVal z1 As Double, _
    ByVal x2 As Double, ByVal y2 As Double, ByVal z2 As Double, _
    ByVal desc As String, ByVal faceIn As Double, ByVal thickIn As Double, ByVal thickAxis As String)
    Dim u As Double, id As String, L As Double, t As Double, xm As Double, ym As Double, zm As Double, colr As String
    colr = SWColorFor(group, key)
    If SpliceJoint(key, idx, u, id) Then
        L = Sqr((x2 - x1) ^ 2 + (y2 - y1) ^ 2 + (z2 - z1) ^ 2)
        If L > 0 And u > 0 And u < L Then
            t = u / L
            xm = x1 + (x2 - x1) * t: ym = y1 + (y2 - y1) * t: zm = z1 + (z2 - z1) * t
            AddMember sh, row, seq, group, prof, x1, y1, z1, xm, ym, zm, desc & " pc 1/2", faceIn, thickIn, thickAxis, id, colr
            AddMember sh, row, seq, group, prof, xm, ym, zm, x2, y2, z2, desc & " pc 2/2", faceIn, thickIn, thickAxis, id, colr
            Exit Sub
        End If
    End If
    AddMember sh, row, seq, group, prof, x1, y1, z1, x2, y2, z2, desc, faceIn, thickIn, thickAxis, "", colr
End Sub

' Placement rows for the generated crate: HouseStyle members (split at their splice joints) then panels.
Public gLastCsvWriteOk As Boolean

Public Sub WriteSWExportPlacement(ByRef g As CrateGeom)
    Dim sh As Worksheet, row As Long, seq As Long, i As Long, k As String, cnt As Object, face As Double
    EnsureSWExportSheet sh
    LoadSWColors
    row = 2: seq = 0
    Set cnt = CreateObject("Scripting.Dictionary")
    For i = 1 To gMemN
        k = MemLineKey(i)
        cnt(k) = cnt(k) + 1
        AddM sh, row, seq, k, cnt(k), gMemGroup(i), gMemProf(i), gMemX1(i), gMemY1(i), gMemZ1(i), _
            gMemX2(i), gMemY2(i), gMemZ2(i), gMemDesc(i) & " " & gMemProf(i), gMemFace(i), gMemThick(i), gMemAxis(i)
    Next i
    For i = 1 To gPnlN
        face = gPnlW(i)
        If gPnlH(i) < face Then face = gPnlH(i)
        AddMember sh, row, seq, gPnlGroup(i), gPnlMat(i), gPnlX1(i), gPnlY1(i), gPnlZ1(i), gPnlX2(i), gPnlY2(i), gPnlZ2(i), _
            gPnlDesc(i) & " " & gPnlMat(i), face, gPnlT(i), gPnlAxis(i), "", SWColorFor(gPnlGroup(i), "")
    Next i
    WriteNotchRows sh, row, seq
    WritePlacementCsv sh
    RefreshCrateLayout
    If gLastCsvWriteOk Then
        ClearExportStale
    Else
        MarkExportStale "sw_placement.csv write failed (file locked?)"
    End If
End Sub

Public Sub WritePlacementCsv(ByVal sh As Worksheet)
    Dim fso As Object, ts As Object, folder As String, path As String
    Dim r As Long, last As Long, c As Long, lastCol As Long
    Dim line As String
    gLastCsvWriteOk = False
    On Error GoTo CsvFail
    folder = ThisWorkbook.path & "\Exports"
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(folder) Then fso.CreateFolder folder
    path = folder & "\sw_placement.csv"
    Set ts = fso.CreateTextFile(path, True, False)
    last = sh.Cells(sh.Rows.Count, 1).End(xlUp).row
    lastCol = sh.Cells(1, sh.Columns.Count).End(xlToLeft).Column
    If lastCol < 12 Then lastCol = 12
    For r = 1 To last
        line = ""
        For c = 1 To lastCol
            If c > 1 Then line = line & ","
            line = line & CsvEscape(CStr(sh.Cells(r, c).Value & ""))
        Next c
        ts.WriteLine line
    Next r
    ts.Close
    gLastCsvWriteOk = True
    WriteRootPointers fso
    HideSWExportSheet sh
    Exit Sub
CsvFail:
    LogErr "WritePlacementCsv", path
    On Error Resume Next
    If Not ts Is Nothing Then ts.Close
    UpdateStatusLine , "Could not write sw_placement.csv: " & Err.Description
    HideSWExportSheet sh
    On Error GoTo 0
End Sub

' Empties SW Export, rewrites sw_placement.csv as header-only and clears the Layout, so nothing
' downstream can use geometry that no longer matches the BOM. reason is shown on Layout and Designer.
Public Sub ResetSWExport(ByVal reason As String)
    Dim sh As Worksheet, lay As Worksheet, ws As Worksheet, wasProt As Boolean
    On Error Resume Next
    EnsureSWExportSheet sh
    WritePlacementCsv sh
    RefreshCrateLayout
    ClearExportStale
    Set lay = ThisWorkbook.Worksheets("Layout")
    If Not lay Is Nothing Then
        lay.Range("B3").Value = reason
        lay.Range("B3").Font.Color = RGB(185, 28, 28)
    End If
    Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    wasProt = ws.ProtectContents
    ws.Unprotect Password:=""
    ws.Range("P10:S11").ClearContents
    ws.Range("P10").Value = reason
    ws.Range("P10:S11").Interior.Color = RGB(254, 243, 199)
    If wasProt Then ws.Protect Password:="", DrawingObjects:=False, Contents:=True, Scenarios:=True
    On Error GoTo 0
End Sub

' Longest active stock length for a lumber profile on Stock Lumber (0 = not stocked).
Public Function MaxStockLen(ByVal prof As String) As Double
    Dim st As Worksheet, r As Long, best As Double, p As String
    On Error Resume Next
    Set st = ThisWorkbook.Worksheets("Stock Lumber")
    If st Is Nothing Then Exit Function
    p = LCase$(Replace(Replace(Trim$(prof), " ", ""), ChrW(215), "x"))
    For r = 5 To 104
        If LCase$(Replace(Trim$(CStr(st.Cells(r, 1).Value & "")), " ", "")) = p And _
           UCase$(Trim$(CStr(st.Cells(r, 3).Value & ""))) = "YES" Then
            If Val(st.Cells(r, 2).Value & "") > best Then best = Val(st.Cells(r, 2).Value & "")
        End If
    Next r
    MaxStockLen = best
End Function

Private Function SpliceLimit(ByVal prof As String) As Double
    SpliceLimit = MaxStockLen(prof)
    If SpliceLimit <= 0 Then SpliceLimit = MAX_STOCK_LEN
End Function

' Number of equal pieces a member must be cut into to fit the longest active stick (1 = fits).
Public Function SplicePieces(ByVal prof As String, ByVal cut As Double) As Long
    Dim mx As Double
    SplicePieces = 1
    If Len(Trim$(prof)) = 0 Or cut <= 0 Then Exit Function
    mx = SpliceLimit(prof)
    If cut > mx + 0.0001 Then SplicePieces = -Int(-cut / mx)
End Function

' "" when the cut fits the longest active stick of that profile (144 in if the profile is not stocked).
Public Function SpliceMsg(ByVal desc As String, ByVal prof As String, ByVal cut As Double) As String
    Dim mx As Double, n As Long
    If Len(Trim$(prof)) = 0 Or cut <= 0 Then Exit Function
    mx = SpliceLimit(prof)
    n = SplicePieces(prof, cut)
    If n > 1 Then
        SpliceMsg = desc & " (" & prof & ") is " & NumTxt(cut) & " in, longer than the " & NumTxt(mx) & _
                    " in stock length - needs a splice (cut list uses " & n & " pieces of " & NumTxt(Round(cut / n, 4)) & " in)"
    End If
End Function

' One warning per Designer lumber line whose cut is longer than any active stock stick
' (the Cut List shows such lines flagged EXCEEDS STOCK and Purchase leaves them out until they are split).
Public Function SpliceWarnings(ByVal ws As Worksheet) As String
    Dim r As Long, prof As String, cut As Double, n As Long, out As String
    For r = 13 To 42
        prof = Trim$(CStr(ws.Cells(r, 3).Value & ""))
        cut = Val(ws.Cells(r, 4).Value & "")
        n = SplicePieces(prof, cut)
        If n > 1 Then
            out = out & IIf(Len(out) > 0, " | ", "") & "Row " & r & " " & CStr(ws.Cells(r, 2).Value & "") & " (" & prof & ") is " & _
                  NumTxt(cut) & " in, longer than the " & NumTxt(SpliceLimit(prof)) & " in stock length - needs a splice: enter it as " & _
                  n & " pieces of " & NumTxt(Round(cut / n, 3)) & " in (flagged EXCEEDS STOCK on the Cut List until then)"
        End If
    Next r
    SpliceWarnings = out
End Function

Private Sub WriteNotchRows(ByRef sh As Worksheet, ByRef row As Long, ByRef seq As Long)
    Dim i As Long, j As Long, tid As String, desc As String
    Dim nyMid As Double, sy1 As Double, sy2 As Double, yLo As Double, yHi As Double
    For i = 1 To gNotchN
        tid = ""
        nyMid = (gNotchY1(i) + gNotchY2(i)) / 2#
        For j = 2 To row - 1
            If Abs(Val(sh.Cells(j, 5).Value) - gNotchX(i)) < 0.001 And _
               LCase$(CStr(sh.Cells(j, 2).Value & "")) = "skid" And _
               LCase$(CStr(sh.Cells(j, 3).Value & "")) = LCase$(Replace(gNotchProf(i), " ", "")) Then
                sy1 = Val(sh.Cells(j, 6).Value)
                sy2 = Val(sh.Cells(j, 9).Value)
                If sy1 <= sy2 Then yLo = sy1: yHi = sy2 Else yLo = sy2: yHi = sy1
                If nyMid >= yLo - 0.001 And nyMid <= yHi + 0.001 Then
                    tid = CStr(sh.Cells(j, 1).Value & "")
                    Exit For
                End If
            End If
        Next j
        desc = "4-way notch " & NumTxt(gNotchY2(i) - gNotchY1(i)) & " x " & NumTxt(gNotchThick(i)) & " in " & tid
        AddMember sh, row, seq, "Notch", gNotchProf(i), gNotchX(i), gNotchY1(i), gNotchZ(i), _
            gNotchX(i), gNotchY2(i), gNotchZ(i), desc, gNotchFace(i), gNotchThick(i), "Z"
        sh.Cells(row - 1, 16).Value = tid
    Next i
End Sub

Private Function NameExists(ByVal nm As String) As Boolean
    Dim n As Object
    On Error Resume Next
    Set n = ThisWorkbook.Names(nm)
    NameExists = Not (n Is Nothing)
    On Error GoTo 0
End Function

Public Function SWExportMemberCount() As Long
    Dim sh As Worksheet, last As Long, n As Long
    On Error Resume Next
    Set sh = ThisWorkbook.Worksheets("SW Export")
    If sh Is Nothing Then
        SWExportMemberCount = 0
    Else
        last = sh.Cells(sh.Rows.Count, 1).End(xlUp).row
        n = Application.Max(0, last - 1)
        n = n - Application.WorksheetFunction.CountIf(sh.Range("B2:B" & last), "Notch")
        SWExportMemberCount = n
    End If
    On Error GoTo 0
End Function

Public Sub ClearSWExport()
    Dim sh As Worksheet
    On Error Resume Next
    Set sh = ThisWorkbook.Worksheets("SW Export")
    If Not sh Is Nothing Then
        sh.Cells.Clear
        HideSWExportSheet sh
    End If
    RefreshCrateLayout
    On Error GoTo 0
End Sub
