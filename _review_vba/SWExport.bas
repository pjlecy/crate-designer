
Option Explicit

' --- actual lumber sizes (inches) ---
Private Function ProfThick(ByVal key As String) As Double
    Select Case LCase$(Replace(Replace(key, " ", ""), ChrW(215), "x"))
        Case "1x4": ProfThick = 0.75
        Case "2x3", "2x4", "2x6": ProfThick = 1.5
        Case "4x4", "4x6": ProfThick = 3.5
        Case Else: ProfThick = 1.5
    End Select
End Function

Private Function ProfFace(ByVal key As String) As Double
    Select Case LCase$(Replace(Replace(key, " ", ""), ChrW(215), "x"))
        Case "1x4": ProfFace = 3.5
        Case "2x3": ProfFace = 2.5
        Case "2x4": ProfFace = 3.5
        Case "2x6": ProfFace = 5.5
        Case "4x4": ProfFace = 3.5
        Case "4x6": ProfFace = 5.5
        Case Else: ProfFace = 3.5
    End Select
End Function

Private Function PanelThickness(ByVal mat As String) As Double
    Dim u As String
    u = UCase$(Trim$(mat))
    If InStr(u, "PLYWOOD") > 0 Then
        If InStr(u, "1/2") > 0 Or InStr(u, ".5") > 0 Then PanelThickness = 0.5
        If InStr(u, "3/4") > 0 Or InStr(u, ".75") > 0 Then PanelThickness = 0.75
    ElseIf InStr(u, "OSB") > 0 Then
        If InStr(u, "23/32") > 0 Or InStr(u, ".718") > 0 Then PanelThickness = 0.71875
        If InStr(u, "15/32") > 0 Or InStr(u, ".469") > 0 Then PanelThickness = 0.46875
    ElseIf InStr(u, "MDF") > 0 Then
        PanelThickness = 0.75
    Else
        PanelThickness = 0.2 ' fallback for unknown panel materials
    End If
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
    On Error Resume Next
    Set sh = ThisWorkbook.Worksheets("SW Export")
    On Error GoTo 0
    If sh Is Nothing Then
        Set sh = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        sh.Name = "SW Export"
    End If
    sh.Cells.Clear
    sh.Range("A1").Value = "MemberID"
    sh.Range("B1").Value = "Group"
    sh.Range("C1").Value = "ProfileKey"
    sh.Range("D1").Value = "QtyInstance"
    sh.Range("E1").Value = "X1"
    sh.Range("F1").Value = "Y1"
    sh.Range("G1").Value = "Z1"
    sh.Range("H1").Value = "X2"
    sh.Range("I1").Value = "Y2"
    sh.Range("J1").Value = "Z2"
    sh.Range("K1").Value = "Length"
    sh.Range("L1").Value = "Description"
    sh.Range("A1:L1").Font.Bold = True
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
End Sub

Private Sub AddMember(ByRef sh As Worksheet, ByRef row As Long, ByRef seq As Long, _
    ByVal group As String, ByVal prof As String, _
    ByVal x1 As Double, ByVal y1 As Double, ByVal z1 As Double, _
    ByVal x2 As Double, ByVal y2 As Double, ByVal z2 As Double, _
    ByVal desc As String)
    Dim length As Double
    length = Sqr((x2 - x1) ^ 2 + (y2 - y1) ^ 2 + (z2 - z1) ^ 2)
    seq = seq + 1
    sh.Cells(row, 1).Value = left$(UCase$(group), 3) & "-" & Format(seq, "000")
    sh.Cells(row, 2).Value = group
    sh.Cells(row, 3).Value = LCase$(Replace(Replace(prof, " ", ""), ChrW(215), "x"))
    sh.Cells(row, 4).Value = 1
    sh.Cells(row, 5).Value = Round(x1, 4)
    sh.Cells(row, 6).Value = Round(y1, 4)
    sh.Cells(row, 7).Value = Round(z1, 4)
    sh.Cells(row, 8).Value = Round(x2, 4)
    sh.Cells(row, 9).Value = Round(y2, 4)
    sh.Cells(row, 10).Value = Round(z2, 4)
    sh.Cells(row, 11).Value = Round(length, 4)
    sh.Cells(row, 12).Value = desc
    row = row + 1
End Sub

Private Function SpacedY(ByVal i As Long, ByVal n As Long, ByVal W As Double, ByVal face As Double) As Double
    If n <= 1 Then
        SpacedY = W / 2#
    Else
        SpacedY = face / 2# + (i - 1) * (W - face) / (n - 1)
    End If
End Function

' Build placement rows matching GenerateCrateFromSize lumber BOM
Public Sub WriteSWExportPlacement( _
    ByVal L As Double, ByVal W As Double, ByVal H As Double, _
    ByVal palletOnly As Boolean, _
    ByVal stringerProf As String, ByVal stringerQty As Long, _
    ByVal topDeck As String, ByVal topQty As Long, _
    ByVal botDeck As String, ByVal botQty As Long, _
    Optional ByVal hasWalls As Boolean = False, _
    Optional ByVal hasLid As Boolean = False, _
    Optional ByVal hasFloor As Boolean = False, _
    Optional ByVal wallMat As String = "", _
    Optional ByVal lidMat As String = "", _
    Optional ByVal floorMat As String = "")

    Dim sh As Worksheet
    Dim row As Long, seq As Long, i As Long
    Dim strT As Double, strF As Double
    Dim botT As Double, botF As Double, topT As Double, topF As Double
    Dim zStr As Double, zTopDeck As Double, zBase As Double, zTop As Double
    Dim y As Double, x As Double, z As Double
    Dim half2x4 As Double
    Dim hdrT As Double, hdrF As Double, zHdr As Double
    Dim postInset As Double
    Dim railLen As Double, stileLen As Double

    EnsureSWExportSheet sh
    row = 2: seq = 0
    half2x4 = 0.75
    postInset = 1.5 ' 2x4 thickness — rails/stiles butt to post faces

    strT = ProfThick(stringerProf): strF = ProfFace(stringerProf)
    If Len(botDeck) > 0 Then
        botT = ProfThick(botDeck): botF = ProfFace(botDeck)
    Else
        botT = 0: botF = 0
    End If
    If Len(topDeck) > 0 Then
        topT = ProfThick(topDeck): topF = ProfFace(topDeck)
    Else
        topT = 0: topF = 0
    End If

    ' Bottom deck across stringers (along +Y, spaced along L)
    If Len(botDeck) > 0 And botQty > 0 Then
        z = botT / 2#
        For i = 1 To botQty
            x = SpacedY(i, botQty, L, botF)
            AddMember sh, row, seq, "BottomDeck", botDeck, x, 0, z, x, W, z, "Bottom deck board " & botDeck
        Next i
        zStr = botT + strT / 2#
    Else
        zStr = strT / 2#
    End If

    ' Stringers along X (length)
    For i = 1 To stringerQty
        y = SpacedY(i, stringerQty, W, strF)
        AddMember sh, row, seq, "Stringer", stringerProf, 0, y, zStr, L, y, zStr, "Stringer " & stringerProf
    Next i

    If palletOnly Or H <= 0 Then
        ' Pallet: deck directly on stringers (no headers / frame)
        If Len(topDeck) > 0 And topQty > 0 Then
            zTopDeck = botT + strT + topT / 2#
            For i = 1 To topQty
                x = SpacedY(i, topQty, L, topF)
                AddMember sh, row, seq, "TopDeck", topDeck, x, 0, zTopDeck, x, W, zTopDeck, "Top deck board " & topDeck
            Next i
        End If
        If hasFloor And Len(floorMat) > 0 Then
            z = botT + strT + topT + 0.25
            If z < 0.25 Then z = 0.25
            AddMember sh, row, seq, "PanelFloor", floorMat, 0, 0, z, L, W, z, "Top deck panel " & floorMat
        End If
        WritePlacementCsv sh
        RefreshCrateLayout
        Exit Sub
    End If

    ' --- Crate: headers on skids (no Z-clash with stringers), then deck, then frame ---
    hdrT = strT: hdrF = strF
    zHdr = botT + strT + hdrT / 2#
    ' Headers near ends, spanning width, sitting on stringers
    AddMember sh, row, seq, "BottomEnd", stringerProf, hdrF / 2#, 0, zHdr, hdrF / 2#, W, zHdr, "Bottom header " & stringerProf
    AddMember sh, row, seq, "BottomEnd", stringerProf, L - hdrF / 2#, 0, zHdr, L - hdrF / 2#, W, zHdr, "Bottom header " & stringerProf

    If Len(topDeck) > 0 And topQty > 0 Then
        zTopDeck = botT + strT + hdrT + topT / 2#
        For i = 1 To topQty
            x = SpacedY(i, topQty, L, topF)
            AddMember sh, row, seq, "TopDeck", topDeck, x, 0, zTopDeck, x, W, zTopDeck, "Top deck board " & topDeck
        Next i
        zBase = botT + strT + hdrT + topT + half2x4
    Else
        zBase = botT + strT + hdrT + half2x4
    End If

    railLen = L - 2# * postInset
    stileLen = W - 2# * postInset
    If railLen < 1 Then railLen = L
    If stileLen < 1 Then stileLen = W

    ' Bottom rails / stiles — seat to post faces
    AddMember sh, row, seq, "BottomRail", "2x4", postInset, half2x4, zBase, L - postInset, half2x4, zBase, "Bottom rail 2x4"
    AddMember sh, row, seq, "BottomRail", "2x4", postInset, W - half2x4, zBase, L - postInset, W - half2x4, zBase, "Bottom rail 2x4"
    AddMember sh, row, seq, "BottomStile", "2x4", half2x4, postInset, zBase, half2x4, W - postInset, zBase, "Bottom stile 2x4"
    AddMember sh, row, seq, "BottomStile", "2x4", L - half2x4, postInset, zBase, L - half2x4, W - postInset, zBase, "Bottom stile 2x4"

    ' Corner posts on base frame
    zTop = zBase + H
    AddMember sh, row, seq, "CornerPost", "2x4", half2x4, half2x4, zBase, half2x4, half2x4, zTop, "Corner post 2x4"
    AddMember sh, row, seq, "CornerPost", "2x4", L - half2x4, half2x4, zBase, L - half2x4, half2x4, zTop, "Corner post 2x4"
    AddMember sh, row, seq, "CornerPost", "2x4", half2x4, W - half2x4, zBase, half2x4, W - half2x4, zTop, "Corner post 2x4"
    AddMember sh, row, seq, "CornerPost", "2x4", L - half2x4, W - half2x4, zBase, L - half2x4, W - half2x4, zTop, "Corner post 2x4"

    ' Top rails / stiles — seat to post faces
    AddMember sh, row, seq, "TopRail", "2x4", postInset, half2x4, zTop, L - postInset, half2x4, zTop, "Top rail 2x4"
    AddMember sh, row, seq, "TopRail", "2x4", postInset, W - half2x4, zTop, L - postInset, W - half2x4, zTop, "Top rail 2x4"
    AddMember sh, row, seq, "TopStile", "2x4", half2x4, postInset, zTop, half2x4, W - postInset, zTop, "Top stile 2x4"
    AddMember sh, row, seq, "TopStile", "2x4", L - half2x4, postInset, zTop, L - half2x4, W - postInset, zTop, "Top stile 2x4"

    ' Lumber diagonals only for OPEN crates — ply/OSB walls provide racking when sheathed
    If Not hasWalls Then
        AddMember sh, row, seq, "SideDiag", "2x4", postInset, half2x4, zBase, L - postInset, half2x4, zTop, "Side diagonal 2x4"
        AddMember sh, row, seq, "SideDiag", "2x4", postInset, W - half2x4, zBase, L - postInset, W - half2x4, zTop, "Side diagonal 2x4"
        AddMember sh, row, seq, "EndDiag", "2x4", half2x4, postInset, zBase, half2x4, W - postInset, zTop, "End diagonal 2x4"
        AddMember sh, row, seq, "EndDiag", "2x4", L - half2x4, postInset, zBase, L - half2x4, W - postInset, zTop, "End diagonal 2x4"
    End If

    ' Side cleats (4): long sides at L/3 and 2L/3
    For i = 1 To 2
        x = L * i / 3#
        AddMember sh, row, seq, "SideCleat", "1x4", x, 0.375, zBase, x, 0.375, zTop, "Side cleat 1x4"
        AddMember sh, row, seq, "SideCleat", "1x4", x, W - 0.375, zBase, x, W - 0.375, zTop, "Side cleat 1x4"
    Next i

    ' End cleats (4): two heights on each end
    For i = 1 To 2
        z = zBase + H * i / 3#
        AddMember sh, row, seq, "EndCleat", "1x4", 0.375, 0, z, 0.375, W, z, "End cleat 1x4"
        AddMember sh, row, seq, "EndCleat", "1x4", L - 0.375, 0, z, L - 0.375, W, z, "End cleat 1x4"
    Next i

    ' Lid braces
    For i = 1 To 2
        x = L * i / 3#
        AddMember sh, row, seq, "LidBrace", "2x3", x, 0, zTop + 0.75, x, W, zTop + 0.75, "Lid brace 2x3"
    Next i

    ' Panel skins (sheathing) — face diagonals for Layout / export reference
    If hasFloor And Len(floorMat) > 0 Then
        AddMember sh, row, seq, "PanelFloor", floorMat, 0, 0, PanelThickness(floorMat), L, W, PanelThickness(floorMat), "Floor panel " & floorMat
    End If
    If hasWalls And Len(wallMat) > 0 Then
        AddMember sh, row, seq, "PanelWall", wallMat, 0, 0, zBase, 0, W, zTop, "Left wall " & wallMat
        AddMember sh, row, seq, "PanelWall", wallMat, L, 0, zBase, L, W, zTop, "Right wall " & wallMat
        AddMember sh, row, seq, "PanelWall", wallMat, 0, 0, zBase, L, 0, zTop, "Front wall " & wallMat
        AddMember sh, row, seq, "PanelWall", wallMat, 0, W, zBase, L, W, zTop, "Back wall " & wallMat
    End If
    If hasLid And Len(lidMat) > 0 Then
        AddMember sh, row, seq, "PanelLid", lidMat, 0, 0, zTop + 1.5, L, W, zTop + 1.5, "Lid panel " & lidMat
    End If

    WritePlacementCsv sh
    RefreshCrateLayout
End Sub

Private Sub WritePlacementCsv(ByVal sh As Worksheet)
    Dim fso As Object, ts As Object, folder As String, path As String
    Dim r As Long, last As Long, c As Long
    Dim line As String
    On Error Resume Next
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
            line = line & CsvEscape(CStr(sh.Cells(r, c).Value & ""))
        Next c
        ts.WriteLine line
    Next r
    ts.Close
    WriteRootPointers fso
    HideSWExportSheet sh
    On Error GoTo 0
End Sub

Public Function SWExportMemberCount() As Long
    Dim sh As Worksheet
    On Error Resume Next
    Set sh = ThisWorkbook.Worksheets("SW Export")
    If sh Is Nothing Then
        SWExportMemberCount = 0
    Else
        SWExportMemberCount = Application.Max(0, sh.Cells(sh.Rows.Count, 1).End(xlUp).row - 1)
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
