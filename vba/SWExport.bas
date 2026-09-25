Option Explicit

' Coordinates (inches): X = length as entered, Y = width, Z = up. Origin = outside corner at the floor.
' Frame members sit in a band of depth FrameD just inside the wall sheathing, so the clear box is
' X [s+d, s+d+clearL], Y [s+d, s+d+clearW], Z [floorTop, floorTop+clearH].

Public Const FRAME_PROF As String = "2x4"
Public Const LID_HDR_PROF As String = "2x3"
Public Const CLEAT_PROF As String = "1x4"
Public Const MAX_STOCK_LEN As Double = 144

Public Type CrateGeom
    palletOnly As Boolean
    prodL As Double
    prodW As Double
    prodH As Double
    gap As Double
    topGap As Double
    botGap As Double
    maxHdrSp As Double
    stringerProf As String
    stringerQty As Long
    topDeck As String
    topQtyIn As Long
    botDeck As String
    botQtyIn As Long
    hasWalls As Boolean
    hasLid As Boolean
    hasFloor As Boolean
    wallMat As String
    lidMat As String
    floorMat As String
    cL As Double
    cW As Double
    cH As Double
    Lo As Double
    Wo As Double
    Ho As Double
    s As Double
    lidT As Double
    floorT As Double
    d As Double
    f As Double
    ld As Double
    lf As Double
    strT As Double
    strF As Double
    botT As Double
    botF As Double
    topT As Double
    topF As Double
    hdrT As Double
    hdrF As Double
    zSkidTop As Double
    zHdrTop As Double
    zDeckTop As Double
    zF As Double
    zClearTop As Double
    zT As Double
    Hf As Double
    longIsX As Boolean
    A As Double
    B As Double
    topQty As Long
    botQty As Long
    nHdr As Long
    hdrPos(1 To 100) As Double
    nLid As Long
    lidPos(1 To 100) As Double
    railCut As Double
    stileCut As Double
    postCut As Double
    sideDiagCut As Double
    endDiagCut As Double
    sideCleatCut As Double
    endCleatCut As Double
    lidHdrCut As Double
    frameOk As Boolean
    warn As String
    bOff As Double
    Ab As Double
    Bb As Double
    gcSet As Boolean
    gc As Double
    nailSet As Boolean
    nailSp As Double
    koSet As Boolean
    ko As Double
    stagSet As Boolean
    stag As Double
    lamProf As String
    lamSkid As Boolean
    lamN As Long
    lamT As Double
    zWallLong As Double
    zWallShort As Double
    lapLong As Boolean
    lapShort As Boolean
    nailsLong As Long
    nailsShort As Long
End Type

' --- actual lumber sizes (inches) ---
Public Function ProfThick(ByVal key As String) As Double
    Select Case LCase$(Replace(Replace(key, " ", ""), ChrW(215), "x"))
        Case "1x4", "1x6": ProfThick = 0.75
        Case "2x3", "2x4", "2x6": ProfThick = 1.5
        Case "4x4", "4x6": ProfThick = 3.5
        Case Else: ProfThick = 1.5
    End Select
End Function

Public Function ProfFace(ByVal key As String) As Double
    Select Case LCase$(Replace(Replace(key, " ", ""), ChrW(215), "x"))
        Case "1x4": ProfFace = 3.5
        Case "1x6": ProfFace = 5.5
        Case "2x3": ProfFace = 2.5
        Case "2x4": ProfFace = 3.5
        Case "2x6": ProfFace = 5.5
        Case "4x4": ProfFace = 3.5
        Case "4x6": ProfFace = 5.5
        Case Else: ProfFace = 3.5
    End Select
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
    Dim st As Worksheet, r As Long, a As Double, b As Double, best As Double
    On Error Resume Next
    Set st = ThisWorkbook.Worksheets("Stock Sheets")
    If st Is Nothing Then Exit Function
    For r = 5 To 54
        If UCase$(Trim$(CStr(st.Cells(r, 1).Value & ""))) = UCase$(Trim$(mat)) And _
           UCase$(Trim$(CStr(st.Cells(r, 4).Value & ""))) = "YES" Then
            a = Val(st.Cells(r, 2).Value & ""): b = Val(st.Cells(r, 3).Value & "")
            If a * b > 0 Then
                If Application.WorksheetFunction.Max(a, b) > best Then best = Application.WorksheetFunction.Max(a, b)
            End If
        End If
    Next r
    SheetLongSide = best
End Function

' Up to 2 decimals without a dangling decimal point (Format "0.##" leaves "24.").
Public Function NumTxt(ByVal v As Double) As String
    Dim t As String
    t = Format(v, "0.##")
    If Right$(t, 1) = "." Or Right$(t, 1) = "," Then t = Left$(t, Len(t) - 1)
    NumTxt = t
End Function

Public Sub AddWarn(ByRef g As CrateGeom, ByVal msg As String)
    If Len(g.warn) > 0 Then g.warn = g.warn & " | "
    g.warn = g.warn & msg
End Sub

Public Function CeilDiv(ByVal a As Double, ByVal b As Double) As Long
    CeilDiv = Int(a / b + 0.999999)
End Function

' Sheet joints parallel to the headers (every sheetLen along the long axis) must land on a header face.
Private Sub CheckSheetJoints(ByRef g As CrateGeom, ByVal what As String, ByVal mat As String, _
    ByRef pos() As Double, ByVal n As Long, ByVal face As Double, ByVal startA As Double, ByVal lenA As Double)
    Dim sl As Double, j As Double, k As Long, ok As Boolean, bad As String
    sl = SheetLongSide(mat)
    If sl <= 0 Or lenA <= sl + 0.001 Then Exit Sub
    j = startA + sl
    Do While j < startA + lenA - 0.001
        ok = False
        For k = 1 To n
            If Abs(pos(k) - j) <= face / 2# + 0.001 Then ok = True: Exit For
        Next k
        If Not ok Then bad = bad & IIf(Len(bad) > 0, ", ", "") & NumTxt(j)
        j = j + sl
    Loop
    If Len(bad) > 0 Then AddWarn g, what & " sheet edge at " & bad & " in (along " & IIf(g.longIsX, "L", "W") & ") does not land on a header"
End Sub

Public Sub ComputeCrateGeom(ByRef g As CrateGeom)
    Dim i As Long, n As Long, span As Double, nInt As Long
    g.warn = ""
    g.strT = ProfThick(g.stringerProf): g.strF = ProfFace(g.stringerProf)
    If Len(g.botDeck) > 0 Then
        g.botT = ProfThick(g.botDeck): g.botF = ProfFace(g.botDeck)
    Else
        g.botT = 0: g.botF = 0
    End If
    If Len(g.topDeck) > 0 Then
        g.topT = ProfThick(g.topDeck): g.topF = ProfFace(g.topDeck)
    Else
        g.topT = 0: g.topF = 0
    End If
    g.d = ProfThick(FRAME_PROF): g.f = ProfFace(FRAME_PROF)
    g.ld = ProfFace(LID_HDR_PROF): g.lf = ProfThick(LID_HDR_PROF)
    g.hdrT = g.strT: g.hdrF = g.strF

    g.cL = g.prodL + 2# * g.gap
    g.cW = g.prodW + 2# * g.gap
    If g.palletOnly Then
        g.cH = 0: g.hasWalls = False: g.hasLid = False
    Else
        g.cH = g.prodH + g.topGap + g.botGap
    End If
    If g.hasWalls Then g.s = PanelThick(g.wallMat) Else g.s = 0
    If g.hasLid Then g.lidT = PanelThick(g.lidMat) Else g.lidT = 0
    If g.hasFloor Then g.floorT = PanelThick(g.floorMat) Else g.floorT = 0

    If g.palletOnly Then
        g.Lo = g.cL: g.Wo = g.cW
    Else
        g.Lo = g.cL + 2# * (g.d + g.s)
        g.Wo = g.cW + 2# * (g.d + g.s)
    End If
    g.longIsX = (g.Lo >= g.Wo)
    If g.longIsX Then
        g.A = g.Lo: g.B = g.Wo
    Else
        g.A = g.Wo: g.B = g.Lo
    End If
    ' With walls the base sits inside the sheathing, so the sheathing can lap the perimeter base members.
    If g.hasWalls And Not g.palletOnly Then g.bOff = g.s Else g.bOff = 0
    g.Ab = g.A - 2# * g.bOff
    g.Bb = g.B - 2# * g.bOff
    PlanLaminatedSkid g

    g.zSkidTop = g.botT + g.strT
    If g.botQtyIn >= 1 Then g.botQty = g.botQtyIn Else g.botQty = Application.Max(3, Int(g.Ab / Application.Max(g.botF, 0.1) + 0.0000001))
    If Len(g.botDeck) = 0 Then g.botQty = 0

    If g.palletOnly Then
        g.zHdrTop = g.zSkidTop
        g.nHdr = 0
        If g.topQtyIn >= 1 Then g.topQty = g.topQtyIn Else g.topQty = Application.Max(2, Int(g.A / Application.Max(g.topF, 0.1) + 0.0000001))
        If Len(g.topDeck) = 0 Then g.topQty = 0
        If g.topQty > 0 And g.stringerQty < 2 Then AddWarn g, "Top deck boards bear on fewer than 2 stringers"
        g.zDeckTop = g.zHdrTop + g.topT
        g.zF = g.zDeckTop + g.floorT
        g.zClearTop = g.zF: g.zT = g.zF: g.Hf = 0
        g.Ho = g.zF
        g.frameOk = False
        Exit Sub
    End If

    ' Floor headers span the short axis, end headers flush with the ends, intermediates to max spacing.
    span = g.Ab - g.hdrF
    If g.maxHdrSp > 0 Then
        nInt = CeilDiv(span, g.maxHdrSp) - 1
        If nInt < 0 Then nInt = 0
    Else
        nInt = 0
        AddWarn g, "Max top header spacing (K10) is blank: floor has end headers only, lid uses 2 intermediate headers - enter the shop standard"
    End If
    n = 2 + nInt
    If n > 100 Then n = 100
    g.nHdr = n
    For i = 1 To n
        g.hdrPos(i) = g.bOff + g.hdrF / 2# + span * (i - 1) / (n - 1)
    Next i
    g.zHdrTop = g.zSkidTop + g.hdrT

    ' Top deck boards run along the long axis (perpendicular to headers), spaced across the short axis.
    If g.topQtyIn >= 1 Then g.topQty = g.topQtyIn Else g.topQty = Application.Max(2, Int(g.Bb / Application.Max(g.topF, 0.1) + 0.0000001))
    If Len(g.topDeck) = 0 Then g.topQty = 0
    ' Deck boards run the full long axis, so each one crosses every floor header.
    If g.topQty > 0 And g.nHdr < 2 Then AddWarn g, "Top deck boards bear on fewer than 2 floor headers"
    g.zDeckTop = g.zHdrTop + g.topT
    g.zF = g.zDeckTop + g.floorT
    g.zClearTop = g.zF + g.cH
    If g.hasLid Then g.zT = g.zClearTop + g.ld Else g.zT = g.zClearTop
    g.Hf = g.zT - g.zF
    g.Ho = g.zT + g.lidT

    ' Lid headers: top frame members at each long-axis end act as end headers; intermediates to max spacing.
    g.nLid = 0
    If g.hasLid Then
        span = g.A - 2# * g.s - g.d
        If g.maxHdrSp > 0 Then
            nInt = CeilDiv(span, g.maxHdrSp) - 1
            If nInt < 0 Then nInt = 0
        Else
            nInt = 2
        End If
        If nInt > 100 Then nInt = 100
        g.nLid = nInt
        For i = 1 To nInt
            g.lidPos(i) = g.s + g.d / 2# + span * i / (nInt + 1)
        Next i
        If g.longIsX Then g.lidHdrCut = g.cW Else g.lidHdrCut = g.cL
    End If

    g.railCut = g.cL
    g.stileCut = g.cW + 2# * g.d - 2# * g.f
    If g.stileCut < 1 Then g.stileCut = g.cW
    g.postCut = g.Hf
    g.frameOk = (g.Hf - 2# * g.f >= 1)
    If g.frameOk Then
        g.sideDiagCut = Round(Sqr(g.railCut ^ 2 + (g.Hf - 2# * g.f) ^ 2), 2)
        g.endDiagCut = Round(Sqr(g.stileCut ^ 2 + (g.Hf - 2# * g.f) ^ 2), 2)
        g.sideCleatCut = g.Hf - 2# * g.f
    Else
        AddWarn g, "Frame height " & NumTxt(g.Hf) & " in is too short for top and bottom 2x4 rails - no cleats/diagonals"
    End If
    g.endCleatCut = g.stileCut

    If g.hasFloor And g.topQty = 0 Then
        CheckSheetJoints g, "Floor", g.floorMat, g.hdrPos, g.nHdr, g.hdrF, g.bOff, g.Ab
    End If
    If g.hasWalls Then WallBase g
    If g.hasLid Then
        Dim lp() As Double, k As Long
        ReDim lp(1 To g.nLid + 2)
        lp(1) = g.s + g.d / 2#
        For k = 1 To g.nLid: lp(k + 1) = g.lidPos(k): Next k
        lp(g.nLid + 2) = g.A - g.s - g.d / 2#
        CheckSheetJoints g, "Lid", g.lidMat, lp, g.nLid + 2, g.lf, 0, g.A
    End If
End Sub

' Sheathing laps the outer face of the perimeter base member below the floor: walls along the long axis
' lap the outer skids, walls along the short axis lap the end headers (the fork openings under the end
' headers stay clear). The bottom edge is flush with the member bottom, never below the ground clearance.
Private Sub WallBase(ByRef g As CrateGeom)
    g.zWallLong = WallBottom(g, g.botT, g.zSkidTop, g.lapLong)
    g.zWallShort = WallBottom(g, g.zSkidTop, g.zHdrTop, g.lapShort)
    If Not g.gcSet Then
        AddWarn g, ShopLabel("GroundClear") & " is blank: " & IIf(g.botT <= 0.0001, _
            "the skids sit on the ground, so the sheathing along the skids stops at the skid top (no lap on the skids)", _
            "the sheathing along the skids is flush with the skid bottom, " & NumTxt(g.botT) & " in above the ground") & _
            "; end sheathing is flush with the end header bottom - enter the shop standard"
    Else
        If Not g.lapLong Then AddWarn g, "Ground clearance " & NumTxt(g.gc) & " in is at or above the skid top (" & _
            NumTxt(g.zSkidTop) & " in): the sheathing along the skids does not lap them"
        If Not g.lapShort Then AddWarn g, "Ground clearance " & NumTxt(g.gc) & " in is at or above the end header top (" & _
            NumTxt(g.zHdrTop) & " in): the end sheathing does not lap the end headers"
    End If
    g.nailsLong = 0: g.nailsShort = 0
    If g.nailSet Then
        If g.lapLong Then g.nailsLong = CeilDiv(g.Ab, g.nailSp) + 1
        If g.lapShort Then g.nailsShort = CeilDiv(g.Bb, g.nailSp) + 1
    ElseIf g.lapLong Or g.lapShort Then
        AddWarn g, ShopLabel("BaseNailSpacing") & " is blank: no nail count for the sheathing-to-base nail line - enter the shop standard"
    End If
End Sub

Private Function WallBottom(ByRef g As CrateGeom, ByVal memBot As Double, ByVal memTop As Double, ByRef lapped As Boolean) As Double
    Dim z As Double
    If g.gcSet Then
        z = memBot
        If g.gc > z Then z = g.gc
    ElseIf memBot > 0.0001 Then
        z = memBot
    Else
        z = memTop
    End If
    If z > memTop Then z = memTop
    If z > g.zF Then z = g.zF
    lapped = (z < memTop - 0.0001)
    WallBottom = z
End Function

' Bottom edge (z) of the side walls (along X) and end walls (along Y).
Public Function SideWallBottom(ByRef g As CrateGeom) As Double
    If g.longIsX Then SideWallBottom = g.zWallLong Else SideWallBottom = g.zWallShort
End Function

Public Function EndWallBottom(ByRef g As CrateGeom) As Double
    If g.longIsX Then EndWallBottom = g.zWallShort Else EndWallBottom = g.zWallLong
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
                "Length", "Description", "FaceIn", "ThickIn", "ThickAxis", "SpliceID")
    For i = 0 To UBound(hdr)
        sh.Cells(1, i + 1).Value = hdr(i)
    Next i
    sh.Range("A1:P1").Font.Bold = True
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
    ByVal desc As String, ByVal faceIn As Double, ByVal thickIn As Double, ByVal thickAxis As String, _
    Optional ByVal spliceId As String = "")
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
    sh.Cells(row, 13).Value = Round(faceIn, 4)
    sh.Cells(row, 14).Value = Round(thickIn, 4)
    sh.Cells(row, 15).Value = thickAxis
    If Len(spliceId) > 0 Then sh.Cells(row, 16).Value = spliceId
    row = row + 1
End Sub

' Member idx of BOM line key; a spliced member (Splices.SpliceJoint) is written as its two cut pieces.
Private Sub AddM(ByRef sh As Worksheet, ByRef row As Long, ByRef seq As Long, _
    ByVal key As String, ByVal idx As Long, ByVal group As String, ByVal prof As String, _
    ByVal x1 As Double, ByVal y1 As Double, ByVal z1 As Double, _
    ByVal x2 As Double, ByVal y2 As Double, ByVal z2 As Double, _
    ByVal desc As String, ByVal faceIn As Double, ByVal thickIn As Double, ByVal thickAxis As String)
    Dim u As Double, id As String, L As Double, t As Double, xm As Double, ym As Double, zm As Double
    If SpliceJoint(key, idx, u, id) Then
        L = Sqr((x2 - x1) ^ 2 + (y2 - y1) ^ 2 + (z2 - z1) ^ 2)
        If L > 0 And u > 0 And u < L Then
            t = u / L
            xm = x1 + (x2 - x1) * t: ym = y1 + (y2 - y1) * t: zm = z1 + (z2 - z1) * t
            AddMember sh, row, seq, group, prof, x1, y1, z1, xm, ym, zm, desc & " pc 1/2", faceIn, thickIn, thickAxis, id
            AddMember sh, row, seq, group, prof, xm, ym, zm, x2, y2, z2, desc & " pc 2/2", faceIn, thickIn, thickAxis, id
            Exit Sub
        End If
    End If
    AddMember sh, row, seq, group, prof, x1, y1, z1, x2, y2, z2, desc, faceIn, thickIn, thickAxis
End Sub

' Base members are laid out on (a = long axis, b = short axis) and mapped to X/Y here.
Private Sub AddBase(ByRef g As CrateGeom, ByRef sh As Worksheet, ByRef row As Long, ByRef seq As Long, _
    ByVal key As String, ByVal idx As Long, ByVal group As String, ByVal prof As String, _
    ByVal a1 As Double, ByVal b1 As Double, ByVal z1 As Double, _
    ByVal a2 As Double, ByVal b2 As Double, ByVal z2 As Double, _
    ByVal desc As String, ByVal faceIn As Double, ByVal thickIn As Double, ByVal thickAxisAB As String, _
    Optional ByVal spliceId As String = "")
    Dim ax As String
    Select Case thickAxisAB
        Case "A": If g.longIsX Then ax = "X" Else ax = "Y"
        Case "B": If g.longIsX Then ax = "Y" Else ax = "X"
        Case Else: ax = thickAxisAB
    End Select
    If Len(spliceId) > 0 Then
        If g.longIsX Then
            AddMember sh, row, seq, group, prof, a1, b1, z1, a2, b2, z2, desc, faceIn, thickIn, ax, spliceId
        Else
            AddMember sh, row, seq, group, prof, b1, a1, z1, b2, a2, z2, desc, faceIn, thickIn, ax, spliceId
        End If
    ElseIf g.longIsX Then
        AddM sh, row, seq, key, idx, group, prof, a1, b1, z1, a2, b2, z2, desc, faceIn, thickIn, ax
    Else
        AddM sh, row, seq, key, idx, group, prof, b1, a1, z1, b2, a2, z2, desc, faceIn, thickIn, ax
    End If
End Sub

Public Function SpacedY(ByVal i As Long, ByVal n As Long, ByVal W As Double, ByVal face As Double) As Double
    If n <= 1 Then
        SpacedY = W / 2#
    Else
        SpacedY = face / 2# + (i - 1) * (W - face) / (n - 1)
    End If
End Function

' Build placement rows matching GenerateCrateFromSize lumber + panel BOM (same CrateGeom).
Public Sub WriteSWExportPlacement(ByRef g As CrateGeom)
    Dim sh As Worksheet
    Dim row As Long, seq As Long, i As Long
    Dim a As Double, b As Double, x As Double, y As Double, z As Double
    Dim xb0 As Double, xb1 As Double, yb0 As Double, yb1 As Double
    Dim zb As Double, zt As Double, ct As Double, cf As Double, zs As Double, ze As Double
    Dim j As Long, k As Long, a0 As Double, bj As Double, pc As Double, o As Double

    EnsureSWExportSheet sh
    row = 2: seq = 0
    o = g.bOff

    If Len(g.botDeck) > 0 And g.botQty > 0 Then
        For i = 1 To g.botQty
            a = o + SpacedY(i, g.botQty, g.Ab, g.botF)
            AddBase g, sh, row, seq, "BottomDeck", i, "BottomDeck", g.botDeck, a, o, g.botT / 2#, a, g.B - o, g.botT / 2#, _
                "Bottom deck board " & g.botDeck, g.botF, g.botT, "Z"
        Next i
    End If

    z = g.botT + g.strT / 2#
    For i = 1 To g.stringerQty
        b = o + SpacedY(i, g.stringerQty, g.Bb, g.strF)
        If g.lamSkid Then
            ' Built-up skid: layers on edge side by side (thickness across B), each cut to its staggered pieces
            For j = 1 To g.lamN
                bj = b - g.strF / 2# + g.lamT * (j - 0.5)
                a0 = o
                For k = 1 To LamPieceCount()
                    pc = LamPieceLen(j, k)
                    AddBase g, sh, row, seq, "", 0, "Stringer", g.lamProf, a0, bj, z, a0 + pc, bj, z, _
                        "Laminated skid layer " & g.lamProf, ProfFace(g.lamProf), g.lamT, "B", "LAM" & i
                    a0 = a0 + pc
                Next k
            Next j
        Else
            AddBase g, sh, row, seq, "Stringer", i, "Stringer", g.stringerProf, o, b, z, g.A - o, b, z, _
                "Stringer " & g.stringerProf, g.strF, g.strT, "Z"
        End If
    Next i

    If g.palletOnly Then
        If Len(g.topDeck) > 0 And g.topQty > 0 Then
            z = g.zSkidTop + g.topT / 2#
            For i = 1 To g.topQty
                a = SpacedY(i, g.topQty, g.A, g.topF)
                AddBase g, sh, row, seq, "TopDeck", i, "TopDeck", g.topDeck, a, 0, z, a, g.B, z, "Top deck board " & g.topDeck, g.topF, g.topT, "Z"
            Next i
        End If
        If g.hasFloor Then
            z = g.zDeckTop + g.floorT / 2#
            AddMember sh, row, seq, "PanelFloor", g.floorMat, 0, 0, z, g.Lo, g.Wo, z, "Top deck panel " & g.floorMat, g.B, g.floorT, "Z"
        End If
        WritePlacementCsv sh
        RefreshCrateLayout
        ClearExportStale
        Exit Sub
    End If

    ' Floor headers across the skids (span the short axis)
    z = g.zSkidTop + g.hdrT / 2#
    For i = 1 To g.nHdr
        AddBase g, sh, row, seq, "BottomEnd", i, "BottomEnd", g.stringerProf, g.hdrPos(i), o, z, g.hdrPos(i), g.B - o, z, _
            "Floor header " & g.stringerProf, g.hdrF, g.hdrT, "Z"
    Next i

    ' Top deck boards along the long axis, crossing every header
    If Len(g.topDeck) > 0 And g.topQty > 0 Then
        z = g.zHdrTop + g.topT / 2#
        For i = 1 To g.topQty
            b = o + SpacedY(i, g.topQty, g.Bb, g.topF)
            AddBase g, sh, row, seq, "TopDeck", i, "TopDeck", g.topDeck, o, b, z, g.A - o, b, z, "Top deck board " & g.topDeck, g.topF, g.topT, "Z"
        Next i
    End If
    If g.hasFloor Then
        z = g.zDeckTop + g.floorT / 2#
        AddMember sh, row, seq, "PanelFloor", g.floorMat, o, o, z, g.Lo - o, g.Wo - o, z, "Floor panel " & g.floorMat, g.B - 2# * o, g.floorT, "Z"
    End If

    ' Wall frames: flat 2x4, thickness across the wall band, face in the wall plane
    xb0 = g.s + g.d / 2#: xb1 = g.Lo - g.s - g.d / 2#
    yb0 = g.s + g.d / 2#: yb1 = g.Wo - g.s - g.d / 2#
    zb = g.zF + g.f / 2#: zt = g.zT - g.f / 2#

    AddM sh, row, seq, "BottomRail", 1, "BottomRail", FRAME_PROF, g.s + g.d, yb0, zb, g.Lo - g.s - g.d, yb0, zb, "Bottom rail " & FRAME_PROF, g.f, g.d, "Y"
    AddM sh, row, seq, "BottomRail", 2, "BottomRail", FRAME_PROF, g.s + g.d, yb1, zb, g.Lo - g.s - g.d, yb1, zb, "Bottom rail " & FRAME_PROF, g.f, g.d, "Y"
    AddM sh, row, seq, "BottomStile", 1, "BottomStile", FRAME_PROF, xb0, g.s + g.f, zb, xb0, g.Wo - g.s - g.f, zb, "Bottom stile " & FRAME_PROF, g.f, g.d, "X"
    AddM sh, row, seq, "BottomStile", 2, "BottomStile", FRAME_PROF, xb1, g.s + g.f, zb, xb1, g.Wo - g.s - g.f, zb, "Bottom stile " & FRAME_PROF, g.f, g.d, "X"

    AddM sh, row, seq, "CornerPost", 1, "CornerPost", FRAME_PROF, xb0, g.s + g.f / 2#, g.zF, xb0, g.s + g.f / 2#, g.zT, "Corner post " & FRAME_PROF, g.f, g.d, "X"
    AddM sh, row, seq, "CornerPost", 2, "CornerPost", FRAME_PROF, xb0, g.Wo - g.s - g.f / 2#, g.zF, xb0, g.Wo - g.s - g.f / 2#, g.zT, "Corner post " & FRAME_PROF, g.f, g.d, "X"
    AddM sh, row, seq, "CornerPost", 3, "CornerPost", FRAME_PROF, xb1, g.s + g.f / 2#, g.zF, xb1, g.s + g.f / 2#, g.zT, "Corner post " & FRAME_PROF, g.f, g.d, "X"
    AddM sh, row, seq, "CornerPost", 4, "CornerPost", FRAME_PROF, xb1, g.Wo - g.s - g.f / 2#, g.zF, xb1, g.Wo - g.s - g.f / 2#, g.zT, "Corner post " & FRAME_PROF, g.f, g.d, "X"

    AddM sh, row, seq, "TopRail", 1, "TopRail", FRAME_PROF, g.s + g.d, yb0, zt, g.Lo - g.s - g.d, yb0, zt, "Top rail " & FRAME_PROF, g.f, g.d, "Y"
    AddM sh, row, seq, "TopRail", 2, "TopRail", FRAME_PROF, g.s + g.d, yb1, zt, g.Lo - g.s - g.d, yb1, zt, "Top rail " & FRAME_PROF, g.f, g.d, "Y"
    AddM sh, row, seq, "TopStile", 1, "TopStile", FRAME_PROF, xb0, g.s + g.f, zt, xb0, g.Wo - g.s - g.f, zt, "Top stile " & FRAME_PROF, g.f, g.d, "X"
    AddM sh, row, seq, "TopStile", 2, "TopStile", FRAME_PROF, xb1, g.s + g.f, zt, xb1, g.Wo - g.s - g.f, zt, "Top stile " & FRAME_PROF, g.f, g.d, "X"

    If g.frameOk Then
        If Not g.hasWalls Then
            ' Open crate: diagonals brace the frame (sheathing provides racking when walls exist)
            AddM sh, row, seq, "SideDiag", 1, "SideDiag", FRAME_PROF, g.s + g.d, yb0, g.zF + g.f, g.Lo - g.s - g.d, yb0, g.zT - g.f, "Side diagonal " & FRAME_PROF, g.f, g.d, "Y"
            AddM sh, row, seq, "SideDiag", 2, "SideDiag", FRAME_PROF, g.s + g.d, yb1, g.zF + g.f, g.Lo - g.s - g.d, yb1, g.zT - g.f, "Side diagonal " & FRAME_PROF, g.f, g.d, "Y"
            AddM sh, row, seq, "EndDiag", 1, "EndDiag", FRAME_PROF, xb0, g.s + g.f, g.zF + g.f, xb0, g.Wo - g.s - g.f, g.zT - g.f, "End diagonal " & FRAME_PROF, g.f, g.d, "X"
            AddM sh, row, seq, "EndDiag", 2, "EndDiag", FRAME_PROF, xb1, g.s + g.f, g.zF + g.f, xb1, g.Wo - g.s - g.f, g.zT - g.f, "End diagonal " & FRAME_PROF, g.f, g.d, "X"
        Else
            ' Cleats stiffen the sheathing: flat against its inside face, within the frame band
            ct = ProfThick(CLEAT_PROF): cf = ProfFace(CLEAT_PROF)
            For i = 1 To 2
                x = g.Lo * i / 3#
                AddM sh, row, seq, "SideCleat", 2 * i - 1, "SideCleat", CLEAT_PROF, x, g.s + ct / 2#, g.zF + g.f, x, g.s + ct / 2#, g.zT - g.f, "Side cleat " & CLEAT_PROF, cf, ct, "Y"
                AddM sh, row, seq, "SideCleat", 2 * i, "SideCleat", CLEAT_PROF, x, g.Wo - g.s - ct / 2#, g.zF + g.f, x, g.Wo - g.s - ct / 2#, g.zT - g.f, "Side cleat " & CLEAT_PROF, cf, ct, "Y"
            Next i
            For i = 1 To 2
                z = g.zF + g.Hf * i / 3#
                AddM sh, row, seq, "EndCleat", 2 * i - 1, "EndCleat", CLEAT_PROF, g.s + ct / 2#, g.s + g.f, z, g.s + ct / 2#, g.Wo - g.s - g.f, z, "End cleat " & CLEAT_PROF, cf, ct, "X"
                AddM sh, row, seq, "EndCleat", 2 * i, "EndCleat", CLEAT_PROF, g.Lo - g.s - ct / 2#, g.s + g.f, z, g.Lo - g.s - ct / 2#, g.Wo - g.s - g.f, z, "End cleat " & CLEAT_PROF, cf, ct, "X"
            Next i
        End If
    End If

    ' Lid headers on edge above the clear height, spanning the short axis between the frame bands
    If g.hasLid Then
        z = g.zClearTop + g.ld / 2#
        For i = 1 To g.nLid
            a = g.lidPos(i)
            AddBase g, sh, row, seq, "LidBrace", i, "LidBrace", LID_HDR_PROF, a, g.s + g.d, z, a, g.B - g.s - g.d, z, "Lid header " & LID_HDR_PROF, g.ld, g.lf, "A"
        Next i
    End If

    ' Sheathing runs from its bottom edge (lapping the perimeter base member) to the frame top
    If g.hasWalls Then
        zs = SideWallBottom(g): ze = EndWallBottom(g)
        AddMember sh, row, seq, "PanelWall", g.wallMat, 0, g.s / 2#, zs, g.Lo, g.s / 2#, g.zT, "Side wall " & g.wallMat, g.zT - zs, g.s, "Y"
        AddMember sh, row, seq, "PanelWall", g.wallMat, 0, g.Wo - g.s / 2#, zs, g.Lo, g.Wo - g.s / 2#, g.zT, "Side wall " & g.wallMat, g.zT - zs, g.s, "Y"
        AddMember sh, row, seq, "PanelWall", g.wallMat, g.s / 2#, g.s, ze, g.s / 2#, g.Wo - g.s, g.zT, "End wall " & g.wallMat, g.zT - ze, g.s, "X"
        AddMember sh, row, seq, "PanelWall", g.wallMat, g.Lo - g.s / 2#, g.s, ze, g.Lo - g.s / 2#, g.Wo - g.s, g.zT, "End wall " & g.wallMat, g.zT - ze, g.s, "X"
    End If
    If g.hasLid Then
        z = g.zT + g.lidT / 2#
        AddMember sh, row, seq, "PanelLid", g.lidMat, 0, 0, z, g.Lo, g.Wo, z, "Lid panel " & g.lidMat, g.B, g.lidT, "Z"
    End If

    WritePlacementCsv sh
    RefreshCrateLayout
    ClearExportStale
End Sub

Public Sub WritePlacementCsv(ByVal sh As Worksheet)
    Dim fso As Object, ts As Object, folder As String, path As String
    Dim r As Long, last As Long, c As Long, lastCol As Long
    Dim line As String
    On Error Resume Next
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
    WriteRootPointers fso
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
                    " in stock length - needs a splice (cut list uses " & n & " pieces of " & NumTxt(Round(cut / n, 3)) & " in)"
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
