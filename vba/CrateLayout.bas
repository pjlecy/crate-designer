Option Explicit

' Orthographic Top / Front / Side preview of SW Export lumber (SolidWorks preview)

Private Const SHAPE_PREFIX As String = "CrateLay"
Private Const msoShapeRectangle As Long = 1

Private Function LayProfThick(ByVal key As String) As Double
    LayProfThick = ProfThick(key)
End Function

Private Function LayProfFace(ByVal key As String) As Double
    LayProfFace = ProfFace(key)
End Function

Private Function GroupColor(ByVal group As String) As Long
    Select Case LCase$(group)
        Case "skid": GroupColor = RGB(120, 53, 15)
        Case "stringer": GroupColor = RGB(146, 64, 14)
        Case "deck", "deckfiller", "paneldeck": GroupColor = RGB(180, 83, 9)
        Case "deckblock": GroupColor = RGB(146, 64, 14)
        Case "siderail", "endrail": GroupColor = RGB(37, 99, 235)
        Case "sidevert", "endvert": GroupColor = RGB(30, 64, 175)
        Case "lidcleat", "lidcross": GroupColor = RGB(22, 163, 74)
        Case "lidjoist": GroupColor = RGB(234, 88, 12)
        Case "diag": GroupColor = RGB(124, 58, 237)
        Case "panelside", "panelend": GroupColor = RGB(148, 163, 184)   ' slate panel
        Case "panellid": GroupColor = RGB(125, 211, 252)    ' light blue lid
        Case Else: GroupColor = RGB(100, 116, 139)
    End Select
End Function

Private Function InferStyleFromExport(ByVal sw As Worksheet, ByVal last As Long) As String
    Dim r As Long, g As String
    Dim hasWall As Boolean, hasLid As Boolean, hasDiag As Boolean, hasFrame As Boolean, hasJoist As Boolean
    For r = 2 To last
        g = LCase$(CStr(sw.Cells(r, 2).Value & ""))
        If g = "panelside" Or g = "panelend" Then hasWall = True
        If g = "panellid" Then hasLid = True
        If g = "diag" Then hasDiag = True
        If g = "siderail" Then hasFrame = True
        If g = "lidjoist" Then hasJoist = True
    Next r
    If Not hasFrame Then
        InferStyleFromExport = "House-style pallet (skids, stringers, deck)"
    ElseIf hasWall And hasLid Then
        InferStyleFromExport = "House-style crate (sheathed, lid)"
    ElseIf hasWall Then
        InferStyleFromExport = "House-style crate (sheathed, no lid)"
    ElseIf hasLid Then
        InferStyleFromExport = "House-style open frame + lid"
    Else
        InferStyleFromExport = "House-style open frame"
    End If
    If hasDiag Then InferStyleFromExport = InferStyleFromExport & " + diagonals"
    If hasJoist Then InferStyleFromExport = InferStyleFromExport & " + stackable-lid joists"
End Function

Private Sub ClearLayoutShapes(ByVal ws As Worksheet)
    Dim i As Long
    Dim shp As Shape
    On Error Resume Next
    For i = ws.Shapes.Count To 1 Step -1
        Set shp = ws.Shapes(i)
        If left$(shp.Name, Len(SHAPE_PREFIX)) = SHAPE_PREFIX Then shp.Delete
    Next i
    On Error GoTo 0
End Sub

Private Sub EnsureLayoutSheet(ByRef ws As Worksheet)
    Dim afterWs As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Layout")
    On Error GoTo 0
    If ws Is Nothing Then
        On Error Resume Next
        Set afterWs = ThisWorkbook.Worksheets("Cut List")
        On Error GoTo 0
        If afterWs Is Nothing Then
            Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        Else
            Set ws = ThisWorkbook.Worksheets.Add(After:=afterWs)
        End If
        ws.Name = "Layout"
    End If
    ws.Visible = xlSheetVisible
End Sub

Private Sub FormatLayoutSheet(ByVal ws As Worksheet)
    On Error Resume Next
    ws.Cells.Clear
    ClearLayoutShapes ws
    ws.Range("A1").Value = "CRATE / PALLET LAYOUT " & ChrW(8212) & " preview, verify in SolidWorks"
    ws.Range("A1").Font.Size = 16
    ws.Range("A1").Font.Bold = True
    ws.Range("A2").Value = "House-style crate from Generate: skids across W, stringers along L, deck; side walls wrap the ends; 2x4 frames outside the sheathing; lid cleats on top."
    ws.Range("A2").Font.Size = 9
    ws.Range("A2").Font.Color = RGB(71, 85, 105)
    ws.Range("A3").Value = "Status:"
    ws.Range("B3").Value = "Run Generate on Designer Calculator"
    ws.Range("A4").Value = "Size (L" & ChrW(215) & "W" & ChrW(215) & "H in):"
    ws.Range("A5").Value = "Members:"
    ws.Range("A6").Value = "Style:"
    ws.Range("A7").Value = "Legend"
    ws.Range("A7").Font.Bold = True
    ws.Range("A8").Value = "Skid (2x6 plies / 4x6)"
    ws.Range("B8").Interior.Color = GroupColor("Skid")
    ws.Range("A9").Value = "Stringer"
    ws.Range("B9").Interior.Color = GroupColor("Stringer")
    ws.Range("A10").Value = "Deck (boards, filler or sheet)"
    ws.Range("B10").Interior.Color = GroupColor("Deck")
    ws.Range("A11").Value = "Wall rails"
    ws.Range("B11").Interior.Color = GroupColor("SideRail")
    ws.Range("A12").Value = "Wall verticals"
    ws.Range("B12").Interior.Color = GroupColor("SideVert")
    ws.Range("A13").Value = "Lid cleats"
    ws.Range("B13").Interior.Color = GroupColor("LidCleat")
    ws.Range("A14").Value = "Lid joist / diagonal"
    ws.Range("B14").Interior.Color = GroupColor("LidJoist")
    ws.Range("A15").Value = "Wall panel"
    ws.Range("B15").Interior.Color = GroupColor("PanelSide")
    ws.Range("A16").Value = "Lid panel"
    ws.Range("B16").Interior.Color = GroupColor("PanelLid")
    ws.Columns("A").ColumnWidth = 22
    ws.Columns("B").ColumnWidth = 6
    ws.Range("D3").Value = "TOP (X" & ChrW(8211) & "Y)  looking down  |  +X right, +Y up"
    ws.Range("D3").Font.Bold = True
    ws.Range("D28").Value = "FRONT (X" & ChrW(8211) & "Z)  length elevation  |  +X right, +Z up"
    ws.Range("D28").Font.Bold = True
    ws.Range("P3").Value = "SIDE (Y" & ChrW(8211) & "Z)  width elevation  |  +Y right, +Z up"
    ws.Range("P3").Font.Bold = True
    On Error GoTo 0
End Sub

Private Function AddBar(ByVal ws As Worksheet, ByVal idx As Long, _
    ByVal leftPt As Double, ByVal topPt As Double, _
    ByVal widthPt As Double, ByVal heightPt As Double, _
    ByVal fillRgb As Long) As Shape
    Dim shp As Shape
    If widthPt < 0.8 Then widthPt = 0.8
    If heightPt < 0.8 Then heightPt = 0.8
    Set shp = ws.Shapes.AddShape(msoShapeRectangle, leftPt, topPt, widthPt, heightPt)
    shp.Name = SHAPE_PREFIX & Format(idx, "0000")
    shp.Fill.ForeColor.RGB = fillRgb
    shp.Fill.Solid
    shp.line.ForeColor.RGB = RGB(30, 30, 30)
    shp.line.Weight = 0.5
    Set AddBar = shp
End Function

Private Sub AddDiagBar(ByVal ws As Worksheet, ByRef idx As Long, _
    ByVal originLeft As Double, ByVal originTop As Double, ByVal scalePt As Double, ByVal maxV As Double, _
    ByVal u1 As Double, ByVal v1 As Double, ByVal u2 As Double, ByVal v2 As Double, _
    ByVal thickIn As Double, ByVal fillRgb As Long)
    Dim shp As Shape
    Dim x1p As Double, y1p As Double, x2p As Double, y2p As Double
    Dim cx As Double, cy As Double, lenPt As Double, thPt As Double, ang As Double

    x1p = originLeft + u1 * scalePt
    y1p = originTop + (maxV - v1) * scalePt
    x2p = originLeft + u2 * scalePt
    y2p = originTop + (maxV - v2) * scalePt
    cx = (x1p + x2p) / 2#
    cy = (y1p + y2p) / 2#
    lenPt = Sqr((x2p - x1p) ^ 2 + (y2p - y1p) ^ 2)
    If lenPt < 1 Then lenPt = 1
    thPt = thickIn * scalePt
    If thPt < 1.2 Then thPt = 1.2
    On Error Resume Next
    ang = Application.WorksheetFunction.Atan2(x2p - x1p, y2p - y1p) * 180# / 3.14159265358979
    On Error GoTo 0
    idx = idx + 1
    Set shp = ws.Shapes.AddShape(msoShapeRectangle, cx - lenPt / 2#, cy - thPt / 2#, lenPt, thPt)
    shp.Name = SHAPE_PREFIX & Format(idx, "0000")
    shp.Fill.ForeColor.RGB = fillRgb
    shp.Fill.Solid
    shp.line.ForeColor.RGB = RGB(30, 30, 30)
    shp.line.Weight = 0.5
    shp.Rotation = ang
End Sub

' Draw one member into a view: u/v are the two screen axes (inches), flipV = True puts v=0 at bottom of panel
Private Sub DrawMemberOrtho(ByVal ws As Worksheet, ByRef idx As Long, _
    ByVal group As String, _
    ByVal x1 As Double, ByVal y1 As Double, ByVal z1 As Double, _
    ByVal x2 As Double, ByVal y2 As Double, ByVal z2 As Double, _
    ByVal faceIn As Double, ByVal thickIn As Double, _
    ByVal viewMode As Long, _
    ByVal originLeft As Double, ByVal originTop As Double, _
    ByVal scalePt As Double, _
    ByVal maxU As Double, ByVal maxV As Double, _
    ByVal fillRgb As Long, Optional ByVal thickAxis As String = "")

    Dim dx As Double, dy As Double, dz As Double
    Dim adx As Double, ady As Double, adz As Double
    Dim u0 As Double, v0 As Double, u1 As Double, v1 As Double
    Dim leftPt As Double, topPt As Double, wPt As Double, hPt As Double
    Dim g As String
    Dim bx0 As Double, by0 As Double, bz0 As Double, bx1 As Double, by1 As Double, bz1 As Double

    dx = x2 - x1: dy = y2 - y1: dz = z2 - z1
    adx = Abs(dx): ady = Abs(dy): adz = Abs(dz)
    g = LCase$(group)

    If Len(thickAxis) > 0 Then
        If viewMode = 2 And ady < 0.25 And adx > 0.5 And adz > 0.5 And left$(g, 5) <> "panel" Then
            AddDiagBar ws, idx, originLeft, originTop, scalePt, maxV, x1, z1, x2, z2, faceIn, fillRgb
            Exit Sub
        End If
        If viewMode = 3 And adx < 0.25 And ady > 0.5 And adz > 0.5 And left$(g, 5) <> "panel" Then
            AddDiagBar ws, idx, originLeft, originTop, scalePt, maxV, y1, z1, y2, z2, faceIn, fillRgb
            Exit Sub
        End If
        MemberBox x1, y1, z1, x2, y2, z2, faceIn, thickIn, thickAxis, bx0, by0, bz0, bx1, by1, bz1
        Select Case viewMode
            Case 1: u0 = bx0: u1 = bx1: v0 = by0: v1 = by1
            Case 2: u0 = bx0: u1 = bx1: v0 = bz0: v1 = bz1
            Case Else: u0 = by0: u1 = by1: v0 = bz0: v1 = bz1
        End Select
        leftPt = originLeft + u0 * scalePt
        topPt = originTop + (maxV - v1) * scalePt
        wPt = (u1 - u0) * scalePt
        hPt = (v1 - v0) * scalePt
        If wPt < 0.75 Then wPt = 0.75
        If hPt < 0.75 Then hPt = 0.75
        idx = idx + 1
        AddBar ws, idx, leftPt, topPt, wPt, hPt, fillRgb
        Exit Sub
    End If

    ' Panel face: span two axes (wall / lid / floor)
    If left$(g, 5) = "panel" Then
        If viewMode = 1 Then
            ' Top XY
            If adz < 0.5 And adx > 0.5 And ady > 0.5 Then
                u0 = Application.WorksheetFunction.Min(x1, x2): u1 = Application.WorksheetFunction.Max(x1, x2)
                v0 = Application.WorksheetFunction.Min(y1, y2): v1 = Application.WorksheetFunction.Max(y1, y2)
            ElseIf adx < 0.5 Then
                u0 = x1 - 0.15: u1 = x1 + 0.15
                v0 = Application.WorksheetFunction.Min(y1, y2): v1 = Application.WorksheetFunction.Max(y1, y2)
            Else
                u0 = Application.WorksheetFunction.Min(x1, x2): u1 = Application.WorksheetFunction.Max(x1, x2)
                v0 = y1 - 0.15: v1 = y1 + 0.15
            End If
        ElseIf viewMode = 2 Then
            ' Front XZ
            If ady < 0.5 And adx > 0.5 And adz > 0.5 Then
                u0 = Application.WorksheetFunction.Min(x1, x2): u1 = Application.WorksheetFunction.Max(x1, x2)
                v0 = Application.WorksheetFunction.Min(z1, z2): v1 = Application.WorksheetFunction.Max(z1, z2)
            ElseIf adx < 0.5 Then
                u0 = x1 - 0.15: u1 = x1 + 0.15
                v0 = Application.WorksheetFunction.Min(z1, z2): v1 = Application.WorksheetFunction.Max(z1, z2)
            Else
                u0 = Application.WorksheetFunction.Min(x1, x2): u1 = Application.WorksheetFunction.Max(x1, x2)
                v0 = z1 - 0.15: v1 = z1 + 0.15
            End If
        Else
            ' Side YZ
            If adx < 0.5 And ady > 0.5 And adz > 0.5 Then
                u0 = Application.WorksheetFunction.Min(y1, y2): u1 = Application.WorksheetFunction.Max(y1, y2)
                v0 = Application.WorksheetFunction.Min(z1, z2): v1 = Application.WorksheetFunction.Max(z1, z2)
            ElseIf ady < 0.5 Then
                u0 = y1 - 0.15: u1 = y1 + 0.15
                v0 = Application.WorksheetFunction.Min(z1, z2): v1 = Application.WorksheetFunction.Max(z1, z2)
            Else
                u0 = Application.WorksheetFunction.Min(y1, y2): u1 = Application.WorksheetFunction.Max(y1, y2)
                v0 = z1 - 0.15: v1 = z1 + 0.15
            End If
        End If
        leftPt = originLeft + u0 * scalePt
        topPt = originTop + (maxV - v1) * scalePt
        wPt = (u1 - u0) * scalePt
        hPt = (v1 - v0) * scalePt
        idx = idx + 1
        AddBar ws, idx, leftPt, topPt, wPt, hPt, fillRgb
        Exit Sub
    End If

    ' Planar diagonals (racking members): draw rotated bar in the elevation that sees the slant
    If viewMode = 2 And ady < 0.25 And adx > 0.5 And adz > 0.5 Then
        AddDiagBar ws, idx, originLeft, originTop, scalePt, maxV, x1, z1, x2, z2, faceIn, fillRgb
        Exit Sub
    End If
    If viewMode = 3 And adx < 0.25 And ady > 0.5 And adz > 0.5 Then
        AddDiagBar ws, idx, originLeft, originTop, scalePt, maxV, y1, z1, y2, z2, faceIn, fillRgb
        Exit Sub
    End If

    ' viewMode: 1=Top XY, 2=Front XZ, 3=Side YZ - expand cross-section on the two plane axes
    If viewMode = 1 Then
        ' Top: U=X, V=Y
        If adx >= ady And adx >= adz Then
            u0 = Application.WorksheetFunction.Min(x1, x2)
            u1 = Application.WorksheetFunction.Max(x1, x2)
            v0 = ((y1 + y2) / 2#) - faceIn / 2#
            v1 = v0 + faceIn
        ElseIf ady >= adx And ady >= adz Then
            u0 = ((x1 + x2) / 2#) - faceIn / 2#
            u1 = u0 + faceIn
            v0 = Application.WorksheetFunction.Min(y1, y2)
            v1 = Application.WorksheetFunction.Max(y1, y2)
        Else
            ' vertical post: footprint
            u0 = ((x1 + x2) / 2#) - faceIn / 2#
            u1 = u0 + faceIn
            v0 = ((y1 + y2) / 2#) - thickIn / 2#
            v1 = v0 + thickIn
        End If
    ElseIf viewMode = 2 Then
        ' Front: U=X, V=Z
        If adx >= ady And adx >= adz Then
            u0 = Application.WorksheetFunction.Min(x1, x2)
            u1 = Application.WorksheetFunction.Max(x1, x2)
            v0 = ((z1 + z2) / 2#) - thickIn / 2#
            v1 = v0 + thickIn
        ElseIf adz >= adx And adz >= ady Then
            u0 = ((x1 + x2) / 2#) - faceIn / 2#
            u1 = u0 + faceIn
            v0 = Application.WorksheetFunction.Min(z1, z2)
            v1 = Application.WorksheetFunction.Max(z1, z2)
        Else
            ' along Y: end-on
            u0 = ((x1 + x2) / 2#) - faceIn / 2#
            u1 = u0 + faceIn
            v0 = ((z1 + z2) / 2#) - thickIn / 2#
            v1 = v0 + thickIn
        End If
    Else
        ' Side: U=Y, V=Z
        If ady >= adx And ady >= adz Then
            u0 = Application.WorksheetFunction.Min(y1, y2)
            u1 = Application.WorksheetFunction.Max(y1, y2)
            v0 = ((z1 + z2) / 2#) - thickIn / 2#
            v1 = v0 + thickIn
        ElseIf adz >= adx And adz >= ady Then
            u0 = ((y1 + y2) / 2#) - thickIn / 2#
            u1 = u0 + thickIn
            v0 = Application.WorksheetFunction.Min(z1, z2)
            v1 = Application.WorksheetFunction.Max(z1, z2)
        Else
            ' along X: end-on
            u0 = ((y1 + y2) / 2#) - faceIn / 2#
            u1 = u0 + faceIn
            v0 = ((z1 + z2) / 2#) - thickIn / 2#
            v1 = v0 + thickIn
        End If
    End If

    leftPt = originLeft + u0 * scalePt
    ' flip V so 0 is at bottom of panel
    topPt = originTop + (maxV - v1) * scalePt
    wPt = (u1 - u0) * scalePt
    hPt = (v1 - v0) * scalePt
    idx = idx + 1
    AddBar ws, idx, leftPt, topPt, wPt, hPt, fillRgb
End Sub

' Bounding box of a member: along its own axis from the endpoints, across the thickness axis
' +/- thick/2, across the remaining axis +/- face/2 (panels span two axes from their endpoints).
Private Sub MemberBox(ByVal x1 As Double, ByVal y1 As Double, ByVal z1 As Double, _
    ByVal x2 As Double, ByVal y2 As Double, ByVal z2 As Double, _
    ByVal faceIn As Double, ByVal thickIn As Double, ByVal thickAxis As String, _
    ByRef bx0 As Double, ByRef by0 As Double, ByRef bz0 As Double, _
    ByRef bx1 As Double, ByRef by1 As Double, ByRef bz1 As Double)
    AxisRange x1, x2, "X", faceIn, thickIn, thickAxis, bx0, bx1
    AxisRange y1, y2, "Y", faceIn, thickIn, thickAxis, by0, by1
    AxisRange z1, z2, "Z", faceIn, thickIn, thickAxis, bz0, bz1
End Sub

Private Sub AxisRange(ByVal c1 As Double, ByVal c2 As Double, ByVal ax As String, _
    ByVal faceIn As Double, ByVal thickIn As Double, ByVal thickAxis As String, _
    ByRef lo As Double, ByRef hi As Double)
    Dim m As Double
    If Abs(c2 - c1) > 0.01 Then
        If c1 < c2 Then lo = c1: hi = c2 Else lo = c2: hi = c1
        Exit Sub
    End If
    m = (c1 + c2) / 2#
    If UCase$(thickAxis) = ax Then
        lo = m - thickIn / 2#: hi = m + thickIn / 2#
    Else
        lo = m - faceIn / 2#: hi = m + faceIn / 2#
    End If
End Sub

Private Sub DrawFootprintFrame(ByVal ws As Worksheet, ByRef idx As Long, _
    ByVal originLeft As Double, ByVal originTop As Double, _
    ByVal scalePt As Double, ByVal maxU As Double, ByVal maxV As Double)
    Dim shp As Shape
    idx = idx + 1
    Set shp = ws.Shapes.AddShape(msoShapeRectangle, originLeft, originTop, maxU * scalePt, maxV * scalePt)
    shp.Name = SHAPE_PREFIX & "Frame" & Format(idx, "0000")
    shp.Fill.Visible = False
    shp.line.ForeColor.RGB = RGB(148, 163, 184)
    shp.line.Weight = 1.25
    shp.line.DashStyle = 4 ' msoLineDash
End Sub

Private Sub ExtAcc(ByRef firstExt As Boolean, _
    ByRef xmin As Double, ByRef ymin As Double, ByRef zmin As Double, _
    ByRef xmax As Double, ByRef ymax As Double, ByRef zmax As Double, _
    ByVal x0 As Double, ByVal y0 As Double, ByVal z0 As Double, _
    ByVal x1 As Double, ByVal y1 As Double, ByVal z1 As Double)
    If firstExt Then
        xmin = x0: ymin = y0: zmin = z0
        xmax = x1: ymax = y1: zmax = z1
        firstExt = False
    Else
        If x0 < xmin Then xmin = x0
        If y0 < ymin Then ymin = y0
        If z0 < zmin Then zmin = z0
        If x1 > xmax Then xmax = x1
        If y1 > ymax Then ymax = y1
        If z1 > zmax Then zmax = z1
    End If
End Sub

Public Sub RefreshCrateLayout()
    Dim lay As Worksheet, sw As Worksheet
    Dim r As Long, last As Long, idx As Long
    Dim x1 As Double, y1 As Double, z1 As Double, x2 As Double, y2 As Double, z2 As Double
    Dim faceIn As Double, thickIn As Double, prof As String, group As String, axis As String
    Dim maxX As Double, maxY As Double, maxZ As Double
    Dim scaleTop As Double, scaleFront As Double, scaleSide As Double
    Dim panelW As Double, panelH As Double
    Dim topL As Double, topT As Double, frontL As Double, frontT As Double, sideL As Double, sideT As Double
    Dim n As Long

    On Error GoTo Fail
    Application.ScreenUpdating = False

    EnsureLayoutSheet lay
    FormatLayoutSheet lay

    On Error Resume Next
    Set sw = ThisWorkbook.Worksheets("SW Export")
    On Error GoTo Fail
    If sw Is Nothing Then
        lay.Range("B3").Value = "Run Generate first (no SW Export data)"
        GoTo Done
    End If

    last = sw.Cells(sw.Rows.Count, 1).End(xlUp).row
    n = Application.Max(0, last - 1) - Application.WorksheetFunction.CountIf(sw.Range("B2:B" & last), "Notch")
    If n <= 0 Then
        lay.Range("B3").Value = "Run Generate first"
        lay.Range("B5").Value = 0
        GoTo Done
    End If

    Dim spanX As Double, spanY As Double, spanZ As Double
    Dim xmin As Double, ymin As Double, zmin As Double
    Dim xmax As Double, ymax As Double, zmax As Double
    Dim dx As Double, dy As Double, dz As Double
    Dim adx As Double, ady As Double, adz As Double
    Dim firstExt As Boolean

    firstExt = True
    xmin = 0: ymin = 0: zmin = 0
    xmax = 0: ymax = 0: zmax = 0
    For r = 2 To last
        If Len(Trim$(CStr(sw.Cells(r, 1).Value & ""))) = 0 Then GoTo ContMax
        group = CStr(sw.Cells(r, 2).Value & "")
        If LCase$(group) = "notch" Then GoTo ContMax
        faceIn = LayProfFace(CStr(sw.Cells(r, 3).Value & ""))
        thickIn = LayProfThick(CStr(sw.Cells(r, 3).Value & ""))
        axis = UCase$(Trim$(CStr(sw.Cells(r, 15).Value & "")))
        If Val(sw.Cells(r, 13).Value & "") > 0 Then faceIn = Val(sw.Cells(r, 13).Value & "")
        If Val(sw.Cells(r, 14).Value & "") > 0 Then thickIn = Val(sw.Cells(r, 14).Value & "")
        x1 = Val(sw.Cells(r, 5).Value): y1 = Val(sw.Cells(r, 6).Value): z1 = Val(sw.Cells(r, 7).Value)
        x2 = Val(sw.Cells(r, 8).Value): y2 = Val(sw.Cells(r, 9).Value): z2 = Val(sw.Cells(r, 10).Value)
        dx = x2 - x1: dy = y2 - y1: dz = z2 - z1
        adx = Abs(dx): ady = Abs(dy): adz = Abs(dz)
        If Len(axis) > 0 Then
            Dim bx0 As Double, by0 As Double, bz0 As Double, bx1 As Double, by1 As Double, bz1 As Double
            MemberBox x1, y1, z1, x2, y2, z2, faceIn, thickIn, axis, bx0, by0, bz0, bx1, by1, bz1
            Call ExtAcc(firstExt, xmin, ymin, zmin, xmax, ymax, zmax, bx0, by0, bz0, bx1, by1, bz1)
        ElseIf left$(LCase$(group), 5) = "panel" Then
            Call ExtAcc(firstExt, xmin, ymin, zmin, xmax, ymax, zmax, _
                Application.WorksheetFunction.Min(x1, x2), Application.WorksheetFunction.Min(y1, y2), Application.WorksheetFunction.Min(z1, z2), _
                Application.WorksheetFunction.Max(x1, x2), Application.WorksheetFunction.Max(y1, y2), Application.WorksheetFunction.Max(z1, z2))
        ElseIf adx >= ady And adx >= adz Then
            ' along X: Y=face, Z=thick
            Call ExtAcc(firstExt, xmin, ymin, zmin, xmax, ymax, zmax, _
                Application.WorksheetFunction.Min(x1, x2), ((y1 + y2) / 2#) - faceIn / 2#, ((z1 + z2) / 2#) - thickIn / 2#, _
                Application.WorksheetFunction.Max(x1, x2), ((y1 + y2) / 2#) + faceIn / 2#, ((z1 + z2) / 2#) + thickIn / 2#)
        ElseIf ady >= adx And ady >= adz Then
            ' along Y: X=face, Z=thick
            Call ExtAcc(firstExt, xmin, ymin, zmin, xmax, ymax, zmax, _
                ((x1 + x2) / 2#) - faceIn / 2#, Application.WorksheetFunction.Min(y1, y2), ((z1 + z2) / 2#) - thickIn / 2#, _
                ((x1 + x2) / 2#) + faceIn / 2#, Application.WorksheetFunction.Max(y1, y2), ((z1 + z2) / 2#) + thickIn / 2#)
        Else
            ' along Z: X=face, Y=thick
            Call ExtAcc(firstExt, xmin, ymin, zmin, xmax, ymax, zmax, _
                ((x1 + x2) / 2#) - faceIn / 2#, ((y1 + y2) / 2#) - thickIn / 2#, Application.WorksheetFunction.Min(z1, z2), _
                ((x1 + x2) / 2#) + faceIn / 2#, ((y1 + y2) / 2#) + thickIn / 2#, Application.WorksheetFunction.Max(z1, z2))
        End If
ContMax:
    Next r
    spanX = xmax - xmin
    spanY = ymax - ymin
    spanZ = zmax - zmin
    If spanX < 1 Then spanX = 1
    If spanY < 1 Then spanY = 1
    If spanZ < 0.5 Then spanZ = 0.5
    ' Drawing uses origin at 0,0,0 with +pad; shift not applied - members are already in 0..L
    maxX = Application.WorksheetFunction.Max(xmax, spanX) + 0.5
    maxY = Application.WorksheetFunction.Max(ymax, spanY) + 0.5
    maxZ = Application.WorksheetFunction.Max(zmax, spanZ) + 0.5

    lay.Range("B3").Value = "OK " & ChrW(8212) & " preview, verify in SolidWorks"
    lay.Range("B3").Font.Color = RGB(22, 101, 52)
    lay.Range("B4").Value = Format(spanX, "0.00") & " " & ChrW(215) & " " & Format(spanY, "0.00") & " " & ChrW(215) & " " & Format(spanZ, "0.00")
    lay.Range("B5").Value = n
    lay.Range("B6").Value = InferStyleFromExport(sw, last)

    ' Panel layout in points (approx positions under labels)
    panelW = 320
    panelH = 220
    topL = 180: topT = 55
    frontL = 180: frontT = 420
    sideL = 520: sideT = 55

    scaleTop = Application.WorksheetFunction.Min(panelW / maxX, panelH / maxY)
    scaleFront = Application.WorksheetFunction.Min(panelW / maxX, panelH / maxZ)
    scaleSide = Application.WorksheetFunction.Min(panelW / maxY, panelH / maxZ)

    idx = 0
    DrawFootprintFrame lay, idx, topL, topT, scaleTop, maxX, maxY
    DrawFootprintFrame lay, idx, frontL, frontT, scaleFront, maxX, maxZ
    DrawFootprintFrame lay, idx, sideL, sideT, scaleSide, maxY, maxZ

    For r = 2 To last
        If Len(Trim$(CStr(sw.Cells(r, 1).Value & ""))) = 0 Then GoTo ContR
        group = CStr(sw.Cells(r, 2).Value & "")
        prof = CStr(sw.Cells(r, 3).Value & "")
        faceIn = LayProfFace(prof)
        thickIn = LayProfThick(prof)
        axis = UCase$(Trim$(CStr(sw.Cells(r, 15).Value & "")))
        If Val(sw.Cells(r, 13).Value & "") > 0 Then faceIn = Val(sw.Cells(r, 13).Value & "")
        If Val(sw.Cells(r, 14).Value & "") > 0 Then thickIn = Val(sw.Cells(r, 14).Value & "")
        x1 = Val(sw.Cells(r, 5).Value): y1 = Val(sw.Cells(r, 6).Value): z1 = Val(sw.Cells(r, 7).Value)
        x2 = Val(sw.Cells(r, 8).Value): y2 = Val(sw.Cells(r, 9).Value): z2 = Val(sw.Cells(r, 10).Value)

        If LCase$(group) = "notch" Then
            DrawMemberOrtho lay, idx, group, x1, y1, z1, x2, y2, z2, faceIn, thickIn, 3, sideL, sideT, scaleSide, maxY, maxZ, RGB(255, 255, 255), axis
        Else
            DrawMemberOrtho lay, idx, group, x1, y1, z1, x2, y2, z2, faceIn, thickIn, 1, topL, topT, scaleTop, maxX, maxY, GroupColor(group), axis
            DrawMemberOrtho lay, idx, group, x1, y1, z1, x2, y2, z2, faceIn, thickIn, 2, frontL, frontT, scaleFront, maxX, maxZ, GroupColor(group), axis
            DrawMemberOrtho lay, idx, group, x1, y1, z1, x2, y2, z2, faceIn, thickIn, 3, sideL, sideT, scaleSide, maxY, maxZ, GroupColor(group), axis
        End If
ContR:
    Next r

Done:
    Application.ScreenUpdating = True
    Exit Sub
Fail:
    On Error Resume Next
    Application.ScreenUpdating = True
    EnsureLayoutSheet lay
    lay.Range("B3").Value = "Layout ERROR: " & Err.Description
    lay.Range("B3").Font.Color = RGB(185, 28, 28)
    On Error GoTo 0
End Sub

