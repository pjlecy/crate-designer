
Option Explicit

Public gNestRefreshing As Boolean

Private Const PFirst As Long = 13
Private Const PLast As Long = 42
Private Const CDesc As Long = 15
Private Const CMat As Long = 16
Private Const cW As Long = 17
Private Const CH As Long = 18
Private Const CQty As Long = 19
Private Const CNotes As Long = 20
Private Const CPref As Long = 21
Private Const CPcs As Long = 22
Private Const CSheets As Long = 23
Private Const CRem As Long = 24
Private Const CWaste As Long = 25
Private Const CAlloc As Long = 27
Private Const MaxPieceQty As Long = 2000
Private Const CutListStartRow As Long = 5
Private Const CutListCol As Long = 10

Private Function NormMat(ByVal s As String) As String
    NormMat = UCase$(Trim$(s))
End Function

Private Function IsYes(ByVal v As Variant) As Boolean
    IsYes = (UCase$(Trim$(CStr(v & ""))) = "YES")
End Function

Private Function GridPcs(ByVal sw As Double, ByVal sh As Double, ByVal W As Double, ByVal H As Double, ByVal kerf As Double) As Long
    Dim a As Long, b As Long, c As Long, d As Long, p1 As Long, p2 As Long
    If W <= 0 Or H <= 0 Or sw <= 0 Or sh <= 0 Then GridPcs = 0: Exit Function
    a = Int((sw + kerf) / (W + kerf) + 0.000000001)
    b = Int((sh + kerf) / (H + kerf) + 0.000000001)
    c = Int((sw + kerf) / (H + kerf) + 0.000000001)
    d = Int((sh + kerf) / (W + kerf) + 0.000000001)
    p1 = a * b: p2 = c * d
    If p2 > p1 Then GridPcs = p2 Else GridPcs = p1
End Function

Private Function ShelfSheets(ByRef pw() As Double, ByRef ph() As Double, ByVal n As Long, _
    ByVal sw As Double, ByVal sh As Double, ByVal kerf As Double) As Long
    Dim left() As Boolean, placed As Long, sheets As Long
    Dim i As Long, best As Long, bestH As Double, bestW As Double
    Dim freeH As Double, freeW As Double, shelfH As Double
    Dim area As Double, areaCeil As Long
    Dim guard As Long, progress As Boolean
    Dim maxSingle As Long, pcs As Long, qNeed As Long
    Dim sizes() As String, scount As Long, key As String, k As Long, found As Boolean
    Dim cnt As Long

    If n <= 0 Then ShelfSheets = 0: Exit Function
    area = 0
    For i = 1 To n: area = area + pw(i) * ph(i): Next i
    areaCeil = Int((area + sw * sh - 0.0000001) / (sw * sh))
    If areaCeil < 1 Then areaCeil = 1

    scount = 0: ReDim sizes(1 To n): maxSingle = 0
    For i = 1 To n
        key = Format(pw(i), "0.###") & "x" & Format(ph(i), "0.###")
        found = False
        For k = 1 To scount
            If sizes(k) = key Then found = True: Exit For
        Next k
        If Not found Then
            scount = scount + 1: sizes(scount) = key: cnt = 0
            For k = 1 To n
                If (Abs(pw(k) - pw(i)) < 0.001 And Abs(ph(k) - ph(i)) < 0.001) Or _
                   (Abs(pw(k) - ph(i)) < 0.001 And Abs(ph(k) - pw(i)) < 0.001) Then cnt = cnt + 1
            Next k
            pcs = GridPcs(sw, sh, pw(i), ph(i), kerf)
            If pcs > 0 Then
                qNeed = Int((cnt + pcs - 1) / pcs)
                If qNeed > maxSingle Then maxSingle = qNeed
            Else
                maxSingle = Application.Max(maxSingle, cnt)
            End If
        End If
    Next i

    ReDim left(1 To n)
    For i = 1 To n: left(i) = True: Next i
    placed = 0: sheets = 0: guard = 0

    Do While placed < n And guard < n + 5
        guard = guard + 1: sheets = sheets + 1: freeH = sh: progress = False
        Do While placed < n
            best = 0: bestH = -1: bestW = 0
            For i = 1 To n
                If Not left(i) Then GoTo NextPick
                If pw(i) <= sw + 0.0001 And ph(i) <= freeH + 0.0001 Then
                    If ph(i) > bestH + 0.0000001 Or (Abs(ph(i) - bestH) < 0.0000001 And pw(i) > bestW) Then
                        best = i: bestH = ph(i): bestW = pw(i)
                    End If
                End If
                If ph(i) <= sw + 0.0001 And pw(i) <= freeH + 0.0001 Then
                    If pw(i) > bestH + 0.0000001 Or (Abs(pw(i) - bestH) < 0.0000001 And ph(i) > bestW) Then
                        best = i: bestH = pw(i): bestW = ph(i)
                    End If
                End If
NextPick:
            Next i
            If best = 0 Then Exit Do
            shelfH = bestH: freeW = sw - bestW
            left(best) = False: placed = placed + 1: progress = True
            Do
                best = 0: bestW = 0
                For i = 1 To n
                    If Not left(i) Then GoTo NextFill
                    If pw(i) <= freeW + 0.0001 And ph(i) <= shelfH + 0.0001 Then
                        If pw(i) > bestW Then best = i: bestW = pw(i)
                    End If
                    If ph(i) <= freeW + 0.0001 And pw(i) <= shelfH + 0.0001 Then
                        If ph(i) > bestW Then best = i: bestW = ph(i)
                    End If
NextFill:
                Next i
                If best = 0 Then Exit Do
                left(best) = False: placed = placed + 1
                freeW = freeW - bestW - kerf
            Loop
            freeH = freeH - shelfH - kerf
            If freeH < 0.01 Then Exit Do
        Loop
        If Not progress Then
            ShelfSheets = Application.Max(areaCeil, maxSingle, n)
            Exit Function
        End If
    Loop
    ShelfSheets = Application.Max(sheets, areaCeil, maxSingle)
End Function

Private Sub ClearPanelCutList(ByVal cutWs As Worksheet)
    On Error Resume Next
    cutWs.Range(cutWs.Cells(CutListStartRow, CutListCol), cutWs.Cells(500, CutListCol + 9)).ClearContents
End Sub

Private Sub WritePanelCutListHeader(ByVal cutWs As Worksheet)
    cutWs.Cells(1, CutListCol).Value = "Panel Cut List — Rev O (sheets)"
    cutWs.Cells(2, CutListCol).Value = "Each SHEET is one stock panel. CUT rows are pieces nested on that sheet."
    cutWs.Cells(3, CutListCol).Value = "Kerf (in)"
    cutWs.Cells(3, CutListCol + 1).Formula = "='Designer Calculator'!D3"
    cutWs.Cells(3, CutListCol + 2).Value = "Panels"
    cutWs.Cells(3, CutListCol + 3).Formula = "='Designer Calculator'!N6"
    cutWs.Cells(3, CutListCol + 4).Value = "Sheets"
    cutWs.Cells(3, CutListCol + 5).Formula = "='Designer Calculator'!T6"
    cutWs.Cells(4, CutListCol).Value = "Type"
    cutWs.Cells(4, CutListCol + 1).Value = "Sheet / step"
    cutWs.Cells(4, CutListCol + 2).Value = "Material"
    cutWs.Cells(4, CutListCol + 3).Value = "Description"
    cutWs.Cells(4, CutListCol + 4).Value = "W (in)"
    cutWs.Cells(4, CutListCol + 5).Value = "H (in)"
    cutWs.Cells(4, CutListCol + 6).Value = "BOM Line"
    cutWs.Cells(4, CutListCol + 7).Value = "Remnant (in²)"
    cutWs.Cells(4, CutListCol + 8).Value = "X (in)"
    cutWs.Cells(4, CutListCol + 9).Value = "Y (in)"
End Sub


Private Function EmitCutListForMat(ByVal ws As Worksheet, ByVal cutWs As Worksheet, ByVal mat As String, _
    ByVal sw As Double, ByVal sh As Double, ByVal kerf As Double, ByVal outRow As Long, ByVal sheetBase As Long) As Long
    Dim pw() As Double, ph() As Double, pDesc() As String, pLine() As Long
    Dim n As Long, r As Long, q As Long, i As Long, qi As Long
    Dim left() As Boolean, placed As Long, sheets As Long
    Dim best As Long, bestH As Double, bestW As Double, freeH As Double, freeW As Double, shelfH As Double
    Dim progress As Boolean, guard As Long, remAmt As Double, used As Double
    Dim orientW As Double, orientH As Double, sheetRow As Long
    Dim xPos As Double, yPos As Double

    n = 0
    ReDim pw(1 To 1): ReDim ph(1 To 1): ReDim pDesc(1 To 1): ReDim pLine(1 To 1)
    For r = PFirst To PLast
        If NormMat(CStr(ws.Cells(r, CMat).Value & "")) <> NormMat(mat) Then GoTo ContR
        If Not (IsNumeric(ws.Cells(r, cW).Value) And IsNumeric(ws.Cells(r, CH).Value) And IsNumeric(ws.Cells(r, CQty).Value)) Then GoTo ContR
        If CDbl(ws.Cells(r, cW).Value) <= 0 Or CDbl(ws.Cells(r, CH).Value) <= 0 Then GoTo ContR
        q = CLng(ws.Cells(r, CQty).Value)
        If q <= 0 Then GoTo ContR
        If q > MaxPieceQty Then q = MaxPieceQty
        For qi = 1 To q
            n = n + 1
            ReDim Preserve pw(1 To n): ReDim Preserve ph(1 To n)
            ReDim Preserve pDesc(1 To n): ReDim Preserve pLine(1 To n)
            pw(n) = CDbl(ws.Cells(r, cW).Value)
            ph(n) = CDbl(ws.Cells(r, CH).Value)
            pDesc(n) = CStr(ws.Cells(r, CDesc).Value & "")
            pLine(n) = r - PFirst + 1
        Next qi
ContR:
    Next r
    If n = 0 Then EmitCutListForMat = outRow: Exit Function

    ReDim left(1 To n)
    For i = 1 To n: left(i) = True: Next i
    placed = 0: sheets = 0: guard = 0

    Do While placed < n And guard < n + 5
        guard = guard + 1: sheets = sheets + 1: freeH = sh: used = 0: progress = False
        cutWs.Cells(outRow, CutListCol).Value = "SHEET"
        cutWs.Cells(outRow, CutListCol + 1).Value = mat & " | " & Format(sw, "0") & "x" & Format(sh, "0") & " | Sheet " & (sheetBase + sheets)
        cutWs.Cells(outRow, CutListCol + 2).Value = mat
        cutWs.Cells(outRow, CutListCol + 4).Value = sw
        cutWs.Cells(outRow, CutListCol + 5).Value = sh
        sheetRow = outRow: outRow = outRow + 1
        Do While placed < n
            best = 0: bestH = -1: bestW = 0: orientW = 0: orientH = 0
            For i = 1 To n
                If Not left(i) Then GoTo NP2
                If pw(i) <= sw + 0.0001 And ph(i) <= freeH + 0.0001 Then
                    If ph(i) > bestH + 0.0000001 Or (Abs(ph(i) - bestH) < 0.0000001 And pw(i) > bestW) Then
                        best = i: bestH = ph(i): bestW = pw(i): orientW = pw(i): orientH = ph(i)
                    End If
                End If
                If ph(i) <= sw + 0.0001 And pw(i) <= freeH + 0.0001 Then
                    If pw(i) > bestH + 0.0000001 Or (Abs(pw(i) - bestH) < 0.0000001 And ph(i) > bestW) Then
                        best = i: bestH = pw(i): bestW = ph(i): orientW = ph(i): orientH = pw(i)
                    End If
                End If
NP2:
            Next i
            If best = 0 Then Exit Do
            shelfH = bestH: freeW = sw - bestW
            yPos = sh - freeH
            xPos = 0
            left(best) = False: placed = placed + 1: progress = True
            used = used + orientW * orientH
            cutWs.Cells(outRow, CutListCol).Value = "CUT"
            cutWs.Cells(outRow, CutListCol + 1).Value = "  cut"
            cutWs.Cells(outRow, CutListCol + 2).Value = mat
            cutWs.Cells(outRow, CutListCol + 3).Value = pDesc(best)
            cutWs.Cells(outRow, CutListCol + 4).Value = orientW
            cutWs.Cells(outRow, CutListCol + 5).Value = orientH
            cutWs.Cells(outRow, CutListCol + 6).Value = pLine(best)
            cutWs.Cells(outRow, CutListCol + 8).Value = xPos
            cutWs.Cells(outRow, CutListCol + 9).Value = yPos
            outRow = outRow + 1
            xPos = orientW + kerf
            Do
                best = 0: bestW = 0: orientW = 0: orientH = 0
                For i = 1 To n
                    If Not left(i) Then GoTo NF2
                    If pw(i) <= freeW + 0.0001 And ph(i) <= shelfH + 0.0001 Then
                        If pw(i) > bestW Then best = i: bestW = pw(i): orientW = pw(i): orientH = ph(i)
                    End If
                    If ph(i) <= freeW + 0.0001 And pw(i) <= shelfH + 0.0001 Then
                        If ph(i) > bestW Then best = i: bestW = ph(i): orientW = ph(i): orientH = pw(i)
                    End If
NF2:
                Next i
                If best = 0 Then Exit Do
                left(best) = False: placed = placed + 1
                used = used + orientW * orientH
                freeW = freeW - bestW - kerf
                cutWs.Cells(outRow, CutListCol).Value = "CUT"
                cutWs.Cells(outRow, CutListCol + 1).Value = "  cut"
                cutWs.Cells(outRow, CutListCol + 2).Value = mat
                cutWs.Cells(outRow, CutListCol + 3).Value = pDesc(best)
                cutWs.Cells(outRow, CutListCol + 4).Value = orientW
                cutWs.Cells(outRow, CutListCol + 5).Value = orientH
                cutWs.Cells(outRow, CutListCol + 6).Value = pLine(best)
                cutWs.Cells(outRow, CutListCol + 8).Value = xPos
                cutWs.Cells(outRow, CutListCol + 9).Value = yPos
                outRow = outRow + 1
                xPos = xPos + orientW + kerf
            Loop
            freeH = freeH - shelfH - kerf
            If freeH < 0.01 Then Exit Do
        Loop
        remAmt = sw * sh - used
        If remAmt < 0 Then remAmt = 0
        cutWs.Cells(sheetRow, CutListCol + 7).Value = remAmt
        If Not progress Then Exit Do
    Loop
    EmitCutListForMat = outRow
End Function


Public Sub ClearNestDiagrams(Optional ByVal ws As Worksheet = Nothing)
    Dim i As Long
    On Error Resume Next
    If ws Is Nothing Then Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    For i = ws.Shapes.Count To 1 Step -1
        If left$(ws.Shapes(i).Name, 8) = "NestDiag" Then ws.Shapes(i).Delete
    Next i
    On Error GoTo 0
End Sub
Public Sub DrawPanelNestDiagram()
    Dim ws As Worksheet, cutWs As Worksheet
    Dim r As Long, sheetIdx As Long
    Dim sw As Double, sh As Double, pxScale As Double
    Dim originL As Double, originT As Double, gap As Double
    Dim sheetL As Double, sheetT As Double, titleH As Double
    Dim pw As Double, ph As Double, xIn As Double, yIn As Double
    Dim shp As Shape, lbl As String, nm As String
    Dim title As String
    Dim colors As Variant, ci As Long
    Dim maxSheets As Long
    Dim typ As String
    Dim boxW As Double, boxH As Double, fnt As Double
    Dim maxChars As Long

    On Error GoTo FailDraw
    Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    Set cutWs = ThisWorkbook.Worksheets("Cut List")
    On Error Resume Next
    ws.Unprotect Password:=""
    On Error GoTo FailDraw

    ClearNestDiagrams ws

    ' Clear old header under nest map; place title with the drawings at AJ
    ws.Range("AD19").ClearContents
    ws.Range("AJ21").Value = "CUTTING DIAGRAM (panels) — scaled view of last nest"
    ws.Range("AJ21").Font.Bold = True
    ws.Range("AJ21").Font.Size = 9
    ws.Range("AJ21").Font.Color = RGB(52, 78, 96)

    originL = ws.Range("AJ22").left
    originT = ws.Range("AJ22").Top
    pxScale = 2.2
    titleH = 18
    gap = 24
    sheetIdx = 0
    maxSheets = 8
    colors = Array(RGB(191, 219, 254), RGB(254, 215, 170), RGB(187, 247, 208), RGB(233, 213, 255), RGB(254, 240, 138))
    ci = 0

    For r = CutListStartRow To 500
        typ = CStr(cutWs.Cells(r, CutListCol).Value & "")
        If typ = "SHEET" Then
            sheetIdx = sheetIdx + 1
            If sheetIdx > maxSheets Then Exit For
            sw = Val(cutWs.Cells(r, CutListCol + 4).Value & "")
            sh = Val(cutWs.Cells(r, CutListCol + 5).Value & "")
            If sw <= 0 Or sh <= 0 Then sw = 48: sh = 96
            title = CStr(cutWs.Cells(r, CutListCol + 1).Value & "")
            sheetL = originL
            sheetT = originT + (sheetIdx - 1) * (titleH + sh * pxScale + gap)

            Set shp = ws.Shapes.AddTextbox(1, sheetL, sheetT, Application.Max(sw * pxScale, 160), titleH - 2)
            shp.Name = "NestDiagTitle" & CStr(sheetIdx)
            On Error Resume Next
            shp.Fill.Visible = False
            shp.line.Visible = False
            shp.TextFrame.AutoSize = False
            shp.TextFrame.Characters.text = title
            shp.TextFrame.Characters.Font.Size = 8
            shp.TextFrame.Characters.Font.Bold = True
            shp.TextFrame.Characters.Font.Color = RGB(36, 56, 72)
            On Error GoTo FailDraw

            Set shp = ws.Shapes.AddShape(1, sheetL, sheetT + titleH, sw * pxScale, sh * pxScale)
            shp.Name = "NestDiagSheet" & CStr(sheetIdx)
            shp.Fill.ForeColor.RGB = RGB(248, 250, 252)
            shp.line.ForeColor.RGB = RGB(36, 56, 72)
            shp.line.Weight = 1.5

            ci = 0
        ElseIf typ = "CUT" And sheetIdx > 0 And sheetIdx <= maxSheets Then
            pw = Val(cutWs.Cells(r, CutListCol + 4).Value & "")
            ph = Val(cutWs.Cells(r, CutListCol + 5).Value & "")
            xIn = Val(cutWs.Cells(r, CutListCol + 8).Value & "")
            yIn = Val(cutWs.Cells(r, CutListCol + 9).Value & "")
            If pw > 0 And ph > 0 Then
                boxW = pw * pxScale
                boxH = ph * pxScale
                nm = Trim$(CStr(cutWs.Cells(r, CutListCol + 3).Value & ""))

                Set shp = ws.Shapes.AddShape(1, sheetL + xIn * pxScale, sheetT + titleH + yIn * pxScale, boxW, boxH)
                shp.Name = "NestDiagCut" & CStr(sheetIdx) & "_" & CStr(r)
                shp.Fill.ForeColor.RGB = colors(ci Mod 5)
                shp.line.ForeColor.RGB = RGB(30, 64, 175)
                shp.line.Weight = 0.75

                If boxW >= 28 And boxH >= 14 Then
                    fnt = Application.Min(8, Application.Max(5, Int(Application.Min(boxW, boxH) / 12)))
                    If boxH >= (fnt * 2.6) And boxW >= 40 Then
                        maxChars = Application.Max(4, Int((boxW - 4) / (fnt * 0.55)))
                        If Len(nm) > maxChars Then nm = left$(nm, Application.Max(1, maxChars - 1)) & "."
                        lbl = nm & vbLf & Format(pw, "0") & "x" & Format(ph, "0")
                    ElseIf boxW >= 34 Then
                        lbl = Format(pw, "0") & "x" & Format(ph, "0")
                    Else
                        lbl = ""
                    End If
                    If Len(lbl) > 0 Then
                        On Error Resume Next
                        With shp.TextFrame
                            .AutoSize = False
                            .WordWrap = True
                            .MarginLeft = 1
                            .MarginRight = 1
                            .MarginTop = 0
                            .MarginBottom = 0
                            .HorizontalAlignment = -4108
                            .VerticalAlignment = -4108
                            .Characters.text = lbl
                            .Characters.Font.Size = fnt
                            .Characters.Font.Color = RGB(30, 41, 59)
                            .Characters.Font.Name = "Calibri"
                        End With
                        On Error GoTo FailDraw
                    End If
                End If
                ci = ci + 1
            End If
        End If
    Next r

    If sheetIdx = 0 Then
        ws.Range("AJ21").Value = "CUTTING DIAGRAM — no panel sheets nested yet"
    End If
    Exit Sub
FailDraw:
    On Error Resume Next
    If Not ws Is Nothing Then ws.Range("AJ21").Value = "CUTTING DIAGRAM — draw error: " & CStr(Err.Number) & " " & Err.Description
End Sub







Public Sub RefreshPanelNest()
    Dim ws As Worksheet, st As Worksheet, cutWs As Worksheet
    Dim kerf As Double, r As Long, rr As Long
    Dim mat As String, seen As String
    Dim n As Long, area As Double, w0 As Double, h0 As Double, uni As Boolean
    Dim q As Long, W As Double, H As Double, qi As Long
    Dim bestSheets As Long, bestW As Double, bestH As Double, bestPcs As Double, bestAlloc As Double
    Dim sw As Double, sh As Double, sheets As Long, pcs As Double
    Dim fits As Boolean, first As Boolean
    Dim remAmt As Double, alloc As Double
    Dim r3 As Long, w3 As Double, h3 As Double
    Dim pw() As Double, ph() As Double
    Dim capped As Long, outRow As Long, sheetBase As Long
    Dim statusCell As Range

    If gNestRefreshing Then Exit Sub
    gNestRefreshing = True
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    On Error GoTo Fail

    Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    Set st = ThisWorkbook.Worksheets("Stock Sheets")
    Set cutWs = ThisWorkbook.Worksheets("Cut List")
    On Error Resume Next
    ws.Unprotect Password:=""
    cutWs.Unprotect Password:=""
    On Error GoTo Fail

    Set statusCell = ws.Range("P7")
    kerf = Val(ws.Range("D3").Value & "")
    If kerf < 0 Then kerf = 0
    seen = "|": capped = 0

    ClearPanelCutList cutWs
    WritePanelCutListHeader cutWs
    outRow = CutListStartRow: sheetBase = 0

    For r = PFirst To PLast
        mat = Trim$(CStr(ws.Cells(r, CMat).Value & ""))
        If mat = "" Or Not IsNumeric(ws.Cells(r, cW).Value) Or Not IsNumeric(ws.Cells(r, CH).Value) Or Not IsNumeric(ws.Cells(r, CQty).Value) Then
            ws.Range(ws.Cells(r, CPref), ws.Cells(r, CWaste)).ClearContents
            ws.Cells(r, CAlloc).Value = 0
            GoTo NextR
        End If
        If CDbl(ws.Cells(r, cW).Value) <= 0 Or CDbl(ws.Cells(r, CH).Value) <= 0 Or CDbl(ws.Cells(r, CQty).Value) <= 0 Then
            ws.Range(ws.Cells(r, CPref), ws.Cells(r, CWaste)).ClearContents
            ws.Cells(r, CAlloc).Value = 0
            GoTo NextR
        End If
        If CDbl(ws.Cells(r, CQty).Value) > MaxPieceQty Then capped = capped + 1

        If InStr(seen, "|" & NormMat(mat) & "|") > 0 Then
            ws.Cells(r, CPref).Value = "(pooled)"
            ws.Cells(r, CPcs).Value = "(pooled)"
            ws.Cells(r, CSheets).Value = "(pooled)"
            ws.Cells(r, CRem).Value = "(pooled)"
            ws.Cells(r, CWaste).ClearContents
            ws.Cells(r, CAlloc).Value = 0
            GoTo NextR
        End If
        seen = seen & NormMat(mat) & "|"

        n = 0: area = 0: uni = True: w0 = 0: h0 = 0
        ReDim pw(1 To 1): ReDim ph(1 To 1)
        For rr = PFirst To PLast
            If NormMat(CStr(ws.Cells(rr, CMat).Value & "")) <> NormMat(mat) Then GoTo ContRR
            If Not (IsNumeric(ws.Cells(rr, cW).Value) And IsNumeric(ws.Cells(rr, CH).Value) And IsNumeric(ws.Cells(rr, CQty).Value)) Then GoTo ContRR
            W = CDbl(ws.Cells(rr, cW).Value): H = CDbl(ws.Cells(rr, CH).Value)
            If W <= 0 Or H <= 0 Then GoTo ContRR
            If Fix(CDbl(ws.Cells(rr, CQty).Value)) <> CDbl(ws.Cells(rr, CQty).Value) Then GoTo ContRR
            q = CLng(ws.Cells(rr, CQty).Value)
            If q <= 0 Then GoTo ContRR
            If q > MaxPieceQty Then q = MaxPieceQty
            If n = 0 Then
                w0 = W: h0 = H
            Else
                If Not ((Abs(W - w0) < 0.001 And Abs(H - h0) < 0.001) Or (Abs(W - h0) < 0.001 And Abs(H - w0) < 0.001)) Then uni = False
            End If
            For qi = 1 To q
                n = n + 1
                ReDim Preserve pw(1 To n): ReDim Preserve ph(1 To n)
                pw(n) = W: ph(n) = H
            Next qi
            area = area + W * H * q
ContRR:
        Next rr

        first = True: bestSheets = 0: bestW = 0: bestH = 0: bestPcs = 0: bestAlloc = 0
        For rr = 5 To 54
            If NormMat(CStr(st.Cells(rr, 1).Value & "")) <> NormMat(mat) Then GoTo ContST
            If Not IsYes(st.Cells(rr, 4).Value) Then GoTo ContST
            If Not (IsNumeric(st.Cells(rr, 2).Value) And IsNumeric(st.Cells(rr, 3).Value)) Then GoTo ContST
            sw = CDbl(st.Cells(rr, 2).Value): sh = CDbl(st.Cells(rr, 3).Value)
            If sw <= 0 Or sh <= 0 Then GoTo ContST
            fits = True
            For r3 = PFirst To PLast
                If NormMat(CStr(ws.Cells(r3, CMat).Value & "")) <> NormMat(mat) Then GoTo ContFit
                If Not (IsNumeric(ws.Cells(r3, cW).Value) And IsNumeric(ws.Cells(r3, CH).Value)) Then GoTo ContFit
                w3 = CDbl(ws.Cells(r3, cW).Value): h3 = CDbl(ws.Cells(r3, CH).Value)
                If w3 <= 0 Or h3 <= 0 Then GoTo ContFit
                If Not ((w3 <= sw + 0.0001 And h3 <= sh + 0.0001) Or (h3 <= sw + 0.0001 And w3 <= sh + 0.0001)) Then
                    fits = False: Exit For
                End If
ContFit:
            Next r3
            If Not fits Then GoTo ContST
            If uni And n > 0 Then
                pcs = GridPcs(sw, sh, w0, h0, kerf)
                If pcs <= 0 Then GoTo ContST
                sheets = Int((n + pcs - 1) / pcs)
            Else
                sheets = ShelfSheets(pw, ph, n, sw, sh, kerf): pcs = 0
            End If
            If first Or sheets < bestSheets Or (sheets = bestSheets And sheets * sw * sh < bestAlloc) Then
                first = False
                bestSheets = sheets: bestAlloc = sheets * sw * sh
                bestW = sw: bestH = sh: bestPcs = pcs
            End If
ContST:
        Next rr

        If first Or n = 0 Then
            ws.Range(ws.Cells(r, CPref), ws.Cells(r, CWaste)).ClearContents
            ws.Cells(r, CAlloc).Value = 0
        Else
            ws.Cells(r, CPref).Value = Format(bestW, "0") & "x" & Format(bestH, "0")
            If bestPcs > 0 Then ws.Cells(r, CPcs).Value = bestPcs Else ws.Cells(r, CPcs).Value = "mixed"
            ws.Cells(r, CSheets).Value = bestSheets
            alloc = bestAlloc
            remAmt = alloc - area
            If remAmt < 0 Then remAmt = 0
            ws.Cells(r, CRem).Value = remAmt
            If alloc > 0 Then ws.Cells(r, CWaste).Value = remAmt / alloc Else ws.Cells(r, CWaste).ClearContents
            ws.Cells(r, CAlloc).Value = alloc
            outRow = EmitCutListForMat(ws, cutWs, mat, bestW, bestH, kerf, outRow, sheetBase)
            sheetBase = sheetBase + bestSheets
        End If
NextR:
    Next r

    
    ' --- Nest map (AJ12+) from Cut List sheet rows ---
    On Error Resume Next
    ws.Range("AJ13:AN40").ClearContents
    Dim mapR As Long, cutR As Long, pieceCnt As Long
    mapR = 13
    For cutR = 5 To 200
        If cutWs.Cells(cutR, 10).Value = "SHEET" Then
            pieceCnt = 0
            Dim rr2 As Long
            For rr2 = cutR + 1 To 200
                If cutWs.Cells(rr2, 10).Value = "SHEET" Then Exit For
                If cutWs.Cells(rr2, 10).Value = "CUT" Then pieceCnt = pieceCnt + 1
                If cutWs.Cells(rr2, 10).Value = "" And cutWs.Cells(rr2, 11).Value = "" Then Exit For
            Next rr2
            ws.Cells(mapR, 36).Value = "Sheet " & (mapR - 12)
            ws.Cells(mapR, 37).Value = cutWs.Cells(cutR, 12).Value
            ws.Cells(mapR, 38).Value = Format(cutWs.Cells(cutR, 14).Value, "0") & "x" & Format(cutWs.Cells(cutR, 15).Value, "0")
            ws.Cells(mapR, 39).Value = pieceCnt
            ws.Cells(mapR, 40).Value = cutWs.Cells(cutR, 17).Value
            mapR = mapR + 1
        End If
    Next cutR
    On Error GoTo 0

    If capped > 0 Then
        statusCell.Value = "Nest OK — WARNING: " & capped & " line(s) qty capped at " & MaxPieceQty
        statusCell.Interior.Color = RGB(255, 243, 205)
    Else
        statusCell.Value = "Nest OK — auto-updates on panel edits"
        statusCell.Interior.Color = RGB(220, 252, 231)
    End If

    On Error Resume Next
    On Error Resume Next
    ws.Range("K2:K7").Locked = False: ws.Range("M2:M6").Locked = False: ws.Range("D3").Locked = False
    On Error GoTo 0

    DrawPanelNestDiagram

    ws.Protect Password:="", DrawingObjects:=False, Contents:=True, Scenarios:=True
    ShadePooledRows
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    gNestRefreshing = False
    Exit Sub
Fail:
    On Error Resume Next
    statusCell.Value = "Nest ERROR: " & Err.Description
    statusCell.Interior.Color = RGB(254, 226, 226)
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    gNestRefreshing = False
    On Error Resume Next

    ProtectDesignerSheet ws
    On Error GoTo 0

End Sub

Public Sub ImportPanelBOM()
    Dim path As Variant
    path = Application.GetOpenFilename(FileFilter:="Panel export (*.xlsx;*.xlsm;*.xls;*.csv;*.txt),*.xlsx;*.xlsm;*.xls;*.csv;*.txt", title:="Select panel / wall cut list")
    If path = False Then Exit Sub
    ImportPanelBOMFromFile CStr(path), False
End Sub

Public Sub ImportPanelBOMFromFile(ByVal filePath As String, Optional ByVal silent As Boolean = False)
    Dim ws As Worksheet, srcWb As Workbook, srcWs As Worksheet, ur As Range
    Dim hdrRow As Long, lastRow As Long, lastCol As Long, startRow As Long
    Dim colDesc As Long, colMat As Long, colW As Long, colH As Long, colQty As Long, colNotes As Long
    Dim r As Long, outRow As Long, n As Long
    Dim desc As String, mat As String, notes As String, wIn As Double, hIn As Double, qty As Double, unitIsMm As Boolean

    On Error GoTo Fail
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    gNestRefreshing = True
    Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    If LCase$(Right$(filePath, 4)) = ".csv" Or LCase$(Right$(filePath, 4)) = ".txt" Then
        Workbooks.OpenText Filename:=filePath, Origin:=xlWindows, DataType:=1, Comma:=True
        Set srcWb = Application.ActiveWorkbook
    Else
        Set srcWb = Workbooks.Open(Filename:=filePath, ReadOnly:=True)
    End If
    Set srcWs = srcWb.Worksheets(1)
    Set ur = srcWs.UsedRange
    If ur Is Nothing Then
        If Not silent Then MsgBox "Empty file.", vbExclamation, "Panel Import"
        GoTo Done
    End If
    lastRow = ur.row + ur.Rows.Count - 1
    lastCol = Application.Min(ur.Column + ur.Columns.Count - 1, 40)
    DetectPanelMapping srcWs, ur.row, lastRow, lastCol, hdrRow, colDesc, colMat, colW, colH, colQty, colNotes, unitIsMm
    If colW = 0 Or colH = 0 Or colQty = 0 Then
        If Not silent Then MsgBox "Need Width, Height, and Qty columns.", vbExclamation, "Panel Import"
        GoTo Done
    End If
    On Error Resume Next
    ws.Unprotect Password:=""
    On Error GoTo Fail
    ws.Range(ws.Cells(PFirst, CDesc), ws.Cells(PLast, cW)).ClearContents
    ws.Range(ws.Cells(PFirst, CH), ws.Cells(PLast, CNotes)).ClearContents
    If hdrRow > 0 Then startRow = hdrRow + 1 Else startRow = ur.row
    outRow = PFirst: n = 0
    For r = startRow To lastRow
        If outRow > PLast Then Exit For
        desc = "": mat = "": notes = ""
        If colDesc > 0 Then desc = Trim$(CStr(srcWs.Cells(r, colDesc).Value & ""))
        If colMat > 0 Then mat = Trim$(CStr(srcWs.Cells(r, colMat).Value & ""))
        If colNotes > 0 Then notes = Trim$(CStr(srcWs.Cells(r, colNotes).Value & ""))
        wIn = CoerceLen(srcWs.Cells(r, colW).Value, unitIsMm)
        hIn = CoerceLen(srcWs.Cells(r, colH).Value, unitIsMm)
        qty = CoerceQty(srcWs.Cells(r, colQty).Value)
        If wIn <= 0 Or hIn <= 0 Or qty <= 0 Then GoTo Nx
        If Fix(qty) <> qty Then GoTo Nx
        If Len(mat) = 0 Then mat = "Plywood 3/4"
        If Len(desc) = 0 Then desc = mat & " panel"
        ws.Cells(outRow, CDesc).Value = desc
        ws.Cells(outRow, CMat).Value = mat
        ws.Cells(outRow, cW).Value = wIn
        ws.Cells(outRow, CH).Value = hIn
        ws.Cells(outRow, CQty).Value = qty
        ws.Cells(outRow, CNotes).Value = notes
        outRow = outRow + 1: n = n + 1
Nx:
    Next r
    gNestRefreshing = False
    Application.EnableEvents = True
    RefreshPanelNest
    If Not silent Then MsgBox "Imported " & n & " panel row(s).", vbInformation, "Panel Import"
Done:
    On Error Resume Next
    If Not srcWb Is Nothing Then srcWb.Close SaveChanges:=False
    gNestRefreshing = False
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    On Error Resume Next
    ws.Range("K2:K7").Locked = False: ws.Range("M2:M6").Locked = False: ws.Range("D3").Locked = False
    On Error GoTo 0

    ws.Protect Password:="", DrawingObjects:=False, Contents:=True, Scenarios:=True
    Exit Sub
Fail:
    On Error Resume Next
    If Not srcWb Is Nothing Then srcWb.Close SaveChanges:=False
    gNestRefreshing = False
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    If Not silent Then MsgBox "Panel import failed: " & Err.Description, vbExclamation, "Panel Import"
    On Error Resume Next
    ProtectDesignerSheet ws
    On Error GoTo 0

End Sub

Public Sub ClearPanelBOM()
    Dim ans As VbMsgBoxResult
    ans = MsgBox("Clear EVERYTHING on Designer Calculator?" & vbCrLf & _
                 "Lumber + panels, Cut List, and Purchase buys will go empty.", _
                 vbOKCancel + vbQuestion, "Clear All")
    If ans <> vbOK Then Exit Sub
    ClearEntireDesignerBOM
End Sub

Public Sub ClearPanelBOMSilent()
    ClearEntireDesignerBOM
End Sub

Private Sub DetectPanelMapping(ByVal srcWs As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, ByVal lastCol As Long, _
    ByRef hdrRow As Long, ByRef colDesc As Long, ByRef colMat As Long, ByRef colW As Long, ByRef colH As Long, ByRef colQty As Long, ByRef colNotes As Long, ByRef unitIsMm As Boolean)
    Dim r As Long, c As Long, H As String, score As Long, best As Long
    Dim d As Long, m As Long, ww As Long, hh As Long, q As Long, nt As Long, mm As Boolean
    hdrRow = 0: colDesc = 0: colMat = 0: colW = 0: colH = 0: colQty = 0: colNotes = 0: unitIsMm = False: best = -1
    For r = firstRow To Application.Min(firstRow + 15, lastRow)
        d = 0: m = 0: ww = 0: hh = 0: q = 0: nt = 0: mm = False: score = 0
        For c = 1 To lastCol
            H = UCase$(Trim$(CStr(srcWs.Cells(r, c).Value & "")))
            If Len(H) = 0 Then GoTo Nc
            If InStr(H, "DESC") > 0 Or H = "DESCRIPTION" Or H = "ITEM" Or H = "PART" Then
                If d = 0 Then d = c: score = score + 2
            ElseIf InStr(H, "NOTE") > 0 Then
                If nt = 0 Then nt = c: score = score + 1
            ElseIf InStr(H, "MATERIAL") > 0 Or H = "MAT" Or (InStr(H, "PROFILE") > 0 And InStr(H, "MATERIAL") > 0) Then
                If m = 0 Then m = c: score = score + 2
            ElseIf H = "W" Or H = "WIDTH" Or InStr(H, "WIDTH") > 0 Then
                If ww = 0 Then ww = c: score = score + 3
            ElseIf H = "H" Or H = "HEIGHT" Or InStr(H, "HEIGHT") > 0 Then
                If hh = 0 Then hh = c: score = score + 3
            ElseIf InStr(H, "QTY") > 0 Or InStr(H, "QUANTITY") > 0 Then
                If q = 0 Then q = c: score = score + 3
            End If
Nc:
        Next c
        If ww > 0 And hh > 0 And q > 0 And score > best Then
            best = score: hdrRow = r: colDesc = d: colMat = m: colW = ww: colH = hh: colQty = q: colNotes = nt: unitIsMm = mm
        End If
    Next r
    If colW = 0 Or colH = 0 Or colQty = 0 Then hdrRow = 0: colDesc = 1: colMat = 2: colW = 3: colH = 4: colQty = 5: colNotes = 0
End Sub

Private Function CoerceLen(ByVal v As Variant, ByVal unitIsMm As Boolean) As Double
    Dim s As String, n As Double
    If IsNumeric(v) Then
        n = CDbl(v)
    Else
        s = LCase$(Trim$(CStr(v & "")))
        s = Replace(Replace(Replace(Replace(s, "inches", ""), "inch", ""), "in", ""), """", "")
        s = Trim$(Replace(s, "mm", ""))
        If IsNumeric(s) Then n = CDbl(s) Else n = 0
        If InStr(LCase$(CStr(v & "")), "mm") > 0 Then unitIsMm = True
    End If
    If unitIsMm Then n = n / 25.4
    CoerceLen = n
End Function

Private Function CoerceQty(ByVal v As Variant) As Double
    If IsNumeric(v) Then CoerceQty = CDbl(v) Else CoerceQty = 0
End Function





