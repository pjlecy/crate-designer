Attribute VB_Name = "EffSummary"
Option Explicit
' Rev AD efficiency summary: this design vs the house-style baseline (same inputs, efficiency features off, Rev AC
' next-fit lumber nest and Rev AC shelf sheet nest). Written to Designer Calculator AD127:AI137 after Generate.

Private mBaseOK As Boolean
Private mBPieces As Long
Private mBBoards As Long
Private mBAlloc As Double
Private mBUsed As Double
Private mBBF As Double
Private mBLumCost As Double
Private mBTbd As Long
Private mBSheets As Long
Private mBSheetAlloc As Double
Private mBSheetUsed As Double
Private mBSheetCost As Double
Private mBMargin As Double
Private mBDesc As String
Private mBErr As String

Private Const FIT_EPS As Double = 0.000001

Public Sub EffBaselineCompute(ByRef g As CrateGeom)
    Dim gb As CrateGeom
    Dim ws As Worksheet
    Dim kerf As Double
    Dim i As Long, j As Long, qi As Long, k As Long
    Dim prof As String, mat As String, dup As Boolean
    Dim cuts() As Double, nCut As Long, lens() As Double, nL As Long
    Dim bLen() As Double, bCuts() As String, nB As Long
    Dim pw() As Double, ph() As Double, nP As Long, sw As Double, sh As Double, s As Long
    Dim price As Double, area As Double, gv As String

    mBaseOK = False
    mBPieces = 0: mBBoards = 0: mBAlloc = 0: mBUsed = 0: mBBF = 0
    mBLumCost = 0: mBTbd = 0: mBSheets = 0: mBSheetAlloc = 0: mBSheetUsed = 0: mBSheetCost = 0
    mBMargin = 0: mBDesc = "": mBErr = ""

    If Not LayoutRevAtLeastAD() Then Exit Sub
    gb = g
    On Error GoTo Done
    gEffOff = True

    ComputeHouseGeom gb
    If Len(gb.fail) > 0 Then mBErr = gb.fail: GoTo Done
    BuildHouseMembers gb
    PlanHouseBom gb

    Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    kerf = Val(ws.Range("D3").Value & "")
    If Not IsNumeric(ws.Range("D3").Value) Or kerf < 0 Then kerf = 0

    For i = 1 To gOutN
        prof = Trim$(gOutProf(i))
        If Len(prof) = 0 Then GoTo NextProf
        dup = False
        For j = 1 To i - 1
            If Trim$(gOutProf(j)) = prof Then dup = True: Exit For
        Next j
        If dup Then GoTo NextProf

        nCut = 0: Erase cuts
        For j = 1 To gOutN
            If Trim$(gOutProf(j)) = prof Then
                For qi = 1 To gOutQty(j)
                    nCut = nCut + 1
                    ReDim Preserve cuts(1 To nCut)
                    cuts(nCut) = gOutCut(j)
                    mBPieces = mBPieces + 1
                Next qi
            End If
        Next j
        If nCut <= 0 Then GoTo NextProf

        nL = StockLensAll(prof, lens)
        If nL <= 0 Then GoTo NextProf
        If Not NestRevAC(cuts, nCut, lens, nL, kerf, bLen, bCuts, nB) Then GoTo NextProf
        For k = 1 To nB
            mBBoards = mBBoards + 1
            mBAlloc = mBAlloc + bLen(k)
            mBUsed = mBUsed + BoardUsed(bCuts(k), kerf)
            mBBF = mBBF + NominalBF(prof, bLen(k))
            price = LumberPrice(prof, bLen(k))
            If price > 0 Then mBLumCost = mBLumCost + price Else mBTbd = mBTbd + 1
        Next k
NextProf:
    Next i

    For i = 1 To gPanN
        mat = Trim$(gPanMat(i))
        If Len(mat) = 0 Then GoTo NextMat
        dup = False
        For j = 1 To i - 1
            If MatsSame(gPanMat(j), mat) Then dup = True: Exit For
        Next j
        If dup Then GoTo NextMat

        nP = 0: Erase pw: Erase ph: area = 0
        For j = 1 To gPanN
            If MatsSame(gPanMat(j), mat) Then
                For qi = 1 To gPanQty(j)
                    nP = nP + 1
                    ReDim Preserve pw(1 To nP): ReDim Preserve ph(1 To nP)
                    pw(nP) = gPanW(j): ph(nP) = gPanH(j)
                    area = area + gPanW(j) * gPanH(j)
                    mBPieces = mBPieces + 1
                Next qi
            End If
        Next j
        If nP <= 0 Then GoTo NextMat

        s = BaselineSheets(mat, pw, ph, nP, kerf, sw, sh)
        If s > 0 Then
            mBSheets = mBSheets + s
            mBSheetAlloc = mBSheetAlloc + s * sw * sh
            mBSheetUsed = mBSheetUsed + area
            price = SheetPrice(mat, sw, sh)
            If price > 0 Then mBSheetCost = mBSheetCost + s * price Else mBTbd = mBTbd + s
        End If
NextMat:
    Next i

    mBMargin = StrengthMargin(gb, gv)
    mBDesc = gb.nSkid & " skids, " & gb.nStr & " stringers, " & IIf(gb.deckPly, "plywood deck", gb.nDeck & " deck boards")
    mBaseOK = True

Done:
    If Err.Number <> 0 Then mBErr = Err.Description & " (error " & Err.Number & ")"
    On Error Resume Next
    gEffOff = False
End Sub

Private Function MatsSame(ByVal a As String, ByVal b As String) As Boolean
    MatsSame = (UCase$(CanonicalSheet(Trim$(a))) = UCase$(CanonicalSheet(Trim$(b))))
End Function

Private Function StockLensAll(ByVal prof As String, ByRef lens() As Double) As Long
    Dim sl As Worksheet, r As Long, L As Double, n As Long, i As Long, j As Long, t As Double
    On Error GoTo Fail
    StockLensAll = 0
    Erase lens
    Set sl = ThisWorkbook.Worksheets("Stock Lumber")
    For r = 5 To 103
        If Trim$(CStr(sl.Cells(r, 1).Value & "")) = prof Then
            If UCase$(Trim$(CStr(sl.Cells(r, 3).Value & ""))) = "YES" And InStr(1, CStr(sl.Cells(r, 5).Value & ""), "Rev AD ballpark", vbTextCompare) = 0 Then
                L = Val(sl.Cells(r, 2).Value & "")
                If L > 0 Then
                    n = n + 1
                    ReDim Preserve lens(1 To n)
                    lens(n) = L
                End If
            End If
        End If
    Next r
    For i = 2 To n
        t = lens(i)
        j = i - 1
        Do While j >= 1
            If Not (lens(j) > t + FIT_EPS) Then Exit Do
            lens(j + 1) = lens(j)
            j = j - 1
        Loop
        lens(j + 1) = t
    Next i
    StockLensAll = n
    Exit Function
Fail:
    StockLensAll = 0
End Function

Private Function LumberPrice(ByVal prof As String, ByVal L As Double) As Double
    Dim sl As Worksheet, r As Long
    LumberPrice = 0
    On Error GoTo Done
    Set sl = ThisWorkbook.Worksheets("Stock Lumber")
    For r = 5 To 103
        If Trim$(CStr(sl.Cells(r, 1).Value & "")) = prof And UCase$(Trim$(CStr(sl.Cells(r, 3).Value & ""))) = "YES" Then
            If Abs(Val(sl.Cells(r, 2).Value & "") - L) < FIT_EPS Then
                If IsNumeric(sl.Cells(r, 6).Value) And CDbl(sl.Cells(r, 6).Value) > 0 Then
                    LumberPrice = CDbl(sl.Cells(r, 6).Value)
                    Exit Function
                End If
            End If
        End If
    Next r
Done:
End Function

Public Function SheetPrice(ByVal mat As String, ByVal sw As Double, ByVal sh As Double) As Double
    Dim st As Worksheet, r As Long, bw As Double, bh As Double
    SheetPrice = 0
    On Error GoTo Done
    Set st = ThisWorkbook.Worksheets("Stock Sheets")
    For r = 5 To 54
        If UCase$(CanonicalSheet(CStr(st.Cells(r, 1).Value & ""))) <> UCase$(CanonicalSheet(mat)) Then GoTo NextRow
        If UCase$(Trim$(CStr(st.Cells(r, 4).Value & ""))) <> "YES" Then GoTo NextRow
        If Not (IsNumeric(st.Cells(r, 2).Value) And IsNumeric(st.Cells(r, 3).Value)) Then GoTo NextRow
        bw = CDbl(st.Cells(r, 2).Value): bh = CDbl(st.Cells(r, 3).Value)
        If bw <= 0 Or bh <= 0 Then GoTo NextRow
        If Not ((Abs(bw - sw) < 0.01 And Abs(bh - sh) < 0.01) Or (Abs(bw - sh) < 0.01 And Abs(bh - sw) < 0.01)) Then GoTo NextRow
        If IsNumeric(st.Cells(r, 7).Value) And CDbl(st.Cells(r, 7).Value) > 0 Then
            SheetPrice = CDbl(st.Cells(r, 7).Value)
            Exit Function
        End If
NextRow:
    Next r
Done:
End Function

Public Sub EffWriteSummary(ByRef g As CrateGeom)
    Dim ws As Worksheet, sp As Worksheet, ps As Worksheet
    Dim r As Long
    Dim pieces As Long, boards As Long, sheets As Long
    Dim lumAlloc As Double, lumBF As Double, lumCost As Double, lumTbd As Long
    Dim sheetCost As Double, sheetTbd As Long, tbdTotal As Long
    Dim lumWaste As Variant, sheetWaste As Variant, baseLumWaste As Variant, baseSheetWaste As Variant
    Dim margin As Double, baseMargin As Double, gov As String
    Dim totCost As Double, baseCost As Double
    Dim u As String, px As Variant, sw As Double, sh As Double, price As Double, wCnt As Double

    If Not LayoutRevAtLeastAD() Then Exit Sub
    On Error GoTo Fail
    Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    ws.Unprotect Password:=""

    pieces = SumNumeric(ws.Range("E13:E42")) + SumNumeric(ws.Range("S13:S42"))
    boards = CLng(Val(ws.Range("E6").Value & ""))

    If IsNumeric(ws.Range("I6").Value) And Len(Trim$(CStr(ws.Range("I6").Value & ""))) > 0 Then
        lumWaste = 1# - CDbl(ws.Range("I6").Value)
    Else
        lumWaste = Empty
    End If

    If StockPlanValid() Then
        Set sp = ThisWorkbook.Worksheets("Stock Plan")
        lumAlloc = SumNumeric(sp.Range("C8:C57"))
        lumBF = SumNumeric(sp.Range("H8:H57"))
        lumCost = SumNumeric(sp.Range("G8:G57"))
        lumTbd = CLng(SumNumeric(sp.Range("I8:I57")))
    Else
        lumAlloc = SumNumeric(ws.Range("AB13:AB42"))
        lumBF = 0
        lumCost = 0
        Set ps = ThisWorkbook.Worksheets("Purchase Summary")
        If IsNumeric(ps.Range("C21").Value) And CDbl(ps.Range("C21").Value) > 0 Then lumCost = CDbl(ps.Range("C21").Value)
        lumTbd = 0
    End If

    sheets = CLng(SumNumeric(ws.Range("W13:W42")))
    If SumNumeric(ws.Range("AA13:AA42")) > 0 Then
        sheetWaste = SumNumeric(ws.Range("X13:X42")) / SumNumeric(ws.Range("AA13:AA42"))
    Else
        sheetWaste = Empty
    End If

    sheetCost = 0: sheetTbd = 0
    For r = 13 To 42
        wCnt = Val(ws.Cells(r, 23).Value & "")
        If wCnt <= 0 Then GoTo NextPanelRow
        u = Trim$(CStr(ws.Cells(r, 21).Value & ""))
        If InStr(1, u, "x", vbTextCompare) = 0 Then GoTo NextPanelRow
        px = Split(u, "x")
        sw = Val(px(0)): sh = Val(px(1))
        If sw <= 0 Or sh <= 0 Then GoTo NextPanelRow
        price = SheetPrice(CStr(ws.Cells(r, 16).Value & ""), sw, sh)
        If price > 0 Then
            sheetCost = sheetCost + wCnt * price
        Else
            sheetTbd = sheetTbd + CLng(wCnt)
        End If
NextPanelRow:
    Next r
    tbdTotal = lumTbd + sheetTbd
    totCost = lumCost + sheetCost

    margin = StrengthMargin(g, gov)

    If mBaseOK Then
        If mBAlloc > 0 Then baseLumWaste = (mBAlloc - mBUsed) / mBAlloc Else baseLumWaste = Empty
        If mBSheetAlloc > 0 Then baseSheetWaste = (mBSheetAlloc - mBSheetUsed) / mBSheetAlloc Else baseSheetWaste = Empty
        baseCost = mBLumCost + mBSheetCost
        baseMargin = mBMargin
    End If

    WriteMetric ws, 129, mBaseOK, mBPieces, pieces, "0", , "+0;-0;0"
    WriteMetric ws, 130, mBaseOK, mBBoards, boards, "0", "Rev AD cost-optimal nest vs Rev AC next-fit on the Rev AC stock list", "+0;-0;0"
    WriteMetric ws, 131, mBaseOK, mBBF, lumBF, "0.0", , "+0.0;-0.0;0.0"
    WriteWasteRow ws, 132, mBaseOK, baseLumWaste, lumWaste
    WriteMetric ws, 133, mBaseOK, mBSheets, sheets, "0", "Rev AD sheet nest (strong axis kept) vs Rev AC shelf nest", "+0;-0;0"
    WriteWasteRow ws, 134, mBaseOK, baseSheetWaste, sheetWaste
    WriteCostRow ws, 135, mBaseOK, baseCost, totCost, tbdTotal
    WriteMarginRow ws, 136, mBaseOK, baseMargin, margin

    If Not mBaseOK Then ws.Range("AI129").Value = "house-style baseline not available: " & mBErr
    With ws.Range("AF137")
        .Value = EffChangeText(g, boards, sheets)
        .HorizontalAlignment = xlLeft
        .WrapText = False
    End With
    Exit Sub

Fail:
    On Error Resume Next
    ws.Range("AF137").Value = "summary error: " & Err.Description
End Sub

Private Function SumNumeric(ByVal rng As Range) As Double
    Dim c As Range, s As Double
    For Each c In rng.Cells
        If IsNumeric(c.Value) Then s = s + CDbl(c.Value)
    Next c
    SumNumeric = s
End Function

Private Sub WriteMetric(ByVal ws As Worksheet, ByVal row As Long, ByVal baseOK As Boolean, _
    ByVal baseVal As Double, ByVal desVal As Double, ByVal numFmt As String, _
    Optional ByVal note As String = "", Optional ByVal chgFmt As String = "0")
    If baseOK Then
        ws.Cells(row, 32).Value = baseVal
        ws.Cells(row, 32).NumberFormat = numFmt
        ws.Cells(row, 33).Value = desVal
        ws.Cells(row, 33).NumberFormat = numFmt
        ws.Cells(row, 34).Value = desVal - baseVal
        ws.Cells(row, 34).NumberFormat = chgFmt
    Else
        ws.Cells(row, 32).Value = "n/a"
        ws.Cells(row, 33).Value = desVal
        ws.Cells(row, 33).NumberFormat = numFmt
        ws.Cells(row, 34).Value = "n/a"
    End If
    If Len(note) > 0 Then ws.Cells(row, 35).Value = note
End Sub

Private Sub WriteWasteRow(ByVal ws As Worksheet, ByVal row As Long, ByVal baseOK As Boolean, _
    ByVal baseWaste As Variant, ByVal desWaste As Variant)
    If baseOK Then
        If IsEmpty(baseWaste) Then
            ws.Cells(row, 32).ClearContents
        Else
            ws.Cells(row, 32).Value = baseWaste
            ws.Cells(row, 32).NumberFormat = "0.0%"
        End If
    Else
        ws.Cells(row, 32).Value = "n/a"
    End If
    If IsEmpty(desWaste) Then
        ws.Cells(row, 33).ClearContents
        ws.Cells(row, 34).ClearContents
    Else
        ws.Cells(row, 33).Value = desWaste
        ws.Cells(row, 33).NumberFormat = "0.0%"
        If baseOK And Not IsEmpty(baseWaste) Then
            ws.Cells(row, 34).Value = CDbl(desWaste) - CDbl(baseWaste)
            ws.Cells(row, 34).NumberFormat = "+0.0%;-0.0%"
        Else
            ws.Cells(row, 34).Value = "n/a"
        End If
    End If
End Sub

Private Sub WriteCostRow(ByVal ws As Worksheet, ByVal row As Long, ByVal baseOK As Boolean, _
    ByVal baseCost As Double, ByVal desCost As Double, ByVal tbdTotal As Long)
    Dim note As String
    note = "stock prices on Stock Lumber / Stock Sheets"
    If tbdTotal > 0 Then note = note & "; " & tbdTotal & " TBD item(s) not priced"
    If baseOK Then
        ws.Cells(row, 32).Value = baseCost
        ws.Cells(row, 32).NumberFormat = "$#,##0.00"
        ws.Cells(row, 33).Value = desCost
        ws.Cells(row, 33).NumberFormat = "$#,##0.00"
        ws.Cells(row, 34).Value = desCost - baseCost
        ws.Cells(row, 34).NumberFormat = "+$#,##0.00;-$#,##0.00"
    Else
        ws.Cells(row, 32).Value = "n/a"
        ws.Cells(row, 33).Value = desCost
        ws.Cells(row, 33).NumberFormat = "$#,##0.00"
        ws.Cells(row, 34).Value = "n/a"
    End If
    ws.Cells(row, 35).Value = note
End Sub

Private Sub WriteMarginRow(ByVal ws As Worksheet, ByVal row As Long, ByVal baseOK As Boolean, _
    ByVal baseMargin As Double, ByVal margin As Double)
    Const NOTE As String = "min of deck / stringers / 4-way skids at the safety factor; >= 1.00 passes"
    If margin <= 0 Then
        ws.Cells(row, 33).Value = "n/a (no weight)"
        ws.Cells(row, 34).Value = "n/a"
    Else
        ws.Cells(row, 33).Value = margin
        ws.Cells(row, 33).NumberFormat = "0.00"
        If baseOK And baseMargin > 0 Then
            ws.Cells(row, 34).Value = margin - baseMargin
            ws.Cells(row, 34).NumberFormat = "+0.00;-0.00;0.00"
        Else
            ws.Cells(row, 34).Value = "n/a"
        End If
    End If
    If baseOK Then
        If baseMargin <= 0 Then
            ws.Cells(row, 32).Value = "n/a (no weight)"
        Else
            ws.Cells(row, 32).Value = baseMargin
            ws.Cells(row, 32).NumberFormat = "0.00"
        End If
    Else
        ws.Cells(row, 32).Value = "n/a"
    End If
    ws.Cells(row, 35).Value = NOTE
End Sub

Private Function EffChangeText(ByRef g As CrateGeom, ByVal boards As Long, ByVal sheets As Long) As String
    Dim parts() As String, n As Long, i As Long, s As String
    n = 0
    If g.lsOn Then
        n = n + 1
        ReDim Preserve parts(1 To n)
        parts(n) = "load sizing: " & g.nSkid & " skids, " & g.nStr & " stringers, " & _
            IIf(g.deckPly, "plywood deck", g.nDeck & " deck boards") & " (house " & mBDesc & ")"
    End If
    If g.snapCut > 0 Then
        n = n + 1
        ReDim Preserve parts(1 To n)
        parts(n) = "deck boards " & NumTxt(g.snapCut) & " in shorter"
    End If
    If mBaseOK Then
        If mBBoards <> boards Then
            n = n + 1
            ReDim Preserve parts(1 To n)
            parts(n) = "lumber boards " & mBBoards & " -> " & boards
        End If
        If mBSheets <> sheets Then
            n = n + 1
            ReDim Preserve parts(1 To n)
            parts(n) = "sheets " & mBSheets & " -> " & sheets
        End If
    End If
    If n = 0 Then
        EffChangeText = "no change from the house style"
    Else
        s = parts(1)
        For i = 2 To n
            s = s & "; " & parts(i)
        Next i
        EffChangeText = s
    End If
End Function
