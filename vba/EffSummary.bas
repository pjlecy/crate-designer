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
Private mCostNote As String
Private mBTbdTxt As String      ' baseline boards / sheets with no price, e.g. "3 x 4x4 x 192 in"
Private mBTbdEst As Double      ' those at the profile's dearest priced $/in (estimate)
Private mBTbdUnest As Long      ' of those, items with no priced length at all (1x4 runners)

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
    mBMargin = 0: mBDesc = "": mBErr = "": mBTbdTxt = "": mBTbdEst = 0: mBTbdUnest = 0
    Dim bTbd As Object
    Set bTbd = CreateObject("Scripting.Dictionary")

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
            If price > 0 Then
                mBLumCost = mBLumCost + price
            Else
                mBTbd = mBTbd + 1
                TbdAdd bTbd, TbdItem(prof, bLen(k)), mBTbdEst, mBTbdUnest, ProfRate(prof) * bLen(k)
            End If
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
            If price > 0 Then
                mBSheetCost = mBSheetCost + s * price
            Else
                mBTbd = mBTbd + s
                For k = 1 To s: TbdAdd bTbd, mat & " sheet", mBTbdEst, mBTbdUnest, 0: Next k
            End If
        End If
NextMat:
    Next i

    mBMargin = StrengthMargin(gb, gv)
    mBDesc = gb.nSkid & " skids, " & gb.nStr & " stringers, " & IIf(gb.deckPly, "plywood deck", gb.nDeck & " deck boards")
    mBTbdTxt = TbdText(bTbd)
    mBaseOK = True

Done:
    If Err.Number <> 0 Then mBErr = Err.Description & " (error " & Err.Number & ")"
    On Error Resume Next
    gEffOff = False
End Sub

' ---- unpriced (TBD) stock: named, counted and estimated so the cost comparison is never silent
Private Function TbdItem(ByVal prof As String, ByVal L As Double) As String
    TbdItem = prof & " x " & IIf(Abs(L - Round(L, 0)) < 0.000001, CStr(Round(L, 0)), Format$(L, "0.0#")) & " in" & IIf(prof = RUNNER_PROF, " (runners)", "")
End Function

Private Sub TbdAdd(ByVal dict As Object, ByVal item As String, ByRef est As Double, ByRef unest As Long, ByVal estCost As Double)
    dict(item) = dict(item) + 1
    If estCost > 0 Then est = est + estCost Else unest = unest + 1
End Sub

Private Function TbdText(ByVal dict As Object) As String
    Dim k As Variant, s As String
    For Each k In dict.Keys
        s = s & IIf(Len(s) > 0, ", ", "") & dict(k) & " x " & k
    Next k
    TbdText = s
End Function

' Dearest priced $/in of an active stock length of this profile (0 = no length of it is priced).
Private Function ProfRate(ByVal prof As String) As Double
    Dim sl As Worksheet, r As Long, L As Double, p As Double
    On Error GoTo Done
    Set sl = ThisWorkbook.Worksheets("Stock Lumber")
    For r = 5 To 103
        If Trim$(CStr(sl.Cells(r, 1).Value & "")) = prof And UCase$(Trim$(CStr(sl.Cells(r, 3).Value & ""))) = "YES" Then
            L = Val(sl.Cells(r, 2).Value & "")
            If L > 0 And IsNumeric(sl.Cells(r, 6).Value) Then
                p = CDbl(sl.Cells(r, 6).Value)
                If p > 0 And p / L > ProfRate Then ProfRate = p / L
            End If
        End If
    Next r
Done:
End Function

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
                If PosNum(sl.Cells(r, 6).Value) > 0 Then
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
        If PosNum(st.Cells(r, 7).Value) > 0 Then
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
    Dim dTbd As Object, dEst As Double, dUnest As Long, rr As Long, tp As String, tl As Double, tn As Long, tq As Long
    Set dTbd = CreateObject("Scripting.Dictionary")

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
        For rr = 8 To 400
            tp = Trim$(CStr(sp.Cells(rr, 10).Value & ""))
            If Len(tp) = 0 Then Exit For
            tl = Val(sp.Cells(rr, 11).Value & ""): tn = CLng(Val(sp.Cells(rr, 12).Value & ""))
            If tl > 0 And tn > 0 Then
                If LumberPrice(tp, tl) <= 0 Then
                    For tq = 1 To tn: TbdAdd dTbd, TbdItem(tp, tl), dEst, dUnest, ProfRate(tp) * tl: Next tq
                End If
            End If
        Next rr
    Else
        lumAlloc = SumNumeric(ws.Range("AB13:AB42"))
        lumBF = 0
        lumCost = 0
        Set ps = ThisWorkbook.Worksheets("Purchase Summary")
        If PosNum(ps.Range("C21").Value) > 0 Then lumCost = PosNum(ps.Range("C21").Value)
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
            For tq = 1 To CLng(wCnt): TbdAdd dTbd, CanonicalSheet(CStr(ws.Cells(r, 16).Value & "")) & " sheet", dEst, dUnest, 0: Next tq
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
    WriteUnpricedNote ws, 135, mBaseOK, baseCost, totCost, TbdText(dTbd), dEst, dUnest
    WriteMarginRow ws, 136, mBaseOK, baseMargin, margin

    If Not mBaseOK Then ws.Range("AI129").Value = "house-style baseline not available: " & mBErr
    With ws.Range("AF137")
        .Value = EffChangeText(g, boards, sheets, baseCost, totCost, baseLumWaste, lumWaste, tbdTotal)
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

' Unpriced (TBD) stock is left out of the $ on both sides; say which items, and give a like-for-like estimate when every
' unpriced item has a priced length of its profile to borrow a $/in from (1x4 runners have none, so no estimate then).
Private Sub WriteUnpricedNote(ByVal ws As Worksheet, ByVal row As Long, ByVal baseOK As Boolean, ByVal baseCost As Double, _
    ByVal totCost As Double, ByVal adTxt As String, ByVal adEst As Double, ByVal adUnest As Long)
    Dim s As String
    mCostNote = ""
    If Len(adTxt) = 0 And (Not baseOK Or Len(mBTbdTxt) = 0) Then
        ws.Cells(row, 35).Interior.Pattern = xlNone
        Exit Sub
    End If
    s = "UNPRICED (TBD, left out of the $): Rev AD " & IIf(Len(adTxt) > 0, adTxt, "none")
    If baseOK Then s = s & "; Rev AC baseline " & IIf(Len(mBTbdTxt) > 0, mBTbdTxt, "none")
    If baseOK And adUnest = 0 And mBTbdUnest = 0 Then
        mCostNote = "est. like-for-like " & Format$(baseCost + mBTbdEst, "$#,##0.00") & " -> " & Format$(totCost + adEst, "$#,##0.00")
        s = s & ". " & mCostNote & " (unpriced boards at their profile's dearest priced $/in)"
    Else
        mCostNote = "not like-for-like: unpriced stock excluded"
        s = s & ". Not like-for-like: some items have no priced length to estimate from - enter prices on Stock Lumber / Stock Sheets"
    End If
    ws.Cells(row, 35).Value = s
    ws.Cells(row, 35).Interior.Color = RGB(254, 243, 199)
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

Private Function EffChangeText(ByRef g As CrateGeom, ByVal boards As Long, ByVal sheets As Long, _
    Optional ByVal baseCost As Double = 0, Optional ByVal totCost As Double = 0, _
    Optional ByVal baseLumWaste As Variant, Optional ByVal lumWaste As Variant, Optional ByVal tbdTotal As Long = 0) As String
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
        ' Same board / sheet counts can still mean a cheaper stock mix or less waste: say so (never "no change" when cost moved).
        If Not IsMissing(baseLumWaste) And Not IsMissing(lumWaste) Then
            If Not IsEmpty(baseLumWaste) And Not IsEmpty(lumWaste) Then
                If Abs(CDbl(baseLumWaste) - CDbl(lumWaste)) >= 0.0005 Then
                    n = n + 1
                    ReDim Preserve parts(1 To n)
                    parts(n) = "lumber waste " & Format$(CDbl(baseLumWaste), "0.0%") & " -> " & Format$(CDbl(lumWaste), "0.0%")
                End If
            End If
        End If
        If Abs(baseCost - totCost) >= 0.005 Then
            n = n + 1
            ReDim Preserve parts(1 To n)
            parts(n) = "cost " & Format$(baseCost, "$#,##0.00") & " -> " & Format$(totCost, "$#,##0.00") & _
                IIf(Len(mCostNote) > 0, " priced stock only; " & mCostNote & " (see cost note)", "")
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
