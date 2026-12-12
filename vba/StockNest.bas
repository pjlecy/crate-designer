Attribute VB_Name = "StockNest"
Option Explicit
Public Const SP_SHEET As String = "Stock Plan"
' Rev AD: cut-from-stock nesting. Packs the actual lumber cuts of one profile into purchasable stock lengths
' (lowest cost with the stock prices, then least allocated length (= least waste), then fewest boards). Also a replica of the
' Rev AC formula method (next-fit decreasing) used for the house-style baseline in the efficiency summary.

Private Const FIT_EPS As Double = 0.000001
Private Const COST_EPS As Double = 0.005
Private Const KNAPSACK_NODE_CAP As Long = 20000

' ---------------------------------------------------------------- board feet and list parsing

' A cell's positive number, 0 for text such as "TBD", blanks and errors (VBA's And does not short-circuit,
' so IsNumeric(x) And CDbl(x) > 0 raised a Type mismatch on a "TBD" price).
Public Function PosNum(ByVal v As Variant) As Double
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    If Not IsNumeric(v) Then Exit Function
    If CDbl(v) > 0 Then PosNum = CDbl(v)
End Function

Public Function NominalBF(ByVal prof As String, ByVal lenIn As Double) As Double
    Dim p As String, xPos As Long, a As Double, b As Double
    p = LCase$(Replace(Replace(Trim$(prof), " ", ""), ChrW(215), "x"))
    xPos = InStr(p, "x")
    If xPos < 2 Or xPos >= Len(p) Then Exit Function
    a = Val(Left$(p, xPos - 1))
    b = Val(Mid$(p, xPos + 1))
    If a <= 0 Or b <= 0 Then Exit Function
    NominalBF = a * b * lenIn / 144#
End Function

Public Function ParseLenList(ByVal s As String, ByRef lens() As Double) As Long
    Dim raw As String, parts As Variant, i As Long, j As Long, v As Double, n As Long
    ParseLenList = 0
    Erase lens
    If Len(Trim$(s)) = 0 Then Exit Function
    raw = Replace(Replace(Trim$(s), ";", ","), " ", ",")
    parts = Split(raw, ",")
    For i = 0 To UBound(parts)
        v = Val(Trim$(CStr(parts(i))))
        If v > 0 Then
            For j = 1 To n
                If Abs(lens(j) - v) < FIT_EPS Then GoTo NextPart
            Next j
            n = n + 1
            ReDim Preserve lens(1 To n)
            lens(n) = v
NextPart:
        End If
    Next i
    If n = 0 Then Exit Function
    InsSortD lens, n
    ParseLenList = n
End Function

Public Function BoardUsed(ByVal cutList As String, ByVal kerf As Double) As Double
    Dim parts As Variant, i As Long, k As Long, s As Double, v As Double
    If Len(Trim$(cutList)) = 0 Then Exit Function
    parts = Split(cutList, "|")
    For i = 0 To UBound(parts)
        v = Val(Trim$(CStr(parts(i))))
        If v > 0 Then s = s + v: k = k + 1
    Next i
    If k = 0 Then Exit Function
    BoardUsed = s + (k - 1) * kerf
End Function

' ---------------------------------------------------------------- Rev AC next-fit replica

Public Function NestRevAC(ByRef cuts() As Double, ByVal n As Long, ByRef lens() As Double, ByVal nL As Long, _
    ByVal kerf As Double, ByRef bLen() As Double, ByRef bCuts() As String, ByRef nB As Long) As Boolean
    Dim S() As Double, nS As Long, maxS As Double
    Dim sN As Long, sA As Double, sPick As Double
    Dim mN As Long, mA As Double
    nB = 0
    NestRevAC = False
    Erase bLen
    Erase bCuts
    If n <= 0 Or nL <= 0 Then Exit Function
    nS = FilterFitting(cuts, n, lens, nL, S, maxS)
    If nS <= 0 Then Exit Function
    InsSortDesc S, nS
    EvalSingleBest lens, nL, S, nS, kerf, maxS, sN, sA, sPick
    EvalMixed lens, nL, S, nS, kerf, mN, mA
    If mN > 0 And (sN >= 9999 Or mN < sN Or (mN = sN And mA < sA - FIT_EPS)) Then
        RunNextFitMixed lens, nL, S, nS, kerf, bLen, bCuts, nB
    ElseIf sN < 9999 Then
        RunNextFitSingle sPick, S, nS, kerf, bLen, bCuts, nB
    End If
    If nB > 0 Then NestRevAC = True
End Function

' ---------------------------------------------------------------- best-cost nesting

Public Function NestBest(ByRef cuts() As Double, ByVal n As Long, ByRef lens() As Double, ByRef costs() As Double, _
    ByVal nL As Long, ByVal kerf As Double, ByRef bLen() As Double, ByRef bCuts() As String, ByRef nB As Long, _
    ByRef totCost As Double, ByRef totAlloc As Double) As Boolean
    Dim S() As Double, nS As Long, maxS As Double
    Dim pbLen() As Double, pbCuts() As String, pnB As Long, pCost As Double, pAlloc As Double
    Dim bestLen() As Double, bestCuts() As String, bestN As Long
    Dim bestCost As Double, bestAlloc As Double, haveBest As Boolean
    Dim i As Long
    nB = 0
    totCost = 0
    totAlloc = 0
    NestBest = False
    Erase bLen
    Erase bCuts
    If n <= 0 Or nL <= 0 Then Exit Function
    nS = FilterFitting(cuts, n, lens, nL, S, maxS)
    If nS <= 0 Then Exit Function
    InsSortDesc S, nS
    haveBest = False
    bestCost = 9E+99
    bestAlloc = 9E+99
    bestN = 0
    For i = 1 To nL
        If lens(i) + FIT_EPS >= maxS Then
            If BuildFFD(S, nS, lens(i), kerf, pbLen, pbCuts, pnB) Then
                ApplyDownsize pbLen, pbCuts, pnB, lens, costs, nL, kerf
                PlanMetrics pbLen, pbCuts, pnB, lens, costs, nL, pCost, pAlloc
                If PlanBetter(pCost, pAlloc, pnB, bestCost, bestAlloc, bestN, haveBest) Then
                    CopyPlan pbLen, pbCuts, pnB, bestLen, bestCuts, bestN
                    bestCost = pCost: bestAlloc = pAlloc: haveBest = True
                End If
            End If
        End If
    Next i
    If BuildKnapsack(S, nS, lens, costs, nL, kerf, pbLen, pbCuts, pnB) Then
        ApplyDownsize pbLen, pbCuts, pnB, lens, costs, nL, kerf
        PlanMetrics pbLen, pbCuts, pnB, lens, costs, nL, pCost, pAlloc
        If PlanBetter(pCost, pAlloc, pnB, bestCost, bestAlloc, bestN, haveBest) Then
            CopyPlan pbLen, pbCuts, pnB, bestLen, bestCuts, bestN
            bestCost = pCost: bestAlloc = pAlloc: haveBest = True
        End If
    End If
    If NestRevAC(S, nS, lens, nL, kerf, pbLen, pbCuts, pnB) Then
        ApplyDownsize pbLen, pbCuts, pnB, lens, costs, nL, kerf
        PlanMetrics pbLen, pbCuts, pnB, lens, costs, nL, pCost, pAlloc
        If PlanBetter(pCost, pAlloc, pnB, bestCost, bestAlloc, bestN, haveBest) Then
            CopyPlan pbLen, pbCuts, pnB, bestLen, bestCuts, bestN
            bestCost = pCost: bestAlloc = pAlloc: haveBest = True
        End If
    End If
    If Not haveBest Or bestN <= 0 Then Exit Function
    SortPlanOutput bestLen, bestCuts, bestN, kerf
    CopyPlan bestLen, bestCuts, bestN, bLen, bCuts, nB
    totCost = bestCost
    totAlloc = bestAlloc
    NestBest = True
End Function

' ---------------------------------------------------------------- private helpers

Private Function NumTxt(ByVal x As Double) As String
    NumTxt = Replace(CStr(Round(x, 6)), ",", ".")
End Function

Private Sub InsSortD(ByRef a() As Double, ByVal n As Long)
    Dim i As Long, j As Long, t As Double
    For i = 2 To n
        t = a(i)
        j = i - 1
        Do While j >= 1
            If Not (a(j) > t + FIT_EPS) Then Exit Do
            a(j + 1) = a(j)
            j = j - 1
        Loop
        a(j + 1) = t
    Next i
End Sub

Private Sub InsSortDesc(ByRef a() As Double, ByVal n As Long)
    Dim i As Long, j As Long, t As Double
    For i = 2 To n
        t = a(i)
        j = i - 1
        Do While j >= 1
            If Not (a(j) < t - FIT_EPS) Then Exit Do
            a(j + 1) = a(j)
            j = j - 1
        Loop
        a(j + 1) = t
    Next i
End Sub

Private Function FilterFitting(ByRef cuts() As Double, ByVal n As Long, ByRef lens() As Double, ByVal nL As Long, _
    ByRef out() As Double, ByRef maxFit As Double) As Long
    Dim i As Long, j As Long, maxL As Double, nS As Long
    maxFit = 0
    maxL = 0
    For j = 1 To nL
        If lens(j) > maxL Then maxL = lens(j)
    Next j
    For i = 1 To n
        If cuts(i) > 0 And cuts(i) <= maxL + FIT_EPS Then
            nS = nS + 1
            ReDim Preserve out(1 To nS)
            out(nS) = cuts(i)
            If out(nS) > maxFit Then maxFit = out(nS)
        End If
    Next i
    FilterFitting = nS
End Function

Private Function CutListFits(ByVal L As Double, ByVal cutList As String, ByVal kerf As Double) As Boolean
    CutListFits = (BoardUsed(cutList, kerf) <= L + FIT_EPS)
End Function

Private Function SmallestLenGE(ByRef lens() As Double, ByVal nL As Long, ByVal c As Double) As Double
    Dim i As Long, best As Double
    best = 0
    For i = 1 To nL
        If lens(i) + FIT_EPS >= c Then
            If best = 0 Or lens(i) < best Then best = lens(i)
        End If
    Next i
    SmallestLenGE = best
End Function

Private Sub EvalSingleBest(ByRef lens() As Double, ByVal nL As Long, ByRef S() As Double, ByVal nS As Long, _
    ByVal kerf As Double, ByVal maxS As Double, ByRef bestN As Long, ByRef bestA As Double, ByRef bestL As Double)
    Dim i As Long, nB As Long, a As Double
    Dim tLen() As Double, tCuts() As String
    bestN = 9999
    bestA = 9E+99
    bestL = 0
    For i = 1 To nL
        If lens(i) + FIT_EPS >= maxS Then
            RunNextFitSingle lens(i), S, nS, kerf, tLen, tCuts, nB
            a = nB * lens(i)
            If nB < bestN Or (nB = bestN And a < bestA - FIT_EPS) Or (nB = bestN And Abs(a - bestA) <= FIT_EPS And lens(i) < bestL) Then
                bestN = nB
                bestA = a
                bestL = lens(i)
            End If
        End If
    Next i
End Sub

Private Sub EvalMixed(ByRef lens() As Double, ByVal nL As Long, ByRef S() As Double, ByVal nS As Long, _
    ByVal kerf As Double, ByRef mN As Long, ByRef mA As Double)
    Dim tLen() As Double, tCuts() As String
    mN = 0
    mA = 0
    RunNextFitMixed lens, nL, S, nS, kerf, tLen, tCuts, mN
    If mN > 0 Then
        mA = SumArr(tLen, mN)
    End If
End Sub

Private Function SumArr(ByRef a() As Double, ByVal n As Long) As Double
    Dim i As Long, s As Double
    For i = 1 To n
        s = s + a(i)
    Next i
    SumArr = s
End Function

Private Sub RunNextFitSingle(ByVal L As Double, ByRef S() As Double, ByVal nS As Long, ByVal kerf As Double, _
    ByRef bLen() As Double, ByRef bCuts() As String, ByRef nB As Long)
    Dim i As Long, c As Double, openBoard As Boolean, remRoom As Double
    Dim cnt() As Long, pcs() As Double
    nB = 0
    Erase bLen
    Erase bCuts
    If L <= 0 Or nS <= 0 Then Exit Sub
    ReDim cnt(1 To nS)
    ReDim pcs(1 To nS, 1 To nS)
    For i = 1 To nS
        c = S(i)
        If openBoard And c + kerf <= remRoom + FIT_EPS Then
            remRoom = remRoom - c - kerf
            cnt(nB) = cnt(nB) + 1
            pcs(nB, cnt(nB)) = c
        Else
            nB = nB + 1
            ReDim Preserve bLen(1 To nB)
            ReDim Preserve bCuts(1 To nB)
            bLen(nB) = L
            cnt(nB) = 1
            pcs(nB, 1) = c
            remRoom = L - c
            openBoard = True
        End If
    Next i
    For i = 1 To nB
        bCuts(i) = JoinCuts(pcs, i, cnt(i))
    Next i
End Sub

Private Sub RunNextFitMixed(ByRef lens() As Double, ByVal nL As Long, ByRef S() As Double, ByVal nS As Long, _
    ByVal kerf As Double, ByRef bLen() As Double, ByRef bCuts() As String, ByRef nB As Long)
    Dim i As Long, c As Double, L As Double, openBoard As Boolean, remRoom As Double
    Dim cnt() As Long, pcs() As Double
    nB = 0
    Erase bLen
    Erase bCuts
    If nS <= 0 Or nL <= 0 Then Exit Sub
    ReDim cnt(1 To nS)
    ReDim pcs(1 To nS, 1 To nS)
    For i = 1 To nS
        c = S(i)
        If openBoard And c + kerf <= remRoom + FIT_EPS Then
            remRoom = remRoom - c - kerf
            cnt(nB) = cnt(nB) + 1
            pcs(nB, cnt(nB)) = c
        Else
            L = SmallestLenGE(lens, nL, c)
            If L <= 0 Then GoTo NextCut
            nB = nB + 1
            ReDim Preserve bLen(1 To nB)
            ReDim Preserve bCuts(1 To nB)
            bLen(nB) = L
            cnt(nB) = 1
            pcs(nB, 1) = c
            remRoom = L - c
            openBoard = True
        End If
NextCut:
    Next i
    For i = 1 To nB
        bCuts(i) = JoinCuts(pcs, i, cnt(i))
    Next i
End Sub

Private Function JoinCuts(ByRef pcs() As Double, ByVal boardIdx As Long, ByVal k As Long) As String
    Dim i As Long, s As String
    For i = 1 To k
        s = s & IIf(Len(s) > 0, "|", "") & NumTxt(pcs(boardIdx, i))
    Next i
    JoinCuts = s
End Function

Private Function BuildFFD(ByRef S() As Double, ByVal nS As Long, ByVal L As Double, ByVal kerf As Double, _
    ByRef bLen() As Double, ByRef bCuts() As String, ByRef nB As Long) As Boolean
    Dim i As Long, b As Long, c As Double, remRoom() As Double, cnt() As Long, pcs() As Double
    BuildFFD = False
    nB = 0
    Erase bLen
    Erase bCuts
    If nS <= 0 Or L <= 0 Then Exit Function
    ReDim remRoom(1 To nS)
    ReDim cnt(1 To nS)
    ReDim pcs(1 To nS, 1 To nS)
    For i = 1 To nS
        c = S(i)
        For b = 1 To nB
            If cnt(b) = 0 Then
                If c <= L + FIT_EPS Then GoTo PlaceOnB
            ElseIf c + kerf <= remRoom(b) + FIT_EPS Then
                GoTo PlaceOnB
            End If
        Next b
        nB = nB + 1
        b = nB
        ReDim Preserve remRoom(1 To nB)
        ReDim Preserve cnt(1 To nB)
        cnt(b) = 0
PlaceOnB:
        cnt(b) = cnt(b) + 1
        pcs(b, cnt(b)) = c
        If cnt(b) = 1 Then
            remRoom(b) = L - c
        Else
            remRoom(b) = remRoom(b) - c - kerf
        End If
    Next i
    ReDim bLen(1 To nB)
    ReDim bCuts(1 To nB)
    For b = 1 To nB
        bLen(b) = L
        bCuts(b) = JoinCuts(pcs, b, cnt(b))
    Next b
    BuildFFD = (nB > 0)
End Function

Private Sub ApplyDownsize(ByRef bLen() As Double, ByRef bCuts() As String, ByVal nB As Long, _
    ByRef lens() As Double, ByRef costs() As Double, ByVal nL As Long, ByVal kerf As Double)
    Dim i As Long, j As Long, bestJ As Long, bestCost As Double, pick As Boolean
    For i = 1 To nB
        bestJ = 0
        bestCost = 0
        For j = 1 To nL
            If CutListFits(lens(j), bCuts(i), kerf) Then
                pick = (bestJ = 0)
                If Not pick Then pick = (costs(j) < bestCost - FIT_EPS Or (Abs(costs(j) - bestCost) <= FIT_EPS And lens(j) < lens(bestJ)))
                If pick Then
                    bestJ = j
                    bestCost = costs(j)
                End If
            End If
        Next j
        If bestJ > 0 Then bLen(i) = lens(bestJ)
    Next i
End Sub

Private Sub PlanMetrics(ByRef bLen() As Double, ByRef bCuts() As String, ByVal nB As Long, _
    ByRef lens() As Double, ByRef costs() As Double, ByVal nL As Long, ByRef totCost As Double, ByRef totAlloc As Double)
    Dim i As Long, j As Long
    totCost = 0
    totAlloc = 0
    For i = 1 To nB
        totAlloc = totAlloc + bLen(i)
        For j = 1 To nL
            If Abs(lens(j) - bLen(i)) < FIT_EPS Then
                totCost = totCost + costs(j)
                Exit For
            End If
        Next j
    Next i
End Sub

Private Function PlanBetter(ByVal pCost As Double, ByVal pAlloc As Double, ByVal pN As Long, _
    ByVal bestCost As Double, ByVal bestAlloc As Double, ByVal bestN As Long, ByVal haveBest As Boolean) As Boolean
    If Not haveBest Then PlanBetter = True: Exit Function
    If pCost < bestCost - COST_EPS Then PlanBetter = True: Exit Function
    If pCost > bestCost + COST_EPS Then PlanBetter = False: Exit Function
    If pAlloc < bestAlloc - FIT_EPS Then PlanBetter = True: Exit Function
    If pAlloc > bestAlloc + FIT_EPS Then PlanBetter = False: Exit Function
    PlanBetter = (pN < bestN)
End Function

Private Sub CopyPlan(ByRef sLen() As Double, ByRef sCuts() As String, ByVal sN As Long, _
    ByRef dLen() As Double, ByRef dCuts() As String, ByRef dN As Long)
    Dim i As Long
    dN = sN
    Erase dLen
    Erase dCuts
    If sN <= 0 Then Exit Sub
    ReDim dLen(1 To sN)
    ReDim dCuts(1 To sN)
    For i = 1 To sN
        dLen(i) = sLen(i)
        dCuts(i) = sCuts(i)
    Next i
End Sub

Private Sub SortPlanOutput(ByRef bLen() As Double, ByRef bCuts() As String, ByVal nB As Long, ByVal kerf As Double)
    Dim i As Long, j As Long, tL As Double, tC As String, uI As Double, uJ As Double
    For i = 1 To nB
        bCuts(i) = JoinCutsDesc(bCuts(i))
    Next i
    For i = 2 To nB
        j = i
        Do While j > 1
            uI = BoardUsed(bCuts(j), kerf)
            uJ = BoardUsed(bCuts(j - 1), kerf)
            If bLen(j) > bLen(j - 1) + FIT_EPS Or (Abs(bLen(j) - bLen(j - 1)) <= FIT_EPS And uI > uJ + FIT_EPS) Then
                tL = bLen(j): tC = bCuts(j)
                bLen(j) = bLen(j - 1): bCuts(j) = bCuts(j - 1)
                bLen(j - 1) = tL: bCuts(j - 1) = tC
                j = j - 1
            Else
                Exit Do
            End If
        Loop
    Next i
End Sub

Private Function JoinCutsDesc(ByVal cutList As String) As String
    Dim parts As Variant, vals() As Double, n As Long, i As Long, s As String
    If Len(Trim$(cutList)) = 0 Then Exit Function
    parts = Split(cutList, "|")
    n = 0
    For i = 0 To UBound(parts)
        If Val(Trim$(CStr(parts(i)))) > 0 Then
            n = n + 1
            ReDim Preserve vals(1 To n)
            vals(n) = Val(Trim$(CStr(parts(i))))
        End If
    Next i
    InsSortDesc vals, n
    For i = 1 To n
        s = s & IIf(Len(s) > 0, "|", "") & NumTxt(vals(i))
    Next i
    JoinCutsDesc = s
End Function

Private Function BuildKnapsack(ByRef S() As Double, ByVal nS As Long, ByRef lens() As Double, ByRef costs() As Double, _
    ByVal nL As Long, ByVal kerf As Double, ByRef bLen() As Double, ByRef bCuts() As String, ByRef nB As Long) As Boolean
    Dim remPcs() As Double, nRem As Long, p As Double
    Dim pickLen() As Double, pickCuts() As String, pickN As Long
    Dim boardLen As Double, boardCuts As String
    nB = 0
    Erase bLen
    Erase bCuts
    BuildKnapsack = False
    If nS <= 0 Then Exit Function
    ReDim remPcs(1 To nS)
    CopyDoubles S, nS, remPcs, nRem
    InsSortDesc remPcs, nRem
    Do While nRem > 0
        p = remPcs(1)
        If Not KnapsackPickBoard(remPcs, nRem, p, lens, costs, nL, kerf, boardLen, boardCuts) Then Exit Do
        pickN = pickN + 1
        ReDim Preserve pickLen(1 To pickN)
        ReDim Preserve pickCuts(1 To pickN)
        pickLen(pickN) = boardLen
        pickCuts(pickN) = boardCuts
        RemoveCutList remPcs, nRem, boardCuts
        InsSortDesc remPcs, nRem
    Loop
    If pickN <= 0 Or nRem > 0 Then Exit Function
    CopyPlan pickLen, pickCuts, pickN, bLen, bCuts, nB
    BuildKnapsack = True
End Function

Private Sub CopyDoubles(ByRef src() As Double, ByVal n As Long, ByRef dst() As Double, ByRef nOut As Long)
    Dim i As Long
    nOut = n
    If n <= 0 Then Exit Sub
    ReDim dst(1 To n)
    For i = 1 To n
        dst(i) = src(i)
    Next i
End Sub

Private Function KnapsackPickBoard(ByRef remPcs() As Double, ByVal nRem As Long, ByVal p As Double, _
    ByRef lens() As Double, ByRef costs() As Double, ByVal nL As Long, ByVal kerf As Double, _
    ByRef boardLen As Double, ByRef boardCuts As String) As Boolean
    Dim i As Long, bestUsed As Double, bestScore As Double, bestL As Double
    Dim pickList As String, tUsed As Double, tList As String, score As Double
    KnapsackPickBoard = False
    boardLen = 0
    boardCuts = ""
    bestUsed = 0
    bestScore = 9E+99
    bestL = 0
    For i = 1 To nL
        If lens(i) + FIT_EPS >= p Then
            If DfsKnapsack(remPcs, nRem, p, lens(i), kerf, tUsed, tList) Then
                score = costs(i) / tUsed
                If bestL = 0 Or score < bestScore - FIT_EPS Or (Abs(score - bestScore) <= FIT_EPS And tUsed > bestUsed + FIT_EPS) Then
                    bestUsed = tUsed
                    bestScore = score
                    bestL = lens(i)
                    pickList = tList
                End If
            End If
        End If
    Next i
    If bestL <= 0 Then Exit Function
    boardLen = bestL
    boardCuts = pickList
    KnapsackPickBoard = True
End Function

Private Function DfsKnapsack(ByRef remPcs() As Double, ByVal nRem As Long, ByVal mustP As Double, ByVal L As Double, _
    ByVal kerf As Double, ByRef bestUsed As Double, ByRef bestList As String) As Boolean
    Dim sizes() As Double, cnt() As Long, nSz As Long, mustIdx As Long, i As Long, take As Long
    Dim pick() As Long, nodes As Long, startUsed As Double
    bestUsed = 0
    bestList = ""
    BuildSizeCounts remPcs, nRem, sizes, cnt, nSz
    If nSz <= 0 Then Exit Function
    mustIdx = 0
    For i = 1 To nSz
        If Abs(sizes(i) - mustP) < FIT_EPS Then mustIdx = i: Exit For
    Next i
    If mustIdx <= 0 Then Exit Function
    ReDim pick(1 To nSz)
    nodes = 0
    For take = 1 To cnt(mustIdx)
        startUsed = take * sizes(mustIdx) + (take - 1) * kerf
        If startUsed > L + FIT_EPS Then Exit For
        pick(mustIdx) = take
        For i = 1 To nSz
            If i <> mustIdx Then pick(i) = 0
        Next i
        DfsKnapsackRecur sizes, cnt, nSz, L, kerf, mustIdx + 1, startUsed, take, pick, bestUsed, bestList, nodes
    Next take
    DfsKnapsack = (bestUsed > 0)
End Function

Private Sub BuildSizeCounts(ByRef pcs() As Double, ByVal n As Long, ByRef sizes() As Double, ByRef cnt() As Long, ByRef nSz As Long)
    Dim i As Long, j As Long
    nSz = 0
    For i = 1 To n
        For j = 1 To nSz
            If Abs(sizes(j) - pcs(i)) < FIT_EPS Then
                cnt(j) = cnt(j) + 1
                GoTo NextPc
            End If
        Next j
        nSz = nSz + 1
        ReDim Preserve sizes(1 To nSz)
        ReDim Preserve cnt(1 To nSz)
        sizes(nSz) = pcs(i)
        cnt(nSz) = 1
NextPc:
    Next i
    SortSizeCounts sizes, cnt, nSz
End Sub

Private Sub SortSizeCounts(ByRef sizes() As Double, ByRef cnt() As Long, ByVal nSz As Long)
    Dim i As Long, j As Long, ts As Double, tc As Long
    For i = 2 To nSz
        ts = sizes(i): tc = cnt(i)
        j = i - 1
        Do While j >= 1
            If Not (sizes(j) < ts - FIT_EPS) Then Exit Do
            sizes(j + 1) = sizes(j): cnt(j + 1) = cnt(j)
            j = j - 1
        Loop
        sizes(j + 1) = ts: cnt(j + 1) = tc
    Next i
End Sub

Private Sub DfsKnapsackRecur(ByRef sizes() As Double, ByRef cnt() As Long, ByVal nSz As Long, _
    ByVal L As Double, ByVal kerf As Double, ByVal idx As Long, ByVal used As Double, ByVal k As Long, _
    ByRef pick() As Long, ByRef bestUsed As Double, ByRef bestList As String, ByRef nodes As Long)
    Dim take As Long, newUsed As Double, newK As Long, bound As Double
    If nodes >= KNAPSACK_NODE_CAP Then Exit Sub
    If idx > nSz Then
        If used > bestUsed + FIT_EPS Then
            bestUsed = used
            bestList = PackPickList(sizes, pick, nSz)
        End If
        Exit Sub
    End If
    bound = used + RemainingUpper(sizes, cnt, nSz, idx, kerf, L - used, k > 0)
    If bound <= bestUsed + FIT_EPS Then Exit Sub
    For take = 0 To cnt(idx)
        nodes = nodes + 1
        If nodes >= KNAPSACK_NODE_CAP Then Exit Sub
        newK = k + take
        If take = 0 Then
            newUsed = used
        Else
            newUsed = used
            If k > 0 Then newUsed = newUsed + kerf
            newUsed = newUsed + take * sizes(idx) + (take - 1) * kerf
        End If
        If newUsed > L + FIT_EPS Then Exit For
        pick(idx) = take
        DfsKnapsackRecur sizes, cnt, nSz, L, kerf, idx + 1, newUsed, newK, pick, bestUsed, bestList, nodes
NextTake:
    Next take
End Sub

Private Function RemainingUpper(ByRef sizes() As Double, ByRef cnt() As Long, ByVal nSz As Long, ByVal idx As Long, _
    ByVal kerf As Double, ByVal room As Double, ByVal hasPrev As Boolean) As Double
    Dim i As Long, pieces As Long, sumLen As Double, kerfs As Long, maxAdd As Double
    If room <= 0 Then RemainingUpper = 0: Exit Function
    pieces = 0
    sumLen = 0
    For i = idx To nSz
        pieces = pieces + cnt(i)
        sumLen = sumLen + cnt(i) * sizes(i)
    Next i
    If pieces <= 0 Then RemainingUpper = 0: Exit Function
    If hasPrev Then kerfs = pieces Else kerfs = pieces - 1
    maxAdd = sumLen + kerfs * kerf
    If maxAdd <= room + FIT_EPS Then
        RemainingUpper = maxAdd
    Else
        RemainingUpper = room
    End If
End Function

Private Function PackPickList(ByRef sizes() As Double, ByRef pick() As Long, ByVal nSz As Long) As String
    Dim i As Long, j As Long, s As String
    For i = 1 To nSz
        For j = 1 To pick(i)
            s = s & IIf(Len(s) > 0, "|", "") & NumTxt(sizes(i))
        Next j
    Next i
    PackPickList = s
End Function

Private Sub RemoveCutList(ByRef pcs() As Double, ByRef n As Long, ByVal cutList As String)
    Dim parts As Variant, i As Long, j As Long, v As Double
    parts = Split(cutList, "|")
    For i = 0 To UBound(parts)
        v = Val(Trim$(CStr(parts(i))))
        If v > 0 Then
            For j = 1 To n
                If Abs(pcs(j) - v) < FIT_EPS Then
                    pcs(j) = pcs(n)
                    n = n - 1
                    Exit For
                End If
            Next j
        End If
    Next i
    If n > 0 Then ReDim Preserve pcs(1 To n) Else Erase pcs
End Sub

' ---------------------------------------------------------------- Stock Plan sheet (Rev AD)

Public Sub EnsureStockPlanSheet()
    Dim sp As Worksheet, prev As Worksheet, lastWs As Worksheet
    On Error Resume Next
    Set sp = ThisWorkbook.Worksheets(SP_SHEET)
    On Error GoTo 0
    If sp Is Nothing Then
        Set prev = ActiveSheet
        Set lastWs = ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count)
        Set sp = ThisWorkbook.Worksheets.Add(After:=lastWs)
        sp.Name = SP_SHEET
        sp.Visible = xlSheetHidden
        If Not prev Is Nothing Then prev.Activate
    End If
    sp.Range("A1").Value = "STOCK PLAN (Rev AD) - cost-optimal cut-from-stock nest written by the macros; do not edit"
    sp.Range("A3").Value = "Stored signature"
    sp.Range("A4").Value = "Live signature"
    sp.Range("A5").Value = "Plan valid (used by the BOM, Cut List and Purchase formulas)"
    sp.Range("B3").NumberFormat = "@"
    sp.Range("B4").Formula2 = "=TEXTJOIN(""~"",FALSE,'Designer Calculator'!$D$3,'Designer Calculator'!$B$13:$E$42,'Stock Lumber'!$A$5:$C$103,'Stock Lumber'!$F$5:$F$103,NestStockLens)"
    sp.Range("B5").Formula = "=IFERROR(AND($B$3<>"""",$B$3=$B$4),FALSE)"
    sp.Range("A7").Value = "Profile"
    sp.Range("B7").Value = "Boards"
    sp.Range("C7").Value = "Allocated in"
    sp.Range("D7").Value = "Remnant in"
    sp.Range("E7").Value = "Board lengths (plan)"
    sp.Range("F7").Value = "Pref stock"
    sp.Range("G7").Value = "Cost $ (priced boards)"
    sp.Range("H7").Value = "Board ft bought"
    sp.Range("I7").Value = "Boards with no price"
    sp.Range("J7").Value = "Profile"
    sp.Range("K7").Value = "Stock length in"
    sp.Range("L7").Value = "Boards"
    sp.Range("M7").Value = "Remnant in"
    sp.Range("N7").Value = "Cut List rows (same 8 columns as Cut List A:H)"
    SPSetName "StockPlanSig", "='Stock Plan'!$B$3"
    SPSetName "StockPlanLive", "='Stock Plan'!$B$4"
    SPSetName "StockPlanOK", "='Stock Plan'!$B$5"
    SPSetName "SP_Prof", "='Stock Plan'!$A$8:$A$57"
    SPSetName "SP_Boards", "='Stock Plan'!$B$8:$B$57"
    SPSetName "SP_Alloc", "='Stock Plan'!$C$8:$C$57"
    SPSetName "SP_Rem", "='Stock Plan'!$D$8:$D$57"
    SPSetName "SP_Plan", "='Stock Plan'!$E$8:$E$57"
    SPSetName "SP_Pref", "='Stock Plan'!$F$8:$F$57"
    SPSetName "SP_Cost", "='Stock Plan'!$G$8:$G$57"
    SPSetName "SP_BF", "='Stock Plan'!$H$8:$H$57"
    SPSetName "SP_LProf", "='Stock Plan'!$J$8:$J$207"
    SPSetName "SP_LLen", "='Stock Plan'!$K$8:$K$207"
    SPSetName "SP_LCnt", "='Stock Plan'!$L$8:$L$207"
    SPSetName "SP_LRem", "='Stock Plan'!$M$8:$M$207"
    SPSetName "SP_CLRows", "='Stock Plan'!$N$6"
End Sub

Public Sub InvalidateStockPlan()
    Dim sp As Worksheet
    On Error Resume Next
    Set sp = ThisWorkbook.Worksheets(SP_SHEET)
    If Not sp Is Nothing Then sp.Range("B3").Value = ""
End Sub

Public Sub RefreshStockPlan()
    Dim sp As Worksheet, ws As Worksheet, sl As Worksheet
    Dim ev As Boolean, kerf As Double
    Dim allowLens() As Double, nAllow As Long
    Dim profs() As String, nProf As Long, sortIdx() As Long
    Dim profRow As Long, lenRow As Long, clRow As Long, clRows As Long
    Dim validLines As Long, r As Long, i As Long, j As Long, k As Long
    Dim pNB(1 To 30) As Long
    Dim pMaxLen(1 To 30) As Double, pMxActive(1 To 30) As Double
    Dim pBLen(1 To 30, 1 To 250) As Double
    Dim pBCuts(1 To 30, 1 To 250) As String
    Dim pNP(1 To 30) As Long
    Dim pPLen(1 To 30, 1 To 600) As Double
    Dim pPDesc(1 To 30, 1 To 600) As String
    Dim pPLine(1 To 30, 1 To 600) As Long

    If Not LayoutRevAtLeastAD() Then Exit Sub
    On Error GoTo Fail
    EnsureStockPlanSheet
    Set sp = ThisWorkbook.Worksheets(SP_SHEET)
    If LCase$(Trim$(ShopText("NestStockLens"))) = "off" Then
        ' NestStockLens = off: no Rev AD plan; Designer / Purchase / Cut List use the Rev AC next-fit formulas
        sp.Range("B3").Value = ""
        Exit Sub
    End If
    Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    Set sl = ThisWorkbook.Worksheets("Stock Lumber")
    ev = Application.EnableEvents
    Application.EnableEvents = False

    sp.Range("B3").Value = ""
    sp.Range("A8:I57").ClearContents
    sp.Range("J8:M207").ClearContents
    sp.Range("N8:U1500").ClearContents
    sp.Range("N6").ClearContents

    kerf = Val(ws.Range("D3").Value & "")
    If Not IsNumeric(ws.Range("D3").Value) Or kerf < 0 Then kerf = 0
    nAllow = ParseLenList(ShopText("NestStockLens"), allowLens)

    SPCollectProfiles ws, profs, nProf, validLines
    profRow = 8: lenRow = 8
    For i = 1 To nProf
        SPProfileNest ws, sl, profs(i), kerf, allowLens, nAllow, pNB(i), pBLen, pBCuts, pMaxLen(i), pMxActive(i), _
            pNP(i), pPLen, pPDesc, pPLine, i
        SPWriteProfileRow sp, profRow, profs(i), pNB(i), pBLen, pBCuts, pMaxLen(i), sl, kerf, i
        SPWriteLengthRows sp, lenRow, profs(i), pNB(i), pBLen, pBCuts, kerf, i
    Next i

    If nProf > 0 Then
        ReDim sortIdx(1 To nProf)
        For i = 1 To nProf: sortIdx(i) = i: Next i
        SPSortProfIdx profs, sortIdx, nProf
    End If

    clRow = 8: clRows = 0
    For j = 1 To nProf
        i = sortIdx(j)
        SPWriteCutListProfile sp, clRow, clRows, profs(i), pNB(i), pBLen, pBCuts, pNP(i), pPLen, pPDesc, pPLine, kerf, i
    Next j

    If validLines = 0 Then
        sp.Cells(clRow, 14).Value = ChrW(8212)
        sp.Cells(clRow, 15).Value = "No OK BOM lines yet"
        clRow = clRow + 1: clRows = clRows + 1
    Else
        For r = 13 To 42
            If SPBomLineValid(ws, r) Then
                i = SPProfIndex(profs, nProf, Trim$(CStr(ws.Cells(r, 3).Value & "")))
                If i > 0 Then
                    If CDbl(ws.Cells(r, 4).Value) > pMaxLen(i) + FIT_EPS Then
                        SPWriteExceedsRow sp, clRow, ws, r, pMxActive(i), pMaxLen(i)
                        clRow = clRow + 1: clRows = clRows + 1
                    End If
                End If
            End If
        Next r
    End If

    sp.Range("N6").Value = clRows
    sp.Range("B4").Calculate
    If Not IsError(sp.Range("B4").Value) Then sp.Range("B3").Value = CStr(sp.Range("B4").Value)
    Application.EnableEvents = ev
    Exit Sub
Fail:
    On Error Resume Next
    sp.Range("B3").Value = ""
    Application.EnableEvents = ev
End Sub

Public Function StockPlanValid() As Boolean
    Dim sp As Worksheet
    On Error Resume Next
    StockPlanValid = False
    Set sp = ThisWorkbook.Worksheets(SP_SHEET)
    If sp Is Nothing Then Exit Function
    StockPlanValid = (CBool(sp.Range("B5").Value) = True)
End Function

Private Sub SPSetName(ByVal nm As String, ByVal refersTo As String)
    Dim cur As String
    On Error Resume Next
    cur = ThisWorkbook.Names(nm).RefersTo
    If StrComp(cur, refersTo, vbTextCompare) = 0 Then Exit Sub
    Err.Clear
    ThisWorkbook.Names(nm).Delete
    Err.Clear
    ThisWorkbook.Names.Add Name:=nm, RefersTo:=refersTo
End Sub

Private Function SPLenAllowed(ByVal L As Double, ByRef allowLens() As Double, ByVal nAllow As Long) As Boolean
    Dim i As Long
    If nAllow <= 0 Then SPLenAllowed = True: Exit Function
    For i = 1 To nAllow
        If Abs(allowLens(i) - L) < 0.01 Then SPLenAllowed = True: Exit Function
    Next i
End Function

Private Function SPBomLineValid(ByVal ws As Worksheet, ByVal r As Long) As Boolean
    Dim d As Double, e As Double
    SPBomLineValid = False
    If Len(Trim$(CStr(ws.Cells(r, 3).Value & ""))) = 0 Then Exit Function
    If Not IsNumeric(ws.Cells(r, 4).Value) Then Exit Function
    d = CDbl(ws.Cells(r, 4).Value)
    If d <= 0 Then Exit Function
    If Not IsNumeric(ws.Cells(r, 5).Value) Then Exit Function
    e = CDbl(ws.Cells(r, 5).Value)
    If e <= 0 Then Exit Function
    If e <> Int(e) Then Exit Function
    SPBomLineValid = True
End Function

Private Sub SPCollectProfiles(ByVal ws As Worksheet, ByRef profs() As String, ByRef nProf As Long, ByRef validLines As Long)
    Dim r As Long, p As String, i As Long, found As Boolean
    nProf = 0: validLines = 0
    Erase profs
    For r = 13 To 42
        If SPBomLineValid(ws, r) Then
            validLines = validLines + 1
            p = Trim$(CStr(ws.Cells(r, 3).Value & ""))
            found = False
            For i = 1 To nProf
                If profs(i) = p Then found = True: Exit For
            Next i
            If Not found Then
                nProf = nProf + 1
                ReDim Preserve profs(1 To nProf)
                profs(nProf) = p
            End If
        End If
    Next r
End Sub

Private Function SPProfIndex(ByRef profs() As String, ByVal nProf As Long, ByVal prof As String) As Long
    Dim i As Long
    For i = 1 To nProf
        If profs(i) = prof Then SPProfIndex = i: Exit Function
    Next i
End Function

Private Sub SPSortProfIdx(ByRef profs() As String, ByRef idx() As Long, ByVal n As Long)
    Dim i As Long, j As Long, t As Long
    For i = 2 To n
        t = idx(i)
        j = i - 1
        Do While j >= 1
            If Not (StrComp(profs(idx(j)), profs(t), vbTextCompare) > 0) Then Exit Do
            idx(j + 1) = idx(j)
            j = j - 1
        Loop
        idx(j + 1) = t
    Next i
End Sub

Private Sub SPProfileCandidates(ByVal sl As Worksheet, ByVal prof As String, ByRef allowLens() As Double, ByVal nAllow As Long, _
    ByRef lens() As Double, ByRef costs() As Double, ByRef nL As Long, ByRef maxLen As Double, ByRef mxActive As Double)
    Dim r As Long, L As Double, price As Double, maxRate As Double, hasPriced As Boolean
    nL = 0: maxLen = 0: mxActive = 0
    Erase lens: Erase costs
    maxRate = 0: hasPriced = False
    For r = 5 To 103
        If Trim$(CStr(sl.Cells(r, 1).Value & "")) = prof Then
            If UCase$(Trim$(CStr(sl.Cells(r, 3).Value & ""))) = "YES" Then
                L = Val(sl.Cells(r, 2).Value & "")
                If L > 0 Then
                    If L > mxActive Then mxActive = L
                    If SPLenAllowed(L, allowLens, nAllow) Then
                        nL = nL + 1
                        ReDim Preserve lens(1 To nL)
                        ReDim Preserve costs(1 To nL)
                        lens(nL) = L
                        If PosNum(sl.Cells(r, 6).Value) > 0 Then
                            price = CDbl(sl.Cells(r, 6).Value)
                            costs(nL) = price
                            If L > 0 And price / L > maxRate Then maxRate = price / L
                            hasPriced = True
                        Else
                            costs(nL) = 0
                        End If
                        If L > maxLen Then maxLen = L
                    End If
                End If
            End If
        End If
    Next r
    For r = 1 To nL
        If costs(r) <= 0 Then
            ' an unpriced (TBD) length is used only when it clearly pays: 3 x the dearest priced rate
            If hasPriced Then costs(r) = lens(r) * maxRate * 3# Else costs(r) = lens(r)
        End If
    Next r
End Sub

Private Function SPStockPrice(ByVal sl As Worksheet, ByVal prof As String, ByVal L As Double) As Double
    Dim r As Long
    SPStockPrice = 0
    For r = 5 To 103
        If Trim$(CStr(sl.Cells(r, 1).Value & "")) = prof And UCase$(Trim$(CStr(sl.Cells(r, 3).Value & ""))) = "YES" Then
            If Abs(Val(sl.Cells(r, 2).Value & "") - L) < FIT_EPS Then
                If PosNum(sl.Cells(r, 6).Value) > 0 Then
                    SPStockPrice = CDbl(sl.Cells(r, 6).Value)
                    Exit Function
                End If
            End If
        End If
    Next r
End Function

Private Sub SPProfileNest(ByVal ws As Worksheet, ByVal sl As Worksheet, ByVal prof As String, ByVal kerf As Double, _
    ByRef allowLens() As Double, ByVal nAllow As Long, ByRef nB As Long, ByRef allBLen() As Double, ByRef allBCuts() As String, _
    ByRef maxLen As Double, ByRef mxActive As Double, ByRef nP As Long, ByRef allPLen() As Double, ByRef allPDesc() As String, _
    ByRef allPLine() As Long, ByVal profIdx As Long)
    Dim lens() As Double, costs() As Double, nL As Long
    Dim cuts() As Double, nestCuts() As Double, nNest As Long
    Dim bLen() As Double, bCuts() As String
    Dim totCost As Double, totAlloc As Double
    Dim r As Long, q As Long, qi As Long, n As Long, k As Long
    nB = 0: nP = 0: maxLen = 0: mxActive = 0
    SPProfileCandidates sl, prof, allowLens, nAllow, lens, costs, nL, maxLen, mxActive
    For r = 13 To 42
        If SPBomLineValid(ws, r) And Trim$(CStr(ws.Cells(r, 3).Value & "")) = prof Then
            q = CLng(ws.Cells(r, 5).Value)
            For qi = 1 To q
                If nP >= UBound(allPLen, 2) Then Exit For
                nP = nP + 1
                allPLen(profIdx, nP) = CDbl(ws.Cells(r, 4).Value)
                allPDesc(profIdx, nP) = Trim$(CStr(ws.Cells(r, 2).Value & ""))
                allPLine(profIdx, nP) = r - 12
            Next qi
        End If
    Next r
    nNest = 0
    For qi = 1 To nP
        If allPLen(profIdx, qi) <= maxLen + FIT_EPS Then
            nNest = nNest + 1
            ReDim Preserve nestCuts(1 To nNest)
            nestCuts(nNest) = allPLen(profIdx, qi)
        End If
    Next qi
    If nNest > 0 And nL > 0 Then
        If NestBest(nestCuts, nNest, lens, costs, nL, kerf, bLen, bCuts, nB, totCost, totAlloc) Then
            If nB > UBound(allBLen, 2) Then nB = UBound(allBLen, 2)
            For k = 1 To nB
                allBLen(profIdx, k) = bLen(k)
                allBCuts(profIdx, k) = bCuts(k)
            Next k
        End If
    End If
End Sub

Private Function SPBoardLenTxt(ByVal L As Double) As String
    If Abs(L - Round(L, 0)) < FIT_EPS Then
        SPBoardLenTxt = CStr(Round(L, 0))
    Else
        SPBoardLenTxt = Replace(CStr(Round(L, 4)), ",", ".")
    End If
End Function

Private Function SPJoinBoardLens(ByRef bLen() As Double, ByVal profIdx As Long, ByVal nB As Long) As String
    Dim k As Long, s As String
    For k = 1 To nB
        s = s & IIf(Len(s) > 0, "|", "") & SPBoardLenTxt(bLen(profIdx, k))
    Next k
    SPJoinBoardLens = s
End Function

Private Function SPPrefStockTxt(ByRef bLen() As Double, ByVal profIdx As Long, ByVal nB As Long) As Variant
    Dim k As Long, first As Double
    If nB <= 0 Then SPPrefStockTxt = "": Exit Function
    first = bLen(profIdx, 1)
    For k = 2 To nB
        If Abs(bLen(profIdx, k) - first) > FIT_EPS Then SPPrefStockTxt = "Mixed": Exit Function
    Next k
    SPPrefStockTxt = first
End Function

Private Sub SPWriteProfileRow(ByVal sp As Worksheet, ByRef profRow As Long, ByVal prof As String, ByVal nB As Long, _
    ByRef bLen() As Double, ByRef bCuts() As String, ByVal maxLen As Double, ByVal sl As Worksheet, ByVal kerf As Double, ByVal profIdx As Long)
    Dim k As Long, used As Double, costSum As Double, noPrice As Long, bfSum As Double
    sp.Cells(profRow, 1).Value = prof
    sp.Cells(profRow, 2).Value = nB
    If nB <= 0 Then profRow = profRow + 1: Exit Sub
    For k = 1 To nB
        used = used + BoardUsed(bCuts(profIdx, k), kerf)
        If SPStockPrice(sl, prof, bLen(profIdx, k)) > 0 Then
            costSum = costSum + SPStockPrice(sl, prof, bLen(profIdx, k))
        Else
            noPrice = noPrice + 1
        End If
        bfSum = bfSum + NominalBF(prof, bLen(profIdx, k))
    Next k
    sp.Cells(profRow, 3).Value = Round(SumBoardLens(bLen, profIdx, nB), 4)
    sp.Cells(profRow, 4).Value = Round(SumBoardLens(bLen, profIdx, nB) - used, 4)
    sp.Cells(profRow, 5).Value = SPJoinBoardLens(bLen, profIdx, nB)
    sp.Cells(profRow, 6).Value = SPPrefStockTxt(bLen, profIdx, nB)
    sp.Cells(profRow, 7).Value = costSum
    sp.Cells(profRow, 8).Value = Round(bfSum, 2)
    sp.Cells(profRow, 9).Value = noPrice
    profRow = profRow + 1
End Sub

Private Function SumBoardLens(ByRef bLen() As Double, ByVal profIdx As Long, ByVal nB As Long) As Double
    Dim k As Long, s As Double
    For k = 1 To nB
        s = s + bLen(profIdx, k)
    Next k
    SumBoardLens = s
End Function

Private Sub SPWriteLengthRows(ByVal sp As Worksheet, ByRef lenRow As Long, ByVal prof As String, ByVal nB As Long, _
    ByRef bLen() As Double, ByRef bCuts() As String, ByVal kerf As Double, ByVal profIdx As Long)
    Dim distLen(1 To 50) As Double, distCnt(1 To 50) As Long, distRem(1 To 50) As Double
    Dim nDist As Long, k As Long, i As Long, j As Long, L As Double, remAmt As Double, found As Boolean
    If nB <= 0 Then Exit Sub
    For k = 1 To nB
        L = bLen(profIdx, k)
        remAmt = L - BoardUsed(bCuts(profIdx, k), kerf)
        found = False
        For i = 1 To nDist
            If Abs(distLen(i) - L) < FIT_EPS Then
                distCnt(i) = distCnt(i) + 1
                distRem(i) = distRem(i) + remAmt
                found = True
                Exit For
            End If
        Next i
        If Not found And nDist < UBound(distLen) Then
            nDist = nDist + 1
            distLen(nDist) = L
            distCnt(nDist) = 1
            distRem(nDist) = remAmt
        End If
    Next k
    For i = 1 To nDist - 1
        For j = i + 1 To nDist
            If distLen(j) > distLen(i) + FIT_EPS Then
                L = distLen(i): distLen(i) = distLen(j): distLen(j) = L
                k = distCnt(i): distCnt(i) = distCnt(j): distCnt(j) = k
                remAmt = distRem(i): distRem(i) = distRem(j): distRem(j) = remAmt
            End If
        Next j
    Next i
    For i = 1 To nDist
        sp.Cells(lenRow, 10).Value = prof
        sp.Cells(lenRow, 11).Value = distLen(i)
        sp.Cells(lenRow, 12).Value = distCnt(i)
        sp.Cells(lenRow, 13).Value = Round(distRem(i), 4)
        lenRow = lenRow + 1
    Next i
End Sub

Private Function SPCutCount(ByVal cutList As String) As Long
    Dim parts As Variant, i As Long, n As Long
    If Len(Trim$(cutList)) = 0 Then Exit Function
    parts = Split(cutList, "|")
    For i = 0 To UBound(parts)
        If Val(Trim$(CStr(parts(i)))) > 0 Then n = n + 1
    Next i
    SPCutCount = n
End Function

Private Sub SPSplitCuts(ByVal cutList As String, ByRef cuts() As Double, ByRef n As Long)
    Dim parts As Variant, i As Long, v As Double
    n = 0: Erase cuts
    If Len(Trim$(cutList)) = 0 Then Exit Sub
    parts = Split(cutList, "|")
    For i = 0 To UBound(parts)
        v = Val(Trim$(CStr(parts(i))))
        If v > 0 Then
            n = n + 1
            ReDim Preserve cuts(1 To n)
            cuts(n) = v
        End If
    Next i
End Sub

Private Function SPTakePiece(ByRef pLen() As Double, ByRef pDesc() As String, ByRef pLine() As Long, _
    ByRef pUsed() As Boolean, ByVal profIdx As Long, ByVal nP As Long, ByVal cutLen As Double, _
    ByRef oDesc As String, ByRef oLine As Long) As Boolean
    Dim i As Long
    SPTakePiece = False
    For i = 1 To nP
        If Not pUsed(i) And Abs(pLen(profIdx, i) - cutLen) < FIT_EPS Then
            pUsed(i) = True
            oDesc = pDesc(profIdx, i)
            oLine = pLine(profIdx, i)
            SPTakePiece = True
            Exit Function
        End If
    Next i
    oDesc = "": oLine = 0
End Function

Private Sub SPWriteCutListProfile(ByVal sp As Worksheet, ByRef clRow As Long, ByRef clRows As Long, ByVal prof As String, _
    ByVal nB As Long, ByRef bLen() As Double, ByRef bCuts() As String, ByVal nP As Long, ByRef pLen() As Double, _
    ByRef pDesc() As String, ByRef pLine() As Long, ByVal kerf As Double, ByVal profIdx As Long)
    Dim k As Long, j As Long, nCuts As Long, remAmt As Double
    Dim cuts() As Double, nCut As Long
    Dim pUsed(1 To 600) As Boolean
    Dim desc As String, bomLine As Long
    If nB <= 0 Then Exit Sub
    For k = 1 To nB
        remAmt = Round(bLen(profIdx, k) - BoardUsed(bCuts(profIdx, k), kerf), 4)
        nCuts = SPCutCount(bCuts(profIdx, k))
        sp.Cells(clRow, 14).Value = "BOARD"
        sp.Cells(clRow, 15).Value = prof & " | " & Format(bLen(profIdx, k), "0") & "in | Board " & k
        sp.Cells(clRow, 16).Value = prof
        sp.Cells(clRow, 19).Value = bLen(profIdx, k)
        If nCuts = 1 Then sp.Cells(clRow, 20).Value = "1 cut" Else sp.Cells(clRow, 20).Value = CStr(nCuts) & " cuts"
        sp.Cells(clRow, 21).Value = remAmt
        clRow = clRow + 1: clRows = clRows + 1
        SPSplitCuts bCuts(profIdx, k), cuts, nCut
        For j = 1 To nCut
            If Not SPTakePiece(pLen, pDesc, pLine, pUsed, profIdx, nP, cuts(j), desc, bomLine) Then desc = ""
            sp.Cells(clRow, 14).Value = "CUT"
            sp.Cells(clRow, 15).Value = "  cut " & j
            sp.Cells(clRow, 16).Value = prof
            If Len(desc) > 0 Then sp.Cells(clRow, 17).Value = desc Else sp.Cells(clRow, 17).Value = ChrW(8212)
            sp.Cells(clRow, 18).Value = cuts(j)
            sp.Cells(clRow, 19).Value = bomLine
            sp.Cells(clRow, 20).Value = j
            If j = nCut Then sp.Cells(clRow, 21).Value = remAmt
            clRow = clRow + 1: clRows = clRows + 1
        Next j
    Next k
End Sub

Private Sub SPWriteExceedsRow(ByVal sp As Worksheet, ByVal clRow As Long, ByVal ws As Worksheet, ByVal r As Long, _
    ByVal mxActive As Double, ByVal maxLen As Double)
    sp.Cells(clRow, 14).Value = "EXCEEDS"
    If mxActive = 0 Then
        sp.Cells(clRow, 15).Value = "no active stock for this profile"
    Else
        sp.Cells(clRow, 15).Value = "exceeds stock, splice or longer stock (longest " & SPBoardLenTxt(maxLen) & " in)"
    End If
    sp.Cells(clRow, 16).Value = Trim$(CStr(ws.Cells(r, 3).Value & ""))
    sp.Cells(clRow, 17).Value = Trim$(CStr(ws.Cells(r, 2).Value & ""))
    sp.Cells(clRow, 18).Value = ws.Cells(r, 4).Value
    sp.Cells(clRow, 19).Value = r - 12
    sp.Cells(clRow, 20).Value = ws.Cells(r, 5).Value
End Sub

' Active stock lengths of a profile that the nest may buy (NestStockLens filter), ascending. Returns the count.
Public Function StockLensFor(ByVal prof As String, ByRef lens() As Double) As Long
    Dim st As Worksheet, r As Long, L As Double, n As Long, nAllow As Long, allowLens() As Double
    Dim i As Long, ok As Boolean, j As Long, t As Double
    On Error GoTo Fail
    StockLensFor = 0
    Erase lens
    nAllow = ParseLenList(ShopText("NestStockLens"), allowLens)
    Set st = ThisWorkbook.Worksheets("Stock Lumber")
    For r = 5 To 103
        If Trim$(CStr(st.Cells(r, 1).Value & "")) = prof Then
            If UCase$(Trim$(CStr(st.Cells(r, 3).Value & ""))) = "YES" Then
                L = Val(st.Cells(r, 2).Value & "")
                If L > 0 Then
                    If nAllow > 0 Then
                        ok = False
                        For i = 1 To nAllow
                            If Abs(allowLens(i) - L) < 0.01 Then ok = True: Exit For
                        Next i
                        If Not ok Then GoTo NextRow
                    End If
                    n = n + 1
                    ReDim Preserve lens(1 To n)
                    lens(n) = L
                End If
            End If
        End If
NextRow:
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
    StockLensFor = n
    Exit Function
Fail:
    StockLensFor = 0
End Function
