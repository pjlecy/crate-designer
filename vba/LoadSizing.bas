Attribute VB_Name = "LoadSizing"
Option Explicit
' Rev AD: load-based member sizing (skids, stringers, deck boards, skid count) and deck-length snapping.
' Simple beam checks (shop defaults - confirm): product weight W spread evenly over the clear floor l x w.
'  deck board: simple span = stringer centre spacing, tributary width = board face + gap, S = face * t^2 / 6
'  stringer:   simple span = skid centre spacing, tributary width = stringer centre spacing, S = face * t^2 / 6
'  skid (4-way only, lifted at the two end-entry openings at ODW/4 and 3*ODW/4): M = w * ODW^2 / 32 with w = W * skid pitch / ODL / ODW,
'              section at the notch: solid = face * (h - NotchDepth)^2 / 6, stacked = (plies - 1) * face * ply^2 / 6
' margin = (MemberFb / SafetyFactor) / stress; >= 1 passes. No weight (or LoadSizing <> Yes) = pure house style.

Public gEffOff As Boolean   ' True while the efficiency summary computes the house-style baseline

Private Const EPS As Double = 0.000001

Public Function EffOn() As Boolean
    EffOn = LayoutRevAtLeastAD() And Not gEffOff
End Function

Private Function AllowFb() As Double
    Dim fb As Double, sf As Double
    fb = 0: sf = 0
    ShopNum "MemberFb", fb
    If fb <= 0 Then fb = 875
    ShopNum "SafetyFactor", sf
    If sf <= 0 Then sf = 2
    AllowFb = fb / sf
End Function

Private Sub ShopFbSf(ByRef fb As Double, ByRef sf As Double)
    fb = 0: sf = 0
    ShopNum "MemberFb", fb
    If fb <= 0 Then fb = 875
    ShopNum "SafetyFactor", sf
    If sf <= 0 Then sf = 2
End Sub

Public Function LoadWeight(ByRef lb As Double) As Boolean
    Dim cls As String
    lb = 0
    LoadWeight = False
    If Not WeightInput(ShopText("JobWeight"), lb, cls) Then Exit Function
    If lb <= 0 Then Exit Function
    If WeightNeedsAttention(cls) Then Exit Function
    LoadWeight = True
End Function

Public Function LoadSizingOn(ByRef g As CrateGeom, ByRef lb As Double, ByRef why As String) As Boolean
    Dim wA As Double
    why = ""
    LoadSizingOn = False
    If Not EffOn() Then Exit Function
    If UCase$(ShopText("LoadSizing")) <> "YES" Then Exit Function
    If Not LoadWeight(lb) Then Exit Function
    If ShopNum("TierWA", wA) And wA > 0 And lb > wA Then
        why = "weight over tier A max - house tiers apply"
        Exit Function
    End If
    LoadSizingOn = True
End Function

Public Function DeckStress(ByRef g As CrateGeom, ByVal lb As Double, ByVal nStr As Long, ByVal nDeck As Long) As Double
    Dim q As Double, span As Double, gap As Double, trib As Double, M As Double, S As Double
    DeckStress = 0
    If g.deckPly Or nStr < 2 Or nDeck < 2 Or g.l <= 0 Or g.w <= 0 Then Exit Function
    q = lb / (g.l * g.w)
    span = (g.w - g.stF) / (nStr - 1)
    gap = (g.l - nDeck * g.dF) / (nDeck - 1)
    If gap < 0 Then gap = 0
    trib = g.dF + gap
    M = q * trib * span ^ 2 / 8#
    S = g.dF * g.tDeck ^ 2 / 6#
    If S <= 0 Then Exit Function
    DeckStress = M / S
End Function

Public Function StrStress(ByRef g As CrateGeom, ByVal lb As Double, ByVal nSkid As Long, ByVal nStr As Long) As Double
    Dim q As Double, span As Double, trib As Double, M As Double, S As Double
    StrStress = 0
    If nSkid < 2 Or nStr < 2 Or g.l <= 0 Or g.w <= 0 Then Exit Function
    q = lb / (g.l * g.w)
    span = (g.ODL - g.sF) / (nSkid - 1)
    trib = (g.w - g.stF) / (nStr - 1)
    M = q * trib * span ^ 2 / 8#
    S = g.stF * g.tStr ^ 2 / 6#
    If S <= 0 Then Exit Function
    StrStress = M / S
End Function

Public Function SkidStress(ByRef g As CrateGeom, ByVal lb As Double, ByVal nSkid As Long) As Double
    Dim pitch As Double, P As Double, wl As Double, M As Double, S As Double
    SkidStress = 0
    If Not g.fourWay Or nSkid < 2 Or g.ODL <= 0 Or g.ODW <= 0 Then Exit Function
    pitch = (g.ODL - g.sF) / (nSkid - 1)
    P = lb * pitch / g.ODL
    If P > lb Then P = lb
    wl = P / g.ODW
    M = wl * g.ODW ^ 2 / 32#
    If g.skidSolid Then
        S = g.sF * (g.hSkid - g.notchD) ^ 2 / 6#
    Else
        S = (g.nPly - 1) * g.sF * g.plyT ^ 2 / 6#
    End If
    If S <= 0.000001 Then
        SkidStress = 1000000000#
    Else
        SkidStress = M / S
    End If
End Function

Public Function MarginOf(ByRef g As CrateGeom, ByVal lb As Double, ByVal nSkid As Long, ByVal nStr As Long, ByVal nDeck As Long, ByRef gov As String) As Double
    Dim fa As Double, dS As Double, sS As Double, kS As Double, worst As Double
    fa = AllowFb()
    dS = DeckStress(g, lb, nStr, nDeck)
    sS = StrStress(g, lb, nSkid, nStr)
    kS = SkidStress(g, lb, nSkid)
    worst = 0
    gov = ""
    If dS > worst Then worst = dS: gov = "deck boards"
    If sS > worst Then worst = sS: gov = "stringers"
    If kS > worst Then worst = kS: gov = "skids at the 4-way notches"
    If worst <= 0 Then
        MarginOf = 99
        gov = ""
    Else
        MarginOf = fa / worst
    End If
End Function

Public Function StrengthMargin(ByRef g As CrateGeom, ByRef gov As String) As Double
    Dim lb As Double
    If Not LoadWeight(lb) Then
        StrengthMargin = 0
        Exit Function
    End If
    StrengthMargin = MarginOf(g, lb, g.nSkid, g.nStr, g.nDeck, gov)
End Function

Private Function OptKey(ByVal s As String) As String
    OptKey = LCase$(Replace(Replace(Replace(Trim$(s), " ", ""), ChrW(215), "x"), "-", ""))
End Function

Private Function CanonOption(ByVal nm As String, ByVal raw As String) As String
    Dim items() As String, i As Long
    items = Split(OptionList(nm), ",")
    For i = 0 To UBound(items)
        If OptKey(items(i)) = OptKey(raw) Then
            CanonOption = items(i)
            Exit Function
        End If
    Next i
    CanonOption = ""
End Function

Private Sub AddCsvItem(ByRef items() As String, ByRef n As Long, ByVal item As String)
    Dim i As Long
    item = Trim$(item)
    If Len(item) = 0 Then Exit Sub
    For i = 1 To n
        If OptKey(items(i)) = OptKey(item) Then Exit Sub
    Next i
    n = n + 1
    ReDim Preserve items(1 To n)
    items(n) = item
End Sub

Private Sub ParseCsv(ByVal s As String, ByRef items() As String, ByRef n As Long)
    Dim parts As Variant, i As Long
    n = 0
    Erase items
    If Len(Trim$(s)) = 0 Then Exit Sub
    parts = Split(Replace(Trim$(s), ";", ","), ",")
    For i = 0 To UBound(parts)
        AddCsvItem items, n, CStr(parts(i))
    Next i
End Sub

Private Sub BuildSkidCandidates(ByRef g As CrateGeom, ByRef skids() As String, ByRef nSk As Long)
    Dim parts() As String, nRaw As Long, i As Long, canon As String
    nSk = 0
    Erase skids
    If Len(ShopText("opt_Skid")) = 0 Then
        ParseCsv ShopText("AutoSkidList"), parts, nRaw
        For i = 1 To nRaw
            canon = CanonOption("opt_skid", parts(i))
            If Len(canon) > 0 Then AddCsvItem skids, nSk, canon
        Next i
    Else
        nSk = 1
        ReDim skids(1 To 1)
        skids(1) = g.skidBuild
    End If
    If nSk = 0 Then
        nSk = 1
        ReDim skids(1 To 1)
        skids(1) = g.skidBuild
    End If
End Sub

Private Sub BuildStrCandidates(ByRef g As CrateGeom, ByRef profs() As String, ByRef edges() As Boolean, ByRef nSt As Long)
    Dim parts() As String, nRaw As Long, i As Long, p As String, canon As String
    nSt = 0
    Erase profs
    Erase edges
    If Len(ShopText("opt_StrProf")) = 0 And Len(ShopText("opt_StrOrient")) = 0 Then
        ParseCsv ShopText("AutoStrList"), parts, nRaw
        For i = 1 To nRaw
            p = Split(Trim$(parts(i)), " ")(0)
            canon = CanonOption("opt_strprof", p)
            If Len(canon) > 0 Then
                nSt = nSt + 1
                ReDim Preserve profs(1 To nSt)
                ReDim Preserve edges(1 To nSt)
                profs(nSt) = canon
                edges(nSt) = (InStr(1, parts(i), "on edge", vbTextCompare) > 0)
            End If
        Next i
    Else
        nSt = 1
        ReDim profs(1 To 1)
        ReDim edges(1 To 1)
        profs(1) = g.strProf
        edges(1) = g.strOnEdge
    End If
    If nSt = 0 Then
        nSt = 1
        ReDim profs(1 To 1)
        ReDim edges(1 To 1)
        profs(1) = g.strProf
        edges(1) = g.strOnEdge
    End If
End Sub

Private Function MemberVolume(ByRef g As CrateGeom, ByVal nSk As Long, ByVal nSt As Long, ByVal nDk As Long) As Double
    MemberVolume = nSk * g.ODW * g.nPly * g.plyT * g.sF + nSt * g.ODL * g.stF * g.tStr + nDk * g.w * g.dF * g.tDeck
End Function

Public Sub LoadSizeChoose(ByRef g As CrateGeom)
    Dim lb As Double, why As String, hs As CrateGeom
    Dim skids() As String, nSkB As Long, profs() As String, edges() As Boolean, nStB As Long
    Dim nSkH As Long, nStH As Long, nDkH As Long, mH As Double, govH As String, vHouse As Double
    Dim spanMax As Double, forkH As Double, gapMin As Double, tine As Double, tineClr As Double, gLoad As Double
    Dim fb As Double, sf As Double, nearLim As Double
    Dim i As Long, j As Long, sb As String, sp As String, se As Boolean
    Dim t As CrateGeom, nSkMax As Long, nStMax As Long, nDkMax As Long, nDkMin As Long
    Dim nSk As Long, nSt As Long, nDk As Long, clear As Double, gv As String, m As Double, v As Double
    Dim haveBest As Boolean, bestV As Double, bestPcs As Long, bestM As Double
    Dim bestBuild As String, bestProf As String, bestEdge As Boolean
    Dim bestNSk As Long, bestNSt As Long, bestNDk As Long, bestGov As String
    Dim msg As String, finalM As Double, finalGov As String, riseMax As Double

    g.lsOn = False
    g.lsNSkid = 0
    g.lsNStr = 0
    g.lsNDeck = 0
    g.lsMargin = 0
    g.lsGov = ""
    If Not LoadSizingOn(g, lb, why) Then
        If Len(why) > 0 Then AddNote g, "Load sizing off: " & why
        Exit Sub
    End If
    ShopFbSf fb, sf
    BuildSkidCandidates g, skids, nSkB
    BuildStrCandidates g, profs, edges, nStB
    hs = g
    nSkH = CeilT((g.ODL - g.sF) / g.pSkid) + 1
    If nSkH < 3 Then nSkH = 3
    nStH = CeilT((g.w - g.stF) / g.sStr) + 1
    If nStH < 3 Then nStH = 3
    If g.deckPly Then nDkH = 0 Else nDkH = FloorT((g.l + g.gMin) / (g.dF + g.gMin))
    mH = MarginOf(hs, lb, nSkH, nStH, nDkH, govH)
    vHouse = MemberVolume(hs, nSkH, nStH, nDkH)
    spanMax = 0
    ShopNum "SkidSpanMax", spanMax
    forkH = 0
    ShopNum "ForkHMin", forkH
    gapMin = 0
    ShopNum "ForkGapMin", gapMin
    tine = 0
    ShopNum "ForkTineW", tine
    tineClr = 0
    ShopNum "ForkTineClear", tineClr
    tine = tine + tineClr
    gLoad = 0
    If Not ShopNum("DeckGapLoadMax", gLoad) Or gLoad <= 0 Then gLoad = g.gMin
    If g.gMaxSet And g.gMax < gLoad Then gLoad = g.gMax
    riseMax = -1
    If ShopNum("LoadSizeMaxRise", riseMax) Then
        If riseMax < 0 Then riseMax = 0
    Else
        riseMax = -1
    End If
    nearLim = 1.15
    ShopNum "NearLimit", nearLim
    If nearLim <= 0 Then nearLim = 1.15
    haveBest = False
    bestV = 9E+99
    bestPcs = 9999
    bestM = 0
    For i = 1 To nSkB
        sb = skids(i)
        For j = 1 To nStB
            sp = profs(j)
            se = edges(j)
            t = g
            ApplySkidBuild t, sb
            ApplyStrChoice t, sp, se
            If riseMax >= 0 And (t.hSkid + t.tStr) > (hs.hSkid + hs.tStr) + riseMax + 0.001 Then GoTo NextStr
            If forkH > 0 And t.hSkid < forkH - 0.001 Then GoTo NextStr
            If t.fourWay And t.skidSolid And t.notchD > t.hSkid - 2 + 0.001 Then GoTo NextStr
            If t.fourWay And Not t.skidSolid And t.nPly < 2 Then GoTo NextStr
            If t.w < 3 * t.stF Then GoTo NextStr
            nSkMax = CeilT((t.ODL - t.sF) / t.pSkid) + 1
            If nSkMax < 3 Then nSkMax = 3
            nStMax = CeilT((t.w - t.stF) / t.sStr) + 1
            If nStMax < 3 Then nStMax = 3
            If t.deckPly Then
                nDkMax = 0
                nDkMin = 0
            Else
                nDkMax = FloorT((t.l + t.gMin) / (t.dF + t.gMin))
                nDkMin = CeilT((t.l + gLoad) / (t.dF + gLoad))
                If nDkMin < 2 Then nDkMin = 2
                If nDkMin > nDkMax Then nDkMin = nDkMax
            End If
            For nSt = 3 To nStMax
                For nSk = 2 To nSkMax
                    clear = (t.ODL - nSk * t.sF) / (nSk - 1)
                    If clear < 0.5 Then GoTo NextSk
                    If spanMax > 0 And clear > spanMax + 0.001 Then GoTo NextSk
                    If gapMin > 0 And clear < gapMin - 0.001 Then GoTo NextSk
                    If tine > 0 And nSk = 2 And clear < 2 * tine - 0.001 Then GoTo NextSk
                    If tine > 0 And clear < tine - 0.001 Then GoTo NextSk
                    If MarginOf(t, lb, nSk, nSt, 0, gv) < 1 Then GoTo NextSk
                    nDk = 0
                    If Not t.deckPly Then
                        For nDk = nDkMin To nDkMax
                            If MarginOf(t, lb, nSk, nSt, nDk, gv) >= 1 Then Exit For
                        Next nDk
                        If nDk > nDkMax Then GoTo NextSk
                    End If
                    m = MarginOf(t, lb, nSk, nSt, nDk, gv)
                    v = MemberVolume(t, nSk, nSt, nDk)
                    If Not haveBest Or v < bestV - 0.001 Or (Abs(v - bestV) <= 0.001 And (nSk + nSt + nDk) < bestPcs) Or _
                       (Abs(v - bestV) <= 0.001 And (nSk + nSt + nDk) = bestPcs And m > bestM + 0.000001) Then
                        haveBest = True
                        bestV = v
                        bestPcs = nSk + nSt + nDk
                        bestM = m
                        bestBuild = sb
                        bestProf = sp
                        bestEdge = se
                        bestNSk = nSk
                        bestNSt = nSt
                        bestNDk = nDk
                        bestGov = gv
                    End If
                    Exit For
NextSk:
                Next nSk
            Next nSt
NextStr:
        Next j
    Next i
    If Not haveBest Then
        AddWarn g, "Load sizing: no listed skid / stringer option carries " & NumTxt(lb) & " lb at safety factor " & sf & " - house style kept, engineer it"
        g.lsMargin = mH
        g.lsGov = govH
        finalM = mH
        finalGov = govH
        GoTo NearLimit
    End If
    If mH >= 1 And bestV >= vHouse - 0.5 Then
        AddNote g, "Load sizing: house style is the lightest option that carries " & NumTxt(lb) & " lb (strength margin " & Format(mH, "0.00") & ")"
        g.lsMargin = mH
        g.lsGov = govH
        finalM = mH
        finalGov = govH
        GoTo NearLimit
    End If
    ApplySkidBuild g, bestBuild
    ApplyStrChoice g, bestProf, bestEdge
    g.lsOn = True
    g.lsNSkid = bestNSk
    g.lsNStr = bestNSt
    g.lsNDeck = bestNDk
    g.lsMargin = bestM
    g.lsGov = bestGov
    msg = "Load sizing (" & NumTxt(lb) & " lb, safety factor " & sf & ", " & fb & " psi - shop defaults, confirm): " & _
        bestNSk & " x " & bestBuild & " skids, " & bestNSt & " x " & bestProf & IIf(bestEdge, " on edge", " flat") & " stringers"
    If Not g.deckPly And bestNDk > 0 Then msg = msg & ", " & bestNDk & " deck boards"
    msg = msg & "; strength margin " & Format(bestM, "0.00") & " (" & bestGov & ")"
    If mH < 1 Then msg = msg & " - house style was below the limit (margin " & Format(mH, "0.00") & ")"
    AddNote g, msg
    finalM = bestM
    finalGov = bestGov
NearLimit:
    If finalM > 0 And finalM < nearLim Then
        AddWarn g, "Load sizing: " & finalGov & " near the limit (strength margin " & Format(finalM, "0.00") & " at safety factor " & sf & ")"
    End If
End Sub

Public Sub LoadSizeApplyCounts(ByRef g As CrateGeom)
    If g.lsNSkid >= 2 Then g.nSkid = g.lsNSkid
    If g.lsNStr >= 3 Then g.nStr = g.lsNStr
    If Not g.deckPly And g.lsNDeck >= 2 Then g.nDeck = g.lsNDeck
End Sub

Private Function DeckAlloc(ByVal cutL As Double, ByVal nDeck As Long, ByRef lens() As Double, ByVal nL As Long, ByVal kerf As Double) As Double
    Dim i As Long, L As Double, cnt As Long, boards As Long, best As Double, alloc As Double
    best = 9E+99
    For i = 1 To nL
        L = lens(i)
        If L + EPS >= cutL Then
            If cutL + kerf > 0 Then
                cnt = FloorT((L + kerf) / (cutL + kerf))
            Else
                cnt = 1
            End If
            If cnt > 0 Then
                boards = CeilT(nDeck / cnt)
                alloc = boards * L
                If alloc < best Then best = alloc
            End If
        End If
    Next i
    If best >= 9E+99 Then DeckAlloc = 9E+99 Else DeckAlloc = best
End Function

Public Sub SnapDeckLength(ByRef g As CrateGeom)
    Dim tol As Double, stp As Double, kerf As Double, ws As Worksheet
    Dim lens() As Double, nL As Long, base As Double, d As Double, bestAlloc As Double, newAlloc As Double
    g.snapCut = 0
    If Not EffOn() Then Exit Sub
    If g.deckPly Then Exit Sub
    If g.nDeck < 1 Then Exit Sub
    If Not ShopNum("SnapTol", tol) Or tol <= 0 Then Exit Sub
    stp = g.cutQ
    If stp <= 0 Then stp = 0.0625
    kerf = 0
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    If Not ws Is Nothing Then kerf = Val(ws.Range("D3").Value & "")
    On Error GoTo 0
    If kerf < 0 Then kerf = 0
    nL = StockLensFor(g.deckProf, lens)
    If nL = 0 Then Exit Sub
    base = g.deckLen
    bestAlloc = DeckAlloc(base, g.nDeck, lens, nL, kerf)
    d = 0
    For d = stp To tol + 0.000001 Step stp
        newAlloc = DeckAlloc(base - d, g.nDeck, lens, nL, kerf)
        If newAlloc < bestAlloc - 0.001 Then
            g.deckLen = base - d
            g.deckY0 = g.deckY0 + d / 2#
            g.snapCut = d
            AddNote g, "Deck boards cut " & NumTxt(d) & " in short (" & NumTxt(d / 2#) & " in clear each side, inside size unchanged) so more fit per stock board (SnapTol " & NumTxt(tol) & ")"
            Exit Sub
        End If
    Next d
End Sub
