Option Explicit

' Rev Z design rules: panel-span cleats, fork/handling checks, stacking / tip-over.
' Inputs live in Designer AD83:AI97 (named cells). ForkHMin stays at AH36 (house style).

Public Const DESIGN_RULE_NAMES As String = "PanelSpanMax,ForkTineW,ForkTineClear,ForkSpreadMax," & _
    "FourWayOver,TipRatioMax,LidFb,LumberPcf,SheathPsf,DoNotStack"

Private Const RULE_HDR As Long = 83
Private Const RULE_FIRST As Long = 84
Private Const RULE_RESULT_HDR As Long = 94
Private Const RULE_RESULT_FIRST As Long = 95
Private Const INPUT_FILL As Long = 15005180   ' RGB(252,245,228) cream
Private Const HEAD_FILL As Long = 4738084     ' RGB(36,56,72)
Private Const GREY_FILL As Long = 15658736    ' RGB(236,239,244)
Private Const RESULT_FILL As Long = 15990501  ' RGB(245,245,245)
Private Const SLATE As Long = 6579300         ' RGB(100,116,139)
Private Const WHITE As Long = 16777215

Public gRuleCleatsStat As String
Public gRuleCleatsDet As String
Public gRuleForkStat As String
Public gRuleForkDet As String
Public gRuleStackStat As String
Public gRuleStackDet As String
Public gWeightLine As String
' House span limits before the rule 1 cap (EvaluateRule1 compares against them).
Private gHouseSV As Double, gHouseHR As Double, gHouseSL As Double, gHouseSS As Double
' Rev AC rule 1 per wall: sheathing strong-axis direction the span check relies on ("H" = horizontal, the verticals carry
' the span; "V" = vertical, the rails carry it; "" = either works). PlanAllSeams lays the sheets that way.
Public gWallOrientSide As String, gWallOrientEnd As String
Private gWallHowSide As String, gWallHowEnd As String

Private Type Rule1Counts
    nVS As Long
    nRS As Long
    nVE As Long
    nRE As Long
    nLL As Long
    nLX As Long
End Type

' ---------------------------------------------------------------- weight input

Public Function WeightInput(ByVal raw As Variant, ByRef lb As Double, ByRef cls As String) As Boolean
    Dim s As String, u As String
    s = Trim$(CStr(raw & ""))
    lb = 0: cls = ""
    If Len(s) = 0 Then WeightInput = False: Exit Function
    u = LCase$(Replace(Replace(Replace(s, " ", ""), ",", ""), ChrW(8211), "-"))
    u = Replace(u, ChrW(8212), "-")
    If Right$(u, 3) = "lbs" Then
        u = Left$(u, Len(u) - 3)
    ElseIf Right$(u, 2) = "lb" Then
        u = Left$(u, Len(u) - 2)
    End If
    If IsNumeric(u) Then
        lb = CDbl(u)
        If lb > 0 Then WeightInput = True
        Exit Function
    End If
    If u = "under500" Or u = "<500" Then
        lb = 500: cls = "under 500 lb": WeightInput = True
    ElseIf u = "500-1500" Or u = "500to1500" Then
        lb = 1500: cls = "500-1,500 lb": WeightInput = True
    ElseIf u = "over1500" Or u = ">1500" Then
        lb = 1500: cls = "over 1,500 lb": WeightInput = True
    End If
End Function

Public Function WeightNeedsAttention(ByVal cls As String) As Boolean
    WeightNeedsAttention = (StrComp(cls, "over 1,500 lb", vbTextCompare) = 0)
End Function

' ---------------------------------------------------------------- panel span cap (rule 1)

Public Sub ApplyPanelSpanCap(ByRef g As CrateGeom, ByRef panelSpan As Double, ByRef ruleOff As Boolean)
    Dim p As Double
    panelSpan = 0: ruleOff = True
    gHouseSV = g.sVert: gHouseHR = g.hRail: gHouseSL = g.sLid: gHouseSS = g.sLidShort
    If ShopNum("PanelSpanMax", p) And p > 0 Then
        panelSpan = p: ruleOff = False
        ' Rev AC: walls are no longer capped in both directions here - ApplyWallSpanRule adds verticals OR rails per wall,
        ' only where a bay's short side is over the limit. The lid keeps the both-direction cap.
        If g.hasLid Then
            g.sLid = Application.Min(g.sLid, p)
            g.sLidShort = Application.Min(g.sLidShort, p)
        End If
    End If
End Sub

Private Sub CountMembers(ByRef g As CrateGeom, ByRef c As Rule1Counts)
    If Not g.palletOnly And g.hasWalls Then
        c.nVS = NEven(g.ODL, g.sVert, g.mF)
        c.nRS = NEven(g.Hside, g.hRail, g.mF)
        c.nVE = NEven(g.w, g.sVert, g.mF)
        c.nRE = NEven(g.Hend, g.hRail, g.mF)
    End If
    If g.hasLid Then
        c.nLL = NEven(g.ODW, g.sLidShort, g.mL)
        c.nLX = NEven(g.ODL, g.sLid, g.mL)
    End If
End Sub

' Pieces of one wall frame as BuildHouseMembers cuts them (Rev AC, Peter's reference joinery): top, bottom and
' mid rails run through the full frame length, verticals are cut between the rails (nR - 1 pieces each),
' optional diagonals (seam doubling is not counted).
Private Function WallPieces(ByVal nV As Long, ByVal nR As Long, ByVal diag As Boolean) As Long
    Dim p As Long
    If nR >= 2 Then p = nR + nV * (nR - 1) Else p = nV + nR
    If diag And nV > 1 And nR > 1 Then p = p + (nV - 1) * (nR - 1)
    WallPieces = p
End Function

' Lid: long cleats run full length, cross cleats are cut between the long cleats.
Private Function LidPieces(ByVal nLL As Long, ByVal nLX As Long) As Long
    If nLL > 1 Then LidPieces = nLL + nLX * (nLL - 1) Else LidPieces = nLL + nLX
End Function

' ---------------------------------------------------------------- Rev AC rule 1 for walls
' A sheathing bay supported on all four edges spans its SHORT side, so a wall bay passes when its short side is within
' PanelSpanMax with the sheet's strong axis (long sheet direction) across that short span. Per wall, when the house
' layout fails, two fixes are compared: more verticals (sheets horizontal) or more rails (sheets vertical); the one
' with fewer pieces, then fewer lineal inches, wins. A fix only counts when its sheet direction can be laid out with
' seams on members (sheet long x short from Stock Sheets). If neither can, both directions are capped (Rev AB rule).

Private Function BayOf(ByVal span As Double, ByVal n As Long, ByVal m As Double) As Double
    If n < 2 Then BayOf = span: Exit Function
    BayOf = (span - n * m) / (n - 1)
    If BayOf < 0 Then BayOf = 0
End Function

Private Function CtrOf(ByVal span As Double, ByVal n As Long, ByVal m As Double) As Double
    If n < 2 Then CtrOf = span Else CtrOf = (span - m) / (n - 1)
End Function

Private Function WallLineal(ByVal L As Double, ByVal H As Double, ByVal m As Double, ByVal nV As Long, ByVal nR As Long) As Double
    WallLineal = nR * L + nV * (H - nR * m)
End Function

' Sheets laid long side horizontal ("H") / vertical ("V"): every piece fits the sheet with seams on members.
Private Function WallFits(ByVal orient As String, ByVal L As Double, ByVal H As Double, ByVal m As Double, _
    ByVal nV As Long, ByVal nR As Long, ByVal sl As Double, ByVal ss As Double) As Boolean
    Dim a As Double, b As Double
    If orient = "H" Then a = sl: b = ss Else a = ss: b = sl
    ' seams land on interior members only: the end pieces run from the panel edge to the first interior member centre
    WallFits = (L <= a + 0.0001 Or (nV >= 3 And CtrOf(L, nV, m) + m / 2# <= a + 0.0001)) And _
               (H <= b + 0.0001 Or (nR >= 3 And CtrOf(H, nR, m) + m / 2# <= b + 0.0001))
End Function

' Sheathing pieces of one wall with the sheets laid long side horizontal ("H") / vertical ("V") (estimate: whole sheets).
Private Function SheetPcs(ByVal orient As String, ByVal L As Double, ByVal H As Double, ByVal sl As Double, ByVal ss As Double) As Long
    Dim a As Double, b As Double
    If orient = "H" Then a = sl: b = ss Else a = ss: b = sl
    SheetPcs = -Int(-(L / a - 0.000001)) * -Int(-(H / b - 0.000001))
End Function

Private Sub ChooseWall(ByVal L As Double, ByVal H As Double, ByVal m As Double, ByVal nV0 As Long, ByVal nR0 As Long, _
    ByVal p As Double, ByVal sl As Double, ByVal ss As Double, ByVal dg As Boolean, _
    ByRef nV As Long, ByRef nR As Long, ByRef orient As String, ByRef how As String, Optional ByVal Lp As Double = 0)
    Dim bw As Double, bh As Double, aV As Long, aR As Long, bV As Long, bR As Long, okA As Boolean, okB As Boolean, useA As Boolean
    Dim pA As Long, pB As Long
    nV = nV0: nR = nR0: orient = "": how = ""
    If Lp <= 0 Then Lp = L  ' sheathed width (the end panel is cut to the CutRound grid)
    bw = BayOf(L, nV0, m): bh = BayOf(H, nR0, m)
    If bw <= p + 0.000001 And bh <= p + 0.000001 Then Exit Sub
    If bw <= p + 0.000001 And WallFits("H", Lp, H, m, nV0, nR0, sl, ss) Then orient = "H": Exit Sub
    If bh <= p + 0.000001 And WallFits("V", Lp, H, m, nV0, nR0, sl, ss) Then orient = "V": Exit Sub
    aV = Application.Max(nV0, NEven(L, p, m)): aR = nR0
    Do While Not WallFits("H", Lp, H, m, aV, aR, sl, ss) And aR < 60: aR = aR + 1: Loop
    okA = WallFits("H", Lp, H, m, aV, aR, sl, ss)
    bR = Application.Max(nR0, NEven(H, p, m)): bV = nV0
    Do While Not WallFits("V", Lp, H, m, bV, bR, sl, ss) And bV < 60: bV = bV + 1: Loop
    okB = WallFits("V", Lp, H, m, bV, bR, sl, ss)
    If okA And okB Then  ' frame pieces + sheathing pieces, then lineal inches
        pA = WallPieces(aV, aR, dg) + SheetPcs("H", Lp, H, sl, ss): pB = WallPieces(bV, bR, dg) + SheetPcs("V", Lp, H, sl, ss)
        If pA <> pB Then
            useA = (pA < pB)
        Else
            useA = (WallLineal(L, H, m, aV, aR) <= WallLineal(L, H, m, bV, bR) + 0.0001)
        End If
    ElseIf okA Or okB Then
        useA = okA
    Else
        nV = aV: nR = bR: how = "both directions capped (no sheet layout fits either fix)"
        Exit Sub
    End If
    If useA Then
        nV = aV: nR = aR: orient = "H"
    Else
        nV = bV: nR = bR: orient = "V"
    End If
    If nV > nV0 Then how = "+" & (nV - nV0) & " vertical" & IIf(nV - nV0 = 1, "", "s")
    If nR > nR0 Then how = how & IIf(Len(how) > 0, " ", "") & "+" & (nR - nR0) & " rail" & IIf(nR - nR0 = 1, "", "s")
End Sub

' Called after the house layout counts (BuildHouseGeom): adjusts the side / end wall member counts in place.
Public Sub ApplyWallSpanRule(ByRef g As CrateGeom, ByVal panelSpan As Double, ByVal ruleOff As Boolean)
    Dim sl As Double, ss As Double, nV As Long, nR As Long, o As String, h As String, dg As Boolean, ew As Double
    gWallOrientSide = "": gWallOrientEnd = "": gWallHowSide = "": gWallHowEnd = ""
    If ruleOff Or g.palletOnly Or Not g.hasWalls Or panelSpan <= 0 Then Exit Sub
    SheetSize g.wallMat, sl, ss
    dg = (g.diag Or g.diagForced)
    ChooseWall g.ODL, g.Hside, g.mF, g.nVS, g.nRS, panelSpan, sl, ss, dg, nV, nR, o, h
    g.nVS = nV: g.nRS = nR: gWallOrientSide = o: gWallHowSide = h
    ew = g.w  ' sheathed end width: the end panel is cut to the CutRound grid (no IIf - it evaluates both branches)
    If g.cutQ > 0 Then ew = g.cutQ * Int(g.w / g.cutQ + 0.000001)
    ChooseWall g.w, g.Hend, g.mF, g.nVE, g.nRE, panelSpan, sl, ss, dg, nV, nR, o, h, ew
    g.nVE = nV: g.nRE = nR: gWallOrientEnd = o: gWallHowEnd = h
End Sub

Private Function WallHowTxt(ByVal how As String, ByVal o As String) As String
    If Len(how) > 0 Then
        WallHowTxt = how & " each (" & OrientTxt(o) & ")"
    ElseIf Len(o) > 0 Then
        WallHowTxt = "no extra members (" & OrientTxt(o) & ")"
    Else
        WallHowTxt = "no extra members"
    End If
End Function

Private Function OrientTxt(ByVal o As String) As String
    Select Case o
        Case "H": OrientTxt = "OSB strong axis (long sheet direction) horizontal, across the verticals"
        Case "V": OrientTxt = "OSB strong axis (long sheet direction) vertical, across the rails"
        Case Else: OrientTxt = "either sheet direction"
    End Select
End Function

Private Function LargestBay(ByVal span As Double, ByVal s As Double, ByVal m As Double) As Double
    Dim n As Long, bay As Double
    n = NEven(span, s, m)
    If n < 2 Then LargestBay = span: Exit Function
    bay = (span - m) / (n - 1) - m
    If bay < 0 Then bay = 0
    LargestBay = bay
End Function

Public Sub EvaluateRule1(ByRef g As CrateGeom, ByVal panelSpan As Double, ByVal ruleOff As Boolean)
    Dim base As Rule1Counts, cap As Rule1Counts
    Dim origSV As Double, origHR As Double, origSL As Double, origSS As Double
    Dim addN As Long, addP As Long, parts As String, maxBayIn As Double, bayW As Double, bayL As Double, dg As Boolean
    Dim wH0 As Double, wV0 As Double, lL0 As Double, lW0 As Double
    Dim wH1 As Double, wV1 As Double, lL1 As Double, lW1 As Double
    Dim bayTxt As String
    gRuleCleatsStat = "off": gRuleCleatsDet = ""
    If ruleOff Then Exit Sub
    ' g already holds the capped limits (ApplyPanelSpanCap); count again with the house limits for the base line
    origSV = gHouseSV: origHR = gHouseHR: origSL = gHouseSL: origSS = gHouseSS
    CountMembers g, cap
    If g.hasWalls And Not g.palletOnly Then  ' Rev AC: the walls carry the counts ApplyWallSpanRule chose
        cap.nVS = g.nVS: cap.nRS = g.nRS: cap.nVE = g.nVE: cap.nRE = g.nRE
    End If
    g.sVert = origSV: g.hRail = origHR: g.sLid = origSL: g.sLidShort = origSS
    CountMembers g, base
    If g.hasLid Then
        g.sLid = Application.Min(origSL, panelSpan)
        g.sLidShort = Application.Min(origSS, panelSpan)
    End If
    If g.hasWalls Then
        wH0 = Application.Max(LargestBay(g.ODL, origSV, g.mF), LargestBay(g.w, origSV, g.mF))
        wV0 = Application.Max(LargestBay(g.Hside, origHR, g.mF), LargestBay(g.Hend, origHR, g.mF))
        wH1 = Application.Max(BayOf(g.ODL, cap.nVS, g.mF), BayOf(g.w, cap.nVE, g.mF))
        wV1 = Application.Max(BayOf(g.Hside, cap.nRS, g.mF), BayOf(g.Hend, cap.nRE, g.mF))
    End If
    If g.hasLid Then
        lL0 = LargestBay(g.ODL, origSL, g.mL)
        lW0 = LargestBay(g.ODW, origSS, g.mL)
        lL1 = LargestBay(g.ODL, g.sLid, g.mL)
        lW1 = LargestBay(g.ODW, g.sLidShort, g.mL)
    End If
    bayTxt = " (largest bays without rule 1: "
    If g.hasWalls Then bayTxt = bayTxt & "walls " & NumTxt(wH0) & " x " & NumTxt(wV0) & " in"
    If g.hasWalls And g.hasLid Then bayTxt = bayTxt & ", "
    If g.hasLid Then bayTxt = bayTxt & "lid " & NumTxt(lL0) & " x " & NumTxt(lW0) & " in"
    bayTxt = bayTxt & "; with rule 1: "
    If g.hasWalls Then bayTxt = bayTxt & "walls " & NumTxt(wH1) & " x " & NumTxt(wV1) & " in"
    If g.hasWalls And g.hasLid Then bayTxt = bayTxt & ", "
    If g.hasLid Then bayTxt = bayTxt & "lid " & NumTxt(lL1) & " x " & NumTxt(lW1) & " in"
    bayTxt = bayTxt & "; max " & NumTxt(panelSpan) & " in)"
    addN = 0: addP = 0: dg = (g.diag Or g.diagForced)
    If g.hasWalls Then
        addN = addN + 2 * (cap.nVS - base.nVS) + 2 * (cap.nRS - base.nRS) + 2 * (cap.nVE - base.nVE) + 2 * (cap.nRE - base.nRE)
        addP = addP + 2 * (WallPieces(cap.nVS, cap.nRS, dg) - WallPieces(base.nVS, base.nRS, dg)) + _
                      2 * (WallPieces(cap.nVE, cap.nRE, dg) - WallPieces(base.nVE, base.nRE, dg))
        parts = "side walls " & WallHowTxt(gWallHowSide, gWallOrientSide) & ", end walls " & WallHowTxt(gWallHowEnd, gWallOrientEnd)
    End If
    If g.hasLid Then
        addN = addN + (cap.nLL - base.nLL) + (cap.nLX - base.nLX)
        addP = addP + LidPieces(cap.nLL, cap.nLX) - LidPieces(base.nLL, base.nLX)
        If Len(parts) > 0 Then parts = parts & ", "
        parts = parts & "lid +" & (cap.nLL - base.nLL) & " long +" & (cap.nLX - base.nLX) & " cross cleats"
    End If
    maxBayIn = 0
    If g.hasWalls Then  ' a wall bay spans its short side (Rev AC)
        bayW = Application.Min(BayOf(g.ODL, cap.nVS, g.mF), BayOf(g.Hside, cap.nRS, g.mF))
        If bayW > maxBayIn Then maxBayIn = bayW
        bayW = Application.Min(BayOf(g.w, cap.nVE, g.mF), BayOf(g.Hend, cap.nRE, g.mF))
        If bayW > maxBayIn Then maxBayIn = bayW
    End If
    If g.hasLid Then
        bayW = LargestBay(g.ODW, g.sLidShort, g.mL)
        bayL = LargestBay(g.ODL, g.sLid, g.mL)
        If bayW > maxBayIn Then maxBayIn = bayW
        If bayL > maxBayIn Then maxBayIn = bayL
    End If
    If addN <= 0 Or addP <= 0 Then
        gRuleCleatsStat = "OK"
        gRuleCleatsDet = "no extra members needed (max bay " & NumTxt(maxBayIn) & " in, limit " & NumTxt(panelSpan) & " in)"
    Else
        If LayoutRevAtLeastAA() Then
            gRuleCleatsStat = "OK, +" & addP & " pcs"
        Else
            gRuleCleatsStat = "OK +" & addP & " pcs"
        End If
        parts = parts & " = " & addN & " more frame / cleat lines, +" & addP & " pieces (a wall gets extra verticals OR rails only " & _
            "where a bay's short side is over the limit, whichever needs fewer pieces / lineal feet; rails run through the full frame " & _
            "length, verticals are cut between the rails; lid cross cleats are cut between the long cleats)"
        gRuleCleatsDet = parts & bayTxt
        AddNote g, "Rule 1 panel span: " & parts & bayTxt
    End If
End Sub

' ---------------------------------------------------------------- fork / handling (rule 2)

Private Function OpeningCenter(ByRef g As CrateGeom, ByVal i As Long) As Double
    OpeningCenter = g.skidX(i) + g.sF + g.forkGap / 2#
End Function

Private Sub ForkSpreadPair(ByRef g As CrateGeom, ByRef iBest As Long, ByRef jBest As Long)
    Dim nGap As Long, i As Long, j As Long, c As Double, best As Double, ci As Double, cj As Double
    nGap = g.nSkid - 1
    iBest = 1: jBest = nGap: best = 1E+30
    For i = 1 To nGap
        For j = i + 1 To nGap
            ci = OpeningCenter(g, i)
            cj = OpeningCenter(g, j)
            If Abs((ci + cj) / 2# - g.ODL / 2#) < best - 0.001 Or _
               (Abs((ci + cj) / 2# - g.ODL / 2#) < best + 0.001 And Abs(i - j) < Abs(iBest - jBest)) Then
                best = Abs((ci + cj) / 2# - g.ODL / 2#)
                iBest = i: jBest = j
            End If
        Next j
    Next i
End Sub

Public Sub EvaluateRule2(ByRef g As CrateGeom)
    Dim tineW As Double, tineClr As Double, spreadMax As Double, fourOver As Double
    Dim needW As Double, i1 As Long, i2 As Long, inner1 As Double, inner2 As Double
    Dim outer1 As Double, outer2 As Double, sMin As Double, sMax As Double, usable As Double
    Dim forkH As Double, forkHSet As Boolean, tineSet As Boolean, spreadSet As Boolean
    Dim reason As String, stat As String
    gRuleForkStat = "OK": gRuleForkDet = ""
    forkHSet = ShopNum("ForkHMin", forkH)
    tineSet = ShopNum("ForkTineW", tineW)
    If Not ShopNum("ForkTineClear", tineClr) Then tineClr = 0
    spreadSet = ShopNum("ForkSpreadMax", spreadMax)
    If Not ShopNum("FourWayOver", fourOver) Then fourOver = 72
    If forkHSet And forkH > 0 Then
        If g.hSkid < forkH - 0.001 Then
            reason = "opening height " & NumTxt(g.hSkid) & " in below fork_h_min " & NumTxt(forkH) & " in"
            AddWarn g, "Fork-entry height " & NumTxt(g.hSkid) & " in (" & g.skidBuild & _
                " skid) is below the minimum fork-entry height " & NumTxt(forkH) & " in"
        End If
        If g.fourWay And g.openD < forkH - 0.001 Then
            reason = reason & IIf(Len(reason) > 0, "; ", "") & "4-way openings " & NumTxt(g.openD) & " in high"
            AddWarn g, "4-way end-entry openings are " & NumTxt(g.openD) & " in high, below fork_h_min " & NumTxt(forkH) & " in"
        End If
    End If
    needW = 0
    If tineSet And tineW > 0 Then needW = tineW + tineClr
    If needW > 0 And g.forkGap < needW - 0.001 Then
        reason = reason & IIf(Len(reason) > 0, "; ", "") & "gap " & NumTxt(g.forkGap) & " in < tine " & NumTxt(needW) & " in"
        AddWarn g, "Fork gap " & NumTxt(g.forkGap) & " in is less than fork tine width + clearance " & NumTxt(needW) & " in"
    End If
    If spreadSet And spreadMax > 0 And g.nSkid > 1 Then
        ForkSpreadPair g, i1, i2
        ' opening k spans skidX(k) + sF .. skidX(k + 1): tines at the inner edges of the pair give the least spread,
        ' at the outer edges the largest
        inner1 = g.skidX(i1 + 1)
        inner2 = g.skidX(i2) + g.sF
        outer1 = g.skidX(i1) + g.sF
        outer2 = g.skidX(i2 + 1)
        sMin = inner2 - inner1
        If tineSet And tineW > 0 Then sMin = sMin + 2# * tineW
        sMax = outer2 - outer1
        usable = Application.Min(sMax, spreadMax)
        If sMin > usable + 0.001 Then
            gRuleForkDet = "opening " & NumTxt(g.forkGap) & " x " & NumTxt(g.hSkid) & "; no tine setting fits (needs " & _
                NumTxt(sMin) & " in outside, openings / forklift allow " & NumTxt(usable) & " in)"
        Else
            gRuleForkDet = "opening " & NumTxt(g.forkGap) & " x " & NumTxt(g.hSkid) & "; set tines " & NumTxt(sMin) & "-" & NumTxt(usable) & " in outside"
        End If
        If sMin > spreadMax + 0.001 Then
            reason = reason & IIf(Len(reason) > 0, "; ", "") & "spread " & NumTxt(sMin) & " in > max " & NumTxt(spreadMax) & " in"
            AddWarn g, "Fork spread needs at least " & NumTxt(sMin) & " in outside, over ForkSpreadMax " & NumTxt(spreadMax) & " in"
        End If
    ElseIf Len(gRuleForkDet) = 0 Then
        gRuleForkDet = "opening " & NumTxt(g.forkGap) & " x " & NumTxt(g.hSkid)
    End If
    If g.nSkid > 1 Then
        gRuleForkDet = gRuleForkDet & "; skid spacing within PSkidMax " & NumTxt(g.pSkid) & " in by construction"
    End If
    If Not g.fourWay And (g.ODL > fourOver + 0.001 Or g.ODW > fourOver + 0.001) Then
        AddNote g, "4-way entry suggested: outside " & NumTxt(g.ODL) & " x " & NumTxt(g.ODW) & _
            " in exceeds " & NumTxt(fourOver) & " in (FourWayOver)"
        If InStr(1, gRuleForkStat, "4-way", vbTextCompare) = 0 And Len(reason) = 0 Then
            gRuleForkStat = "OK, 4-way suggested"
        End If
    End If
    AddNote g, "Chamfer skid ends about 45 deg x 1 in for fork entry and dragging (shop default - confirm)"
    If Len(reason) > 0 Then
        gRuleForkStat = "needs attention"
        gRuleForkDet = reason & IIf(Len(gRuleForkDet) > 0, "; " & gRuleForkDet, "")
    ElseIf Left$(gRuleForkStat, 2) <> "OK" Then
        ' keep 4-way suggested
    Else
        gRuleForkStat = "OK"
    End If
End Sub

' ---------------------------------------------------------------- stack / tip (rule 3)

Private Function MemberVolumeFt3() As Double
    Dim i As Long, v As Double, L As Double
    For i = 1 To gMemN
        L = gMemCut(i) / 12#
        v = v + (gMemFace(i) * gMemThick(i) * L) / 144#
    Next i
    MemberVolumeFt3 = v
End Function

Private Function SheathAreaFt2(ByRef g As CrateGeom) As Double
    Dim a As Double
    If g.hasWalls Then a = a + 2# * g.ODL * g.Hside + 2# * g.w * g.Hend
    If g.hasLid Then a = a + g.ODL * g.ODW
    SheathAreaFt2 = a / 144#
End Function

Private Function CleatTributary(ByVal span As Double, ByVal n As Long) As Double
    If n < 1 Then CleatTributary = span Else CleatTributary = span / n
End Function

Private Function StackBeamStress(ByRef g As CrateGeom, ByVal q As Double, ByRef fam As String) As Double
    Dim trib As Double, span As Double, b As Double, h As Double, M As Double, S As Double
    Dim stressX As Double, stressY As Double, stressJ As Double
    Dim best As Double
    stressX = 0: stressY = 0: stressJ = 0
    fam = "": best = 0
    If g.hasLid And g.nLX >= 2 Then
        trib = CleatTributary(g.ODL, g.nLX)
        span = g.w
        b = g.mL: h = g.tCleat
        M = q * trib * span * span / 8#
        S = b * h * h / 6#
        If S > 0 Then stressX = M / S
    End If
    If g.hasLid And g.nLL >= 2 Then
        trib = CleatTributary(g.ODW, g.nLL)
        span = g.l
        b = g.mL: h = g.tCleat
        M = q * trib * span * span / 8#
        S = b * h * h / 6#
        If S > 0 Then stressY = M / S
    End If
    If g.stack And g.nJ >= 2 Then
        trib = CleatTributary(g.l, g.nJ)
        span = g.w
        b = 1.5: h = 3.5
        M = q * trib * span * span / 8#
        S = b * h * h / 6#
        If S > 0 Then stressJ = M / S
    End If
    ' Pick the strongest member family (lowest stress) for the simple-beam stack check.
    If stressX > 0 And (best = 0 Or stressX < best) Then best = stressX: fam = "lid cross cleats"
    If stressY > 0 And (best = 0 Or stressY < best) Then best = stressY: fam = "lid long cleats"
    If stressJ > 0 And (best = 0 Or stressJ < best) Then best = stressJ: fam = "stack joists"
    StackBeamStress = best
End Function

Public Sub FinishDesignRules(ByRef g As CrateGeom)
    Dim tipMax As Double, lidFb As Double, pcf As Double, psf As Double
    Dim wtCls As String, wtLb As Double, wtSet As Boolean, dns As String
    Dim ratio As Double, narrow As Double, tare As Double, P As Double, q As Double
    Dim stress As Double, fam As String, tipBad As Boolean
    gRuleStackStat = "OK": gRuleStackDet = "": tipBad = False
    wtSet = WeightInput(ShopText("JobWeight"), wtLb, wtCls)
    If Not g.palletOnly Then
        If Not ShopNum("TipRatioMax", tipMax) Or tipMax <= 0 Then tipMax = 1.5
        narrow = Application.Min(g.ODL, g.ODW)
        If narrow > 0 Then
            ratio = g.ODH / narrow
            If ratio > tipMax + 0.001 Then
                tipBad = True
                gRuleStackStat = "needs attention"
                gRuleStackDet = "tip-over ratio " & NumTxt(ratio) & " (H " & NumTxt(g.ODH) & " / base " & NumTxt(narrow) & ", max " & NumTxt(tipMax) & ")"
                AddWarn g, "tip-over risk: height " & NumTxt(g.ODH) & " is " & NumTxt(ratio) & " x the narrow base " & _
                    NumTxt(narrow) & " (max " & NumTxt(tipMax) & ") - widen the base / add outriggers / brace in transit"
            Else
                gRuleStackDet = "tip-over ratio " & NumTxt(ratio) & " OK (max " & NumTxt(tipMax) & ")"
            End If
        End If
    End If
    dns = UCase$(Trim$(ShopText("DoNotStack")))
    If dns = "YES" Or dns = "Y" Then
        If Not tipBad Then gRuleStackStat = "Do not stack"
        gRuleStackDet = gRuleStackDet & IIf(Len(gRuleStackDet) > 0, "; ", "") & "Do not stack flag set - no stack check"
        AddNote g, "Mark crate DO NOT STACK"
        GoTo WeightLine
    End If
    If Not wtSet Then
        AddNote g, "stackable: unknown (no weight)"
        If gRuleStackStat = "OK" Then
            If LayoutRevAtLeastAA() Then
                gRuleStackStat = "Tip OK; stack not checked"
            Else
                gRuleStackStat = "tip OK, stack ?"
            End If
        End If
        gRuleStackDet = gRuleStackDet & IIf(Len(gRuleStackDet) > 0, "; ", "") & "stackable: unknown (no weight)"
        GoTo WeightLine
    End If
    If WeightNeedsAttention(wtCls) Then
        gRuleStackStat = "needs attention"
        gRuleStackDet = gRuleStackDet & IIf(Len(gRuleStackDet) > 0, "; ", "") & wtCls & ": enter actual weight or engineer the lid"
        AddWarn g, "over 1,500 lb: enter the actual weight or engineer the lid"
        GoTo WeightLine
    End If
    If Not ShopNum("LidFb", lidFb) Or lidFb <= 0 Then lidFb = 875
    If Not ShopNum("LumberPcf", pcf) Or pcf <= 0 Then pcf = 35
    If Not ShopNum("SheathPsf", psf) Or psf <= 0 Then psf = 1.4
    tare = MemberVolumeFt3() * pcf + SheathAreaFt2(g) * psf
    P = wtLb + tare
    q = P / (g.ODL * g.ODW)
    stress = StackBeamStress(g, q, fam)
    gRuleStackDet = gRuleStackDet & IIf(Len(gRuleStackDet) > 0, "; ", "") & "model: " & fam & " as simple beams under uniform load - confirm; stress " & NumTxt(stress) & _
        " psi vs " & NumTxt(lidFb) & " psi; load " & NumTxt(P) & " lb (tare " & NumTxt(tare) & " lb)"
    If stress > lidFb + 0.001 Then
        gRuleStackStat = "needs attention"
        AddWarn g, "lid not rated to stack an identical crate (" & NumTxt(stress) & " psi > " & NumTxt(lidFb) & _
            "): set Stackable lid (AH48) Yes, heavier cleats, or Do not stack"
    ElseIf gRuleStackStat = "OK" Then
        gRuleStackStat = "tip OK, stack OK"
    End If
WeightLine:
    If wtSet Then
        gWeightLine = "weight " & NumTxt(wtLb) & " lb" & IIf(Len(wtCls) > 0, " (" & wtCls & ")", "")
    Else
        gWeightLine = "weight unknown " & ChrW(8211) & " house style assumed"
    End If
    WriteDesignRuleResults
End Sub

Public Sub WriteDesignRuleResults()
    Dim c As Range
    On Error Resume Next
    Set c = ShopCell("RuleCleats")
    If Not c Is Nothing Then c.Value = gRuleCleatsStat: PutRuleDetail c, gRuleCleatsDet
    Set c = ShopCell("RuleFork")
    If Not c Is Nothing Then c.Value = gRuleForkStat: PutRuleDetail c, gRuleForkDet
    Set c = ShopCell("RuleStack")
    If Not c Is Nothing Then c.Value = gRuleStackStat: PutRuleDetail c, gRuleStackDet
    WriteCutRuleResult
    On Error GoTo 0
End Sub

' Detail text in AI next to each result (kept so the status line survives a reopen / VBA reset).
Private Sub PutRuleDetail(ByVal c As Range, ByVal txt As String)
    With c.Offset(0, 1)
        .Value = txt
        .Font.Size = 8
        .Font.Color = SLATE
        .WrapText = False
    End With
End Sub

' After a reopen or VBA reset the module variables are empty: reload them from the result cells.
Private Sub RestoreRuleGlobals()
    Dim c As Range, lb As Double, cls As String
    If Len(gRuleCleatsStat & gRuleForkStat & gRuleStackStat) > 0 Then Exit Sub
    On Error Resume Next
    Set c = ShopCell("RuleCleats")
    If Not c Is Nothing Then
        gRuleCleatsStat = CStr(c.Value & ""): gRuleCleatsDet = CStr(c.Offset(0, 1).Value & "")
    End If
    Set c = Nothing: Set c = ShopCell("RuleFork")
    If Not c Is Nothing Then
        gRuleForkStat = CStr(c.Value & ""): gRuleForkDet = CStr(c.Offset(0, 1).Value & "")
    End If
    Set c = Nothing: Set c = ShopCell("RuleStack")
    If Not c Is Nothing Then
        gRuleStackStat = CStr(c.Value & ""): gRuleStackDet = CStr(c.Offset(0, 1).Value & "")
    End If
    If Len(gRuleCleatsStat & gRuleForkStat & gRuleStackStat) > 0 Then
        If WeightInput(ShopText("JobWeight"), lb, cls) Then
            gWeightLine = "weight " & NumTxt(lb) & " lb" & IIf(Len(cls) > 0, " (" & cls & ")", "")
        Else
            gWeightLine = "weight unknown " & ChrW(8211) & " house style assumed"
        End If
    End If
    On Error GoTo 0
End Sub

Public Function DesignRulesAvailable() As Boolean
    RestoreRuleGlobals
    DesignRulesAvailable = (Len(gRuleCleatsStat & gRuleForkStat & gRuleStackStat) > 0)
End Function

Public Sub ClearDesignRuleResults()
    gRuleCleatsStat = "": gRuleCleatsDet = "": gRuleForkStat = "": gRuleForkDet = ""
    gRuleStackStat = "": gRuleStackDet = "": gWeightLine = ""
    On Error Resume Next
    ShopCell("RuleCleats").Resize(1, 2).ClearContents
    ShopCell("RuleFork").Resize(1, 2).ClearContents
    ShopCell("RuleStack").Resize(1, 2).ClearContents
    ClearCutRuleResult
    On Error GoTo 0
End Sub

Public Function DesignRulesStatusShort() As String
    Dim p As String, sep As String, w As String, a As Long, b As Long
    RestoreRuleGlobals
    sep = " " & ChrW(183) & " "
    p = ""
    If Len(gRuleCleatsStat) > 0 Then p = CleatsShort(gRuleCleatsStat)
    If Len(gRuleForkStat) > 0 Then p = p & IIf(Len(p) > 0, sep, "") & ForkShort(gRuleForkStat)
    If Len(gRuleStackStat) > 0 Then p = p & IIf(Len(p) > 0, sep, "") & RuleStackShort(gRuleStackStat)
    If Len(CutsStatusShort()) > 0 Then p = p & IIf(Len(p) > 0, sep, "") & CutsStatusShort()
    w = gWeightLine
    a = InStr(1, w, "("): b = InStrRev(w, ")")
    If a > 0 And b > a Then w = "weight " & Mid$(w, a + 1, b - a - 1)
    If Len(w) > 0 Then p = p & IIf(Len(p) > 0, " | ", "") & w
    Dim wtLb As Double, wtCls As String
    If LayoutRevAtLeastAA() And InStr(1, gRuleStackStat, "stack not checked", vbTextCompare) > 0 And Not WeightInput(ShopText("JobWeight"), wtLb, wtCls) Then
        p = p & IIf(Len(p) > 0, " · ", "") & "Stacking not checked " & ChrW(8211) & " enter weight in AE7"
    End If
    DesignRulesStatusShort = p
End Function

Private Function CleatsShort(ByVal s As String) As String
    Dim n As String
    If Left$(s, 5) = "OK, +" Then
        n = Trim$(Mid$(s, 6))
        If Right$(n, 4) = " pcs" Then n = Left$(n, Len(n) - 4)
        CleatsShort = "Cleats +" & n
    ElseIf Left$(s, 4) = "OK +" Then
        CleatsShort = "Cleats +" & Split(Mid$(s, 5), " ")(0)
    ElseIf s = "off" Then
        CleatsShort = "Cleats off"
    Else
        CleatsShort = "Cleats " & s
    End If
End Function

Private Function ForkShort(ByVal s As String) As String
    If s = "OK, 4-way suggested" Then
        ForkShort = "Fork OK, 4-way?"
    Else
        ForkShort = "Fork " & s
    End If
End Function

Private Function RuleStackShort(ByVal s As String) As String
    Select Case s
        Case "Tip OK; stack not checked": RuleStackShort = "Tip OK"
        Case "tip OK, stack ?": RuleStackShort = "Tip OK, stack ?"
        Case "tip OK, stack OK": RuleStackShort = "Tip OK, stack OK"
        Case "Do not stack": RuleStackShort = "Tip OK, do not stack"
        Case "needs attention"
            If InStr(1, gRuleStackDet, "tip-over ratio", vbTextCompare) > 0 And InStr(1, gRuleStackDet, " OK (max", vbTextCompare) = 0 Then
                If Left$(gWeightLine, 14) = "weight unknown" Or InStr(1, gRuleStackDet, "Do not stack flag", vbTextCompare) > 0 Then
                    RuleStackShort = "Tip needs attention"
                Else
                    RuleStackShort = "Tip/stack needs attention"
                End If
            Else
                RuleStackShort = "Stack needs attention"
            End If
        Case Else: RuleStackShort = s
    End Select
End Function

Public Function DesignRulesHoverDetail() As String
    Dim s As String
    RestoreRuleGlobals
    s = "Rule 1 cleats: " & gRuleCleatsStat & IIf(Len(gRuleCleatsDet) > 0, " - " & gRuleCleatsDet, "")
    s = s & vbCrLf & "Rule 2 fork: " & gRuleForkStat & IIf(Len(gRuleForkDet) > 0, " - " & gRuleForkDet, "")
    s = s & vbCrLf & "Rule 3 stack/tip: " & gRuleStackStat & IIf(Len(gRuleStackDet) > 0, " - " & gRuleStackDet, "")
    RestoreCutRuleGlobals
    If Len(gRuleCutsStat) > 0 Then s = s & vbCrLf & "Rule 4 cuts: " & gRuleCutsStat & IIf(Len(gRuleCutsDet) > 0, " - " & gRuleCutsDet, "")
    s = s & vbCrLf & gWeightLine
    DesignRulesHoverDetail = s
End Function

Public Function DesignRulesNeedsAttention() As Boolean
    RestoreRuleGlobals
    DesignRulesNeedsAttention = (InStr(1, gRuleForkStat, "needs attention", vbTextCompare) > 0) Or _
        (InStr(1, gRuleStackStat, "needs attention", vbTextCompare) > 0)
End Function

' ---------------------------------------------------------------- workbook setup

Public Sub ApplyRevZDesignRules()
    Dim wb As Workbook, ws As Worksheet
    Dim specs As Variant, i As Long, r As Long, wasProt As Boolean
    Dim c As Range, wt As Range
    Set wb = ThisWorkbook
    ApplyRevXTextFit
    On Error Resume Next
    Set ws = wb.Worksheets("Designer Calculator")
    wasProt = ws.ProtectContents
    ws.Unprotect Password:=""
    EnsureRevWStyles ws

    If Application.WorksheetFunction.CountA(ws.Range("AD83:AI97")) > 0 Then
        If Len(Trim$(CStr(ws.Range("AD83").Value & ""))) = 0 Then ws.Range("AD83:AI97").ClearContents
    End If

    RuleBand ws, "AD83:AI83", "DESIGN RULES (Rev Z) - editable thresholds; ""shop default - confirm"" = not from a published source"
    specs = Array( _
        Array("PanelSpanMax", "Rule 1: max OSB/plywood span (in) across the sheet's strong axis; walls add verticals OR rails only where a bay's short side is over it; blank = rule off", 24, _
            "shop default - confirm (Peter's start value; 7/16 OSB sheathing is commonly stamped 24/16 for roof/floor supports - check the stamp)"), _
        Array("ForkTineW", "Rule 2: typical fork tine width (in)", 6, "shop default - confirm (measure your forklift)"), _
        Array("ForkTineClear", "Rule 2: total side clearance a tine needs in an opening (in)", 1, "shop default - confirm"), _
        Array("ForkSpreadMax", "Rule 2: max fork spread, outside to outside (in)", 42, "shop default - confirm (measure your forklift)"), _
        Array("FourWayOver", "Rule 2: recommend 4-way entry when outside length or width is over (in)", 72, "shop default - confirm"), _
        Array("TipRatioMax", "Rule 3: warn when outside height / narrow outside base is over", 1.5, "shop default - confirm (common crating practice)"), _
        Array("LidFb", "Rule 3: allowable bending stress of lid cleat / joist lumber (psi)", 875, "shop default - confirm (use the design value for your species and grade)"), _
        Array("LumberPcf", "Rule 3: lumber density for crate tare weight (lb/ft3)", 35, "shop default - confirm"), _
        Array("SheathPsf", "Rule 3: sheathing weight for crate tare (lb/ft2, 7/16 OSB)", 1.4, "shop default - confirm"), _
        Array("DoNotStack", "Rule 3: Do not stack (Yes / blank)", "", "job flag - prints on the status line and traveler"))
    r = RULE_FIRST
    For i = LBound(specs) To UBound(specs)
        RuleInputRow ws, r, CStr(specs(i)(0)), CStr(specs(i)(1)), specs(i)(2), CStr(specs(i)(3))
        r = r + 1
    Next i
    RuleBand ws, "AD" & RULE_RESULT_HDR & ":AI" & RULE_RESULT_HDR, "Results (from Generate)"
    RuleResultRow ws, RULE_RESULT_FIRST, "RuleCleats", "Rule 1 cleats"
    RuleResultRow ws, RULE_RESULT_FIRST + 1, "RuleFork", "Rule 2 fork"
    RuleResultRow ws, RULE_RESULT_FIRST + 2, "RuleStack", "Rule 3 stack/tip"

    Set c = ShopCell("ForkHMin")
    If Not c Is Nothing Then
        If Len(Trim$(CStr(c.Value & ""))) = 0 Then c.Value = 3
        SetRangeNote c, "shop default - confirm (3 in actual clear)"
        ws.Range("AD36").Value = "fork_h_min: least fork opening height (in)"
    End If

    On Error Resume Next
    Set wt = wb.Names("JobWeight").RefersToRange
    If LayoutRevAtLeastAA() Then
        ws.Range("AD7").Value = "Product weight (lb or class, optional)"
    Else
        ws.Range("AE6").Value = "Product weight (lb or class, optional)"
    End If
    If Not wt Is Nothing Then
        wt.Validation.Delete
        wt.Validation.Add Type:=3, AlertStyle:=2, Formula1:="under 500 lb,500-1,500 lb,over 1,500 lb"
        wt.Validation.IgnoreBlank = True
        wt.Validation.InCellDropdown = True
        wt.Validation.ShowError = False
        SetRangeNote wt, "Enter a number (lb) or pick a weight class. Blank = house style assumed for stack check."
    End If
    On Error GoTo 0

    If wasProt Then ws.Protect Password:="", DrawingObjects:=False, Contents:=True, Scenarios:=True
    On Error GoTo 0
End Sub

Public Sub RuleBand(ByVal ws As Worksheet, ByVal addr As String, ByVal txt As String)
    Dim r As Range
    Set r = ws.Range(addr)
    r.Merge
    r.Value = txt
    r.Interior.Color = HEAD_FILL
    r.Font.Color = WHITE
    r.Font.Bold = True
    r.Font.Size = 9
    r.WrapText = True
    r.VerticalAlignment = xlTop
End Sub

Public Sub RuleInputRow(ByVal ws As Worksheet, ByVal rowNum As Long, ByVal nm As String, ByVal lbl As String, _
    ByVal defVal As Variant, ByVal basis As String)
    Dim cLbl As Range, cVal As Range, cBas As Range
    Set cLbl = ws.Range("AD" & rowNum)
    Set cVal = ws.Range("AH" & rowNum)
    Set cBas = ws.Range("AI" & rowNum)
    cLbl.Value = lbl
    cLbl.Font.Size = 9
    ' one readable line: label spans AD:AG and shrinks to fit (wrapped text in a single-height row showed only the first words)
    ws.Range("AD" & rowNum & ":AG" & rowNum).Merge
    cLbl.WrapText = False
    cLbl.ShrinkToFit = True
    cLbl.VerticalAlignment = xlTop
    cVal.Interior.Color = INPUT_FILL
    cVal.Font.Size = 11
    cVal.Locked = False
    If IsNumeric(defVal) And defVal <> "" Then
        If Len(Trim$(CStr(cVal.Value & ""))) = 0 Then cVal.Value = defVal
    End If
    If StrComp(nm, "DoNotStack", vbTextCompare) = 0 Then
        cVal.Validation.Delete
        cVal.Validation.Add Type:=3, AlertStyle:=1, Formula1:="Yes,"
        cVal.Validation.IgnoreBlank = True
    End If
    cBas.Value = basis
    cBas.Font.Size = 8
    cBas.Font.Color = SLATE
    cBas.WrapText = False  ' basis overflows to the right (AJ onward is empty)
    cBas.ShrinkToFit = False
    cBas.VerticalAlignment = xlTop
    SetRangeNote cVal, basis
    On Error Resume Next
    ThisWorkbook.Names(nm).Delete
    ThisWorkbook.Names.Add Name:=nm, RefersTo:="='" & ws.Name & "'!$AH$" & rowNum
    On Error GoTo 0
End Sub

Public Sub RuleResultRow(ByVal ws As Worksheet, ByVal rowNum As Long, ByVal nm As String, ByVal lbl As String)
    ws.Range("AD" & rowNum).Value = lbl
    ws.Range("AD" & rowNum).Font.Size = 9
    ws.Range("AD" & rowNum).Font.Color = SLATE
    With ws.Range("AH" & rowNum)
        .ClearContents
        .Interior.Color = RESULT_FILL
        .Font.Color = SLATE
        .Font.Size = 9
        .Locked = True
    End With
    On Error Resume Next
    ThisWorkbook.Names(nm).Delete
    ThisWorkbook.Names.Add Name:=nm, RefersTo:="='" & ws.Name & "'!$AH$" & rowNum
    On Error GoTo 0
End Sub
