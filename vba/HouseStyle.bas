Option Explicit

' House-style crate (pack 5, Peter's reference crate: reference\crate_style_spec.md and
' reference\crate_pack5_house_style_rules.md), sized from the clear inside l (long plan) x w (short plan) x h.
' Placement axes: X = l, Y = w, Z = up; origin = outside corner at the floor.
' Base: skids across W on the floor (end skids flush with the ends), stringers along L on the skids (outer
' two flush with the inside face of the side sheathing), deck across W on the stringers between the side
' sheathing. Side walls run the full OD_L and wrap the end walls; end walls sit on the stringers between the
' side sheathing. Wall frames are OUTSIDE the sheathing (rails run through, verticals butt between them).
' The lid sheet caps the walls with cleats on top.
' Pack 7: the member sizes come from the CONSTRUCTION OPTIONS (CrateOptions.LoadOptions); every option at its
' default gives the pack 5 house style exactly (2x6 plies, flat 2x6 stringers and deck, flat 2x4 frames).

Public Const HOUSE_NAMES As String = "SkidBuild,ForkHMin,ForkGapMin,PSkidMax,SStrMax,SVertMax,HRailMax,SLidMax," & _
    "SLidShortMax,DeckGapMin,DeckGapMax,DeckFit,DiagBracing,StackLid,LidJoistMaxSp,TierWA,TierWB,TierWC,TierTB,TierTC," & _
    "FastType,FastSpacing,SpeciesGrade,NotchWidth,NotchDepth"
Private Const EPS As Double = 0.000000001
Private Const MIN_BLOCK As Double = 3.5          ' 4-way: least end / middle skid block between the openings
Private Const MIN_ABOVE_NOTCH As Double = 2#     ' 4-way: least solid skid left above a notch
Private Const TIER_B_SKID As Double = 3.5        ' tier B: skid height, or solid skid width
Private Const MAX_UNBRACED_STR As Double = 5.5   ' taller on-edge stringers under a plywood deck get a warning
Public Const RUNNER_PROF As String = "1x4"       ' Rev AB optional runners under the skids (actual 0.75 x 3.5)
Public Const RUNNER_T As Double = 0.75
Public Const RUNNER_W As Double = 3.5
Private mCutQ As Double                          ' Rev AB: member / panel cuts floored to this (0 = off)

Public Type CrateGeom
    palletOnly As Boolean
    swapped As Boolean
    prodL As Double
    prodW As Double
    prodH As Double
    gap As Double
    topGap As Double
    botGap As Double
    l As Double
    w As Double
    h As Double
    hasWalls As Boolean
    hasLid As Boolean
    wallMat As String
    lidMat As String
    ts As Double
    tl As Double
    bo As Double
    ODL As Double
    ODW As Double
    ODH As Double
    skidBuild As String
    skidProf As String
    skidSolid As Boolean
    nPly As Long
    plyT As Double
    sF As Double
    hSkid As Double
    strProf As String
    strOnEdge As Boolean
    stF As Double
    tStr As Double
    deckOpt As String
    deckPly As Boolean
    deckProf As String
    deckMat As String
    dF As Double
    tDeck As Double
    frameOpt As String
    frameProf As String
    tFrame As Double
    mF As Double
    seamProf As String
    seamF As Double
    seamDouble As Boolean
    lidProf As String
    mL As Double
    tCleat As Double
    lidSeamProf As String
    lidSeamF As Double
    tJoist As Double
    fourWay As Boolean
    notchW As Double
    notchD As Double
    openC(1 To 2) As Double
    openD As Double
    forkText As String
    zDeck As Double
    zClearTop As Double
    zWallTop As Double
    Hside As Double
    Hend As Double
    joistD As Double
    pSkid As Double
    sStr As Double
    sVert As Double
    hRail As Double
    sLid As Double
    sLidShort As Double
    gMin As Double
    gMax As Double
    gMaxSet As Boolean
    deckFit As Double
    forkHMin As Double
    forkHSet As Boolean
    forkGapMin As Double
    forkGapSet As Boolean
    diag As Boolean
    diagForced As Boolean
    stack As Boolean
    joistSp As Double
    joistSpSet As Boolean
    weight As Double
    weightSet As Boolean
    tier As String
    nSkid As Long
    forkGap As Double
    skidX(1 To 60) As Double
    nStr As Long
    strY(1 To 60) As Double
    nDeck As Long
    deckGap As Double
    deckX(1 To 200) As Double
    deckY0 As Double
    deckLen As Double
    hasFiller As Boolean
    fillerW As Double
    fillerX As Double
    deckPieces As Long
    deckOver As Boolean
    nBlk As Long
    blkX(1 To 20) As Double
    nVS As Long
    vsX(1 To 60) As Double
    vsF(1 To 60) As Double
    vsS(1 To 60) As Boolean
    nRS As Long
    rsZ(1 To 60) As Double
    rsF(1 To 60) As Double
    rsS(1 To 60) As Boolean
    nVE As Long
    veY(1 To 60) As Double
    veF(1 To 60) As Double
    veS(1 To 60) As Boolean
    nRE As Long
    reZ(1 To 60) As Double
    reF(1 To 60) As Double
    reS(1 To 60) As Boolean
    nLL As Long
    llY(1 To 60) As Double
    llF(1 To 60) As Double
    llS(1 To 60) As Boolean
    nLX As Long
    lxX(1 To 60) As Double
    lxF(1 To 60) As Double
    lxS(1 To 60) As Boolean
    nJ As Long
    jX(1 To 60) As Double
    wallSL As Double
    wallSS As Double
    lidSL As Double
    lidSS As Double
    sideOver As Boolean
    endOver As Boolean
    lidOver As Boolean
    warn As String
    note As String
    fail As String
    runners As Boolean
    runnerMid As Double
    nRun As Long
    runY(1 To 3) As Double
    cutQ As Double
    cutMin As Double
    lsOn As Boolean        ' Rev AD: load sizing chose the base members
    lsNSkid As Long
    lsNStr As Long
    lsNDeck As Long
    lsMargin As Double     ' strength margin of the chosen base (0 = not evaluated)
    lsGov As String
    snapCut As Double      ' Rev AD: deck boards shortened by this (in)
End Type

' Members (one row per physical piece before splicing) and sheathing panel pieces of the current crate.
Public gMemN As Long
Public gMemKey(1 To 1500) As String
Public gMemGroup(1 To 1500) As String
Public gMemDesc(1 To 1500) As String
Public gMemProf(1 To 1500) As String
Public gMemCut(1 To 1500) As Double
Public gMemX1(1 To 1500) As Double
Public gMemY1(1 To 1500) As Double
Public gMemZ1(1 To 1500) As Double
Public gMemX2(1 To 1500) As Double
Public gMemY2(1 To 1500) As Double
Public gMemZ2(1 To 1500) As Double
Public gMemFace(1 To 1500) As Double
Public gMemThick(1 To 1500) As Double
Public gMemAxis(1 To 1500) As String
Public gMemMode(1 To 1500) As String
Public gMemScabs(1 To 1500) As Long
Public gMemLift(1 To 1500) As Double
Public gMemSup(1 To 1500) As String

Public gPnlN As Long
Public gPnlGroup(1 To 200) As String
Public gPnlDesc(1 To 200) As String
Public gPnlMat(1 To 200) As String
Public gPnlW(1 To 200) As Double
Public gPnlH(1 To 200) As Double
Public gPnlX1(1 To 200) As Double
Public gPnlY1(1 To 200) As Double
Public gPnlZ1(1 To 200) As Double
Public gPnlX2(1 To 200) As Double
Public gPnlY2(1 To 200) As Double
Public gPnlZ2(1 To 200) As Double
Public gPnlT(1 To 200) As Double
Public gPnlAxis(1 To 200) As String
Public gPnlNote(1 To 200) As String

' 4-way notches cut from the underside of solid skids (lumber-style box: centre line along Y at x, z;
' face across X, thickness = notch depth on Z). SWExport writes them as Notch rows.
Public gNotchN As Long
Public gNotchX(1 To 120) As Double
Public gNotchY1(1 To 120) As Double
Public gNotchY2(1 To 120) As Double
Public gNotchZ(1 To 120) As Double
Public gNotchFace(1 To 120) As Double
Public gNotchThick(1 To 120) As Double
Public gNotchProf(1 To 120) As String

' Panel piece boundaries (seams) of the side, end and lid sheathing and the plywood deck: U = along the
' panel's long axis (X for side, lid and deck, Y for end), V = the other in-plane axis (Z for walls, Y for
' the lid and deck).
Private gSideU() As Double, gSideV() As Double, gSideNU As Long, gSideNV As Long
Private mPanelOrientOk As Boolean   ' Rev AC: last PlanPanel honoured the requested sheet direction
Private gEndU() As Double, gEndV() As Double, gEndNU As Long, gEndNV As Long
Private gLidU() As Double, gLidV() As Double, gLidNU As Long, gLidNV As Long
Private gDeckU() As Double, gDeckV() As Double, gDeckNU As Long, gDeckNV As Long

' ---------------------------------------------------------------- small helpers

Public Function CeilT(ByVal x As Double) As Long
    CeilT = -Int(-(x - EPS))
End Function

Public Function FloorT(ByVal x As Double) As Long
    FloorT = Int(x + EPS)
End Function

' Evenly spaced members of face m over span so the clear run between members is <= s.
Public Function NEven(ByVal span As Double, ByVal s As Double, ByVal m As Double) As Long
    NEven = CeilT((span + s) / (s + m))
    If NEven < 2 Then NEven = 2
End Function

Public Sub AddWarn(ByRef g As CrateGeom, ByVal msg As String)
    If Len(g.warn) > 0 Then g.warn = g.warn & " | "
    g.warn = g.warn & msg
End Sub

Public Sub AddNote(ByRef g As CrateGeom, ByVal msg As String)
    If Len(g.note) > 0 Then g.note = g.note & " | "
    g.note = g.note & msg
End Sub

Private Sub AddFail(ByRef g As CrateGeom, ByVal msg As String)
    If Len(g.fail) > 0 Then g.fail = g.fail & " | "
    g.fail = g.fail & msg
End Sub

Private Function YesText(ByVal s As String) As Boolean
    s = UCase$(Trim$(s))
    YesText = (s = "YES" Or s = "Y" Or s = "TRUE" Or s = "ON" Or s = "1")
End Function

' Whole numbers with one decimal ("3.0"), otherwise NumTxt.
Private Function Num1(ByVal v As Double) As String
    If Abs(v - Round(v, 0)) < EPS Then Num1 = Format(v, "0.0") Else Num1 = NumTxt(v)
End Function

' "2-ply 2x6" / "3-ply 2x6" / "4x6 flat" from any reasonable spelling; "" if not recognised.
Public Function NormSkidBuild(ByVal s As String) As String
    Dim u As String
    u = LCase$(Replace(Replace(Trim$(s), " ", ""), ChrW(215), "x"))
    If Len(u) = 0 Then Exit Function
    If InStr(u, "4x6") > 0 Then
        NormSkidBuild = "4x6 flat"
    ElseIf Left$(u, 1) = "3" Then
        NormSkidBuild = "3-ply 2x6"
    ElseIf Left$(u, 1) = "2" Then
        NormSkidBuild = "2-ply 2x6"
    End If
End Function

' Largest active stock sheet of a material (long x short); 96 x 48 when the material is not stocked.
' PLY aliases resolve to the priced Plywood row when that row exists.
Public Function SheetSize(ByVal mat As String, ByRef sl As Double, ByRef ss As Double) As Boolean
    Dim st As Worksheet, want As String
    sl = 96: ss = 48
    On Error Resume Next
    Set st = ThisWorkbook.Worksheets("Stock Sheets")
    On Error GoTo 0
    If st Is Nothing Then Exit Function
    want = CanonicalSheet(mat)
    If SheetSizeScan(st, want, True, sl, ss) Then SheetSize = True: Exit Function
    SheetSize = SheetSizeScan(st, want, False, sl, ss)
End Function

Private Function SheetSizeScan(ByVal st As Worksheet, ByVal want As String, ByVal exactOnly As Boolean, _
    ByRef sl As Double, ByRef ss As Double) As Boolean
    Dim r As Long, a As Double, b As Double, best As Double, raw As String
    For r = 5 To 54
        raw = Trim$(CStr(st.Cells(r, 1).Value & ""))
        If UCase$(Trim$(CStr(st.Cells(r, 4).Value & ""))) <> "YES" Then GoTo NextRow
        If exactOnly Then
            If StrComp(raw, want, vbTextCompare) <> 0 Then GoTo NextRow
        ElseIf StrComp(CanonicalSheet(raw), want, vbTextCompare) <> 0 Then
            GoTo NextRow
        End If
        a = Val(st.Cells(r, 2).Value & ""): b = Val(st.Cells(r, 3).Value & "")
        If a * b > best Then
            best = a * b
            If a >= b Then sl = a: ss = b Else sl = b: ss = a
            SheetSizeScan = True
        End If
NextRow:
    Next r
End Function

' ---------------------------------------------------------------- INPUT cells

Private Sub LoadHouseInputs(ByRef g As CrateGeom)
    Dim wtCls As String
    LoadOptions g
    g.forkHSet = ShopNum("ForkHMin", g.forkHMin)
    If g.forkHMin <= 0 Then g.forkHSet = False
    g.forkGapSet = ShopNum("ForkGapMin", g.forkGapMin)
    If g.forkGapMin <= 0 Then g.forkGapSet = False
    ShopNum "PSkidMax", g.pSkid
    ShopNum "SStrMax", g.sStr
    ShopNum "SVertMax", g.sVert
    ShopNum "HRailMax", g.hRail
    ShopNum "SLidMax", g.sLid
    ShopNum "SLidShortMax", g.sLidShort
    ShopNum "DeckGapMin", g.gMin
    g.gMaxSet = ShopNum("DeckGapMax", g.gMax)
    If g.gMax <= 0 Then g.gMaxSet = False
    ShopNum "DeckFit", g.deckFit
    If g.deckFit < 0 Then g.deckFit = 0
    g.diag = YesText(ShopText("DiagBracing"))
    g.stack = YesText(ShopText("StackLid"))
    g.joistSpSet = ShopNum("LidJoistMaxSp", g.joistSp)
    If g.joistSp <= 0 Then g.joistSpSet = False
    g.weightSet = WeightInput(ShopText("JobWeight"), g.weight, wtCls)
    ' Rev AB manufacturability and runners (cells absent on older revs = off)
    g.runners = (OptionValue(g, "opt_Runners") = "Yes")
    If Not ShopNum("RunnerMidOver", g.runnerMid) Then g.runnerMid = 0
    If Not ShopNum("CutRound", g.cutQ) Then g.cutQ = 0
    If g.cutQ < 0.0625 - EPS Or g.cutQ > 2 + EPS Then g.cutQ = 0
    If Not ShopNum("CutMinLen", g.cutMin) Then g.cutMin = 0
End Sub

' ---------------------------------------------------------------- geometry

' Needs prodL/W/H, gap, topGap, botGap, palletOnly. Fills every position, the seams, the warnings (g.warn),
' notes (g.note) and hard failures (g.fail = DESIGN FAIL, nothing is built).
Public Sub ComputeHouseGeom(ByRef g As CrateGeom)
    Dim cL As Double, cW As Double, i As Long
    Dim panelSpan As Double, rule1Off As Boolean
    g.warn = "": g.note = "": g.fail = ""
    LoadHouseInputs g
    If g.pSkid <= 0 Or g.sStr <= 0 Or g.sVert <= 0 Or g.hRail <= 0 Or g.sLid <= 0 Or g.sLidShort <= 0 Or g.gMin < 0 Then
        AddFail g, "house-style span limits (HOUSE STYLE INPUTS) are missing or not positive"
        Exit Sub
    End If
    cL = g.prodL + 2# * g.gap
    cW = g.prodW + 2# * g.gap
    g.swapped = (cW > cL + EPS)
    If g.swapped Then g.l = cW: g.w = cL Else g.l = cL: g.w = cW
    If g.palletOnly Then g.h = 0 Else g.h = g.prodH + g.topGap + g.botGap
    g.hasWalls = (Len(g.wallMat) > 0) And Not g.palletOnly
    g.hasLid = (Len(g.lidMat) > 0) And Not g.palletOnly
    If g.hasWalls Then g.ts = SheathThick(g.wallMat) Else g.ts = 0
    If g.hasLid Then g.tl = SheathThick(g.lidMat) Else g.tl = 0
    If g.palletOnly Then g.bo = 0 Else g.bo = g.tFrame + g.ts
    If g.cutQ > 0 Then RoundClearToCuts g
    g.ODL = g.l + 2# * g.bo
    g.ODW = g.w + 2# * g.bo
    If LayoutRevAtLeastAD() Then LoadSizeChoose g
    g.zDeck = g.hSkid + g.tStr + g.tDeck
    g.zClearTop = g.zDeck + g.h
    g.joistD = 0
    If g.stack And g.hasLid Then g.joistD = LumW(JOIST_PROF)
    If g.palletOnly Then
        g.zWallTop = g.zDeck
        g.ODH = g.zDeck
    Else
        g.zWallTop = g.zClearTop + g.joistD
        g.ODH = g.zWallTop
        If g.hasLid Then g.ODH = g.ODH + g.tl + g.tCleat
    End If
    g.Hside = g.zWallTop - g.hSkid
    g.Hend = g.zWallTop - g.hSkid - g.tStr
    If g.runners Then g.ODH = g.ODH + RUNNER_T
    g.diagForced = (Not g.palletOnly And Not g.hasWalls)

    If g.swapped Then AddNote g, "Clear width " & NumTxt(cW) & " is more than clear length " & NumTxt(cL) & _
        ": built with the long side along X (stringers along the long side, skids across the short side)"
    If g.w < 3# * g.stF - EPS Then AddFail g, "clear short side " & NumTxt(g.w) & " in is below " & NumTxt(3# * g.stF) & _
        " in: three " & g.strProf & " stringers do not fit"
    If g.ODL < 3# * g.sF - EPS Then AddFail g, "outside length " & NumTxt(g.ODL) & " in is below " & NumTxt(3# * g.sF) & _
        " in: three " & g.skidProf & " skids do not fit"
    If Not g.palletOnly And g.Hend < 2# * g.mF + 1 - EPS Then AddFail g, "clear height " & NumTxt(g.h) & _
        " in is too low for the wall frame (end wall " & NumTxt(g.Hend) & " in tall, needs " & NumTxt(2# * g.mF + 1) & _
        " in for two " & g.frameProf & " rails and a vertical)"
    If g.fourWay Then
        If g.ODW < 2# * g.notchW + 3# * MIN_BLOCK - EPS Then AddFail g, "crate too narrow for 4-way notches: outside width " & _
            NumTxt(g.ODW) & " in is below 2 x NotchWidth " & NumTxt(g.notchW) & " + 3 x " & NumTxt(MIN_BLOCK) & " = " & _
            NumTxt(2# * g.notchW + 3# * MIN_BLOCK) & " in - use 2-way fork entry (" & ShopCellAddr("opt_ForkEntry") & ")"
        If g.skidSolid And g.notchD >= g.hSkid - EPS Then AddFail g, "4-way NotchDepth " & NumTxt(g.notchD) & " in (" & _
            ShopCellAddr("NotchDepth") & ") cuts through the " & NumTxt(g.hSkid) & " in " & g.skidBuild & " skid"
    End If
    If Len(g.fail) > 0 Then Exit Sub

    ApplyPanelSpanCap g, panelSpan, rule1Off

    g.nSkid = CeilT((g.ODL - g.sF) / g.pSkid) + 1
    If g.nSkid < 3 Then g.nSkid = 3
    g.nStr = CeilT((g.w - g.stF) / g.sStr) + 1
    If g.nStr < 3 Then g.nStr = 3
    If g.deckPly Then g.nDeck = 0 Else g.nDeck = FloorT((g.l + g.gMin) / (g.dF + g.gMin))
    If g.lsOn Then LoadSizeApplyCounts g
    If Not g.palletOnly Then
        g.nVS = NEven(g.ODL, g.sVert, g.mF): g.nRS = NEven(g.Hside, g.hRail, g.mF)
        g.nVE = NEven(g.w, g.sVert, g.mF): g.nRE = NEven(g.Hend, g.hRail, g.mF)
        ApplyWallSpanRule g, panelSpan, rule1Off  ' Rev AC: rule 1 adds verticals OR rails per wall, only where needed
    End If
    If g.hasLid Then g.nLL = NEven(g.ODW, g.sLidShort, g.mL): g.nLX = NEven(g.ODL, g.sLid, g.mL)
    If g.nSkid > 60 Or g.nStr > 60 Or g.nDeck > 199 Or g.nVS > 60 Or g.nRS > 60 Or g.nVE > 60 Or g.nRE > 60 Or _
       g.nLL > 60 Or g.nLX > 60 Then
        AddFail g, "crate needs more members than the generator holds (skids " & g.nSkid & ", stringers " & g.nStr & _
            ", deck " & g.nDeck & ", verticals " & g.nVS & ") - check the span limits"
        Exit Sub
    End If
    If Not g.deckPly And g.nDeck < 2 Then AddFail g, "clear length " & NumTxt(g.l) & " in holds fewer than 2 deck boards": Exit Sub

    ' Base
    g.forkGap = (g.ODL - g.nSkid * g.sF) / (g.nSkid - 1)
    For i = 1 To g.nSkid
        g.skidX(i) = (i - 1) * (g.sF + g.forkGap)
    Next i
    For i = 1 To g.nStr
        g.strY(i) = g.bo + (i - 1) * (g.w - g.stF) / (g.nStr - 1)
    Next i
    If g.deckPly Then
        g.deckGap = 0
    Else
        g.deckGap = (g.l - g.nDeck * g.dF) / (g.nDeck - 1)
        For i = 1 To g.nDeck
            g.deckX(i) = g.bo + (i - 1) * (g.dF + g.deckGap)
        Next i
    End If
    If g.palletOnly Then
        g.deckY0 = 0: g.deckLen = g.w
    Else
        g.deckY0 = g.bo + g.deckFit / 2#: g.deckLen = g.w - g.deckFit
    End If
    If LayoutRevAtLeastAD() And Not g.deckPly Then SnapDeckLength g
    If g.deckPly Then PlanDeckPly g Else PlanDeckFiller g
    If g.fourWay Then
        g.openC(1) = g.ODW / 4#: g.openC(2) = 3# * g.ODW / 4#
        If g.skidSolid Then g.openD = g.notchD Else g.openD = g.plyT
    End If

    ' Wall frames (sheathed or open)
    If Not g.palletOnly Then
        For i = 1 To g.nVS
            g.vsX(i) = (i - 1) * (g.ODL - g.mF) / (g.nVS - 1): g.vsF(i) = g.mF: g.vsS(i) = False
        Next i
        For i = 1 To g.nRS
            g.rsZ(i) = g.hSkid + (i - 1) * (g.Hside - g.mF) / (g.nRS - 1): g.rsF(i) = g.mF: g.rsS(i) = False
        Next i
        For i = 1 To g.nVE
            g.veY(i) = g.bo + (i - 1) * (g.w - g.mF) / (g.nVE - 1): g.veF(i) = g.mF: g.veS(i) = False
        Next i
        For i = 1 To g.nRE
            g.reZ(i) = g.hSkid + g.tStr + (i - 1) * (g.Hend - g.mF) / (g.nRE - 1): g.reF(i) = g.mF: g.reS(i) = False
        Next i
    End If
    If g.hasLid Then
        For i = 1 To g.nLL
            g.llY(i) = (i - 1) * (g.ODW - g.mL) / (g.nLL - 1): g.llF(i) = g.mL: g.llS(i) = False
        Next i
        For i = 1 To g.nLX
            g.lxX(i) = (i - 1) * (g.ODL - g.mL) / (g.nLX - 1): g.lxF(i) = g.mL: g.lxS(i) = False
        Next i
        PlanLidJoists g
    ElseIf g.stack And Not g.palletOnly Then
        AddNote g, "Stackable lid is on but the lid material is (none): no lid joists"
    End If
    PlanAllSeams g
    If g.runners Then PlanRunners g
    CheckForkAndTier g
    EvaluateRule1 g, panelSpan, rule1Off
End Sub

' Deck gap above DeckGapMax: every gap is g_min except the middle one, which takes one ripped filler board.
Private Sub PlanDeckFiller(ByRef g As CrateGeom)
    Dim k As Long, i As Long, bigGap As Double
    g.hasFiller = False: g.fillerW = 0
    If Not g.gMaxSet Then Exit Sub
    If g.deckGap <= g.gMax + EPS Then Exit Sub
    k = g.nDeck \ 2
    bigGap = g.l - g.nDeck * g.dF - (g.nDeck - 2) * g.gMin
    If bigGap - 2# * g.gMin < 0.25 - EPS Then
        AddWarn g, "Deck gap " & NumTxt(g.deckGap) & " in is over the maximum deck gap " & NumTxt(g.gMax) & " in, but a filler would be under 1/4 in wide - no filler board"
        Exit Sub
    End If
    For i = 1 To g.nDeck
        If i <= k Then
            g.deckX(i) = g.bo + (i - 1) * (g.dF + g.gMin)
        Else
            g.deckX(i) = g.bo + g.l - (g.nDeck - i + 1) * g.dF - (g.nDeck - i) * g.gMin
        End If
    Next i
    g.hasFiller = True
    g.fillerW = Round(bigGap - 2# * g.gMin, 4)
    g.fillerX = g.deckX(k) + g.dF + g.gMin
    g.deckGap = g.gMin
    AddNote g, "Deck gap would be " & NumTxt((g.l - g.nDeck * g.dF) / (g.nDeck - 1)) & " in (over the maximum deck gap " & NumTxt(g.gMax) & _
        "): gaps set to the minimum deck gap " & NumTxt(g.gMin) & " with one " & g.deckProf & " ripped to " & NumTxt(g.fillerW) & " in at mid-length"
End Sub

' Solid plywood deck over l x deck length, fewest pieces from the stock sheet: a seam along X lands on a
' stringer centre line; a seam across the stringers (constant X) gets blocking between the stringers.
Private Sub PlanDeckPly(ByRef g As CrateGeom)
    Dim sl As Double, ss As Double, cb() As Double, ncb As Long, i As Long, k As Long
    Dim t1() As Double, t2() As Double, m1 As Long, m2 As Long, n1 As Long, n2 As Long, ok1 As Boolean, ok2 As Boolean
    Dim a As Double, n As Long, m As Long, useFirst As Boolean, y1 As Double
    g.hasFiller = False: g.fillerW = 0: g.nBlk = 0: g.deckOver = False
    ReDim gDeckU(0 To 21): ReDim gDeckV(0 To 21)
    y1 = g.deckY0 + g.deckLen
    gDeckNU = 1: gDeckNV = 1
    gDeckU(0) = g.bo: gDeckU(1) = g.bo + g.l: gDeckV(0) = g.deckY0: gDeckV(1) = y1
    If Not SheetSize(g.deckMat, sl, ss) Then AddNote g, "No active " & g.deckMat & " sheet on Stock Sheets: deck checked against 96 x 48"
    ReDim cb(1 To 60): ReDim t1(1 To 20): ReDim t2(1 To 20)
    For i = 1 To g.nStr: ncb = ncb + 1: cb(ncb) = g.strY(i) + g.stF / 2#: Next i
    n1 = CeilT(g.l / sl): ok1 = (n1 <= 20) And PlanSeams(g.deckY0, y1, ss, cb, ncb, t1, m1)
    n2 = CeilT(g.l / ss): ok2 = (n2 <= 20) And PlanSeams(g.deckY0, y1, sl, cb, ncb, t2, m2)
    If Not ok1 And Not ok2 Then
        g.deckOver = True: g.deckPieces = 1
        AddWarn g, "Plywood deck " & NumTxt(g.l) & " x " & NumTxt(g.deckLen) & ": no layout of the " & NumTxt(ss) & " x " & NumTxt(sl) & " " & _
            g.deckMat & " sheet puts its seams along X on a stringer centre line - seam unsupported: lower the max stringer spacing or use deck boards (deck flagged OVER STOCK SIZE)"
        Exit Sub
    End If
    If ok1 And ok2 Then useFirst = (n1 * (m1 + 1) <= n2 * (m2 + 1)) Else useFirst = ok1
    If useFirst Then
        a = sl: n = n1: m = m1
    Else
        a = ss: n = n2: m = m2
        For k = 1 To 20: t1(k) = t2(k): Next k
    End If
    gDeckNU = n: gDeckNV = m + 1
    For k = 1 To n - 1: gDeckU(k) = g.bo + k * a: Next k
    gDeckU(n) = g.bo + g.l
    For k = 1 To m: gDeckV(k) = t1(k): Next k
    gDeckV(m + 1) = y1
    For k = 1 To n - 1
        g.nBlk = g.nBlk + 1: g.blkX(g.nBlk) = gDeckU(k)
    Next k
    g.deckPieces = gDeckNU * gDeckNV
    If g.deckPieces > 1 Then AddNote g, "Plywood deck: " & g.deckPieces & " " & g.deckMat & " pieces" & _
        IIf(m > 0, ", seams along X on stringer centre lines", "") & _
        IIf(g.nBlk > 0, ", " & g.nBlk & " seam(s) across the stringers on " & g.strProf & " blocking between the stringers", "")
    If g.strOnEdge And g.deckPieces > 1 Then AddNote g, "Plywood deck seams bear on " & NumTxt(g.stF) & _
        " in on-edge " & g.strProf & " (half each side): consider a nailer"
End Sub

' Stackable lid: 2x4 joists on edge under the sheet across W, one at each end, intermediates at LidJoistMaxSp.
Private Sub PlanLidJoists(ByRef g As CrateGeom)
    Dim i As Long, span As Double
    g.nJ = 0
    If Not g.stack Then Exit Sub
    span = g.l - g.tJoist
    If g.joistSpSet Then
        g.nJ = CeilT(span / g.joistSp) + 1
        If g.nJ < 2 Then g.nJ = 2
        If g.nJ > 60 Then g.nJ = 60
    Else
        g.nJ = 2
        AddWarn g, "Stackable lid: joist spacing (" & ShopCellAddr("LidJoistMaxSp") & ") is blank - joists at the two ends only; enter the joist spacing"
    End If
    For i = 1 To g.nJ
        g.jX(i) = g.bo + (i - 1) * span / (g.nJ - 1)
    Next i
    AddNote g, "Stackable lid: " & g.nJ & " " & JOIST_PROF & " joists on edge under the sheet add " & NumTxt(g.joistD) & " in to the wall height"
End Sub

Private Sub CheckForkAndTier(ByRef g As CrateGeom)
    Dim wA As Double, wB As Double, wC As Double, tB As Double, tC As Double
    Dim hasA As Boolean, hasB As Boolean, hasC As Boolean, hasTB As Boolean, hasTC As Boolean, t As Double
    Dim eb As Double, mb As Double

    g.forkText = "Fork opening: " & NumTxt(g.forkGap) & " W " & ChrW(215) & " " & Num1(g.hSkid) & " H, long faces"
    If g.fourWay Then g.forkText = g.forkText & "; end openings 2 @ " & NumTxt(g.notchW) & " " & ChrW(215) & " " & Num1(g.openD)
    If g.forkGapSet Then
        If g.forkGap < g.forkGapMin - EPS Then
            AddFail g, "skids crowd fork entry: " & g.nSkid & " skids at max skid spacing " & NumTxt(g.pSkid) & " in leave " & _
                NumTxt(g.forkGap) & " in fork gaps, below the least gap between skids " & NumTxt(g.forkGapMin) & " in (" & _
                ShopCellAddr("ForkGapMin") & ") - no skid is dropped: raise max skid spacing, choose another skid, or engineer it"
        End If
    End If
    If g.nSkid > 3 Then AddNote g, g.nSkid - 1 & " fork gaps of " & NumTxt(g.forkGap) & _
        " in: for a balanced lift about the centre use a symmetric pair (gap k and gap " & g.nSkid & "-k)"
    EvaluateRule2 g
    If g.fourWay Then
        eb = g.openC(1) - g.notchW / 2#
        mb = g.openC(2) - g.openC(1) - g.notchW
        If eb < MIN_BLOCK - EPS Or mb < MIN_BLOCK - EPS Then AddWarn g, "4-way skid blocks: end blocks " & NumTxt(eb) & _
            " in, middle block " & NumTxt(mb) & " in - under " & NumTxt(MIN_BLOCK) & " in: narrow bearing, check NotchWidth (" & ShopCellAddr("NotchWidth") & ")"
        If g.skidSolid Then
            If g.hSkid - g.notchD < MIN_ABOVE_NOTCH - EPS Then AddWarn g, "4-way notches leave " & NumTxt(g.hSkid - g.notchD) & _
                " in of the " & g.skidBuild & " skid above each notch (under " & NumTxt(MIN_ABOVE_NOTCH) & _
                " in): choose a taller skid or a shallower NotchDepth (" & ShopCellAddr("NotchDepth") & ")"
            AddNote g, "4-way: each " & g.skidBuild & " skid notched 2 @ " & NumTxt(g.notchW) & " x " & NumTxt(g.notchD) & _
                " on its underside, centred at " & NumTxt(g.openC(1)) & " and " & NumTxt(g.openC(2)) & " in"
        Else
            AddNote g, "4-way: the bottom ply of each skid is cut into 3 pieces leaving 2 openings " & NumTxt(g.notchW) & " x " & _
                NumTxt(g.plyT) & " centred at " & NumTxt(g.openC(1)) & " and " & NumTxt(g.openC(2)) & " in (NotchDepth is for solid skids)"
        End If
    End If

    hasA = ShopNum("TierWA", wA): If wA <= 0 Then hasA = False
    hasB = ShopNum("TierWB", wB): If wB <= 0 Then hasB = False
    hasC = ShopNum("TierWC", wC): If wC <= 0 Then hasC = False
    hasTB = ShopNum("TierTB", tB): If tB <= 0 Then hasTB = False
    hasTC = ShopNum("TierTC", tC): If tC <= 0 Then hasTC = False
    t = g.ts
    If g.hasLid And (g.tl < t Or t = 0) Then t = g.tl
    If Not g.weightSet Then
        g.tier = "A"
    ElseIf Not hasA Then
        g.tier = "A (not checked)"
        If LayoutRevAtLeastZ() Then
            ' Rev Z+: weight is optional input for the design rules; blank tier limits are a setup gap, not a crate problem
            AddNote g, "Product weight " & NumTxt(g.weight) & " lb: tier limits (" & ShopCellAddr("TierWA") & _
                ") are blank - tier A (reference) construction assumed, tiers not checked"
        Else
            AddWarn g, "Product weight " & NumTxt(g.weight) & " lb is entered but the tier A max weight (" & ShopCellAddr("TierWA") & _
                ") is blank: tier A (reference) construction assumed, not checked - enter the tier limits"
        End If
    ElseIf g.weight <= wA + EPS Then
        g.tier = "A"
    Else
        AddWarn g, "Product weight " & NumTxt(g.weight) & " lb is over tier A max weight " & NumTxt(wA) & " lb (tier A, the reference construction)"
        If hasC And g.weight > wC + EPS Then
            g.tier = "over C"
            AddFail g, "product weight " & NumTxt(g.weight) & " lb is over tier C max weight " & NumTxt(wC) & " lb: exceeds house style, engineer it"
        ElseIf hasB And g.weight <= wB + EPS Then
            g.tier = "B"
            If Not (g.hSkid >= TIER_B_SKID - EPS Or (g.skidSolid And g.sF >= TIER_B_SKID - EPS)) Then AddWarn g, _
                "Tier B needs a skid at least " & NumTxt(TIER_B_SKID) & " in high or a solid skid at least " & NumTxt(TIER_B_SKID) & _
                " in wide (2x6 stacked flat x3, 4x4, 4x6, 6x6): change Skid (" & ShopCellAddr("opt_Skid") & ")"
            If Not hasTB Then
                AddWarn g, "Tier B sheathing thickness (" & ShopCellAddr("TierTB") & ") is blank - sheathing not checked"
            ElseIf (g.hasWalls And g.ts < tB - EPS) Or (g.hasLid And g.tl < tB - EPS) Then
                AddWarn g, "Tier B needs sheathing at least " & NumTxt(tB) & " in thick: choose a thicker wall / lid material (N4 / N5)"
            End If
            AddNote g, "Tier B: confirm a tighter max stringer spacing (" & ShopCellAddr("SStrMax") & ")"
        ElseIf hasC Then
            g.tier = "C"
            If g.skidProf <> "4x6" And g.skidProf <> "6x6" Then AddWarn g, "Tier C needs a 4x6 or 6x6 skid: change Skid (" & ShopCellAddr("opt_Skid") & ")"
            If Not g.strOnEdge And g.tStr < g.stF - EPS Then AddWarn g, "Tier C needs stringers on edge: set Stringer orientation (" & ShopCellAddr("opt_StrOrient") & ") to on edge"
            If Not hasTC Then
                AddWarn g, "Tier C sheathing thickness (" & ShopCellAddr("TierTC") & ") is blank - sheathing not checked"
            ElseIf (g.hasWalls And g.ts < tC - EPS) Or (g.hasLid And g.tl < tC - EPS) Then
                AddWarn g, "Tier C needs sheathing at least " & NumTxt(tC) & " in thick: choose a thicker wall / lid material (N4 / N5)"
            End If
        Else
            g.tier = "over A"
            AddWarn g, "Tier B / tier C max weights (" & ShopCellAddr("TierWB") & " / " & ShopCellAddr("TierWC") & _
                ") are blank: no heavier construction selected - enter the tier limits"
        End If
    End If
    If g.skidBuild = "2x6 on edge" Then AddWarn g, "2x6 on edge skids bear on " & NumTxt(g.sF) & _
        " in only: tipping risk - brace them or choose another skid (" & ShopCellAddr("opt_Skid") & ")"
    If g.strOnEdge And g.deckPly And g.tStr > MAX_UNBRACED_STR + EPS Then AddWarn g, "On-edge " & g.strProf & " stringers (" & _
        NumTxt(g.tStr) & " in tall) under a solid plywood deck are tall and unbraced: add blocking or choose flat stringers"
    If g.strOnEdge And Not g.palletOnly Then AddNote g, "End walls sit on the on-edge stringers: open gap " & NumTxt(g.tStr) & _
        " in high below each end wall between the stringers"
    If g.diagForced Then AddNote g, "Walls (N4) are (none): open " & g.frameProf & " frames with diagonals in every bay"
End Sub

Public Function ShopCellAddr(ByVal nm As String) As String
    Dim c As Range
    Set c = ShopCell(nm)
    If c Is Nothing Then ShopCellAddr = nm Else ShopCellAddr = c.Address(False, False)
End Function

' ---------------------------------------------------------------- panel seams (rules sec 3.3)

' Seams splitting [a0, a1] into pieces no longer than maxLen, each on a member centre c(1..nc) (ascending).
Private Function PlanSeams(ByVal a0 As Double, ByVal a1 As Double, ByVal maxLen As Double, ByRef c() As Double, _
    ByVal nc As Long, ByRef s() As Double, ByRef ns As Long) As Boolean
    Dim st As Double, best As Double, k As Long, found As Boolean
    ns = 0: st = a0
    Do While a1 - st > maxLen + 0.0001
        found = False
        For k = 1 To nc
            If c(k) > st + 0.0001 And c(k) - st <= maxLen + 0.0001 And c(k) < a1 - 0.0001 Then best = c(k): found = True
        Next k
        If Not found Or ns >= 20 Then Exit Function
        ns = ns + 1: s(ns) = best: st = best
    Loop
    PlanSeams = True
End Function

' Piece boundaries ua(0..na) x vb(0..nb) for panel [a0,a1] x [b0,b1] cut from sl x ss sheets, trying both
' sheet orientations and keeping the one with fewer pieces. False = no seam layout lands on members.
Private Function PlanPanel(ByVal a0 As Double, ByVal a1 As Double, ByVal b0 As Double, ByVal b1 As Double, _
    ByVal sl As Double, ByVal ss As Double, ByRef ca() As Double, ByVal nca As Long, ByRef cb() As Double, ByVal ncb As Long, _
    ByRef ua() As Double, ByRef na As Long, ByRef vb() As Double, ByRef nb As Long, Optional ByVal orient As String = "") As Boolean
    Dim s1() As Double, t1() As Double, s2() As Double, t2() As Double
    Dim n1 As Long, m1 As Long, n2 As Long, m2 As Long, ok1 As Boolean, ok2 As Boolean, k As Long, useFirst As Boolean
    ReDim s1(1 To 20): ReDim t1(1 To 20): ReDim s2(1 To 20): ReDim t2(1 To 20)
    ReDim ua(0 To 21): ReDim vb(0 To 21)
    mPanelOrientOk = True
    ok1 = PlanSeams(a0, a1, sl, ca, nca, s1, n1)
    If ok1 Then ok1 = PlanSeams(b0, b1, ss, cb, ncb, t1, m1)
    ok2 = PlanSeams(a0, a1, ss, ca, nca, s2, n2)
    If ok2 Then ok2 = PlanSeams(b0, b1, sl, cb, ncb, t2, m2)
    If Not ok1 And Not ok2 Then
        na = 1: nb = 1: ua(0) = a0: ua(1) = a1: vb(0) = b0: vb(1) = b1
        Exit Function
    End If
    If ok1 And ok2 Then useFirst = ((n1 + 1) * (m1 + 1) <= (n2 + 1) * (m2 + 1)) Else useFirst = ok1
    ' Rev AC: rule 1 relies on the sheet strong axis (long side) running "H" along a / "V" along b
    If orient = "H" And ok1 Then useFirst = True
    If orient = "V" And ok2 Then useFirst = False
    mPanelOrientOk = (orient = "" Or (orient = "H") = useFirst)
    If Not useFirst Then
        n1 = n2: m1 = m2
        For k = 1 To 20: s1(k) = s2(k): t1(k) = t2(k): Next k
    End If
    na = n1 + 1: nb = m1 + 1
    ua(0) = a0: ua(na) = a1: vb(0) = b0: vb(nb) = b1
    For k = 1 To n1: ua(k) = s1(k): Next k
    For k = 1 To m1: vb(k) = t1(k): Next k
    PlanPanel = True
End Function

Private Sub PlanAllSeams(ByRef g As CrateGeom)
    Dim ca() As Double, cb() As Double, nca As Long, ncb As Long, i As Long, k As Long, ok As Boolean
    Dim zs As String, j As Long, ew0 As Double, ew1 As Double
    g.sideOver = False: g.endOver = False: g.lidOver = False
    ReDim gSideU(0 To 1): ReDim gSideV(0 To 1): ReDim gEndU(0 To 1): ReDim gEndV(0 To 1): ReDim gLidU(0 To 1): ReDim gLidV(0 To 1)
    gSideNU = 0: gSideNV = 0: gEndNU = 0: gEndNV = 0: gLidNU = 0: gLidNV = 0
    If g.hasWalls Then
        If Not SheetSize(g.wallMat, g.wallSL, g.wallSS) Then AddNote g, "No active " & g.wallMat & _
            " sheet on Stock Sheets: wall panels checked against 96 x 48"
        ' Side walls: seams on interior verticals (X) / interior rails (Z)
        ReDim ca(1 To 60): ReDim cb(1 To 60): nca = 0: ncb = 0
        For i = 2 To g.nVS - 1: nca = nca + 1: ca(nca) = g.vsX(i) + g.vsF(i) / 2#: Next i
        For i = 2 To g.nRS - 1: ncb = ncb + 1: cb(ncb) = g.rsZ(i) + g.rsF(i) / 2#: Next i
        ok = PlanPanel(0, g.ODL, g.hSkid, g.zWallTop, g.wallSL, g.wallSS, ca, nca, cb, ncb, gSideU, gSideNU, gSideV, gSideNV, gWallOrientSide)
        If ok And Not mPanelOrientOk Then AddWarn g, "Rule 1: side wall sheets cannot be laid with the " & _
            IIf(gWallOrientSide = "H", "strong axis horizontal", "strong axis vertical") & " the span check assumed - check the wall bays"
        If Not ok Then
            g.sideOver = True
            AddWarn g, "Side wall panel " & NumTxt(g.Hside) & " x " & NumTxt(g.ODL) & " is larger than the " & NumTxt(g.wallSS) & " x " & _
                NumTxt(g.wallSL) & " " & g.wallMat & " sheet and no seam layout lands on the frame: lower max vertical stud spacing / max horizontal rail spacing (panel flagged OVER STOCK SIZE)"
        End If
        For k = 1 To gSideNU - 1
            For i = 2 To g.nVS - 1
                If Abs(g.vsX(i) + g.vsF(i) / 2# - gSideU(k)) < 0.000001 Then g.vsF(i) = g.seamF: g.vsX(i) = gSideU(k) - g.seamF / 2#: g.vsS(i) = True
            Next i
        Next k
        For k = 1 To gSideNV - 1
            For i = 2 To g.nRS - 1
                If Abs(g.rsZ(i) + g.rsF(i) / 2# - gSideV(k)) < 0.000001 Then g.rsF(i) = g.seamF: g.rsZ(i) = gSideV(k) - g.seamF / 2#: g.rsS(i) = True
            Next i
        Next k
        ' End walls: seams on interior end verticals (Y) / interior end rails (Z)
        nca = 0: ncb = 0
        For i = 2 To g.nVE - 1: nca = nca + 1: ca(nca) = g.veY(i) + g.veF(i) / 2#: Next i
        For i = 2 To g.nRE - 1: ncb = ncb + 1: cb(ncb) = g.reZ(i) + g.reF(i) / 2#: Next i
        ' Rev AB: the end panel is cut to the CutRound grid (centred), so plan its seams on that width
        ew0 = g.bo: ew1 = g.bo + g.w
        If g.cutQ > 0 Then ew0 = g.bo + (g.w - FloorQ(g.w, g.cutQ)) / 2#: ew1 = ew0 + FloorQ(g.w, g.cutQ)
        ok = PlanPanel(ew0, ew1, g.hSkid + g.tStr, g.zWallTop, g.wallSL, g.wallSS, ca, nca, cb, ncb, gEndU, gEndNU, gEndV, gEndNV, gWallOrientEnd)
        If ok And Not mPanelOrientOk Then AddWarn g, "Rule 1: end wall sheets cannot be laid with the " & _
            IIf(gWallOrientEnd = "H", "strong axis horizontal", "strong axis vertical") & " the span check assumed - check the wall bays"
        If Not ok Then
            g.endOver = True
            AddWarn g, "End wall panel " & NumTxt(g.w) & " x " & NumTxt(g.Hend) & " is larger than the " & NumTxt(g.wallSS) & " x " & _
                NumTxt(g.wallSL) & " " & g.wallMat & " sheet and no seam layout lands on the frame: lower max vertical stud spacing / max horizontal rail spacing (panel flagged OVER STOCK SIZE)"
        End If
        For k = 1 To gEndNU - 1
            For i = 2 To g.nVE - 1
                If Abs(g.veY(i) + g.veF(i) / 2# - gEndU(k)) < 0.000001 Then g.veF(i) = g.seamF: g.veY(i) = gEndU(k) - g.seamF / 2#: g.veS(i) = True
            Next i
        Next k
        For k = 1 To gEndNV - 1
            For i = 2 To g.nRE - 1
                If Abs(g.reZ(i) + g.reF(i) / 2# - gEndV(k)) < 0.000001 Then g.reF(i) = g.seamF: g.reZ(i) = gEndV(k) - g.seamF / 2#: g.reS(i) = True
            Next i
        Next k
        If g.cutQ > 0 Then
            MfgWall g, g.vsX, g.vsF, g.nVS, 0, g.ODL, 0, g.rsZ, g.rsF, g.nRS, g.hSkid, g.zWallTop, gSideU, gSideNU, gSideV, gSideNV, g.wallSL, g.wallSS, g.sideOver, "side wall"
            MfgWall g, g.veY, g.veF, g.nVE, g.bo, g.bo + g.w, ew0, g.reZ, g.reF, g.nRE, g.hSkid + g.tStr, g.zWallTop, gEndU, gEndNU, gEndV, gEndNV, g.wallSL, g.wallSS, g.endOver, "end wall"
        End If
        For k = 1 To gSideNV - 1
            For j = 1 To gEndNV - 1
                If Abs(gSideV(k) - gEndV(j)) < g.mF - EPS Then zs = zs & IIf(Len(zs) > 0, ", ", "") & NumTxt(gSideV(k)) & "/" & NumTxt(gEndV(j))
            Next j
        Next k
        If Len(zs) > 0 Then AddWarn g, "Side and end wall horizontal panel seams line up at the corners (z " & zs & _
            " in, closer than " & NumTxt(g.mF) & " in): rules say they must not - adjust max horizontal rail spacing"
    End If
    If g.hasLid Then
        If Not SheetSize(g.lidMat, g.lidSL, g.lidSS) Then AddNote g, "No active " & g.lidMat & _
            " sheet on Stock Sheets: lid panel checked against 96 x 48"
        ReDim ca(1 To 60): ReDim cb(1 To 60): nca = 0: ncb = 0
        For i = 2 To g.nLX - 1: nca = nca + 1: ca(nca) = g.lxX(i) + g.lxF(i) / 2#: Next i
        For i = 2 To g.nLL - 1: ncb = ncb + 1: cb(ncb) = g.llY(i) + g.llF(i) / 2#: Next i
        ok = PlanPanel(0, g.ODL, 0, g.ODW, g.lidSL, g.lidSS, ca, nca, cb, ncb, gLidU, gLidNU, gLidV, gLidNV)
        If Not ok Then
            g.lidOver = True
            AddWarn g, "Lid panel " & NumTxt(g.ODL) & " x " & NumTxt(g.ODW) & " is larger than the " & NumTxt(g.lidSS) & " x " & _
                NumTxt(g.lidSL) & " " & g.lidMat & " sheet and no seam layout lands on the cleats: lower max lid cleat spacing (panel flagged OVER STOCK SIZE)"
        End If
        For k = 1 To gLidNU - 1
            For i = 2 To g.nLX - 1
                If Abs(g.lxX(i) + g.lxF(i) / 2# - gLidU(k)) < 0.000001 Then g.lxF(i) = g.lidSeamF: g.lxX(i) = gLidU(k) - g.lidSeamF / 2#: g.lxS(i) = True
            Next i
        Next k
        For k = 1 To gLidNV - 1
            For i = 2 To g.nLL - 1
                If Abs(g.llY(i) + g.llF(i) / 2# - gLidV(k)) < 0.000001 Then g.llF(i) = g.lidSeamF: g.llY(i) = gLidV(k) - g.lidSeamF / 2#: g.llS(i) = True
            Next i
        Next k
        If g.cutQ > 0 Then MfgWall g, g.lxX, g.lxF, g.nLX, 0, g.ODL, 0, g.llY, g.llF, g.nLL, 0, g.ODW, gLidU, gLidNU, gLidV, gLidNV, g.lidSL, g.lidSS, g.lidOver, "lid"
    End If
End Sub

' ---------------------------------------------------------------- members

Private Sub AddMem(ByVal key As String, ByVal group As String, ByVal desc As String, ByVal prof As String, _
    ByVal x1 As Double, ByVal y1 As Double, ByVal z1 As Double, ByVal x2 As Double, ByVal y2 As Double, ByVal z2 As Double, _
    ByVal face As Double, ByVal thick As Double, ByVal axis As String, ByVal mode As String, ByVal scabs As Long, _
    Optional ByVal liftLen As Double = 0, Optional ByVal sup As String = "")
    If gMemN >= UBound(gMemKey) Then Exit Sub
    gMemN = gMemN + 1
    gMemKey(gMemN) = key: gMemGroup(gMemN) = group: gMemDesc(gMemN) = desc: gMemProf(gMemN) = prof
    gMemX1(gMemN) = x1: gMemY1(gMemN) = y1: gMemZ1(gMemN) = z1
    gMemX2(gMemN) = x2: gMemY2(gMemN) = y2: gMemZ2(gMemN) = z2
    gMemCut(gMemN) = Sqr((x2 - x1) ^ 2 + (y2 - y1) ^ 2 + (z2 - z1) ^ 2)
    If mCutQ > 0 And gMemCut(gMemN) > EPS Then FloorMemCut gMemN
    gMemFace(gMemN) = face: gMemThick(gMemN) = thick: gMemAxis(gMemN) = axis
    gMemMode(gMemN) = mode: gMemScabs(gMemN) = scabs: gMemLift(gMemN) = liftLen: gMemSup(gMemN) = sup
End Sub

Private Sub AddPnl(ByVal group As String, ByVal desc As String, ByVal mat As String, ByVal w As Double, ByVal h As Double, _
    ByVal x1 As Double, ByVal y1 As Double, ByVal z1 As Double, ByVal x2 As Double, ByVal y2 As Double, ByVal z2 As Double, _
    ByVal t As Double, ByVal axis As String, ByVal note As String)
    If gPnlN >= UBound(gPnlDesc) Then Exit Sub
    gPnlN = gPnlN + 1
    gPnlGroup(gPnlN) = group: gPnlDesc(gPnlN) = desc: gPnlMat(gPnlN) = CanonicalSheet(mat): gPnlW(gPnlN) = w: gPnlH(gPnlN) = h
    gPnlX1(gPnlN) = x1: gPnlY1(gPnlN) = y1: gPnlZ1(gPnlN) = z1
    gPnlX2(gPnlN) = x2: gPnlY2(gPnlN) = y2: gPnlZ2(gPnlN) = z2
    gPnlT(gPnlN) = t: gPnlAxis(gPnlN) = axis: gPnlNote(gPnlN) = note
    If mCutQ > 0 Then FloorPanel gPnlN
End Sub

Private Sub AddNotch(ByVal x As Double, ByVal y1 As Double, ByVal y2 As Double, ByVal z As Double, ByVal face As Double, _
    ByVal thick As Double, ByVal prof As String)
    If gNotchN >= UBound(gNotchX) Then Exit Sub
    gNotchN = gNotchN + 1
    gNotchX(gNotchN) = x: gNotchY1(gNotchN) = y1: gNotchY2(gNotchN) = y2: gNotchZ(gNotchN) = z
    gNotchFace(gNotchN) = face: gNotchThick(gNotchN) = thick: gNotchProf(gNotchN) = prof
End Sub

Public Function MemLineKey(ByVal i As Long) As String
    MemLineKey = gMemKey(i) & "|" & gMemProf(i) & "|" & Format(gMemCut(i), "0.0000")
End Function

' A frame member carrying a panel seam: the seam profile (2x6) on flat frames, two frame members side by
' side on on-edge frames (seam on their joint).
Private Function FrameProfOf(ByRef g As CrateGeom, ByVal isSeam As Boolean) As String
    If isSeam And Not g.seamDouble Then FrameProfOf = g.seamProf Else FrameProfOf = g.frameProf
End Function

Private Function SeamTag(ByRef g As CrateGeom, ByVal isSeam As Boolean) As String
    If isSeam Then SeamTag = IIf(g.seamDouble, " doubled at panel seam", " at panel seam")
End Function

' Centre lines c(1..n) and face of a frame member whose low edge is at pos with face f.
Private Sub FrameLines(ByRef g As CrateGeom, ByVal isSeam As Boolean, ByVal pos As Double, ByVal f As Double, _
    ByRef n As Long, ByRef c() As Double, ByRef face As Double)
    If isSeam And g.seamDouble Then
        n = 2: face = g.mF: c(1) = pos + g.mF / 2#: c(2) = pos + 1.5 * g.mF
    Else
        n = 1: face = f: c(1) = pos + f / 2#
    End If
End Sub

' Builds the member and panel lists from a computed geometry (no DESIGN FAIL).
Public Sub BuildHouseMembers(ByRef g As CrateGeom)
    Dim i As Long, j As Long, p As Long, s As Long, k As Long, x As Double, y As Double, z As Double
    Dim sc As Long, yWall As Double, xc As Double, prof As String, nc As Long, c(1 To 2) As Double, f As Double
    Dim eyA As Double, eyB As Double, cc As Double
    Dim nFull As Long, yA As Double, yB As Double, yC As Double, yD As Double
    gMemN = 0: gPnlN = 0: gNotchN = 0
    mCutQ = g.cutQ

    ' Skids across W (along Y): plies stacked on Z, or one solid member
    If g.fourWay Then
        yA = g.openC(1) - g.notchW / 2#: yB = g.openC(1) + g.notchW / 2#
        yC = g.openC(2) - g.notchW / 2#: yD = g.openC(2) + g.notchW / 2#
    End If
    nFull = g.nPly
    If g.fourWay And Not g.skidSolid Then nFull = g.nPly - 1
    For i = 1 To g.nSkid
        x = g.skidX(i) + g.sF / 2#
        If g.skidSolid Then
            z = g.plyT / 2#
            If g.fourWay Then
                AddMem "SkidNotched", "Skid", "Skid (notched 2 @ " & NumTxt(g.notchW) & " x " & NumTxt(g.notchD) & ")", g.skidProf, _
                    x, 0, z, x, g.ODW, z, g.sF, g.plyT, "Z", "SCAB2", 2
                AddNotch x, yA, yB, g.notchD / 2#, g.sF, g.notchD, g.skidProf
                AddNotch x, yC, yD, g.notchD / 2#, g.sF, g.notchD, g.skidProf
            Else
                AddMem "Skid", "Skid", "Skid", g.skidProf, x, 0, z, x, g.ODW, z, g.sF, g.plyT, "Z", "SCAB2", 2
            End If
        Else
            For p = 1 To g.nPly
                z = (p - 0.5) * g.plyT
                If p = 1 And g.fourWay Then
                    AddMem "SkidPlyEnd", "Skid", "Skid bottom ply end block (4-way)", g.skidProf, x, 0, z, x, yA, z, g.sF, g.plyT, "Z", "SCAB2", 2
                    AddMem "SkidPlyMid", "Skid", "Skid bottom ply middle block (4-way)", g.skidProf, x, yB, z, x, yC, z, g.sF, g.plyT, "Z", "SCAB2", 2
                    AddMem "SkidPlyEnd", "Skid", "Skid bottom ply end block (4-way)", g.skidProf, x, yD, z, x, g.ODW, z, g.sF, g.plyT, "Z", "SCAB2", 2
                ElseIf nFull > 1 Then
                    AddMem "SkidPly", "Skid", "Skid ply", g.skidProf, x, 0, z, x, g.ODW, z, g.sF, g.plyT, "Z", "PLY", 0
                Else
                    AddMem "SkidPly", "Skid", "Skid ply", g.skidProf, x, 0, z, x, g.ODW, z, g.sF, g.plyT, "Z", "SCAB2", 2
                End If
            Next p
        End If
    Next i
    ' Stringers along X on the skids
    z = g.hSkid + g.tStr / 2#
    For i = 1 To g.nStr
        y = g.strY(i) + g.stF / 2#
        AddMem "Stringer", "Stringer", "Stringer", g.strProf, 0, y, z, g.ODL, y, z, g.stF, g.tStr, "Z", "OVER", 0, 0, "SKID"
    Next i
    If g.deckPly Then
        ' Blocking under the deck-sheet seams that run across the stringers, at stringer level
        z = g.hSkid + g.tStr / 2#
        For k = 1 To g.nBlk
            For i = 1 To g.nStr - 1
                AddMem "DeckBlock", "DeckBlock", "Deck blocking under sheet seam", g.strProf, g.blkX(k), g.strY(i) + g.stF, z, _
                    g.blkX(k), g.strY(i + 1), z, g.stF, g.tStr, "Z", "SCAB", 2
            Next i
        Next k
    Else
        ' Deck boards across W on the stringers
        z = g.hSkid + g.tStr + g.tDeck / 2#
        For i = 1 To g.nDeck
            x = g.deckX(i) + g.dF / 2#
            AddMem "Deck", "Deck", "Deck board", g.deckProf, x, g.deckY0, z, x, g.deckY0 + g.deckLen, z, g.dF, g.tDeck, "Z", "OVER", 0, 0, "STR"
        Next i
        If g.hasFiller Then
            x = g.fillerX + g.fillerW / 2#
            AddMem "DeckFiller", "DeckFiller", "Deck filler ripped to " & NumTxt(g.fillerW) & " in", g.deckProf, x, g.deckY0, z, x, _
                g.deckY0 + g.deckLen, z, g.fillerW, g.tDeck, "Z", "OVER", 0, 0, "STR"
        End If
    End If
    If g.palletOnly Then BuildPanels g: FinishBase g: Exit Sub

    If g.hasWalls Then sc = 1 Else sc = 2
    ' Side walls (Y = 0 and Y = OD_W): frame in Y 0..t_frame outside the sheathing
    For s = 1 To 2
        If s = 1 Then yWall = g.tFrame / 2# Else yWall = g.ODW - g.tFrame / 2#
        For j = 1 To g.nRS
            If j = 1 Or j = g.nRS Then
                z = g.rsZ(j) + g.rsF(j) / 2#
                AddMem "SideRail", "SideRail", "Side rail", g.frameProf, 0, yWall, z, g.ODL, yWall, z, g.mF, g.tFrame, "Y", "SCAB", sc, g.ODL
            Else
                ' Rev AC (Peter's reference joinery): mid rails run THROUGH the full frame length like the top and
                ' bottom rails; the verticals are cut between the rails.
                prof = FrameProfOf(g, g.rsS(j))
                FrameLines g, g.rsS(j), g.rsZ(j), g.rsF(j), nc, c, f
                For k = 1 To nc
                    AddMem "SideMidRail", "SideRail", "Side mid rail" & SeamTag(g, g.rsS(j)), prof, 0, yWall, c(k), _
                        g.ODL, yWall, c(k), f, g.tFrame, "Y", "SCAB", sc, g.ODL
                Next k
            End If
        Next j
        For i = 1 To g.nVS
            FrameLines g, g.vsS(i), g.vsX(i), g.vsF(i), nc, c, f
            For j = 1 To g.nRS - 1
                For k = 1 To nc
                    AddMem "SideVert", "SideVert", "Side vertical" & SeamTag(g, g.vsS(i)), FrameProfOf(g, g.vsS(i)), _
                        c(k), yWall, g.rsZ(j) + g.rsF(j), c(k), yWall, g.rsZ(j + 1), f, g.tFrame, "Y", "SCAB", sc
                Next k
            Next j
        Next i
        If g.diag Or g.diagForced Then
            For i = 1 To g.nVS - 1
                For j = 1 To g.nRS - 1
                    If (i + j) Mod 2 = 0 Then
                        AddMem "SideDiag", "Diag", "Side diagonal (angle-cut to bay)", g.frameProf, g.vsX(i) + g.vsF(i), yWall, g.rsZ(j) + g.rsF(j), _
                            g.vsX(i + 1), yWall, g.rsZ(j + 1), g.mF, g.tFrame, "Y", "SCAB", sc
                    Else
                        AddMem "SideDiag", "Diag", "Side diagonal (angle-cut to bay)", g.frameProf, g.vsX(i) + g.vsF(i), yWall, g.rsZ(j + 1), _
                            g.vsX(i + 1), yWall, g.rsZ(j) + g.rsF(j), g.mF, g.tFrame, "Y", "SCAB", sc
                    End If
                Next j
            Next i
        End If
    Next s
    ' End walls (X = 0 and X = OD_L): frame in X 0..t_frame, between the side sheathing
    For s = 1 To 2
        If s = 1 Then xc = g.tFrame / 2# Else xc = g.ODL - g.tFrame / 2#
        For j = 1 To g.nRE
            If j = 1 Or j = g.nRE Then
                z = g.reZ(j) + g.reF(j) / 2#
                AddMem "EndRail", "EndRail", "End rail", g.frameProf, xc, g.bo, z, xc, g.bo + g.w, z, g.mF, g.tFrame, "X", "SCAB", sc
            Else
                ' Rev AC: end mid rails run through between the side walls like the end rails; verticals cut between.
                prof = FrameProfOf(g, g.reS(j))
                FrameLines g, g.reS(j), g.reZ(j), g.reF(j), nc, c, f
                For k = 1 To nc
                    AddMem "EndMidRail", "EndRail", "End mid rail" & SeamTag(g, g.reS(j)), prof, xc, g.bo, c(k), _
                        xc, g.bo + g.w, c(k), f, g.tFrame, "X", "SCAB", sc
                Next k
            End If
        Next j
        For i = 1 To g.nVE
            FrameLines g, g.veS(i), g.veY(i), g.veF(i), nc, c, f
            ' Rev AC: the through end rails are floored to CutRound (centred); keep the end verticals inside them
            eyA = g.bo: eyB = g.bo + g.w
            If mCutQ > 0 Then FloorSpan eyA, eyB
            For j = 1 To g.nRE - 1
                For k = 1 To nc
                    cc = c(k)
                    If cc - f / 2# < eyA Then cc = eyA + f / 2#
                    If cc + f / 2# > eyB Then cc = eyB - f / 2#
                    AddMem "EndVert", "EndVert", "End vertical" & SeamTag(g, g.veS(i)), FrameProfOf(g, g.veS(i)), _
                        xc, cc, g.reZ(j) + g.reF(j), xc, cc, g.reZ(j + 1), f, g.tFrame, "X", "SCAB", sc
                Next k
            Next j
        Next i
        If g.diag Or g.diagForced Then
            For i = 1 To g.nVE - 1
                For j = 1 To g.nRE - 1
                    If (i + j) Mod 2 = 0 Then
                        AddMem "EndDiag", "Diag", "End diagonal (angle-cut to bay)", g.frameProf, xc, g.veY(i) + g.veF(i), g.reZ(j) + g.reF(j), _
                            xc, g.veY(i + 1), g.reZ(j + 1), g.mF, g.tFrame, "X", "SCAB", sc
                    Else
                        AddMem "EndDiag", "Diag", "End diagonal (angle-cut to bay)", g.frameProf, xc, g.veY(i) + g.veF(i), g.reZ(j + 1), _
                            xc, g.veY(i + 1), g.reZ(j) + g.reF(j), g.mF, g.tFrame, "X", "SCAB", sc
                    End If
                Next j
            Next i
        End If
    Next s
    ' Lid: long cleats along X, cross cleats between them, on top of the sheet; stackable-lid joists under it
    If g.hasLid Then
        z = g.zWallTop + g.tl + g.tCleat / 2#
        For i = 1 To g.nLL
            y = g.llY(i) + g.llF(i) / 2#
            AddMem "LidCleat", "LidCleat", "Lid long cleat" & IIf(g.llS(i), " at panel seam", ""), IIf(g.llS(i), g.lidSeamProf, g.lidProf), _
                0, y, z, g.ODL, y, z, g.llF(i), g.tCleat, "Z", "SCAB", 1, g.ODL
        Next i
        For j = 1 To g.nLX
            x = g.lxX(j) + g.lxF(j) / 2#
            For i = 1 To g.nLL - 1
                AddMem "LidCross", "LidCross", "Lid cross cleat" & IIf(g.lxS(j), " at panel seam", ""), IIf(g.lxS(j), g.lidSeamProf, g.lidProf), _
                    x, g.llY(i) + g.llF(i), z, x, g.llY(i + 1), z, g.lxF(j), g.tCleat, "Z", "SCAB", 1
            Next i
        Next j
        z = g.zClearTop + g.joistD / 2#
        For i = 1 To g.nJ
            x = g.jX(i) + g.tJoist / 2#
            AddMem "LidJoist", "LidJoist", "Lid joist on edge", JOIST_PROF, x, g.bo, z, x, g.bo + g.w, z, g.joistD, g.tJoist, "X", "SCAB", 2
        Next i
    End If
    BuildPanels g
    FinishBase g
End Sub

Private Function PieceNote(ByVal over As Boolean, ByVal nu As Long, ByVal nv As Long, ByVal seamOn As String) As String
    If over Then
        PieceNote = "OVER STOCK SIZE - needs seam"
    ElseIf nu * nv > 1 Then
        PieceNote = "seamed: " & nu * nv & " pieces, seams on " & seamOn
    End If
End Function

Private Sub BuildPanels(ByRef g As CrateGeom)
    Dim s As Long, a As Long, b As Long, yc As Double, xc As Double, d As String, nt As String, seamOn As String
    If g.hasWalls Then
        seamOn = IIf(g.seamDouble, "doubled " & g.frameProf, g.seamProf) & " frame members"
        nt = PieceNote(g.sideOver, gSideNU, gSideNV, seamOn)
        If LayoutRevAtLeastAD() And Len(gWallOrientSide) > 0 And Not g.sideOver Then nt = nt & IIf(Len(nt) > 0, "; ", "") & "sheet long side along " & IIf(gWallOrientSide = "H", "H", "W")
        If gSideNU * gSideNV > 1 Then d = "Side wall piece" Else d = "Side wall"
        For s = 1 To 2
            If s = 1 Then yc = g.tFrame + g.ts / 2# Else yc = g.ODW - g.tFrame - g.ts / 2#
            For a = 1 To gSideNU
                For b = 1 To gSideNV
                    AddPnl "PanelSide", d, g.wallMat, gSideV(b) - gSideV(b - 1), gSideU(a) - gSideU(a - 1), _
                        gSideU(a - 1), yc, gSideV(b - 1), gSideU(a), yc, gSideV(b), g.ts, "Y", nt
                Next b
            Next a
        Next s
        nt = PieceNote(g.endOver, gEndNU, gEndNV, seamOn)
        If LayoutRevAtLeastAD() And Len(gWallOrientEnd) > 0 And Not g.endOver Then nt = nt & IIf(Len(nt) > 0, "; ", "") & "sheet long side along " & IIf(gWallOrientEnd = "H", "W", "H")
        If gEndNU * gEndNV > 1 Then d = "End wall piece" Else d = "End wall"
        For s = 1 To 2
            If s = 1 Then xc = g.tFrame + g.ts / 2# Else xc = g.ODL - g.tFrame - g.ts / 2#
            For a = 1 To gEndNU
                For b = 1 To gEndNV
                    AddPnl "PanelEnd", d, g.wallMat, gEndU(a) - gEndU(a - 1), gEndV(b) - gEndV(b - 1), _
                        xc, gEndU(a - 1), gEndV(b - 1), xc, gEndU(a), gEndV(b), g.ts, "X", nt
                Next b
            Next a
        Next s
    End If
    If g.hasLid Then
        nt = PieceNote(g.lidOver, gLidNU, gLidNV, g.lidSeamProf & " frame members")
        If gLidNU * gLidNV > 1 Then d = "Lid panel piece" Else d = "Lid panel"
        For a = 1 To gLidNU
            For b = 1 To gLidNV
                AddPnl "PanelLid", d, g.lidMat, gLidU(a) - gLidU(a - 1), gLidV(b) - gLidV(b - 1), _
                    gLidU(a - 1), gLidV(b - 1), g.zWallTop + g.tl / 2#, gLidU(a), gLidV(b), g.zWallTop + g.tl / 2#, g.tl, "Z", nt
            Next b
        Next a
    End If
    If g.deckPly Then
        nt = PieceNote(g.deckOver, gDeckNU, gDeckNV, "stringers" & IIf(g.nBlk > 0, " / blocking", ""))
        If gDeckNU * gDeckNV > 1 Then d = "Deck sheet piece" Else d = "Deck sheet"
        For a = 1 To gDeckNU
            For b = 1 To gDeckNV
                AddPnl "PanelDeck", d, g.deckMat, gDeckU(a) - gDeckU(a - 1), gDeckV(b) - gDeckV(b - 1), _
                    gDeckU(a - 1), gDeckV(b - 1), g.zDeck - g.tDeck / 2#, gDeckU(a), gDeckV(b), g.zDeck - g.tDeck / 2#, g.tDeck, "Z", nt
            Next b
        Next a
    End If
End Sub

' ---------------------------------------------------------------- Rev AB manufacturability and runners

Private Function CeilQ(ByVal x As Double, ByVal q As Double) As Double
    CeilQ = q * (-Int(-(x / q - 0.000001)))
End Function

Private Function FloorQ(ByVal x As Double, ByVal q As Double) As Double
    FloorQ = q * Int(x / q + 0.000001)
End Function

' Grow the clear inside so the outside length / width and the wall height land on the CutRound grid:
' side rails, stringers, skids, lid cleats and verticals are then whole quarters.
Private Sub RoundClearToCuts(ByRef g As CrateGeom)
    Dim q As Double, l0 As Double, w0 As Double, h0 As Double, jd As Double, hs As Double
    q = g.cutQ
    l0 = g.l: w0 = g.w: h0 = g.h
    g.l = CeilQ(g.l + 2# * g.bo, q) - 2# * g.bo
    g.w = CeilQ(g.w + 2# * g.bo, q) - 2# * g.bo
    If Not g.palletOnly Then
        If g.stack And g.hasLid Then jd = LumW(JOIST_PROF)
        hs = g.tStr + g.tDeck + g.h + jd
        g.h = g.h + CeilQ(hs, q) - hs
    End If
    If Abs(g.l - l0) > EPS Or Abs(g.w - w0) > EPS Or Abs(g.h - h0) > EPS Then
        AddNote g, "Cut rounding (" & ShopCellAddr("CutRound") & " = " & NumTxt(q) & " in): clear inside grown from " & _
            NumTxt(l0) & " x " & NumTxt(w0) & " x " & NumTxt(h0) & " to " & NumTxt(g.l) & " x " & NumTxt(g.w) & " x " & NumTxt(g.h) & _
            " in so the outside size and wall heights land on " & NumTxt(q) & " in"
    End If
End Sub

' Equal clear bays between n members of faces f() from a0 to a1 (first member at a0, last ends at a1).
Private Sub EvenOut(ByRef p() As Double, ByRef f() As Double, ByVal n As Long, ByVal a0 As Double, ByVal a1 As Double)
    Dim i As Long, sumF As Double, bay As Double
    If n < 2 Then Exit Sub
    For i = 1 To n: sumF = sumF + f(i): Next i
    bay = (a1 - a0 - sumF) / (n - 1)
    p(1) = a0
    For i = 2 To n
        p(i) = p(i - 1) + f(i - 1) + bay
    Next i
End Sub

' Seam line on a member centred at c with tol of play either side (the sheet keeps 3/4 in bearing):
' prefer a0 + k x 24 (half / full sheet widths), else the nearest q step, else the centre.
Private Function SnapSeam(ByVal c As Double, ByVal a0 As Double, ByVal tol As Double, ByVal q As Double) As Double
    Dim k As Long, t As Double, best As Double, bestD As Double
    SnapSeam = c
    If tol < 0 Then Exit Function
    bestD = 1E+99
    For k = Int((c - a0) / 24#) - 1 To Int((c - a0) / 24#) + 2
        t = a0 + k * 24#
        If k > 0 And Abs(t - c) <= tol + EPS And Abs(t - c) < bestD Then best = t: bestD = Abs(t - c)
    Next k
    If bestD < 1E+98 Then SnapSeam = best: Exit Function
    t = a0 + q * Round((c - a0) / q, 0)
    If Abs(t - c) <= tol + EPS Then SnapSeam = t
End Function

' One wall (or the lid): members along U (positions pA / faces fA) and V (pB / fB) re-spaced to equal bays so
' every mid-rail / cross-cleat piece is one length, seams moved with their members and snapped to sheet
' widths. Kept as planned when a sheathing piece would then outgrow the sheet.
Private Sub MfgWall(ByRef g As CrateGeom, ByRef pA() As Double, ByRef fA() As Double, ByVal nA As Long, ByVal a0 As Double, ByVal a1 As Double, ByVal s0 As Double, _
    ByRef pB() As Double, ByRef fB() As Double, ByVal nB As Long, ByVal b0 As Double, ByVal b1 As Double, _
    ByRef U() As Double, ByVal nU As Long, ByRef V() As Double, ByVal nV As Long, ByVal sl As Double, ByVal ss As Double, _
    ByVal over As Boolean, ByVal nm As String)
    Dim oA() As Double, oB() As Double, oU() As Double, oV() As Double, i As Long, k As Long, a As Long, b As Long
    Dim du As Double, dv As Double, ok As Boolean, q As Double
    If nA < 2 Or nB < 2 Then Exit Sub
    q = g.cutQ
    ReDim oA(1 To nA): ReDim oB(1 To nB): ReDim oU(0 To nU): ReDim oV(0 To nV)
    For i = 1 To nA: oA(i) = pA(i): Next i
    For i = 1 To nB: oB(i) = pB(i): Next i
    For k = 0 To nU: oU(k) = U(k): Next k
    For k = 0 To nV: oV(k) = V(k): Next k
    EvenOut pA, fA, nA, a0, a1
    EvenOut pB, fB, nB, b0, b1
    For k = 1 To nU - 1
        For i = 2 To nA - 1
            If Abs(oA(i) + fA(i) / 2# - oU(k)) < 0.000001 Then U(k) = SnapSeam(pA(i) + fA(i) / 2#, s0, fA(i) / 2# - 0.75, q)
        Next i
    Next k
    For k = 1 To nV - 1
        For i = 2 To nB - 1
            If Abs(oB(i) + fB(i) / 2# - oV(k)) < 0.000001 Then V(k) = SnapSeam(pB(i) + fB(i) / 2#, b0, fB(i) / 2# - 0.75, q)
        Next i
    Next k
    ok = True
    If Not over Then
        For a = 1 To nU
            For b = 1 To nV
                du = U(a) - U(a - 1): dv = V(b) - V(b - 1)
                If Not ((du <= sl + 0.0001 And dv <= ss + 0.0001) Or (du <= ss + 0.0001 And dv <= sl + 0.0001)) Then ok = False
                If du <= 0 Or dv <= 0 Then ok = False
            Next b
        Next a
    End If
    If Not ok Then
        For i = 1 To nA: pA(i) = oA(i): Next i
        For i = 1 To nB: pB(i) = oB(i): Next i
        For k = 0 To nU: U(k) = oU(k): Next k
        For k = 0 To nV: V(k) = oV(k): Next k
        AddNote g, "Equal-length framing: the " & nm & " keeps its planned spacing (even spacing would push a sheathing piece past the sheet)"
    End If
End Sub

' Floor a member's cut to the CutRound grid, shortened equally at both ends (never longer: no overlaps).
Private Sub FloorMemCut(ByVal i As Long)
    Dim L As Double, nL As Double, d As Double, dx As Double, dy As Double, dz As Double
    L = gMemCut(i)
    nL = FloorQ(L, mCutQ)
    If nL <= 0 Or L - nL < 0.000001 Then Exit Sub
    d = (L - nL) / 2# / L
    dx = (gMemX2(i) - gMemX1(i)) * d: dy = (gMemY2(i) - gMemY1(i)) * d: dz = (gMemZ2(i) - gMemZ1(i)) * d
    gMemX1(i) = gMemX1(i) + dx: gMemX2(i) = gMemX2(i) - dx
    gMemY1(i) = gMemY1(i) + dy: gMemY2(i) = gMemY2(i) - dy
    gMemZ1(i) = gMemZ1(i) + dz: gMemZ2(i) = gMemZ2(i) - dz
    gMemCut(i) = nL
End Sub

Private Sub FloorSpan(ByRef a As Double, ByRef b As Double)
    Dim L As Double, nL As Double, c As Double, sg As Double
    L = Abs(b - a)
    nL = FloorQ(L, mCutQ)
    If nL <= 0 Or L - nL < 0.000001 Then Exit Sub
    c = (a + b) / 2#: sg = IIf(b >= a, 1#, -1#)
    a = c - sg * nL / 2#: b = c + sg * nL / 2#
End Sub

' Sheathing pieces stay rectangular (square cuts) with both sides on the CutRound grid, centred.
Private Sub FloorPanel(ByVal i As Long)
    Select Case gPnlAxis(i)
        Case "Y": FloorSpan gPnlX1(i), gPnlX2(i): FloorSpan gPnlZ1(i), gPnlZ2(i)
        Case "X": FloorSpan gPnlY1(i), gPnlY2(i): FloorSpan gPnlZ1(i), gPnlZ2(i)
        Case Else: FloorSpan gPnlX1(i), gPnlX2(i): FloorSpan gPnlY1(i), gPnlY2(i)
    End Select
    gPnlW(i) = FloorQ(gPnlW(i), mCutQ)
    gPnlH(i) = FloorQ(gPnlH(i), mCutQ)
End Sub

' Runner lines (Y centres) under the skids: one at each end of the skids, a middle one when the skids are
' long (outside width over RunnerMidOver). On 4-way crates every runner stays out of the end openings.
Private Sub PlanRunners(ByRef g As CrateGeom)
    Dim cand(1 To 3) As Double, isMid(1 To 3) As Boolean, nc As Long, k As Long, y As Double
    Dim lo(1 To 3) As Double, hi(1 To 3) As Double, nb As Long, j As Long, clash As Boolean, ys As String, blk As Long
    g.nRun = 0
    nc = 1: cand(1) = RUNNER_W / 2#
    If g.runnerMid > 0 And g.ODW > g.runnerMid + EPS Then nc = nc + 1: cand(nc) = g.ODW / 2#: isMid(nc) = True
    nc = nc + 1: cand(nc) = g.ODW - RUNNER_W / 2#
    If g.fourWay Then
        ' solid blocks between the openings: [0, yA], [yB, yC], [yD, ODW]
        nb = 3
        lo(1) = 0: hi(1) = g.openC(1) - g.notchW / 2#
        lo(2) = g.openC(1) + g.notchW / 2#: hi(2) = g.openC(2) - g.notchW / 2#
        lo(3) = g.openC(2) + g.notchW / 2#: hi(3) = g.ODW
    End If
    For k = 1 To nc
        y = cand(k)
        If g.fourWay Then
            clash = True
            For j = 1 To nb
                If y - RUNNER_W / 2# >= lo(j) - EPS And y + RUNNER_W / 2# <= hi(j) + EPS Then clash = False
            Next j
            If clash Then
                If isMid(k) Then blk = 2 Else blk = IIf(k = 1, 1, 3)
                If hi(blk) - lo(blk) >= RUNNER_W - EPS Then
                    y = (lo(blk) + hi(blk)) / 2#
                Else
                    AddWarn g, "Runner at y " & NumTxt(cand(k)) & " in would cross a 4-way fork opening and the solid block there is only " & _
                        NumTxt(hi(blk) - lo(blk)) & " in: runner left out - check NotchWidth (" & ShopCellAddr("NotchWidth") & ")"
                    GoTo NextCand
                End If
            End If
        End If
        g.nRun = g.nRun + 1: g.runY(g.nRun) = y
        ys = ys & IIf(Len(ys) > 0, ", ", "") & NumTxt(y)
NextCand:
    Next k
    AddNote g, "Runners: " & g.nRun & " x " & RUNNER_PROF & " (" & NumTxt(RUNNER_T) & " x " & NumTxt(RUNNER_W) & ") under the skids along the length at y " & ys & _
        " in; forks enter above them - fork opening height unchanged at " & NumTxt(g.hSkid) & " in, outside height +" & NumTxt(RUNNER_T) & " in" & _
        IIf(nc < 3, " (no middle runner: skids " & NumTxt(g.ODW) & " in long, " & IIf(g.runnerMid > 0, "middle runner over " & NumTxt(g.runnerMid) & " in", "RunnerMidOver blank") & ")", "")
End Sub

' Runners go under everything: the whole crate is lifted by the runner thickness.
Private Sub FinishBase(ByRef g As CrateGeom)
    Dim i As Long, z As Double
    If Not g.runners Or g.nRun = 0 Then Exit Sub
    For i = 1 To gMemN: gMemZ1(i) = gMemZ1(i) + RUNNER_T: gMemZ2(i) = gMemZ2(i) + RUNNER_T: Next i
    For i = 1 To gPnlN: gPnlZ1(i) = gPnlZ1(i) + RUNNER_T: gPnlZ2(i) = gPnlZ2(i) + RUNNER_T: Next i
    For i = 1 To gNotchN: gNotchZ(i) = gNotchZ(i) + RUNNER_T: Next i
    z = RUNNER_T / 2#
    For i = 1 To g.nRun
        AddMem "Runner", "Runner", "Runner", RUNNER_PROF, 0, g.runY(i), z, g.ODL, g.runY(i), z, RUNNER_W, RUNNER_T, "Z", "OVER", 0, 0, "SKID"
    Next i
End Sub

' ---------------------------------------------------------------- BOM

' Groups identical members into BOM lines (first-appearance order), runs the splice planner on each,
' then merges identical plain cuts across assemblies. Output: Splices gOut* / gPan*.
Public Sub PlanHouseBom(ByRef g As CrateGeom)
    Dim d As Object, order() As String, first() As Long, cnt() As Long, n As Long, i As Long, j As Long, k As String
    Dim sup() As Double, nSup As Long, supName As String, plies As Long
    Set d = CreateObject("Scripting.Dictionary")
    ReDim order(1 To gMemN + 1): ReDim first(1 To gMemN + 1): ReDim cnt(1 To gMemN + 1)
    For i = 1 To gMemN
        k = MemLineKey(i)
        If Not d.Exists(k) Then
            n = n + 1: d.Add k, n: order(n) = k: first(n) = i
        End If
        cnt(d(k)) = cnt(d(k)) + 1
    Next i
    SpliceBegin
    For i = 1 To gPnlN
        OutPanel gPnlDesc(i), gPnlMat(i), gPnlW(i), gPnlH(i), 1, gPnlNote(i)
    Next i
    plies = g.nPly
    If g.fourWay And Not g.skidSolid Then plies = g.nPly - 1
    For j = 1 To n
        i = first(j)
        nSup = 0: ReDim sup(1 To 60): supName = ""
        If gMemSup(i) = "SKID" Then
            For nSup = 1 To g.nSkid: sup(nSup) = g.skidX(nSup) + g.sF / 2#: Next nSup
            nSup = g.nSkid: supName = "skid"
        ElseIf gMemSup(i) = "STR" Then
            For nSup = 1 To g.nStr: sup(nSup) = g.strY(nSup) + g.stF / 2# - g.deckY0: Next nSup
            nSup = g.nStr: supName = "stringer"
        End If
        PlanLine order(j), gMemDesc(i), gMemProf(i), gMemCut(i), cnt(j), gMemMode(i), gMemScabs(i), sup, nSup, supName, gMemLift(i), plies, _
            (gMemGroup(i) <> "DeckFiller" And gMemKey(i) <> "SkidNotched"), RailParity(order(j))
    Next j
    MergeOutLines
    EvaluateCutRules g
End Sub

' Rev AC: wall rails (top, bottom and the full-length mid rails) of one wall are spliced alternately by height:
' rail rank 1, 3, 5 ... from the bottom takes the first joint spot, ranks 2, 4 ... the staggered one, so vertically
' adjacent rails never share a joint position. Returns one letter per member of BOM line key (line order), or "".
Private Function RailParity(ByVal key As String) As String
    Dim i As Long, k As Long, rank As Long, wi As Double, wk As Double, s As String
    For i = 1 To gMemN
        If MemLineKey(i) = key Then
            If gMemGroup(i) <> "SideRail" And gMemGroup(i) <> "EndRail" Then Exit Function
            If gMemGroup(i) = "SideRail" Then wi = gMemY1(i) Else wi = gMemX1(i)
            rank = 1
            For k = 1 To gMemN
                If k <> i And gMemGroup(k) = gMemGroup(i) Then
                    If gMemGroup(k) = "SideRail" Then wk = gMemY1(k) Else wk = gMemX1(k)
                    If Abs(wk - wi) < 0.01 And gMemZ1(k) < gMemZ1(i) - 0.01 Then rank = rank + 1
                End If
            Next k
            s = s & IIf(rank Mod 2 = 1, "a", "b")
        End If
    Next i
    RailParity = s
End Function

' Sheathing-to-frame nail count: one row per frame member (rails, mid rails, verticals, lid cleats),
' ceil(length / spacing) + 1 each. 0 when the schedule is blank.
Public Function SheathingNailCount(ByRef g As CrateGeom, ByVal sp As Double) As Long
    Dim i As Long, n As Long
    If sp <= 0 Then Exit Function
    For i = 1 To gMemN
        Select Case gMemGroup(i)
            Case "SideRail", "SideVert", "EndRail", "EndVert"
                If g.hasWalls Then n = n + CeilT(gMemCut(i) / sp) + 1
            Case "LidCleat", "LidCross"
                If g.hasLid Then n = n + CeilT(gMemCut(i) / sp) + 1
        End Select
    Next i
    SheathingNailCount = n
End Function
