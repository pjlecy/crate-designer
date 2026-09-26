Option Explicit

' House-style crate (pack 5, Peter's reference crate: reference\crate_style_spec.md and
' reference\crate_pack5_house_style_rules.md), sized from the clear inside l (long plan) x w (short plan) x h.
' Placement axes: X = l, Y = w, Z = up; origin = outside corner at the floor.
' Base: 2x6-flat skids across W on the floor (end skids flush with the ends), 2x6-flat stringers along L on
' the skids (outer two flush with the inside face of the side sheathing), 2x6-flat deck boards across W on
' the stringers between the side sheathing. Side walls run the full OD_L and wrap the end walls; end walls
' sit on the stringers between the side sheathing. Wall frames are flat 2x4 OUTSIDE the sheathing (rails
' run through, verticals butt between them). The lid sheet caps the walls with flat 2x4 cleats on top.

Public Const HOUSE_NAMES As String = "SkidBuild,ForkHMin,ForkGapMin,PSkidMax,SStrMax,SVertMax,HRailMax,SLidMax," & _
    "SLidShortMax,DeckGapMin,DeckGapMax,DeckFit,DiagBracing,StackLid,LidJoistMaxSp,TierWA,TierWB,TierWC,TierTB,TierTC," & _
    "FastType,FastSpacing,SpeciesGrade"
Public Const FRAME_PROF As String = "2x4"
Public Const BASE_PROF As String = "2x6"
Public Const T_FRAME As Double = 1.5
Public Const M_FACE As Double = 3.5
Public Const B_FACE As Double = 5.5
Public Const T_BOARD As Double = 1.5
Public Const JOIST_D As Double = 3.5
Private Const EPS As Double = 0.000000001

Public Type CrateGeom
    palletOnly As Boolean
    swapped As Boolean
    prodL As Double
    prodW As Double
    prodH As Double
    gap As Double
    topGap As Double
    botGap As Double
    L As Double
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
    nPly As Long
    plyT As Double
    hSkid As Double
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
    nVS As Long
    vsX(1 To 60) As Double
    vsF(1 To 60) As Double
    nRS As Long
    rsZ(1 To 60) As Double
    rsF(1 To 60) As Double
    nVE As Long
    veY(1 To 60) As Double
    veF(1 To 60) As Double
    nRE As Long
    reZ(1 To 60) As Double
    reF(1 To 60) As Double
    nLL As Long
    llY(1 To 60) As Double
    llF(1 To 60) As Double
    nLX As Long
    lxX(1 To 60) As Double
    lxF(1 To 60) As Double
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
    Fail As String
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

' Panel piece boundaries (seams) of the side, end and lid sheathing: U = along the panel's long axis
' (X for side and lid, Y for end), V = the other in-plane axis (Z for walls, Y for the lid).
Private gSideU() As Double, gSideV() As Double, gSideNU As Long, gSideNV As Long
Private gEndU() As Double, gEndV() As Double, gEndNU As Long, gEndNV As Long
Private gLidU() As Double, gLidV() As Double, gLidNU As Long, gLidNV As Long

' ---------------------------------------------------------------- small helpers

Private Function CeilT(ByVal x As Double) As Long
    CeilT = -Int(-(x - EPS))
End Function

Private Function FloorT(ByVal x As Double) As Long
    FloorT = Int(x + EPS)
End Function

' Evenly spaced members of face 3.5 over span so the clear run between members is <= s.
Public Function NEven(ByVal span As Double, ByVal s As Double) As Long
    NEven = CeilT((span + s) / (s + M_FACE))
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
    If Len(g.Fail) > 0 Then g.Fail = g.Fail & " | "
    g.Fail = g.Fail & msg
End Sub

Private Function YesText(ByVal s As String) As Boolean
    s = UCase$(Trim$(s))
    YesText = (s = "YES" Or s = "Y" Or s = "TRUE" Or s = "ON" Or s = "1")
End Function

' "2-ply 2x6" / "3-ply 2x6" / "4x6 flat" from any reasonable spelling; "" if not recognised.
Public Function NormSkidBuild(ByVal s As String) As String
    Dim u As String
    u = LCase$(Replace(Replace(Trim$(s), " ", ""), ChrW(215), "x"))
    If Len(u) = 0 Then Exit Function
    If InStr(u, "4x6") > 0 Then
        NormSkidBuild = "4x6 flat"
    ElseIf left$(u, 1) = "3" Then
        NormSkidBuild = "3-ply 2x6"
    ElseIf left$(u, 1) = "2" Then
        NormSkidBuild = "2-ply 2x6"
    End If
End Function

' Largest active stock sheet of a material (long x short); 96 x 48 when the material is not stocked.
Public Function SheetSize(ByVal mat As String, ByRef sl As Double, ByRef ss As Double) As Boolean
    Dim st As Worksheet, r As Long, a As Double, b As Double, best As Double
    sl = 96: ss = 48
    On Error Resume Next
    Set st = ThisWorkbook.Worksheets("Stock Sheets")
    On Error GoTo 0
    If st Is Nothing Then Exit Function
    For r = 5 To 54
        If UCase$(Trim$(CStr(st.Cells(r, 1).Value & ""))) = UCase$(Trim$(mat)) And _
           UCase$(Trim$(CStr(st.Cells(r, 4).Value & ""))) = "YES" Then
            a = Val(st.Cells(r, 2).Value & ""): b = Val(st.Cells(r, 3).Value & "")
            If a * b > best Then
                best = a * b
                If a >= b Then sl = a: ss = b Else sl = b: ss = a
                SheetSize = True
            End If
        End If
    Next r
End Function

' ---------------------------------------------------------------- INPUT cells

Private Sub LoadHouseInputs(ByRef g As CrateGeom)
    g.skidBuild = NormSkidBuild(ShopText("SkidBuild"))
    If Len(g.skidBuild) = 0 Then g.skidBuild = "2-ply 2x6"
    Select Case g.skidBuild
        Case "3-ply 2x6": g.skidProf = BASE_PROF: g.nPly = 3: g.plyT = 1.5
        Case "4x6 flat": g.skidProf = "4x6": g.nPly = 1: g.plyT = 3.5
        Case Else: g.skidProf = BASE_PROF: g.nPly = 2: g.plyT = 1.5
    End Select
    g.hSkid = g.nPly * g.plyT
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
    g.weightSet = ShopNum("JobWeight", g.weight)
    If g.weight <= 0 Then g.weightSet = False
End Sub

' ---------------------------------------------------------------- geometry

' Needs prodL/W/H, gap, topGap, botGap, palletOnly, wallMat, lidMat. Fills every position, the seams,
' the warnings (g.warn), notes (g.note) and hard failures (g.fail = DESIGN FAIL, nothing is built).
Public Sub ComputeHouseGeom(ByRef g As CrateGeom)
    Dim cl As Double, cW As Double, i As Long
    g.warn = "": g.note = "": g.Fail = ""
    LoadHouseInputs g
    If g.pSkid <= 0 Or g.sStr <= 0 Or g.sVert <= 0 Or g.hRail <= 0 Or g.sLid <= 0 Or g.sLidShort <= 0 Or g.gMin < 0 Then
        AddFail g, "house-style span limits (HOUSE STYLE INPUTS) are missing or not positive"
        Exit Sub
    End If
    cl = g.prodL + 2# * g.gap
    cW = g.prodW + 2# * g.gap
    g.swapped = (cW > cl + EPS)
    If g.swapped Then g.L = cW: g.w = cl Else g.L = cl: g.w = cW
    If g.palletOnly Then g.h = 0 Else g.h = g.prodH + g.topGap + g.botGap
    g.hasWalls = (Len(g.wallMat) > 0) And Not g.palletOnly
    g.hasLid = (Len(g.lidMat) > 0) And Not g.palletOnly
    If g.hasWalls Then g.ts = PanelThick(g.wallMat) Else g.ts = 0
    If g.hasLid Then g.tl = PanelThick(g.lidMat) Else g.tl = 0
    If g.palletOnly Then g.bo = 0 Else g.bo = T_FRAME + g.ts
    g.ODL = g.L + 2# * g.bo
    g.ODW = g.w + 2# * g.bo
    g.zDeck = g.hSkid + 2# * T_BOARD
    g.zClearTop = g.zDeck + g.h
    g.joistD = 0
    If g.stack And g.hasLid Then g.joistD = JOIST_D
    If g.palletOnly Then
        g.zWallTop = g.zDeck
        g.ODH = g.zDeck
    Else
        g.zWallTop = g.zClearTop + g.joistD
        g.ODH = g.zWallTop
        If g.hasLid Then g.ODH = g.ODH + g.tl + T_FRAME
    End If
    g.Hside = g.zWallTop - g.hSkid
    g.Hend = g.zWallTop - g.hSkid - T_BOARD
    g.diagForced = (Not g.palletOnly And Not g.hasWalls)

    If g.swapped Then AddNote g, "Clear width " & NumTxt(cW) & " is more than clear length " & NumTxt(cl) & _
        ": built with the long side along X (stringers along the long side, skids across the short side)"
    If g.w < 3# * B_FACE - EPS Then AddFail g, "clear short side " & NumTxt(g.w) & " in is below 16.5 in: three 2x6 stringers do not fit"
    If g.ODL < 3# * B_FACE - EPS Then AddFail g, "outside length " & NumTxt(g.ODL) & " in is below 16.5 in: three 2x6 skids do not fit"
    If Not g.palletOnly And g.Hend < 2# * M_FACE + 1 - EPS Then AddFail g, "clear height " & NumTxt(g.h) & _
        " in is too low for the wall frame (end wall " & NumTxt(g.Hend) & " in tall, needs 8 in for two 2x4 rails and a vertical)"
    If Len(g.Fail) > 0 Then Exit Sub

    g.nSkid = CeilT((g.ODL - B_FACE) / g.pSkid) + 1
    If g.nSkid < 3 Then g.nSkid = 3
    g.nStr = CeilT((g.w - B_FACE) / g.sStr) + 1
    If g.nStr < 3 Then g.nStr = 3
    g.nDeck = FloorT((g.L + g.gMin) / (B_FACE + g.gMin))
    If Not g.palletOnly Then
        g.nVS = NEven(g.ODL, g.sVert): g.nRS = NEven(g.Hside, g.hRail)
        g.nVE = NEven(g.w, g.sVert): g.nRE = NEven(g.Hend, g.hRail)
    End If
    If g.hasLid Then g.nLL = NEven(g.ODW, g.sLidShort): g.nLX = NEven(g.ODL, g.sLid)
    If g.nSkid > 60 Or g.nStr > 60 Or g.nDeck > 199 Or g.nVS > 60 Or g.nRS > 60 Or g.nVE > 60 Or g.nRE > 60 Or _
       g.nLL > 60 Or g.nLX > 60 Then
        AddFail g, "crate needs more members than the generator holds (skids " & g.nSkid & ", stringers " & g.nStr & _
            ", deck " & g.nDeck & ", verticals " & g.nVS & ") - check the span limits"
        Exit Sub
    End If
    If g.nDeck < 2 Then AddFail g, "clear length " & NumTxt(g.L) & " in holds fewer than 2 deck boards": Exit Sub

    ' Base
    g.forkGap = (g.ODL - g.nSkid * B_FACE) / (g.nSkid - 1)
    For i = 1 To g.nSkid
        g.skidX(i) = (i - 1) * (B_FACE + g.forkGap)
    Next i
    For i = 1 To g.nStr
        g.strY(i) = g.bo + (i - 1) * (g.w - B_FACE) / (g.nStr - 1)
    Next i
    g.deckGap = (g.L - g.nDeck * B_FACE) / (g.nDeck - 1)
    For i = 1 To g.nDeck
        g.deckX(i) = g.bo + (i - 1) * (B_FACE + g.deckGap)
    Next i
    If g.palletOnly Then
        g.deckY0 = 0: g.deckLen = g.w
    Else
        g.deckY0 = g.bo + g.deckFit / 2#: g.deckLen = g.w - g.deckFit
    End If
    PlanDeckFiller g

    ' Wall frames (sheathed or open)
    If Not g.palletOnly Then
        For i = 1 To g.nVS
            g.vsX(i) = (i - 1) * (g.ODL - M_FACE) / (g.nVS - 1): g.vsF(i) = M_FACE
        Next i
        For i = 1 To g.nRS
            g.rsZ(i) = g.hSkid + (i - 1) * (g.Hside - M_FACE) / (g.nRS - 1): g.rsF(i) = M_FACE
        Next i
        For i = 1 To g.nVE
            g.veY(i) = g.bo + (i - 1) * (g.w - M_FACE) / (g.nVE - 1): g.veF(i) = M_FACE
        Next i
        For i = 1 To g.nRE
            g.reZ(i) = g.hSkid + T_BOARD + (i - 1) * (g.Hend - M_FACE) / (g.nRE - 1): g.reF(i) = M_FACE
        Next i
    End If
    If g.hasLid Then
        For i = 1 To g.nLL
            g.llY(i) = (i - 1) * (g.ODW - M_FACE) / (g.nLL - 1): g.llF(i) = M_FACE
        Next i
        For i = 1 To g.nLX
            g.lxX(i) = (i - 1) * (g.ODL - M_FACE) / (g.nLX - 1): g.lxF(i) = M_FACE
        Next i
        PlanLidJoists g
    ElseIf g.stack And Not g.palletOnly Then
        AddNote g, "Stackable lid is on but the lid material is (none): no lid joists"
    End If
    PlanAllSeams g
    CheckForkAndTier g
End Sub

' Deck gap above DeckGapMax: every gap is g_min except the middle one, which takes one ripped filler board.
Private Sub PlanDeckFiller(ByRef g As CrateGeom)
    Dim k As Long, i As Long, bigGap As Double
    g.hasFiller = False: g.fillerW = 0
    If Not g.gMaxSet Then Exit Sub
    If g.deckGap <= g.gMax + EPS Then Exit Sub
    k = g.nDeck \ 2
    bigGap = g.L - g.nDeck * B_FACE - (g.nDeck - 2) * g.gMin
    If bigGap - 2# * g.gMin < 0.25 - EPS Then
        AddWarn g, "Deck gap " & NumTxt(g.deckGap) & " in is over g_max " & NumTxt(g.gMax) & " in, but a filler would be under 1/4 in wide - no filler board"
        Exit Sub
    End If
    For i = 1 To g.nDeck
        If i <= k Then
            g.deckX(i) = g.bo + (i - 1) * (B_FACE + g.gMin)
        Else
            g.deckX(i) = g.bo + g.L - (g.nDeck - i + 1) * B_FACE - (g.nDeck - i) * g.gMin
        End If
    Next i
    g.hasFiller = True
    g.fillerW = Round(bigGap - 2# * g.gMin, 4)
    g.fillerX = g.deckX(k) + B_FACE + g.gMin
    g.deckGap = g.gMin
    AddNote g, "Deck gap would be " & NumTxt((g.L - g.nDeck * B_FACE) / (g.nDeck - 1)) & " in (over g_max " & NumTxt(g.gMax) & _
        "): gaps set to g_min " & NumTxt(g.gMin) & " with one 2x6 ripped to " & NumTxt(g.fillerW) & " in at mid-length"
End Sub

' Stackable lid: 2x4 joists on edge under the sheet across W, one at each end, intermediates at LidJoistMaxSp.
Private Sub PlanLidJoists(ByRef g As CrateGeom)
    Dim i As Long, span As Double
    g.nJ = 0
    If Not g.stack Then Exit Sub
    span = g.L - T_FRAME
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
    AddNote g, "Stackable lid: " & g.nJ & " 2x4 joists on edge under the sheet add " & NumTxt(JOIST_D) & " in to the wall height"
End Sub

Private Sub CheckForkAndTier(ByRef g As CrateGeom)
    Dim wA As Double, wB As Double, wC As Double, tB As Double, tC As Double
    Dim hasA As Boolean, hasB As Boolean, hasC As Boolean, hasTB As Boolean, hasTC As Boolean, t As Double

    If g.forkGapSet Then
        If g.forkGap < g.forkGapMin - EPS Then
            AddFail g, "skids crowd fork entry: " & g.nSkid & " skids at P_skid_max " & NumTxt(g.pSkid) & " in leave " & _
                NumTxt(g.forkGap) & " in fork gaps, below fork_gap_min " & NumTxt(g.forkGapMin) & " in (" & _
                ShopCellAddr("ForkGapMin") & ") - no skid is dropped: raise P_skid_max, choose a skid build, or engineer it"
        End If
    Else
        AddNote g, "Fork gaps " & NumTxt(g.forkGap) & " in not checked: fork_gap_min (" & ShopCellAddr("ForkGapMin") & ") is blank"
    End If
    If g.nSkid > 3 Then AddNote g, g.nSkid - 1 & " fork gaps of " & NumTxt(g.forkGap) & _
        " in: for a balanced lift about the centre use a symmetric pair (gap k and gap " & g.nSkid & "-k)"
    If g.forkHSet Then
        If g.hSkid < g.forkHMin - EPS Then AddWarn g, "Fork-entry height " & NumTxt(g.hSkid) & " in (" & g.skidBuild & _
            " skid) is below fork_h_min " & NumTxt(g.forkHMin) & " in: forks may not enter - choose a taller skid build (" & ShopCellAddr("SkidBuild") & ")"
    Else
        AddNote g, "Fork-entry height " & NumTxt(g.hSkid) & " in (" & g.skidBuild & ") not checked: fork_h_min (" & ShopCellAddr("ForkHMin") & ") is blank"
    End If

    hasA = ShopNum("TierWA", wA): If wA <= 0 Then hasA = False
    hasB = ShopNum("TierWB", wB): If wB <= 0 Then hasB = False
    hasC = ShopNum("TierWC", wC): If wC <= 0 Then hasC = False
    hasTB = ShopNum("TierTB", tB): If tB <= 0 Then hasTB = False
    hasTC = ShopNum("TierTC", tC): If tC <= 0 Then hasTC = False
    t = g.ts
    If g.hasLid And (g.tl < t Or t = 0) Then t = g.tl
    If Not g.weightSet Then
        g.tier = "A (not checked)"
        AddNote g, "Product weight (" & ShopCellAddr("JobWeight") & ") is blank: tier A (reference) construction, weight not checked"
    ElseIf Not hasA Then
        g.tier = "A (not checked)"
        AddWarn g, "Product weight " & NumTxt(g.weight) & " lb is entered but the tier limit W_A (" & ShopCellAddr("TierWA") & _
            ") is blank: tier A (reference) construction assumed, not checked - enter the tier limits"
    ElseIf g.weight <= wA + EPS Then
        g.tier = "A"
    Else
        AddWarn g, "Product weight " & NumTxt(g.weight) & " lb is over W_A " & NumTxt(wA) & " lb (tier A, the reference construction)"
        If hasC And g.weight > wC + EPS Then
            g.tier = "over C"
            AddFail g, "product weight " & NumTxt(g.weight) & " lb is over W_C " & NumTxt(wC) & " lb: exceeds house style, engineer it"
        ElseIf hasB And g.weight <= wB + EPS Then
            g.tier = "B"
            If g.skidBuild = "2-ply 2x6" Then AddWarn g, "Tier B needs a 3-ply 2x6 or 4x6 flat skid: change Skid build (" & ShopCellAddr("SkidBuild") & ")"
            If Not hasTB Then
                AddWarn g, "Tier B sheathing thickness t_B (" & ShopCellAddr("TierTB") & ") is blank - sheathing not checked"
            ElseIf (g.hasWalls And g.ts < tB - EPS) Or (g.hasLid And g.tl < tB - EPS) Then
                AddWarn g, "Tier B needs sheathing at least t_B " & NumTxt(tB) & " in: choose a thicker wall / lid material (N4 / N5)"
            End If
            AddNote g, "Tier B: confirm a tighter S_str_max (" & ShopCellAddr("SStrMax") & ")"
        ElseIf hasC Then
            g.tier = "C"
            If g.skidBuild <> "4x6 flat" Then AddWarn g, "Tier C needs a 4x6 flat skid (or plies at a tighter P_skid_max): check Skid build (" & ShopCellAddr("SkidBuild") & ")"
            AddWarn g, "Tier C needs 2x6 stringers on edge, which the house-style generator does not build - engineer the base"
            If Not hasTC Then
                AddWarn g, "Tier C sheathing thickness t_C (" & ShopCellAddr("TierTC") & ") is blank - sheathing not checked"
            ElseIf (g.hasWalls And g.ts < tC - EPS) Or (g.hasLid And g.tl < tC - EPS) Then
                AddWarn g, "Tier C needs sheathing at least t_C " & NumTxt(tC) & " in: choose a thicker wall / lid material (N4 / N5)"
            End If
        Else
            g.tier = "over A"
            AddWarn g, "Tier limits W_B / W_C (" & ShopCellAddr("TierWB") & " / " & ShopCellAddr("TierWC") & _
                ") are blank: no heavier construction selected - enter the tier limits"
        End If
    End If
    If g.diagForced Then AddNote g, "Walls (N4) are (none): open 2x4 frames with diagonals in every bay"
End Sub

Public Function ShopCellAddr(ByVal nm As String) As String
    Dim c As Range
    Set c = ShopCell(nm)
    If c Is Nothing Then ShopCellAddr = nm Else ShopCellAddr = c.Address(False, False)
End Function

' ---------------------------------------------------------------- panel seams (rules §3.3)

' Seams splitting [a0, a1] into pieces no longer than maxLen, each on a member centre c(1..nc) (ascending).
Private Function PlanSeams(ByVal a0 As Double, ByVal a1 As Double, ByVal maxLen As Double, ByRef c() As Double, _
    ByVal Nc As Long, ByRef s() As Double, ByRef ns As Long) As Boolean
    Dim st As Double, best As Double, k As Long, found As Boolean
    ns = 0: st = a0
    Do While a1 - st > maxLen + 0.0001
        found = False
        For k = 1 To Nc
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
    ByRef ua() As Double, ByRef nA As Long, ByRef vb() As Double, ByRef nB As Long) As Boolean
    Dim s1() As Double, t1() As Double, s2() As Double, t2() As Double
    Dim n1 As Long, m1 As Long, n2 As Long, m2 As Long, ok1 As Boolean, ok2 As Boolean, k As Long, useFirst As Boolean
    ReDim s1(1 To 20): ReDim t1(1 To 20): ReDim s2(1 To 20): ReDim t2(1 To 20)
    ReDim ua(0 To 21): ReDim vb(0 To 21)
    ok1 = PlanSeams(a0, a1, sl, ca, nca, s1, n1)
    If ok1 Then ok1 = PlanSeams(b0, b1, ss, cb, ncb, t1, m1)
    ok2 = PlanSeams(a0, a1, ss, ca, nca, s2, n2)
    If ok2 Then ok2 = PlanSeams(b0, b1, sl, cb, ncb, t2, m2)
    If Not ok1 And Not ok2 Then
        nA = 1: nB = 1: ua(0) = a0: ua(1) = a1: vb(0) = b0: vb(1) = b1
        Exit Function
    End If
    If ok1 And ok2 Then useFirst = ((n1 + 1) * (m1 + 1) <= (n2 + 1) * (m2 + 1)) Else useFirst = ok1
    If Not useFirst Then
        n1 = n2: m1 = m2
        For k = 1 To 20: s1(k) = s2(k): t1(k) = t2(k): Next k
    End If
    nA = n1 + 1: nB = m1 + 1
    ua(0) = a0: ua(nA) = a1: vb(0) = b0: vb(nB) = b1
    For k = 1 To n1: ua(k) = s1(k): Next k
    For k = 1 To m1: vb(k) = t1(k): Next k
    PlanPanel = True
End Function

Private Sub PlanAllSeams(ByRef g As CrateGeom)
    Dim ca() As Double, cb() As Double, nca As Long, ncb As Long, i As Long, k As Long, ok As Boolean
    Dim zs As String, j As Long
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
        ok = PlanPanel(0, g.ODL, g.hSkid, g.zWallTop, g.wallSL, g.wallSS, ca, nca, cb, ncb, gSideU, gSideNU, gSideV, gSideNV)
        If Not ok Then
            g.sideOver = True
            AddWarn g, "Side wall panel " & NumTxt(g.Hside) & " x " & NumTxt(g.ODL) & " is larger than the " & NumTxt(g.wallSS) & " x " & _
                NumTxt(g.wallSL) & " " & g.wallMat & " sheet and no seam layout lands on the frame: lower S_vert_max / H_rail_max (panel flagged OVER STOCK SIZE)"
        End If
        For k = 1 To gSideNU - 1
            For i = 2 To g.nVS - 1
                If Abs(g.vsX(i) + g.vsF(i) / 2# - gSideU(k)) < 0.000001 Then g.vsF(i) = B_FACE: g.vsX(i) = gSideU(k) - B_FACE / 2#
            Next i
        Next k
        For k = 1 To gSideNV - 1
            For i = 2 To g.nRS - 1
                If Abs(g.rsZ(i) + g.rsF(i) / 2# - gSideV(k)) < 0.000001 Then g.rsF(i) = B_FACE: g.rsZ(i) = gSideV(k) - B_FACE / 2#
            Next i
        Next k
        ' End walls: seams on interior end verticals (Y) / interior end rails (Z)
        nca = 0: ncb = 0
        For i = 2 To g.nVE - 1: nca = nca + 1: ca(nca) = g.veY(i) + g.veF(i) / 2#: Next i
        For i = 2 To g.nRE - 1: ncb = ncb + 1: cb(ncb) = g.reZ(i) + g.reF(i) / 2#: Next i
        ok = PlanPanel(g.bo, g.bo + g.w, g.hSkid + T_BOARD, g.zWallTop, g.wallSL, g.wallSS, ca, nca, cb, ncb, gEndU, gEndNU, gEndV, gEndNV)
        If Not ok Then
            g.endOver = True
            AddWarn g, "End wall panel " & NumTxt(g.w) & " x " & NumTxt(g.Hend) & " is larger than the " & NumTxt(g.wallSS) & " x " & _
                NumTxt(g.wallSL) & " " & g.wallMat & " sheet and no seam layout lands on the frame: lower S_vert_max / H_rail_max (panel flagged OVER STOCK SIZE)"
        End If
        For k = 1 To gEndNU - 1
            For i = 2 To g.nVE - 1
                If Abs(g.veY(i) + g.veF(i) / 2# - gEndU(k)) < 0.000001 Then g.veF(i) = B_FACE: g.veY(i) = gEndU(k) - B_FACE / 2#
            Next i
        Next k
        For k = 1 To gEndNV - 1
            For i = 2 To g.nRE - 1
                If Abs(g.reZ(i) + g.reF(i) / 2# - gEndV(k)) < 0.000001 Then g.reF(i) = B_FACE: g.reZ(i) = gEndV(k) - B_FACE / 2#
            Next i
        Next k
        For k = 1 To gSideNV - 1
            For j = 1 To gEndNV - 1
                If Abs(gSideV(k) - gEndV(j)) < M_FACE - EPS Then zs = zs & IIf(Len(zs) > 0, ", ", "") & NumTxt(gSideV(k)) & "/" & NumTxt(gEndV(j))
            Next j
        Next k
        If Len(zs) > 0 Then AddWarn g, "Side and end wall horizontal panel seams line up at the corners (z " & zs & _
            " in, closer than 3.5 in): rules say they must not - adjust H_rail_max"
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
                NumTxt(g.lidSL) & " " & g.lidMat & " sheet and no seam layout lands on the cleats: lower S_lid_max / S_lid_short_max (panel flagged OVER STOCK SIZE)"
        End If
        For k = 1 To gLidNU - 1
            For i = 2 To g.nLX - 1
                If Abs(g.lxX(i) + g.lxF(i) / 2# - gLidU(k)) < 0.000001 Then g.lxF(i) = B_FACE: g.lxX(i) = gLidU(k) - B_FACE / 2#
            Next i
        Next k
        For k = 1 To gLidNV - 1
            For i = 2 To g.nLL - 1
                If Abs(g.llY(i) + g.llF(i) / 2# - gLidV(k)) < 0.000001 Then g.llF(i) = B_FACE: g.llY(i) = gLidV(k) - B_FACE / 2#
            Next i
        Next k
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
    gMemFace(gMemN) = face: gMemThick(gMemN) = thick: gMemAxis(gMemN) = axis
    gMemMode(gMemN) = mode: gMemScabs(gMemN) = scabs: gMemLift(gMemN) = liftLen: gMemSup(gMemN) = sup
End Sub

Private Sub AddPnl(ByVal group As String, ByVal desc As String, ByVal mat As String, ByVal w As Double, ByVal h As Double, _
    ByVal x1 As Double, ByVal y1 As Double, ByVal z1 As Double, ByVal x2 As Double, ByVal y2 As Double, ByVal z2 As Double, _
    ByVal t As Double, ByVal axis As String, ByVal note As String)
    If gPnlN >= UBound(gPnlDesc) Then Exit Sub
    gPnlN = gPnlN + 1
    gPnlGroup(gPnlN) = group: gPnlDesc(gPnlN) = desc: gPnlMat(gPnlN) = mat: gPnlW(gPnlN) = w: gPnlH(gPnlN) = h
    gPnlX1(gPnlN) = x1: gPnlY1(gPnlN) = y1: gPnlZ1(gPnlN) = z1
    gPnlX2(gPnlN) = x2: gPnlY2(gPnlN) = y2: gPnlZ2(gPnlN) = z2
    gPnlT(gPnlN) = t: gPnlAxis(gPnlN) = axis: gPnlNote(gPnlN) = note
End Sub

Public Function MemLineKey(ByVal i As Long) As String
    MemLineKey = gMemKey(i) & "|" & gMemProf(i) & "|" & Format(gMemCut(i), "0.0000")
End Function

Private Function FrameProf(ByVal face As Double) As String
    If face > M_FACE + 0.001 Then FrameProf = BASE_PROF Else FrameProf = FRAME_PROF
End Function

Private Function SeamTag(ByVal face As Double) As String
    If face > M_FACE + 0.001 Then SeamTag = " at panel seam"
End Function

' Builds the member and panel lists from a computed geometry (no DESIGN FAIL).
Public Sub BuildHouseMembers(ByRef g As CrateGeom)
    Dim i As Long, j As Long, p As Long, s As Long, x As Double, y As Double, z As Double
    Dim fs As Long, sc As Long, yc As Double, xc As Double, prof As String, lift As Double
    gMemN = 0: gPnlN = 0

    ' Skids across W (along Y), plies stacked on Z
    For i = 1 To g.nSkid
        x = g.skidX(i) + B_FACE / 2#
        For p = 1 To g.nPly
            z = (p - 0.5) * g.plyT
            If g.nPly > 1 Then
                AddMem "SkidPly", "Skid", "Skid ply", g.skidProf, x, 0, z, x, g.ODW, z, B_FACE, g.plyT, "Z", "PLY", 0
            Else
                AddMem "Skid", "Skid", "Skid", g.skidProf, x, 0, z, x, g.ODW, z, B_FACE, g.plyT, "Z", "SCAB2", 2
            End If
        Next p
    Next i
    ' Stringers along X on the skids
    z = g.hSkid + T_BOARD / 2#
    For i = 1 To g.nStr
        y = g.strY(i) + B_FACE / 2#
        AddMem "Stringer", "Stringer", "Stringer", BASE_PROF, 0, y, z, g.ODL, y, z, B_FACE, T_BOARD, "Z", "OVER", 0, 0, "SKID"
    Next i
    ' Deck across W on the stringers
    z = g.hSkid + 1.5 * T_BOARD
    For i = 1 To g.nDeck
        x = g.deckX(i) + B_FACE / 2#
        AddMem "Deck", "Deck", "Deck board", BASE_PROF, x, g.deckY0, z, x, g.deckY0 + g.deckLen, z, B_FACE, T_BOARD, "Z", "OVER", 0, 0, "STR"
    Next i
    If g.hasFiller Then
        x = g.fillerX + g.fillerW / 2#
        AddMem "DeckFiller", "DeckFiller", "Deck filler ripped to " & NumTxt(g.fillerW) & " in", BASE_PROF, x, g.deckY0, z, x, _
            g.deckY0 + g.deckLen, z, g.fillerW, T_BOARD, "Z", "OVER", 0, 0, "STR"
    End If
    If g.palletOnly Then Exit Sub

    If g.hasWalls Then sc = 1 Else sc = 2
    ' Side walls (Y = 0 and Y = OD_W): frame in Y 0..1.5 outside the sheathing
    For s = 1 To 2
        If s = 1 Then yc = T_FRAME / 2# Else yc = g.ODW - T_FRAME / 2#
        For j = 1 To g.nRS
            z = g.rsZ(j) + g.rsF(j) / 2#
            If j = 1 Or j = g.nRS Then
                AddMem "SideRail", "SideRail", "Side rail", FRAME_PROF, 0, yc, z, g.ODL, yc, z, M_FACE, T_FRAME, "Y", "SCAB", sc, g.ODL
            Else
                prof = FrameProf(g.rsF(j))
                For i = 1 To g.nVS - 1
                    AddMem "SideMidRail", "SideRail", "Side mid rail piece" & SeamTag(g.rsF(j)), prof, g.vsX(i) + g.vsF(i), yc, z, _
                        g.vsX(i + 1), yc, z, g.rsF(j), T_FRAME, "Y", "SCAB", sc
                Next i
            End If
        Next j
        For i = 1 To g.nVS
            x = g.vsX(i) + g.vsF(i) / 2#
            AddMem "SideVert", "SideVert", "Side vertical" & SeamTag(g.vsF(i)), FrameProf(g.vsF(i)), x, yc, g.rsZ(1) + g.rsF(1), _
                x, yc, g.rsZ(g.nRS), g.vsF(i), T_FRAME, "Y", "SCAB", sc
        Next i
        If g.diag Or g.diagForced Then
            For i = 1 To g.nVS - 1
                For j = 1 To g.nRS - 1
                    If (i + j) Mod 2 = 0 Then
                        AddMem "SideDiag", "Diag", "Side diagonal (angle-cut to bay)", FRAME_PROF, g.vsX(i) + g.vsF(i), yc, g.rsZ(j) + g.rsF(j), _
                            g.vsX(i + 1), yc, g.rsZ(j + 1), M_FACE, T_FRAME, "Y", "SCAB", sc
                    Else
                        AddMem "SideDiag", "Diag", "Side diagonal (angle-cut to bay)", FRAME_PROF, g.vsX(i) + g.vsF(i), yc, g.rsZ(j + 1), _
                            g.vsX(i + 1), yc, g.rsZ(j) + g.rsF(j), M_FACE, T_FRAME, "Y", "SCAB", sc
                    End If
                Next j
            Next i
        End If
    Next s
    ' End walls (X = 0 and X = OD_L): frame in X 0..1.5, between the side sheathing
    For s = 1 To 2
        If s = 1 Then xc = T_FRAME / 2# Else xc = g.ODL - T_FRAME / 2#
        For j = 1 To g.nRE
            z = g.reZ(j) + g.reF(j) / 2#
            If j = 1 Or j = g.nRE Then
                AddMem "EndRail", "EndRail", "End rail", FRAME_PROF, xc, g.bo, z, xc, g.bo + g.w, z, M_FACE, T_FRAME, "X", "SCAB", sc
            Else
                prof = FrameProf(g.reF(j))
                For i = 1 To g.nVE - 1
                    AddMem "EndMidRail", "EndRail", "End mid rail piece" & SeamTag(g.reF(j)), prof, xc, g.veY(i) + g.veF(i), z, _
                        xc, g.veY(i + 1), z, g.reF(j), T_FRAME, "X", "SCAB", sc
                Next i
            End If
        Next j
        For i = 1 To g.nVE
            y = g.veY(i) + g.veF(i) / 2#
            AddMem "EndVert", "EndVert", "End vertical" & SeamTag(g.veF(i)), FrameProf(g.veF(i)), xc, y, g.reZ(1) + g.reF(1), _
                xc, y, g.reZ(g.nRE), g.veF(i), T_FRAME, "X", "SCAB", sc
        Next i
        If g.diag Or g.diagForced Then
            For i = 1 To g.nVE - 1
                For j = 1 To g.nRE - 1
                    If (i + j) Mod 2 = 0 Then
                        AddMem "EndDiag", "Diag", "End diagonal (angle-cut to bay)", FRAME_PROF, xc, g.veY(i) + g.veF(i), g.reZ(j) + g.reF(j), _
                            xc, g.veY(i + 1), g.reZ(j + 1), M_FACE, T_FRAME, "X", "SCAB", sc
                    Else
                        AddMem "EndDiag", "Diag", "End diagonal (angle-cut to bay)", FRAME_PROF, xc, g.veY(i) + g.veF(i), g.reZ(j + 1), _
                            xc, g.veY(i + 1), g.reZ(j) + g.reF(j), M_FACE, T_FRAME, "X", "SCAB", sc
                    End If
                Next j
            Next i
        End If
    Next s
    ' Lid: long cleats along X, cross cleats between them, on top of the sheet; stackable-lid joists under it
    If g.hasLid Then
        z = g.zWallTop + g.tl + T_FRAME / 2#
        For i = 1 To g.nLL
            y = g.llY(i) + g.llF(i) / 2#
            AddMem "LidCleat", "LidCleat", "Lid long cleat" & SeamTag(g.llF(i)), FrameProf(g.llF(i)), 0, y, z, g.ODL, y, z, _
                g.llF(i), T_FRAME, "Z", "SCAB", 1, g.ODL
        Next i
        For j = 1 To g.nLX
            x = g.lxX(j) + g.lxF(j) / 2#
            For i = 1 To g.nLL - 1
                AddMem "LidCross", "LidCross", "Lid cross cleat" & SeamTag(g.lxF(j)), FrameProf(g.lxF(j)), x, g.llY(i) + g.llF(i), z, _
                    x, g.llY(i + 1), z, g.lxF(j), T_FRAME, "Z", "SCAB", 1
            Next i
        Next j
        z = g.zClearTop + JOIST_D / 2#
        For i = 1 To g.nJ
            x = g.jX(i) + T_FRAME / 2#
            AddMem "LidJoist", "LidJoist", "Lid joist on edge", FRAME_PROF, x, g.bo, z, x, g.bo + g.w, z, JOIST_D, T_FRAME, "X", "SCAB", 2
        Next i
    End If
    BuildPanels g
End Sub

Private Function PieceNote(ByVal over As Boolean, ByVal nu As Long, ByVal nv As Long) As String
    If over Then
        PieceNote = "OVER STOCK SIZE - needs seam"
    ElseIf nu * nv > 1 Then
        PieceNote = "seamed: " & nu * nv & " pieces, seams on 2x6 frame members"
    End If
End Function

Private Sub BuildPanels(ByRef g As CrateGeom)
    Dim s As Long, a As Long, b As Long, yc As Double, xc As Double, d As String, nt As String
    If g.hasWalls Then
        nt = PieceNote(g.sideOver, gSideNU, gSideNV)
        If gSideNU * gSideNV > 1 Then d = "Side wall piece" Else d = "Side wall"
        For s = 1 To 2
            If s = 1 Then yc = T_FRAME + g.ts / 2# Else yc = g.ODW - T_FRAME - g.ts / 2#
            For a = 1 To gSideNU
                For b = 1 To gSideNV
                    AddPnl "PanelSide", d, g.wallMat, gSideV(b) - gSideV(b - 1), gSideU(a) - gSideU(a - 1), _
                        gSideU(a - 1), yc, gSideV(b - 1), gSideU(a), yc, gSideV(b), g.ts, "Y", nt
                Next b
            Next a
        Next s
        nt = PieceNote(g.endOver, gEndNU, gEndNV)
        If gEndNU * gEndNV > 1 Then d = "End wall piece" Else d = "End wall"
        For s = 1 To 2
            If s = 1 Then xc = T_FRAME + g.ts / 2# Else xc = g.ODL - T_FRAME - g.ts / 2#
            For a = 1 To gEndNU
                For b = 1 To gEndNV
                    AddPnl "PanelEnd", d, g.wallMat, gEndU(a) - gEndU(a - 1), gEndV(b) - gEndV(b - 1), _
                        xc, gEndU(a - 1), gEndV(b - 1), xc, gEndU(a), gEndV(b), g.ts, "X", nt
                Next b
            Next a
        Next s
    End If
    If g.hasLid Then
        nt = PieceNote(g.lidOver, gLidNU, gLidNV)
        If gLidNU * gLidNV > 1 Then d = "Lid panel piece" Else d = "Lid panel"
        For a = 1 To gLidNU
            For b = 1 To gLidNV
                AddPnl "PanelLid", d, g.lidMat, gLidU(a) - gLidU(a - 1), gLidV(b) - gLidV(b - 1), _
                    gLidU(a - 1), gLidV(b - 1), g.zWallTop + g.tl / 2#, gLidU(a), gLidV(b), g.zWallTop + g.tl / 2#, g.tl, "Z", nt
            Next b
        Next a
    End If
End Sub

' ---------------------------------------------------------------- BOM

' Groups identical members into BOM lines (first-appearance order), runs the splice planner on each,
' then merges identical plain cuts across assemblies. Output: Splices gOut* / gPan*.
Public Sub PlanHouseBom(ByRef g As CrateGeom)
    Dim d As Object, order() As String, first() As Long, cnt() As Long, n As Long, i As Long, j As Long, k As String
    Dim sup() As Double, nSup As Long, supName As String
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
    For j = 1 To n
        i = first(j)
        nSup = 0: ReDim sup(1 To 60): supName = ""
        If gMemSup(i) = "SKID" Then
            For nSup = 1 To g.nSkid: sup(nSup) = g.skidX(nSup) + B_FACE / 2#: Next nSup
            nSup = g.nSkid: supName = "skid"
        ElseIf gMemSup(i) = "STR" Then
            For nSup = 1 To g.nStr: sup(nSup) = g.strY(nSup) + B_FACE / 2# - g.deckY0: Next nSup
            nSup = g.nStr: supName = "stringer"
        End If
        PlanLine order(j), gMemDesc(i), gMemProf(i), gMemCut(i), cnt(j), gMemMode(i), gMemScabs(i), sup, nSup, supName, gMemLift(i), g.nPly, _
            (gMemGroup(i) <> "DeckFiller")
    Next j
    MergeOutLines
End Sub

' Sheathing-to-frame nail count: one row per frame member (rails, verticals, mid-rail pieces, lid cleats),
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

