Option Explicit

' Shop-standard INPUT cells (Designer, names below) and the planner for members longer than stock:
' longer stock first, then (skids) a laminated built-up skid, then one scabbed butt splice per member.
' A blank INPUT cell is never guessed: the design shows a warning until the shop standard is entered.

Public Const SHOP_NAMES As String = "GroundClear,BaseNailSpacing,ScabLenFactor,GussetThick,SpliceFastPerSide," & _
    "SpliceFastType,SpliceKeepOut,SpliceStagger,LiftPoints,LamLayerProf"

Public gOutN As Long
Public gOutDesc(1 To 90) As String
Public gOutProf(1 To 90) As String
Public gOutCut(1 To 90) As Double
Public gOutQty(1 To 90) As Long
Public gOutNote(1 To 90) As String
Public gPanN As Long
Public gPanDesc(1 To 12) As String
Public gPanMat(1 To 12) As String
Public gPanW(1 To 12) As Double
Public gPanH(1 To 12) As Double
Public gPanQty(1 To 12) As Long
Public gPanNote(1 To 12) As String
Public gSpliceTotal As Long
Public gSpWarn As String

Private gOvr As Object
Private gJoint As Object
Private gSpNo As Long
Private gScabF As Double, gScabSet As Boolean
Private gGusT As Double, gGusSet As Boolean, gGusMat As String
Private gLift As Double, gLiftSet As Boolean
Private gLamLen(1 To 8, 1 To 12) As Double
Private gLamM As Long, gLamN As Long

' ---------------------------------------------------------------- INPUT cells

' Test-only values used while an INPUT cell is blank ("Name=value;Name=value"). Held in memory only,
' never written to the workbook; SetTestInputOverrides "" clears them.
Public Sub SetTestInputOverrides(ByVal spec As String)
    Dim parts As Variant, i As Long, p As Long
    Set gOvr = CreateObject("Scripting.Dictionary")
    gOvr.CompareMode = 1
    If Len(Trim$(spec)) = 0 Then Exit Sub
    parts = Split(spec, ";")
    For i = 0 To UBound(parts)
        p = InStr(parts(i), "=")
        If p > 1 Then gOvr(Trim$(Left$(parts(i), p - 1))) = Trim$(Mid$(parts(i), p + 1))
    Next i
End Sub

Public Function ShopCell(ByVal nm As String) As Range
    On Error Resume Next
    Set ShopCell = ThisWorkbook.Names(nm).RefersToRange
    On Error GoTo 0
End Function

Public Function ShopText(ByVal nm As String) As String
    Dim c As Range, v As String
    Set c = ShopCell(nm)
    If Not c Is Nothing Then v = Trim$(CStr(c.Value & ""))
    If Len(v) = 0 And Not gOvr Is Nothing Then
        If gOvr.Exists(nm) Then v = CStr(gOvr(nm))
    End If
    ShopText = v
End Function

Public Function ShopNum(ByVal nm As String, ByRef v As Double) As Boolean
    Dim t As String
    v = 0
    t = ShopText(nm)
    If Len(t) > 0 And IsNumeric(t) Then v = Val(t): ShopNum = True
End Function

' "Label (AH14)" for messages; the label sits in column AD of the INPUT row.
Public Function ShopLabel(ByVal nm As String) As String
    Dim c As Range
    Set c = ShopCell(nm)
    If c Is Nothing Then
        ShopLabel = nm
    Else
        ShopLabel = CStr(c.Worksheet.Cells(c.row, 30).Value & "") & " (" & c.Address(False, False) & ")"
    End If
End Function

Public Sub LoadShopInputs(ByRef g As CrateGeom)
    g.gcSet = ShopNum("GroundClear", g.gc)
    If g.gc < 0 Then g.gcSet = False
    g.nailSet = ShopNum("BaseNailSpacing", g.nailSp)
    If g.nailSp <= 0 Then g.nailSet = False
    g.koSet = ShopNum("SpliceKeepOut", g.ko)
    If g.ko < 0 Then g.koSet = False
    g.stagSet = ShopNum("SpliceStagger", g.stag)
    If g.stag < 0 Then g.stagSet = False
    g.lamProf = LCase$(Replace(ShopText("LamLayerProf"), " ", ""))
End Sub

' ---------------------------------------------------------------- laminated skid

' Called from ComputeCrateGeom once the base length Ab is known. A skid longer than its longest stock is
' built up from LamLayerProf layers on edge (layer face = skid height), layers side by side until at
' least as wide as the skid, each layer cut into equal pieces with the joints of adjacent layers
' staggered by SpliceStagger. Needs LamLayerProf and SpliceStagger; otherwise the skid is spliced.
Public Sub PlanLaminatedSkid(ByRef g As CrateGeom)
    Dim ls As Double, lp As Double, t As Double, n As Long
    g.lamSkid = False: g.lamN = 0: g.lamT = 0
    gLamM = 0: gLamN = 0
    ls = MaxStockLen(g.stringerProf)
    If ls <= 0 Then ls = MAX_STOCK_LEN
    If g.Ab <= ls + 0.0001 Then Exit Sub
    If Len(g.lamProf) = 0 Then Exit Sub
    lp = MaxStockLen(g.lamProf)
    If lp <= 0 Then
        AddWarn g, "Laminated skid layer profile " & g.lamProf & " has no active stock - skids are spliced instead"
        Exit Sub
    End If
    t = ProfThick(g.lamProf)
    If Abs(ProfFace(g.lamProf) - g.strT) > 0.01 Then
        AddWarn g, "Laminated skid layer " & g.lamProf & " (" & NumTxt(ProfFace(g.lamProf)) & " in on edge) does not match the " & _
            g.stringerProf & " skid height " & NumTxt(g.strT) & " in - skids are spliced instead"
        Exit Sub
    End If
    If Not g.stagSet Then
        AddWarn g, "Laminated skid needs " & ShopLabel("SpliceStagger") & " for the layer joints - enter the shop standard; skids are spliced instead"
        Exit Sub
    End If
    n = -Int(-(ProfFace(g.stringerProf) / t) + 0.000001)
    If n < 2 Then n = 2
    If n > 8 Then n = 8
    If Not LamLayout(g.Ab, lp, n, g.stag, IIf(g.koSet, g.ko, 0)) Then
        AddWarn g, "Skid " & NumTxt(g.Ab) & " in cannot be laminated from " & NumTxt(lp) & " in " & g.lamProf & _
            " with joints staggered " & NumTxt(g.stag) & " in - skids are spliced instead"
        Exit Sub
    End If
    g.lamSkid = True: g.lamN = n: g.lamT = t
    g.strF = n * t
    AddWarn g, "Skid " & NumTxt(g.Ab) & " in is longer than the " & NumTxt(ls) & " in " & g.stringerProf & _
        " stock: laminated skid, " & n & " x " & g.lamProf & " on edge (" & NumTxt(g.strF) & " x " & NumTxt(g.strT) & _
        " in), " & gLamM & " pieces per layer, layer joints staggered " & NumTxt(g.stag) & " in"
End Sub

Private Function LamLayout(ByVal L As Double, ByVal lp As Double, ByVal n As Long, ByVal st As Double, ByVal ko As Double) As Boolean
    Dim m As Long, m0 As Long, j As Long, k As Long, off As Double, u As Double, prevU As Double, ok As Boolean
    m0 = -Int(-L / lp)
    If m0 < 2 Then m0 = 2
    For m = m0 To m0 + 3
        If m > 12 Then Exit For
        ok = (L / m >= 2# * st - 0.0001)
        For j = 1 To n
            off = (j - (n + 1) / 2#) * st
            prevU = 0
            For k = 1 To m
                If k < m Then u = Round((k * L / m + off) * 8, 0) / 8 Else u = L
                If u - prevU > lp + 0.0001 Or u - prevU <= 0 Then ok = False
                If k < m And (u < ko - 0.0001 Or u > L - ko + 0.0001) Then ok = False
                gLamLen(j, k) = u - prevU
                prevU = u
            Next k
        Next j
        If ok Then
            gLamM = m: gLamN = n
            LamLayout = True
            Exit Function
        End If
    Next m
End Function

Public Function LamPieceCount() As Long
    LamPieceCount = gLamM
End Function

Public Function LamPieceLen(ByVal layer As Long, ByVal k As Long) As Double
    LamPieceLen = gLamLen(layer, k)
End Function

' ---------------------------------------------------------------- BOM planner

Public Sub SpliceBegin()
    gOutN = 0: gPanN = 0: gSpliceTotal = 0: gSpWarn = "": gSpNo = 0
    Set gJoint = CreateObject("Scripting.Dictionary")
    gScabSet = ShopNum("ScabLenFactor", gScabF)
    If gScabF <= 0 Then gScabSet = False
    gGusSet = ShopNum("GussetThick", gGusT)
    If gGusT <= 0 Then gGusSet = False
    gLiftSet = ShopNum("LiftPoints", gLift)
    If gLift <= 0 Then gLiftSet = False
    gGusMat = ""
    If gGusSet Then gGusMat = GussetMaterial(gGusT)
End Sub

' True when member idx of BOM line key was spliced; u = joint distance from the member start.
Public Function SpliceJoint(ByVal key As String, ByVal idx As Long, ByRef u As Double, ByRef id As String) As Boolean
    Dim v As Variant
    If gJoint Is Nothing Or Len(key) = 0 Then Exit Function
    If Not gJoint.Exists(key & "#" & idx) Then Exit Function
    v = gJoint(key & "#" & idx)
    u = v(0): id = v(1)
    SpliceJoint = True
End Function

Private Sub AddSpWarn(ByVal msg As String)
    gSpWarn = gSpWarn & IIf(Len(gSpWarn) > 0, " | ", "") & msg
End Sub

Private Sub OutL(ByVal desc As String, ByVal prof As String, ByVal cut As Double, ByVal qty As Long, ByVal note As String)
    If qty <= 0 Or gOutN >= UBound(gOutDesc) Then Exit Sub
    gOutN = gOutN + 1
    gOutDesc(gOutN) = desc: gOutProf(gOutN) = prof: gOutCut(gOutN) = cut: gOutQty(gOutN) = qty: gOutNote(gOutN) = note
End Sub

Public Sub OutPanel(ByVal desc As String, ByVal mat As String, ByVal w As Double, ByVal h As Double, ByVal qty As Long, ByVal note As String)
    If qty <= 0 Or gPanN >= UBound(gPanDesc) Then Exit Sub
    gPanN = gPanN + 1
    gPanDesc(gPanN) = desc: gPanMat(gPanN) = mat: gPanW(gPanN) = w: gPanH(gPanN) = h: gPanQty(gPanN) = qty: gPanNote(gPanN) = note
End Sub

Private Function GussetMaterial(ByVal t As Double) As String
    Dim st As Worksheet, r As Long, nm As String, alt As String
    On Error Resume Next
    Set st = ThisWorkbook.Worksheets("Stock Sheets")
    On Error GoTo 0
    If st Is Nothing Then Exit Function
    For r = 5 To 54
        nm = Trim$(CStr(st.Cells(r, 1).Value & ""))
        If Len(nm) > 0 And UCase$(Trim$(CStr(st.Cells(r, 4).Value & ""))) = "YES" Then
            If Abs(PanelThick(nm) - t) < 0.02 Then
                If LCase$(Left$(nm, 7)) = "plywood" Then GussetMaterial = nm: Exit Function
                If Len(alt) = 0 Then alt = nm
            End If
        End If
    Next r
    GussetMaterial = alt
End Function

' Skids and floor headers always take solid-lumber scabs; lighter members take plywood gussets when
' GussetThick is set.
Private Function IsHeavy(ByVal key As String) As Boolean
    IsHeavy = (key = "Stringer" Or key = "BottomEnd")
End Function

' The outer face of these members is covered by the wall sheathing lap, so no side scab can go there.
Private Function IsPerimeter(ByRef g As CrateGeom, ByVal key As String, ByVal i As Long, ByVal n As Long) As Boolean
    If i <> 1 And i <> n Then Exit Function
    If g.palletOnly Or Not g.hasWalls Then Exit Function
    Select Case key
        Case "Stringer": IsPerimeter = g.lapLong
        Case "BottomEnd": IsPerimeter = g.lapShort
        Case "TopDeck": IsPerimeter = True
    End Select
End Function

' Axis and start position of a BOM line's members, used to map keep-out features onto the member.
Private Sub MemberAxis(ByRef g As CrateGeom, ByVal key As String, ByRef ax As String, ByRef st As Double, ByRef isBase As Boolean)
    ax = "": st = 0: isBase = False
    Select Case key
        Case "Stringer": ax = "A": st = g.bOff: isBase = True
        Case "TopDeck"
            isBase = True
            If g.palletOnly Then ax = "B": st = 0 Else ax = "A": st = g.bOff
        Case "BottomDeck", "BottomEnd": ax = "B": st = g.bOff: isBase = True
        Case "BottomRail", "TopRail": ax = IIf(g.longIsX, "A", "B"): st = g.s + g.d
        Case "BottomStile", "TopStile", "EndCleat": ax = IIf(g.longIsX, "B", "A"): st = g.s + g.f
        Case "LidBrace": ax = "B": st = g.s + g.d
    End Select
End Sub

Private Sub AddKO(ByRef lo() As Double, ByRef hi() As Double, ByRef n As Long, ByVal a As Double, ByVal b As Double)
    n = n + 1
    ReDim Preserve lo(1 To n): ReDim Preserve hi(1 To n)
    lo(n) = a: hi(n) = b
End Sub

' Keep-out intervals along the member (distance from its start): load points (product edges, base
' members), lift / tie-down points (members along the long axis) and fork-entry openings (gaps between
' skids, base members across them); each widened by the keep-out distance.
Private Function BuildKeepOuts(ByRef g As CrateGeom, ByVal key As String, ByVal ko As Double, _
    ByRef lo() As Double, ByRef hi() As Double, ByRef why As String) As Long
    Dim ax As String, st As Double, isBase As Boolean, n As Long, j As Long
    Dim c0 As Double, pa As Double, pb As Double, bj As Double, bk As Double
    MemberAxis g, key, ax, st, isBase
    If Len(ax) = 0 Then Exit Function
    If g.palletOnly Then c0 = 0 Else c0 = g.s + g.d
    If isBase Then
        pa = IIf(g.longIsX, g.prodL, g.prodW): pb = IIf(g.longIsX, g.prodW, g.prodL)
        If ax = "A" Then
            AddKO lo, hi, n, c0 + g.gap - st - ko, c0 + g.gap - st + ko
            AddKO lo, hi, n, c0 + g.gap + pa - st - ko, c0 + g.gap + pa - st + ko
        Else
            AddKO lo, hi, n, c0 + g.gap - st - ko, c0 + g.gap - st + ko
            AddKO lo, hi, n, c0 + g.gap + pb - st - ko, c0 + g.gap + pb - st + ko
        End If
        why = "load points"
    End If
    If ax = "A" And gLiftSet Then
        AddKO lo, hi, n, gLift - st - ko, gLift - st + ko
        AddKO lo, hi, n, g.A - gLift - st - ko, g.A - gLift - st + ko
        why = why & IIf(Len(why) > 0, ", ", "") & "lift / tie-down points"
    End If
    If isBase And ax = "B" And g.stringerQty >= 2 Then
        For j = 1 To g.stringerQty - 1
            bj = g.bOff + SpacedY(j, g.stringerQty, g.Bb, g.strF) + g.strF / 2#
            bk = g.bOff + SpacedY(j + 1, g.stringerQty, g.Bb, g.strF) - g.strF / 2#
            AddKO lo, hi, n, bj - st - ko, bk - st + ko
        Next j
        why = why & IIf(Len(why) > 0, ", ", "") & "fork openings"
    End If
    BuildKeepOuts = n
End Function

' Legal joint nearest the member center on a 1/8 in grid; avoid >= 0 also demands |u - avoid| >= minDist.
Private Function FindJoint(ByVal lo As Double, ByVal hi As Double, ByVal center As Double, _
    ByRef klo() As Double, ByRef khi() As Double, ByVal nK As Long, _
    ByVal avoid As Double, ByVal minDist As Double, ByRef best As Double) As Boolean
    Dim u As Double, k As Long, ok As Boolean, bestD As Double
    bestD = 1E+99
    u = -Int(-lo * 8 - 0.000001) / 8
    Do While u <= hi + 0.000001
        ok = True
        For k = 1 To nK
            If u > klo(k) + 0.000001 And u < khi(k) - 0.000001 Then ok = False: Exit For
        Next k
        If ok And avoid >= 0 Then ok = (Abs(u - avoid) >= minDist - 0.000001)
        If ok And Abs(u - center) < bestD - 0.000001 Then bestD = Abs(u - center): best = u: FindJoint = True
        u = u + 0.125
    Loop
End Function

' One Designer lumber line: fits stock -> unchanged; laminated skid; else one splice per member.
Public Sub PlanLine(ByRef g As CrateGeom, ByVal key As String, ByVal desc As String, ByVal prof As String, _
    ByVal cut As Double, ByVal qty As Long)
    Dim ls As Double
    If qty <= 0 Or Len(prof) = 0 Then Exit Sub
    ls = MaxStockLen(prof)
    If ls <= 0 Then ls = MAX_STOCK_LEN
    If cut <= ls + 0.0001 Then
        OutL desc, prof, cut, qty, ""
    ElseIf key = "Stringer" And g.lamSkid Then
        EmitLaminated g, desc, qty
    Else
        PlanSplice g, key, desc, prof, cut, qty, ls
    End If
End Sub

Private Sub EmitLaminated(ByRef g As CrateGeom, ByVal desc As String, ByVal qty As Long)
    Dim lens As Object, j As Long, k As Long, kk As Variant, key As String, arr() As Double, i As Long, t As Double
    Set lens = CreateObject("Scripting.Dictionary")
    For j = 1 To gLamN
        For k = 1 To gLamM
            key = Format(gLamLen(j, k), "0.000")
            lens(key) = lens(key) + 1
        Next k
    Next j
    ReDim arr(0 To lens.Count - 1)
    i = 0
    For Each kk In lens.Keys
        arr(i) = Val(kk): i = i + 1
    Next kk
    For i = 0 To UBound(arr) - 1
        For j = i + 1 To UBound(arr)
            If arr(j) > arr(i) Then t = arr(i): arr(i) = arr(j): arr(j) = t
        Next j
    Next i
    For i = 0 To UBound(arr)
        OutL "Laminated skid layer " & g.lamProf & " (" & gLamN & "-ply, replaces " & g.stringerProf & ")", g.lamProf, arr(i), _
            lens(Format(arr(i), "0.000")) * qty, "LAM: " & gLamM & " pcs/layer, joints staggered " & NumTxt(g.stag) & " in"
    Next i
End Sub

Private Sub PlanSplice(ByRef g As CrateGeom, ByVal key As String, ByVal desc As String, ByVal prof As String, _
    ByVal cut As Double, ByVal qty As Long, ByVal ls As Double)
    Dim missing As String, depth As Double, scab As Double, solid As Boolean, n As Long
    Dim lo As Double, hi As Double, a As Double, b As Double, haveA As Boolean, haveB As Boolean
    Dim klo() As Double, khi() As Double, nK As Long, why As String
    Dim i As Long, rank As Long, nA As Long, nB As Long, nF As Long, idsA As String, idsB As String, u As Double
    Dim failWhy As String, nPer As Long

    If Not gScabSet Then missing = missing & ", " & ShopLabel("ScabLenFactor")
    If Not g.koSet Then missing = missing & ", " & ShopLabel("SpliceKeepOut")
    If qty > 1 And Not g.stagSet Then missing = missing & ", " & ShopLabel("SpliceStagger")
    If Len(missing) > 0 Then
        n = SplicePieces(prof, cut)
        OutL desc & " (splice: " & n & " pcs each)", prof, Round(cut / n, 3), qty * n, "splice not designed"
        AddSpWarn SpliceMsg(desc, prof, cut) & " - splice detail not designed: enter " & Mid$(missing, 3)
        Exit Sub
    End If
    If cut > 2# * ls + 0.0001 Then
        OutL desc & " [needs longer stock]", prof, cut, qty, "over 2 x stock: one splice cannot cover it"
        AddSpWarn desc & " (" & prof & ") is " & NumTxt(cut) & " in: needs longer stock - one splice per member covers at most 2 x " & NumTxt(ls) & " in"
        Exit Sub
    End If

    depth = ProfFace(prof)
    solid = IsHeavy(key) Or Not gGusSet Or Len(gGusMat) = 0
    scab = Round(gScabF * depth * 8, 0) / 8
    lo = cut - ls
    If g.ko > lo Then lo = g.ko
    If scab / 2# > lo Then lo = scab / 2#
    hi = ls
    If cut - g.ko < hi Then hi = cut - g.ko
    If cut - scab / 2# < hi Then hi = cut - scab / 2#
    nK = BuildKeepOuts(g, key, g.ko, klo, khi, why)
    haveA = FindJoint(lo, hi, cut / 2#, klo, khi, nK, -1, 0, a)
    If haveA And qty > 1 Then haveB = FindJoint(lo, hi, cut / 2#, klo, khi, nK, a, g.stag, b)

    rank = 0
    For i = 1 To qty
        If IsPerimeter(g, key, i, qty) Then
            nF = nF + 1: nPer = nPer + 1
        Else
            rank = rank + 1
            If rank Mod 2 = 1 And haveA Then
                gSpNo = gSpNo + 1: nA = nA + 1
                idsA = idsA & IIf(Len(idsA) > 0, ",", "") & "SP" & gSpNo
                gJoint(key & "#" & i) = Array(a, "SP" & gSpNo)
            ElseIf rank Mod 2 = 0 And haveB Then
                gSpNo = gSpNo + 1: nB = nB + 1
                idsB = idsB & IIf(Len(idsB) > 0, ",", "") & "SP" & gSpNo
                gJoint(key & "#" & i) = Array(b, "SP" & gSpNo)
            Else
                nF = nF + 1
            End If
        End If
    Next i

    If nA > 0 Then
        OutL desc & " pc 1/2 (spliced)", prof, a, nA, idsA & " joint @ " & NumTxt(a) & " in"
        OutL desc & " pc 2/2 (spliced)", prof, cut - a, nA, idsA & " joint @ " & NumTxt(a) & " in"
    End If
    If nB > 0 Then
        OutL desc & " pc 1/2 (spliced)", prof, b, nB, idsB & " joint @ " & NumTxt(b) & " in"
        OutL desc & " pc 2/2 (spliced)", prof, cut - b, nB, idsB & " joint @ " & NumTxt(b) & " in"
    End If
    If nA + nB > 0 Then
        If solid Then
            OutL "Splice scab " & prof & " (" & desc & ")", prof, scab, 2 * (nA + nB), "both faces, centered on joint " & _
                idsA & IIf(Len(idsA) > 0 And Len(idsB) > 0, ",", "") & idsB
        Else
            OutPanel "Splice gusset (" & desc & ")", gGusMat, scab, depth, 2 * (nA + nB), "both faces, centered on joint " & _
                idsA & IIf(Len(idsA) > 0 And Len(idsB) > 0, ",", "") & idsB
        End If
        gSpliceTotal = gSpliceTotal + nA + nB
        AddSpWarn desc & " (" & prof & ") is " & NumTxt(cut) & " in, longer than the " & NumTxt(ls) & " in stock - spliced: " & _
            (nA + nB) & " member(s), one butt joint each at " & NumTxt(a) & IIf(nB > 0, " / " & NumTxt(b), "") & " in (" & _
            idsA & IIf(nB > 0, "," & idsB, "") & "), " & IIf(solid, "solid " & prof & " scabs", gGusMat & " gussets") & _
            " " & NumTxt(scab) & " in long on both faces"
    End If
    If nF > 0 Then
        If nPer > 0 Then failWhy = nPer & " perimeter member(s) have their outer face under the sheathing lap"
        If nF > nPer Then
            failWhy = failWhy & IIf(Len(failWhy) > 0, "; ", "") & (nF - nPer) & " member(s) have no joint spot " & _
                IIf(Len(why) > 0, "clear of " & why & " and ", "") & "within the keep-out (" & NumTxt(g.ko) & " in)" & _
                IIf(qty > 1, " with " & NumTxt(g.stag) & " in stagger", "")
        End If
        OutL desc & " [needs longer stock]", prof, cut, nF, "no legal splice"
        AddSpWarn desc & " (" & prof & ") is " & NumTxt(cut) & " in: " & nF & " of " & qty & " member(s) needs longer stock - " & failWhy
    End If
End Sub
