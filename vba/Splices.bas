Option Explicit

' Shop-standard INPUT cells (Designer, names below) and the planner for members longer than stock.
' House style (pack 5): a multi-ply skid staggers one butt joint per ply (plies overlap the joints, no
' scab); a 4x6 skid takes one butt joint with solid scabs on both faces; stringers and deck boards take
' one butt joint centred over a support (skid / stringer) with adjacent joints staggered; frame members
' (rails, lid cleats) take one scabbed butt joint - one scab on the outer face when the sheathing covers
' the inner face. A blank INPUT cell is never guessed: the design shows a warning until it is entered.

Public Const SHOP_NAMES As String = "ScabLenFactor,GussetThick,SpliceFastPerSide,SpliceFastType,SpliceKeepOut," & _
    "SpliceStagger,LiftPoints"
Public Const RETIRED_SHOP_NAMES As String = "GroundClear,BaseNailSpacing,LamLayerProf"

Public gOutN As Long
Public gOutDesc(1 To 120) As String
Public gOutBase(1 To 120) As String
Public gOutProf(1 To 120) As String
Public gOutCut(1 To 120) As Double
Public gOutQty(1 To 120) As Long
Public gOutNote(1 To 120) As String
Public gOutPlain(1 To 120) As Boolean
Public gPanN As Long
Public gPanDesc(1 To 40) As String
Public gPanMat(1 To 40) As String
Public gPanW(1 To 40) As Double
Public gPanH(1 To 40) As Double
Public gPanQty(1 To 40) As Long
Public gPanNote(1 To 40) As String
Public gSpliceTotal As Long
Public gJointTotal As Long
Public gSpWarn As String

Private gOvr As Object
Private gJoint As Object
Private gSpNo As Long
Private gScabF As Double, gScabSet As Boolean
Private gGusT As Double, gGusSet As Boolean, gGusMat As String
Private gLift As Double, gLiftSet As Boolean
Private gKo As Double, gKoSet As Boolean
Private gStag As Double, gStagSet As Boolean
Private mG As Double                 ' joint / scab grid per inch: 8 (1/8 in) or 1 / CutRound (Rev AB)

' ---------------------------------------------------------------- INPUT cells

' Test-only INPUT values ("Name=value;Name=value"), held in memory only and never written to the
' workbook; while set they take precedence over the cell. SetTestInputOverrides "" clears them.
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

' Wall / lid sheathing names must be absolute. A row-relative name ($N4) follows the active cell.
Public Function SheathFixedAddr(ByVal nm As String) As String
    Select Case LCase$(Trim$(nm))
        Case "opt_wallsheath": SheathFixedAddr = "$N$4"
        Case "opt_lidsheath": SheathFixedAddr = "$N$5"
    End Select
End Function

Private Function HasAbsAddr(ByVal refers As String, ByVal addr As String) As Boolean
    Dim u As String, p As Long, n As Long, ch As String
    u = Replace(LCase$(refers), " ", "")
    addr = LCase$(addr)
    n = Len(addr)
    p = InStr(u, addr)
    Do While p > 0
        If p + n - 1 >= Len(u) Then HasAbsAddr = True: Exit Function
        ch = Mid$(u, p + n, 1)
        If ch < "0" Or ch > "9" Then HasAbsAddr = True: Exit Function
        p = InStr(p + 1, u, addr)
    Loop
End Function

' True when the name's RefersTo contains the absolute address ($N$4, not $N4).
Public Function SheathNameIsAbsolute(ByVal nm As String) As Boolean
    Dim addr As String, refers As String
    addr = SheathFixedAddr(nm)
    If Len(addr) = 0 Then SheathNameIsAbsolute = True: Exit Function
    On Error Resume Next
    refers = CStr(ThisWorkbook.Names(nm).RefersTo & "")
    On Error GoTo 0
    SheathNameIsAbsolute = HasAbsAddr(refers, addr)
End Function

' Recreate opt_WallSheath / opt_LidSheath as absolute references to Designer!N4 / N5.
Public Sub EnsureAbsoluteSheathNames()
    Dim pair As Variant, nm As String, addr As String
    For Each pair In Array(Array("opt_WallSheath", "$N$4"), Array("opt_LidSheath", "$N$5"))
        nm = CStr(pair(0)): addr = CStr(pair(1))
        On Error Resume Next
        ThisWorkbook.Names(nm).Delete
        Err.Clear
        ThisWorkbook.Names.Add Name:=nm, RefersTo:="='Designer Calculator'!" & addr
        On Error GoTo 0
    Next pair
End Sub

Public Function ShopCell(ByVal nm As String) As Range
    Dim addr As String
    addr = SheathFixedAddr(nm)
    ' A relative name resolves against the active cell (row 3 reads N6). Always read N4 / N5 directly.
    If Len(addr) > 0 Then
        If Not SheathNameIsAbsolute(nm) Then
            On Error Resume Next
            Set ShopCell = ThisWorkbook.Worksheets("Designer Calculator").Range(addr)
            On Error GoTo 0
            Exit Function
        End If
    End If
    On Error Resume Next
    Set ShopCell = ThisWorkbook.Names(nm).RefersToRange
    On Error GoTo 0
End Function

Public Function ShopText(ByVal nm As String) As String
    Dim c As Range
    If Not gOvr Is Nothing Then
        If gOvr.Exists(nm) Then ShopText = CStr(gOvr(nm)): Exit Function
    End If
    Set c = ShopCell(nm)
    If Not c Is Nothing Then ShopText = Trim$(CStr(c.Value & ""))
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

' ---------------------------------------------------------------- BOM planner

Public Sub SpliceBegin()
    gOutN = 0: gPanN = 0: gSpliceTotal = 0: gJointTotal = 0: gSpWarn = "": gSpNo = 0
    Set gJoint = CreateObject("Scripting.Dictionary")
    gScabSet = ShopNum("ScabLenFactor", gScabF)
    If gScabF <= 0 Then gScabSet = False
    gGusSet = ShopNum("GussetThick", gGusT)
    If gGusT <= 0 Then gGusSet = False
    gLiftSet = ShopNum("LiftPoints", gLift)
    If gLift <= 0 Then gLiftSet = False
    gKoSet = ShopNum("SpliceKeepOut", gKo)
    If gKo < 0 Then gKoSet = False
    gStagSet = ShopNum("SpliceStagger", gStag)
    If gStag < 0 Then gStagSet = False
    gGusMat = ""
    If gGusSet Then gGusMat = GussetMaterial(gGusT)
    Dim cq As Double
    mG = 8
    If ShopNum("CutRound", cq) Then
        If cq >= 0.125 - 0.000001 And cq <= 2 Then mG = 1# / cq
    End If
End Sub

' True when member idx of line key was spliced; u = joint distance from the member start.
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

Private Sub OutL(ByVal base As String, ByVal desc As String, ByVal prof As String, ByVal cut As Double, ByVal qty As Long, _
    ByVal note As String, Optional ByVal plain As Boolean = False)
    Dim i As Long
    If qty <= 0 Then Exit Sub
    For i = 1 To gOutN
        If gOutDesc(i) = desc And gOutProf(i) = prof And Abs(gOutCut(i) - cut) < 0.00005 And gOutNote(i) = note Then
            gOutQty(i) = gOutQty(i) + qty
            Exit Sub
        End If
    Next i
    If gOutN >= UBound(gOutDesc) Then Exit Sub
    gOutN = gOutN + 1
    gOutBase(gOutN) = base: gOutDesc(gOutN) = desc: gOutProf(gOutN) = prof: gOutCut(gOutN) = cut
    gOutQty(gOutN) = qty: gOutNote(gOutN) = note: gOutPlain(gOutN) = plain
End Sub

Public Sub OutPanel(ByVal desc As String, ByVal mat As String, ByVal w As Double, ByVal h As Double, ByVal qty As Long, ByVal note As String)
    Dim i As Long
    If qty <= 0 Then Exit Sub
    mat = CanonicalSheet(mat)
    For i = 1 To gPanN
        If gPanDesc(i) = desc And gPanMat(i) = mat And Abs(gPanW(i) - w) < 0.00005 And Abs(gPanH(i) - h) < 0.00005 And gPanNote(i) = note Then
            gPanQty(i) = gPanQty(i) + qty
            Exit Sub
        End If
    Next i
    If gPanN >= UBound(gPanDesc) Then Exit Sub
    gPanN = gPanN + 1
    gPanDesc(gPanN) = desc: gPanMat(gPanN) = mat: gPanW(gPanN) = w: gPanH(gPanN) = h: gPanQty(gPanN) = qty: gPanNote(gPanN) = note
End Sub

' Plain (unspliced, no note) lines of the same profile and cut become one line: "Side rail + lid long cleat 2x4".
Public Sub MergeOutLines()
    Dim i As Long, j As Long, k As Long, b As String
    i = 1
    Do While i <= gOutN
        If gOutPlain(i) Then
            j = i + 1
            Do While j <= gOutN
                If gOutPlain(j) And gOutProf(j) = gOutProf(i) And Abs(gOutCut(j) - gOutCut(i)) < 0.0005 Then
                    b = gOutBase(j)
                    If Len(b) > 0 Then b = LCase$(Left$(b, 1)) & Mid$(b, 2)
                    gOutBase(i) = gOutBase(i) & " + " & b
                    gOutDesc(i) = gOutBase(i) & " " & gOutProf(i)
                    gOutQty(i) = gOutQty(i) + gOutQty(j)
                    For k = j To gOutN - 1
                        gOutBase(k) = gOutBase(k + 1): gOutDesc(k) = gOutDesc(k + 1): gOutProf(k) = gOutProf(k + 1)
                        gOutCut(k) = gOutCut(k + 1): gOutQty(k) = gOutQty(k + 1): gOutNote(k) = gOutNote(k + 1)
                        gOutPlain(k) = gOutPlain(k + 1)
                    Next k
                    gOutN = gOutN - 1
                Else
                    j = j + 1
                End If
            Loop
        End If
        i = i + 1
    Loop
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
                If IsPlyAlias(nm) Then GoTo NextGus
                If LCase$(Left$(CanonicalSheet(nm), 7)) = "plywood" Then GussetMaterial = CanonicalSheet(nm): Exit Function
                If Len(alt) = 0 Then alt = CanonicalSheet(nm)
            End If
NextGus:
        End If
    Next r
    GussetMaterial = alt
End Function

' Legal joint nearest the member centre on a 1/8 in grid, outside the keep-out intervals;
' avoid >= 0 also demands |u - avoid| >= minDist.
Private Function FindJoint(ByVal lo As Double, ByVal hi As Double, ByVal center As Double, _
    ByRef klo() As Double, ByRef khi() As Double, ByVal nK As Long, _
    ByVal avoid As Double, ByVal minDist As Double, ByRef best As Double) As Boolean
    Dim u As Double, k As Long, ok As Boolean, bestD As Double
    bestD = 1E+99
    If mG <= 0 Then mG = 8
    u = -Int(-lo * mG - 0.000001) / mG
    Do While u <= hi + 0.000001
        ok = True
        For k = 1 To nK
            If u > klo(k) + 0.000001 And u < khi(k) - 0.000001 Then ok = False: Exit For
        Next k
        If ok And avoid >= 0 Then ok = (Abs(u - avoid) >= minDist - 0.000001)
        If ok And Abs(u - center) < bestD - 0.000001 Then bestD = Abs(u - center): best = u: FindJoint = True
        u = u + 1# / mG
    Loop
End Function

' One BOM line (qty identical members). mode: "PLY" (skid plies, nPly per skid, members in skid order),
' "SCAB2" (4x6 skid), "OVER" (joint over a support; sup() = support centres from the member start),
' "SCAB" (frame member; scabs = 1 or 2 faces). liftLen > 0: the member runs the long axis over that
' length from its start, so the LiftPoints keep-outs apply. parity (Rev AC, "SCAB" lines): one letter per member
' in line order, "a" = first joint spot, "b" = the staggered one; blank = alternate a / b by member order.
Public Sub PlanLine(ByVal key As String, ByVal base As String, ByVal prof As String, ByVal cut As Double, ByVal qty As Long, _
    ByVal mode As String, ByVal scabs As Long, ByRef sup() As Double, ByVal nSup As Long, ByVal supName As String, _
    ByVal liftLen As Double, ByVal nPly As Long, Optional ByVal mergeable As Boolean = True, Optional ByVal parity As String = "")
    Dim ls As Double, desc As String, missing As String, n As Long
    If qty <= 0 Or Len(prof) = 0 Then Exit Sub
    desc = base & " " & prof
    ls = MaxStockLen(prof)
    If ls <= 0 Then ls = MAX_STOCK_LEN
    If cut <= ls + 0.0001 Then
        OutL base, desc, prof, cut, qty, "", mergeable
        Exit Sub
    End If
    If (mode = "SCAB" Or mode = "SCAB2") And Not gScabSet Then missing = missing & ", " & ShopLabel("ScabLenFactor")
    If Not gKoSet Then missing = missing & ", " & ShopLabel("SpliceKeepOut")
    If (qty > 1 Or mode = "PLY") And Not gStagSet Then missing = missing & ", " & ShopLabel("SpliceStagger")
    If Len(missing) > 0 Then
        n = SplicePieces(prof, cut)
        OutL base, desc & " (splice: " & n & " pcs each)", prof, Round(cut / n, 4), qty * n, "splice not designed"
        AddSpWarn SpliceMsg(desc, prof, cut) & " - splice detail not designed: enter " & Mid$(missing, 3)
        Exit Sub
    End If
    If cut > 2# * ls + 0.0001 Then
        OutL base, desc & " [needs longer stock]", prof, cut, qty, "over 2 x stock: one joint cannot cover it"
        AddSpWarn desc & " is " & NumTxt(cut) & " in: needs longer stock - one joint per member covers at most 2 x " & NumTxt(ls) & " in"
        Exit Sub
    End If
    Select Case mode
        Case "PLY": PlanPly key, base, prof, cut, qty, ls, nPly
        Case "OVER": PlanOver key, base, prof, cut, qty, ls, sup, nSup, supName
        Case Else: PlanScab key, base, prof, cut, qty, ls, IIf(mode = "SCAB2", 2, scabs), (mode = "SCAB2"), liftLen, parity
    End Select
End Sub

Private Function NewId() As String
    gSpNo = gSpNo + 1
    NewId = "SP" & gSpNo
End Function

' Multi-ply skid: ply p of every skid has its joint at u(p); joints of the plies are SpliceStagger apart,
' symmetric about the centre, so each joint is bridged by the other plies (no scab).
Private Sub PlanPly(ByVal key As String, ByVal base As String, ByVal prof As String, ByVal cut As Double, _
    ByVal qty As Long, ByVal ls As Double, ByVal nPly As Long)
    Dim lo As Double, hi As Double, u0 As Double, p As Long, q As Long, ok As Boolean, found As Boolean
    Dim u() As Double, stepN As Long, i As Long, desc As String, ids() As String, cnt() As Long, s As Long, nSk As Long
    If nPly < 2 Then nPly = 2
    ReDim u(1 To nPly): ReDim ids(1 To nPly): ReDim cnt(1 To nPly)
    desc = base & " " & prof
    lo = cut - ls
    If gKo > lo Then lo = gKo
    hi = ls
    If cut - gKo < hi Then hi = cut - gKo
    If mG <= 0 Then mG = 8
    For stepN = 0 To CLng(cut * mG)
        For s = -1 To 1 Step 2
            u0 = Round(cut / 2# * mG, 0) / mG + s * stepN / mG
            ok = True
            For p = 1 To nPly
                u(p) = Round((u0 + (p - (nPly + 1) / 2#) * gStag) * mG, 0) / mG
                If u(p) < lo - 0.000001 Or u(p) > hi + 0.000001 Then ok = False
            Next p
            For p = 1 To nPly - 1
                For q = p + 1 To nPly
                    If Abs(u(p) - u(q)) < gStag - 0.0625 - 0.000001 Then ok = False
                Next q
            Next p
            If ok Then found = True: Exit For
            If stepN = 0 Then Exit For
        Next s
        If found Then Exit For
    Next stepN
    If Not found Then
        OutL base, desc & " [needs longer stock]", prof, cut, qty, "no legal ply joints"
        AddSpWarn desc & " is " & NumTxt(cut) & " in, longer than the " & NumTxt(ls) & " in stock: no staggered ply joints fit within " & _
            NumTxt(gKo) & " in of the ends with " & NumTxt(gStag) & " in stagger - needs longer stock"
        Exit Sub
    End If
    nSk = -Int(-qty / nPly)
    For i = 1 To qty
        p = ((i - 1) Mod nPly) + 1
        gJoint(key & "#" & i) = Array(u(p), NewId())
        ids(p) = ids(p) & IIf(Len(ids(p)) > 0, ",", "") & "SP" & gSpNo
        cnt(p) = cnt(p) + 1
        gJointTotal = gJointTotal + 1
    Next i
    For p = 1 To nPly
        OutL base, desc & " ply " & p & " pc 1/2 (spliced)", prof, u(p), cnt(p), "ply joint @ " & NumTxt(u(p)) & " in, staggered " & NumTxt(gStag) & " in"
        OutL base, desc & " ply " & p & " pc 2/2 (spliced)", prof, cut - u(p), cnt(p), "ply joint @ " & NumTxt(u(p)) & " in, staggered " & NumTxt(gStag) & " in"
    Next p
    AddSpWarn desc & " is " & NumTxt(cut) & " in, longer than the " & NumTxt(ls) & " in stock - " & nSk & " skid(s) with one butt joint per ply at " & _
        JoinNums(u, nPly) & " in (staggered " & NumTxt(gStag) & " in; the other plies bridge each joint, no scab)"
End Sub

Private Function JoinNums(ByRef u() As Double, ByVal n As Long) As String
    Dim i As Long
    For i = 1 To n
        JoinNums = JoinNums & IIf(i > 1, " / ", "") & NumTxt(u(i))
    Next i
End Function

' Stringer / deck board: one butt joint centred over a support, adjacent members' joints at different
' supports at least SpliceStagger apart.
Private Sub PlanOver(ByVal key As String, ByVal base As String, ByVal prof As String, ByVal cut As Double, _
    ByVal qty As Long, ByVal ls As Double, ByRef sup() As Double, ByVal nSup As Long, ByVal supName As String)
    Dim lo As Double, hi As Double, k As Long, a As Double, b As Double, haveA As Boolean, haveB As Boolean
    Dim i As Long, nA As Long, nB As Long, nF As Long, idsA As String, idsB As String, desc As String
    desc = base & " " & prof
    lo = cut - ls
    If gKo > lo Then lo = gKo
    hi = ls
    If cut - gKo < hi Then hi = cut - gKo
    ' Joints on the 1/8 in cut grid: within 1/16 in of the support centre, still over the support.
    ' A centre exactly between two grid points goes to the lower one, as FindJoint does.
    For k = 1 To nSup
        sup(k) = Int(sup(k) * mG + 0.5 - 0.000001) / mG
    Next k
    For k = 1 To nSup
        If sup(k) >= lo - 0.000001 And sup(k) <= hi + 0.000001 Then
            If Not haveA Then
                a = sup(k): haveA = True
            ElseIf Abs(sup(k) - cut / 2#) < Abs(a - cut / 2#) - 0.000001 Then
                a = sup(k)
            End If
        End If
    Next k
    If haveA And qty > 1 Then
        For k = 1 To nSup
            If sup(k) >= lo - 0.000001 And sup(k) <= hi + 0.000001 And Abs(sup(k) - a) >= gStag - 0.000001 Then
                If Not haveB Then
                    b = sup(k): haveB = True
                ElseIf Abs(sup(k) - cut / 2#) < Abs(b - cut / 2#) - 0.000001 Then
                    b = sup(k)
                End If
            End If
        Next k
    End If
    For i = 1 To qty
        If i Mod 2 = 1 And haveA Then
            gJoint(key & "#" & i) = Array(a, NewId())
            idsA = idsA & IIf(Len(idsA) > 0, ",", "") & "SP" & gSpNo: nA = nA + 1
        ElseIf i Mod 2 = 0 And haveB Then
            gJoint(key & "#" & i) = Array(b, NewId())
            idsB = idsB & IIf(Len(idsB) > 0, ",", "") & "SP" & gSpNo: nB = nB + 1
        Else
            nF = nF + 1
        End If
    Next i
    gJointTotal = gJointTotal + nA + nB
    If nA > 0 Then
        OutL base, desc & " pc 1/2 (spliced)", prof, a, nA, idsA & " joint over " & supName & " @ " & NumTxt(a) & " in"
        OutL base, desc & " pc 2/2 (spliced)", prof, cut - a, nA, idsA & " joint over " & supName & " @ " & NumTxt(a) & " in"
    End If
    If nB > 0 Then
        OutL base, desc & " pc 1/2 (spliced)", prof, b, nB, idsB & " joint over " & supName & " @ " & NumTxt(b) & " in"
        OutL base, desc & " pc 2/2 (spliced)", prof, cut - b, nB, idsB & " joint over " & supName & " @ " & NumTxt(b) & " in"
    End If
    If nA + nB > 0 Then
        AddSpWarn desc & " is " & NumTxt(cut) & " in, longer than the " & NumTxt(ls) & " in stock - spliced: " & (nA + nB) & _
            " member(s), one butt joint each centred over a " & supName & " at " & NumTxt(a) & IIf(nB > 0, " / " & NumTxt(b), "") & _
            " in (" & idsA & IIf(nB > 0, "," & idsB, "") & "), no scab"
    End If
    If nF > 0 Then
        OutL base, desc & " [needs longer stock]", prof, cut, nF, "no legal joint over a " & supName
        AddSpWarn desc & " is " & NumTxt(cut) & " in: " & nF & " of " & qty & " member(s) needs longer stock - no " & supName & _
            " centre within " & NumTxt(gKo) & " in of the ends" & IIf(qty > 1, " and " & NumTxt(gStag) & " in from the neighbour's joint", "")
    End If
End Sub

' Frame member (or 4x6 skid): one butt joint with scabs; lift points on long-axis members are kept clear.
Private Sub PlanScab(ByVal key As String, ByVal base As String, ByVal prof As String, ByVal cut As Double, _
    ByVal qty As Long, ByVal ls As Double, ByVal scabs As Long, ByVal heavy As Boolean, ByVal liftLen As Double, _
    Optional ByVal parity As String = "")
    Dim useB As Boolean
    Dim depth As Double, scab As Double, solid As Boolean, lo As Double, hi As Double
    Dim klo() As Double, khi() As Double, nK As Long, a As Double, b As Double, haveA As Boolean, haveB As Boolean
    Dim i As Long, nA As Long, nB As Long, nF As Long, idsA As String, idsB As String, desc As String, faces As String, ids As String
    desc = base & " " & prof
    depth = ProfFace(prof)
    solid = heavy Or Not gGusSet Or Len(gGusMat) = 0
    If mG <= 0 Then mG = 8
    scab = Round(gScabF * depth * mG, 0) / mG
    lo = cut - ls
    If gKo > lo Then lo = gKo
    If scab / 2# > lo Then lo = scab / 2#
    hi = ls
    If cut - gKo < hi Then hi = cut - gKo
    If cut - scab / 2# < hi Then hi = cut - scab / 2#
    If liftLen > 0 And gLiftSet Then
        ReDim klo(1 To 2): ReDim khi(1 To 2)
        klo(1) = gLift - gKo: khi(1) = gLift + gKo
        klo(2) = liftLen - gLift - gKo: khi(2) = liftLen - gLift + gKo
        nK = 2
    Else
        ReDim klo(1 To 1): ReDim khi(1 To 1)
    End If
    haveA = FindJoint(lo, hi, cut / 2#, klo, khi, nK, -1, 0, a)
    If haveA And (qty > 1 Or InStr(parity, "b") > 0) Then haveB = FindJoint(lo, hi, cut / 2#, klo, khi, nK, a, gStag, b)
    For i = 1 To qty
        If Len(parity) >= i Then useB = (Mid$(parity, i, 1) = "b") Else useB = (i Mod 2 = 0)
        If Not useB And haveA Then
            gJoint(key & "#" & i) = Array(a, NewId())
            idsA = idsA & IIf(Len(idsA) > 0, ",", "") & "SP" & gSpNo: nA = nA + 1
        ElseIf useB And haveB Then
            gJoint(key & "#" & i) = Array(b, NewId())
            idsB = idsB & IIf(Len(idsB) > 0, ",", "") & "SP" & gSpNo: nB = nB + 1
        Else
            nF = nF + 1
        End If
    Next i
    If nA > 0 Then
        OutL base, desc & " pc 1/2 (spliced)", prof, a, nA, idsA & " joint @ " & NumTxt(a) & " in"
        OutL base, desc & " pc 2/2 (spliced)", prof, cut - a, nA, idsA & " joint @ " & NumTxt(a) & " in"
    End If
    If nB > 0 Then
        OutL base, desc & " pc 1/2 (spliced)", prof, b, nB, idsB & " joint @ " & NumTxt(b) & " in"
        OutL base, desc & " pc 2/2 (spliced)", prof, cut - b, nB, idsB & " joint @ " & NumTxt(b) & " in"
    End If
    If nA + nB > 0 Then
        ids = idsA & IIf(Len(idsA) > 0 And Len(idsB) > 0, ",", "") & idsB
        If scabs >= 2 Then faces = "both faces" Else faces = "outer face (sheathing on the inner face)"
        If solid Then
            OutL "Splice scab", "Splice scab " & prof & " (" & base & ")", prof, scab, scabs * (nA + nB), faces & ", centred on joint " & ids
        Else
            OutPanel "Splice gusset (" & base & ")", gGusMat, scab, depth, scabs * (nA + nB), faces & ", centred on joint " & ids
        End If
        gSpliceTotal = gSpliceTotal + nA + nB
        gJointTotal = gJointTotal + nA + nB
        AddSpWarn desc & " is " & NumTxt(cut) & " in, longer than the " & NumTxt(ls) & " in stock - spliced: " & (nA + nB) & _
            " member(s), one butt joint each at " & NumTxt(a) & IIf(nB > 0, " / " & NumTxt(b), "") & " in (" & ids & "), " & _
            IIf(solid, "solid " & prof & " scabs", gGusMat & " gussets") & " " & NumTxt(scab) & " in long on the " & faces
    End If
    If nF > 0 Then
        OutL base, desc & " [needs longer stock]", prof, cut, nF, "no legal splice"
        AddSpWarn desc & " is " & NumTxt(cut) & " in: " & nF & " of " & qty & " member(s) needs longer stock - no joint spot " & _
            IIf(nK > 0, "clear of the lift / tie-down points and ", "") & "within the keep-out (" & NumTxt(gKo) & " in)" & _
            IIf(qty > 1, " with " & NumTxt(gStag) & " in stagger", "")
    End If
End Sub
