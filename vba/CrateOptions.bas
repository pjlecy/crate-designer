Option Explicit

' Construction options (pack 7). Every option is a workbook-level name on the Designer CONSTRUCTION OPTIONS
' block; opt_WallSheath / opt_LidSheath name the existing wall / lid material cells N4 / N5. Blank = the
' first list entry, which is the pack 5 house style; text that is not listed = that default plus a warning.
' LUMBER_SIZES / PANEL_SIZES are the one table of actual sizes (lumber thickness x width, sheet thickness).

Public Const OPTION_NAMES As String = "opt_Skid,opt_StrProf,opt_StrOrient,opt_Deck,opt_WallSheath,opt_WallFrame," & _
    "opt_LidSheath,opt_LidCleat,opt_ForkEntry,opt_Runners"
' Options with their own cell in the block (the sheathing options live in N4 / N5).
Public Const OPTION_INPUTS As String = "opt_Skid,opt_StrProf,opt_StrOrient,opt_Deck,opt_WallFrame,opt_LidCleat,opt_ForkEntry,opt_Runners"
Public Const SEAM_PROF As String = "2x6"
Public Const JOIST_PROF As String = "2x4"
Private Const LUMBER_SIZES As String = "1x4=0.75x3.5;1x6=0.75x5.5;2x3=1.5x2.5;2x4=1.5x3.5;2x6=1.5x5.5;2x8=1.5x7.25;" & _
    "4x4=3.5x3.5;4x6=3.5x5.5;6x6=5.5x5.5"
' One SKU per physical sheet. "PLY 1/2" is an alias of the priced "Plywood 1/2" row, not a second board.
Private Const PANEL_SIZES As String = "OSB 7/16=0.4375;Plywood 1/2=0.5;Plywood 3/4=0.75"

' ---------------------------------------------------------------- size table

' Actual size of a lumber profile: t = thickness, w = width (inches). False = not in the table.
Public Function LumberSize(ByVal prof As String, ByRef t As Double, ByRef w As Double) As Boolean
    Dim p As String, e As Variant, k As Long, x As Long
    p = LCase$(Replace(Replace(Trim$(prof), " ", ""), ChrW(215), "x"))
    For Each e In Split(LUMBER_SIZES, ";")
        k = InStr(e, "=")
        If Left$(e, k - 1) = p Then
            x = InStr(k, e, "x")
            t = Val(Mid$(e, k + 1, x - k - 1)): w = Val(Mid$(e, x + 1))
            LumberSize = True
            Exit Function
        End If
    Next e
End Function

Public Function LumT(ByVal prof As String) As Double
    Dim t As Double, w As Double
    If LumberSize(prof, t, w) Then LumT = t
End Function

Public Function LumW(ByVal prof As String) As Double
    Dim t As Double, w As Double
    If LumberSize(prof, t, w) Then LumW = w
End Function

' "PLY 1/2" and "PLY 3/4" are the same boards as "Plywood 1/2" and "Plywood 3/4".
Public Function CanonicalSheet(ByVal mat As String) As String
    Dim u As String
    CanonicalSheet = Trim$(mat)
    u = LCase$(Replace(Replace(Trim$(mat), " ", ""), ChrW(215), "x"))
    Select Case u
        Case "ply1/2", "plywood1/2": CanonicalSheet = "Plywood 1/2"
        Case "ply3/4", "plywood3/4": CanonicalSheet = "Plywood 3/4"
    End Select
End Function

Public Function IsPlyAlias(ByVal mat As String) As Boolean
    Dim u As String
    u = LCase$(Replace(Replace(Trim$(mat), " ", ""), ChrW(215), "x"))
    IsPlyAlias = (u = "ply1/2" Or u = "ply3/4")
End Function

' Sheet thickness: the panel table first (after alias mapping), then the thickness written in the name.
Public Function SheathThick(ByVal mat As String) As Double
    Dim e As Variant, k As Long
    mat = CanonicalSheet(mat)
    For Each e In Split(PANEL_SIZES, ";")
        k = InStr(e, "=")
        If StrComp(Left$(e, k - 1), Trim$(mat), vbTextCompare) = 0 Then SheathThick = Val(Mid$(e, k + 1)): Exit Function
    Next e
    SheathThick = PanelThick(mat)
End Function

' ---------------------------------------------------------------- option catalogue

Public Function OptionList(ByVal nm As String) As String
    Select Case LCase$(nm)
        Case "opt_skid": OptionList = "2x6 stacked flat x2,2x6 on edge,4x4,4x6 flat,4x6 on edge,6x6,2x6 stacked flat x3"
        Case "opt_strprof": OptionList = "2x6,2x4,2x8,4x4"
        Case "opt_strorient": OptionList = "flat,on edge"
        Case "opt_deck": OptionList = "2x6 boards,2x4 boards,2x8 boards,Plywood 3/4 solid,Plywood 1/2 solid"
        Case "opt_wallsheath", "opt_lidsheath": OptionList = "OSB 7/16,Plywood 1/2,Plywood 3/4,(none)"
        Case "opt_wallframe": OptionList = "2x4 flat,2x4 on edge,2x6 flat"
        Case "opt_lidcleat": OptionList = "2x4,2x6"
        Case "opt_forkentry": OptionList = "2-way,4-way"
        Case "opt_runners": OptionList = "No,Yes"
    End Select
End Function

Public Function OptionLabel(ByVal nm As String) As String
    Select Case LCase$(nm)
        Case "opt_skid": OptionLabel = "Skid"
        Case "opt_strprof": OptionLabel = "Stringer size"
        Case "opt_strorient": OptionLabel = "Stringer orientation"
        Case "opt_deck": OptionLabel = "Deck"
        Case "opt_wallsheath": OptionLabel = "Wall sheathing"
        Case "opt_wallframe": OptionLabel = "Wall frame"
        Case "opt_lidsheath": OptionLabel = "Lid sheathing"
        Case "opt_lidcleat": OptionLabel = "Lid cleats"
        Case "opt_forkentry": OptionLabel = "Fork entry"
        Case "opt_runners": OptionLabel = "Runners"
    End Select
End Function

' The "what it changes" note shown under each option row.
Public Function OptionNote(ByVal nm As String) As String
    Select Case LCase$(nm)
        Case "opt_skid": OptionNote = "Skid: 2x6 stacked flat x2 = house default (3 in fork opening); 4x4 = solid (3.5 in); 4-way notches follow the choice. Also on the panel (J4)"
        Case "opt_strprof": OptionNote = "Stringer lumber: stringer face, count and spacing; 4x4 = solid square (3.5 in high either way). Also on the panel (J5)"
        Case "opt_strorient": OptionNote = "flat = 1.5 in high; on edge = the lumber width high (raises deck and OD)"
        Case "opt_deck": OptionNote = "Boards: count and gap; Plywood solid: sheets, seams on stringers / blocking"
        Case "opt_wallsheath": OptionNote = "Set in N4 (named opt_WallSheath): t_s, build-out bo, wall panels"
        Case "opt_wallframe": OptionNote = "Frame depth and face: bo, member counts, seam members (on edge = doubled)"
        Case "opt_lidsheath": OptionNote = "Set in N5 (named opt_LidSheath): t_l, lid panel, OD height"
        Case "opt_lidcleat": OptionNote = "Lid cleat face: long cleat count and cross pieces"
        Case "opt_forkentry": OptionNote = "4-way = partial 4-way: end-entry openings W x D; forks from the long faces as before"
        Case "opt_runners": OptionNote = "Yes = 1x4 runners (0.75 x 3.5) under the skids along the length; OD height +0.75, fork opening unchanged. Also on the panel (J6)"
    End Select
End Function

Private Function OptKey(ByVal s As String) As String
    OptKey = LCase$(Replace(Replace(Replace(Trim$(s), " ", ""), ChrW(215), "x"), "-", ""))
End Function

' Old SkidBuild text (pack 5 jobs and cell) as a Skid option; "" if not recognised.
Public Function SkidFromBuild(ByVal s As String) As String
    Select Case NormSkidBuild(s)
        Case "2-ply 2x6": SkidFromBuild = "2x6 stacked flat x2"
        Case "3-ply 2x6": SkidFromBuild = "2x6 stacked flat x3"
        Case "4x6 flat": SkidFromBuild = "4x6 flat"
    End Select
End Function

' The listed value of an option: blank = default, other unlisted text = default plus a warning.
Public Function OptionValue(ByRef g As CrateGeom, ByVal nm As String) As String
    Dim raw As String, items() As String, i As Long
    items = Split(OptionList(nm), ",")
    raw = ShopText(nm)
    OptionValue = items(0)
    If Len(raw) = 0 Then Exit Function
    For i = 0 To UBound(items)
        If OptKey(items(i)) = OptKey(raw) Then OptionValue = items(i): Exit Function
    Next i
    If LCase$(nm) = "opt_deck" And LCase$(Left$(Trim$(raw), 4)) = "ply " Then
        ' Older jobs say "PLY 3/4 solid"; the list now says "Plywood 3/4 solid".
        For i = 0 To UBound(items)
            If OptKey(items(i)) = OptKey("Plywood " & Mid$(Trim$(raw), 5)) Then OptionValue = items(i): Exit Function
        Next i
    End If
    If LCase$(nm) = "opt_skid" And InStr(1, raw, "ply", vbTextCompare) > 0 And Len(SkidFromBuild(raw)) > 0 Then
        OptionValue = SkidFromBuild(raw)
        Exit Function
    End If
    AddWarn g, OptionLabel(nm) & " """ & raw & """ (" & ShopCellAddr(nm) & ") is not a listed option: using the default " & _
        items(0) & " (choose " & Replace(OptionList(nm), ",", " / ") & ")"
End Function

Private Function StockedSheet(ByVal mat As String) As Boolean
    Dim st As Worksheet, r As Long, want As String
    want = CanonicalSheet(mat)
    On Error Resume Next
    Set st = ThisWorkbook.Worksheets("Stock Sheets")
    On Error GoTo 0
    If st Is Nothing Then Exit Function
    For r = 5 To 54
        If StrComp(CanonicalSheet(CStr(st.Cells(r, 1).Value & "")), want, vbTextCompare) = 0 Then
            If Not IsPlyAlias(CStr(st.Cells(r, 1).Value & "")) Then StockedSheet = True: Exit Function
        End If
    Next r
    ' Alias row only (workbook not upgraded yet): still a real sheet, returned under the canonical name.
    For r = 5 To 54
        If StrComp(CanonicalSheet(CStr(st.Cells(r, 1).Value & "")), want, vbTextCompare) = 0 Then StockedSheet = True: Exit Function
    Next r
End Function

' Wall / lid sheathing: blank = OSB 7/16, (none) = no sheathing (""), a listed option or alias, or a
' material on Stock Sheets. Anything else (including "Plywood 7/16" or "OSB 7/61") is the default plus
' a warning that names the absolute cell. A digit in the text is not enough.
Private Function SheathValue(ByRef g As CrateGeom, ByVal nm As String) As String
    Dim raw As String, items() As String, i As Long, u As String, canon As String, where As String
    items = Split(OptionList(nm), ",")
    raw = ShopText(nm)
    SheathValue = items(0)
    where = "Designer Calculator!" & SheathFixedAddr(nm)
    If Not SheathNameIsAbsolute(nm) Then
        AddWarn g, OptionLabel(nm) & " name is not an absolute reference to " & where & _
            " (a row-relative name follows the active cell): reading " & where
    End If
    If Len(raw) = 0 Then Exit Function
    u = LCase$(Replace(raw, " ", ""))
    If u = "(none)" Or u = "none" Or u = "-" Or u = "n/a" Then SheathValue = "": Exit Function
    canon = CanonicalSheet(raw)
    For i = 0 To UBound(items)
        If LCase$(Replace(items(i), " ", "")) = "(none)" Then GoTo NextItem
        If OptKey(CanonicalSheet(items(i))) = OptKey(canon) Or OptKey(items(i)) = OptKey(raw) Then
            SheathValue = CanonicalSheet(items(i))
            Exit Function
        End If
NextItem:
    Next i
    If StockedSheet(canon) Then SheathValue = canon: Exit Function
    AddWarn g, OptionLabel(nm) & " """ & raw & """ (" & where & ") is not a listed option or a stocked sheet: using the default " & items(0)
End Function

Public Sub ApplySkidBuild(ByRef g As CrateGeom, ByVal build As String)
    Dim t As Double, w As Double
    g.skidBuild = build
    g.skidProf = Split(g.skidBuild, " ")(0)
    LumberSize g.skidProf, t, w
    If InStr(g.skidBuild, "stacked") > 0 Then
        g.nPly = Val(Right$(g.skidBuild, 1)): g.plyT = t: g.sF = w: g.skidSolid = False
    ElseIf InStr(g.skidBuild, "on edge") > 0 Then
        g.nPly = 1: g.plyT = w: g.sF = t: g.skidSolid = True
    Else
        g.nPly = 1: g.plyT = t: g.sF = w: g.skidSolid = True
    End If
    g.hSkid = g.nPly * g.plyT
End Sub

Public Sub ApplyStrChoice(ByRef g As CrateGeom, ByVal prof As String, ByVal onEdge As Boolean)
    Dim t As Double, w As Double
    g.strProf = prof
    g.strOnEdge = onEdge
    LumberSize g.strProf, t, w
    If g.strOnEdge Then g.stF = t: g.tStr = w Else g.stF = w: g.tStr = t
End Sub

' Every construction option into the geometry: member profiles, faces, thicknesses and build-ups.
Public Sub LoadOptions(ByRef g As CrateGeom)
    Dim t As Double, w As Double
    ApplySkidBuild g, OptionValue(g, "opt_Skid")
    ApplyStrChoice g, OptionValue(g, "opt_StrProf"), (OptionValue(g, "opt_StrOrient") = "on edge")

    g.deckOpt = OptionValue(g, "opt_Deck")
    g.deckPly = (Left$(LCase$(g.deckOpt), 8) = "plywood " Or Left$(LCase$(g.deckOpt), 4) = "ply ")
    If g.deckPly Then
        g.deckMat = CanonicalSheet(Trim$(Replace(Replace(g.deckOpt, " solid", ""), "PLY ", "Plywood ")))
        g.deckProf = "": g.dF = 0: g.tDeck = SheathThick(g.deckMat)
    Else
        g.deckMat = "": g.deckProf = Split(g.deckOpt, " ")(0)
        LumberSize g.deckProf, t, w
        g.dF = w: g.tDeck = t
    End If

    g.frameOpt = OptionValue(g, "opt_WallFrame")
    g.frameProf = Split(g.frameOpt, " ")(0)
    LumberSize g.frameProf, t, w
    g.seamDouble = (InStr(g.frameOpt, "on edge") > 0)
    If g.seamDouble Then
        g.tFrame = w: g.mF = t: g.seamProf = g.frameProf: g.seamF = 2# * t
    Else
        g.tFrame = t: g.mF = w: g.seamProf = SEAM_PROF: g.seamF = LumW(SEAM_PROF)
        If g.seamF < g.mF Then g.seamF = g.mF
    End If

    g.lidProf = OptionValue(g, "opt_LidCleat")
    LumberSize g.lidProf, t, w
    g.mL = w: g.tCleat = t
    g.lidSeamProf = SEAM_PROF: g.lidSeamF = LumW(SEAM_PROF)
    If g.lidSeamF < g.mL Then g.lidSeamF = g.mL
    g.tJoist = LumT(JOIST_PROF)

    g.fourWay = (OptionValue(g, "opt_ForkEntry") = "4-way")
    ShopNum "NotchWidth", g.notchW
    ShopNum "NotchDepth", g.notchD

    g.wallMat = SheathValue(g, "opt_WallSheath")
    g.lidMat = SheathValue(g, "opt_LidSheath")
End Sub

' Set data-validation lists on the CONSTRUCTION OPTIONS input cells from the VBA catalog.
Public Sub ApplyOptionDropdowns(Optional ByVal ws As Worksheet)
    Dim nm As Variant, c As Range, lst As String
    If ws Is Nothing Then Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    On Error Resume Next
    For Each nm In Split(OPTION_INPUTS, ",")
        lst = OptionList(CStr(nm))
        If Len(lst) = 0 Then GoTo NextNm
        Set c = ShopCell(CStr(nm))
        If c Is Nothing Then GoTo NextNm
        c.Validation.Delete
        c.Validation.Add 3, 1, 1, lst
        c.Validation.IgnoreBlank = True
        c.Validation.InCellDropdown = True
NextNm:
    Next nm
    On Error GoTo 0
End Sub

' AH35 is not an input. It mirrors opt_Skid so a leftover "2-ply 2x6" cannot be read as the live skid.
Public Sub ShowSkidBuildSuperseded(Optional ByVal ws As Worksheet)
    If ws Is Nothing Then Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    On Error Resume Next
    ws.Unprotect Password:=""
    If LayoutRevAtLeastW() And Not LayoutRevAtLeastAA() Then
        RevWReapplyRetiredCells ws
        On Error GoTo 0
        Exit Sub
    End If
    ws.Range("AD35").Value = "SUPERSEDED: AH35 mirrors Skid (opt_Skid). Edit the Skid option, not this cell."
    ws.Range("AH35").Formula = "=IF(LEN(TRIM(AF64&""""))=0,""superseded by Skid (opt_Skid): default 2x6 stacked flat x2"",""superseded by Skid (opt_Skid): ""&AF64)"
    If LayoutRevAtLeastAA() Then
        ' Rev AA: keep the mirror values (tests / job load) but hide them; the row is decluttered.
        ws.Range("AD35:AH35").NumberFormat = ";;;"
        ws.Range("AD35:AH35").Interior.Pattern = xlNone
    End If
    On Error GoTo 0
End Sub

Private Sub ApplyListDv(ByVal cell As Range, ByVal lst As String)
    On Error Resume Next
    cell.Validation.Delete
    cell.Validation.Add 3, 1, 1, lst
    cell.Validation.IgnoreBlank = True
    cell.Validation.InCellDropdown = True
    On Error GoTo 0
End Sub

' Names of this job's purchased lines whose extended cost is TBD (qty > 0 only). No prices are invented.
Public Function JobTbdExclusionNote() As String
    Dim ps As Worksheet, seen As Object, r As Long, nm As String, names As String, g As String, q As Double, key As Variant
    On Error Resume Next
    Set ps = ThisWorkbook.Worksheets("Purchase Summary")
    On Error GoTo 0
    If ps Is Nothing Then Exit Function
    Set seen = CreateObject("Scripting.Dictionary")
    seen.CompareMode = 1
    For r = 40 To 139
        g = UCase$(Trim$(CStr(ps.Cells(r, 7).Value & "")))
        q = Val(ps.Cells(r, 4).Value & "")
        If g = "TBD" And q > 0 Then
            nm = CanonicalSheet(Trim$(CStr(ps.Cells(r, 1).Value & "")))
            If Len(nm) > 0 Then If Not seen.Exists(nm) Then seen.Add nm, True
        End If
    Next r
    For r = 160 To 209
        g = UCase$(Trim$(CStr(ps.Cells(r, 7).Value & "")))
        q = Val(ps.Cells(r, 4).Value & "")
        If g = "TBD" And q > 0 Then
            nm = CanonicalSheet(Trim$(CStr(ps.Cells(r, 1).Value & "")))
            If Len(nm) > 0 Then If Not seen.Exists(nm) Then seen.Add nm, True
        End If
    Next r
    If seen.Count = 0 Then Exit Function
    For Each key In seen.Keys
        names = names & IIf(Len(names) > 0, ", ", "") & CStr(key)
    Next key
    JobTbdExclusionNote = "this job's total excludes " & seen.Count & " TBD item(s): " & names
End Function

Private Function TbdNoteFormula() As String
    TbdNoteFormula = "=LET(" & _
        "a,TEXTJOIN("", "",TRUE,UNIQUE(FILTER(A40:A139,G40:G139=""TBD"","""")))," & _
        "b,TEXTJOIN("", "",TRUE,UNIQUE(FILTER(A160:A209,G160:G209=""TBD"","""")))," & _
        "names,TEXTJOIN("", "",TRUE,a,b)," & _
        "n,IF(names="""",0,LEN(names)-LEN(SUBSTITUTE(names,"","",""""))+1)," & _
        "IF(n=0,"""",""this job's total excludes ""&n&"" TBD item(s): ""&names))"
End Function

' Upgrade an existing workbook: absolute sheathing names, one plywood spelling, no PLY alias stock
' rows, AH35 mirror, and the job-specific TBD note beside the Designer total (D7) and on Purchase A6.
Public Sub ApplyRevVWorkbookFixes()
    Dim ws As Worksheet, ps As Worksheet, st As Worksheet, r As Long, u As String, dv As String
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    ws.Unprotect Password:=""
    Set ps = ThisWorkbook.Worksheets("Purchase Summary")
    ps.Unprotect Password:=""
    Set st = ThisWorkbook.Worksheets("Stock Sheets")
    st.Unprotect Password:=""
    On Error GoTo 0
    EnsureAbsoluteSheathNames
    dv = "OSB 7/16,Plywood 1/2,Plywood 3/4,(none),Plywood 1/4,Plywood 3/8,Plywood 5/8,OSB 1/2"
    ApplyListDv ws.Range("N4"), dv
    ApplyListDv ws.Range("N5"), dv
    If Not st Is Nothing Then
        For r = 5 To 54
            u = LCase$(Replace(Trim$(CStr(st.Cells(r, 1).Value & "")), " ", ""))
            If u = "ply1/2" Or u = "ply3/4" Then st.Range(st.Cells(r, 1), st.Cells(r, 7)).ClearContents
        Next r
    End If
    ShowSkidBuildSuperseded ws
    If Not ps Is Nothing Then ps.Range("A6").Formula2 = TbdNoteFormula()
    ws.Range("D7").Formula = "='Purchase Summary'!A6"
End Sub

' Ordinal of the letter(s) after "Rev " (A=1 .. Z=26, AA=27, AB=28, ...).
Public Function AppRevOrdinalFromText(ByVal rev As String) As Long
    Dim letters As String, i As Long, n As Long, ch As String
    rev = Trim$(rev)
    If Left$(rev, 4) <> "Rev " Or Len(rev) < 5 Then Exit Function
    letters = Mid$(rev, 5)
    For i = 1 To Len(letters)
        ch = UCase$(Mid$(letters, i, 1))
        If ch < "A" Or ch > "Z" Then Exit Function
        n = n * 26 + (Asc(ch) - Asc("A") + 1)
    Next i
    AppRevOrdinalFromText = n
End Function

Public Function AppRevOrdinal() As Long
    ' Rev AD: evaluate AppRev in this workbook (Application.Evaluate uses the ACTIVE workbook, where the name
    ' may not exist and returns #NAME?, a Type mismatch when another workbook is active).
    Dim v As Variant
    On Error Resume Next
    v = ThisWorkbook.Worksheets("Designer Calculator").Evaluate("AppRev")
    If Err.Number <> 0 Then Err.Clear: v = Application.Evaluate("AppRev")
    On Error GoTo 0
    If IsError(v) Then Exit Function
    AppRevOrdinal = AppRevOrdinalFromText(Trim$(CStr(v & "")))
End Function

' True when AppRev letter is X or later (text-fit layout).
Public Function LayoutRevAtLeastX() As Boolean
    LayoutRevAtLeastX = (AppRevOrdinal() >= AppRevOrdinalFromText("Rev X"))
End Function

' Layout revision W+ (retired AH35 block and related cells).
Public Function LayoutRevAtLeastW() As Boolean
    LayoutRevAtLeastW = (AppRevOrdinal() >= AppRevOrdinalFromText("Rev W"))
End Function

' True when AppRev letter is Z or later (design rules block and status line).
Public Function LayoutRevAtLeastZ() As Boolean
    LayoutRevAtLeastZ = (AppRevOrdinal() >= AppRevOrdinalFromText("Rev Z"))
End Function

' Rev AA polish (first-page declutter, notes block, purchase grand total).
Public Function LayoutRevAtLeastAA() As Boolean
    LayoutRevAtLeastAA = (AppRevOrdinal() >= AppRevOrdinalFromText("Rev AA"))
End Function

' Rev AB: runners option, manufacturing inputs, rule 4 cuts, SW colour table.
Public Function LayoutRevAtLeastAB() As Boolean
    LayoutRevAtLeastAB = (AppRevOrdinal() >= AppRevOrdinalFromText("Rev AB"))
End Function

Public Function LayoutRevAtLeastAC() As Boolean
    LayoutRevAtLeastAC = (AppRevOrdinal() >= AppRevOrdinalFromText("Rev AC"))
End Function

' Rev AD: efficiency (cut-from-stock nest, sheet nest, load sizing, efficiency summary).
Public Function LayoutRevAtLeastAD() As Boolean
    LayoutRevAtLeastAD = (AppRevOrdinal() >= AppRevOrdinalFromText("Rev AD"))
End Function

' Layout rev W+: cream input / result / retired styles, status line, buttons, labels and shop wording.
Public Sub EnsureRevWStyles(Optional ByVal ws As Worksheet)
    Dim wb As Workbook
    Set wb = ThisWorkbook
    RevWEnsureStyle wb, "CrateInput", RGB(252, 245, 228), RGB(0, 0, 0), False, False, 11
    RevWEnsureStyle wb, "CrateRequired", RGB(252, 245, 228), RGB(0, 0, 0), True, False, 11
    RevWEnsureStyle wb, "CrateResult", RGB(236, 253, 245), RGB(22, 101, 52), False, False, 11
    RevWEnsureStyle wb, "CrateRetired", RGB(236, 239, 244), RGB(100, 116, 139), False, True, 9
    RevWEnsureStyle wb, "CrateWarning", RGB(254, 243, 199), RGB(146, 64, 14), False, False, 9
    RevWEnsureStyle wb, "CrateError", RGB(254, 226, 226), RGB(153, 27, 27), False, False, 9
    RevWEnsureStyle wb, "CrateHint", RGB(245, 245, 245), RGB(100, 116, 139), False, True, 9
End Sub

Private Sub RevWEnsureStyle(ByVal wb As Workbook, ByVal nm As String, ByVal fill As Long, ByVal fColor As Long, _
    ByVal bold As Boolean, ByVal italic As Boolean, ByVal sz As Single)
    Dim st As Style
    On Error Resume Next
    Set st = wb.Styles(nm)
    If st Is Nothing Then
        Set st = wb.Styles.Add(nm)
    End If
    On Error GoTo 0
    With st
        .IncludeNumber = False
        .IncludeFont = True
        .IncludeAlignment = False
        .IncludeBorder = False
        .IncludePatterns = True
        .IncludeProtection = False
        .Interior.Color = fill
        .Font.Color = fColor
        .Font.Bold = bold
        .Font.Italic = italic
        .Font.Size = sz
    End With
End Sub

Private Sub RevWApplyStyle(ByVal rng As Range, ByVal styleName As String, ByVal fill As Long, ByVal fColor As Long, _
    ByVal bold As Boolean, ByVal italic As Boolean, ByVal sz As Single)
    On Error Resume Next
    rng.Interior.Color = fill
    rng.Font.Color = fColor
    rng.Font.Bold = bold
    rng.Font.Italic = italic
    rng.Font.Size = sz
    On Error GoTo 0
End Sub

Private Function RevWSheetDropdownList() As String
    ' Stocked sheets with a price first, then (none), then sheets with no price yet (listed last).
    ' Names match Stock Sheets exactly so Generate can price them; no "(no price)" suffix in the value.
    Dim st As Worksheet, r As Long, nm As String, price As Double
    Dim priced As String, unpriced As String, seen As String
    On Error Resume Next
    Set st = ThisWorkbook.Worksheets("Stock Sheets")
    On Error GoTo 0
    If st Is Nothing Then
        RevWSheetDropdownList = "OSB 7/16,Plywood 1/2,Plywood 3/4,(none),Plywood 1/4,Plywood 3/8,Plywood 5/8,OSB 1/2"
        Exit Function
    End If
    seen = "|"
    For r = 5 To 54
        nm = Trim$(CStr(st.Cells(r, 1).Value & ""))
        If Len(nm) = 0 Then GoTo NextSheetRow
        If IsPlyAlias(nm) Then GoTo NextSheetRow
        If nm = "OSB 23/32" Then GoTo NextSheetRow
        price = Val(st.Cells(r, 7).Value & "")
        If price > 0 Then
            If InStr(seen, "|" & nm & "|") = 0 Then priced = priced & IIf(Len(priced) > 0, ",", "") & nm
            seen = seen & nm & "|"
        End If
NextSheetRow:
    Next r
    For r = 5 To 54
        nm = Trim$(CStr(st.Cells(r, 1).Value & ""))
        If Len(nm) = 0 Then GoTo NextSheetRow2
        If IsPlyAlias(nm) Then GoTo NextSheetRow2
        If InStr(seen, "|" & nm & "|") = 0 Then
            unpriced = unpriced & IIf(Len(unpriced) > 0, ",", "") & nm
            seen = seen & nm & "|"
        End If
NextSheetRow2:
    Next r
    If Len(priced) = 0 Then priced = "OSB 7/16,Plywood 1/2,Plywood 3/4"
    RevWSheetDropdownList = priced & ",(none)" & IIf(Len(unpriced) > 0, "," & unpriced, "")
End Function

Private Sub RevWReplaceYellowEditable(ByVal ws As Worksheet)
    Dim rep As String
    rep = "Cream fill = editable input"
    On Error Resume Next
    RevWReplaceInRange ws.Range("A1:AH90"), "Yellow = editable", rep
    RevWReplaceInRange ws.Range("A1:AH90"), "yellow = editable", rep
    On Error GoTo 0
End Sub

Private Sub RevWReplaceInRange(ByVal rng As Range, ByVal findTxt As String, ByVal rep As String)
    Dim c As Range, t As String, ma As Range
    On Error Resume Next
    For Each c In rng.Cells
        Set ma = c.MergeArea
        If c.Address <> ma.Cells(1, 1).Address Then GoTo NextCell
        t = CStr(ma.Cells(1, 1).Value & "")
        If InStr(1, t, findTxt, vbTextCompare) > 0 Then
            ma.Cells(1, 1).Value = Replace(t, findTxt, rep, , , vbTextCompare)
        End If
NextCell:
    Next c
    On Error GoTo 0
End Sub

Private Sub RevWSetBlankHint(ByVal hintCell As Range, ByVal inputCell As Range, ByVal defaultTxt As String)
    On Error Resume Next
    hintCell.MergeArea.UnMerge
    inputCell.MergeArea.UnMerge
    On Error GoTo 0
    hintCell.Formula = "=IF(LEN(TRIM(" & inputCell.Address(True, True) & "&""""))=0,""blank = " & defaultTxt & ""","""")"
    RevWApplyStyle hintCell, "CrateHint", RGB(245, 245, 245), RGB(100, 116, 139), False, True, 9
End Sub

Public Sub RevWReapplyRetiredCells(Optional ByVal ws As Worksheet)
    If ws Is Nothing Then Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    RevWRetireBlock ws, "J10"
    RevWRetireBlock ws, "K10"
    RevWRetireBlock ws, "AD14:AH14"
    RevWRetireBlock ws, "AD15:AH15"
    RevWRetireBlock ws, "AD23:AH23"
    RevWRetireBlock ws, "AD35"
    RevWRetireBlock ws, "AH35"
End Sub

Private Sub RevWRetireBlock(ByVal ws As Worksheet, ByVal addr As String)
    Dim rng As Range, top As Range
    On Error Resume Next
    ws.Unprotect Password:=""
    ws.Range(addr).MergeArea.UnMerge
    Set rng = ws.Range(addr)
    Set top = rng.Cells(1, 1)
    top.ClearContents
    top.Value = "Retired - not used"
    RevWApplyStyle rng, "CrateRetired", RGB(236, 239, 244), RGB(100, 116, 139), False, True, 9
    rng.Locked = True
    On Error GoTo 0
End Sub

Public Sub RevWFixButtons(ByVal ws As Worksheet)
    Dim sh As Shape, topMain As Single, hMain As Single
    topMain = ws.Rows(8).Top + 2
    hMain = 22
    On Error Resume Next
    For Each sh In ws.Shapes
        If Left$(sh.Name, 3) = "btn" Then sh.Placement = xlFreeFloating
    Next sh
    ws.Shapes("btnImportSWBom").Left = 4
    ws.Shapes("btnImportSWBom").Top = topMain
    ws.Shapes("btnImportSWBom").Height = hMain
    ws.Shapes("btnViewLumber").Left = 120
    ws.Shapes("btnViewLumber").Top = topMain
    ws.Shapes("btnViewLumber").Height = hMain
    ws.Shapes("btnViewPanels").Left = 190
    ws.Shapes("btnViewPanels").Top = topMain
    ws.Shapes("btnViewPanels").Height = hMain
    ws.Shapes("btnViewBoth").Left = 260
    ws.Shapes("btnViewBoth").Top = topMain
    ws.Shapes("btnViewBoth").Height = hMain
    If LayoutRevAtLeastAA() Then
        ws.Shapes("btnClearBom").Left = 1015
    Else
        ws.Shapes("btnClearBom").Left = 340
    End If
    ws.Shapes("btnClearBom").Top = topMain
    ws.Shapes("btnClearBom").Height = hMain
    ws.Shapes("btnClearBom").TextFrame.Characters.Font.Color = RGB(185, 28, 28)
    ws.Shapes("btnGenerate").Left = 450
    ws.Shapes("btnGenerate").Top = topMain
    ws.Shapes("btnGenerate").Height = hMain
    ws.Shapes("btnRecalcTiny").Left = 555
    ws.Shapes("btnRecalcTiny").Top = topMain
    ws.Shapes("btnRecalcTiny").Width = 58
    ws.Shapes("btnRecalcTiny").Height = hMain
    ws.Shapes("btnExportSW").Left = 618
    ws.Shapes("btnExportSW").Top = topMain
    ws.Shapes("btnExportSW").Height = hMain
    ws.Shapes("btnCutList").Left = 760
    ws.Shapes("btnCutList").Top = topMain
    ws.Shapes("btnCutList").Height = hMain
    ws.Shapes("btnPurchase").Left = 838
    ws.Shapes("btnPurchase").Top = topMain
    ws.Shapes("btnPurchase").Height = hMain
    ws.Shapes("btnSaveJob").Left = 4
    ws.Shapes("btnSaveJob").Top = ws.Rows(1).Top + 1
    ws.Shapes("btnSaveJob").Height = 20
    ws.Shapes("btnLoadJob").Left = 108
    ws.Shapes("btnLoadJob").Top = ws.Rows(1).Top + 1
    ws.Shapes("btnLoadJob").Height = 20
    ws.Shapes("btnPrintTraveler").Left = 212
    ws.Shapes("btnPrintTraveler").Top = ws.Rows(1).Top + 1
    ws.Shapes("btnPrintTraveler").Height = 20
    On Error GoTo 0
End Sub

Private Sub RevWLegend(ByVal ws As Worksheet)
    Dim items As Variant, fills As Variant, i As Long, c As Range, col As Long
    items = Array("Cream = input", "Required *", "Result", "Retired", "Warning", "Error")
    fills = Array(RGB(252, 245, 228), RGB(252, 245, 228), RGB(236, 253, 245), RGB(236, 239, 244), RGB(254, 243, 199), RGB(254, 226, 226))
    On Error Resume Next
    ws.Range("G5:L5").UnMerge
    On Error GoTo 0
    ws.Range("G5:L5").ClearContents
    For i = 0 To 5
        col = 7 + i
        Set c = ws.Cells(5, col)
        c.Value = items(i)
        c.Interior.Color = fills(i)
        c.Font.Size = 8
        c.Font.Bold = (i = 1)
        c.HorizontalAlignment = xlCenter
    Next i
End Sub

Public Sub ApplyRevWWorkbookFixes()
    Dim wb As Workbook, ws As Worksheet, ps As Worksheet, cut As Worksheet, st As Worksheet
    Dim dv As String, win As Window, status As Range, nm As Variant, r As Long
    Dim optNm As Variant, optItems() As String
    Set wb = ThisWorkbook
    ApplyRevVWorkbookFixes
    On Error Resume Next  ' layout passes are best-effort so the build script can finish
    Set ws = wb.Worksheets("Designer Calculator")
    ws.Unprotect Password:=""
    Set ps = wb.Worksheets("Purchase Summary")
    ps.Unprotect Password:=""
    Set cut = wb.Worksheets("Cut List")
    cut.Unprotect Password:=""
    Set st = wb.Worksheets("Stock Sheets")
    If Not st Is Nothing Then st.Unprotect Password:=""
    EnsureRevWStyles ws

    ' Unhide live house-style input rows.
    ws.Rows("48:55").Hidden = False

    ' Move BOM help notes out of rows shared with live inputs.
    On Error Resume Next
    If Application.WorksheetFunction.CountA(ws.Range("A44:B58")) > 0 Then
        ws.Range("A83:B97").ClearContents
        ws.Range("A44:B58").Cut Destination:=ws.Range("A83")
    End If

    ' Retired J10/K10 before the status line merge (row 9 only; row 10 stays for retired cells).
    If Not LayoutRevAtLeastAA() Then RevWReapplyRetiredCells ws

    ' Status line under buttons (J:M row 9; row 10 keeps retired J10/K10).
    On Error Resume Next
    ws.Range("A9:L9").UnMerge
    ws.Range("A9:I9").Merge
    ws.Range("A9").Value = "LUMBER BILL OF MATERIALS"
    ws.Range("J9:M9").UnMerge
    ws.Range("J9:M9").ClearContents
    Set status = ws.Range("J9:M9")
    status.Merge
    status.WrapText = True
    status.VerticalAlignment = xlTop
    status.Font.Bold = True
    status.Font.Size = 9
    ws.Rows(9).RowHeight = 32
    ws.Rows(10).RowHeight = 16
    wb.Names("StatusLine").Delete
    wb.Names.Add Name:="StatusLine", RefersTo:="='" & ws.Name & "'!$J$9:$M$9"
    Set win = ws.Parent.Windows(1)
    win.Visible = True
    win.FreezePanes = False
    win.SplitRow = 10
    win.SplitColumn = 0
    win.FreezePanes = True

    RevWFixButtons ws

    ws.Rows(11).RowHeight = 18
    For Each nm In Array("K2", "M2", "K3", "M3", "K11", "M11", "N4", "N5", "D3", "AH58", "AH59")
        RevWApplyStyle ws.Range(CStr(nm)), "CrateInput", RGB(252, 245, 228), RGB(0, 0, 0), True, False, 11
    Next nm
    For Each nm In Array("J2", "L2", "J3", "L3", "L11", "M4", "M5")
        ws.Range(CStr(nm)).Font.Size = 9
        If ws.Range(CStr(nm)).Font.Size < 9 Then ws.Range(CStr(nm)).Font.Size = 9
    Next nm
    ws.Range("J2").Value = "Product length (in) *"
    ws.Range("L2").Value = "Product width (in) *"
    ws.Range("J3").Value = "Product height (0=pallet) *"
    ws.Range("M4").Value = "Wall material"
    ws.Range("M5").Value = "Lid material"
    On Error Resume Next
    ws.Range("N3").MergeArea.Cells(1, 1).ClearContents
    ws.Range("N6").MergeArea.Cells(1, 1).ClearContents
    ws.Range("M4").Font.Size = 9
    ws.Range("M5").Font.Size = 9

    ' Panel lines count beside panel summary.
    ws.Range("Q5").Value = "Panel lines"
    ws.Range("Q6").Formula = "=COUNTA(O13:O42)"
    ws.Range("O5:O6").ClearContents

    If Not LayoutRevAtLeastAA() Then RevWLegend ws
    RevWReplaceYellowEditable ws

    ws.Range("AD34").Value = "HOUSE STYLE INPUTS - confirm span limits and 4-way notch size (* required)"
    ws.Range("AD62").Value = "CONSTRUCTION OPTIONS - blank = default (first entry in each list)"
    ws.Range("AD60").Value = "Span limits and 4-way notch size are required (*). Other blanks = not checked; Generate shows a NOTE or WARNING."
    ws.Range("AD75").Value = "Frame depth and face: board size, member counts, seam members (on edge = doubled)"
    If Not LayoutRevAtLeastAA() Then
        ws.Range("E10").Value = "Enter product L x W x H (+ gaps); Generate sizes skids, stringers, deck, walls and lid. K4:M7 show counts. Limits: HOUSE STYLE INPUTS; member choices: CONSTRUCTION OPTIONS."
        ws.Range("J8").Value = "1 Size  >  2 Options  >  3 Generate  >  4 Export to SolidWorks  >  5 Cut List / Purchase"
        ws.Range("J8").Font.Size = 9
        ws.Range("J8").WrapText = True
    End If

    ws.Range("AD63:AH63").UnMerge
    ws.Range("AC63").Value = "Result:"
    ws.Range("AC63").Font.Size = 9
    ws.Range("AC63").Font.Color = RGB(100, 116, 139)
    RevWApplyStyle ws.Range("AD63:AH63"), "CrateResult", RGB(236, 253, 245), RGB(22, 101, 52), False, False, 11

    For Each nm In Array("AD24", "AD34", "AD60")
        With ws.Range(nm & ":AH" & Mid$(CStr(nm), 3)).MergeArea
            .WrapText = True
            .VerticalAlignment = xlTop
        End With
    Next nm

    ws.Range("D7").WrapText = True
    ws.Range("D7").VerticalAlignment = xlTop
    ws.Columns("D").ColumnWidth = 26
    ws.Range("D7").Formula = "='Purchase Summary'!A6"

    ws.Columns("X").ColumnWidth = 11
    ws.Range("X6").Font.Size = 10

    If Not ps Is Nothing And Not LayoutRevAtLeastAA() Then
        ps.Range("G4").Value = "Grand total"
        ps.Range("H4").Formula = "=C22"
        ps.Range("H4").NumberFormat = "$#,##0.00"
    End If

    dv = RevWSheetDropdownList()
    ApplyListDv ws.Range("N4"), dv
    ApplyListDv ws.Range("N5"), dv
    RevWSetBlankHint ws.Range("O4"), ws.Range("N4"), "OSB 7/16"
    RevWSetBlankHint ws.Range("O5"), ws.Range("N5"), "OSB 7/16"

    optNm = Split("opt_Skid,opt_StrProf,opt_StrOrient,opt_Deck,opt_WallFrame,opt_LidCleat,opt_ForkEntry", ",")
    r = 64
    For Each nm In optNm
        ws.Range("AF" & r & ":AH" & r).UnMerge
        optItems = Split(OptionList(CStr(nm)), ",")
        ApplyListDv ws.Range("AF" & r), OptionList(CStr(nm))
        RevWSetBlankHint ws.Range("AG" & r), ws.Range("AF" & r), optItems(0)
        r = r + 2
    Next nm
    ApplyOptionDropdowns ws

    If Not LayoutRevAtLeastAA() Then
        ws.Hyperlinks.Add Anchor:=ws.Range("J1").MergeArea.Cells(1, 1), Address:="", SubAddress:="'" & ws.Name & "'!AD62", _
            TextToDisplay:="More options (skids, stringers, deck, fork entry) >"
        ws.Range("A2").Value = "Job header ->"
        ws.Range("A2").Font.Size = 8
        ws.Range("A2").Font.Color = RGB(100, 116, 139)
    End If

    If Not cut Is Nothing Then
        cut.Range("J1").Formula = "=""Panel Cut List " & ChrW(8212) & " ""&AppRev&"" (sheets)"""
    End If

    ws.Range("P8").ClearContents
    UpdateStatusLine ws
    wb.Worksheets("Designer Calculator").Activate
    win.ScrollRow = 1
    win.ScrollColumn = 1
    If Application.UserControl Then ws.Range("A1").Select
    On Error GoTo 0
End Sub

Public Sub ApplyRevXTextFit()
    Dim wb As Workbook, ws As Worksheet, ps As Worksheet, cut As Worksheet
    Dim nm As Variant, r As Long, t As String, note As String
    Set wb = ThisWorkbook
    ApplyRevWWorkbookFixes
    On Error Resume Next
    Set ws = wb.Worksheets("Designer Calculator")
    ws.Unprotect Password:=""
    Set ps = wb.Worksheets("Purchase Summary")
    If Not ps Is Nothing Then ps.Unprotect Password:=""
    Set cut = wb.Worksheets("Cut List")
    If Not cut Is Nothing Then cut.Unprotect Password:=""

    ws.Range("J2").Value = "Length (in) *"
    ws.Range("L2").Value = "Width (in) *"
    ws.Range("J3").Value = "Height (in) *  0=pallet"
    ws.Range("L7").Value = "Clear inside"
    If Not LayoutRevAtLeastAA() Then ws.Range("J6").Value = "Skid height"
    ws.Range("J7").Value = "Weight tier"
    ws.Range("J11").Value = "Top gap (in)"
    ws.Range("L11").Value = "Cushion (in)"
    ws.Range("L11").WrapText = False
    ws.Range("L11").Font.Size = 8
    SetRangeNote ws.Range("L11"), "Bottom cushion gap (in); 0 = off"
    ws.Range("L10").Value = "Lay-down OK?"
    ws.Range("L10").WrapText = False
    If Not LayoutRevAtLeastAA() Then
        ws.Range("J8").Value = "Size > Options > Generate > Export > Cut List"
        ws.Range("J8").WrapText = False
        ws.Range("J8").Font.Size = 9
        note = "Enter product L x W x H (+ gaps); Generate sizes skids, stringers, deck, walls and lid. K4:M7 show counts. Limits: HOUSE STYLE INPUTS; member choices: CONSTRUCTION OPTIONS."
        ws.Range("E10").Value = "Enter size"
        ws.Range("E10").Font.Size = 8
        SetRangeNote ws.Range("E10"), note
        ws.Range("H3").Value = "No unit col/suffix"
        ws.Range("H3").Font.Size = 8
        ws.Range("Q5").Value = "Panels"
    End If
    ws.Range("T5").Value = "Sheets"
    ws.Range("X5").Value = "Efficiency"
    ws.Range("O12").Value = "Desc."
    ws.Range("Q12").Value = "W (in)"
    ws.Range("R12").Value = "H (in)"
    ws.Range("T12").Value = "Notes"
    ws.Range("U12").Value = "Sheet"
    ws.Range("X12").Value = "Rem (in" & ChrW(178) & ")"
    ws.Range("Z12").Value = "Valid."
    For Each nm In Array("O12", "Q12", "R12", "T12", "U12", "X12", "Z12")
        ws.Range(CStr(nm)).Font.Size = 9
    Next nm
    For Each nm In Array("M7", "G10", "P11", "K7")
        ws.Range(CStr(nm)).Font.Size = 9
    Next nm

    If Not LayoutRevAtLeastAA() Then
        ws.Range("J9:M9").WrapText = False
        ws.Range("J9:M9").ShrinkToFit = False
        EnsureT10DisplayLayout ws
    End If

    ' Rows 24 and 40:43 are shared with the lumber BOM (rows 13-42): keep their height equal to the other BOM rows
    ' and shrink the long house-style notes to fit their merge instead (full text stays in the cell / formula bar).
    For Each nm In Array("AD24", "AD40", "AD41", "AD42", "AD43")
        With ws.Range(CStr(nm)).MergeArea
            .WrapText = False
            .ShrinkToFit = True
            .VerticalAlignment = xlCenter
        End With
    Next nm
    ws.Rows(24).RowHeight = ws.Rows(23).RowHeight
    ws.Rows("40:43").RowHeight = ws.Rows(23).RowHeight
    With ws.Range("AD60").MergeArea
        .WrapText = True
        .VerticalAlignment = xlTop
    End With
    ws.Rows(60).RowHeight = 36
    ws.Range("AD63").WrapText = True
    ws.Range("AD63").Font.Size = 9
    ws.Range("AH35").Font.Size = 9

    ' Reference notes below the BOM: column A is only the narrow line-number column, so never wrap there.
    ' A label with an explanation in B is folded into B ("Label - explanation"); the rest spill into empty cells.
    Dim lbl As String, expl As String
    For r = 83 To 97
        lbl = Trim$(CStr(ws.Range("A" & r).Value & ""))
        expl = CStr(ws.Range("B" & r).Value & "")
        If Len(lbl) > 0 And Len(Trim$(expl)) > 0 Then
            If Left$(expl, Len(lbl) + 3) <> lbl & " - " Then ws.Range("B" & r).Value = lbl & " - " & expl
            ws.Range("A" & r).ClearContents
        End If
        ws.Range("A" & r & ":B" & r).WrapText = False
        ws.Range("A" & r & ":B" & r).Font.Size = 9
    Next r
    If ws.Rows(63).RowHeight < 26 Then ws.Rows(63).RowHeight = 26

    If Not LayoutRevAtLeastAA() Then
        ws.Range("A100:H103").Locked = False
        On Error Resume Next
        If Not ws.Range("A100").MergeCells Then ws.Range("A100:H103").Merge
        ws.Range("A100").Value = ""
        ws.Range("A100").WrapText = True
        ws.Range("A100").VerticalAlignment = xlTop
        ws.Range("A100").Font.Size = 9
        ws.Range("A100").Font.Color = RGB(100, 116, 139)
        ws.Range("A100:H103").Locked = False
    End If

    If Not ps Is Nothing Then
        ' A3 is a LIVE formula (mirrors the Designer A4 price warning): never overwrite it. Fit it in A3:I3 instead.
        If Not ps.Range("A3").HasFormula Then
            ps.Range("A3").Formula = "=IF(LEFT('Designer Calculator'!A4,5)=""PRICE"",'Designer Calculator'!A4,"""")"
        End If
        If Not ps.Range("A3").MergeCells Then
            If Application.WorksheetFunction.CountA(ps.Range("B3:I3")) = 0 Then ps.Range("A3:I3").Merge
        End If
        ps.Range("A3").MergeArea.WrapText = False
        ps.Range("A3").MergeArea.ShrinkToFit = True
        ps.Range("A22").Value = "COMBINED COST"
        ' Column I is part of the BUY LIST spill (A9 = FILTER of A40:K139) and the helper table I40:I139 is formulas
        ' (Stock Lumber notes). Never type into them: a constant in I9:I39 blocks the spill (#SPILL!).
        ps.Range("I8").Value = "Notes"
        For r = 9 To 39
            If Not ps.Cells(r, 9).HasFormula And CStr(ps.Cells(r, 9).Formula) = "Est. avg (quote)" Then ps.Cells(r, 9).ClearContents
        Next r
        For r = 40 To 139
            If Not ps.Cells(r, 9).HasFormula And CStr(ps.Cells(r, 9).Formula) = "Est. avg (quote)" Then
                ps.Cells(r, 9).Formula = "=IF('Stock Lumber'!E" & (r - 35) & "="""","""",'Stock Lumber'!E" & (r - 35) & ")"
            End If
        Next r
        ps.Columns("I").ColumnWidth = 24
        ps.Range("I9:I39").ShrinkToFit = True
        ps.Range("I40:I139").ShrinkToFit = True
    End If

    UpdateStatusLine ws
    RefreshT10Display ws
    On Error GoTo 0
End Sub

Public Sub SetRangeNote(ByVal rng As Range, ByVal txt As String)
    Dim target As Range
    On Error Resume Next
    Set target = rng.MergeArea.Cells(1, 1)
    target.ClearComments
    If Len(Trim$(txt)) = 0 Then Exit Sub
    target.AddComment Trim$(txt)
    If Not target.Comment Is Nothing Then target.Comment.Visible = False
    On Error GoTo 0
End Sub
