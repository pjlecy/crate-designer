Option Explicit

' Construction options (pack 7). Every option is a workbook-level name on the Designer CONSTRUCTION OPTIONS
' block; opt_WallSheath / opt_LidSheath name the existing wall / lid material cells N4 / N5. Blank = the
' first list entry, which is the pack 5 house style; text that is not listed = that default plus a warning.
' LUMBER_SIZES / PANEL_SIZES are the one table of actual sizes (lumber thickness x width, sheet thickness).

Public Const OPTION_NAMES As String = "opt_Skid,opt_StrProf,opt_StrOrient,opt_Deck,opt_WallSheath,opt_WallFrame," & _
    "opt_LidSheath,opt_LidCleat,opt_ForkEntry"
' Options with their own cell in the block (the sheathing options live in N4 / N5).
Public Const OPTION_INPUTS As String = "opt_Skid,opt_StrProf,opt_StrOrient,opt_Deck,opt_WallFrame,opt_LidCleat,opt_ForkEntry"
Public Const SEAM_PROF As String = "2x6"
Public Const JOIST_PROF As String = "2x4"
Private Const LUMBER_SIZES As String = "1x4=0.75x3.5;1x6=0.75x5.5;2x3=1.5x2.5;2x4=1.5x3.5;2x6=1.5x5.5;2x8=1.5x7.25;" & _
    "4x4=3.5x3.5;4x6=3.5x5.5;6x6=5.5x5.5"
Private Const PANEL_SIZES As String = "OSB 7/16=0.4375;PLY 1/2=0.5;PLY 3/4=0.75"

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

' Sheet thickness: the panel table first, then the thickness written in the name ("Plywood 5/8").
Public Function SheathThick(ByVal mat As String) As Double
    Dim e As Variant, k As Long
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
        Case "opt_strprof": OptionList = "2x6,2x4,2x8"
        Case "opt_strorient": OptionList = "flat,on edge"
        Case "opt_deck": OptionList = "2x6 boards,2x4 boards,2x8 boards,PLY 3/4 solid,PLY 1/2 solid"
        Case "opt_wallsheath", "opt_lidsheath": OptionList = "OSB 7/16,PLY 1/2,PLY 3/4,(none)"
        Case "opt_wallframe": OptionList = "2x4 flat,2x4 on edge,2x6 flat"
        Case "opt_lidcleat": OptionList = "2x4,2x6"
        Case "opt_forkentry": OptionList = "2-way,4-way"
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
    End Select
End Function

' The "what it changes" note shown under each option row.
Public Function OptionNote(ByVal nm As String) As String
    Select Case LCase$(nm)
        Case "opt_skid": OptionNote = "Skid size / build: skid height h_skid, skid face, fork height, OD height"
        Case "opt_strprof": OptionNote = "Stringer lumber: stringer face, count and spacing"
        Case "opt_strorient": OptionNote = "flat = 1.5 in high; on edge = the lumber width high (raises deck and OD)"
        Case "opt_deck": OptionNote = "Boards: count and gap; PLY solid: sheets, seams on stringers / blocking"
        Case "opt_wallsheath": OptionNote = "Set in N4 (named opt_WallSheath): t_s, build-out bo, wall panels"
        Case "opt_wallframe": OptionNote = "Frame depth and face: bo, member counts, seam members (on edge = doubled)"
        Case "opt_lidsheath": OptionNote = "Set in N5 (named opt_LidSheath): t_l, lid panel, OD height"
        Case "opt_lidcleat": OptionNote = "Lid cleat face: long cleat count and cross pieces"
        Case "opt_forkentry": OptionNote = "4-way = partial 4-way: end-entry openings W x D; forks from the long faces as before"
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
    If LCase$(nm) = "opt_skid" And InStr(1, raw, "ply", vbTextCompare) > 0 And Len(SkidFromBuild(raw)) > 0 Then
        OptionValue = SkidFromBuild(raw)
        Exit Function
    End If
    AddWarn g, OptionLabel(nm) & " """ & raw & """ (" & ShopCellAddr(nm) & ") is not a listed option: using the default " & _
        items(0) & " (choose " & Replace(OptionList(nm), ",", " / ") & ")"
End Function

Private Function StockedSheet(ByVal mat As String) As Boolean
    Dim st As Worksheet, r As Long
    On Error Resume Next
    Set st = ThisWorkbook.Worksheets("Stock Sheets")
    On Error GoTo 0
    If st Is Nothing Then Exit Function
    For r = 5 To 54
        If StrComp(Trim$(CStr(st.Cells(r, 1).Value & "")), Trim$(mat), vbTextCompare) = 0 Then StockedSheet = True: Exit Function
    Next r
End Function

' Wall / lid sheathing: blank = OSB 7/16, (none) = no sheathing (""), a listed option, or any material on
' Stock Sheets / with a thickness in its name as typed; other text = OSB 7/16 plus a warning.
Private Function SheathValue(ByRef g As CrateGeom, ByVal nm As String) As String
    Dim raw As String, items() As String, i As Long, u As String
    items = Split(OptionList(nm), ",")
    raw = ShopText(nm)
    SheathValue = items(0)
    If Len(raw) = 0 Then Exit Function
    u = LCase$(Replace(raw, " ", ""))
    If u = "(none)" Or u = "none" Or u = "-" Or u = "n/a" Then SheathValue = "": Exit Function
    For i = 0 To UBound(items) - 1
        If OptKey(items(i)) = OptKey(raw) Then SheathValue = items(i): Exit Function
    Next i
    If StockedSheet(raw) Or raw Like "*#*" Then SheathValue = raw: Exit Function
    AddWarn g, OptionLabel(nm) & " """ & raw & """ (" & ShopCellAddr(nm) & ") is not a listed option or a stocked sheet: using the default " & items(0)
End Function

' Every construction option into the geometry: member profiles, faces, thicknesses and build-ups.
Public Sub LoadOptions(ByRef g As CrateGeom)
    Dim t As Double, w As Double
    g.skidBuild = OptionValue(g, "opt_Skid")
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

    g.strProf = OptionValue(g, "opt_StrProf")
    g.strOnEdge = (OptionValue(g, "opt_StrOrient") = "on edge")
    LumberSize g.strProf, t, w
    If g.strOnEdge Then g.stF = t: g.tStr = w Else g.stF = w: g.tStr = t

    g.deckOpt = OptionValue(g, "opt_Deck")
    g.deckPly = (Left$(g.deckOpt, 4) = "PLY ")
    If g.deckPly Then
        g.deckMat = Trim$(Replace(g.deckOpt, " solid", ""))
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
