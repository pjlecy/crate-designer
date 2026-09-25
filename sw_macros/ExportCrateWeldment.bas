Attribute VB_Name = "ExportCrateWeldment"
' SolidWorks VBA macro SOURCE (import this .bas into a new macro, then save it as
' sw_macros\ExportCrateWeldment.swp - see sw_macros\SW_REBUILD_STEPS.md).
' Entry point: main. Excel "Export to SolidWorks" calls RunMacro2 -> main.
' Reads <designer folder>\Exports\sw_placement.csv written by Generate / Export.
' Optional first run: CreateLumberProfiles (weldment profiles in sw_profiles\).
' Rev T builds the pack 5 house-style crate exactly as the CSV lists it (2x6 ply skids, flat 2x6
' stringers and deck, 2x4 wall / lid frames outside the sheathing, OSB panels); a spliced member
' arrives as its two cut pieces.
' Lumber: Structural Member weldment when a profile file exists, else solid boxes. Weldment groups
' are profile + run axis + thickness axis, so every member of a group needs the same profile
' rotation; angled members (diagonals) are always solid boxes.
' Panels: always solid boxes at the real sheet thickness from the CSV.
'
' Rev S and Rev T source changes are NOT yet tested inside SolidWorks.

Option Explicit

' False: CSV axes (X = length, Y = width, Z = up). True: the axes of reference\crate example.STEP
' (X = width, Y = up, Z = length), so the part overlays Peter's reference model.
Const MATCH_REFERENCE_AXES As Boolean = False

Dim swApp As Object
Dim gProfMap As Object   ' key -> Array(widthIn, heightIn, fileName)

Sub main()
    ExportCrateWeldment
End Sub

Function MinD(ByVal a As Double, ByVal b As Double) As Double
    If a < b Then MinD = a Else MinD = b
End Function

Function MaxD(ByVal a As Double, ByVal b As Double) As Double
    If a > b Then MaxD = a Else MaxD = b
End Function

' CSV (x, y, z) -> build axes (see MATCH_REFERENCE_AXES).
Sub MapPoint(ByRef x As Double, ByRef y As Double, ByRef z As Double)
    Dim t As Double
    If Not MATCH_REFERENCE_AXES Then Exit Sub
    t = x: x = y: y = z: z = t
End Sub

Function MapAxis(ByVal a As String) As String
    MapAxis = a
    If Not MATCH_REFERENCE_AXES Then Exit Function
    Select Case a
        Case "X": MapAxis = "Z"
        Case "Y": MapAxis = "X"
        Case "Z": MapAxis = "Y"
    End Select
End Function

' "X" / "Y" / "Z" for an axis-aligned member, "D" for an angled one.
Function RunAxis(ByVal dx As Double, ByVal dy As Double, ByVal dz As Double) As String
    Dim L As Double
    L = Sqr(dx * dx + dy * dy + dz * dz)
    RunAxis = "D"
    If L < 0.0001 Then Exit Function
    If Abs(dx) / L > 0.9999 Then
        RunAxis = "X"
    ElseIf Abs(dy) / L > 0.9999 Then
        RunAxis = "Y"
    ElseIf Abs(dz) / L > 0.9999 Then
        RunAxis = "Z"
    End If
End Function

Function FmtIn(ByVal v As Double) As String
    FmtIn = Format(v, "0.0###")
End Function

Function InchToM(ByVal inches As Double) As Double
    InchToM = inches * 0.0254
End Function

Function NormKey(ByVal key As String) As String
    NormKey = LCase$(Replace(Replace(Trim$(key), " ", ""), ChrW(215), "x"))
End Function

Function ReadRootFile(ByVal fso As Object, ByVal rootFile As String, ByRef line As String) As Boolean
    Dim ts As Object
    ReadRootFile = False
    line = ""
    If Not fso.FileExists(rootFile) Then Exit Function
    Set ts = fso.OpenTextFile(rootFile, 1)
    If Not ts.AtEndOfStream Then line = Trim$(ts.ReadLine)
    ts.Close
    If Len(line) > 0 And fso.FolderExists(line) Then ReadRootFile = True
End Function

' Designer folder, in this order:
'   1. CRATE_DESIGNER_ROOT environment variable
'   2. the folder above this macro (sw_macros\..) when it holds Exports\sw_placement.csv
'   3. crate_root.txt next to the macro or in ..\Exports (written by Excel on each export)
'   4. the folder above this macro when it has an Exports folder
Function DesignerRoot() As String
    Dim fso As Object
    Dim envRoot As String, macroPath As String, macroDir As String
    Dim parentDir As String, line As String

    Set fso = CreateObject("Scripting.FileSystemObject")
    DesignerRoot = ""

    envRoot = Trim$(Environ$("CRATE_DESIGNER_ROOT"))
    If Len(envRoot) > 0 Then
        If fso.FolderExists(envRoot) Then
            DesignerRoot = envRoot
            Exit Function
        End If
    End If

    On Error Resume Next
    If swApp Is Nothing Then Set swApp = Application.SldWorks
    macroPath = ""
    If Not swApp Is Nothing Then macroPath = CStr(swApp.GetCurrentMacroPathName & "")
    On Error GoTo 0

    If Len(macroPath) > 0 And fso.FileExists(macroPath) Then
        macroDir = fso.GetParentFolderName(macroPath)
        parentDir = fso.GetParentFolderName(macroDir)
        If fso.FileExists(parentDir & "\Exports\sw_placement.csv") Then
            DesignerRoot = parentDir
            Exit Function
        End If
        If ReadRootFile(fso, macroDir & "\crate_root.txt", line) Then
            DesignerRoot = line
            Exit Function
        End If
        If ReadRootFile(fso, parentDir & "\Exports\crate_root.txt", line) Then
            DesignerRoot = line
            Exit Function
        End If
        If fso.FolderExists(parentDir & "\Exports") Then
            DesignerRoot = parentDir
            Exit Function
        End If
    End If

    MsgBox "Cannot find the crate designer folder." & vbCrLf & _
           "Keep this macro in <designer folder>\sw_macros and press Generate or" & vbCrLf & _
           "Export to SolidWorks in Excel first (writes Exports\sw_placement.csv)." & vbCrLf & _
           "Or set the environment variable CRATE_DESIGNER_ROOT.", vbExclamation
End Function

' sw_profiles\profile_map.csv: ProfileKey,File,WidthIn,HeightIn,Notes
Sub LoadProfileMap(ByVal root As String)
    Dim fso As Object, ts As Object, cols As Variant, path As String, textLine As String
    Set gProfMap = CreateObject("Scripting.Dictionary")
    Set fso = CreateObject("Scripting.FileSystemObject")
    path = root & "\sw_profiles\profile_map.csv"
    If Not fso.FileExists(path) Then Exit Sub
    Set ts = fso.OpenTextFile(path, 1)
    If Not ts.AtEndOfStream Then ts.ReadLine
    Do While Not ts.AtEndOfStream
        textLine = ts.ReadLine
        If Len(Trim$(textLine)) > 0 Then
            cols = SplitCSV(textLine)
            If UBound(cols) >= 3 Then
                If Val(cols(2)) > 0 And Val(cols(3)) > 0 Then
                    gProfMap(NormKey(cols(0))) = Array(Val(cols(2)), Val(cols(3)), Trim$(cols(1)))
                End If
            End If
        End If
    Loop
    ts.Close
End Sub

' Actual dressed size (face w x thickness h, inches). profile_map.csv first, then built-in table.
Function ProfileWH(ByVal key As String, ByRef w As Double, ByRef h As Double) As Boolean
    Dim k As String
    k = NormKey(key)
    If Not gProfMap Is Nothing Then
        If gProfMap.Exists(k) Then
            w = gProfMap(k)(0): h = gProfMap(k)(1)
            ProfileWH = True
            Exit Function
        End If
    End If
    Select Case k
        Case "1x4": w = 3.5: h = 0.75
        Case "1x6": w = 5.5: h = 0.75
        Case "2x3": w = 2.5: h = 1.5
        Case "2x4": w = 3.5: h = 1.5
        Case "2x6": w = 5.5: h = 1.5
        Case "4x4": w = 3.5: h = 3.5
        Case "4x6": w = 5.5: h = 3.5
        Case Else: w = 3.5: h = 1.5: ProfileWH = False: Exit Function
    End Select
    ProfileWH = True
End Function

Function ProfileFile(ByVal root As String, ByVal key As String) As String
    Dim fso As Object, k As String, f As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    k = NormKey(key)
    If Not gProfMap Is Nothing Then
        If gProfMap.Exists(k) Then
            f = root & "\sw_profiles\" & gProfMap(k)(2)
            If Len(gProfMap(k)(2)) > 0 And fso.FileExists(f) Then ProfileFile = f: Exit Function
        End If
    End If
    If InStr(k, "/") > 0 Or InStr(k, "\") > 0 Then Exit Function
    f = root & "\sw_profiles\" & k & ".sldlfp"
    If fso.FileExists(f) Then ProfileFile = f: Exit Function
    f = root & "\sw_profiles\" & k & ".sldprt"
    If fso.FileExists(f) Then ProfileFile = f
End Function

Function SplitCSV(ByVal csvLine As String) As Variant
    Dim result As Collection
    Dim i As Long, ch As String, field As String, inQ As Boolean
    Dim arr() As String, n As Long, v As Variant

    Set result = New Collection
    field = ""
    inQ = False
    For i = 1 To Len(csvLine)
        ch = Mid$(csvLine, i, 1)
        If ch = """" Then
            If inQ And i < Len(csvLine) And Mid$(csvLine, i + 1, 1) = """" Then
                field = field & """"
                i = i + 1
            Else
                inQ = Not inQ
            End If
        ElseIf ch = "," And Not inQ Then
            result.Add field
            field = ""
        Else
            field = field & ch
        End If
    Next i
    result.Add field

    n = result.Count
    ReDim arr(0 To n - 1)
    i = 0
    For Each v In result
        arr(i) = CStr(v)
        i = i + 1
    Next v
    SplitCSV = arr
End Function

Sub CreateLumberProfiles()
    Dim Part As Object, sk As Object
    Dim fso As Object, dir As String, pathLfp As String, pathPrt As String
    Dim keys As Variant, i As Long, w As Double, h As Double, key As String
    Dim errors As Long, warnings As Long, root As String
    Dim okCount As Long

    Set swApp = Application.SldWorks
    root = DesignerRoot()
    If Len(root) = 0 Then Exit Sub
    LoadProfileMap root

    Set fso = CreateObject("Scripting.FileSystemObject")
    dir = root & "\sw_profiles\"
    If Not fso.FolderExists(dir) Then fso.CreateFolder dir

    If gProfMap.Count > 0 Then keys = gProfMap.keys Else keys = Array("1x4", "1x6", "2x3", "2x4", "2x6", "4x4", "4x6")
    okCount = 0
    For i = LBound(keys) To UBound(keys)
        key = CStr(keys(i))
        If Not ProfileWH(key, w, h) Then GoTo NextI
        pathLfp = dir & key & ".sldlfp"
        pathPrt = dir & key & ".sldprt"

        Set Part = swApp.NewPart
        If Part Is Nothing Then GoTo NextI

        On Error Resume Next
        Part.Extension.SelectByID2 "Front Plane", "PLANE", 0, 0, 0, False, 0, Nothing, 0
        Set sk = Part.SketchManager
        sk.InsertSketch True
        sk.CreateCenterRectangle 0, 0, 0, InchToM(w / 2#), InchToM(h / 2#), 0
        sk.InsertSketch True
        Part.SaveAs4 pathPrt, 0, 1, errors, warnings
        Part.SaveAs4 pathLfp, 0, 1, errors, warnings
        On Error GoTo 0

        If fso.FileExists(pathLfp) Or fso.FileExists(pathPrt) Then okCount = okCount + 1
        swApp.CloseDoc Part.GetTitle
NextI:
    Next i

    MsgBox "Profile create finished (" & okCount & " of " & (UBound(keys) - LBound(keys) + 1) & ")." & vbCrLf & _
           "Folder: " & dir & vbCrLf & vbCrLf & _
           "If Structural Member still fails, open each .sldprt and use" & vbCrLf & _
           "File > Save As > Library Feature Part (*.sldlfp), then re-run Export." & vbCrLf & _
           "Export also builds solid boxes if weldment insert fails.", _
           vbInformation
End Sub

Sub Cross(ByRef a() As Double, ByRef b() As Double, ByRef c() As Double)
    c(0) = a(1) * b(2) - a(2) * b(1)
    c(1) = a(2) * b(0) - a(0) * b(2)
    c(2) = a(0) * b(1) - a(1) * b(0)
End Sub

Function Unit(ByRef v() As Double) As Double
    Dim n As Double
    n = Sqr(v(0) * v(0) + v(1) * v(1) + v(2) * v(2))
    If n > 0.0000001 Then v(0) = v(0) / n: v(1) = v(1) / n: v(2) = v(2) / n
    Unit = n
End Function

' Solid box of size sx x sy x sz (metres) with its corner at the origin, axis-aligned.
' CreateBodyFromBox3 does not document which of width/length lands on X, so check and retry.
Function OriginBox(ByVal modeler As Object, ByVal sx As Double, ByVal sy As Double, ByVal sz As Double) As Object
    Dim bd(0 To 8) As Double, body As Object, bb As Variant, attempt As Long
    For attempt = 0 To 1
        bd(0) = sx / 2#: bd(1) = sy / 2#: bd(2) = 0#
        bd(3) = 0#: bd(4) = 0#: bd(5) = 1#
        If attempt = 0 Then bd(6) = sx: bd(7) = sy Else bd(6) = sy: bd(7) = sx
        bd(8) = sz
        Set body = modeler.CreateBodyFromBox3(bd)
        If Not body Is Nothing Then
            bb = body.GetBodyBox
            If IsArray(bb) Then
                If Abs((bb(3) - bb(0)) - sx) < 0.00001 And Abs((bb(4) - bb(1)) - sy) < 0.00001 Then
                    Set OriginBox = body
                    Exit Function
                End If
            Else
                Set OriginBox = body
                Exit Function
            End If
        End If
    Next attempt
End Function

' One member as a solid (CSV inches). Panels: the start/end points are opposite corners of the
' sheet and thick is the sheet thickness along thickAxis. Lumber: the points are the centreline,
' face is the width across it and thick is along thickAxis (so diagonals come out angled).
Function AddMemberBox(ByVal Part As Object, ByVal isPanel As Boolean, _
    ByVal x1 As Double, ByVal y1 As Double, ByVal z1 As Double, _
    ByVal x2 As Double, ByVal y2 As Double, ByVal z2 As Double, _
    ByVal faceIn As Double, ByVal thickIn As Double, ByVal thickAxis As String) As Boolean

    Dim modeler As Object, mathUtil As Object, body As Object, xForm As Object, feat As Object
    Dim e1(0 To 2) As Double, e2(0 To 2) As Double, e3(0 To 2) As Double
    Dim p1(0 To 2) As Double, p2(0 To 2) As Double, o(0 To 2) As Double, ext(0 To 2) As Double
    Dim sz(0 To 2) As Double, arr(0 To 15) As Double
    Dim L As Double, i As Long, ta As Long

    AddMemberBox = False
    p1(0) = x1: p1(1) = y1: p1(2) = z1
    p2(0) = x2: p2(1) = y2: p2(2) = z2
    ta = InStr("XYZ", UCase$(Left$(Trim$(thickAxis), 1))) - 1

    If isPanel Then
        If ta < 0 Then
            ta = 0
            For i = 1 To 2
                If Abs(p2(i) - p1(i)) < Abs(p2(ta) - p1(ta)) Then ta = i
            Next i
        End If
        For i = 0 To 2
            ext(i) = Abs(p2(i) - p1(i))
            o(i) = MinD(p1(i), p2(i))
            If i = ta Then ext(i) = thickIn: o(i) = (p1(i) + p2(i)) / 2# - thickIn / 2#
        Next i
        If ext(0) <= 0.0001 Or ext(1) <= 0.0001 Or ext(2) <= 0.0001 Then Exit Function
        e1(0) = 1#: e2(1) = 1#: e3(2) = 1#
        sz(0) = ext(0): sz(1) = ext(1): sz(2) = ext(2)
    Else
        For i = 0 To 2: e1(i) = p2(i) - p1(i): Next i
        L = Unit(e1)
        If L < 0.0001 Or faceIn <= 0 Or thickIn <= 0 Then Exit Function
        If ta < 0 Then ta = 2
        e3(ta) = 1#
        If Abs(e1(ta)) > 0.999 Then
            ' member runs along its own thickness axis (e.g. a post): pick another thickness direction
            e3(ta) = 0#
            If ta = 0 Then e3(1) = 1# Else e3(0) = 1#
        End If
        ' make e3 exactly perpendicular to e1, then e2 = e3 x e1 (right-handed frame)
        L = e3(0) * e1(0) + e3(1) * e1(1) + e3(2) * e1(2)
        For i = 0 To 2: e3(i) = e3(i) - L * e1(i): Next i
        Unit e3
        Cross e3, e1, e2
        L = Sqr((x2 - x1) ^ 2 + (y2 - y1) ^ 2 + (z2 - z1) ^ 2)
        For i = 0 To 2: o(i) = p1(i) - e2(i) * faceIn / 2# - e3(i) * thickIn / 2#: Next i
        sz(0) = L: sz(1) = faceIn: sz(2) = thickIn
    End If

    On Error GoTo Fail
    Set modeler = swApp.GetModeler
    Set mathUtil = swApp.GetMathUtility
    If modeler Is Nothing Or mathUtil Is Nothing Then GoTo Fail
    Set body = OriginBox(modeler, InchToM(sz(0)), InchToM(sz(1)), InchToM(sz(2)))
    If body Is Nothing Then GoTo Fail

    ' MathTransform layout: 0-8 rotation (rows = images of X, Y, Z), 9-11 translation, 12 scale, 13-15 unused
    For i = 0 To 2
        arr(i) = e1(i): arr(3 + i) = e2(i): arr(6 + i) = e3(i)
        arr(9 + i) = InchToM(o(i))
    Next i
    arr(12) = 1#
    Set xForm = mathUtil.CreateTransform(arr)
    If xForm Is Nothing Then GoTo Fail
    body.ApplyTransform xForm

    Set feat = Part.CreateFeatureFromBody3(body, False, 0)
    If feat Is Nothing Then Set feat = Part.CreateFeatureFromBody3(body, False, 1)
    AddMemberBox = Not (feat Is Nothing)
    Exit Function
Fail:
    AddMemberBox = False
End Function

Sub ExportCrateWeldment()
    Dim Part As Object
    Dim fso As Object, ts As Object
    Dim csvPath As String, textLine As String, cols As Variant
    Dim dict As Object, k As Variant, item As Variant
    Dim profFile As String, outPath As String, root As String, grp As String, key As String
    Dim feat As Object
    Dim x1 As Double, y1 As Double, z1 As Double, x2 As Double, y2 As Double, z2 As Double
    Dim errors As Long, warnings As Long
    Dim sketchName As String
    Dim faceW As Double, thickH As Double, axis As String, isPanel As Boolean
    Dim weldOk As Long, boxOk As Long, boxFail As Long, panelOk As Long
    Dim usedFallback As Boolean
    Dim msg As String
    Dim grpCount As Object, runAx As String, ta As Long, ra As Long, i As Long, nBodies As Long
    Dim p1(0 To 2) As Double, p2(0 To 2) As Double, bbLo(0 To 2) As Double, bbHi(0 To 2) As Double
    Dim lo As Double, hi As Double, half As Double, sx As Double, sy As Double, sz As Double, groups As String

    Set swApp = Application.SldWorks
    root = DesignerRoot()
    If Len(root) = 0 Then Exit Sub
    LoadProfileMap root

    Set fso = CreateObject("Scripting.FileSystemObject")
    csvPath = root & "\Exports\sw_placement.csv"
    If Not fso.FileExists(csvPath) Then
        MsgBox "Missing " & csvPath & vbCrLf & "Run Generate / Export in Excel first.", vbExclamation
        Exit Sub
    End If

    ' CSV: MemberID,Group,ProfileKey,QtyInstance,X1,Y1,Z1,X2,Y2,Z2,Length,Description,FaceIn,ThickIn,ThickAxis,SpliceID
    Set dict = CreateObject("Scripting.Dictionary")
    Set grpCount = CreateObject("Scripting.Dictionary")
    Set ts = fso.OpenTextFile(csvPath, 1)
    If Not ts.AtEndOfStream Then ts.ReadLine
    Do While Not ts.AtEndOfStream
        textLine = ts.ReadLine
        If Len(Trim$(textLine)) = 0 Then GoTo Cont
        cols = SplitCSV(textLine)
        If UBound(cols) < 11 Then GoTo Cont
        grp = LCase$(Trim$(cols(1)))
        key = NormKey(cols(2))
        isPanel = (Left$(grp, 5) = "panel")
        faceW = 0: thickH = 0: axis = ""
        If UBound(cols) >= 14 Then
            faceW = Val(cols(12)): thickH = Val(cols(13)): axis = UCase$(Trim$(cols(14)))
        End If
        If faceW <= 0 Or thickH <= 0 Then
            If isPanel Then GoTo Cont   ' legacy CSV without sheet thickness: re-export from Excel Rev S or later
            Call ProfileWH(key, faceW, thickH)
        End If
        For i = 0 To 2
            p1(i) = Val(cols(4 + i)): p2(i) = Val(cols(7 + i))
        Next i
        runAx = RunAxis(p2(0) - p1(0), p2(1) - p1(1), p2(2) - p1(2))
        ' Bounding box in CSV axes (angled members: end points only, they sit inside the frame)
        ta = InStr("XYZ", Left$(axis & " ", 1)) - 1
        ra = InStr("XYZ", runAx) - 1
        For i = 0 To 2
            lo = MinD(p1(i), p2(i)): hi = MaxD(p1(i), p2(i))
            If isPanel Then
                If i = ta Then lo = (p1(i) + p2(i)) / 2# - thickH / 2#: hi = lo + thickH
            ElseIf ra >= 0 And ta >= 0 And i <> ra Then
                If i = ta Then half = thickH / 2# Else half = faceW / 2#
                lo = lo - half: hi = hi + half
            End If
            If nBodies = 0 Or lo < bbLo(i) Then bbLo(i) = lo
            If nBodies = 0 Or hi > bbHi(i) Then bbHi(i) = hi
        Next i
        nBodies = nBodies + 1
        grp = Trim$(cols(1))
        grpCount(grp) = grpCount(grp) + 1
        MapPoint p1(0), p1(1), p1(2)
        MapPoint p2(0), p2(1), p2(2)
        axis = MapAxis(axis)
        If isPanel Then
            key = "|panel|"
        Else
            key = key & "|" & MapAxis(runAx) & "|" & axis
        End If
        If Not dict.Exists(key) Then dict.Add key, New Collection
        dict(key).Add Array(p1(0), p1(1), p1(2), p2(0), p2(1), p2(2), faceW, thickH, axis, isPanel)
Cont:
    Loop
    ts.Close

    If dict.Count = 0 Then
        MsgBox "No members in CSV", vbExclamation
        Exit Sub
    End If

    Set Part = swApp.NewPart
    swApp.Visible = True
    usedFallback = False
    weldOk = 0: boxOk = 0: boxFail = 0: panelOk = 0

    For Each k In dict.keys
        profFile = ""
        If k <> "|panel|" And InStr(CStr(k), "|D|") = 0 Then profFile = ProfileFile(root, Split(CStr(k), "|")(0))

        If Len(profFile) > 0 Then
            Part.Insert3DSketch2 True
            For Each item In dict(k)
                x1 = InchToM(CDbl(item(0))): y1 = InchToM(CDbl(item(1))): z1 = InchToM(CDbl(item(2)))
                x2 = InchToM(CDbl(item(3))): y2 = InchToM(CDbl(item(4))): z2 = InchToM(CDbl(item(5)))
                Part.SketchManager.CreateLine x1, y1, z1, x2, y2, z2
            Next item
            Part.Insert3DSketch2 True

            On Error Resume Next
            sketchName = Part.FeatureByPositionReverse(0).Name
            Part.ClearSelection2 True
            Part.Extension.SelectByID2 sketchName, "SKETCH", 0, 0, 0, False, 0, Nothing, 0
            Set feat = Nothing
            Set feat = Part.FeatureManager.InsertStructuralWeldment5(profFile, 1, True, Nothing, Nothing, Nothing, Nothing)
            If feat Is Nothing Then Set feat = Part.FeatureManager.InsertStructuralWeldment4(profFile, 1, True, Nothing)
            If feat Is Nothing Then Set feat = Part.FeatureManager.InsertStructuralWeldment3(profFile, 1, True)
            On Error GoTo 0

            If Not feat Is Nothing Then
                weldOk = weldOk + 1
                GoTo NextProf
            End If
            usedFallback = True
        ElseIf k <> "|panel|" Then
            usedFallback = True
        End If

        For Each item In dict(k)
            If AddMemberBox(Part, CBool(item(9)), CDbl(item(0)), CDbl(item(1)), CDbl(item(2)), _
                    CDbl(item(3)), CDbl(item(4)), CDbl(item(5)), CDbl(item(6)), CDbl(item(7)), CStr(item(8))) Then
                If CBool(item(9)) Then panelOk = panelOk + 1 Else boxOk = boxOk + 1
            Else
                boxFail = boxFail + 1
            End If
        Next item
NextProf:
    Next k

    Part.ForceRebuild3 True
    outPath = root & "\Exports\Crate_Weldment_" & Format(Now, "yyyymmdd_hhnnss") & ".SLDPRT"
    Part.SaveAs4 outPath, 0, 1, errors, warnings

    For Each k In grpCount.keys
        groups = groups & IIf(Len(groups) > 0, ", ", "") & k & " " & grpCount(k)
    Next k
    sx = bbHi(0) - bbLo(0): sy = bbHi(1) - bbLo(1): sz = bbHi(2) - bbLo(2)
    MapPoint sx, sy, sz
    msg = "Saved " & outPath & vbCrLf & vbCrLf & _
          "Bodies in the CSV: " & nBodies & " (" & groups & ")" & vbCrLf & _
          "CSV bounding box (" & IIf(MATCH_REFERENCE_AXES, "reference axes X width, Y up, Z length", "X length, Y width, Z up") & "): " & _
          FmtIn(sx) & " x " & FmtIn(sy) & " x " & FmtIn(sz) & " in" & vbCrLf & _
          "Weldment profile groups OK: " & weldOk & vbCrLf & _
          "Solid lumber boxes OK: " & boxOk & vbCrLf & _
          "Panels OK: " & panelOk & vbCrLf & _
          "Members failed: " & boxFail & vbCrLf & vbCrLf & _
          "Reference crate (inside 56.125 x 31.125 x 33): 44 bodies, 60 x 35 x 40.9375 in" & _
          IIf(MATCH_REFERENCE_AXES, " (35 x 40.9375 x 60 in these axes)", "") & " - see SW_REBUILD_STEPS.md."
    If usedFallback And weldOk = 0 Then
        msg = msg & vbCrLf & vbCrLf & _
              "Lumber built as solid boxes (weldment profiles missing or insert failed)." & vbCrLf & _
              "Optional: run CreateLumberProfiles, then re-export for Structural Members."
    ElseIf weldOk > 0 Then
        msg = msg & vbCrLf & vbCrLf & _
              "Structural Member groups use SolidWorks' default profile rotation: check that skids, stringers" & vbCrLf & _
              "and deck boards lie flat and wall / lid frame members lie flat on the sheathing; fix a group" & vbCrLf & _
              "with its Rotation angle (90) in the Structural Member PropertyManager."
    End If
    MsgBox msg, vbInformation
End Sub
