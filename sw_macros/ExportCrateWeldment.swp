' SolidWorks macro — Tools > Macro > Run (entry: main)
' Excel Export tries RunMacro2 → main
' Requires: Exports\sw_placement.csv from Generate / Export
' First time (optional): run CreateLumberProfiles for weldment profiles
' Always builds solids: weldment when possible, else axis-aligned boxes

Option Explicit

Dim swApp As Object

Sub main()
    ExportCrateWeldment
End Sub

Function MinD(ByVal a As Double, ByVal b As Double) As Double
    If a < b Then MinD = a Else MinD = b
End Function

Function InchToM(ByVal inches As Double) As Double
    InchToM = inches * 0.0254
End Function

Function ReadRootFile(ByVal fso As Object, ByVal rootFile As String, ByRef line As String) As Boolean
    ReadRootFile = False
    line = ""
    If Not fso.FileExists(rootFile) Then Exit Function
    line = Trim$(fso.OpenTextFile(rootFile, 1).ReadLine)
    If Len(line) > 0 And fso.FolderExists(line) Then ReadRootFile = True
End Function

' Resolve project root without hardcoded user paths
Function DesignerRoot() As String
    Dim fso As Object
    Dim envRoot As String, macroPath As String, macroDir As String
    Dim parentDir As String, rootFile As String, line As String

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
        rootFile = macroDir & "\crate_root.txt"
        If ReadRootFile(fso, rootFile, line) Then
            DesignerRoot = line
            Exit Function
        End If
        parentDir = fso.GetParentFolderName(macroDir)
        rootFile = parentDir & "\Exports\crate_root.txt"
        If ReadRootFile(fso, rootFile, line) Then
            DesignerRoot = line
            Exit Function
        End If
        If fso.FolderExists(parentDir & "\Exports") And fso.FolderExists(parentDir & "\sw_profiles") Then
            DesignerRoot = parentDir
            Exit Function
        End If
    End If

    MsgBox "Cannot find crate designer root." & vbCrLf & _
           "From Excel: Generate or Export to SolidWorks" & vbCrLf & _
           "(writes Exports\crate_root.txt and sw_macros\crate_root.txt)." & vbCrLf & _
           "Or set environment variable CRATE_DESIGNER_ROOT.", vbExclamation
End Function

Function ProfileWH(ByVal key As String, ByRef w As Double, ByRef h As Double) As Boolean
    Select Case LCase$(Replace(Replace(key, " ", ""), ChrW(215), "x"))
        Case "1x4": w = 3.5: h = 0.75
        Case "2x3": w = 2.5: h = 1.5
        Case "2x4": w = 3.5: h = 1.5
        Case "2x6": w = 5.5: h = 1.5
        Case "4x4": w = 3.5: h = 3.5
        Case "4x6": w = 5.5: h = 3.5
        Case Else: w = 3.5: h = 1.5: ProfileWH = False: Exit Function
    End Select
    ProfileWH = True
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

    Set fso = CreateObject("Scripting.FileSystemObject")
    dir = root & "\sw_profiles\"
    If Not fso.FolderExists(dir) Then fso.CreateFolder dir

    keys = Array("1x4", "2x3", "2x4", "2x6", "4x4", "4x6")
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

' Axis-aligned rectangular solid (member coords in inches)
Function AddAxisAlignedLumber(ByVal Part As Object, _
    ByVal x1 As Double, ByVal y1 As Double, ByVal z1 As Double, _
    ByVal x2 As Double, ByVal y2 As Double, ByVal z2 As Double, _
    ByVal faceIn As Double, ByVal thickIn As Double) As Boolean

    Dim modeler As Object, body As Object, feat As Object
    Dim mathUtil As Object, xForm As Object
    Dim dx As Double, dy As Double, dz As Double
    Dim adx As Double, ady As Double, adz As Double
    Dim xmin As Double, ymin As Double, zmin As Double
    Dim Lx As Double, Ly As Double, Lz As Double
    Dim unitBox(0 To 8) As Double
    Dim arr(0 To 15) As Double

    AddAxisAlignedLumber = False
    dx = x2 - x1: dy = y2 - y1: dz = z2 - z1
    adx = Abs(dx): ady = Abs(dy): adz = Abs(dz)
    If adx < 0.0001 And ady < 0.0001 And adz < 0.0001 Then Exit Function

    If adx >= ady And adx >= adz Then
        xmin = InchToM(MinD(x1, x2))
        ymin = InchToM(((y1 + y2) / 2#) - faceIn / 2#)
        zmin = InchToM(((z1 + z2) / 2#) - thickIn / 2#)
        Lx = InchToM(adx): Ly = InchToM(faceIn): Lz = InchToM(thickIn)
    ElseIf ady >= adx And ady >= adz Then
        xmin = InchToM(((x1 + x2) / 2#) - faceIn / 2#)
        ymin = InchToM(MinD(y1, y2))
        zmin = InchToM(((z1 + z2) / 2#) - thickIn / 2#)
        Lx = InchToM(faceIn): Ly = InchToM(ady): Lz = InchToM(thickIn)
    Else
        xmin = InchToM(((x1 + x2) / 2#) - faceIn / 2#)
        ymin = InchToM(((y1 + y2) / 2#) - thickIn / 2#)
        zmin = InchToM(MinD(z1, z2))
        Lx = InchToM(faceIn): Ly = InchToM(thickIn): Lz = InchToM(adz)
    End If

    On Error GoTo Fail
    Set modeler = swApp.GetModeler
    Set mathUtil = swApp.GetMathUtility
    If modeler Is Nothing Or mathUtil Is Nothing Then GoTo Fail

    ' Unit cube then scale/translate (avoids CreateBodyFromBox3 Z=|X×Y| quirk)
    unitBox(0) = 0#: unitBox(1) = 0#: unitBox(2) = 0#
    unitBox(3) = 1#: unitBox(4) = 0#: unitBox(5) = 0#
    unitBox(6) = 0#: unitBox(7) = 1#: unitBox(8) = 0#
    Set body = modeler.CreateBodyFromBox3(unitBox)
    If body Is Nothing Then GoTo Fail

    arr(0) = Lx: arr(1) = 0#: arr(2) = 0#: arr(3) = 0#
    arr(4) = 0#: arr(5) = Ly: arr(6) = 0#: arr(7) = 0#
    arr(8) = 0#: arr(9) = 0#: arr(10) = Lz: arr(11) = 0#
    arr(12) = xmin: arr(13) = ymin: arr(14) = zmin: arr(15) = 1#
    Set xForm = mathUtil.CreateTransform(arr)
    If xForm Is Nothing Then GoTo Fail
    body.ApplyTransform xForm

    Set feat = Part.CreateFeatureFromBody3(body, False, 0)
    If feat Is Nothing Then Set feat = Part.CreateFeatureFromBody3(body, False, 1)
    AddAxisAlignedLumber = Not (feat Is Nothing)
    Exit Function
Fail:
    AddAxisAlignedLumber = False
End Function

Sub ExportCrateWeldment()
    Dim Part As Object
    Dim fso As Object, ts As Object
    Dim csvPath As String, textLine As String, cols() As String
    Dim dict As Object, k As Variant, item As Variant
    Dim profFile As String, outPath As String, root As String
    Dim feat As Object
    Dim x1 As Double, y1 As Double, z1 As Double, x2 As Double, y2 As Double, z2 As Double
    Dim errors As Long, warnings As Long
    Dim sketchName As String
    Dim faceW As Double, thickH As Double
    Dim weldOk As Long, boxOk As Long, boxFail As Long
    Dim usedFallback As Boolean
    Dim msg As String

    Set swApp = Application.SldWorks
    root = DesignerRoot()
    If Len(root) = 0 Then Exit Sub

    Set fso = CreateObject("Scripting.FileSystemObject")
    csvPath = root & "\Exports\sw_placement.csv"
    If Not fso.FileExists(csvPath) Then
        MsgBox "Missing " & csvPath & vbCrLf & "Run Generate / Export in Excel first.", vbExclamation
        Exit Sub
    End If

    Set dict = CreateObject("Scripting.Dictionary")
    Set ts = fso.OpenTextFile(csvPath, 1)
    If Not ts.AtEndOfStream Then ts.ReadLine
    Do While Not ts.AtEndOfStream
        textLine = ts.ReadLine
        If Len(Trim$(textLine)) = 0 Then GoTo Cont
        cols = SplitCSV(textLine)
        If UBound(cols) < 11 Then GoTo Cont
        k = LCase$(Trim$(cols(2)))
        If Not dict.Exists(k) Then dict.Add k, New Collection
        dict(k).Add Array(Val(cols(4)), Val(cols(5)), Val(cols(6)), Val(cols(7)), Val(cols(8)), Val(cols(9)))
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
    weldOk = 0: boxOk = 0: boxFail = 0

    For Each k In dict.Keys
        Call ProfileWH(CStr(k), faceW, thickH)
        profFile = root & "\sw_profiles\" & CStr(k) & ".sldlfp"
        If Not fso.FileExists(profFile) Then
            profFile = root & "\sw_profiles\" & CStr(k) & ".sldprt"
        End If

        If fso.FileExists(profFile) Then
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
        Else
            usedFallback = True
        End If

        For Each item In dict(k)
            If AddAxisAlignedLumber(Part, CDbl(item(0)), CDbl(item(1)), CDbl(item(2)), _
                    CDbl(item(3)), CDbl(item(4)), CDbl(item(5)), faceW, thickH) Then
                boxOk = boxOk + 1
            Else
                boxFail = boxFail + 1
            End If
        Next item
NextProf:
    Next k

    Part.ForceRebuild3 True
    outPath = root & "\Exports\Crate_Weldment_" & Format(Now, "yyyymmdd_hhnnss") & ".SLDPRT"
    Part.SaveAs4 outPath, 0, 1, errors, warnings

    msg = "Saved " & outPath & vbCrLf & vbCrLf & _
          "Weldment profile groups OK: " & weldOk & vbCrLf & _
          "Solid box members OK: " & boxOk & vbCrLf & _
          "Solid box members failed: " & boxFail
    If usedFallback And weldOk = 0 Then
        msg = msg & vbCrLf & vbCrLf & _
              "Built with solid boxes (weldment profiles missing or insert failed)." & vbCrLf & _
              "Optional: run CreateLumberProfiles, then re-export for Structural Members."
    End If
    MsgBox msg, vbInformation
End Sub
