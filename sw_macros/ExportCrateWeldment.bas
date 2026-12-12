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
' Rev T.1 (fix pack 6) makes the part a weldment: every member is named from its CSV group, position and
' size (Skid 1 (lower) 2x6 x 35, Side wall L OSB 36x60), the members sit in Base / Side walls / End walls /
' Lid folders, and the cut list has one item per profile + length (panels: per sheet size) with
' Description, LENGTH and PANEL SIZE filled in.
' Rev T.2 (fix pack 7): a cut-list item's Description is the material only (2x6, 2x4, OSB 7/16); the
' length stays in LENGTH.
' Rev T.3 (fix pack 7): CSV rows with Group Notch (column P = target MemberID): notch boxes are subtracted
' from the target skid's temporary body before its feature is created (verified in SolidWorks via the Python
' port, 2026-09-25). They are not bodies or cut-list items.
' Rev T.4: notch targets are always solid boxes (never Structural Members). The tool is 0.01 in oversized
' on the open faces (width, and below z = 0) so the boolean is not coplanar; Excel cut quantities are unchanged.
' A cut counts only when Operations2 returns errCode 0, one body, and the volume drops by more than 0.01 in^3
' (and not more than the tool). Otherwise the pre-cut copy is restored and gNotchFail increments. Notch rows
' are skipped in the cut-list group check. Panel cut keys include material and thickness.
' The SolidWorks Python port that was used to check T.3 (%TEMP%\swcheck\sw_build_u.py) is not in this repo.
' tests\sw_macro_port.py is the pure-Python stand-in for the T.4 cut-list, notch-skip, volume and oversize rules.
'
' Rev S, Rev T, Rev T.1, Rev T.2, Rev T.3 and Rev T.4 source changes are NOT yet tested inside SolidWorks; the .bas
' itself is untested in SolidWorks.

Option Explicit

#Const EXCEL_HOST = 0   ' 0 = SolidWorks macro host; generated SWDirectBuild.bas sets this to 1 for Excel

' False: CSV axes (X = length, Y = width, Z = up). True: the axes of reference\crate example.STEP
' (X = width, Y = up, Z = length), so the part overlays Peter's reference model.
Const MATCH_REFERENCE_AXES As Boolean = False

Const BUILT_NONE As Long = 0
Const BUILT_STRUCT As Long = 1
Const BUILT_BOX As Long = 2
Const NAME_TOL As Double = 0.001          ' inches: centres closer than this sort as equal
Const SW_FOLDER_CONTAINING As Long = 2    ' swFeatureTreeFolder_Containing
Const SW_CUSTOM_INFO_TEXT As Long = 30    ' swCustomInfoText
Const SW_PROP_REPLACE As Long = 2         ' swCustomPropertyReplaceValue
Const MSG_MAX As Long = 1000              ' a VBA MsgBox shows only about 1024 characters

' One CSV row. Coordinates, axes and names are in CSV axes; MapPoint / MapAxis apply only when building.
Private Type CrateMember
    id As String           ' MemberID (column A)
    grp As String          ' Group as written
    prof As String         ' ProfileKey as written
    p(0 To 5) As Double    ' X1, Y1, Z1, X2, Y2, Z2
    faceW As Double
    thickH As Double
    thickAx As String      ' ThickAxis
    runAx As String        ' X / Y / Z, D = angled
    isPanel As Boolean
    isNotch As Boolean     ' Group Notch: a cut box subtracted from another member (not a body)
    notchTarget As String  ' target MemberID (column P)
    lenIn As Double        ' Length (column K)
    desc As String         ' Description
    sizeTxt As String      ' panels: sheet size, smaller first ("36x60")
    longSide As Double     ' panels: larger sheet extent
    nm As String           ' feature (and body) name
    fold As Long           ' 1 Base, 2 Side walls, 3 End walls, 4 Lid, 5 Other, 6 Runners
    colr As String         ' Rev AB: colour "R;G;B" (column Q), from the Designer SW MODEL COLORS table
    cutKey As String       ' profile|length or panel|material|thickness|size
    cutTxt As String       ' "2x6 x 35" / "OSB 36x60"
    matTxt As String       ' cut-list Description: "2x6" / "OSB 7/16"
    built As Long          ' BUILT_NONE / BUILT_STRUCT / BUILT_BOX
    notchOk As Boolean     ' this Notch row's cut passed the volume check
    notchFailCounted As Boolean
End Type

Dim swApp As Object
Dim gRootOverride As String   ' Excel direct build: designer folder (skips macro-path / crate_root.txt)
Dim gQuiet As Boolean         ' True: collect messages in gSummary, no MsgBox
Dim gColorOk As Long, gColorFail As Long   ' Rev AB: bodies coloured from the CSV Color column
' Rev AB/AF: colours from the CSV Color column are applied ONCE after SaveAs4 (part is already on disk).
' ColourBodies runs in an error-wrapped block; failures are logged and counted but never invalidate the saved part.
' The first Rev AB version coloured each new imported-body feature right after CreateFeatureFromBody3, inside the
' build loop and before any rebuild (IFeature appearance set with Empty config names, then per-face
' MaterialPropertyValues); that crashed SolidWorks (slduiu.dll) on 26 Sep 2026.
Private Const APPLY_SW_COLOURS As Boolean = True
Dim gSummary As String
Dim gBuildOk As Boolean
Dim gProfMap As Object   ' key -> Array(widthIn, heightIn, fileName)
Dim gMem() As CrateMember
Dim gN As Long
Dim gUsed As Object      ' feature names given so far (case-insensitive)
Dim gDupFixed As Long, gRenameFail As Long, gPropFail As Long
Dim gNotchCuts As Long, gNotchFail As Long   ' T.3 notch subtracts on the temporary body before the feature
Const SW_BODY_CUT As Long = 15902             ' swBodyOperationType.SWBODYCUT
Const NOTCH_OVERSIZE As Double = 0.01         ' inches: open faces of the notch tool (width and below the bottom)
Const NOTCH_VOL_TOL As Double = 0.01          ' cubic inches: a cut must remove more than this, and not more than the tool

Private gSwLogPath As String

Private Sub SwLogInit(ByVal root As String)
    On Error Resume Next
    Dim fso As Object, expDir As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    expDir = root & "\Exports"
    If Not fso.FolderExists(expDir) Then fso.CreateFolder expDir
    gSwLogPath = expDir & "\crate_designer_log.txt"
    SwLogLine "INFO", "=== Export run start (SolidWorks macro) ==="
    SwLogLine "INFO", "Root folder: " & root
    Err.Clear
End Sub

Private Sub SwLogLine(ByVal level As String, ByVal msg As String)
    On Error Resume Next
    Dim fso As Object, ts As Object
    If Len(gSwLogPath) = 0 Then Exit Sub
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set ts = fso.OpenTextFile(gSwLogPath, 8, True)
    If Not ts Is Nothing Then
        ts.WriteLine Format$(Now, "yyyy-mm-dd hh:nn:ss") & " " & level & " " & msg
        ts.Close
    End If
    Err.Clear
End Sub

Private Sub SwLogErr(ByVal src As String, Optional ByVal ctx As String = "")
    On Error Resume Next
    Dim e As Long, d As String
    e = Err.Number
    d = Err.Description
    If Len(ctx) > 0 Then
        SwLogLine "ERROR", src & ": Err " & e & " " & d & " (" & ctx & ")"
    Else
        SwLogLine "ERROR", src & ": Err " & e & " " & d
    End If
    Err.Clear
End Sub

Private Function SwRevYear(ByVal revNum As String) As String
    Dim p As Long
    p = InStr(revNum, ".")
    If p > 1 Then SwRevYear = CStr(1992 + CLng(Val(Left$(revNum, p - 1))))
End Function

Sub main()
    ExportCrateWeldment
End Sub

' SolidWorks macro: Application.SldWorks. Excel host (SWDirectBuild.bas): attach or start SldWorks.Application.
Function GetSwApp() As Object
#If EXCEL_HOST Then
    On Error Resume Next
    Set GetSwApp = GetObject(, "SldWorks.Application")
    If Err.Number <> 0 Then SwLogErr "GetSwApp.GetObject", "attach": Err.Clear
    If GetSwApp Is Nothing Then SwLogLine "ERROR", "GetSwApp: SolidWorks not running (start SolidWorks first)"
    On Error GoTo 0
#Else
    On Error Resume Next
    Set GetSwApp = Application.SldWorks
    If Err.Number <> 0 Then SwLogErr "GetSwApp.Application.SldWorks": Err.Clear
    On Error GoTo 0
#End If
End Function

' Every user-visible message goes through here so Excel can run quietly and read gSummary.
Function Say(ByVal text As String, Optional ByVal style As VbMsgBoxStyle = vbInformation, Optional ByVal title As String = "") As Long
    If Len(gSummary) > 0 Then gSummary = gSummary & vbCrLf
    gSummary = gSummary & text
    If Not gQuiet Then
        If Len(title) = 0 Then title = "Export to SolidWorks"
        Say = MsgBox(text, style, title)
    End If
End Function

' Excel calls this after writing sw_placement.csv. SolidWorks users still run main / ExportCrateWeldment.
Public Function BuildCrateFromCsv(ByVal root As String, ByVal quiet As Boolean) As String
    gRootOverride = root
    gQuiet = quiet
    gSummary = ""
    gBuildOk = False
    On Error GoTo Fail
    ExportCrateWeldment
    If gBuildOk Then
        BuildCrateFromCsv = "OK" & vbCrLf & gSummary
    ElseIf Left$(gSummary, 8) = "PARTIAL:" Then
        BuildCrateFromCsv = gSummary
    ElseIf Left$(gSummary, 6) = "ERROR:" Then
        BuildCrateFromCsv = gSummary
    Else
        BuildCrateFromCsv = "ERROR:" & vbCrLf & gSummary
    End If
    GoTo Cleanup
Fail:
    BuildCrateFromCsv = "ERROR: " & Err.Description
Cleanup:
    gRootOverride = ""
    gQuiet = False
End Function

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

' CSV placement axes: X = length, Y = width, Z = up. SolidWorks model: Y-up (Top Plane = floor),
' X = length, Z = -width toward the back. Rotation R about +X by -90 deg: (x, y, z) -> (x, z, -y).
Sub CsvToSw(ByRef v() As Double)
    Dim t As Double
    t = v(1)
    v(1) = v(2)
    v(2) = -t
End Sub

' Same mapping as CsvToSw, callable from Excel tests without SolidWorks (idx 0..2 = X, Y, Z).
Public Function SwUpAxisPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal idx As Long) As Double
    Dim v(0 To 2) As Double
    v(0) = x: v(1) = y: v(2) = z
    CsvToSw v
    If idx < 0 Or idx > 2 Then
        SwUpAxisPoint = 0
    Else
        SwUpAxisPoint = v(idx)
    End If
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

' Inches for names and cut-list text: at most 4 decimals, no trailing zeros or point (35, 31.125, 20.6875).
Function NumTxt(ByVal v As Double) As String
    Dim s As String
    ' Format writes the Windows decimal separator; the pattern has no thousands separator, so "," is decimal
    s = Replace(Format(Round(v, 4), "0.####"), ",", ".")
    If Right$(s, 1) = "." Then s = Left$(s, Len(s) - 1)
    If s = "-0" Then s = "0"
    NumTxt = s
End Function

' Inches as a reduced fraction to the nearest 1/64: 0.4375 -> "7/16", 1.125 -> "1 1/8", 1 -> "1".
Function FracTxt(ByVal v As Double) As String
    Dim n As Long, w As Long, num As Long, den As Long, s As String
    n = Int(Abs(v) * 64# + 0.5)
    w = n \ 64
    num = n Mod 64
    den = 64
    Do While num > 0 And num Mod 2 = 0
        num = num \ 2: den = den \ 2
    Loop
    If num = 0 Then
        s = CStr(w)
    ElseIf w = 0 Then
        s = num & "/" & den
    Else
        s = w & " " & num & "/" & den
    End If
    If v < 0 And n > 0 Then s = "-" & s
    FracTxt = s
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
'   5. %LOCALAPPDATA%\CrateDesigner\crate_root.txt (per-user pointer from Excel export)
Function DesignerRoot() As String
    Dim fso As Object
    Dim envRoot As String, macroPath As String, macroDir As String
    Dim parentDir As String, line As String

    Set fso = CreateObject("Scripting.FileSystemObject")
    DesignerRoot = ""

    If Len(gRootOverride) > 0 Then
        If fso.FolderExists(gRootOverride) Then
            DesignerRoot = gRootOverride
            Exit Function
        End If
        Say "Designer folder not found: " & gRootOverride, vbExclamation
        Exit Function
    End If

    envRoot = Trim$(Environ$("CRATE_DESIGNER_ROOT"))
    If Len(envRoot) > 0 Then
        If fso.FolderExists(envRoot) Then
            DesignerRoot = envRoot
            Exit Function
        End If
    End If

    On Error Resume Next
    If swApp Is Nothing Then Set swApp = GetSwApp()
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

    If ReadRootFile(fso, Environ$("LOCALAPPDATA") & "\CrateDesigner\crate_root.txt", line) Then
        DesignerRoot = line
        Exit Function
    End If

    Say "Cannot find the crate designer folder." & vbCrLf & _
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
        Case "2x8": w = 7.25: h = 1.5
        Case "6x6": w = 5.5: h = 5.5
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

    Set swApp = GetSwApp()
    root = DesignerRoot()
    If Len(root) = 0 Then Exit Sub
    LoadProfileMap root

    Set fso = CreateObject("Scripting.FileSystemObject")
    dir = root & "\sw_profiles\"
    If Not fso.FolderExists(dir) Then fso.CreateFolder dir

    If gProfMap.Count > 0 Then keys = gProfMap.keys Else keys = Array("1x4", "1x6", "2x3", "2x4", "2x6", "2x8", "4x4", "4x6", "6x6")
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

    Say "Profile create finished (" & okCount & " of " & (UBound(keys) - LBound(keys) + 1) & ")." & vbCrLf & _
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
Function OriginBox(ByVal modeler As Object, ByVal sx As Double, ByVal sy As Double, ByVal sz As Double, _
    Optional ByVal memberId As String = "") As Object
    Dim bd(0 To 8) As Double, body As Object, bb As Variant, attempt As Long
    For attempt = 0 To 1
        bd(0) = sx / 2#: bd(1) = sy / 2#: bd(2) = 0#
        bd(3) = 0#: bd(4) = 0#: bd(5) = 1#
        If attempt = 0 Then bd(6) = sx: bd(7) = sy Else bd(6) = sy: bd(7) = sx
        bd(8) = sz
        ' CVar: pass a by-value copy. A ByRef Double array sent cross-process (Excel host) corrupts SolidWorks' heap.
        On Error Resume Next
        Set body = modeler.CreateBodyFromBox3(CVar(bd))
        If Err.Number <> 0 Then SwLogErr "OriginBox.CreateBodyFromBox3", memberId: Err.Clear
        On Error GoTo 0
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
    SwLogLine "ERROR", "OriginBox: could not create box member=" & memberId
End Function

' Transformed temporary solid for one member (CSV inches), or Nothing. See AddMemberBox for geometry rules.
Function MemberBody(ByVal isPanel As Boolean, _
    ByVal x1 As Double, ByVal y1 As Double, ByVal z1 As Double, _
    ByVal x2 As Double, ByVal y2 As Double, ByVal z2 As Double, _
    ByVal faceIn As Double, ByVal thickIn As Double, ByVal thickAxis As String, _
    Optional ByVal memberId As String = "") As Object

    Dim modeler As Object, mathUtil As Object, body As Object, xForm As Object
    Dim e1(0 To 2) As Double, e2(0 To 2) As Double, e3(0 To 2) As Double
    Dim p1(0 To 2) As Double, p2(0 To 2) As Double, o(0 To 2) As Double, ext(0 To 2) As Double
    Dim sz(0 To 2) As Double, arr(0 To 15) As Double
    Dim L As Double, i As Long, ta As Long

    Set MemberBody = Nothing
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
        If ext(0) <= 0.0001 Or ext(1) <= 0.0001 Or ext(2) <= 0.0001 Then
            SwLogLine "ERROR", "MemberBody: degenerate panel size member=" & memberId & " ext=" & ext(0) & "," & ext(1) & "," & ext(2)
            Exit Function
        End If
        e1(0) = 1#: e2(1) = 1#: e3(2) = 1#
        sz(0) = ext(0): sz(1) = ext(1): sz(2) = ext(2)
    Else
        For i = 0 To 2: e1(i) = p2(i) - p1(i): Next i
        L = Unit(e1)
        If L < 0.0001 Or faceIn <= 0 Or thickIn <= 0 Then
            SwLogLine "ERROR", "MemberBody: degenerate member member=" & memberId & " length=" & L & " face=" & faceIn & " thick=" & thickIn
            Exit Function
        End If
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

    CsvToSw e1
    CsvToSw e2
    CsvToSw e3
    CsvToSw o

    On Error GoTo Fail
    Set modeler = swApp.GetModeler
    Set mathUtil = swApp.GetMathUtility
    If modeler Is Nothing Or mathUtil Is Nothing Then GoTo Fail
    Set body = OriginBox(modeler, InchToM(sz(0)), InchToM(sz(1)), InchToM(sz(2)), memberId)
    If body Is Nothing Then GoTo Fail

    ' MathTransform layout: 0-8 rotation (rows = images of X, Y, Z), 9-11 translation, 12 scale, 13-15 unused
    For i = 0 To 2
        arr(i) = e1(i): arr(3 + i) = e2(i): arr(6 + i) = e3(i)
        arr(9 + i) = InchToM(o(i))
    Next i
    arr(12) = 1#
    Set xForm = mathUtil.CreateTransform(CVar(arr))
    If xForm Is Nothing Then GoTo Fail
    body.ApplyTransform xForm
    Set MemberBody = body
    Exit Function
Fail:
    SwLogErr "MemberBody Fail", memberId
    Set MemberBody = Nothing
End Function

' "PLY 1/2" / "plywood3/4" (CSV profile keys have no spaces) -> the stock name "Plywood 1/2".
Function CanonicalPanel(ByVal prof As String) As String
    Dim u As String
    u = NormKey(prof)
    Select Case u
        Case "ply1/2", "plywood1/2": CanonicalPanel = "Plywood 1/2"
        Case "ply3/4", "plywood3/4": CanonicalPanel = "Plywood 3/4"
        Case Else: CanonicalPanel = Trim$(prof)
    End Select
End Function

' Body volume in cubic inches. -1 if SolidWorks did not return a volume.
Function BodyVolumeIn3(ByVal body As Object) As Double
    Dim mp As Variant, v As Double, m3 As Double
    BodyVolumeIn3 = -1
    If body Is Nothing Then Exit Function
    On Error Resume Next
    mp = body.GetMassProperties(1#)
    On Error GoTo 0
    If Not IsArray(mp) Then Exit Function
    If UBound(mp) < 3 Then Exit Function
    If LBound(mp) = 0 Then v = CDbl(mp(3)) Else If UBound(mp) >= 4 Then v = CDbl(mp(4)) Else Exit Function
    m3 = 0.0254 * 0.0254 * 0.0254
    If m3 <= 0 Then Exit Function
    BodyVolumeIn3 = v / m3
End Function

' Subtract every Notch row aimed at notchFor. The tool is oversized on the open faces only
' (both sides of the width, and below the bottom). Excel's notch size is not changed.
' Success: errCode 0, exactly one body, volume drop in (NOTCH_VOL_TOL, tool volume + tol].
' Failure restores the uncut copy and counts gNotchFail once for that notch.
Sub ApplyNotchedCutKeys(ByVal notchFor As String)
    Dim i As Long, k As Long, nOk As Long, tgt As Long
    Dim notchW As Double, notchD As Double

    tgt = 0
    For i = 1 To gN
        If Not gMem(i).isNotch And gMem(i).id = notchFor Then
            tgt = i
            Exit For
        End If
    Next i
    If tgt = 0 Then Exit Sub

    nOk = 0
    notchW = 0: notchD = 0
    For k = 1 To gN
        If gMem(k).isNotch And gMem(k).notchTarget = notchFor And gMem(k).notchOk Then
            nOk = nOk + 1
            If nOk = 1 Then
                notchW = Abs(gMem(k).p(4) - gMem(k).p(1))
                If notchW <= 0 Then notchW = gMem(k).lenIn
                notchD = gMem(k).thickH
            End If
        End If
    Next k
    If nOk = 0 Then Exit Sub

    With gMem(tgt)
        .cutKey = NormKey(.prof) & "|" & NumTxt(.lenIn) & "|notched " & CStr(nOk) & "@" & NumTxt(notchW) & "x" & NumTxt(notchD)
        .cutTxt = .prof & " x " & NumTxt(.lenIn) & " notched"
    End With
End Sub

Sub ApplyNotchCuts(ByRef body As Object, ByVal notchFor As String)
    Dim saved As Object, tool As Object, cutBody As Object, res As Variant
    Dim q(0 To 5) As Double, k As Long, j As Long, errCode As Long
    Dim vol0 As Double, vol1 As Double, volTool As Double, drop As Double, okCut As Boolean

    If body Is Nothing Or Len(notchFor) = 0 Then Exit Sub
    For k = 1 To gN
        If gMem(k).isNotch And gMem(k).notchTarget = notchFor Then
            okCut = False
            For j = 0 To 5: q(j) = gMem(k).p(j): Next j
            q(2) = q(2) - NOTCH_OVERSIZE / 2#
            q(5) = q(5) - NOTCH_OVERSIZE / 2#
            MapPoint q(0), q(1), q(2)
            MapPoint q(3), q(4), q(5)
            Set saved = Nothing
            On Error Resume Next
            Set saved = body.Copy
            On Error GoTo 0
            Set tool = MemberBody(False, q(0), q(1), q(2), q(3), q(4), q(5), _
                                  gMem(k).faceW + 2# * NOTCH_OVERSIZE, gMem(k).thickH + NOTCH_OVERSIZE, MapAxis(gMem(k).thickAx), gMem(k).id)
            If saved Is Nothing Or tool Is Nothing Then
                gNotchFail = gNotchFail + 1
                gMem(k).notchFailCounted = True
            Else
                vol0 = BodyVolumeIn3(saved)
                volTool = BodyVolumeIn3(tool)
                errCode = 0
                res = Empty
                On Error Resume Next
                res = body.Operations2(SW_BODY_CUT, tool, errCode)
                On Error GoTo 0
                If errCode = 0 And IsArray(res) Then
                    If UBound(res) - LBound(res) + 1 = 1 Then
                        Set cutBody = res(LBound(res))
                        vol1 = BodyVolumeIn3(cutBody)
                        If vol0 >= 0 And vol1 >= 0 And volTool >= 0 And Not cutBody Is Nothing Then
                            drop = vol0 - vol1
                            If drop > NOTCH_VOL_TOL And drop <= volTool + NOTCH_VOL_TOL Then
                                Set body = cutBody
                                okCut = True
                                gMem(k).notchOk = True
                                gNotchCuts = gNotchCuts + 1
                                ApplyNotchedCutKeys notchFor
                            End If
                        End If
                    End If
                End If
                If Not okCut Then
                    Set body = saved
                    gNotchFail = gNotchFail + 1
                    gMem(k).notchFailCounted = True
                End If
            End If
        End If
    Next k
End Sub

' One member as a solid (CSV inches). Panels: the start/end points are opposite corners of the
' sheet and thick is the sheet thickness along thickAxis. Lumber: the points are the centreline,
' face is the width across it and thick is along thickAxis (so diagonals come out angled).
' notchFor: when non-empty, subtract every Notch row whose target MemberID matches before the feature.
' Returns the new body feature, or Nothing.
Function AddMemberBox(ByVal Part As Object, ByVal isPanel As Boolean, _
    ByVal x1 As Double, ByVal y1 As Double, ByVal z1 As Double, _
    ByVal x2 As Double, ByVal y2 As Double, ByVal z2 As Double, _
    ByVal faceIn As Double, ByVal thickIn As Double, ByVal thickAxis As String, _
    Optional ByVal notchFor As String = "", Optional ByVal memberId As String = "") As Object

    Dim body As Object, feat As Object
    Dim q(0 To 5) As Double

    Set AddMemberBox = Nothing
    Set body = MemberBody(isPanel, x1, y1, z1, x2, y2, z2, faceIn, thickIn, thickAxis, memberId)
    If body Is Nothing Then Exit Function
    If Len(notchFor) > 0 Then ApplyNotchCuts body, notchFor

    On Error Resume Next
    Set feat = Part.CreateFeatureFromBody3(body, False, 0)
    If Err.Number <> 0 Then SwLogErr "AddMemberBox.CreateFeatureFromBody3", memberId: Err.Clear
    If feat Is Nothing Then
        Set feat = Part.CreateFeatureFromBody3(body, False, 1)
        If Err.Number <> 0 Then SwLogErr "AddMemberBox.CreateFeatureFromBody3 retry", memberId: Err.Clear
    End If
    On Error GoTo 0
    If feat Is Nothing Then SwLogLine "ERROR", "AddMemberBox: CreateFeatureFromBody3 returned Nothing member=" & memberId
    Set AddMemberBox = feat
End Function

' Member i's end points in build axes (see MATCH_REFERENCE_AXES).
Sub MappedEnds(ByVal i As Long, ByRef q() As Double)
    Dim j As Long
    For j = 0 To 5: q(j) = gMem(i).p(j): Next j
    MapPoint q(0), q(1), q(2)
    MapPoint q(3), q(4), q(5)
End Sub

Function HasPrefix(ByVal s As String, ByVal prefix As String) As Boolean
    HasPrefix = (Left$(s, Len(prefix)) = prefix)
End Function

' Rev AB: "R;G;B" (0-255) -> SolidWorks MaterialPropertyValues array (R, G, B, ambient, diffuse, specular,
' shininess, transparency, emission), or Empty when the text is not a colour.
Function ColourArray(ByVal colr As String) As Variant
    Dim p As Variant, v(0 To 8) As Double, i As Long
    ColourArray = Empty
    p = Split(Replace(Trim$(colr), ",", ";"), ";")
    If UBound(p) <> 2 Then Exit Function
    For i = 0 To 2
        If Not IsNumeric(Trim$(p(i))) Then Exit Function
        v(i) = CDbl(Trim$(p(i))) / 255#
        If v(i) < 0 Or v(i) > 1 Then Exit Function
    Next i
    v(3) = 1: v(4) = 1: v(5) = 0.3: v(6) = 0.3: v(7) = 0: v(8) = 0
    ColourArray = v
End Function

' Rev AC: default colour for a row without a Color value (older CSVs): SPF / pine lumber in light blond tones,
' OSB / plywood sheets tan - the same defaults as the Designer SW MODEL COLORS table (Manufacture.SWColorDefault).
Private Function DefaultColour(ByRef m As CrateMember) As String
    Dim g As String
    g = LCase$(Trim$(m.grp))
    If m.isPanel Or HasPrefix(g, "panel") Then
        DefaultColour = "196;158;104"
    ElseIf HasPrefix(g, "skid") Then
        DefaultColour = "205;172;122"
    ElseIf HasPrefix(g, "stringer") Then
        DefaultColour = "214;181;131"
    ElseIf HasPrefix(g, "deck") Then
        DefaultColour = "226;196;146"
    ElseIf HasPrefix(g, "runner") Then
        DefaultColour = "200;166;116"
    ElseIf HasPrefix(g, "diag") Or InStr(LCase$(m.desc), "mid rail") > 0 Then
        DefaultColour = "210;176;124"
    Else
        DefaultColour = "222;190;140"
    End If
End Function

' Rev AB: colour every finished body once, after the build and the last rebuild. Bodies are matched to CSV rows
' by name (the same nameIdx the cut list uses). Any error only counts as a failed colour; the build carries on.
Sub ColourBodies(ByVal Part As Object, ByVal nameIdx As Object)
    Dim bodies As Variant, k As Long, bd As Object, nm As String, idx As Long, v As Variant
    If Part Is Nothing Or nameIdx Is Nothing Then Exit Sub
    On Error Resume Next
    bodies = Part.GetBodies2(0, False)      ' swSolidBody, visible bodies
    If Err.Number <> 0 Or Not IsArray(bodies) Then Err.Clear: On Error GoTo 0: Exit Sub
    For k = LBound(bodies) To UBound(bodies)
        Set bd = Nothing
        Set bd = bodies(k)
        If Not bd Is Nothing Then
            nm = ""
            nm = bd.Name
            idx = 0
            If Len(nm) > 0 Then
                If nameIdx.Exists(nm) Then idx = nameIdx(nm)
            End If
            If idx >= 1 And idx <= gN Then
                If Len(gMem(idx).colr) = 0 Then gMem(idx).colr = DefaultColour(gMem(idx))
                If Len(gMem(idx).colr) > 0 Then
                    v = ColourArray(gMem(idx).colr)
                    If IsArray(v) Then
                        Err.Clear
                        bd.MaterialPropertyValues2 = v
                        If Err.Number = 0 Then
                            gColorOk = gColorOk + 1
                        Else
                            gColorFail = gColorFail + 1
                            SwLogErr "ColourBodies.MaterialPropertyValues2", "body=" & nm & " member=" & gMem(idx).id
                            Err.Clear
                        End If
                    End If
                End If
            Else
                gColorFail = gColorFail + 1
                SwLogLine "WARN", "ColourBodies: body not matched name=" & nm
            End If
        End If
    Next k
    Err.Clear
    Part.GraphicsRedraw2
    Err.Clear
    On Error GoTo 0
End Sub

' Feature tree folder for a CSV group: 1 Base, 2 Side walls, 3 End walls, 4 Lid, 5 Other, 6 Runners (Rev AB).
Function FolderOf(ByVal grp As String) As Long
    Dim g As String
    g = LCase$(Trim$(grp))
    If HasPrefix(g, "skid") Or HasPrefix(g, "stringer") Or HasPrefix(g, "deck") Then
        FolderOf = 1
    ElseIf HasPrefix(g, "side") Or HasPrefix(g, "panelside") Then
        FolderOf = 2
    ElseIf HasPrefix(g, "end") Or HasPrefix(g, "panelend") Then
        FolderOf = 3
    ElseIf HasPrefix(g, "lid") Or HasPrefix(g, "panellid") Then
        FolderOf = 4
    ElseIf HasPrefix(g, "runner") Then
        FolderOf = 6
    Else
        FolderOf = 5
    End If
End Function

Function FolderName(ByVal f As Long) As String
    FolderName = Choose(f, "Base", "Side walls", "End walls", "Lid", "Other", "Runners")
End Function

' Panel material for names: "OSB", else the ProfileKey upper-cased without its thickness ("PLY 3/4" -> "PLY").
Function PanelLabel(ByVal prof As String) As String
    Dim s As String
    If HasPrefix(NormKey(prof), "osb") Then PanelLabel = "OSB": Exit Function
    s = UCase$(Trim$(prof))
    Do While Len(s) > 0 And InStr("0123456789/.-"" ", Right$(s, 1)) > 0
        s = Left$(s, Len(s) - 1)
    Loop
    If Len(s) = 0 Then s = UCase$(Trim$(prof))
    PanelLabel = s
End Function

' Folder, cut key and cut-list texts of member i (lumber: profile + CSV length; panels: sheet size).
Sub SetCutInfo(ByVal i As Long)
    Dim ext(0 To 2) As Double, ta As Long, j As Long, a As Double, b As Double
    If gMem(i).isNotch Then Exit Sub
    With gMem(i)
        .fold = FolderOf(.grp)
        If .isPanel Then
            For j = 0 To 2
                ext(j) = Abs(.p(3 + j) - .p(j))
            Next j
            ta = InStr("XYZ", Left$(.thickAx & " ", 1)) - 1
            If ta < 0 Then
                ta = 0
                For j = 1 To 2
                    If ext(j) < ext(ta) Then ta = j
                Next j
            End If
            a = -1#: b = -1#
            For j = 0 To 2
                If j <> ta Then
                    If a < 0 Then a = ext(j) Else b = ext(j)
                End If
            Next j
            .sizeTxt = NumTxt(MinD(a, b)) & "x" & NumTxt(MaxD(a, b))
            .longSide = MaxD(a, b)
            ' Material and thickness stay in the key so an OSB wall and a plywood deck of the same size
            ' do not collapse into one cut-list group. The item name stays readable (OSB 36x60).
            .cutKey = "panel|" & NormKey(CanonicalPanel(.prof)) & "|" & NumTxt(.thickH) & "|" & .sizeTxt
            If InStr(NormKey(.prof), "ply") > 0 Then
                .cutTxt = CanonicalPanel(.prof) & " " & .sizeTxt
                .matTxt = CanonicalPanel(.prof)
            Else
                .cutTxt = PanelLabel(.prof) & " " & .sizeTxt
                .matTxt = PanelLabel(.prof) & " " & FracTxt(.thickH)
            End If
        Else
            If .lenIn <= 0 Then .lenIn = Sqr((.p(3) - .p(0)) ^ 2 + (.p(4) - .p(1)) ^ 2 + (.p(5) - .p(2)) ^ 2)
            .cutKey = NormKey(.prof) & "|" & NumTxt(.lenIn)
            .cutTxt = .prof & " x " & NumTxt(.lenIn)
            .matTxt = Trim$(.prof)
        End If
    End With
End Sub

' base, or base #2, #3, ... when the name is already used (SolidWorks ignores a duplicate rename).
Function UniqueName(ByVal base As String) As String
    Dim s As String, n As Long
    s = Replace(base, "@", "-")
    base = s
    n = 1
    Do While gUsed.Exists(s)
        n = n + 1
        s = base & " #" & n
    Loop
    If n > 1 Then gDupFixed = gDupFixed + 1
    gUsed(s) = True
    UniqueName = s
End Function

' Renames a feature and returns the name it ends up with. For a body feature the body takes the same name.
Function RenameFeat(ByVal feat As Object, ByVal wanted As String, Optional ByVal memberId As String = "") As String
    Dim got As String
    On Error Resume Next
    feat.Name = wanted
    If Err.Number <> 0 Then SwLogErr "RenameFeat", "wanted=" & wanted & " member=" & memberId: Err.Clear
    got = CStr(feat.Name)
    On Error GoTo 0
    If StrComp(got, wanted, vbBinaryCompare) <> 0 Then
        gRenameFail = gRenameFail + 1
        SwLogLine "WARN", "RenameFeat: wanted=" & wanted & " got=" & got & " member=" & memberId
    End If
    RenameFeat = got
End Function

' Sort order (a1, a2) before (b1, b2); ties (within NAME_TOL) go by CSV order ai / bi.
Function SortsBefore(ByVal a1 As Double, ByVal a2 As Double, ByVal ai As Long, _
                     ByVal b1 As Double, ByVal b2 As Double, ByVal bi As Long) As Boolean
    If Abs(a1 - b1) > NAME_TOL Then
        SortsBefore = (a1 < b1)
    ElseIf Abs(a2 - b2) > NAME_TOL Then
        SortsBefore = (a2 < b2)
    Else
        SortsBefore = (ai < bi)
    End If
End Function

' 1-based position of member i among the members of its bucket bk(i), sorted by (s1, s2).
Function RankOf(ByVal i As Long, ByRef bk() As String, ByRef s1() As Double, ByRef s2() As Double) As Long
    Dim j As Long
    RankOf = 1
    For j = 1 To gN
        If j <> i And bk(j) = bk(i) Then
            If SortsBefore(s1(j), s2(j), j, s1(i), s2(i), i) Then RankOf = RankOf + 1
        End If
    Next j
End Function

Function CountIn(ByVal i As Long, ByRef bk() As String) As Long
    Dim j As Long
    For j = 1 To gN
        If bk(j) = bk(i) Then CountIn = CountIn + 1
    Next j
End Function

' 1 + the number of distinct s1 values (within NAME_TOL) below s1(i) in i's bucket.
Function DistinctRank(ByVal i As Long, ByRef bk() As String, ByRef s1() As Double) As Long
    Dim j As Long, k As Long, seen As Boolean
    DistinctRank = 1
    For j = 1 To gN
        If bk(j) = bk(i) And s1(j) < s1(i) - NAME_TOL Then
            seen = False
            For k = 1 To j - 1
                If bk(k) = bk(i) And Abs(s1(k) - s1(j)) <= NAME_TOL Then seen = True: Exit For
            Next k
            If Not seen Then DistinctRank = DistinctRank + 1
        End If
    Next j
End Function

Function KofN(ByVal k As Long, ByVal n As Long) As String
    If n > 1 Then KofN = " (" & k & " of " & n & ")"
End Function

' Member names from the CSV group, position and size, in CSV axes so they do not depend on
' MATCH_REFERENCE_AXES. Side L = centre Y below midY, end front = centre X below midX.
Sub NameMembers(ByVal midX As Double, ByVal midY As Double)
    Dim bk() As String, s1() As Double, s2() As Double, cx() As Double, cy() As Double, cz() As Double
    Dim pairBk() As String, pairIdx() As Long
    Dim i As Long, g As String, sd As String, en As String, r As Long, n As Long, nm As String

    ReDim bk(1 To gN): ReDim s1(1 To gN): ReDim s2(1 To gN)
    ReDim cx(1 To gN): ReDim cy(1 To gN): ReDim cz(1 To gN)
    ReDim pairBk(1 To gN): ReDim pairIdx(1 To gN)
    For i = 1 To gN
        If gMem(i).isNotch Then GoTo NextCx
        cx(i) = (gMem(i).p(0) + gMem(i).p(3)) / 2#
        cy(i) = (gMem(i).p(1) + gMem(i).p(4)) / 2#
        cz(i) = (gMem(i).p(2) + gMem(i).p(5)) / 2#
NextCx:
    Next i

    For i = 1 To gN
        If gMem(i).isNotch Then GoTo NextBk
        g = LCase$(gMem(i).grp)
        If cy(i) < midY Then sd = "L" Else sd = "R"
        If cx(i) < midX Then en = "front" Else en = "back"
        bk(i) = g: s1(i) = cx(i): s2(i) = 0#
        Select Case g
            Case "skid", "deck", "panellid"
            Case "stringer", "lidcleat", "runner": s1(i) = cy(i)
            Case "lidcross": s2(i) = cy(i)
            Case "siderail": bk(i) = g & sd: s1(i) = cz(i): s2(i) = cx(i)
            Case "sidevert", "panelside": bk(i) = g & sd
            Case "endrail": bk(i) = g & en: s1(i) = cz(i): s2(i) = cy(i)
            Case "endvert", "panelend": bk(i) = g & en: s1(i) = cy(i)
            Case Else: bk(i) = "*" & g: s1(i) = i
        End Select
NextBk:
    Next i

    ' skid stacks: pair index by centre X, plies by Z inside the stack
    For i = 1 To gN
        pairBk(i) = "-"
        If gMem(i).isNotch Then GoTo NextPair
        If bk(i) = "skid" Then
            pairIdx(i) = DistinctRank(i, bk, s1)
            pairBk(i) = "skid" & pairIdx(i)
        End If
NextPair:
    Next i

    For i = 1 To gN
        If gMem(i).isNotch Then GoTo NextNm
        g = LCase$(gMem(i).grp)
        If cy(i) < midY Then sd = "L" Else sd = "R"
        If cx(i) < midX Then en = "front" Else en = "back"
        If g = "skid" Then
            r = RankOf(i, pairBk, cz, cy)
            n = CountIn(i, pairBk)
            If n = 2 Then
                If r = 1 Then nm = "lower" Else nm = "upper"
            Else
                nm = "ply " & r
            End If
            nm = "Skid " & pairIdx(i) & " (" & nm & ") " & gMem(i).cutTxt
        Else
            r = RankOf(i, bk, s1, s2)
            n = CountIn(i, bk)
            Select Case g
                Case "stringer": nm = "Stringer " & r & " " & gMem(i).cutTxt
                Case "runner": nm = "Runner " & r & " " & gMem(i).cutTxt
                Case "deck": nm = "Deck " & Format(r, "00") & " " & gMem(i).cutTxt
                Case "siderail": nm = "Side " & sd & " rail " & r & " " & gMem(i).cutTxt
                Case "sidevert": nm = "Side " & sd & " vert " & r & " " & gMem(i).cutTxt
                Case "endrail": nm = "End " & en & " rail " & r & " " & gMem(i).cutTxt
                Case "endvert": nm = "End " & en & " vert " & r & " " & gMem(i).cutTxt
                Case "lidcleat": nm = "Lid cleat " & r & " " & gMem(i).cutTxt
                Case "lidcross": nm = "Lid cross " & r & " " & gMem(i).cutTxt
                Case "panelside": nm = "Side wall " & sd & " " & gMem(i).cutTxt & KofN(r, n)
                Case "panelend": nm = "End wall " & en & " " & gMem(i).cutTxt & KofN(r, n)
                Case "panellid": nm = "Lid " & gMem(i).cutTxt & KofN(r, n)
                Case Else: nm = gMem(i).grp & " " & r & " " & gMem(i).cutTxt
            End Select
        End If
        gMem(i).nm = UniqueName(nm)
NextNm:
    Next i
End Sub

' Moves feats into a new feature tree folder. They must be consecutive in the tree.
Function MakeFolder(ByVal Part As Object, ByVal feats As Collection, ByVal folderName As String) As Boolean
    Dim f As Variant, fold As Object
    On Error Resume Next
    Part.ClearSelection2 True
    For Each f In feats
        f.Select2 True, 0
    Next f
    Set fold = Part.FeatureManager.InsertFeatureTreeFolder2(SW_FOLDER_CONTAINING)
    If Err.Number <> 0 Then SwLogErr "MakeFolder.InsertFeatureTreeFolder2", folderName: Err.Clear
    Part.ClearSelection2 True
    On Error GoTo 0
    If fold Is Nothing Then
        SwLogLine "ERROR", "MakeFolder: InsertFeatureTreeFolder2 returned Nothing folder=" & folderName
        Exit Function
    End If
    RenameFeat fold, UniqueName(folderName)
    MakeFolder = True
End Function

Sub SetProp(ByVal cpm As Object, ByVal propName As String, ByVal propValue As String)
    Dim rc As Long
    rc = -1
    On Error Resume Next
    rc = cpm.Add3(propName, SW_CUSTOM_INFO_TEXT, propValue, SW_PROP_REPLACE)
    On Error GoTo 0
    If rc <> 0 Then gPropFail = gPropFail + 1
End Sub

Function HasProp(ByVal cpm As Object, ByVal propName As String) As Boolean
    Dim propNames As Variant, i As Long
    On Error Resume Next
    propNames = cpm.GetNames
    On Error GoTo 0
    If Not IsArray(propNames) Then Exit Function
    For i = LBound(propNames) To UBound(propNames)
        If StrComp(CStr(propNames(i)), propName, vbTextCompare) = 0 Then HasProp = True: Exit Function
    Next i
End Function

Function JoinDesc(ByVal head As String, ByVal descs As Object) As String
    JoinDesc = head
    If descs.Count > 0 Then JoinDesc = head & " - " & Join(descs.keys, "; ")
End Function

' Weldment cut list: SolidWorks groups identical bodies into cut-list items. Each item is renamed after its
' cut key and gets Description and LENGTH (panels also PANEL SIZE). SolidWorks' own QUANTITY (linked to the
' body count) is kept. The items are compared with the CSV grouping (profile + length, panels by size), the
' same grouping as the Excel Cut List (panels: material + thickness + size). Notch rows and
' any row that never received a cut key are not groups. Returns the finish-message paragraph.
Function FinishCutList(ByVal Part As Object, ByVal nameIdx As Object, ByVal weldOk As Long) As String
    Dim feat As Object, nxt As Object, bf As Object, subF As Object, ibf As Object, cpm As Object
    Dim bodies As Variant, b As Long, idx As Long, first As Long, qty As Long, got As Long, nUnknown As Long
    Dim nItems As Long, nBad As Long, nStruct As Long, ok As Boolean
    Dim expQty As Object, expTxt As Object, swQty As Object, keys As Object, descs As Object, k As Variant
    Dim tn As String, bodyName As String, itemName As String, note As String, lines As String, detail As String

    Set expQty = CreateObject("Scripting.Dictionary")
    Set expTxt = CreateObject("Scripting.Dictionary")
    Set swQty = CreateObject("Scripting.Dictionary")
    For idx = 1 To gN
        If gMem(idx).isNotch Or Len(gMem(idx).cutKey) = 0 Then GoTo NextExp
        If gMem(idx).built <> BUILT_STRUCT Then
            expQty(gMem(idx).cutKey) = expQty(gMem(idx).cutKey) + 1
            If Not expTxt.Exists(gMem(idx).cutKey) Then expTxt(gMem(idx).cutKey) = gMem(idx).cutTxt
        End If
NextExp:
    Next idx

    ' Errors below leave the object Nothing / the text empty; each result is read into a variable before it
    ' is tested, because under Resume Next a failing If condition runs the If branch.
    On Error Resume Next
    Set feat = Part.FirstFeature
    Do While Not feat Is Nothing
        tn = ""
        tn = feat.GetTypeName2
        If tn = "SolidBodyFolder" Then Exit Do
        Set nxt = Nothing
        Set nxt = feat.GetNextFeature
        Set feat = nxt
    Loop
    If feat Is Nothing Then
        On Error GoTo 0
        FinishCutList = "Cut list items: 0 (CSV cut groups: " & expQty.Count & ") - MISMATCH" & vbCrLf & _
                        "Solid Bodies folder not found."
        Exit Function
    End If

    Set bf = feat.GetSpecificFeature2
    bf.SetAutomaticCutList True
    bf.SetAutomaticUpdate True
    bf.UpdateCutList
    Part.ForceRebuild3 True

    Set subF = feat.GetFirstSubFeature
    Do While Not subF Is Nothing
        tn = ""
        tn = subF.GetTypeName2
        If tn = "CutListFolder" Then
            nItems = nItems + 1
            Set ibf = Nothing
            Set ibf = subF.GetSpecificFeature2
            qty = 0
            qty = ibf.GetBodyCount
            bodies = Empty
            bodies = ibf.GetBodies
            Set keys = CreateObject("Scripting.Dictionary")
            Set descs = CreateObject("Scripting.Dictionary")
            first = 0: nUnknown = 0
            If IsArray(bodies) Then
                For b = LBound(bodies) To UBound(bodies)
                    bodyName = ""
                    bodyName = bodies(b).Name
                    If nameIdx.Exists(bodyName) Then
                        idx = nameIdx(bodyName)
                        If first = 0 Then first = idx
                        keys(gMem(idx).cutKey) = gMem(idx).cutTxt
                        If Len(gMem(idx).desc) > 0 Then descs(gMem(idx).desc) = True
                    Else
                        nUnknown = nUnknown + 1
                    End If
                Next b
            End If
            itemName = ""
            itemName = subF.Name
            Set cpm = Nothing
            Set cpm = subF.CustomPropertyManager

            If keys.Count = 1 And nUnknown = 0 Then
                itemName = RenameFeat(subF, UniqueName(gMem(first).cutTxt))
                SetProp cpm, "Description", gMem(first).matTxt
                If gMem(first).isPanel Then
                    SetProp cpm, "PANEL SIZE", gMem(first).sizeTxt
                    SetProp cpm, "LENGTH", NumTxt(gMem(first).longSide)
                Else
                    SetProp cpm, "LENGTH", NumTxt(gMem(first).lenIn)
                End If
                swQty(gMem(first).cutKey) = swQty(gMem(first).cutKey) + qty
                note = ""
            ElseIf keys.Count = 0 And weldOk > 0 Then
                nStruct = nStruct + 1
                note = " (Structural Member item, not checked)"
            ElseIf keys.Count = 0 Then
                nBad = nBad + 1
                note = " (bodies not from the CSV)"
            Else
                nBad = nBad + 1
                SetProp cpm, "Description", "MIXED: " & JoinDesc(Join(keys.Items, "; "), descs)
                note = " (MIXED)"
            End If
            If Not HasProp(cpm, "QUANTITY") Then SetProp cpm, "QUANTITY", CStr(qty)
            lines = lines & vbCrLf & itemName & ": " & qty & note
        End If
        Set nxt = Nothing
        Set nxt = subF.GetNextSubFeature
        Set subF = nxt
    Loop
    On Error GoTo 0

    ok = (nBad = 0 And nItems - nStruct = expQty.Count)
    For Each k In expQty.keys
        got = 0
        If swQty.Exists(k) Then got = swQty(k)
        If got <> expQty(k) Then
            ok = False
            detail = detail & vbCrLf & "CSV has " & expTxt(k) & ": " & expQty(k) & ", SolidWorks " & got
        End If
    Next k
    For Each k In swQty.keys
        If Not expQty.Exists(k) Then ok = False
    Next k

    FinishCutList = "Cut list items: " & nItems & " (CSV cut groups: " & expQty.Count & ") - " & _
                    IIf(ok, "OK", "MISMATCH") & _
                    IIf(nStruct > 0, " (Structural Member items not checked: " & nStruct & ")", "") & _
                    lines & detail
End Function

' Finish message in pages of at most MSG_MAX characters, split at blank lines.
Sub ShowReport(ByVal msg As String)
    Dim paras As Variant, pages As Collection, pg As String, i As Long, n As Long, p As Variant
    If Len(gSummary) > 0 Then gSummary = gSummary & vbCrLf & vbCrLf
    gSummary = gSummary & msg
    If gQuiet Then Exit Sub
    paras = Split(msg, vbCrLf & vbCrLf)
    Set pages = New Collection
    For i = LBound(paras) To UBound(paras)
        If Len(pg) > 0 And Len(pg) + 4 + Len(paras(i)) > MSG_MAX Then
            pages.Add pg
            pg = ""
        End If
        If Len(pg) > 0 Then pg = pg & vbCrLf & vbCrLf
        pg = pg & paras(i)
    Next i
    If Len(pg) > 0 Then pages.Add pg
    n = pages.Count
    i = 0
    For Each p In pages
        i = i + 1
        MsgBox Left$(p, MSG_MAX), vbInformation, "Export to SolidWorks" & IIf(n > 1, " (" & i & " of " & n & ")", "")
    Next p
End Sub

Sub ExportCrateWeldment()
    Dim Part As Object
    Dim fso As Object, ts As Object
    Dim csvPath As String, textLine As String, cols As Variant
    Dim dict As Object, k As Variant, item As Variant
    Dim profFile As String, outPath As String, root As String, grp As String, key As String
    Dim feat As Object, sketchFeat As Object, weldFeat As Object, nameIdx As Object
    Dim q(0 To 5) As Double
    Dim errors As Long, warnings As Long, save4Errors As Long
    Dim sketchName As String, actual As String
    Dim faceW As Double, thickH As Double, axis As String, isPanel As Boolean
    Dim weldOk As Long, boxOk As Long, boxFail As Long, panelOk As Long
    Dim usedFallback As Boolean
    Dim msg As String, foldTxt As String, cutTxt As String
    Dim grpCount As Object, runAx As String, ta As Long, ra As Long, i As Long, f As Long, nBodies As Long
    Dim p1(0 To 2) As Double, p2(0 To 2) As Double, bbLo(0 To 2) As Double, bbHi(0 To 2) As Double
    Dim lo As Double, hi As Double, half As Double, sx As Double, sy As Double, sz As Double, groups As String
    Dim midX As Double, midY As Double
    Dim structFeats As Collection, folderFeats(1 To 6) As Collection, folderOk(1 To 6) As Boolean
    Dim structFolderOk As Boolean
    Dim targets As Object, draw As Collection
    Dim csvTotal As Long, csvMembers As Long, csvPanels As Long, csvNotches As Long, csvSkipped As Long
    Dim saveRet As Boolean, outFileLen As Long, totalBuilt As Long, failCause As String
    Dim ad As Object, featCnt As Long
    Dim expected As Long, builtMembers As Long, tmpl As String, save3Ret As Long

    root = DesignerRoot()
    If Len(root) = 0 Then Exit Sub
    SwLogInit root
    Set swApp = GetSwApp()
    If swApp Is Nothing Then
        SwLogLine "ERROR", "GetSwApp returned Nothing"
        Say "SolidWorks is not available.", vbExclamation
        Exit Sub
    End If
    On Error Resume Next
    SwLogLine "INFO", "SolidWorks RevisionNumber: " & swApp.RevisionNumber & " (year ~" & SwRevYear(CStr(swApp.RevisionNumber)) & ")"
    SwLogLine "INFO", "SolidWorks Visible=" & CStr(swApp.Visible) & " StartupProcessCompleted=" & CStr(swApp.StartupProcessCompleted)
    On Error GoTo 0
    LoadProfileMap root

    Set fso = CreateObject("Scripting.FileSystemObject")
    csvPath = root & "\Exports\sw_placement.csv"
    SwLogLine "INFO", "CSV path: " & csvPath & " exists=" & CStr(fso.FileExists(csvPath))
    If Not fso.FileExists(csvPath) Then
        Say "Missing " & csvPath & vbCrLf & "Run Generate / Export in Excel first.", vbExclamation
        Exit Sub
    End If

    ' CSV: MemberID,Group,ProfileKey,QtyInstance,X1,Y1,Z1,X2,Y2,Z2,Length,Description,FaceIn,ThickIn,ThickAxis,SpliceID[,Color]
    Set dict = CreateObject("Scripting.Dictionary")
    Set grpCount = CreateObject("Scripting.Dictionary")
    gN = 0
    csvTotal = 0: csvMembers = 0: csvPanels = 0: csvNotches = 0: csvSkipped = 0
    ReDim gMem(1 To 64)
    Set ts = fso.OpenTextFile(csvPath, 1)
    If Not ts.AtEndOfStream Then ts.ReadLine
    Do While Not ts.AtEndOfStream
        textLine = ts.ReadLine
        csvTotal = csvTotal + 1
        If Len(Trim$(textLine)) = 0 Then csvSkipped = csvSkipped + 1: GoTo Cont
        cols = SplitCSV(textLine)
        If UBound(cols) < 11 Then csvSkipped = csvSkipped + 1: GoTo Cont
        grp = LCase$(Trim$(cols(1)))
        key = NormKey(cols(2))
        isPanel = (Left$(grp, 5) = "panel")
        faceW = 0: thickH = 0: axis = ""
        If UBound(cols) >= 14 Then
            faceW = Val(cols(12)): thickH = Val(cols(13)): axis = UCase$(Trim$(cols(14)))
        End If
        If faceW <= 0 Or thickH <= 0 Then
            If isPanel Then csvSkipped = csvSkipped + 1: GoTo Cont   ' legacy CSV without sheet thickness
            Call ProfileWH(key, faceW, thickH)
        End If
        For i = 0 To 2
            p1(i) = Val(cols(4 + i)): p2(i) = Val(cols(7 + i))
        Next i
        runAx = RunAxis(p2(0) - p1(0), p2(1) - p1(1), p2(2) - p1(2))
        gN = gN + 1
        If gN > UBound(gMem) Then ReDim Preserve gMem(1 To 2 * gN)
        gMem(gN).id = Trim$(cols(0))
        gMem(gN).isNotch = (grp = "notch")
        If gMem(gN).isNotch Then csvNotches = csvNotches + 1
        If isPanel And Not gMem(gN).isNotch Then csvPanels = csvPanels + 1
        If Not gMem(gN).isNotch And Not isPanel Then csvMembers = csvMembers + 1
        gMem(gN).notchTarget = ""
        If gMem(gN).isNotch And UBound(cols) >= 15 Then gMem(gN).notchTarget = Trim$(cols(15))
        gMem(gN).colr = ""
        If UBound(cols) >= 16 Then gMem(gN).colr = Trim$(cols(16))
        If Not gMem(gN).isNotch Then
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
            grpCount(Trim$(cols(1))) = grpCount(Trim$(cols(1))) + 1
        End If
        grp = Trim$(cols(1))
        gMem(gN).grp = grp
        gMem(gN).prof = Trim$(cols(2))
        For i = 0 To 2
            gMem(gN).p(i) = p1(i): gMem(gN).p(3 + i) = p2(i)
        Next i
        gMem(gN).faceW = faceW: gMem(gN).thickH = thickH: gMem(gN).thickAx = axis
        gMem(gN).runAx = runAx: gMem(gN).isPanel = isPanel
        gMem(gN).lenIn = Val(cols(10)): gMem(gN).desc = Trim$(cols(11))
        gMem(gN).built = BUILT_NONE
        SetCutInfo gN
        If gMem(gN).isNotch Then GoTo Cont
        If isPanel Then
            key = "|panel|"
        Else
            key = key & "|" & MapAxis(runAx) & "|" & MapAxis(axis)
        End If
        If Not dict.Exists(key) Then dict.Add key, New Collection
        dict(key).Add gN
Cont:
    Loop
    ts.Close
    SwLogLine "INFO", "CSV rows total=" & csvTotal & " members=" & csvMembers & " panels=" & csvPanels & _
              " notches=" & csvNotches & " skipped=" & csvSkipped & " loaded=" & gN

    If gN = 0 Then
        SwLogLine "ERROR", "No members in CSV"
        Say "No members in CSV", vbExclamation
        Exit Sub
    End If

    Set gUsed = CreateObject("Scripting.Dictionary")
    gUsed.CompareMode = vbTextCompare
    gDupFixed = 0: gRenameFail = 0: gPropFail = 0
    gNotchCuts = 0: gNotchFail = 0
    gColorOk = 0: gColorFail = 0
    midX = (bbLo(0) + bbHi(0)) / 2#
    midY = (bbLo(1) + bbHi(1)) / 2#
    NameMembers midX, midY

    On Error Resume Next
    Set Part = swApp.NewPart
    If Err.Number <> 0 Then SwLogErr "NewPart": Err.Clear
    On Error GoTo 0
    If Part Is Nothing Then
        tmpl = ""
        On Error Resume Next
        tmpl = Trim$(CStr(swApp.GetUserPreferenceStringValue(8) & ""))
        On Error GoTo 0
        SwLogLine "INFO", "NewPart fallback template: " & tmpl & " exists=" & CStr(fso.FileExists(tmpl))
        If Len(tmpl) > 0 And fso.FileExists(tmpl) Then
            On Error Resume Next
            swApp.NewDocument tmpl, 0, 0, 0
            If Err.Number <> 0 Then SwLogErr "NewDocument": Err.Clear
            Set Part = swApp.ActiveDoc
            On Error GoTo 0
            SwLogLine "INFO", "NewPart route: NewDocument(template)"
        End If
    Else
        SwLogLine "INFO", "NewPart route: NewPart"
    End If
    If Part Is Nothing Then
        Say "SolidWorks could not create a new part. Set the default part template (Tools > Options > System Options > Default Templates > Parts) to a valid .prtdot file, then try again.", vbExclamation
        SwLogLine "ERROR", "NewPart: could not create part (template=" & tmpl & ")"
        Exit Sub
    End If
    swApp.Visible = True
    usedFallback = False
    weldOk = 0: boxOk = 0: boxFail = 0: panelOk = 0
    Set nameIdx = CreateObject("Scripting.Dictionary")
    nameIdx.CompareMode = vbTextCompare

    ' Must come before the first body: every body feature created after it is a weldment body.
    Set weldFeat = Nothing
    On Error Resume Next
    Set weldFeat = Part.FeatureManager.InsertWeldmentFeature()
    If Err.Number <> 0 Or weldFeat Is Nothing Then SwLogErr "InsertWeldmentFeature"
    On Error GoTo 0
    SwLogLine "INFO", "InsertWeldmentFeature: " & IIf(weldFeat Is Nothing, "FAILED", "OK")

    ' Notch targets are never Structural Members: the notch cut only exists on the solid-box path.
    ' A group whose every member is a notch target does not open a sketch and is not a fallback.
    Set targets = CreateObject("Scripting.Dictionary")
    targets.CompareMode = vbTextCompare
    For i = 1 To gN
        If gMem(i).isNotch And Len(gMem(i).notchTarget) > 0 Then targets(gMem(i).notchTarget) = True
    Next i

    ' Structural Members, only for a profile that has a file in sw_profiles\: one feature per profile + run
    ' axis + thickness axis group, named "<profile> members <run>-run", all of them (with their 3D sketches)
    ' in one "Structural members" folder. UNTESTED: no profile files exist on the test PC.
    Set structFeats = New Collection
    For Each k In dict.keys
        profFile = ""
        If k <> "|panel|" And InStr(CStr(k), "|D|") = 0 Then profFile = ProfileFile(root, Split(CStr(k), "|")(0))

        If Len(profFile) > 0 Then
            Set draw = New Collection
            For Each item In dict(k)
                If Not targets.Exists(gMem(CLng(item)).id) Then draw.Add CLng(item)
            Next item
            If draw.Count > 0 Then
                Part.Insert3DSketch2 True
                For Each item In draw
                    MappedEnds CLng(item), q
                    Part.SketchManager.CreateLine InchToM(q(0)), InchToM(q(1)), InchToM(q(2)), _
                                                  InchToM(q(3)), InchToM(q(4)), InchToM(q(5))
                Next item
                Part.Insert3DSketch2 True

                On Error Resume Next
                Set sketchFeat = Nothing
                Set sketchFeat = Part.FeatureByPositionReverse(0)
                sketchName = ""
                sketchName = sketchFeat.Name
                Part.ClearSelection2 True
                Part.Extension.SelectByID2 sketchName, "SKETCH", 0, 0, 0, False, 0, Nothing, 0
                Set feat = Nothing
                ' Structural-member path is untested (profile files normally absent); solid-box path is tested.
                Set feat = Part.FeatureManager.InsertStructuralWeldment4(profFile, 1, True, Nothing)
                If feat Is Nothing Then Set feat = Part.FeatureManager.InsertStructuralWeldment3(profFile, 1, True)
                On Error GoTo 0

                If Not sketchFeat Is Nothing Then structFeats.Add sketchFeat
                If Not feat Is Nothing Then
                    weldOk = weldOk + 1
                    i = CLng(draw.Item(1))
                    RenameFeat feat, UniqueName(gMem(i).prof & " members " & gMem(i).runAx & "-run")
                    structFeats.Add feat
                    For Each item In draw
                        gMem(CLng(item)).built = BUILT_STRUCT
                    Next item
                Else
                    usedFallback = True
                End If
            End If
        ElseIf k <> "|panel|" Then
            usedFallback = True
        End If
    Next k

    ' Solid boxes in folder order (CSV order inside a folder), so each folder's features are consecutive.
    For f = 1 To 6
        Set folderFeats(f) = New Collection
        For i = 1 To gN
            If gMem(i).isNotch Then GoTo NextBox
            If gMem(i).fold = f And gMem(i).built = BUILT_NONE Then
                MappedEnds i, q
                Set feat = AddMemberBox(Part, gMem(i).isPanel, q(0), q(1), q(2), q(3), q(4), q(5), _
                                        gMem(i).faceW, gMem(i).thickH, MapAxis(gMem(i).thickAx), _
                                        IIf(gMem(i).isPanel, "", gMem(i).id), gMem(i).id)
                If feat Is Nothing Then
                    boxFail = boxFail + 1
                    SwLogLine "ERROR", "Member " & gMem(i).id & " FAILED (" & gMem(i).prof & ", " & gMem(i).grp & ")"
                Else
                    gMem(i).built = BUILT_BOX
                    If gMem(i).isPanel Then panelOk = panelOk + 1 Else boxOk = boxOk + 1
                    actual = RenameFeat(feat, gMem(i).nm, gMem(i).id)
                    If Len(actual) > 0 Then nameIdx(actual) = i
                    folderFeats(f).Add feat
                End If
            End If
NextBox:
        Next i
    Next f

    ' A notch counts as placed only when its target was built as a box and that cut passed the volume check.
    ' A cut that already incremented gNotchFail is not counted again here.
    For i = 1 To gN
        If gMem(i).isNotch Then
            For f = 1 To gN
                If Not gMem(f).isNotch And gMem(f).id = gMem(i).notchTarget And gMem(f).built = BUILT_BOX And gMem(i).notchOk Then GoTo OrphanOk
            Next f
            If Not gMem(i).notchFailCounted Then gNotchFail = gNotchFail + 1
OrphanOk:
        End If
    Next i

    If structFeats.Count > 0 Then structFolderOk = MakeFolder(Part, structFeats, "Structural members")
    For f = 1 To 6
        If folderFeats(f).Count > 0 Then folderOk(f) = MakeFolder(Part, folderFeats(f), FolderName(f))
    Next f
    Part.ForceRebuild3 True

    cutTxt = FinishCutList(Part, nameIdx, weldOk)
    Part.ForceRebuild3 True
    outPath = root & "\Exports\Crate_Weldment_" & Format(Now, "yyyymmdd_hhnnss") & ".SLDPRT"
    SwLogLine "INFO", "Save path: " & outPath
    saveRet = False
    save4Errors = 0
    errors = 0: warnings = 0
    On Error Resume Next
    saveRet = Part.SaveAs4(outPath, 0, 1, errors, warnings)
    If Err.Number <> 0 Then SwLogErr "SaveAs4": Err.Clear
    On Error GoTo 0
    save4Errors = errors
    outFileLen = 0
    If fso.FileExists(outPath) Then outFileLen = fso.GetFile(outPath).Size
    SwLogLine "INFO", "SaveAs4=" & CStr(saveRet) & " errors=" & save4Errors & " warnings=" & warnings & _
              " exists=" & CStr(fso.FileExists(outPath)) & " FileLen=" & outFileLen
    If APPLY_SW_COLOURS Then
        On Error Resume Next
        ColourBodies Part, nameIdx
        If Err.Number <> 0 Then SwLogErr "ColourBodies": Err.Clear
        On Error GoTo 0
    End If
    save3Ret = 0
    On Error Resume Next
    save3Ret = Part.Save3(1, errors, warnings)
    If Err.Number <> 0 Then SwLogErr "Save3": Err.Clear
    On Error GoTo 0
    ' Save3 returns a Boolean (True = -1). A failure only warns: the part is already on disk from SaveAs4.
    If save3Ret = 0 Then
        SwLogLine "WARN", "Save3 after colours returned False errors=" & errors & " warnings=" & warnings & " (part already saved by SaveAs4)"
    Else
        SwLogLine "INFO", "Save3 after colours OK errors=" & errors & " warnings=" & warnings
    End If
    outFileLen = 0
    If fso.FileExists(outPath) Then outFileLen = fso.GetFile(outPath).Size

    On Error Resume Next
    Set ad = swApp.ActiveDoc
    If Not ad Is Nothing Then
        featCnt = 0
        featCnt = ad.GetFeatureCount
        SwLogLine "INFO", "ActiveDoc title=" & ad.GetTitle & " features=" & featCnt
    Else
        SwLogLine "WARN", "ActiveDoc is Nothing after save"
    End If
    On Error GoTo 0

    For Each k In grpCount.keys
        groups = groups & IIf(Len(groups) > 0, ", ", "") & k & " " & grpCount(k)
    Next k
    sx = bbHi(0) - bbLo(0): sy = bbHi(1) - bbLo(1): sz = bbHi(2) - bbLo(2)
    MapPoint sx, sy, sz

    foldTxt = "Folders: "
    For f = 1 To 6
        If f < 5 Or folderFeats(f).Count > 0 Then
            foldTxt = foldTxt & IIf(f > 1, ", ", "") & FolderName(f) & " " & folderFeats(f).Count
            If folderFeats(f).Count > 0 And Not folderOk(f) Then foldTxt = foldTxt & " (folder FAILED)"
        End If
    Next f
    If structFeats.Count > 0 Then
        foldTxt = foldTxt & ", Structural members " & weldOk & IIf(structFolderOk, "", " (folder FAILED)")
    End If

    msg = "Saved " & outPath & vbCrLf & vbCrLf & _
          "Bodies in the CSV: " & nBodies & " (" & groups & ")" & vbCrLf & _
          "CSV bounding box (" & IIf(MATCH_REFERENCE_AXES, "reference axes X width, Y up, Z length", "X length, Y width, Z up") & "): " & _
          FmtIn(sx) & " x " & FmtIn(sy) & " x " & FmtIn(sz) & " in" & vbCrLf & _
          "Weldment profile groups OK: " & weldOk & vbCrLf & _
          "Solid lumber boxes OK: " & boxOk & vbCrLf & _
          "Panels OK: " & panelOk & vbCrLf & _
          "Members failed: " & boxFail & vbCrLf & vbCrLf & _
          "Weldment: " & IIf(weldFeat Is Nothing, "FAILED", "OK") & vbCrLf & _
          foldTxt
    If gDupFixed > 0 Then msg = msg & vbCrLf & "Duplicate names fixed: " & gDupFixed
    If gRenameFail > 0 Then msg = msg & vbCrLf & "Names SolidWorks did not accept: " & gRenameFail
    If gPropFail > 0 Then msg = msg & vbCrLf & "Cut-list properties not written: " & gPropFail
    If gNotchCuts > 0 Then msg = msg & vbCrLf & "4-way notch cuts applied: " & gNotchCuts
    If gNotchFail > 0 Then msg = msg & vbCrLf & "Notch cuts FAILED: " & gNotchFail
    If gColorOk + gColorFail > 0 Then msg = msg & vbCrLf & "Colours applied: " & gColorOk & IIf(gColorFail > 0, " (FAILED " & gColorFail & ")", "")
    msg = msg & vbCrLf & vbCrLf & cutTxt & vbCrLf & vbCrLf & _
          "Reference crate (inside 56.125 x 31.125 x 33): 44 bodies, 60 x 35 x 40.9375 in" & _
          IIf(MATCH_REFERENCE_AXES, " (35 x 40.9375 x 60 in these axes)", "") & "," & vbCrLf & _
          "folders Base 19, Side walls 10, End walls 10, Lid 5, 11 cut-list items (2x6 x 35: 6," & vbCrLf & _
          "2x6 x 60: 3, 2x6 x 31.125: 10, 2x4 x 60: 6, 2x4 x 29: 4, 2x4 x 31.125: 4, 2x4 x 27.5: 4," & vbCrLf & _
          "2x4 x 28: 2, OSB 36x60: 2, OSB 31.125x34.5: 2, OSB 35x60: 1) - see SW_REBUILD_STEPS.md."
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

    totalBuilt = weldOk + boxOk + panelOk
    expected = csvMembers + csvPanels
    builtMembers = 0
    For i = 1 To gN
        If Not gMem(i).isNotch And gMem(i).built <> BUILT_NONE Then builtMembers = builtMembers + 1
    Next i
    SwLogLine "INFO", "Expected=" & expected & " Built=" & builtMembers & " boxFail=" & boxFail & _
              " notchFail=" & gNotchFail & " weldOk=" & weldOk & " boxOk=" & boxOk & " panelOk=" & panelOk & _
              " colorFail=" & gColorFail
    failCause = ""
    gBuildOk = False
    If totalBuilt = 0 Or builtMembers = 0 Then
        failCause = "no members created (0 of " & expected & ")"
    ElseIf weldFeat Is Nothing Then
        failCause = "weldment feature insert failed"
    ElseIf Not saveRet Then
        failCause = "SaveAs4 returned False (errors=" & save4Errors & ")"
    ElseIf Not fso.FileExists(outPath) Or outFileLen <= 0 Then
        failCause = "output file missing or empty"
    ElseIf boxFail = 0 And builtMembers = expected And gNotchFail = 0 Then
        gBuildOk = True
    End If
    If gBuildOk Then
        SwLogLine "INFO", "Build OK: " & outPath
    ElseIf builtMembers > 0 And Not weldFeat Is Nothing And saveRet And fso.FileExists(outPath) And outFileLen > 0 Then
        SwLogLine "WARN", "Build PARTIAL: Built " & builtMembers & " of " & expected & " members, boxFail=" & boxFail & ", notchFail=" & gNotchFail
        msg = "PARTIAL: Built " & builtMembers & " of " & expected & " members, boxFail=" & boxFail & ", notchFail=" & gNotchFail & vbCrLf & msg
    Else
        If Len(failCause) = 0 Then failCause = "build incomplete"
        SwLogLine "ERROR", "Build failed: " & failCause
        msg = "ERROR: " & failCause & vbCrLf & msg
    End If
    ShowReport msg
End Sub
