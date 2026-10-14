Attribute VB_Name = "SWWeldment"
' Rev AI: this module lives INSIDE the workbook and drives SolidWorks over COM.
' No .swp / .bas import is needed. Excel's Export to SolidWorks calls SWW_RunExport.
' (Original header follows.)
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
' Rev AG (SolidWorks 2024): CreateBodyFromBox3 / CreateTransform are late-bound. On SW 2024 a ByRef
' Double() often comes back as Nothing with no VBA error (Err 0). SW 2026 accepts that same call, which
' is why a PandaBird run could pass while the work PC built 0 of 38 bodies and saved an empty part.
' The box data is a Double array, never an Object/Variant element array (that also returns Nothing).
' Each attempt logs the API name, Err.Number captured before On Error GoTo 0, and ISldWorks.GetErrorMessages
' when that method exists. If every modeler call returns Nothing, an axis-aligned boss-extrude is used
' so a house crate still gets solids. Angled members still need the modeler path.
' Rev AH: after the part file is saved, build a drawing beside it (same name, .SLDDRW)
' when a template is set. Designer cell Drawing template (AF84) and Create drawing (AF85)
' are read from the saved workbook. drawing_templates\ holds .drwdot / .slddrt files.
' No template, or Create drawing = No, skips the drawing and still keeps the part.
'
' Re-import this .bas into a macro created on the PC that will run it. A .swp saved under a different
' SolidWorks year can carry a broken type-library reference. There is no SolidWorks install path in here.

Option Explicit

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

' Rev AH drawing. Rules match tests/drawing_template.py and tests/drawing_layout.py.
' The template comes from the saved workbook cell DrawingTemplate (AF84), then
' drawing_templates\drawing_template.txt, then the only .drwdot/.slddrt in that folder.
' Excel is busy inside RunMacro2 while this runs, so the cell is read from the xlsx
' zip (save the workbook first). No SolidWorks install path is hard-coded.

Const DRAW_MARGIN_FRAC As Double = 0.05
Const DRAW_ISO_FRAC As Double = 0.85
Const DRAW_FACTOR_MAX As Double = 20
Const DRAW_FACTOR_MIN As Double = 0.02
Const DRAW_SHEET_W_FALLBACK As Double = 0.4318   ' 17 in, placement only
Const DRAW_SHEET_H_FALLBACK As Double = 0.2794   ' 11 in, placement only

#If VBA7 Then
Private Type OPENFILENAME
    lStructSize As Long
    hwndOwner As LongPtr
    hInstance As LongPtr
    lpstrFilter As String
    lpstrCustomFilter As String
    nMaxCustFilter As Long
    nFilterIndex As Long
    lpstrFile As String
    nMaxFile As Long
    lpstrFileTitle As String
    nMaxFileTitle As Long
    lpstrInitialDir As String
    lpstrTitle As String
    flags As Long
    nFileOffset As Integer
    nFileExtension As Integer
    lpstrDefExt As String
    lCustData As LongPtr
    lpfnHook As LongPtr
    lpTemplateName As String
End Type
Private Declare PtrSafe Function GetOpenFileName Lib "comdlg32.dll" Alias "GetOpenFileNameA" (pOpenfilename As OPENFILENAME) As Long
Private Declare PtrSafe Function CommDlgExtendedError Lib "comdlg32.dll" () As Long
#End If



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
    fold As Long           ' 1 Base, 2 Side walls, 3 End walls, 4 Lid, 5 Other
    cutKey As String       ' profile|length or panel|size
    cutTxt As String       ' "2x6 x 35" / "OSB 36x60"
    matTxt As String       ' cut-list Description: "2x6" / "OSB 7/16"
    built As Long          ' BUILT_NONE / BUILT_STRUCT / BUILT_BOX
End Type

Dim swApp As Object
Dim gProfMap As Object   ' key -> Array(widthIn, heightIn, fileName)
Dim gMem() As CrateMember
Dim gN As Long
Dim gUsed As Object      ' feature names given so far (case-insensitive)
Dim gDupFixed As Long, gRenameFail As Long, gPropFail As Long
Dim gNotchCuts As Long, gNotchFail As Long   ' T.3 notch subtracts on the temporary body before the feature
Const SW_BODY_CUT As Long = 15902             ' swBodyOperationType.SWBODYCUT
Const SW_START_OFFSET As Long = 3             ' swStartConditions_e.swStartOffset
Const SW_REFPLANE_DISTANCE As Long = 4        ' swRefPlaneReferenceConstraints_e distance

Dim gApiTrace As String    ' APIs that returned Nothing or raised, this member
Dim gBoxApi As String      ' feature API that actually produced the solid
Dim gModelerApi As String  ' CreateBody* attempt that returned a usable temp body
Dim gLogPath As String
Dim gExtrudeUsed As Long
Dim gFirstFail As String
Dim gDrawMsg As String

' ---- Rev AI entry points (called from Excel) ----
Public Sub SWW_RunExport(ByVal app As Object)
    Set swApp = app
    ExportCrateWeldment
End Sub

Public Sub SWW_CreateLumberProfiles(ByVal app As Object)
    Set swApp = app
    CreateLumberProfiles
End Sub

' SolidWorks over COM: reuse the running session, else start one.
Private Function SwwApp() As Object
    If Not swApp Is Nothing Then
        Set SwwApp = swApp
        Exit Function
    End If
    On Error Resume Next
    Set SwwApp = GetObject(, "SldWorks.Application")
    If SwwApp Is Nothing Then Set SwwApp = CreateObject("SldWorks.Application")
    On Error GoTo 0
    If Not SwwApp Is Nothing Then SwwApp.Visible = True
End Function

Private Sub main()
    ExportCrateWeldment
End Sub

Private Function MinD(ByVal a As Double, ByVal b As Double) As Double
    If a < b Then MinD = a Else MinD = b
End Function

Private Function MaxD(ByVal a As Double, ByVal b As Double) As Double
    If a > b Then MaxD = a Else MaxD = b
End Function

' CSV (x, y, z) -> build axes (see MATCH_REFERENCE_AXES).
Private Sub MapPoint(ByRef x As Double, ByRef y As Double, ByRef z As Double)
    Dim t As Double
    If Not MATCH_REFERENCE_AXES Then Exit Sub
    t = x: x = y: y = z: z = t
End Sub

Private Function MapAxis(ByVal a As String) As String
    MapAxis = a
    If Not MATCH_REFERENCE_AXES Then Exit Function
    Select Case a
        Case "X": MapAxis = "Z"
        Case "Y": MapAxis = "X"
        Case "Z": MapAxis = "Y"
    End Select
End Function

' "X" / "Y" / "Z" for an axis-aligned member, "D" for an angled one.
Private Function RunAxis(ByVal dx As Double, ByVal dy As Double, ByVal dz As Double) As String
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

Private Function FmtIn(ByVal v As Double) As String
    FmtIn = Format(v, "0.0###")
End Function

' Inches for names and cut-list text: at most 4 decimals, no trailing zeros or point (35, 31.125, 20.6875).
Private Function NumTxt(ByVal v As Double) As String
    Dim s As String
    ' Format writes the Windows decimal separator; the pattern has no thousands separator, so "," is decimal
    s = Replace(Format(Round(v, 4), "0.####"), ",", ".")
    If Right$(s, 1) = "." Then s = Left$(s, Len(s) - 1)
    If s = "-0" Then s = "0"
    NumTxt = s
End Function

' Inches as a reduced fraction to the nearest 1/64: 0.4375 -> "7/16", 1.125 -> "1 1/8", 1 -> "1".
Private Function FracTxt(ByVal v As Double) As String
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

Private Function InchToM(ByVal inches As Double) As Double
    InchToM = inches * 0.0254
End Function

Private Function NormKey(ByVal key As String) As String
    NormKey = LCase$(Replace(Replace(Trim$(key), " ", ""), ChrW(215), "x"))
End Function

Private Function ReadRootFile(ByVal fso As Object, ByVal rootFile As String, ByRef line As String) As Boolean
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
Private Function DesignerRoot() As String
    Dim fso As Object
    Dim envRoot As String, macroPath As String, macroDir As String
    Dim parentDir As String, line As String

    Set fso = CreateObject("Scripting.FileSystemObject")
    DesignerRoot = ""

    ' Rev AI: running inside the workbook, so the designer folder is the workbook folder.
    If Len(ThisWorkbook.Path) > 0 Then
        If fso.FolderExists(ThisWorkbook.Path) Then
            DesignerRoot = ThisWorkbook.Path
            Exit Function
        End If
    End If

    envRoot = Trim$(Environ$("CRATE_DESIGNER_ROOT"))
    If Len(envRoot) > 0 Then
        If fso.FolderExists(envRoot) Then
            DesignerRoot = envRoot
            Exit Function
        End If
    End If

    On Error Resume Next
    If swApp Is Nothing Then Set swApp = SwwApp()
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
Private Sub LoadProfileMap(ByVal root As String)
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
Private Function ProfileWH(ByVal key As String, ByRef w As Double, ByRef h As Double) As Boolean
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

Private Function ProfileFile(ByVal root As String, ByVal key As String) As String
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

Private Function SplitCSV(ByVal csvLine As String) As Variant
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

Private Sub CreateLumberProfiles()
    Dim Part As Object, sk As Object
    Dim fso As Object, dir As String, pathLfp As String, pathPrt As String
    Dim keys As Variant, i As Long, w As Double, h As Double, key As String
    Dim errors As Long, warnings As Long, root As String
    Dim okCount As Long

    Set swApp = SwwApp()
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

    MsgBox "Profile create finished (" & okCount & " of " & (UBound(keys) - LBound(keys) + 1) & ")." & vbCrLf & _
           "Folder: " & dir & vbCrLf & vbCrLf & _
           "If Structural Member still fails, open each .sldprt and use" & vbCrLf & _
           "File > Save As > Library Feature Part (*.sldlfp), then re-run Export." & vbCrLf & _
           "Export also builds solid boxes if weldment insert fails.", _
           vbInformation
End Sub

Private Sub Cross(ByRef a() As Double, ByRef b() As Double, ByRef c() As Double)
    c(0) = a(1) * b(2) - a(2) * b(1)
    c(1) = a(2) * b(0) - a(0) * b(2)
    c(2) = a(0) * b(1) - a(1) * b(0)
End Sub

Private Function Unit(ByRef v() As Double) As Double
    Dim n As Double
    n = Sqr(v(0) * v(0) + v(1) * v(1) + v(2) * v(2))
    If n > 0.0000001 Then v(0) = v(0) / n: v(1) = v(1) / n: v(2) = v(2) / n
    Unit = n
End Function

Private Sub CrateLog(ByVal level As String, ByVal msg As String)
    Dim fso As Object, ts As Object
    On Error Resume Next
    If Len(gLogPath) = 0 Then Exit Sub
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set ts = fso.OpenTextFile(gLogPath, 8, True)   ' 8 = ForAppending
    ts.WriteLine Format$(Now, "yyyy-mm-dd hh:nn:ss") & " " & level & " " & msg
    ts.Close
End Sub

Private Sub StartCrateLog()
    Dim fso As Object, ts As Object, rev As String
    On Error Resume Next
    rev = ""
    If Not swApp Is Nothing Then rev = CStr(swApp.RevisionNumber)
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set ts = fso.CreateTextFile(gLogPath, True)
    ts.WriteLine Format$(Now, "yyyy-mm-dd hh:nn:ss") & " INFO log " & gLogPath
    ts.WriteLine Format$(Now, "yyyy-mm-dd hh:nn:ss") & " INFO SolidWorks RevisionNumber=" & rev
    ts.Close
End Sub

' Last lines of the export log. Run from the SolidWorks macro toolbar after an export.
Private Sub OpenCrateLog()
    Dim fso As Object, ts As Object, all As String, lines As Variant, i As Long, n As Long, tail As String
    Dim root As String
    root = DesignerRoot()
    If Len(gLogPath) = 0 Then gLogPath = root & "\Exports\crate_designer_log.txt"
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(gLogPath) Then
        MsgBox "No log yet:" & vbCrLf & gLogPath, vbInformation, "Crate designer log"
        Exit Sub
    End If
    Set ts = fso.OpenTextFile(gLogPath, 1)
    all = ts.ReadAll
    ts.Close
    lines = Split(all, vbCrLf)
    n = UBound(lines) - LBound(lines) + 1
    tail = "Log file:" & vbCrLf & gLogPath & vbCrLf & vbCrLf & "Last lines:" & vbCrLf
    i = LBound(lines)
    If n > 30 Then i = UBound(lines) - 29
    For i = i To UBound(lines)
        If Len(lines(i)) > 0 Then tail = tail & lines(i) & vbCrLf
    Next i
    MsgBox Left$(tail, MSG_MAX), vbInformation, "Crate designer log"
End Sub

' ISldWorks.GetErrorMessages translates an error code. There is no GetLastErrorString.
' Capture Err.Number BEFORE calling this; it clears Err.
Private Function SwErrorText(ByVal code As Long) As String
    Dim s As String
    s = ""
    On Error Resume Next
    If Not swApp Is Nothing Then s = CStr(swApp.GetErrorMessages(code))
    On Error GoTo 0
    SwErrorText = s
End Function

Private Sub NoteApi(ByVal apiName As String, ByVal errNum As Long, ByVal detail As String)
    Dim line As String, swTxt As String
    swTxt = SwErrorText(errNum)
    line = apiName & " Err=" & CStr(errNum)
    If Len(swTxt) > 0 Then line = line & " sw=" & swTxt
    If Len(detail) > 0 Then line = line & " " & detail
    If Len(gApiTrace) > 0 Then gApiTrace = gApiTrace & "; "
    gApiTrace = gApiTrace & line
End Sub

' Copy into a Double array and hand that back as a Variant.
' VT_R8 elements. A Variant() / Object() array makes CreateBodyFromBox3 return Nothing and leave Err at 0.
Private Function PackDoubles(ByRef src() As Double) As Variant
    Dim d() As Double
    Dim i As Long, n As Long
    n = UBound(src) - LBound(src)
    ReDim d(0 To n)
    For i = 0 To n
        d(i) = CDbl(src(LBound(src) + i))
    Next i
    PackDoubles = d
End Function

' which: 1 raw ByRef Double() (works on SW 2026), 2 packed Variant, 3 packed ByVal,
' 4 CreateBodyFromBox2, 5 CreateBodyFromBox. Err is saved before it is cleared.
Private Function TryBoxApi(ByVal modeler As Object, ByRef bd() As Double, ByVal which As Long) As Object
    Dim packed As Variant, body As Object, errNum As Long, apiName As String
    packed = PackDoubles(bd)
    apiName = Choose(which, "CreateBodyFromBox3-raw", "CreateBodyFromBox3-packed", _
                     "CreateBodyFromBox3-byval", "CreateBodyFromBox2", "CreateBodyFromBox")
    Set body = Nothing
    On Error Resume Next
    Err.Clear
    Select Case which
        Case 1: Set body = modeler.CreateBodyFromBox3(bd)
        Case 2: Set body = modeler.CreateBodyFromBox3(packed)
        Case 3: Set body = modeler.CreateBodyFromBox3((packed))
        Case 4: Set body = modeler.CreateBodyFromBox2(packed)
        Case 5: Set body = modeler.CreateBodyFromBox(packed)
    End Select
    errNum = Err.Number
    On Error GoTo 0
    If body Is Nothing Then NoteApi CStr(apiName), errNum, ""
    Set TryBoxApi = body
End Function

Private Function BoxMatchesXY(ByVal body As Object, ByVal sx As Double, ByVal sy As Double) As Boolean
    Dim bb As Variant
    On Error Resume Next
    bb = body.GetBodyBox
    On Error GoTo 0
    If Not IsArray(bb) Then
        BoxMatchesXY = True
        Exit Function
    End If
    BoxMatchesXY = Abs((bb(3) - bb(0)) - sx) < 0.00001 And Abs((bb(4) - bb(1)) - sy) < 0.00001
End Function

' Solid box of size sx x sy x sz (metres), corner at the origin, axis-aligned.
' CreateBodyFromBox3 does not document which of width/length lands on X, so check and retry.
' Nothing on every attempt is the SW 2024 failure (Err 0, null body). The trace names each API.
Private Function OriginBox(ByVal modeler As Object, ByVal sx As Double, ByVal sy As Double, ByVal sz As Double) As Object
    Dim bd(0 To 8) As Double, body As Object, attempt As Long, which As Long
    Set OriginBox = Nothing
    gModelerApi = ""
    If sx <= 0.0000001 Or sy <= 0.0000001 Or sz <= 0.0000001 Then
        NoteApi "OriginBox", 0, "non-positive size sx=" & CStr(sx) & " sy=" & CStr(sy) & " sz=" & CStr(sz)
        Exit Function
    End If
    On Error Resume Next
    modeler.SetToleranceValue 0.00000001
    Err.Clear
    On Error GoTo 0
    For attempt = 0 To 1
        bd(0) = sx / 2#: bd(1) = sy / 2#: bd(2) = 0#
        bd(3) = 0#: bd(4) = 0#: bd(5) = 1#
        If attempt = 0 Then bd(6) = sx: bd(7) = sy Else bd(6) = sy: bd(7) = sx
        bd(8) = sz
        For which = 1 To 5
            Set body = TryBoxApi(modeler, bd, which)
            If Not body Is Nothing Then
                If BoxMatchesXY(body, sx, sy) Then
                    gModelerApi = CStr(Choose(which, "CreateBodyFromBox3-raw", "CreateBodyFromBox3-packed", _
                                              "CreateBodyFromBox3-byval", "CreateBodyFromBox2", "CreateBodyFromBox"))
                    If attempt = 1 Then gModelerApi = gModelerApi & "-swapped"
                    Set OriginBox = body
                    Exit Function
                End If
                ' Width and length are the two in-plane sizes. A hit with the axes swapped is the
                ' other attempt, not another marshal of these same nine numbers.
                Exit For
            End If
        Next which
    Next attempt
    NoteApi "OriginBox", 0, "sx=" & CStr(sx) & " sy=" & CStr(sy) & " sz=" & CStr(sz)
End Function

' Local frame in inches. Panels: opposite corners, thickness along thickAxis.
' Lumber: centreline p1->p2, face across e2, thick along e3 (diagonals stay angled).
' Returns False when a size is degenerate. Does not call SolidWorks.
Private Function FillMemberFrame(ByVal isPanel As Boolean, _
    ByVal x1 As Double, ByVal y1 As Double, ByVal z1 As Double, _
    ByVal x2 As Double, ByVal y2 As Double, ByVal z2 As Double, _
    ByVal faceIn As Double, ByVal thickIn As Double, ByVal thickAxis As String, _
    ByRef e1() As Double, ByRef e2() As Double, ByRef e3() As Double, _
    ByRef o() As Double, ByRef sz() As Double) As Boolean

    Dim p1(0 To 2) As Double, p2(0 To 2) As Double, ext(0 To 2) As Double
    Dim L As Double, i As Long, ta As Long

    FillMemberFrame = False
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
    FillMemberFrame = True
End Function

' World-axis box (inches) when e1, e2, e3 each lie on one coordinate axis.
' mn is the minimum corner, ex the positive size. False for diagonals.
Private Function AxisAlignedExtents(ByRef o() As Double, ByRef e1() As Double, ByRef e2() As Double, ByRef e3() As Double, _
                            ByRef sz() As Double, ByRef mn() As Double, ByRef ex() As Double) As Boolean
    Dim i As Long, edge As Long, axis As Long, hits As Long
    Dim ev(0 To 2, 0 To 2) As Double
    For i = 0 To 2
        ev(0, i) = e1(i): ev(1, i) = e2(i): ev(2, i) = e3(i)
        mn(i) = o(i): ex(i) = 0#
    Next i
    For edge = 0 To 2
        hits = 0: axis = -1
        For i = 0 To 2
            If Abs(ev(edge, i)) > 0.001 Then
                hits = hits + 1
                axis = i
            End If
        Next i
        If hits <> 1 Then
            AxisAlignedExtents = False
            Exit Function
        End If
        If ev(edge, axis) * sz(edge) < 0# Then mn(axis) = mn(axis) + ev(edge, axis) * sz(edge)
        ex(axis) = ex(axis) + Abs(ev(edge, axis) * sz(edge))
    Next edge
    For i = 0 To 2
        If ex(i) <= 0.0001 Then
            AxisAlignedExtents = False
            Exit Function
        End If
    Next i
    AxisAlignedExtents = True
End Function

Private Function TryCreateTransform(ByVal mathUtil As Object, ByRef arr() As Double) As Object
    Dim packed As Variant, xForm As Object, errNum As Long
    Set xForm = Nothing
    On Error Resume Next
    Err.Clear
    Set xForm = mathUtil.CreateTransform(arr)
    errNum = Err.Number
    On Error GoTo 0
    If Not xForm Is Nothing Then
        Set TryCreateTransform = xForm
        Exit Function
    End If
    NoteApi "CreateTransform-raw", errNum, ""
    packed = PackDoubles(arr)
    Set xForm = Nothing
    On Error Resume Next
    Err.Clear
    Set xForm = mathUtil.CreateTransform(packed)
    errNum = Err.Number
    On Error GoTo 0
    If xForm Is Nothing Then NoteApi "CreateTransform-packed", errNum, ""
    Set TryCreateTransform = xForm
End Function

' Transformed temporary solid for one member (CSV inches), or Nothing. See AddMemberBox for geometry rules.
Private Function MemberBody(ByVal isPanel As Boolean, _
    ByVal x1 As Double, ByVal y1 As Double, ByVal z1 As Double, _
    ByVal x2 As Double, ByVal y2 As Double, ByVal z2 As Double, _
    ByVal faceIn As Double, ByVal thickIn As Double, ByVal thickAxis As String) As Object

    Dim modeler As Object, mathUtil As Object, body As Object, xForm As Object
    Dim e1(0 To 2) As Double, e2(0 To 2) As Double, e3(0 To 2) As Double
    Dim o(0 To 2) As Double, sz(0 To 2) As Double, arr(0 To 15) As Double
    Dim i As Long, errNum As Long

    Set MemberBody = Nothing
    If Not FillMemberFrame(isPanel, x1, y1, z1, x2, y2, z2, faceIn, thickIn, thickAxis, e1, e2, e3, o, sz) Then
        NoteApi "MemberFrame", 0, "degenerate"
        Exit Function
    End If

    On Error GoTo Fail
    Set modeler = swApp.GetModeler
    Set mathUtil = swApp.GetMathUtility
    If modeler Is Nothing Then NoteApi "GetModeler", 0, "Nothing": GoTo Fail
    If mathUtil Is Nothing Then NoteApi "GetMathUtility", 0, "Nothing": GoTo Fail
    Set body = OriginBox(modeler, InchToM(sz(0)), InchToM(sz(1)), InchToM(sz(2)))
    If body Is Nothing Then GoTo Fail

    ' MathTransform layout: 0-8 rotation (rows = images of X, Y, Z), 9-11 translation, 12 scale, 13-15 unused
    For i = 0 To 2
        arr(i) = e1(i): arr(3 + i) = e2(i): arr(6 + i) = e3(i)
        arr(9 + i) = InchToM(o(i))
    Next i
    arr(12) = 1#
    Set xForm = TryCreateTransform(mathUtil, arr)
    If xForm Is Nothing Then GoTo Fail
    On Error Resume Next
    Err.Clear
    body.ApplyTransform xForm
    errNum = Err.Number
    On Error GoTo Fail
    If errNum <> 0 Then NoteApi "ApplyTransform", errNum, "": GoTo Fail
    Set MemberBody = body
    Exit Function
Fail:
    ' Err here is often 0: a callee's On Error GoTo 0 already cleared the real code.
    ' The API name and its Err.Number are in gApiTrace, recorded before that clear.
    If Err.Number <> 0 Then NoteApi "MemberBody", Err.Number, Err.Description
    Set MemberBody = Nothing
End Function

Private Function FirstPlaneName(ByVal Part As Object) As String
    Dim feat As Object, n As Long
    FirstPlaneName = ""
    On Error Resume Next
    Set feat = Part.FirstFeature
    Do While Not feat Is Nothing
        If feat.GetTypeName2 = "RefPlane" Then
            n = n + 1
            If n = 1 Then
                FirstPlaneName = CStr(feat.Name)
                Exit Function
            End If
        End If
        Set feat = feat.GetNextFeature
    Loop
End Function

Private Function NewestSketchName(ByVal Part As Object) As String
    Dim feat As Object, kind As String
    NewestSketchName = ""
    On Error Resume Next
    Set feat = Part.FeatureByPositionReverse(0)
    If feat Is Nothing Then Exit Function
    kind = CStr(feat.GetTypeName2)
    If InStr(kind, "Profile") > 0 Or kind = "Sketch" Then NewestSketchName = CStr(feat.Name)
End Function

' Boss from the front plane. x0,y0,z0 is the minimum corner in metres, sizes are metres.
' FeatureExtrusion3 start-offset keeps the tree free of extra planes. Merge is off (multi-body).
Private Function ExtrudeAlignedMetres(ByVal Part As Object, ByVal x0 As Double, ByVal y0 As Double, ByVal z0 As Double, _
                              ByVal sx As Double, ByVal sy As Double, ByVal sz As Double) As Object
    Dim planeName As String, sketchName As String, feat As Object, sk As Object
    Dim errNum As Long, off As Double, flipStart As Boolean, t0 As Long, selected As Boolean

    Set ExtrudeAlignedMetres = Nothing
    If sx <= 0.0000001 Or sy <= 0.0000001 Or sz <= 0.0000001 Then
        NoteApi "FeatureExtrusion3", 0, "non-positive size"
        Exit Function
    End If
    planeName = FirstPlaneName(Part)
    If Len(planeName) = 0 Then planeName = "Front Plane"
    On Error Resume Next
    Part.ClearSelection2 True
    selected = False
    selected = Part.Extension.SelectByID2(planeName, "PLANE", 0, 0, 0, False, 0, Nothing, 0)
    errNum = Err.Number
    On Error GoTo 0
    If Not selected Then
        NoteApi "SelectByID2", errNum, "plane=" & planeName
        Exit Function
    End If
    On Error Resume Next
    Err.Clear
    Set sk = Part.SketchManager
    sk.InsertSketch True
    sk.CreateCornerRectangle x0, y0, 0#, x0 + sx, y0 + sy, 0#
    sk.InsertSketch True
    errNum = Err.Number
    On Error GoTo 0
    sketchName = NewestSketchName(Part)
    If errNum <> 0 Or Len(sketchName) = 0 Then
        NoteApi "SketchManager.CreateCornerRectangle", errNum, "plane=" & planeName
        Exit Function
    End If
    On Error Resume Next
    Part.ClearSelection2 True
    Part.Extension.SelectByID2 sketchName, "SKETCH", 0, 0, 0, False, 0, Nothing, 0
    Err.Clear
    off = z0: flipStart = False: t0 = SW_START_OFFSET
    If off < 0# Then flipStart = True: off = -off
    If off <= 0.0000001 Then t0 = 0: off = 0#: flipStart = False
    Set feat = Nothing
    ' Merge = False (the False after the two translate-surface flags). UseFeatScope/UseAutoSelect = True.
    Set feat = Part.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, sz, 0#, _
        False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, t0, off, flipStart)
    errNum = Err.Number
    On Error GoTo 0
    If feat Is Nothing Then
        NoteApi "FeatureExtrusion3", errNum, "plane=" & planeName & " z0=" & CStr(z0)
        On Error Resume Next
        Part.ClearSelection2 True
        Part.Extension.SelectByID2 sketchName, "SKETCH", 0, 0, 0, False, 0, Nothing, 0
        Part.EditDelete
        On Error GoTo 0
        Exit Function
    End If
    gBoxApi = "FeatureExtrusion3"
    Set ExtrudeAlignedMetres = feat
End Function

' Axis-aligned boss when the modeler returned Nothing. Diagonals return Nothing (they need the temp body).
Private Function ExtrudeMember(ByVal Part As Object, ByVal isPanel As Boolean, _
    ByVal x1 As Double, ByVal y1 As Double, ByVal z1 As Double, _
    ByVal x2 As Double, ByVal y2 As Double, ByVal z2 As Double, _
    ByVal faceIn As Double, ByVal thickIn As Double, ByVal thickAxis As String) As Object

    Dim e1(0 To 2) As Double, e2(0 To 2) As Double, e3(0 To 2) As Double
    Dim o(0 To 2) As Double, sz(0 To 2) As Double, mn(0 To 2) As Double, ex(0 To 2) As Double

    Set ExtrudeMember = Nothing
    If Not FillMemberFrame(isPanel, x1, y1, z1, x2, y2, z2, faceIn, thickIn, thickAxis, e1, e2, e3, o, sz) Then
        Exit Function
    End If
    If Not AxisAlignedExtents(o, e1, e2, e3, sz, mn, ex) Then
        NoteApi "FeatureExtrusion3", 0, "angled member, extrude fallback skipped"
        Exit Function
    End If
    Set ExtrudeMember = ExtrudeAlignedMetres(Part, InchToM(mn(0)), InchToM(mn(1)), InchToM(mn(2)), _
                                             InchToM(ex(0)), InchToM(ex(1)), InchToM(ex(2)))
End Function

Private Function FeatureFromBody(ByVal Part As Object, ByVal body As Object) As Object
    Dim copyBody As Object, feat As Object, errNum As Long, opt As Variant
    Set FeatureFromBody = Nothing
    Set copyBody = Nothing
    On Error Resume Next
    Set copyBody = body.Copy
    On Error GoTo 0
    If copyBody Is Nothing Then Set copyBody = body
    ' 0 is the call that already works on SolidWorks 2026. 1 checks the body, 2 simplifies.
    For Each opt In Array(0, 1, 2)
        Set feat = Nothing
        On Error Resume Next
        Err.Clear
        Set feat = Part.CreateFeatureFromBody3(copyBody, False, CLng(opt))
        errNum = Err.Number
        On Error GoTo 0
        If Not feat Is Nothing Then
            gBoxApi = "CreateFeatureFromBody3 opt=" & CStr(opt)
            If Len(gModelerApi) > 0 Then gBoxApi = gBoxApi & " via " & gModelerApi
            Set FeatureFromBody = feat
            Exit Function
        End If
        NoteApi "CreateFeatureFromBody3 opt=" & CStr(opt), errNum, ""
        Set feat = Nothing
        On Error Resume Next
        Err.Clear
        Set feat = Part.CreateFeatureFromBody3(body, False, CLng(opt))
        errNum = Err.Number
        On Error GoTo 0
        If Not feat Is Nothing Then
            gBoxApi = "CreateFeatureFromBody3 opt=" & CStr(opt)
            If Len(gModelerApi) > 0 Then gBoxApi = gBoxApi & " via " & gModelerApi
            Set FeatureFromBody = feat
            Exit Function
        End If
        NoteApi "CreateFeatureFromBody3 body opt=" & CStr(opt), errNum, ""
    Next opt
End Function

' One member as a solid (CSV inches). Panels: the start/end points are opposite corners of the
' sheet and thick is the sheet thickness along thickAxis. Lumber: the points are the centreline,
' face is the width across it and thick is along thickAxis (so diagonals come out angled).
' notchFor: when non-empty, subtract every Notch row whose target MemberID matches before the feature.
' Returns the new body feature, or Nothing. gApiTrace / gBoxApi describe the attempt.
Private Function AddMemberBox(ByVal Part As Object, ByVal isPanel As Boolean, _
    ByVal x1 As Double, ByVal y1 As Double, ByVal z1 As Double, _
    ByVal x2 As Double, ByVal y2 As Double, ByVal z2 As Double, _
    ByVal faceIn As Double, ByVal thickIn As Double, ByVal thickAxis As String, _
    Optional ByVal notchFor As String = "") As Object

    Dim body As Object, feat As Object, tool As Object, res As Variant
    Dim q(0 To 5) As Double, k As Long, errCode As Long, nNotch As Long, vbaErr As Long
    Dim savedTrace As String, savedApi As String, savedModeler As String, extrudeTrace As String

    Set AddMemberBox = Nothing
    gApiTrace = ""
    gBoxApi = ""
    gModelerApi = ""
    Set body = MemberBody(isPanel, x1, y1, z1, x2, y2, z2, faceIn, thickIn, thickAxis)
    If Not body Is Nothing Then
        If Len(notchFor) > 0 Then
            For k = 1 To gN
                If gMem(k).isNotch And gMem(k).notchTarget = notchFor Then
                    MappedEnds k, q
                    savedTrace = gApiTrace: savedApi = gBoxApi: savedModeler = gModelerApi
                    Set tool = MemberBody(False, q(0), q(1), q(2), q(3), q(4), q(5), _
                                          gMem(k).faceW, gMem(k).thickH, MapAxis(gMem(k).thickAx))
                    If tool Is Nothing Then
                        gNotchFail = gNotchFail + 1
                        CrateLog "ERROR", "Notch tool MemberBody Fail: " & gApiTrace & " (" & gMem(k).id & ")"
                    Else
                        errCode = 0
                        On Error Resume Next
                        Err.Clear
                        res = body.Operations2(SW_BODY_CUT, tool, errCode)
                        vbaErr = Err.Number
                        On Error GoTo 0
                        If vbaErr <> 0 Then CrateLog "ERROR", "Operations2 Err=" & vbaErr & " sw=" & SwErrorText(vbaErr) & " notch " & gMem(k).id
                        If IsArray(res) Then
                            If UBound(res) - LBound(res) + 1 = 1 Then
                                Set body = res(LBound(res))
                                gNotchCuts = gNotchCuts + 1
                                If errCode <> 0 Then CrateLog "WARN", "Operations2 errCode=" & errCode & " notch " & gMem(k).id
                            Else
                                gNotchFail = gNotchFail + 1
                                CrateLog "ERROR", "Operations2 Err=" & errCode & " notch " & gMem(k).id & " bodies<>1"
                            End If
                        Else
                            gNotchFail = gNotchFail + 1
                            CrateLog "ERROR", "Operations2 Err=" & errCode & " notch " & gMem(k).id & " no array"
                        End If
                    End If
                    gApiTrace = savedTrace: gBoxApi = savedApi: gModelerApi = savedModeler
                End If
            Next k
        End If
        Set feat = FeatureFromBody(Part, body)
    End If
    If feat Is Nothing Then
        savedTrace = gApiTrace
        gApiTrace = ""
        Set feat = ExtrudeMember(Part, isPanel, x1, y1, z1, x2, y2, z2, faceIn, thickIn, thickAxis)
        extrudeTrace = gApiTrace
        gApiTrace = savedTrace
        If Len(extrudeTrace) > 0 Then
            If Len(gApiTrace) > 0 Then gApiTrace = gApiTrace & "; " Else gApiTrace = ""
            gApiTrace = gApiTrace & extrudeTrace
        End If
        If Not feat Is Nothing And Len(notchFor) > 0 Then
            nNotch = 0
            For k = 1 To gN
                If gMem(k).isNotch And gMem(k).notchTarget = notchFor Then nNotch = nNotch + 1
            Next k
            If nNotch > 0 Then
                gNotchFail = gNotchFail + nNotch
                NoteApi "notch", 0, "not applied on extrude fallback target=" & notchFor
                CrateLog "WARN", "Notch cuts skipped on extrude fallback for " & notchFor & " (" & nNotch & ")"
            End If
        End If
    End If
    Set AddMemberBox = feat
End Function

' Member i's end points in build axes (see MATCH_REFERENCE_AXES).
Private Sub MappedEnds(ByVal i As Long, ByRef q() As Double)
    Dim j As Long
    For j = 0 To 5: q(j) = gMem(i).p(j): Next j
    MapPoint q(0), q(1), q(2)
    MapPoint q(3), q(4), q(5)
End Sub

Private Function HasPrefix(ByVal s As String, ByVal prefix As String) As Boolean
    HasPrefix = (Left$(s, Len(prefix)) = prefix)
End Function

' Feature tree folder for a CSV group: 1 Base, 2 Side walls, 3 End walls, 4 Lid, 5 Other.
Private Function FolderOf(ByVal grp As String) As Long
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
    Else
        FolderOf = 5
    End If
End Function

Private Function FolderName(ByVal f As Long) As String
    FolderName = Choose(f, "Base", "Side walls", "End walls", "Lid", "Other")
End Function

' Panel material for names: "OSB", else the ProfileKey upper-cased without its thickness ("PLY 3/4" -> "PLY").
Private Function PanelLabel(ByVal prof As String) As String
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
Private Sub SetCutInfo(ByVal i As Long)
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
            .cutKey = "panel|" & .sizeTxt
            .cutTxt = PanelLabel(.prof) & " " & .sizeTxt
            .matTxt = PanelLabel(.prof) & " " & FracTxt(.thickH)
        Else
            If .lenIn <= 0 Then .lenIn = Sqr((.p(3) - .p(0)) ^ 2 + (.p(4) - .p(1)) ^ 2 + (.p(5) - .p(2)) ^ 2)
            .cutKey = NormKey(.prof) & "|" & NumTxt(.lenIn)
            .cutTxt = .prof & " x " & NumTxt(.lenIn)
            .matTxt = Trim$(.prof)
        End If
    End With
End Sub

' base, or base #2, #3, ... when the name is already used (SolidWorks ignores a duplicate rename).
Private Function UniqueName(ByVal base As String) As String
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
Private Function RenameFeat(ByVal feat As Object, ByVal wanted As String) As String
    Dim got As String
    On Error Resume Next
    feat.Name = wanted
    got = CStr(feat.Name)
    On Error GoTo 0
    If StrComp(got, wanted, vbBinaryCompare) <> 0 Then gRenameFail = gRenameFail + 1
    RenameFeat = got
End Function

' Sort order (a1, a2) before (b1, b2); ties (within NAME_TOL) go by CSV order ai / bi.
Private Function SortsBefore(ByVal a1 As Double, ByVal a2 As Double, ByVal ai As Long, _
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
Private Function RankOf(ByVal i As Long, ByRef bk() As String, ByRef s1() As Double, ByRef s2() As Double) As Long
    Dim j As Long
    RankOf = 1
    For j = 1 To gN
        If j <> i And bk(j) = bk(i) Then
            If SortsBefore(s1(j), s2(j), j, s1(i), s2(i), i) Then RankOf = RankOf + 1
        End If
    Next j
End Function

Private Function CountIn(ByVal i As Long, ByRef bk() As String) As Long
    Dim j As Long
    For j = 1 To gN
        If bk(j) = bk(i) Then CountIn = CountIn + 1
    Next j
End Function

' 1 + the number of distinct s1 values (within NAME_TOL) below s1(i) in i's bucket.
Private Function DistinctRank(ByVal i As Long, ByRef bk() As String, ByRef s1() As Double) As Long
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

Private Function KofN(ByVal k As Long, ByVal n As Long) As String
    If n > 1 Then KofN = " (" & k & " of " & n & ")"
End Function

' Member names from the CSV group, position and size, in CSV axes so they do not depend on
' MATCH_REFERENCE_AXES. Side L = centre Y below midY, end front = centre X below midX.
Private Sub NameMembers(ByVal midX As Double, ByVal midY As Double)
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
            Case "stringer", "lidcleat": s1(i) = cy(i)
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
Private Function MakeFolder(ByVal Part As Object, ByVal feats As Collection, ByVal folderName As String) As Boolean
    Dim f As Variant, fold As Object
    On Error Resume Next
    Part.ClearSelection2 True
    For Each f In feats
        f.Select2 True, 0
    Next f
    Set fold = Part.FeatureManager.InsertFeatureTreeFolder2(SW_FOLDER_CONTAINING)
    Part.ClearSelection2 True
    On Error GoTo 0
    If fold Is Nothing Then Exit Function
    RenameFeat fold, UniqueName(folderName)
    MakeFolder = True
End Function

Private Sub SetProp(ByVal cpm As Object, ByVal propName As String, ByVal propValue As String)
    Dim rc As Long
    rc = -1
    On Error Resume Next
    rc = cpm.Add3(propName, SW_CUSTOM_INFO_TEXT, propValue, SW_PROP_REPLACE)
    On Error GoTo 0
    If rc <> 0 Then gPropFail = gPropFail + 1
End Sub

Private Function HasProp(ByVal cpm As Object, ByVal propName As String) As Boolean
    Dim propNames As Variant, i As Long
    On Error Resume Next
    propNames = cpm.GetNames
    On Error GoTo 0
    If Not IsArray(propNames) Then Exit Function
    For i = LBound(propNames) To UBound(propNames)
        If StrComp(CStr(propNames(i)), propName, vbTextCompare) = 0 Then HasProp = True: Exit Function
    Next i
End Function

Private Function JoinDesc(ByVal head As String, ByVal descs As Object) As String
    JoinDesc = head
    If descs.Count > 0 Then JoinDesc = head & " - " & Join(descs.keys, "; ")
End Function

' Weldment cut list: SolidWorks groups identical bodies into cut-list items. Each item is renamed after its
' cut key and gets Description and LENGTH (panels also PANEL SIZE). SolidWorks' own QUANTITY (linked to the
' body count) is kept. The items are compared with the CSV grouping (profile + length, panels by size), the
' same grouping as the Excel Cut List. Returns the finish-message paragraph.
Private Function FinishCutList(ByVal Part As Object, ByVal nameIdx As Object, ByVal weldOk As Long) As String
    Dim feat As Object, nxt As Object, bf As Object, subF As Object, ibf As Object, cpm As Object
    Dim bodies As Variant, b As Long, idx As Long, first As Long, qty As Long, got As Long, nUnknown As Long
    Dim nItems As Long, nBad As Long, nStruct As Long, ok As Boolean
    Dim expQty As Object, expTxt As Object, swQty As Object, keys As Object, descs As Object, k As Variant
    Dim tn As String, bodyName As String, itemName As String, note As String, lines As String, detail As String

    Set expQty = CreateObject("Scripting.Dictionary")
    Set expTxt = CreateObject("Scripting.Dictionary")
    Set swQty = CreateObject("Scripting.Dictionary")
    For idx = 1 To gN
        If gMem(idx).built <> BUILT_STRUCT Then
            expQty(gMem(idx).cutKey) = expQty(gMem(idx).cutKey) + 1
            If Not expTxt.Exists(gMem(idx).cutKey) Then expTxt(gMem(idx).cutKey) = gMem(idx).cutTxt
        End If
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

' MsgBox in pages of at most MSG_MAX characters, split at blank lines.
Private Sub ShowReport(ByVal msg As String)
    Dim paras As Variant, pages As Collection, pg As String, i As Long, n As Long, p As Variant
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

Private Function IsTemplateFile(ByVal fileName As String) As Boolean
    Dim ext As String
    IsTemplateFile = False
    If Len(fileName) = 0 Then Exit Function
    If Left$(fileName, 2) = "~$" Then Exit Function
    ext = LCase$(fileName)
    IsTemplateFile = (Right$(ext, 7) = ".drwdot" Or Right$(ext, 7) = ".slddrt")
End Function

Private Function IsFolderToken(ByVal s As String) As Boolean
    Dim t As String
    t = LCase$(Trim$(s))
    IsFolderToken = (t = "" Or t = "(use folder)" Or t = "use folder" Or t = "folder")
End Function

Private Function IsBrowseToken(ByVal s As String) As Boolean
    Dim t As String
    t = LCase$(Trim$(s))
    IsBrowseToken = (t = "(browse)" Or t = "browse")
End Function

Private Function IsDrawingOff(ByVal s As String) As Boolean
    Dim t As String
    t = LCase$(Trim$(s))
    IsDrawingOff = (t = "no" Or t = "off" Or t = "false" Or t = "0" Or t = "skip")
End Function

Private Function IsAbsolutePath(ByVal s As String) As Boolean
    IsAbsolutePath = False
    If Len(s) >= 3 Then
        If Mid$(s, 2, 1) = ":" And Mid$(s, 3, 1) = "\" Then IsAbsolutePath = True: Exit Function
    End If
    If Left$(s, 2) = "\\" Then IsAbsolutePath = True
End Function

Private Function XmlUnescape(ByVal s As String) As String
    s = Replace(s, "&amp;", "&")
    s = Replace(s, "&lt;", "<")
    s = Replace(s, "&gt;", ">")
    s = Replace(s, "&quot;", """")
    s = Replace(s, "&apos;", "'")
    XmlUnescape = s
End Function

Private Function AttrValue(ByVal tag As String, ByVal attr As String) As String
    Dim key As String, p As Long, q As Long
    key = attr & "="""
    p = InStr(1, tag, key, vbTextCompare)
    If p = 0 Then Exit Function
    p = p + Len(key)
    q = InStr(p, tag, """")
    If q = 0 Then Exit Function
    AttrValue = Mid$(tag, p, q - p)
End Function

Private Function ElementText(ByVal body As String, ByVal tag As String) As String
    Dim a As Long, b As Long
    a = InStr(1, body, "<" & tag & ">", vbTextCompare)
    If a = 0 Then Exit Function
    a = a + Len(tag) + 2
    b = InStr(a, body, "</" & tag & ">", vbTextCompare)
    If b = 0 Then Exit Function
    ElementText = Mid$(body, a, b - a)
End Function

Private Function InlineText(ByVal body As String) As String
    Dim p As Long, a As Long, b As Long, gt As Long, out As String
    p = 1
    Do
        a = InStr(p, body, "<t>", vbTextCompare)
        If a = 0 Then a = InStr(p, body, "<t ", vbTextCompare)
        If a = 0 Then Exit Do
        gt = InStr(a, body, ">")
        If gt = 0 Then Exit Do
        b = InStr(gt, body, "</t>", vbTextCompare)
        If b = 0 Then Exit Do
        out = out & XmlUnescape(Mid$(body, gt + 1, b - gt - 1))
        p = b + 4
    Loop
    InlineText = out
End Function

Private Function SharedStringAt(ByVal stringsXml As String, ByVal index As Long) As String
    Dim p As Long, i As Long, a As Long, b As Long
    If Len(stringsXml) = 0 Or index < 0 Then Exit Function
    p = 1
    i = 0
    Do
        a = InStr(p, stringsXml, "<si>", vbTextCompare)
        If a = 0 Then a = InStr(p, stringsXml, "<si ", vbTextCompare)
        If a = 0 Then Exit Function
        b = InStr(a, stringsXml, "</si>", vbTextCompare)
        If b = 0 Then Exit Function
        If i = index Then
            SharedStringAt = InlineText(Mid$(stringsXml, a, b - a))
            Exit Function
        End If
        i = i + 1
        p = b + 5
    Loop
End Function

Private Function DefinedNameRefersTo(ByVal workbookXml As String, ByVal name As String) As String
    Dim key As String, p As Long, a As Long, b As Long
    key = "name=""" & name & """"
    p = InStr(1, workbookXml, key, vbTextCompare)
    If p = 0 Then Exit Function
    a = InStr(p, workbookXml, ">")
    b = InStr(a + 1, workbookXml, "</definedName>", vbTextCompare)
    If a = 0 Or b = 0 Or b <= a Then Exit Function
    DefinedNameRefersTo = XmlUnescape(Mid$(workbookXml, a + 1, b - a - 1))
End Function

Private Function AddressFromRefersTo(ByVal refers As String) As String
    Dim p As Long
    p = InStrRev(refers, "!")
    If p = 0 Then Exit Function
    AddressFromRefersTo = Replace(Mid$(refers, p + 1), "$", "")
End Function

Private Function RelTarget(ByVal relsXml As String, ByVal relId As String) As String
    Dim p As Long, q As Long, a As Long, tag As String
    p = InStr(1, relsXml, "Id=""" & relId & """", vbTextCompare)
    If p = 0 Then Exit Function
    a = InStrRev(relsXml, "<", p)
    q = InStr(p, relsXml, "/>")
    If a = 0 Or q = 0 Then Exit Function
    tag = Mid$(relsXml, a, q - a + 2)
    RelTarget = AttrValue(tag, "Target")
End Function

Private Function SheetZipEntry(ByVal workbookXml As String, ByVal relsXml As String, ByVal sheetName As String) As String
    Dim key As String, p As Long, q As Long, a As Long, tag As String, id As String, target As String
    key = "name=""" & sheetName & """"
    p = InStr(1, workbookXml, key, vbTextCompare)
    If p = 0 Then Exit Function
    a = InStrRev(workbookXml, "<", p)
    q = InStr(p, workbookXml, "/>")
    If q = 0 Then q = InStr(p, workbookXml, ">")
    If a = 0 Or q = 0 Then Exit Function
    tag = Mid$(workbookXml, a, q - a + 2)
    id = AttrValue(tag, "r:id")
    If Len(id) = 0 Then id = AttrValue(tag, "id")
    If Len(id) = 0 Then Exit Function
    target = Replace(RelTarget(relsXml, id), "\", "/")
    If Len(target) = 0 Then Exit Function
    If LCase$(Left$(target, 3)) = "xl/" Then
        SheetZipEntry = target
    Else
        SheetZipEntry = "xl/" & target
    End If
End Function

Private Function CellText(ByVal sheetXml As String, ByVal addr As String, ByVal stringsXml As String) As String
    Dim key As String, p As Long, a As Long, gt As Long, q As Long
    Dim tag As String, body As String, tAttr As String, v As String
    key = "r=""" & addr & """"
    p = InStr(1, sheetXml, key, vbTextCompare)
    If p = 0 Then Exit Function
    a = InStrRev(sheetXml, "<", p)
    If a = 0 Then Exit Function
    If LCase$(Mid$(sheetXml, a, 2)) <> "<c" Then Exit Function
    gt = InStr(p, sheetXml, ">")
    If gt = 0 Then Exit Function
    tag = Mid$(sheetXml, a, gt - a + 1)
    If Right$(tag, 2) = "/>" Then Exit Function
    q = InStr(gt, sheetXml, "</c>", vbTextCompare)
    If q = 0 Then Exit Function
    body = Mid$(sheetXml, gt + 1, q - gt - 1)
    tAttr = LCase$(AttrValue(tag, "t"))
    If tAttr = "inlinestr" Then
        CellText = InlineText(body)
        Exit Function
    End If
    v = ElementText(body, "v")
    If tAttr = "s" Then
        If Len(Trim$(v)) = 0 Then Exit Function
        CellText = SharedStringAt(stringsXml, CLng(Val(v)))
        Exit Function
    End If
    CellText = XmlUnescape(v)
End Function

Private Function ZipEntryText(ByVal zipPath As String, ByVal entry As String) As String
    Dim fso As Object, sh As Object, ts As Object
    Dim tmpDir As String, ps1 As String, outPath As String, cmd As String
    Dim rc As Long
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set sh = CreateObject("WScript.Shell")
    tmpDir = fso.GetSpecialFolder(2).Path
    ps1 = tmpDir & "\crate_read_zip_entry.ps1"
    outPath = tmpDir & "\crate_zip_entry.txt"
    On Error Resume Next
    If fso.FileExists(outPath) Then fso.DeleteFile outPath, True
    Err.Clear
    Set ts = fso.CreateTextFile(ps1, True)
    If ts Is Nothing Then
        CrateLog "WARN", "Could not write zip reader script"
        Err.Clear
        On Error GoTo 0
        Exit Function
    End If
    ts.WriteLine "param($ZipPath, $Entry, $OutPath)"
    ts.WriteLine "Add-Type -AssemblyName System.IO.Compression.FileSystem"
    ts.WriteLine "$zip = [System.IO.Compression.ZipFile]::OpenRead($ZipPath)"
    ts.WriteLine "try {"
    ts.WriteLine "  $item = $zip.GetEntry($Entry)"
    ts.WriteLine "  if ($null -eq $item) { exit 2 }"
    ts.WriteLine "  $dest = [System.IO.File]::Create($OutPath)"
    ts.WriteLine "  $src = $item.Open()"
    ts.WriteLine "  $src.CopyTo($dest)"
    ts.WriteLine "  $src.Close()"
    ts.WriteLine "  $dest.Close()"
    ts.WriteLine "} finally { $zip.Dispose() }"
    ts.Close
    cmd = "powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File """ & ps1 & """ """ & zipPath & """ """ & entry & """ """ & outPath & """"
    rc = sh.Run(cmd, 0, True)
    If rc <> 0 Or Not fso.FileExists(outPath) Then
        CrateLog "WARN", "Could not read " & entry & " from the workbook (powershell " & rc & ")"
        Err.Clear
        On Error GoTo 0
        Exit Function
    End If
    Set ts = fso.OpenTextFile(outPath, 1)
    ZipEntryText = ts.ReadAll
    ts.Close
    Err.Clear
    On Error GoTo 0
End Function

Private Sub ReadDrawingCells(ByVal root As String, ByRef templateSpec As String, ByRef exportFlag As String, ByRef readOk As Boolean)
    ' Rev AI: the macro runs inside Excel, so read the named cells directly (no save needed).
    Dim r As Range
    templateSpec = ""
    exportFlag = ""
    readOk = False
    On Error Resume Next
    Set r = Nothing
    Set r = ThisWorkbook.Names("DrawingTemplate").RefersToRange
    If Not r Is Nothing Then templateSpec = Trim$(CStr(r.Cells(1, 1).Text)): readOk = True
    Set r = Nothing
    Set r = ThisWorkbook.Names("DrawingExport").RefersToRange
    If Not r Is Nothing Then exportFlag = Trim$(CStr(r.Cells(1, 1).Text)): readOk = True
    Err.Clear
    On Error GoTo 0
    If Not readOk Then
        CrateLog "INFO", "Workbook has no Drawing template name"
        Exit Sub
    End If
    CrateLog "INFO", "Drawing template cell=" & templateSpec
    CrateLog "INFO", "Create drawing cell=" & exportFlag
End Sub

Private Function ReadSelectionSpec(ByVal root As String) As String
    Dim fso As Object, ts As Object, line As String, path As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    path = root & "\drawing_templates\drawing_template.txt"
    If Not fso.FileExists(path) Then Exit Function
    Set ts = fso.OpenTextFile(path, 1)
    Do While Not ts.AtEndOfStream
        line = Trim$(ts.ReadLine)
        If Len(line) > 0 Then
            If Left$(line, 1) <> "#" And Left$(line, 1) <> "'" Then
                ReadSelectionSpec = line
                ts.Close
                Exit Function
            End If
        End If
    Loop
    ts.Close
End Function

Private Function ResolveStoredPath(ByVal root As String, ByVal stored As String) As String
    Dim fso As Object, s As String, base As String, cand As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    s = Trim$(stored)
    If Len(s) >= 2 Then
        If Left$(s, 1) = """" And Right$(s, 1) = """" Then s = Mid$(s, 2, Len(s) - 2)
    End If
    s = Replace(s, "/", "\")
    If Len(s) = 0 Then Exit Function
    If IsFolderToken(s) Or IsBrowseToken(s) Then Exit Function
    base = fso.GetFileName(s)
    If IsAbsolutePath(s) Then
        If fso.FileExists(s) Then ResolveStoredPath = s: Exit Function
        cand = root & "\drawing_templates\" & base
        If fso.FileExists(cand) Then ResolveStoredPath = cand: Exit Function
        cand = root & "\" & base
        If fso.FileExists(cand) Then ResolveStoredPath = cand: Exit Function
        Exit Function
    End If
    cand = root & "\" & s
    If fso.FileExists(cand) Then ResolveStoredPath = cand: Exit Function
    cand = root & "\drawing_templates\" & s
    If fso.FileExists(cand) Then ResolveStoredPath = cand: Exit Function
    cand = root & "\drawing_templates\" & base
    If fso.FileExists(cand) Then ResolveStoredPath = cand: Exit Function
End Function

Private Function RelativeToProject(ByVal root As String, ByVal absPath As String) As String
    Dim a As String, r As String
    a = Replace(absPath, "/", "\")
    r = Replace(root, "/", "\")
    If Right$(r, 1) = "\" Then r = Left$(r, Len(r) - 1)
    If Len(a) > Len(r) + 1 Then
        If StrComp(Left$(a, Len(r)), r, vbTextCompare) = 0 Then
            If Mid$(a, Len(r) + 1, 1) = "\" Then
                RelativeToProject = Mid$(a, Len(r) + 2)
                Exit Function
            End If
        End If
    End If
    RelativeToProject = a
End Function

Private Sub ListTemplates(ByVal root As String, ByRef count As Long, ByRef onlyName As String, ByRef listing As String)
    Dim fso As Object, folder As Object, file As Object
    Dim names() As String, n As Long, i As Long, j As Long, tmp As String
    count = 0
    onlyName = ""
    listing = ""
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(root & "\drawing_templates") Then Exit Sub
    Set folder = fso.GetFolder(root & "\drawing_templates")
    n = 0
    For Each file In folder.Files
        If IsTemplateFile(file.Name) Then
            n = n + 1
            ReDim Preserve names(1 To n)
            names(n) = file.Name
        End If
    Next file
    For i = 1 To n - 1
        For j = i + 1 To n
            If StrComp(names(i), names(j), vbTextCompare) > 0 Then
                tmp = names(i)
                names(i) = names(j)
                names(j) = tmp
            End If
        Next j
    Next i
    count = n
    If n = 1 Then onlyName = names(1)
    For i = 1 To n
        If Len(listing) > 0 Then listing = listing & ", "
        listing = listing & names(i)
    Next i
End Sub

Private Sub DecideDrawing(ByVal root As String, ByVal exportFlag As String, ByVal cellSpec As String, ByVal fileSpec As String, _
    ByRef action As String, ByRef templatePath As String, ByRef source As String, ByRef reason As String)
    Dim found As String, n As Long, onlyName As String, listing As String, warn As String
    action = "skip"
    templatePath = ""
    source = ""
    reason = ""
    If IsDrawingOff(exportFlag) Then
        reason = "Create drawing is No. The part export still stands."
        Exit Sub
    End If
    If IsBrowseToken(cellSpec) Then
        action = "browse"
        source = "cell"
        reason = "Drawing template is (browse)."
        Exit Sub
    End If
    If Not IsFolderToken(cellSpec) Then
        found = ResolveStoredPath(root, cellSpec)
        source = "cell"
        If Len(found) > 0 Then
            action = "draw"
            templatePath = found
            reason = "Using the Drawing template cell."
        Else
            reason = "Drawing template was not found: " & cellSpec & ". The part export still stands."
        End If
        Exit Sub
    End If
    warn = ""
    If Len(fileSpec) > 0 Then
        found = ResolveStoredPath(root, fileSpec)
        If Len(found) > 0 Then
            action = "draw"
            templatePath = found
            source = "file"
            reason = "Using drawing_templates\drawing_template.txt."
            Exit Sub
        End If
        warn = "drawing_template.txt points at a missing file (" & fileSpec & "). "
    End If
    ListTemplates root, n, onlyName, listing
    If n = 1 Then
        action = "draw"
        templatePath = root & "\drawing_templates\" & onlyName
        source = "folder"
        reason = warn & "Using the only template in drawing_templates\ (" & onlyName & ")."
        Exit Sub
    End If
    If n = 0 Then
        reason = warn & "No drawing template is set. Copy a .drwdot or .slddrt into drawing_templates\, type a path in the Drawing template cell and save, or choose (browse)."
        Exit Sub
    End If
    reason = warn & "drawing_templates\ has more than one template (" & listing & "). Type a file name in the Drawing template cell and save, or choose (browse)."
End Sub

Private Sub StoreDrawingTemplateChoice(ByVal root As String, ByVal absPath As String)
    Dim fso As Object, ts As Object, folder As String, rel As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    folder = root & "\drawing_templates"
    If Not fso.FolderExists(folder) Then fso.CreateFolder folder
    rel = RelativeToProject(root, absPath)
    Set ts = fso.CreateTextFile(folder & "\drawing_template.txt", True)
    ts.WriteLine "# Crate Designer drawing template. One path. Lines starting with # are ignored."
    ts.WriteLine "# Relative to the project folder when the file lives inside it."
    ts.WriteLine rel
    ts.Close
    CrateLog "INFO", "Stored drawing template " & rel
End Sub

Private Function BrowseDrawingTemplateList(ByVal root As String) As String
    Dim fso As Object, folder As Object, file As Object
    Dim names() As String, n As Long, i As Long
    Dim prompt As String, choice As String, folderPath As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    folderPath = root & "\drawing_templates"
    n = 0
    If fso.FolderExists(folderPath) Then
        Set folder = fso.GetFolder(folderPath)
        For Each file In folder.Files
            If IsTemplateFile(file.Name) Then
                n = n + 1
                ReDim Preserve names(1 To n)
                names(n) = file.Name
            End If
        Next file
    End If
    prompt = "Drawing template" & vbCrLf & vbCrLf
    If n = 0 Then
        prompt = prompt & "No .drwdot or .slddrt files are in drawing_templates\." & vbCrLf
    Else
        prompt = prompt & "Templates in drawing_templates\:" & vbCrLf
        For i = 1 To n
            prompt = prompt & i & ". " & names(i) & vbCrLf
        Next i
    End If
    prompt = prompt & vbCrLf & "Type a number, a file name, or a full path. Cancel skips the drawing."
    choice = Trim$(InputBox(prompt, "Drawing template"))
    If Len(choice) = 0 Then Exit Function
    If IsNumeric(choice) Then
        i = CLng(Val(choice))
        If i >= 1 And i <= n Then
            BrowseDrawingTemplateList = folderPath & "\" & names(i)
            Exit Function
        End If
    End If
    If InStr(choice, "\") = 0 And InStr(choice, "/") = 0 Then
        BrowseDrawingTemplateList = folderPath & "\" & choice
    Else
        BrowseDrawingTemplateList = Replace(choice, "/", "\")
    End If
End Function

#If VBA7 Then
Private Function ComDlgPickTemplate(ByVal root As String, ByRef apiOk As Boolean) As String
    Dim ofn As OPENFILENAME
    Dim ret As Long, errN As Long, p As Long, picked As String
    apiOk = False
    ComDlgPickTemplate = ""
    On Error Resume Next
    ofn.lStructSize = Len(ofn)
    ofn.hwndOwner = 0
    ofn.lpstrFilter = "Drawing template (*.drwdot;*.slddrt)" & Chr$(0) & "*.drwdot;*.slddrt" & Chr$(0) & Chr$(0)
    ofn.nFilterIndex = 1
    ofn.lpstrFile = Space$(260) & Chr$(0)
    ofn.nMaxFile = 260
    ofn.lpstrFileTitle = Space$(260) & Chr$(0)
    ofn.nMaxFileTitle = 260
    ofn.lpstrInitialDir = root & "\drawing_templates"
    ofn.lpstrTitle = "Drawing template"
    ofn.flags = &H1800
    ret = GetOpenFileName(ofn)
    errN = CommDlgExtendedError()
    On Error GoTo 0
    If ret <> 0 Then
        apiOk = True
        picked = ofn.lpstrFile
        p = InStr(picked, Chr$(0))
        If p > 0 Then picked = Left$(picked, p - 1)
        ComDlgPickTemplate = Trim$(picked)
        Exit Function
    End If
    If errN = 0 Then
        apiOk = True
        CrateLog "INFO", "Drawing template browse cancelled"
    Else
        apiOk = False
        CrateLog "WARN", "GetOpenFileName extended error " & errN
    End If
End Function
#End If

Private Function BrowseDrawingTemplate(ByVal root As String) As String
    Dim picked As String, apiOk As Boolean
    apiOk = False
    picked = ""
    #If VBA7 Then
        picked = ComDlgPickTemplate(root, apiOk)
    #End If
    If apiOk Then
        BrowseDrawingTemplate = picked
    Else
        CrateLog "INFO", "File dialog unavailable; listing drawing_templates"
        BrowseDrawingTemplate = BrowseDrawingTemplateList(root)
    End If
End Function

Private Function FileExtLower(ByVal path As String) As String
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    FileExtLower = LCase$(fso.GetExtensionName(path))
End Function

Private Function DefaultDrawingTemplate() As String
    ' swUserPreferenceStringValue_e candidates. These are API ids, not install paths.
    ' swDefaultTemplateDrawing is 10 on current SolidWorks; 8 and 9 are the part and assembly slots.
    Dim ids As Variant, i As Long, s As String, fso As Object, id As Long
    ids = Array(10, 8, 9, 7, 11)
    Set fso = CreateObject("Scripting.FileSystemObject")
    On Error Resume Next
    For i = LBound(ids) To UBound(ids)
        id = CLng(ids(i))
        s = ""
        s = CStr(swApp.GetUserPreferenceStringValue(id) & "")
        If Len(s) > 0 Then
            If fso.FileExists(s) And LCase$(Right$(s, 7)) = ".drwdot" Then
                DefaultDrawingTemplate = s
                CrateLog "INFO", "Default drawing template preference id " & id & " = " & s
                Exit Function
            End If
        End If
    Next i
    On Error GoTo 0
    CrateLog "WARN", "No default .drwdot in SolidWorks user preferences (tried ids 10, 8, 9, 7, 11)"
End Function

Private Sub ApplySheetFormat(ByVal drw As Object, ByVal slddrt As String)
    Dim sheet As Object, ok As Boolean, errN As Long, nm As String
    On Error Resume Next
    Set sheet = drw.GetCurrentSheet
    If sheet Is Nothing Then
        CrateLog "WARN", "No current sheet; slddrt not applied"
        Exit Sub
    End If
    Err.Clear
    sheet.SetTemplateName slddrt
    errN = Err.Number
    CrateLog "INFO", "SetTemplateName Err=" & errN & " template=" & slddrt
    Err.Clear
    ok = False
    ok = sheet.ReloadTemplate(True)
    errN = Err.Number
    CrateLog "INFO", "ReloadTemplate=" & ok & " Err=" & errN
    If ok Then
        On Error GoTo 0
        Exit Sub
    End If
    nm = ""
    nm = CStr(sheet.GetName & "")
    Err.Clear
    ok = drw.SetupSheet4(nm, 0, 13, 1#, 1#, False, slddrt, 0#, 0#, "", True)
    errN = Err.Number
    CrateLog "INFO", "SetupSheet4 custom13=" & ok & " Err=" & errN
    If Not ok Then
        Err.Clear
        ok = drw.SetupSheet4(nm, 0, 12, 1#, 1#, False, slddrt, 0#, 0#, "", True)
        errN = Err.Number
        CrateLog "INFO", "SetupSheet4 custom12=" & ok & " Err=" & errN
    End If
    On Error GoTo 0
End Sub

Private Function TryNewDrawing(ByVal templatePath As String, ByRef how As String) As Object
    Dim drw As Object, errN As Long, ext As String, baseTpl As String
    how = ""
    ext = FileExtLower(templatePath)
    On Error Resume Next
    If ext = "drwdot" Then
        Err.Clear
        Set drw = swApp.NewDocument(templatePath, 0, 0#, 0#)
        errN = Err.Number
        how = "NewDocument-drwdot"
        CrateLog "INFO", "NewDocument success=" & (Not drw Is Nothing) & " Err=" & errN & " template=" & templatePath
        Set TryNewDrawing = drw
        On Error GoTo 0
        Exit Function
    End If
    baseTpl = DefaultDrawingTemplate()
    If Len(baseTpl) > 0 Then
        Err.Clear
        Set drw = swApp.NewDocument(baseTpl, 0, 0#, 0#)
        errN = Err.Number
        how = "NewDocument-default+slddrt"
        CrateLog "INFO", "NewDocument success=" & (Not drw Is Nothing) & " Err=" & errN & " template=" & baseTpl
        If Not drw Is Nothing Then ApplySheetFormat drw, templatePath
        Set TryNewDrawing = drw
        On Error GoTo 0
        Exit Function
    End If
    Err.Clear
    Set drw = swApp.NewDocument(templatePath, 0, 0#, 0#)
    errN = Err.Number
    how = "NewDocument-slddrt-direct"
    CrateLog "INFO", "NewDocument success=" & (Not drw Is Nothing) & " Err=" & errN & " template=" & templatePath
    Set TryNewDrawing = drw
    On Error GoTo 0
End Function

Private Function SheetSizeM(ByVal drw As Object, ByRef sheetW As Double, ByRef sheetH As Double) As Boolean
    Dim sheet As Object, props As Variant, errN As Long
    sheetW = 0
    sheetH = 0
    On Error Resume Next
    Set sheet = drw.GetCurrentSheet
    errN = Err.Number
    If Not sheet Is Nothing Then props = sheet.GetProperties
    If Err.Number <> 0 Then errN = Err.Number
    On Error GoTo 0
    If IsEmpty(props) Then
        CrateLog "WARN", "GetProperties failed Err=" & errN
        Exit Function
    End If
    If Not IsArray(props) Then Exit Function
    If UBound(props) < 6 Then Exit Function
    sheetW = CDbl(props(5))
    sheetH = CDbl(props(6))
    SheetSizeM = (sheetW > 0.01 And sheetH > 0.01)
    CrateLog "INFO", "GetProperties width=" & sheetW & " height=" & sheetH
End Function

Private Sub DrawingViewBoxes(ByVal sheetW As Double, ByVal sheetH As Double, _
    ByRef frontX As Double, ByRef frontY As Double, ByRef frontW As Double, ByRef frontH As Double, _
    ByRef isoX As Double, ByRef isoY As Double, ByRef isoW As Double, ByRef isoH As Double)
    Dim margin As Double, colW As Double, boxH As Double, rowH As Double, boxW As Double
    margin = DRAW_MARGIN_FRAC * MinD(sheetW, sheetH)
    If sheetW >= sheetH Then
        colW = (sheetW - 3# * margin) / 2#
        boxH = sheetH - 2# * margin
        frontW = colW
        frontH = boxH
        frontX = margin + colW / 2#
        frontY = margin + boxH / 2#
        isoW = colW
        isoH = boxH * DRAW_ISO_FRAC
        isoX = sheetW - margin - colW / 2#
        isoY = margin + boxH / 2#
    Else
        rowH = (sheetH - 3# * margin) / 2#
        boxW = sheetW - 2# * margin
        frontW = boxW
        frontH = rowH
        frontX = margin + boxW / 2#
        frontY = sheetH - margin - rowH / 2#
        isoW = boxW
        isoH = rowH * DRAW_ISO_FRAC
        isoX = margin + boxW / 2#
        isoY = margin + isoH / 2#
    End If
End Sub

Private Function FittedScale(ByVal currentScale As Double, ByVal outlineW As Double, ByVal outlineH As Double, _
    ByVal boxW As Double, ByVal boxH As Double) As Double
    Dim factor As Double
    FittedScale = 0
    If currentScale <= 0 Or outlineW <= 0 Or outlineH <= 0 Or boxW <= 0 Or boxH <= 0 Then Exit Function
    factor = boxW / outlineW
    If boxH / outlineH < factor Then factor = boxH / outlineH
    If factor > DRAW_FACTOR_MAX Then factor = DRAW_FACTOR_MAX
    If factor < DRAW_FACTOR_MIN Then factor = DRAW_FACTOR_MIN
    FittedScale = currentScale * factor
End Function

Private Function AddModelView(ByVal drw As Object, ByVal modelName As String, ByVal viewName As String, _
    ByVal x As Double, ByVal y As Double) As Object
    Dim v As Object, errN As Long, apiName As String
    apiName = "CreateDrawViewFromModelView3"
    On Error Resume Next
    Err.Clear
    Set v = drw.CreateDrawViewFromModelView3(modelName, viewName, x, y, 0#)
    errN = Err.Number
    If v Is Nothing Then
        apiName = "CreateDrawViewFromModelView2"
        Err.Clear
        Set v = drw.CreateDrawViewFromModelView2(modelName, viewName, x, y, 0#)
        errN = Err.Number
    End If
    If v Is Nothing Then
        apiName = "CreateDrawViewFromModelView"
        Err.Clear
        Set v = drw.CreateDrawViewFromModelView(modelName, viewName, x, y, 0#)
        errN = Err.Number
    End If
    On Error GoTo 0
    CrateLog "INFO", "View " & viewName & " " & apiName & " ok=" & (Not v Is Nothing) & " Err=" & errN
    Set AddModelView = v
End Function

Private Sub FitViewToBox(ByVal v As Object, ByVal boxW As Double, ByVal boxH As Double)
    Dim outline As Variant, curW As Double, curH As Double, curScale As Double
    Dim nextScale As Double, errN As Long
    If v Is Nothing Then Exit Sub
    On Error Resume Next
    v.UseSheetScale = False
    curScale = CDbl(v.ScaleDecimal)
    outline = v.GetOutline
    errN = Err.Number
    On Error GoTo 0
    If Not IsArray(outline) Or curScale <= 0 Then
        CrateLog "WARN", "View fit skipped Err=" & errN
        Exit Sub
    End If
    If UBound(outline) < 3 Then
        CrateLog "WARN", "View outline short"
        Exit Sub
    End If
    curW = CDbl(outline(2)) - CDbl(outline(0))
    curH = CDbl(outline(3)) - CDbl(outline(1))
    nextScale = FittedScale(curScale, curW, curH, boxW, boxH)
    If nextScale <= 0 Then
        CrateLog "WARN", "View fit scale not computed"
        Exit Sub
    End If
    On Error Resume Next
    Err.Clear
    v.ScaleDecimal = nextScale
    errN = Err.Number
    On Error GoTo 0
    CrateLog "INFO", "View scale " & curScale & " -> " & nextScale & " Err=" & errN & " outline " & curW & " x " & curH
End Sub

Private Function DrawingPathForPart(ByVal partPath As String) As String
    If LCase$(Right$(partPath, 7)) = ".sldprt" Then
        DrawingPathForPart = Left$(partPath, Len(partPath) - 7) & ".SLDDRW"
    Else
        DrawingPathForPart = partPath & ".SLDDRW"
    End If
End Function

Private Function FirstOrthoView(ByVal drw As Object, ByVal modelName As String, ByVal x As Double, ByVal y As Double) As Object
    Dim names As Variant, i As Long, v As Object
    names = Array("*Front", "*Top", "*Right")
    For i = LBound(names) To UBound(names)
        Set v = AddModelView(drw, modelName, CStr(names(i)), x, y)
        If Not v Is Nothing Then
            Set FirstOrthoView = v
            Exit Function
        End If
    Next i
End Function

Private Sub CreateCrateDrawing(ByVal root As String, ByVal partPath As String, ByVal Part As Object)
    Dim fso As Object
    Dim cellSpec As String, fileSpec As String, exportFlag As String
    Dim readOk As Boolean
    Dim action As String, templatePath As String, reason As String, source As String
    Dim picked As String, ext As String
    Dim drw As Object, how As String
    Dim modelName As String, drawPath As String
    Dim sheetW As Double, sheetH As Double, haveSheet As Boolean
    Dim frontX As Double, frontY As Double, frontW As Double, frontH As Double
    Dim isoX As Double, isoY As Double, isoW As Double, isoH As Double
    Dim front As Object, iso As Object
    Dim nViews As Long, savedOk As Boolean, errors As Long, warnings As Long
    Dim ok As Boolean, errN As Long

    On Error GoTo DrawFail
    gDrawMsg = ""
    Set fso = CreateObject("Scripting.FileSystemObject")
    ReadDrawingCells root, cellSpec, exportFlag, readOk
    fileSpec = ReadSelectionSpec(root)
    DecideDrawing root, exportFlag, cellSpec, fileSpec, action, templatePath, source, reason
    CrateLog "INFO", "Drawing export flag=" & exportFlag & " readOk=" & readOk
    CrateLog "INFO", "Drawing template cell=" & cellSpec
    CrateLog "INFO", "Drawing template file=" & fileSpec
    CrateLog "INFO", "Drawing decision=" & action & " source=" & source & " " & reason
    If action = "skip" Then
        gDrawMsg = "Drawing skipped: " & reason
        CrateLog "WARN", gDrawMsg
        Exit Sub
    End If
    If action = "browse" Then
        picked = BrowseDrawingTemplate(root)
        If Len(picked) = 0 Then
            gDrawMsg = "Drawing skipped: no template was chosen. The part was saved."
            CrateLog "WARN", gDrawMsg
            Exit Sub
        End If
        If Not fso.FileExists(picked) Then
            gDrawMsg = "Drawing skipped: template not found: " & picked & ". The part was saved."
            CrateLog "ERROR", gDrawMsg
            Exit Sub
        End If
        templatePath = picked
        StoreDrawingTemplateChoice root, templatePath
        CrateLog "INFO", "Set Drawing template back to (use folder) and save to reuse this file without another dialog."
    End If

    CrateLog "INFO", "Drawing template: " & templatePath
    ext = FileExtLower(templatePath)
    If ext <> "drwdot" And ext <> "slddrt" Then
        gDrawMsg = "Drawing skipped: template must be .drwdot or .slddrt (" & templatePath & "). The part was saved."
        CrateLog "ERROR", gDrawMsg
        Exit Sub
    End If
    If Not fso.FileExists(templatePath) Then
        gDrawMsg = "Drawing skipped: template not found: " & templatePath & ". The part was saved."
        CrateLog "ERROR", gDrawMsg
        Exit Sub
    End If

    how = ""
    Set drw = TryNewDrawing(templatePath, how)
    If drw Is Nothing Then
        gDrawMsg = "Drawing skipped: NewDocument failed. The part was saved. Template: " & templatePath
        CrateLog "ERROR", "NewDocument failed template=" & templatePath
        Exit Sub
    End If
    CrateLog "INFO", "NewDocument success=True how=" & how

    modelName = partPath
    On Error Resume Next
    If Not Part Is Nothing Then
        If Len(CStr(Part.GetPathName & "")) > 0 Then modelName = CStr(Part.GetPathName)
    End If
    On Error GoTo DrawFail
    CrateLog "INFO", "Drawing model=" & modelName

    haveSheet = SheetSizeM(drw, sheetW, sheetH)
    If Not haveSheet Then
        sheetW = DRAW_SHEET_W_FALLBACK
        sheetH = DRAW_SHEET_H_FALLBACK
        CrateLog "WARN", "Sheet size unknown; placing views on 17 x 11 in"
    End If
    DrawingViewBoxes sheetW, sheetH, frontX, frontY, frontW, frontH, isoX, isoY, isoW, isoH
    Set front = FirstOrthoView(drw, modelName, frontX, frontY)
    FitViewToBox front, frontW, frontH
    Set iso = AddModelView(drw, modelName, "*Isometric", isoX, isoY)
    FitViewToBox iso, isoW, isoH
    nViews = 0
    If Not front Is Nothing Then nViews = nViews + 1
    If Not iso Is Nothing Then nViews = nViews + 1
    CrateLog "INFO", "Views created=" & nViews
    If nViews = 0 Then
        On Error Resume Next
        Err.Clear
        ok = False
        ok = drw.InsertModelInPredefinedView(modelName)
        errN = Err.Number
        On Error GoTo DrawFail
        CrateLog "INFO", "InsertModelInPredefinedView=" & ok & " Err=" & errN
    End If

    drawPath = DrawingPathForPart(partPath)
    savedOk = False
    errors = 0
    warnings = 0
    On Error Resume Next
    drw.ForceRebuild3 False
    Err.Clear
    savedOk = drw.SaveAs4(drawPath, 0, 1, errors, warnings)
    errN = Err.Number
    On Error GoTo DrawFail
    CrateLog "INFO", "Drawing SaveAs4=" & savedOk & " Err=" & errN & " errors=" & errors & " warnings=" & warnings & " path=" & drawPath
    If fso.FileExists(drawPath) Then
        CrateLog "INFO", "Drawing exists=True FileLen=" & fso.GetFile(drawPath).Size
        If nViews > 0 Then
            gDrawMsg = "Drawing saved " & drawPath & " (" & nViews & " views). Template: " & templatePath
        Else
            gDrawMsg = "Drawing saved " & drawPath & " but no views were created. See the log. Template: " & templatePath
        End If
    Else
        gDrawMsg = "Drawing was created but did not save: " & drawPath
        CrateLog "ERROR", "Drawing exists=False"
    End If
    Exit Sub
DrawFail:
    errN = Err.Number
    gDrawMsg = "Drawing skipped: unexpected error " & errN & ". The part was saved."
    CrateLog "ERROR", "Drawing failed Err=" & errN & " " & Err.Description
    Err.Clear
End Sub

Private Sub ExportCrateWeldment()
    Dim Part As Object
    Dim fso As Object, ts As Object
    Dim csvPath As String, textLine As String, cols As Variant
    Dim dict As Object, k As Variant, item As Variant
    Dim profFile As String, outPath As String, root As String, grp As String, key As String
    Dim feat As Object, sketchFeat As Object, weldFeat As Object, nameIdx As Object
    Dim q(0 To 5) As Double
    Dim errors As Long, warnings As Long
    Dim sketchName As String, actual As String
    Dim faceW As Double, thickH As Double, axis As String, isPanel As Boolean
    Dim weldOk As Long, boxOk As Long, boxFail As Long, panelOk As Long
    Dim usedFallback As Boolean
    Dim msg As String, foldTxt As String, cutTxt As String
    Dim grpCount As Object, runAx As String, ta As Long, ra As Long, i As Long, f As Long, nBodies As Long
    Dim p1(0 To 2) As Double, p2(0 To 2) As Double, bbLo(0 To 2) As Double, bbHi(0 To 2) As Double
    Dim lo As Double, hi As Double, half As Double, sx As Double, sy As Double, sz As Double, groups As String
    Dim midX As Double, midY As Double
    Dim structFeats As Collection, folderFeats(1 To 5) As Collection, folderOk(1 To 5) As Boolean
    Dim structFolderOk As Boolean
    Dim built As Long, nFeat As Long, savedOk As Boolean

    Set swApp = SwwApp()
    root = DesignerRoot()
    If Len(root) = 0 Then Exit Sub
    gLogPath = root & "\Exports\crate_designer_log.txt"
    gExtrudeUsed = 0
    gFirstFail = ""
    gApiTrace = ""
    gDrawMsg = ""
    StartCrateLog
    LoadProfileMap root

    Set fso = CreateObject("Scripting.FileSystemObject")
    csvPath = root & "\Exports\sw_placement.csv"
    If Not fso.FileExists(csvPath) Then
        CrateLog "ERROR", "Missing " & csvPath
        MsgBox "Missing " & csvPath & vbCrLf & "Run Generate / Export in Excel first.", vbExclamation
        Exit Sub
    End If

    ' CSV: MemberID,Group,ProfileKey,QtyInstance,X1,Y1,Z1,X2,Y2,Z2,Length,Description,FaceIn,ThickIn,ThickAxis,SpliceID
    Set dict = CreateObject("Scripting.Dictionary")
    Set grpCount = CreateObject("Scripting.Dictionary")
    gN = 0
    ReDim gMem(1 To 64)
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
        gN = gN + 1
        If gN > UBound(gMem) Then ReDim Preserve gMem(1 To 2 * gN)
        gMem(gN).id = Trim$(cols(0))
        gMem(gN).isNotch = (grp = "notch")
        gMem(gN).notchTarget = ""
        If gMem(gN).isNotch And UBound(cols) >= 15 Then gMem(gN).notchTarget = Trim$(cols(15))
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

    If gN = 0 Then
        CrateLog "ERROR", "No members in CSV"
        MsgBox "No members in CSV", vbExclamation
        Exit Sub
    End If
    CrateLog "INFO", "CSV rows=" & gN & " bodies=" & nBodies

    Set gUsed = CreateObject("Scripting.Dictionary")
    gUsed.CompareMode = vbTextCompare
    gDupFixed = 0: gRenameFail = 0: gPropFail = 0
    gNotchCuts = 0: gNotchFail = 0
    midX = (bbLo(0) + bbHi(0)) / 2#
    midY = (bbLo(1) + bbHi(1)) / 2#
    NameMembers midX, midY

    Set Part = swApp.NewPart
    If Part Is Nothing Then
        CrateLog "ERROR", "NewPart returned Nothing"
        MsgBox "SolidWorks did not create a new part.", vbExclamation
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
    On Error GoTo 0

    ' Structural Members, only for a profile that has a file in sw_profiles\: one feature per profile + run
    ' axis + thickness axis group, named "<profile> members <run>-run", all of them (with their 3D sketches)
    ' in one "Structural members" folder. UNTESTED: no profile files exist on the test PC.
    Set structFeats = New Collection
    For Each k In dict.keys
        profFile = ""
        If k <> "|panel|" And InStr(CStr(k), "|D|") = 0 Then profFile = ProfileFile(root, Split(CStr(k), "|")(0))

        If Len(profFile) > 0 Then
            Part.Insert3DSketch2 True
            For Each item In dict(k)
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
            Set feat = Part.FeatureManager.InsertStructuralWeldment5(profFile, 1, True, Nothing, Nothing, Nothing, Nothing)
            If feat Is Nothing Then Set feat = Part.FeatureManager.InsertStructuralWeldment4(profFile, 1, True, Nothing)
            If feat Is Nothing Then Set feat = Part.FeatureManager.InsertStructuralWeldment3(profFile, 1, True)
            On Error GoTo 0

            If Not sketchFeat Is Nothing Then structFeats.Add sketchFeat
            If Not feat Is Nothing Then
                weldOk = weldOk + 1
                i = CLng(dict(k).Item(1))
                RenameFeat feat, UniqueName(gMem(i).prof & " members " & gMem(i).runAx & "-run")
                structFeats.Add feat
                For Each item In dict(k)
                    gMem(CLng(item)).built = BUILT_STRUCT
                Next item
            Else
                usedFallback = True
            End If
        ElseIf k <> "|panel|" Then
            usedFallback = True
        End If
    Next k

    ' Solid boxes in folder order (CSV order inside a folder), so each folder's features are consecutive.
    For f = 1 To 5
        Set folderFeats(f) = New Collection
        For i = 1 To gN
            If gMem(i).isNotch Then GoTo NextBox
            If gMem(i).fold = f And gMem(i).built = BUILT_NONE Then
                MappedEnds i, q
                Set feat = AddMemberBox(Part, gMem(i).isPanel, q(0), q(1), q(2), q(3), q(4), q(5), _
                                        gMem(i).faceW, gMem(i).thickH, MapAxis(gMem(i).thickAx), _
                                        IIf(gMem(i).isPanel, "", gMem(i).id))
                If feat Is Nothing Then
                    boxFail = boxFail + 1
                    If Len(gFirstFail) = 0 Then gFirstFail = gMem(i).id & " " & gApiTrace
                    CrateLog "ERROR", "MemberBody Fail: " & gApiTrace & " (" & gMem(i).id & ")"
                    CrateLog "ERROR", "Member " & gMem(i).id & " FAILED (" & gMem(i).prof & ", " & gMem(i).grp & ")"
                Else
                    gMem(i).built = BUILT_BOX
                    If gMem(i).isPanel Then panelOk = panelOk + 1 Else boxOk = boxOk + 1
                    If Left$(gBoxApi, 16) = "FeatureExtrusion" Then gExtrudeUsed = gExtrudeUsed + 1
                    If Len(gApiTrace) > 0 Or Left$(gBoxApi, 16) = "FeatureExtrusion" Then
                        CrateLog "INFO", "Member " & gMem(i).id & " built " & gBoxApi & _
                            IIf(Len(gApiTrace) > 0, " after " & gApiTrace, "") & _
                            " (" & gMem(i).prof & ", " & gMem(i).grp & ")"
                    End If
                    actual = RenameFeat(feat, gMem(i).nm)
                    If Len(actual) > 0 Then nameIdx(actual) = i
                    folderFeats(f).Add feat
                End If
            End If
NextBox:
        Next i
    Next f

    For i = 1 To gN
        If gMem(i).isNotch Then
            For f = 1 To gN
                If Not gMem(f).isNotch And gMem(f).id = gMem(i).notchTarget And gMem(f).built <> BUILT_NONE Then GoTo OrphanOk
            Next f
            gNotchFail = gNotchFail + 1
OrphanOk:
        End If
    Next i

    If structFeats.Count > 0 Then structFolderOk = MakeFolder(Part, structFeats, "Structural members")
    For f = 1 To 5
        If folderFeats(f).Count > 0 Then folderOk(f) = MakeFolder(Part, folderFeats(f), FolderName(f))
    Next f
    Part.ForceRebuild3 True

    cutTxt = FinishCutList(Part, nameIdx, weldOk)
    Part.ForceRebuild3 True
    outPath = root & "\Exports\Crate_Weldment_" & Format(Now, "yyyymmdd_hhnnss") & ".SLDPRT"
    savedOk = False
    On Error Resume Next
    savedOk = Part.SaveAs4(outPath, 0, 1, errors, warnings)
    On Error GoTo 0
    CrateLog "INFO", "Save path: " & outPath
    CrateLog "INFO", "SaveAs4=" & savedOk & " errors=" & errors & " warnings=" & warnings
    If fso.FileExists(outPath) Then
        CrateLog "INFO", "exists=True FileLen=" & fso.GetFile(outPath).Size
    Else
        CrateLog "ERROR", "exists=False"
    End If
    nFeat = 0
    On Error Resume Next
    nFeat = Part.GetFeatureCount
    On Error GoTo 0
    CrateLog "INFO", "ActiveDoc title=" & Part.GetTitle & " features=" & nFeat
    built = nBodies - boxFail
    CrateLog "INFO", "Expected=" & nBodies & " Built=" & built & " boxFail=" & boxFail & _
             " notchFail=" & gNotchFail & " weldOk=" & weldOk & " boxOk=" & boxOk & _
             " panelOk=" & panelOk & " extrudeOk=" & gExtrudeUsed
    If boxFail > 0 Then
        CrateLog "WARN", "Build PARTIAL: Built " & built & " of " & nBodies & _
                 " members, boxFail=" & boxFail & ", notchFail=" & gNotchFail
    Else
        CrateLog "INFO", "Build OK: Built " & built & " of " & nBodies & " members"
    End If

    For Each k In grpCount.keys
        groups = groups & IIf(Len(groups) > 0, ", ", "") & k & " " & grpCount(k)
    Next k
    sx = bbHi(0) - bbLo(0): sy = bbHi(1) - bbLo(1): sz = bbHi(2) - bbLo(2)
    MapPoint sx, sy, sz

    foldTxt = "Folders: "
    For f = 1 To 5
        If f < 5 Or folderFeats(5).Count > 0 Then
            foldTxt = foldTxt & IIf(f > 1, ", ", "") & FolderName(f) & " " & folderFeats(f).Count
            If folderFeats(f).Count > 0 And Not folderOk(f) Then foldTxt = foldTxt & " (folder FAILED)"
        End If
    Next f
    If structFeats.Count > 0 Then
        foldTxt = foldTxt & ", Structural members " & weldOk & IIf(structFolderOk, "", " (folder FAILED)")
    End If

    gDrawMsg = ""
    If fso.FileExists(outPath) Then
        On Error Resume Next
        Err.Clear
        CreateCrateDrawing root, outPath, Part
        If Err.Number <> 0 Then
            If Len(gDrawMsg) = 0 Then gDrawMsg = "Drawing skipped: Err " & Err.Number & ". The part was saved."
            CrateLog "ERROR", "Drawing caller Err=" & Err.Number & " " & Err.Description
            Err.Clear
        End If
        On Error GoTo 0
    Else
        gDrawMsg = "Drawing skipped: the part file was not saved."
        CrateLog "WARN", gDrawMsg
    End If

    msg = ""
    If boxFail > 0 Then
        msg = "PARTIAL: Built " & built & " of " & nBodies & " members, boxFail=" & boxFail & _
              ", notchFail=" & gNotchFail & vbCrLf & vbCrLf
    End If
    msg = msg & "Saved " & outPath & vbCrLf & vbCrLf & _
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
    If gExtrudeUsed > 0 Then
        msg = msg & vbCrLf & "Boss-extrude fallback (modeler body was Nothing): " & gExtrudeUsed
    End If
    If Len(gFirstFail) > 0 Then msg = msg & vbCrLf & vbCrLf & "First member-body failure: " & gFirstFail
    If Len(gDrawMsg) > 0 Then msg = msg & vbCrLf & vbCrLf & gDrawMsg
    msg = msg & vbCrLf & vbCrLf & "Log: " & gLogPath & vbCrLf & "Run OpenCrateLog to read the last lines."
    ShowReport msg
End Sub
