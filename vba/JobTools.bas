Option Explicit

' Job header (Designer AD1:AH7), print traveler, and job save/load (Jobs\<job>.json).

Private Const JOB_FORMAT As String = "crate-designer-job"
Private gLastBomLines As Long
Public gJobLoadWarn As String

Public Function LastJobLoadWarn() As String
    LastJobLoadWarn = gJobLoadWarn
End Function

Private Function DesignerWs() As Worksheet
    Set DesignerWs = ThisWorkbook.Worksheets("Designer Calculator")
End Function

Private Function NameText(ByVal nm As String) As String
    On Error Resume Next
    NameText = Trim$(CStr(ThisWorkbook.Names(nm).RefersToRange.Text & ""))
End Function

' JSON key, Designer cell, kind ("s" text, "n" number, "d" date)
Private Function JobFieldSpec() As Variant
    JobFieldSpec = Array( _
        Array("job_no", "AE2", "s"), Array("customer", "AE3", "s"), Array("product", "AE4", "s"), _
        Array("date", "AE5", "d"), Array("designed_by", "AE6", "s"), Array("product_weight_lb", "AE7", "s"), _
        Array("product_length_in", "K2", "n"), Array("product_width_in", "M2", "n"), _
        Array("product_height_in", "K3", "n"), Array("air_gap_in", "M3", "n"), _
        Array("wall_material", "N4", "s"), Array("lid_material", "N5", "s"), _
        Array("kerf_in", "D3", "n"), Array("import_units", "G3", "s"), _
        Array("allow_lay_down", "M10", "s"), _
        Array("top_gap_in", "K11", "n"), Array("bottom_cushion_gap_in", "M11", "n"), _
        Array("skid_build", "AH35", "s"), Array("diagonal_bracing", "AH47", "s"), Array("stackable_lid", "AH48", "s"), _
        Array("opt_skid", "AF64", "s"), Array("opt_str_prof", "AF66", "s"), _
        Array("opt_str_orient", "AF68", "s"), Array("opt_deck", "AF70", "s"), _
        Array("opt_wall_frame", "AF74", "s"), Array("opt_lid_cleat", "AF78", "s"), _
        Array("opt_fork_entry", "AF80", "s"), Array("opt_runners", "AF82", "s"))
End Function

Private Function PrintEsc(ByVal s As String) As String
    PrintEsc = Replace(s, "&", "&&")
End Function

' Page headers on every traveler sheet carry the job header (also refreshed by Workbook_BeforePrint).
Public Sub UpdatePrintHeaders()
    Dim nm As Variant, ps As Object, lh As String, ch As String, rh As String, wt As String
    lh = "&B" & PrintEsc("Job " & NameText("JobNo")) & "&B"
    If Len(NameText("JobCustomer")) > 0 Then lh = lh & "  " & PrintEsc(NameText("JobCustomer"))
    ch = PrintEsc(NameText("JobProduct"))
    wt = NameText("JobWeight")
    rh = PrintEsc(NameText("JobDate")) & IIf(Len(NameText("JobDesigner")) > 0, "  by " & PrintEsc(NameText("JobDesigner")), "") & _
         IIf(Len(wt) > 0, "  |  " & PrintEsc(wt), "")
    If LayoutRevAtLeastZ() And UCase$(Trim$(ShopText("DoNotStack"))) = "YES" Then
        rh = rh & "  |  DO NOT STACK"
    End If
    ' No PrintCommunication batching: one failing property there discards the whole batch.
    On Error Resume Next
    For Each nm In Array("Designer Calculator", "Cut List", "Purchase Summary", "Layout")
        Set ps = ThisWorkbook.Worksheets(CStr(nm)).PageSetup
        If ps.LeftHeader <> lh Then ps.LeftHeader = lh
        If ps.CenterHeader <> ch Then ps.CenterHeader = ch
        If ps.RightHeader <> rh Then ps.RightHeader = rh
        If ps.LeftFooter <> "&A" Then ps.LeftFooter = "&A"
        If ps.RightFooter <> "Page &P of &N" Then ps.RightFooter = "Page &P of &N"
    Next nm
    On Error GoTo 0
End Sub

Private Sub FitWide(ByVal ws As Worksheet, ByVal area As String, ByVal titleRows As String, ByVal landscape As Boolean)
    On Error Resume Next
    With ws.PageSetup
        .PrintArea = area
        .PrintTitleRows = titleRows
        .Orientation = IIf(landscape, 2, 1)
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .CenterHorizontally = True
    End With
    On Error GoTo 0
End Sub

' Bottom-right cell (row, column) covered by shapes whose name starts with prefix ("" = all shapes).
Private Sub ShapesExtent(ByVal ws As Worksheet, ByVal prefix As String, ByRef lastRow As Long, ByRef lastCol As Long)
    Dim shp As Shape
    On Error Resume Next
    For Each shp In ws.Shapes
        If Len(prefix) = 0 Or Left$(shp.Name, Len(prefix)) = prefix Then
            If shp.BottomRightCell.row > lastRow Then lastRow = shp.BottomRightCell.row
            If shp.BottomRightCell.Column > lastCol Then lastCol = shp.BottomRightCell.Column
        End If
    Next shp
    On Error GoTo 0
End Sub

Public Function TravelerSheetNames() As String
    TravelerSheetNames = "Designer Calculator|Cut List|Purchase Summary|Layout"
End Function

' Designer page = inputs, BOMs, job header block (AD:AH) and panel nest map / diagrams (AJ:AN).
Public Sub SetupTravelerPrint()
    Dim cl As Worksheet, lay As Worksheet, lastRow As Long, lastCol As Long
    Set cl = ThisWorkbook.Worksheets("Cut List")
    lastRow = Application.Max(6, cl.Cells(cl.Rows.Count, 1).End(xlUp).row, cl.Cells(cl.Rows.Count, 10).End(xlUp).row)
    FitWide cl, "$A$1:$S$" & lastRow, "$1:$5", True
    If LayoutRevAtLeastAA() Then
        lastRow = 103: lastCol = 40
    Else
        lastRow = 81: lastCol = 40
        ShapesExtent DesignerWs(), "NestDiag", lastRow, lastCol
    End If
    FitWide DesignerWs(), "$A$1:$AN$" & lastRow, "", True
    FitWide ThisWorkbook.Worksheets("Purchase Summary"), "$A$1:$K$36", "$1:$2", False
    Set lay = ThisWorkbook.Worksheets("Layout")
    lastRow = 16: lastCol = 8
    ShapesExtent lay, "", lastRow, lastCol
    FitWide lay, "$A$1:" & lay.Cells(lastRow + 1, lastCol + 1).Address, "", True
    UpdatePrintHeaders
End Sub

Public Sub PrintTraveler()
    SetupTravelerPrint
    On Error Resume Next
    ThisWorkbook.Worksheets(Split(TravelerSheetNames(), "|")).PrintPreview
    DesignerWs().Select
    If Err.Number <> 0 Then MsgBox "Print preview failed: " & Err.Description, vbExclamation, "Print traveler"
    On Error GoTo 0
End Sub

' ---------------------------------------------------------------- save / load

Private Function JsonEsc(ByVal s As String) As String
    s = Replace(s, "\", "\\")
    s = Replace(s, """", "\""")
    s = Replace(s, vbCr, "\r")
    s = Replace(s, vbLf, "\n")
    s = Replace(s, vbTab, "\t")
    JsonEsc = s
End Function

Private Function JobsFolder() As String
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    JobsFolder = ThisWorkbook.path & "\Jobs"
    If Not fso.FolderExists(JobsFolder) Then fso.CreateFolder JobsFolder
End Function

Private Function SafeFileName(ByVal s As String) As String
    Dim bad As Variant, b As Variant
    bad = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    For Each b In bad
        s = Replace(s, CStr(b), "_")
    Next b
    SafeFileName = Trim$(s)
End Function

Public Function JobToJson() As String
    Dim ws As Worksheet, spec As Variant, f As Variant, v As Variant, out As String, sv As String
    Set ws = DesignerWs()
    spec = JobFieldSpec()
    out = "{" & vbCrLf & "  ""format"": """ & JOB_FORMAT & """," & vbCrLf & "  ""version"": 4," & vbCrLf & _
          "  ""saved"": """ & Format(Now, "yyyy-mm-dd hh:nn:ss") & """," & vbCrLf & "  ""fields"": {"
    For Each f In spec
        v = ws.Range(f(1)).Value
        If IsEmpty(v) Or CStr(v & "") = "" Then
            sv = "null"
        ElseIf f(2) = "n" And IsNumeric(v) Then
            sv = Trim$(Str$(CDbl(v)))
        ElseIf f(2) = "d" And IsDate(v) Then
            sv = """" & Format(CDate(v), "yyyy-mm-dd") & """"
        Else
            sv = """" & JsonEsc(CStr(v)) & """"
        End If
        out = out & vbCrLf & "    """ & f(0) & """: " & sv & ","
    Next f
    out = Left$(out, Len(out) - 1) & vbCrLf & "  }," & vbCrLf & BomJson(ws) & "," & vbCrLf & ShopJson() & vbCrLf & "}" & vbCrLf
    JobToJson = out
End Function

Private Function JsonVal(ByVal v As Variant, ByVal numeric As Boolean) As String
    If IsEmpty(v) Or CStr(v & "") = "" Then
        JsonVal = "null"
    ElseIf numeric And IsNumeric(v) And VarType(v) <> vbString Then
        JsonVal = Trim$(Str$(CDbl(v)))
    Else
        JsonVal = """" & JsonEsc(CStr(v)) & """"
    End If
End Function

' BOM as shown (generated, hand-edited or imported): L<row>_* lumber B:F, P<row>_* panels O:T.
Private Function BomLumberKeys() As Variant
    BomLumberKeys = Array(Array("desc", 2, False), Array("profile", 3, False), Array("cut_in", 4, True), _
                          Array("qty", 5, True), Array("notes", 6, False))
End Function

Private Function BomPanelKeys() As Variant
    BomPanelKeys = Array(Array("desc", 15, False), Array("material", 16, False), Array("w_in", 17, True), _
                         Array("h_in", 18, True), Array("qty", 19, True), Array("notes", 20, False))
End Function

Private Function BomJson(ByVal ws As Worksheet) As String
    Dim r As Long, k As Variant, out As String, src As String
    src = GetNameText("BomSource")
    If Len(src) = 0 Then src = "unknown"
    out = "  ""bom"": {" & vbCrLf & "    ""bom_source"": """ & JsonEsc(src) & """"
    For r = 13 To 42
        If Application.CountA(ws.Range(ws.Cells(r, 2), ws.Cells(r, 6))) > 0 Then
            For Each k In BomLumberKeys()
                out = out & "," & vbCrLf & "    ""L" & r & "_" & k(0) & """: " & JsonVal(ws.Cells(r, k(1)).Value, k(2))
            Next k
        End If
        If Application.CountA(ws.Range(ws.Cells(r, 15), ws.Cells(r, 20))) > 0 Then
            For Each k In BomPanelKeys()
                out = out & "," & vbCrLf & "    ""P" & r & "_" & k(0) & """: " & JsonVal(ws.Cells(r, k(1)).Value, k(2))
            Next k
        End If
    Next r
    BomJson = out & vbCrLf & "  }"
End Function

' Shop standards and house-style limits at save time, for the record only (they are shop-wide, so Load
' does not restore them; skid build, diagonals and stackable lid are job fields above).
Private Function ShopJson() As String
    Dim nm As Variant, out As String, c As Range
    out = "  ""shop_standards_at_save"": {"
    For Each nm In Split(SHOP_NAMES & "," & HOUSE_NAMES & "," & DESIGN_RULE_NAMES, ",")
        Set c = ShopCell(CStr(nm))
        If Not c Is Nothing Then out = out & vbCrLf & "    ""shop_" & nm & """: " & JsonVal(c.Value, True) & ","
    Next nm
    If Right$(out, 1) = "," Then out = Left$(out, Len(out) - 1)
    ShopJson = out & vbCrLf & "  }"
End Function

Private Sub RestoreDesignRulesFromJob(ByVal d As Object)
    Dim nm As Variant, c As Range, key As String
    If Not LayoutRevAtLeastZ() Then Exit Sub
    For Each nm In Split(DESIGN_RULE_NAMES, ",")
        key = "shop_" & nm
        If d.Exists(key) Then
            Set c = ShopCell(CStr(nm))
            If Not c Is Nothing Then
                If IsEmpty(d(key)) Then c.ClearContents Else c.Value = d(key)
            End If
        End If
    Next nm
End Sub

' Puts back the saved BOM (returns the number of lumber + panel lines restored, -1 = file has no BOM).
Private Function RestoreBom(ByVal ws As Worksheet, ByVal d As Object) As Long
    Dim r As Long, k As Variant, n As Long, hit As Boolean
    If Not d.Exists("bom_source") Then RestoreBom = -1: Exit Function
    ws.Range("B13:F42").ClearContents
    ws.Range("O13:T42").ClearContents
    For r = 13 To 42
        hit = False
        For Each k In BomLumberKeys()
            If d.Exists("L" & r & "_" & k(0)) Then
                If Not IsEmpty(d("L" & r & "_" & k(0))) Then ws.Cells(r, k(1)).Value = d("L" & r & "_" & k(0)): hit = True
            End If
        Next k
        If hit Then n = n + 1
        hit = False
        For Each k In BomPanelKeys()
            If d.Exists("P" & r & "_" & k(0)) Then
                If Not IsEmpty(d("P" & r & "_" & k(0))) Then ws.Cells(r, k(1)).Value = d("P" & r & "_" & k(0)): hit = True
            End If
        Next k
        If hit Then n = n + 1
    Next r
    SetBomSource CStr(d("bom_source"))
    RestoreBom = n
End Function

Private Function Utf8Encode(ByVal s As String) As Byte()
    Dim i As Long, n As Long, c As Long, u As Long, o As Long
    Dim out() As Byte
    n = Len(s)
    ReDim out(0 To n * 4 - 1)
    o = 0
    For i = 1 To n
        c = AscW(Mid$(s, i, 1))
        If c < 0 Then c = c + 65536
        If (c And &HFC00&) = &HD800& Then
            If i < n Then
                u = AscW(Mid$(s, i + 1, 1))
                If u < 0 Then u = u + 65536
                If (u And &HFC00&) = &HDC00& Then
                    c = &H10000 + ((c And &H3FF) * &H400) + (u And &H3FF)
                    i = i + 1
                End If
            End If
        End If
        If c < &H80 Then
            out(o) = CByte(c): o = o + 1
        ElseIf c < &H800 Then
            out(o) = CByte(&HC0 Or (c \ &H40)): o = o + 1
            out(o) = CByte(&H80 Or (c And &H3F)): o = o + 1
        ElseIf c < &H10000 Then
            out(o) = CByte(&HE0 Or (c \ &H1000)): o = o + 1
            out(o) = CByte(&H80 Or ((c \ &H40) And &H3F)): o = o + 1
            out(o) = CByte(&H80 Or (c And &H3F)): o = o + 1
        Else
            out(o) = CByte(&HF0 Or (c \ &H40000)): o = o + 1
            out(o) = CByte(&H80 Or ((c \ &H10000) And &H3F)): o = o + 1
            out(o) = CByte(&H80 Or ((c \ &H40) And &H3F)): o = o + 1
            out(o) = CByte(&H80 Or (c And &H3F)): o = o + 1
        End If
    Next i
    If o > 0 Then ReDim Preserve out(0 To o - 1) Else ReDim out(0 To 0)
    Utf8Encode = out
End Function

Private Function Utf8Decode(ByRef b() As Byte) As String
    Dim i As Long, n As Long, c As Long, b1 As Long, b2 As Long, b3 As Long, b4 As Long
    Dim out As String
    n = UBound(b) - LBound(b) + 1
    i = LBound(b)
    If n >= 3 And b(i) = &HEF And b(i + 1) = &HBB And b(i + 2) = &HBF Then i = i + 3
    Do While i <= UBound(b)
        b1 = b(i)
        If b1 < &H80 Then
            out = out & ChrW$(b1)
            i = i + 1
        ElseIf (b1 And &HE0) = &HC0 Then
            If i + 1 > UBound(b) Then Exit Do
            b2 = b(i + 1)
            c = ((b1 And &H1F) * &H40) Or (b2 And &H3F)
            out = out & ChrW$(c)
            i = i + 2
        ElseIf (b1 And &HF0) = &HE0 Then
            If i + 2 > UBound(b) Then Exit Do
            b2 = b(i + 1): b3 = b(i + 2)
            c = ((b1 And &HF) * &H1000) Or ((b2 And &H3F) * &H40) Or (b3 And &H3F)
            out = out & ChrW$(c)
            i = i + 3
        ElseIf (b1 And &HF8) = &HF0 Then
            If i + 3 > UBound(b) Then Exit Do
            b2 = b(i + 1): b3 = b(i + 2): b4 = b(i + 3)
            c = ((b1 And &H7) * &H40000) Or ((b2 And &H3F) * &H1000) Or ((b3 And &H3F) * &H40) Or (b4 And &H3F)
            If c >= &H10000 Then
                c = c - &H10000
                out = out & ChrW$(&HD800& Or (c \ &H400)) & ChrW$(&HDC00& Or (c And &H3FF))
            Else
                out = out & ChrW$(c)
            End If
            i = i + 4
        Else
            i = i + 1
        End If
    Loop
    Utf8Decode = out
End Function

Private Sub WriteBinary(ByVal path As String, ByRef data() As Byte)
    Dim fh As Integer, fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FileExists(path) Then fso.DeleteFile path, True
    fh = FreeFile
    Open path For Binary Access Write As #fh
    Put #fh, , data
    Close #fh
End Sub

Private Function ReadBinary(ByVal path As String) As Byte()
    Dim fh As Integer, n As Long, data() As Byte
    fh = FreeFile
    Open path For Binary Access Read As #fh
    n = LOF(fh)
    If n <= 0 Then
        Close #fh
        ReDim data(0 To 0)
        ReadBinary = data
        Exit Function
    End If
    ReDim data(0 To n - 1)
    Get #fh, , data
    Close #fh
    ReadBinary = data
End Function

Public Sub SaveJobToFile(ByVal path As String)
    WriteBinary path, Utf8Encode(JobToJson())
End Sub

Private Function ReadUtf8(ByVal path As String) As String
    ReadUtf8 = Utf8Decode(ReadBinary(path))
End Function

Public Sub SaveJob()
    Dim nm As String, path As String, fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    nm = SafeFileName(NameText("JobNo"))
    If Len(nm) = 0 Then nm = "job_" & Format(Now, "yyyymmdd_hhnnss")
    path = JobsFolder() & "\" & nm & ".json"
    If fso.FileExists(path) Then
        If MsgBox("Overwrite " & path & "?", vbOKCancel + vbQuestion, "Save job") <> vbOK Then Exit Sub
    End If
    SaveJobToFile path
    MsgBox "Saved job inputs and header to" & vbCrLf & path, vbInformation, "Save job"
End Sub

' Minimal JSON reader: collects "key": value pairs (strings, numbers, null) at any depth.
Private Function ParseJsonPairs(ByVal txt As String) As Object
    Dim d As Object, i As Long, n As Long, ch As String, tok As String, isStr As Boolean
    Dim lastKey As String, haveKey As Boolean, expectVal As Boolean
    Set d = CreateObject("Scripting.Dictionary")
    n = Len(txt): i = 1
    Do While i <= n
        ch = Mid$(txt, i, 1)
        If ch = """" Then
            tok = "": i = i + 1
            Do While i <= n
                ch = Mid$(txt, i, 1)
                If ch = "\" And i < n Then
                    i = i + 1
                    Select Case Mid$(txt, i, 1)
                        Case "n": tok = tok & vbLf
                        Case "r": tok = tok & vbCr
                        Case "t": tok = tok & vbTab
                        Case Else: tok = tok & Mid$(txt, i, 1)
                    End Select
                ElseIf ch = """" Then
                    Exit Do
                Else
                    tok = tok & ch
                End If
                i = i + 1
            Loop
            isStr = True
            GoTo GotToken
        ElseIf ch = ":" Then
            expectVal = haveKey
        ElseIf ch = "," Or ch = "{" Or ch = "}" Then
            haveKey = False: expectVal = False
        ElseIf ch Like "[-0-9.a-z]" Then
            tok = ""
            Do While i <= n
                ch = Mid$(txt, i, 1)
                If Not (ch Like "[-+0-9.eEa-z]") Then Exit Do
                tok = tok & ch
                i = i + 1
            Loop
            i = i - 1
            isStr = False
            GoTo GotToken
        End If
        i = i + 1
        GoTo NextCh
GotToken:
        If expectVal Then
            If isStr Then
                d(lastKey) = tok
            ElseIf tok = "null" Then
                d(lastKey) = Empty
            Else
                d(lastKey) = Val(tok)
            End If
            haveKey = False: expectVal = False
        ElseIf isStr Then
            lastKey = tok: haveKey = True
        End If
        i = i + 1
NextCh:
    Loop
    Set ParseJsonPairs = d
End Function

' Returns the number of fields applied.
Public Function LoadJobFromFile(ByVal path As String) As Long
    Dim txt As String, d As Object, ws As Worksheet
    Dim spec As Variant, f As Variant, v As Variant, n As Long, wasProt As Boolean, ev As Boolean
    txt = ReadUtf8(path)
    Set d = ParseJsonPairs(txt)
    gJobLoadWarn = ""
    If CStr(d("format") & "") <> JOB_FORMAT Then Err.Raise vbObjectError + 513, , path & " is not a crate designer job file"
    Set ws = DesignerWs()
    wasProt = ws.ProtectContents
    ws.Unprotect Password:=""
    ev = Application.EnableEvents
    Application.EnableEvents = False
    On Error GoTo Restore
    spec = JobFieldSpec()
    For Each f In spec
        If d.Exists(f(0)) Then
            v = d(f(0))
            If IsEmpty(v) Then
                ws.Range(f(1)).MergeArea.ClearContents
            ElseIf f(2) = "d" And Len(CStr(v)) = 10 Then
                ws.Range(f(1)).Value = DateSerial(Val(Left$(v, 4)), Val(Mid$(v, 6, 2)), Val(Right$(v, 2)))
            Else
                ws.Range(f(1)).Value = v
            End If
            n = n + 1
        ElseIf Left$(f(0), 4) = "opt_" Then
            ws.Range(f(1)).MergeArea.ClearContents
        End If
    Next f
    If Not d.Exists("opt_skid") And d.Exists("skid_build") Then
        v = SkidFromBuild(CStr(d("skid_build") & ""))
        If Len(CStr(v)) > 0 Then
            ws.Range("AF64").Value = v
        ElseIf Len(Trim$(CStr(d("skid_build") & ""))) > 0 Then
            gJobLoadWarn = "Skid build """ & CStr(d("skid_build")) & _
                """ is not recognised (expected 2-ply 2x6, 3-ply 2x6 or 4x6 flat): Skid (AF64) left blank so it defaults to 2x6 stacked flat x2"
            ApplyT10Message ws, "WARNING: " & gJobLoadWarn, RGB(254, 226, 226), RGB(153, 27, 27)
        End If
    End If
    ShowSkidBuildSuperseded ws
    If LayoutRevAtLeastAD() Then SyncChoicePanel ws
    RestoreDesignRulesFromJob d
    gLastBomLines = RestoreBom(ws, d)
    Application.EnableEvents = ev
    UpdatePalletModeUI ws
    MarkGeometryStale ws
    If gLastBomLines >= 0 Then
        Application.Calculate
        RefreshPanelNest
        If LayoutRevAtLeastAD() Then RefreshStockPlan
        MarkExportStale "job loaded with its saved " & GetNameText("BomSource") & " BOM"
    End If
    If wasProt Then ProtectDesignerSheet ws
    LoadJobFromFile = n
    Exit Function
Restore:
    Dim errNo As Long, errDesc As String
    errNo = Err.Number: errDesc = Err.Description
    Application.EnableEvents = ev
    If wasProt Then ProtectDesignerSheet ws
    Err.Raise errNo, , errDesc
End Function

Private Function LoadWarnSuffix() As String
    If Len(gJobLoadWarn) > 0 Then LoadWarnSuffix = vbCrLf & vbCrLf & "WARNING: " & gJobLoadWarn
End Function

Public Sub LoadJob()
    Dim p As Variant, n As Long
    On Error Resume Next
    ChDir JobsFolder()
    On Error GoTo Fail
    p = Application.GetOpenFilename("Crate job (*.json),*.json", , "Load job from Jobs\")
    If p = False Then Exit Sub
    n = LoadJobFromFile(CStr(p))
    If gLastBomLines >= 0 Then
        MsgBox "Loaded " & n & " fields and the saved BOM (" & gLastBomLines & " lines) from" & vbCrLf & CStr(p) & vbCrLf & vbCrLf & _
               "Generate would replace this BOM with one rebuilt from the inputs." & LoadWarnSuffix(), vbInformation, "Load job"
    Else
        MsgBox "Loaded " & n & " fields from" & vbCrLf & CStr(p) & vbCrLf & vbCrLf & _
               "Press Generate to rebuild the BOM from these inputs." & LoadWarnSuffix(), vbInformation, "Load job"
    End If
    Exit Sub
Fail:
    MsgBox "Load failed: " & Err.Description, vbExclamation, "Load job"
End Sub
