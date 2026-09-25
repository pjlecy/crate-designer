Option Explicit

' Job header (Designer AD1:AH7), print traveler, and job save/load (Jobs\<job>.json).

Private Const JOB_FORMAT As String = "crate-designer-job"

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
        Array("date", "AE5", "d"), Array("designed_by", "AE6", "s"), Array("product_weight_lb", "AE7", "n"), _
        Array("product_length_in", "K2", "n"), Array("product_width_in", "M2", "n"), _
        Array("product_height_in", "K3", "n"), Array("air_gap_in", "M3", "n"), _
        Array("stringer_profile", "K4", "s"), Array("stringer_qty", "M4", "n"), _
        Array("top_deck", "K5", "s"), Array("top_deck_qty", "M5", "n"), _
        Array("bottom_deck", "K6", "s"), Array("bottom_deck_qty", "M6", "n"), _
        Array("floor_sheet", "K7", "s"), Array("wall_material", "N4", "s"), Array("lid_material", "N5", "s"), _
        Array("kerf_in", "D3", "n"), Array("import_units", "G3", "s"), _
        Array("max_top_header_spacing_in", "K10", "n"), Array("allow_lay_down", "M10", "s"), _
        Array("top_gap_in", "K11", "n"), Array("bottom_cushion_gap_in", "M11", "n"))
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
         IIf(Len(wt) > 0, "  |  " & PrintEsc(wt) & " lb", "")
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

Public Sub SetupTravelerPrint()
    Dim cl As Worksheet, lastRow As Long
    Set cl = ThisWorkbook.Worksheets("Cut List")
    lastRow = Application.Max(6, cl.Cells(cl.Rows.Count, 1).End(xlUp).row, cl.Cells(cl.Rows.Count, 10).End(xlUp).row)
    FitWide DesignerWs(), "$A$1:$AA$42", "", True
    FitWide cl, "$A$1:$S$" & lastRow, "$1:$5", True
    FitWide ThisWorkbook.Worksheets("Purchase Summary"), "$A$1:$K$36", "$1:$2", False
    UpdatePrintHeaders
End Sub

Public Sub PrintTraveler()
    SetupTravelerPrint
    On Error Resume Next
    ThisWorkbook.Worksheets(Array("Designer Calculator", "Cut List", "Purchase Summary")).PrintPreview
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
    out = "{" & vbCrLf & "  ""format"": """ & JOB_FORMAT & """," & vbCrLf & "  ""version"": 1," & vbCrLf & _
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
    out = Left$(out, Len(out) - 1) & vbCrLf & "  }" & vbCrLf & "}" & vbCrLf
    JobToJson = out
End Function

Public Sub SaveJobToFile(ByVal path As String)
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.WriteText JobToJson()
    st.SaveToFile path, 2
    st.Close
End Sub

Private Function ReadUtf8(ByVal path As String) As String
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.LoadFromFile path
    ReadUtf8 = st.ReadText
    st.Close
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
                ws.Range(f(1)).ClearContents
            ElseIf f(2) = "d" And Len(CStr(v)) = 10 Then
                ws.Range(f(1)).Value = DateSerial(Val(Left$(v, 4)), Val(Mid$(v, 6, 2)), Val(Right$(v, 2)))
            Else
                ws.Range(f(1)).Value = v
            End If
            n = n + 1
        End If
    Next f
    Application.EnableEvents = ev
    UpdatePalletModeUI ws
    MarkGeometryStale ws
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

Public Sub LoadJob()
    Dim p As Variant, n As Long
    On Error Resume Next
    ChDir JobsFolder()
    On Error GoTo Fail
    p = Application.GetOpenFilename("Crate job (*.json),*.json", , "Load job from Jobs\")
    If p = False Then Exit Sub
    n = LoadJobFromFile(CStr(p))
    MsgBox "Loaded " & n & " fields from" & vbCrLf & CStr(p) & vbCrLf & vbCrLf & _
           "Press Generate to rebuild the BOM from these inputs.", vbInformation, "Load job"
    Exit Sub
Fail:
    MsgBox "Load failed: " & Err.Description, vbExclamation, "Load job"
End Sub
