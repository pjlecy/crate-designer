Attribute VB_Name = "CrateLog"
Option Explicit

Private gLogPath As String

Public Function LogPath() As String
    LogPath = gLogPath
End Function

Public Sub LogInit(ByVal root As String)
    On Error Resume Next
    Dim fso As Object, expDir As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    expDir = root & "\Exports"
    If Not fso.FolderExists(expDir) Then fso.CreateFolder expDir
    gLogPath = expDir & "\crate_designer_log.txt"
    LogLine "INFO", "=== Export run start ==="
    LogLine "INFO", "Workbook: " & ThisWorkbook.Name & " | " & ThisWorkbook.FullName
    LogLine "INFO", "Excel " & Application.Version & " build " & Application.Build
    LogLine "INFO", "OS: " & Environ$("OS") & " | " & Environ$("PROCESSOR_ARCHITECTURE")
    LogLine "INFO", "Root folder: " & root
    Err.Clear
End Sub

Public Sub LogLine(ByVal level As String, ByVal msg As String)
    On Error Resume Next
    Dim fso As Object, ts As Object
    If Len(gLogPath) = 0 Then Exit Sub
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set ts = fso.OpenTextFile(gLogPath, 8, True)
    If Not ts Is Nothing Then
        ts.WriteLine Format$(Now, "yyyy-mm-dd hh:nn:ss") & " " & level & " " & msg
        ts.Close
    End If
    Err.Clear
End Sub

Public Sub LogErr(ByVal src As String, Optional ByVal ctx As String = "")
    On Error Resume Next
    Dim e As Long, d As String
    e = Err.Number
    d = Err.Description
    If Len(ctx) > 0 Then
        LogLine "ERROR", src & ": Err " & e & " " & d & " (" & ctx & ")"
    Else
        LogLine "ERROR", src & ": Err " & e & " " & d
    End If
    Err.Clear
End Sub

Public Function LogTail(ByVal lineCount As Long) As String
    On Error Resume Next
    Dim fso As Object, ts As Object, all As String, lines() As String
    Dim i As Long, start As Long, out As String
    LogTail = ""
    If Len(gLogPath) = 0 Then Exit Function
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(gLogPath) Then Exit Function
    Set ts = fso.OpenTextFile(gLogPath, 1)
    If ts Is Nothing Then Exit Function
    all = ts.ReadAll
    ts.Close
    lines = Split(Replace(all, vbCrLf, vbLf), vbLf)
    start = UBound(lines) - lineCount + 1
    If start < 0 Then start = 0
    For i = start To UBound(lines)
        If Len(Trim$(lines(i))) > 0 Then
            If Len(out) > 0 Then out = out & vbCrLf
            out = out & lines(i)
        End If
    Next i
    LogTail = out
    Err.Clear
End Function

Public Sub OpenCrateLog()
    Dim p As String, tail As String, body As String
    p = gLogPath
    If Len(p) = 0 Then
        If Len(ThisWorkbook.path) = 0 Then Exit Sub
        p = ThisWorkbook.path & "\Exports\crate_designer_log.txt"
        gLogPath = p
    End If
    tail = LogTail(10)
    body = "Log file:" & vbCrLf & p
    If Len(tail) > 0 Then body = body & vbCrLf & vbCrLf & "Last lines:" & vbCrLf & tail
    MsgBox body, vbInformation, "Crate designer log"
End Sub

Public Function PreflightChecks(ByVal root As String) As String
    Dim fso As Object, msg As String, warn As String
    Dim csvPath As String, basPath As String, profPath As String
    Dim ts As Object, header As String, textLine As String, cols As Variant
    Dim dataRows As Long, badRows As Long, r As Long
    Dim testPath As String, ok As Boolean

    PreflightChecks = ""
    Set fso = CreateObject("Scripting.FileSystemObject")
    msg = ""
    warn = ""

    If Len(root) = 0 Then
        PreflightChecks = "Designer folder path is empty."
        Exit Function
    End If
    If Left$(LCase$(root), 4) = "http" Then
        PreflightChecks = "Designer folder is a web/OneDrive URL path. Save the whole folder locally first."
        Exit Function
    End If
    If Not fso.FolderExists(root) Then
        PreflightChecks = "Designer folder not found:" & vbCrLf & root
        Exit Function
    End If

    csvPath = root & "\Exports\sw_placement.csv"
    basPath = root & "\sw_macros\ExportCrateWeldment.bas"
    profPath = root & "\sw_profiles\profile_map.csv"

    LogLine "INFO", "Preflight csv=" & csvPath
    LogLine "INFO", "Preflight macro bas=" & basPath
    LogLine "INFO", "Preflight profiles=" & profPath

    If Not fso.FileExists(csvPath) Then
        msg = msg & "Missing placement CSV:" & vbCrLf & csvPath & vbCrLf
    Else
        Set ts = fso.OpenTextFile(csvPath, 1)
        header = ""
        If Not ts.AtEndOfStream Then header = ts.ReadLine
        dataRows = 0
        badRows = 0
        r = 0
        Do While Not ts.AtEndOfStream
            textLine = Trim$(ts.ReadLine)
            If Len(textLine) = 0 Then GoTo NextCsv
            dataRows = dataRows + 1
            cols = Split(textLine, ",")
            If UBound(cols) < 11 Then
                badRows = badRows + 1
            ElseIf r < 3 Then
                If Not IsNumericCoord(cols, 4) Or Not IsNumericCoord(cols, 7) Then badRows = badRows + 1
                r = r + 1
            End If
NextCsv:
        Loop
        ts.Close
        LogLine "INFO", "CSV data rows=" & dataRows & " malformed=" & badRows
        If dataRows < 1 Then msg = msg & "Placement CSV has no data rows (header only)." & vbCrLf
        If badRows > 0 Then msg = msg & "Placement CSV has " & badRows & " malformed row(s) (need >=12 columns and numeric coords)." & vbCrLf
    End If

    If Not fso.FileExists(basPath) Then
        warn = warn & "Macro source .bas not found (direct build is embedded in the workbook):" & vbCrLf & basPath & vbCrLf
    End If
    If Not fso.FileExists(profPath) Then
        warn = warn & "Optional profile map missing:" & vbCrLf & profPath & vbCrLf
    End If

    testPath = root & "\Exports\_crate_write_test.tmp"
    ok = False
    On Error Resume Next
    Dim testTs As Object
    Set testTs = fso.CreateTextFile(testPath, True)
    If Err.Number = 0 Then
        testTs.Write "ok"
        testTs.Close
        fso.DeleteFile testPath, True
        ok = (Err.Number = 0)
    End If
    If Not ok Then msg = msg & "Exports folder is not writable:" & vbCrLf & root & "\Exports" & vbCrLf
    Err.Clear
    On Error GoTo 0

    If Len(warn) > 0 Then
        LogLine "WARN", Replace(Trim$(warn), vbCrLf, " | ")
    End If
    If Len(msg) > 0 Then
        PreflightChecks = Trim$(msg)
        LogLine "ERROR", "Preflight failed: " & Replace(PreflightChecks, vbCrLf, " | ")
    Else
        LogLine "INFO", "Preflight OK"
    End If
End Function

Private Function IsNumericCoord(ByRef cols As Variant, ByVal idx As Long) As Boolean
    On Error Resume Next
    IsNumericCoord = (Len(Trim$(cols(idx))) > 0 And IsNumeric(Trim$(cols(idx))))
    On Error GoTo 0
End Function

Public Sub RunCrateChecks()
    Dim root As String, pf As String, body As String
    root = ThisWorkbook.path
    LogInit root
    pf = PreflightChecks(root)
    If Len(pf) = 0 Then
        body = "Preflight OK (SolidWorks was not started)." & vbCrLf & vbCrLf & "Log: " & LogPath()
        MsgBox body, vbInformation, "Crate checks"
    Else
        body = "Preflight FAILED:" & vbCrLf & vbCrLf & pf & vbCrLf & vbCrLf & "Log: " & LogPath() & vbCrLf & vbCrLf & _
               "Open the log file at: " & LogPath()
        MsgBox body, vbExclamation, "Crate checks"
    End If
End Sub
