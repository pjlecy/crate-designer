Option Explicit

Private Function StatusLineCell(Optional ByVal ws As Worksheet) As Range
    If ws Is Nothing Then Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    Set StatusLineCell = ws.Range("J9:M9")
End Function

Private Function UncheckedCount() As Long
    Dim n As Long, c As Range
    If LayoutRevAtLeastZ() Then
        Set c = ShopCell("ForkHMin")
        If Not c Is Nothing Then If Len(Trim$(CStr(c.Value & ""))) = 0 Then n = n + 1
        Set c = ShopCell("ForkTineW")
        If Not c Is Nothing Then If Len(Trim$(CStr(c.Value & ""))) = 0 Then n = n + 1
        Set c = ShopCell("ForkSpreadMax")
        If Not c Is Nothing Then If Len(Trim$(CStr(c.Value & ""))) = 0 Then n = n + 1
    Else
        Set c = ShopCell("ForkGapMin")
        If Not c Is Nothing Then If Len(Trim$(CStr(c.Value & ""))) = 0 Then n = n + 1
        Set c = ShopCell("ForkHMin")
        If Not c Is Nothing Then If Len(Trim$(CStr(c.Value & ""))) = 0 Then n = n + 1
        Set c = ShopCell("JobWeight")
        If Not c Is Nothing Then If Len(Trim$(CStr(c.Value & ""))) = 0 Then n = n + 1
    End If
    UncheckedCount = n
End Function

Private Function StatusLineShort(ByVal errPart As String, ByVal unchecked As String, ByVal okPart As String, ByVal overrideMsg As String) As String
    Dim parts As String, n As Long, rules As String
    If Len(overrideMsg) > 0 Then
        If Left$(UCase$(overrideMsg), 15) = "GENERATE FAILED" Then
            StatusLineShort = "GENERATE FAILED - hover for details"
        ElseIf InStr(1, UCase$(overrideMsg), "STALE", vbTextCompare) > 0 Then
            StatusLineShort = Left$(overrideMsg, 70)
        Else
            StatusLineShort = Left$(overrideMsg, 70)
        End If
        Exit Function
    End If
    If Len(errPart) > 0 Then
        If InStr(1, UCase$(errPart), "STALE", vbTextCompare) > 0 Then
            parts = Left$(errPart, 70)
        ElseIf Left$(errPart, 8) = "WARNING:" Then
            If LayoutRevAtLeastZ() Then
                parts = "WARNING"
                If DesignRulesAvailable() Then parts = parts & " | " & DesignRulesStatusShort()
            Else
                parts = "WARNING - hover for details"
            End If
        ElseIf Left$(errPart, 12) = "INPUT ERROR:" Or Left$(errPart, 12) = "DESIGN FAIL:" Then
            parts = "GENERATE FAILED - hover for details"
        Else
            parts = Left$(errPart, 70)
        End If
    End If
    If Len(unchecked) > 0 Then
        n = UncheckedCount()
        parts = parts & IIf(Len(parts) > 0, "  |  ", "") & CStr(n) & " check(s) not done - hover for details"
    End If
    If Len(okPart) > 0 And Len(errPart) = 0 Then
        parts = parts & IIf(Len(parts) > 0, "  |  ", "") & "Geometry OK"
        If LayoutRevAtLeastZ() Then
            rules = DesignRulesStatusShort()
            If Len(rules) > 0 Then parts = parts & " | " & rules
        End If
    End If
    If Len(parts) = 0 Then parts = "Ready - enter size and press Generate"
    StatusLineShort = Left$(parts, 200)
End Function

Private Function T10DisplaySummary(ByVal fullText As String) As String
    Dim s As String, n As Long, p As Long
    s = Trim$(fullText)
    If Len(s) = 0 Then Exit Function
    If Left$(s, 12) = "INPUT ERROR:" Then
        T10DisplaySummary = Left$(s, 65)
        If Len(s) > 65 Then T10DisplaySummary = T10DisplaySummary & " (hover)"
        Exit Function
    End If
    If Left$(s, 12) = "DESIGN FAIL:" Then
        T10DisplaySummary = "DESIGN FAIL - hover for details"
        Exit Function
    End If
    If Left$(s, 8) = "WARNING:" Then
        T10DisplaySummary = "WARNING - hover for details"
        Exit Function
    End If
    If InStr(1, s, "Geometry OK", vbTextCompare) = 1 Then
        n = 0: p = 1
        Do
            p = InStr(p, s, "NOTE:", vbTextCompare)
            If p = 0 Then Exit Do
            n = n + 1: p = p + 5
        Loop
        If n > 0 Then
            T10DisplaySummary = "Geometry OK - " & CStr(n) & " note(s) (hover)"
        Else
            T10DisplaySummary = "Geometry OK"
        End If
        Exit Function
    End If
    If Len(s) <= 65 Then T10DisplaySummary = s Else T10DisplaySummary = Left$(s, 62) & "..."
End Function

Public Sub EnsureT10DisplayLayout(ByVal ws As Worksheet)
    Dim wasProt As Boolean
    wasProt = ws.ProtectContents
    On Error Resume Next
    ws.Unprotect Password:=""
    ws.Range("T10:AA11").UnMerge
    If LayoutRevAtLeastAA() Then
        ws.Range("AB10:AE10").UnMerge
        ws.Range("AB10:AE10").ClearContents
        ws.Range("AB10:AE10").Locked = True
    Else
        ws.Range("AB10:AE10").Merge
        ws.Range("AB10:AE10").WrapText = False
        ws.Range("AB10:AE10").ShrinkToFit = False
        ws.Range("AB10:AE10").Font.Size = 9
        ws.Range("AB10:AE10").VerticalAlignment = xlCenter
        ws.Range("AB10:AE10").Locked = False
    End If
    ws.Range("T10").NumberFormat = ";;;"
    ws.Range("T10").Locked = False
    If wasProt Then ws.Protect Password:="", DrawingObjects:=False, Contents:=True, Scenarios:=True
    On Error GoTo 0
End Sub

Public Sub ApplyT10Message(ByVal ws As Worksheet, ByVal fullText As String, ByVal fill As Long, ByVal fColor As Long)
    Dim disp As Range
    If ws Is Nothing Then Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    On Error Resume Next
    ws.Unprotect Password:=""
    On Error GoTo 0
    ws.Range("T10").Value = fullText
    If Not LayoutRevAtLeastX() Then
        ws.Range("T10").NumberFormat = "@"
        ws.Range("T10").Interior.Color = fill
        ws.Range("T10").Font.Color = fColor
        Exit Sub
    End If
    On Error Resume Next
    ws.Range("T10:AA11").UnMerge
    If LayoutRevAtLeastAA() Then
        On Error GoTo 0
        ws.Range("T10").NumberFormat = ";;;"
        ws.Range("T10").Locked = False
        Exit Sub
    End If
    ws.Range("AB10:AE10").Merge
    On Error GoTo 0
    ws.Range("T10").NumberFormat = ";;;"
    ws.Range("T10").Locked = False
    ws.Range("AB10:AE10").Locked = False
    Set disp = ws.Range("AB10")
    disp.Value = T10DisplaySummary(fullText)
    disp.Interior.Color = fill
    disp.Font.Color = fColor
    disp.WrapText = False
    On Error Resume Next
    SetRangeNote disp, fullText
    On Error GoTo 0
End Sub

Public Sub RefreshT10Display(Optional ByVal ws As Worksheet)
    Dim full As String, fill As Long, fColor As Long
    If ws Is Nothing Then Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    If Not LayoutRevAtLeastX() Then Exit Sub
    full = CStr(ws.Range("T10").Value & "")
    If Len(full) = 0 Then
        ClearT10Message ws
        Exit Sub
    End If
    fill = ws.Range("T10").Interior.Color
    fColor = ws.Range("T10").Font.Color
    ApplyT10Message ws, full, fill, fColor
End Sub

Public Sub ClearT10Message(Optional ByVal ws As Worksheet)
    If ws Is Nothing Then Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    ws.Range("T10").ClearContents
    If LayoutRevAtLeastX() And Not LayoutRevAtLeastAA() Then
        ws.Range("AB10:AE10").ClearContents
        ws.Range("AB10:AE10").ClearComments
    End If
End Sub

' Clears generated BOM rows, totals, panel cut list, and optionally marks the layout stale.
Public Sub ClearGeneratedResults(ByVal ws As Worksheet, Optional ByVal reason As String = "")
    Dim cutWs As Worksheet, lay As Worksheet
    On Error Resume Next
    ws.Range("B13:F42").ClearContents
    ws.Range(ws.Cells(13, 15), ws.Cells(42, 20)).ClearContents
    ws.Range("C6,E6,G6,I6,O6,P6,T6,X6,C7").ClearContents
    Set cutWs = ThisWorkbook.Worksheets("Cut List")
    If Not cutWs Is Nothing Then ClearPanelCutList cutWs
    If Len(reason) > 0 Then
        Set lay = ThisWorkbook.Worksheets("Layout")
        If Not lay Is Nothing Then
            lay.Range("B3").Value = "STALE - " & reason & " - press Generate"
            lay.Range("B3").Font.Color = RGB(185, 28, 28)
        End If
    End If
    On Error GoTo 0
End Sub

' Merged StatusLine: errors (red), unchecked notes (amber), Geometry OK (green) last.
Public Sub UpdateStatusLine(Optional ByVal ws As Worksheet, Optional ByVal overrideMsg As String = "")
    Dim c As Range, t10 As String, parts As String, unchecked As String
    Dim errPart As String, okPart As String, wasProt As Boolean
    If ws Is Nothing Then Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    Set c = StatusLineCell(ws)
    wasProt = ws.ProtectContents
    On Error Resume Next
    ws.Unprotect Password:=""
    ' stay on Resume Next: an error below must not skip the re-protect at the end

    t10 = CStr(ws.Range("T10").Value & "")
    If Len(overrideMsg) > 0 Then
        errPart = overrideMsg
    Else
        If Left$(t10, 12) = "INPUT ERROR:" Or Left$(t10, 12) = "DESIGN FAIL:" Or _
           Left$(t10, 15) = "GENERATE FAILED" Then
            errPart = t10
        ElseIf Left$(t10, 8) = "WARNING:" Then
            errPart = t10
        End If
        If Len(ExportStaleReason()) > 0 Then
            errPart = errPart & IIf(Len(errPart) > 0, " | ", "") & "Export STALE - " & ExportStaleReason()
        End If
        If Left$(CStr(ws.Range("P10").Value & ""), 5) = "STALE" Then
            errPart = errPart & IIf(Len(errPart) > 0, " | ", "") & CStr(ws.Range("P10").Value & "")
        End If
    End If

    unchecked = UncheckedInputNotes()
    If Left$(t10, 12) = "Geometry OK" Or (InStr(1, t10, "Geometry OK", vbTextCompare) > 0 And Len(errPart) = 0) Then
        okPart = "Geometry OK"
        If InStr(1, t10, "Geometry OK - ", vbTextCompare) > 0 Then
            okPart = Mid$(t10, InStr(1, t10, "Geometry OK", vbTextCompare))
        End If
    End If

    parts = ""
    If Len(errPart) > 0 Then parts = errPart
    If Len(unchecked) > 0 Then
        parts = parts & IIf(Len(parts) > 0, "  -  ", "") & unchecked
    End If
    If Len(okPart) > 0 Then
        parts = parts & IIf(Len(parts) > 0, "  -  ", "") & okPart
    End If
    If Len(parts) = 0 Then parts = "Ready - enter size and press Generate"

    If LayoutRevAtLeastX() Then
        c.Value = StatusLineShort(errPart, unchecked, okPart, overrideMsg)
        ' Rev Z+: rule summary + weight phrase needs the second line of row 9 (32 pt tall, 8-9 pt text)
        c.WrapText = LayoutRevAtLeastZ()
        If LayoutRevAtLeastAA() Then
            c.Font.Size = 8
        ElseIf LayoutRevAtLeastZ() Then
            c.Font.Size = 8
        End If
        c.ShrinkToFit = False
        If LayoutRevAtLeastZ() And (Len(errPart) = 0 Or Left$(errPart, 8) = "WARNING:") Then
            If DesignRulesAvailable() Then parts = parts & vbCrLf & DesignRulesHoverDetail()
        End If
        SetRangeNote c.Cells(1, 1), parts
        On Error Resume Next
        ws.Range("A100").Value = parts
        On Error GoTo 0
    Else
        c.Value = parts
        c.WrapText = True
    End If
    If Len(errPart) > 0 Then
        c.Font.Color = RGB(185, 28, 28)
        c.Interior.Color = RGB(254, 226, 226)
    ElseIf (Len(unchecked) > 0 Or (LayoutRevAtLeastZ() And DesignRulesNeedsAttention())) And Len(okPart) = 0 Then
        c.Font.Color = RGB(146, 64, 14)
        c.Interior.Color = RGB(254, 243, 199)
    ElseIf Len(unchecked) > 0 Or (LayoutRevAtLeastZ() And DesignRulesNeedsAttention()) Then
        c.Font.Color = RGB(146, 64, 14)
        c.Interior.Color = RGB(254, 249, 231)
    ElseIf Len(okPart) > 0 Then
        c.Font.Color = RGB(22, 101, 52)
        c.Interior.Color = RGB(220, 252, 231)
    Else
        c.Font.Color = RGB(51, 65, 85)
        c.Interior.Color = RGB(241, 245, 249)
    End If
    c.Font.Bold = True
    c.Font.Size = 9
    If wasProt Then ws.Protect Password:="", DrawingObjects:=False, Contents:=True, Scenarios:=True
    On Error GoTo 0
End Sub

Private Function UncheckedInputNotes() As String
    Dim notes As String, c As Range
    If LayoutRevAtLeastZ() Then
        Set c = ShopCell("ForkHMin")
        If Not c Is Nothing Then
            If Len(Trim$(CStr(c.Value & ""))) = 0 Then
                notes = notes & IIf(Len(notes) > 0, " | ", "") & "fork-entry height (" & c.Address(False, False) & ")"
            End If
        End If
        Set c = ShopCell("ForkTineW")
        If Not c Is Nothing Then
            If Len(Trim$(CStr(c.Value & ""))) = 0 Then
                notes = notes & IIf(Len(notes) > 0, " | ", "") & "fork tine width (" & c.Address(False, False) & ")"
            End If
        End If
        Set c = ShopCell("ForkSpreadMax")
        If Not c Is Nothing Then
            If Len(Trim$(CStr(c.Value & ""))) = 0 Then
                notes = notes & IIf(Len(notes) > 0, " | ", "") & "fork spread max (" & c.Address(False, False) & ")"
            End If
        End If
    Else
        Set c = ShopCell("ForkGapMin")
        If Not c Is Nothing Then
            If Len(Trim$(CStr(c.Value & ""))) = 0 Then
                notes = notes & IIf(Len(notes) > 0, " | ", "") & "fork gap (set Least gap between skids, " & c.Address(False, False) & ")"
            End If
        End If
        Set c = ShopCell("ForkHMin")
        If Not c Is Nothing Then
            If Len(Trim$(CStr(c.Value & ""))) = 0 Then
                notes = notes & IIf(Len(notes) > 0, " | ", "") & "fork-entry height (" & c.Address(False, False) & ")"
            End If
        End If
        Set c = ShopCell("JobWeight")
        If Not c Is Nothing Then
            If Len(Trim$(CStr(c.Value & ""))) = 0 Then
                notes = notes & IIf(Len(notes) > 0, " | ", "") & "weight (" & c.Address(False, False) & ")"
            End If
        End If
    End If
    If Len(notes) > 0 Then UncheckedInputNotes = "NOT CHECKED: " & notes
End Function

' Write the status line; show MsgBox only when interactive and Excel is under user control.
Public Sub ShowStatusMsg(ByVal msg As String, Optional ByVal interactive As Boolean = True)
    UpdateStatusLine , msg
    If interactive And Application.UserControl And Application.Visible Then
        MsgBox msg, vbExclamation, "Crate Designer"
    End If
End Sub

' "" when the workbook folder is usable; otherwise a short reason string.
Public Function DesignerFolderOk() As String
    Dim root As String, fso As Object
    root = ThisWorkbook.path
    If Len(root) = 0 Then
        DesignerFolderOk = "Save the workbook to a normal local folder before Generate or Export."
        Exit Function
    End If
    If Left$(LCase$(root), 4) = "http" Then
        DesignerFolderOk = "This workbook is opened from a web/OneDrive URL. Save or extract the whole crate designer folder to a local drive, then open the workbook from there."
        Exit Function
    End If
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(root & "\sw_macros") Then
        DesignerFolderOk = "The sw_macros folder is missing next to this workbook (" & root & "). Copy or extract the whole crate designer folder, not just the .xlsm file."
        Exit Function
    End If
    DesignerFolderOk = ""
End Function

' "" when Excel supports LET; otherwise a warning string.
Public Function CheckExcelVersion() As String
    Dim v As Variant
    On Error Resume Next
    v = Application.Evaluate("=LET(x,1,x)")
    If Err.Number <> 0 Or Val(CStr(v & "")) <> 1 Then
        CheckExcelVersion = "This Excel is too old for this workbook (needs Microsoft 365 or Excel 2021+). Results will show #NAME?."
    End If
    On Error GoTo 0
End Function

Public Sub ApplyBomProfileDropdowns(Optional ByVal ws As Worksheet)
    Dim rng As Range
    Dim ok As Boolean
    If ws Is Nothing Then Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    Set rng = ws.Range("C13:C42")

    On Error Resume Next
    rng.Validation.Delete
    Err.Clear
    ' Type 3 = xlValidateList, AlertStyle 1 = xlValidAlertStop (omit Operator for lists)
    rng.Validation.Add Type:=3, AlertStyle:=1, Formula1:="=StockProfiles"
    ok = (Err.Number = 0)
    Err.Clear
    If Not ok Then
        rng.Validation.Add Type:=3, AlertStyle:=1, Formula1:="1x2,1x3,1x4,1x6,1x8,1x10,1x12,2x2,2x3,2x4,2x6,2x8,2x10,2x12,4x4,4x6,6x6"
        ok = (Err.Number = 0)
        Err.Clear
    End If
    If ok Then
        rng.Validation.IgnoreBlank = True
        rng.Validation.InCellDropdown = True
        rng.Validation.ShowError = False
    End If
    On Error GoTo 0
End Sub


Public Sub ExportPlacementCsvNow()
    Dim sh As Worksheet
    On Error Resume Next
    Set sh = ThisWorkbook.Worksheets("SW Export")
    If sh Is Nothing Then Exit Sub
    On Error GoTo 0
    WritePlacementCsv sh
End Sub


Public Sub ExportToSolidWorks()
    ExportToSolidWorksEx False
End Sub

Public Sub ExportToSolidWorksEx(ByVal silent As Boolean)
    Dim ws As Worksheet
    Dim swApp As Object
    Dim n As Long
    Dim root As String, csvPath As String, macroPath As String, exePath As String
    Dim fso As Object
    Dim i As Long, elapsed As Long, totalWait As Long, t0 As Double, ans As VbMsgBoxResult
    Dim statusCell As Range
    Dim runErr As Long
    Dim summary As String, failDetail As String, statusLine As String
    Dim folderMsg As String

    Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    Set statusCell = ws.Range("P8")

    On Error Resume Next
    ws.Unprotect Password:=""
    On Error GoTo 0

    folderMsg = DesignerFolderOk()
    If Len(folderMsg) > 0 Then
        ShowStatusMsg folderMsg, Not silent
        GoTo Finish
    End If
    root = ThisWorkbook.path
    If Left$(LCase$(root), 4) = "http" Then
        ShowStatusMsg "Export cannot run from a web/OneDrive URL path. Save the whole folder locally first.", Not silent
        GoTo Finish
    End If

    n = SWExportMemberCount()
    If n <= 0 Then
        statusCell.Value = "Export: run Generate first"
        statusCell.Font.Color = RGB(185, 28, 28)
        statusCell.Font.Size = 8
        If Not silent Then MsgBox "Run Generate first so the lumber layout is ready to export.", vbExclamation, "Export to SolidWorks"
        GoTo Finish
    End If
    If Len(ExportStaleReason()) > 0 Then
        statusCell.Value = "Export STALE - " & ExportStaleReason() & " (press Generate)"
        statusCell.Font.Color = RGB(185, 28, 28)
        statusCell.Font.Size = 8
        If Not silent Then MsgBox "The BOM was changed after Generate (" & ExportStaleReason() & ")." & vbCrLf & _
            "The layout no longer matches it. Press Generate, then export again.", vbExclamation, "Export to SolidWorks"
        GoTo Finish
    End If

    ExportPlacementCsvNow

    Set fso = CreateObject("Scripting.FileSystemObject")
    csvPath = root & "\Exports\sw_placement.csv"
    macroPath = root & "\sw_macros\ExportCrateWeldment.swp"
    If Not fso.FileExists(csvPath) Then
        statusCell.Value = "Export: could not write CSV"
        statusCell.Font.Color = RGB(185, 28, 28)
        statusCell.Font.Size = 8
        If Not silent Then MsgBox "Could not write:" & vbCrLf & csvPath, vbExclamation, "Export to SolidWorks"
        GoTo Finish
    End If

    statusCell.Value = "Export: " & n & " members written to sw_placement.csv"
    statusCell.Font.Color = RGB(22, 101, 52)
    statusCell.Font.Size = 8

    On Error Resume Next
    Set swApp = GetObject(, "SldWorks.Application")
    On Error GoTo 0

    If swApp Is Nothing Then
        statusCell.Value = "Starting SolidWorks (can take a minute)..."
        Application.StatusBar = "Starting SolidWorks (can take a minute)..."
        ' 3DEXPERIENCE SOLIDWORKS refuses to start from SLDWORKS.exe or CreateObject;
        ' it must be started from its "SOLIDWORKS Design" shortcut (3DEXPERIENCE launcher).
        exePath = FindSolidWorksLauncher()
        If Len(exePath) = 0 Then exePath = FindSolidWorksExe()
        If Len(exePath) = 0 Then
            failDetail = "SolidWorks is not running and its shortcut was not found." & vbCrLf & _
                "Start SolidWorks (desktop icon 'SOLIDWORKS Design'), wait until it is open, then press Export to SolidWorks again."
            GoTo SwFail
        End If
        On Error Resume Next
        CreateObject("WScript.Shell").Run """" & exePath & """", 1, False
        On Error GoTo 0
        totalWait = 0
        Do
            t0 = Timer
            elapsed = 0
            Do While Timer - t0 < 90
                DoEvents
                If Int(Timer - t0) > elapsed Then
                    elapsed = Int(Timer - t0)
                    Application.StatusBar = "Starting SolidWorks... " & (totalWait + elapsed) & " s"
                End If
                On Error Resume Next
                Set swApp = GetObject(, "SldWorks.Application")
                On Error GoTo 0
                If Not swApp Is Nothing Then Exit Do
            Loop
            totalWait = totalWait + 90
            If Not swApp Is Nothing Then Exit Do
            If silent Then
                If totalWait >= 180 Then Exit Do
            Else
                ans = MsgBox("SolidWorks is still starting." & vbCrLf & vbCrLf & _
                    "Retry = wait 90 s more." & vbCrLf & "Cancel = stop; the CSV is saved - press Export again when SolidWorks is open.", _
                    vbRetryCancel + vbExclamation, "Export to SolidWorks")
                If ans = vbCancel Then Exit Do
            End If
        Loop
        If Not swApp Is Nothing Then
            On Error Resume Next
            swApp.Visible = True
            swApp.UserControl = True
            totalWait = 0
            Do
                t0 = Timer
                elapsed = 0
                Do While Timer - t0 < 90
                    DoEvents
                    If CBool(swApp.StartupProcessCompleted) Then Exit Do
                    If Int(Timer - t0) > elapsed Then
                        elapsed = Int(Timer - t0)
                        Application.StatusBar = "SolidWorks loading... " & (totalWait + elapsed) & " s"
                    End If
                Loop
                totalWait = totalWait + 90
                If CBool(swApp.StartupProcessCompleted) Then Exit Do
                If silent Then
                    If totalWait >= 180 Then Exit Do
                Else
                    ans = MsgBox("SolidWorks is still loading." & vbCrLf & vbCrLf & _
                        "Retry = wait 90 s more." & vbCrLf & "Cancel = stop; press Export again when SolidWorks is ready.", _
                        vbRetryCancel + vbExclamation, "Export to SolidWorks")
                    If ans = vbCancel Then Exit Do
                End If
            Loop
            On Error GoTo 0
        End If
    End If

    If swApp Is Nothing Then
        failDetail = "SolidWorks did not open within " & IIf(silent, "3 minutes", "the wait time") & " (3DEXPERIENCE sign-in or a dialog may be waiting)." & vbCrLf & "Finish opening SolidWorks, then press Export to SolidWorks again."
        GoTo SwFail
    End If

    swApp.Visible = True
    statusCell.Value = "Building crate in SolidWorks..."
    Application.StatusBar = "Building crate in SolidWorks..."
    ' Wait up to 5 minutes for SolidWorks COM instead of the default OLE-server-busy prompt.
    On Error Resume Next
    Application.OLERequestPendingTimeout = 300000
    On Error GoTo 0

    summary = ""
    On Error GoTo BuildErr
    summary = SWDirectBuild.BuildCrateFromCsv(root, True)
    On Error GoTo 0
    Application.StatusBar = False

    If Left$(summary, 2) = "OK" Then
        statusLine = SwBuildStatusLine(summary)
        statusCell.Value = "Built in SolidWorks: " & statusLine
        statusCell.Font.Color = RGB(22, 101, 52)
        statusCell.Font.Size = 8
        If Not silent Then
            MsgBox summary & vbCrLf & vbCrLf & "Switch to SolidWorks to see the part.", vbInformation, "Export to SolidWorks"
        End If
        GoTo Finish
    End If

    failDetail = summary
    If fso.FileExists(macroPath) Then
        On Error Resume Next
        Err.Clear
        swApp.RunMacro2 macroPath, "ExportCrateWeldment", "main", 1, runErr
        If Err.Number = 0 And runErr = 0 Then
            statusCell.Value = "Built via ExportCrateWeldment.swp (direct build failed)"
            statusCell.Font.Color = RGB(22, 101, 52)
            If Not silent Then
                MsgBox "Direct build failed; the .swp macro ran instead." & vbCrLf & vbCrLf & _
                       "Check SolidWorks for the new part.", vbInformation, "Export to SolidWorks"
            End If
            GoTo Finish
        End If
        Err.Clear
        On Error GoTo 0
    End If
    GoTo SwFail

BuildErr:
    Application.StatusBar = False
    failDetail = "ERROR: " & Err.Description
    GoTo SwFail

SwFail:
    Application.StatusBar = False
    statusCell.Value = "CSV written — SolidWorks build failed"
    statusCell.Font.Color = RGB(185, 28, 28)
    statusCell.Font.Size = 8
    If Not silent Then
        MsgBox "Layout exported (" & n & " members)." & vbCrLf & vbCrLf & csvPath & vbCrLf & vbCrLf & _
               failDetail & vbCrLf & vbCrLf & SwFallbackSteps(), vbExclamation, "Export to SolidWorks"
    End If

Finish:
    On Error Resume Next
    HideSWExportSheet
    ProtectDesignerSheet ws
    On Error GoTo 0
End Sub

Private Function SwBuildStatusLine(ByVal summary As String) As String
    Dim bodies As String, cut As String, p As Long, q As Long
    bodies = "?"
    cut = "?"
    p = InStr(1, summary, "Bodies in the CSV:", vbTextCompare)
    If p > 0 Then
        q = InStr(p, summary, vbCrLf)
        bodies = Trim$(Mid$(summary, p + Len("Bodies in the CSV:"), IIf(q > p, q - p - Len("Bodies in the CSV:"), 80)))
        If InStr(bodies, " ") > 0 Then bodies = Left$(bodies, InStr(bodies, " ") - 1)
    End If
    p = InStr(1, summary, "Cut list items:", vbTextCompare)
    If p > 0 Then
        q = InStr(p, summary, vbCrLf)
        cut = Trim$(Mid$(summary, p + Len("Cut list items:"), IIf(q > p, q - p - Len("Cut list items:"), 40)))
        If InStr(cut, " ") > 0 Then cut = Left$(cut, InStr(cut, " ") - 1)
    End If
    SwBuildStatusLine = bodies & " bodies, " & cut & " cut-list items"
End Function

Private Function SwFallbackSteps() As String
    Dim fb As String
    fb = Environ$("LOCALAPPDATA") & "\CrateDesigner"
    SwFallbackSteps = "Manual fallback in SolidWorks:" & vbCrLf & _
        "1. Tools > Macro > New... > save as " & fb & "\ExportCrateWeldment.swp" & vbCrLf & _
        "2. In the VBA editor: File > Import File... > " & fb & "\ExportCrateWeldment.bas > Open" & vbCrLf & _
        "3. Delete the empty Module1, File > Save, close the editor" & vbCrLf & _
        "4. Tools > Macro > Run... > pick the .swp > main" & vbCrLf & vbCrLf & _
        "Export copies the .bas to " & fb & " and writes crate_root.txt there and under Exports\ on each export."
End Function

Private Function FindSolidWorksLauncher() As String
    ' "SOLIDWORKS Design.lnk" created by the 3DEXPERIENCE platform (public/user desktop or Start Menu).
    Dim fso As Object, sh As Object, cands As Variant, i As Long, p As String, d As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set sh = CreateObject("WScript.Shell")
    On Error Resume Next
    cands = Array(Environ$("PUBLIC") & "\Desktop\SOLIDWORKS Design.lnk", _
        sh.SpecialFolders("Desktop") & "\SOLIDWORKS Design.lnk", _
        sh.SpecialFolders("AllUsersDesktop") & "\SOLIDWORKS Design.lnk", _
        Environ$("USERPROFILE") & "\Desktop\SOLIDWORKS Design.lnk")
    For i = LBound(cands) To UBound(cands)
        p = CStr(cands(i))
        If fso.FileExists(p) Then FindSolidWorksLauncher = p: Exit Function
    Next i
    d = Environ$("ProgramData") & "\Microsoft\Windows\Start Menu\Programs\"
    p = Dir(d & "Dassault Systemes SOLIDWORKS*", vbDirectory)
    Do While Len(p) > 0
        If fso.FileExists(d & p & "\SOLIDWORKS Design.lnk") Then FindSolidWorksLauncher = d & p & "\SOLIDWORKS Design.lnk": Exit Function
        p = Dir()
    Loop
    FindSolidWorksLauncher = ""
End Function

Private Function FindSolidWorksExe() As String
    Dim fso As Object, p As String
    Dim cands As Variant, i As Long
    Set fso = CreateObject("Scripting.FileSystemObject")
    On Error Resume Next
    Dim sh As Object, clsid As String
    Set sh = CreateObject("WScript.Shell")
    clsid = sh.RegRead("HKCR\SldWorks.Application\CLSID\")
    If Len(clsid) > 0 Then p = sh.RegRead("HKCR\CLSID\" & clsid & "\LocalServer32\")
    On Error GoTo 0
    p = Trim$(Replace(p, """", ""))
    If InStr(1, p, ".exe", vbTextCompare) > 0 Then p = Left$(p, InStr(1, p, ".exe", vbTextCompare) + 3)
    If Len(p) > 0 Then
        If fso.FileExists(p) Then
            FindSolidWorksExe = p
            Exit Function
        End If
    End If
    p = Dir("C:\Program Files\SOLIDWORKS Corp\*", vbDirectory)
    Do While Len(p) > 0
        If p <> "." And p <> ".." Then
            If fso.FileExists("C:\Program Files\SOLIDWORKS Corp\" & p & "\SLDWORKS.exe") Then
                FindSolidWorksExe = "C:\Program Files\SOLIDWORKS Corp\" & p & "\SLDWORKS.exe"
                Exit Function
            End If
        End If
        p = Dir()
    Loop
    FindSolidWorksExe = ""
End Function



Public Sub ShowViewBoth()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    On Error Resume Next
    ws.Unprotect Password:=""
    ws.Range("A:AA").EntireColumn.Hidden = False
    ws.Range("AJ:AN").EntireColumn.Hidden = False
    EnsureRevWViewChrome ws
    ws.Range("B8").Value = "View: Both"
    ws.Range("K2:K3").Locked = False: ws.Range("M2:M3").Locked = False: ws.Range("D3").Locked = False
    UpdateStatusLine ws
    On Error GoTo 0

    ws.Protect Password:="", DrawingObjects:=False, Contents:=True, Scenarios:=True
End Sub

Private Sub EnsureRevWViewChrome(ByVal ws As Worksheet)
    ws.Range("J:N").EntireColumn.Hidden = False
    ws.Rows("1:11").Hidden = False
    ws.Range("J9:M9").EntireRow.Hidden = False
    ws.Rows(10).Hidden = False
End Sub

Public Sub ShowViewLumber()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    On Error Resume Next
    ws.Unprotect Password:=""
    ws.Range("A:N").EntireColumn.Hidden = False
    ws.Range("O:AA").EntireColumn.Hidden = True
    ws.Range("AJ:AN").EntireColumn.Hidden = True
    EnsureRevWViewChrome ws
    ws.Range("B8").Value = "View: Lumber"
    ws.Range("K2:K3").Locked = False: ws.Range("M2:M3").Locked = False: ws.Range("D3").Locked = False
    UpdateStatusLine ws
    On Error GoTo 0

    ws.Protect Password:="", DrawingObjects:=False, Contents:=True, Scenarios:=True
End Sub

Public Sub ShowViewPanels()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    On Error Resume Next
    ws.Unprotect Password:=""
    ws.Range("A:I").EntireColumn.Hidden = True
    ws.Range("J:N").EntireColumn.Hidden = False
    ws.Range("O:AA").EntireColumn.Hidden = False
    ws.Range("AJ:AN").EntireColumn.Hidden = False
    EnsureRevWViewChrome ws
    ws.Range("B8").Value = "View: Panels"
    ws.Range("K2:K3").Locked = False: ws.Range("M2:M3").Locked = False: ws.Range("D3").Locked = False
    UpdateStatusLine ws
    On Error GoTo 0

    ws.Protect Password:="", DrawingObjects:=False, Contents:=True, Scenarios:=True
End Sub

Public Sub OpenCutList()
    ThisWorkbook.Worksheets("Cut List").Activate
    On Error Resume Next
    ThisWorkbook.Worksheets("Cut List").Range("A1").Select
End Sub

Public Sub OpenPurchaseSummary()
    ThisWorkbook.Worksheets("Purchase Summary").Activate
End Sub

Public Sub RecalcNestManual()
    RefreshPanelNest
End Sub

' Build a standard open-top-style crate BOM from Length x Width x Height (outside, in).
































Private Sub PutLumber(ByVal ws As Worksheet, ByRef r As Long, ByVal desc As String, ByVal prof As String, ByVal cutIn As Double, _
    ByVal qty As Long, Optional ByVal note As String = "")
    If qty <= 0 Or r > 42 Then Exit Sub
    ws.Range("B" & r).Value = desc
    ws.Range("C" & r).Value = prof
    ws.Range("D" & r).Value = Round(cutIn, 4)
    ws.Range("E" & r).Value = qty
    If Len(note) > 0 Then ws.Range("F" & r).Value = note
    r = r + 1
End Sub

Private Sub PutPanel(ByVal ws As Worksheet, ByRef r As Long, ByVal desc As String, ByVal mat As String, ByVal w As Double, _
    ByVal h As Double, ByVal qty As Long, Optional ByVal note As String = "")
    If qty <= 0 Or r > 42 Then Exit Sub
    ws.Cells(r, 15).Value = desc
    ws.Cells(r, 16).Value = mat
    ws.Cells(r, 17).Value = Round(w, 4)
    ws.Cells(r, 18).Value = Round(h, 4)
    ws.Cells(r, 19).Value = qty
    If Len(note) > 0 Then ws.Cells(r, 20).Value = note
    r = r + 1
End Sub

' Designer AD27:AH32 fastener lines (item AD:AE, qty AF, note AG:AH). No sheathing fastener line until the
' house-style fastener schedule (FastType + FastSpacing) is entered (pack 5 D3).
Private Sub WriteHardwareBom(ByVal ws As Worksheet, ByRef g As CrateGeom)
    Dim r As Long, perSide As Double, fType As String, sp As Double, what As String
    ws.Range("AD27:AH32").ClearContents
    r = 27
    fType = ShopText("FastType")
    If Not g.palletOnly And (g.hasWalls Or g.hasLid) And Len(fType) > 0 And ShopNum("FastSpacing", sp) And sp > 0 Then
        If g.hasWalls Then what = "walls"
        If g.hasLid Then what = what & IIf(Len(what) > 0, " + ", "") & "lid"
        ws.Cells(r, 30).Value = "Fasteners: sheathing to frame (" & what & ")"
        ws.Cells(r, 32).Value = SheathingNailCount(g, sp)
        ws.Cells(r, 33).Value = fType & " @ " & NumTxt(sp) & " in along each frame member"
        r = r + 1
    End If
    If gSpliceTotal > 0 Then
        fType = ShopText("SpliceFastType")
        ws.Cells(r, 30).Value = "Splice fasteners (" & gSpliceTotal & " splice" & IIf(gSpliceTotal > 1, "s", "") & ")"
        If ShopNum("SpliceFastPerSide", perSide) And perSide > 0 Then
            ws.Cells(r, 32).Value = CLng(perSide) * 2 * gSpliceTotal
            ws.Cells(r, 33).Value = NumTxt(perSide) & " per side of joint" & IIf(Len(fType) > 0, ", " & fType, "")
        Else
            ws.Cells(r, 33).Value = "enter fasteners per side"
        End If
    End If
End Sub

' Hidden workbook names holding text state (BomSource = generated / edited / imported / cleared / loaded).
Public Sub SetNameText(ByVal nm As String, ByVal txt As String)
    On Error Resume Next
    ThisWorkbook.Names(nm).Delete
    ThisWorkbook.Names.Add Name:=nm, RefersTo:="=""" & Replace(txt, """", "'") & """", Visible:=False
    On Error GoTo 0
End Sub

Public Function GetNameText(ByVal nm As String) As String
    Dim s As String
    On Error Resume Next
    s = ThisWorkbook.Names(nm).RefersTo
    On Error GoTo 0
    If Left$(s, 2) = "=""" And Right$(s, 1) = """" Then s = Mid$(s, 3, Len(s) - 3)
    If Left$(s, 1) = "=" Then s = Mid$(s, 2)
    GetNameText = s
End Function

Public Sub SetBomSource(ByVal src As String)
    SetNameText "BomSource", src
End Sub

' A hand edit to the BOM or kerf after Generate: the Layout and SW export no longer match the BOM.
Public Sub MarkExportStale(ByVal reason As String)
    Dim ws As Worksheet, lay As Worksheet, wasProt As Boolean
    If gNestRefreshing Then Exit Sub
    SetNameText "ExportStale", reason
    On Error Resume Next
    Set lay = ThisWorkbook.Worksheets("Layout")
    If Not lay Is Nothing Then
        lay.Range("B3").Value = "STALE - " & reason & ": this layout and the SW export no longer match the BOM - press Generate"
        lay.Range("B3").Font.Color = RGB(185, 28, 28)
    End If
    Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    wasProt = ws.ProtectContents
    ws.Unprotect Password:=""
    ws.Range("P8").Value = "Export STALE - " & reason & " (press Generate)"
    ws.Range("P8").Font.Color = RGB(185, 28, 28)
    If wasProt Then ws.Protect Password:="", DrawingObjects:=False, Contents:=True, Scenarios:=True
    UpdateStatusLine ws
    On Error GoTo 0
End Sub

Public Function ExportStaleReason() As String
    ExportStaleReason = GetNameText("ExportStale")
End Function

' Called when Generate rewrites the SW export from the current BOM.
Public Sub ClearExportStale()
    Dim ws As Worksheet, wasProt As Boolean
    SetNameText "ExportStale", ""
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    wasProt = ws.ProtectContents
    ws.Unprotect Password:=""
    If Left$(CStr(ws.Range("P8").Value & ""), 12) = "Export STALE" Then ws.Range("P8").Value = ""
    ws.Range("P8").Font.Color = RGB(22, 101, 52)
    If wasProt Then ws.Protect Password:="", DrawingObjects:=False, Contents:=True, Scenarios:=True
    UpdateStatusLine ws
    On Error GoTo 0
End Sub

' Kerf D3 must be a number from 0 to 0.5 in. A rejected entry is put back to the last accepted value.
Public Function CheckKerfCell(ByVal ws As Worksheet) As Boolean
    Dim v As Variant, lastGood As String, msg As String, wasProt As Boolean
    v = ws.Range("D3").Value
    If Not IsEmpty(v) And VarType(v) <> vbString And IsNumeric(v) Then
        If CDbl(v) >= 0 And CDbl(v) <= 0.5 Then
            SetNameText "KerfLastGood", CStr(CDbl(v))
            If Left$(CStr(ws.Range("T10").Value & ""), 18) = "INPUT ERROR: Kerf " Then
                Application.EnableEvents = False
                wasProt = ws.ProtectContents
                ws.Unprotect Password:=""
                ApplyT10Message ws, "Kerf " & CStr(CDbl(v)) & " in accepted - press Generate to refresh the warnings", RGB(220, 252, 231), RGB(22, 101, 52)
                If wasProt Then ws.Protect Password:="", DrawingObjects:=False, Contents:=True, Scenarios:=True
                Application.EnableEvents = True
            End If
            CheckKerfCell = True
            Exit Function
        End If
    End If
    lastGood = GetNameText("KerfLastGood")
    If Len(lastGood) = 0 Or Not IsNumeric(lastGood) Then lastGood = "0.125"
    msg = "Kerf (D3) must be a number from 0 to 0.5 in: """ & CStr(v & "") & """ was rejected and " & lastGood & " in kept"
    Application.EnableEvents = False
    wasProt = ws.ProtectContents
    ws.Unprotect Password:=""
    ws.Range("D3").Value = Val(lastGood)
    ApplyT10Message ws, "INPUT ERROR: " & msg, RGB(254, 226, 226), RGB(153, 27, 27)
    If wasProt Then ws.Protect Password:="", DrawingObjects:=False, Contents:=True, Scenarios:=True
    Application.EnableEvents = True
    If Application.UserControl And Application.Visible Then MsgBox msg, vbExclamation, "Kerf"
End Function

Public Function HardwareBomQty(ByVal itemPrefix As String) As Variant
    Dim ws As Worksheet, r As Long
    Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    HardwareBomQty = ""
    For r = 27 To 32
        If Left$(CStr(ws.Cells(r, 30).Value & ""), Len(itemPrefix)) = itemPrefix Then HardwareBomQty = ws.Cells(r, 32).Value: Exit Function
    Next r
End Function

Private Function Dims3(ByVal a As Double, ByVal b As Double, ByVal c As Double) As String
    Dims3 = NumTxt(a) & "x" & NumTxt(b) & "x" & NumTxt(c)
End Function

Private Function IsYesCell(ByVal v As Variant) As Boolean
    Dim s As String
    s = UCase$(Trim$(CStr(v & "")))
    IsYesCell = (s = "YES" Or s = "Y" Or s = "TRUE" Or s = "ON" Or s = "1")
End Function

' Marks the derived outside/clear outputs as stale after an input edit (until the next Generate).
Public Sub MarkGeometryStale(Optional ByVal ws As Worksheet)
    Dim wasProt As Boolean
    On Error Resume Next
    If ws Is Nothing Then Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    If Len(CStr(ws.Range("P10").Value & "")) = 0 Then Exit Sub
    If left$(CStr(ws.Range("P10").Value & ""), 5) = "STALE" Then Exit Sub
    wasProt = ws.ProtectContents
    ws.Unprotect Password:=""
    ws.Range("P10").Value = "STALE - inputs changed, press Generate"
    ws.Range("P10:S11").Interior.Color = RGB(254, 243, 199)
    If wasProt Then ws.Protect Password:="", DrawingObjects:=False, Contents:=True, Scenarios:=True
    UpdateStatusLine ws
    On Error GoTo 0
End Sub

' After Calculate, name the TBD lines this job actually buys (qty > 0). C7 stays the priced sum.
Private Sub AppendJobTbdWarning(ByVal ws As Worksheet)
    Dim note As String, cur As String
    note = JobTbdExclusionNote()
    If Len(note) = 0 Then Exit Sub
    cur = CStr(ws.Range("T10").Value & "")
    If InStr(1, cur, note, vbTextCompare) > 0 Then Exit Sub
    If Left$(cur, 12) = "Geometry OK" Then
        ApplyT10Message ws, "WARNING: " & note & " | " & cur, RGB(254, 226, 226), RGB(153, 27, 27)
    ElseIf Len(cur) = 0 Then
        ApplyT10Message ws, "WARNING: " & note, RGB(254, 226, 226), RGB(153, 27, 27)
    Else
        ApplyT10Message ws, cur & " | " & note, RGB(254, 226, 226), RGB(153, 27, 27)
    End If
End Sub

' Outside (row 10) and clear (row 11) as long x short x high, plus T10 warnings / notes.
Private Sub WriteGeometryOutputs(ByVal ws As Worksheet, ByRef g As CrateGeom, ByVal warnText As String, ByVal noteText As String)
    Dim notes As String
    ws.Range("P10").Value = NumTxt(g.ODL) & " x " & NumTxt(g.ODW) & " x " & NumTxt(g.ODH) & IIf(g.palletOnly, " (pallet)", "")
    ws.Range("Q10").Value = Round(g.ODL, 4): ws.Range("R10").Value = Round(g.ODW, 4): ws.Range("S10").Value = Round(g.ODH, 4)
    ws.Range("P11").Value = NumTxt(g.l) & " x " & NumTxt(g.w) & IIf(g.palletOnly, "", " x " & NumTxt(g.h))
    ws.Range("Q11").Value = Round(g.l, 4): ws.Range("R11").Value = Round(g.w, 4): ws.Range("S11").Value = Round(g.h, 4)
    ws.Range("P10:S11").Interior.Color = RGB(236, 253, 245)
    If Len(noteText) > 0 Then notes = "NOTE: " & Replace(noteText, " | ", " | NOTE: ")
    If Len(warnText) = 0 Then
        ApplyT10Message ws, "Geometry OK - " & IIf(Len(notes) > 0, notes, "no warnings"), RGB(220, 252, 231), RGB(22, 101, 52)
    Else
        ApplyT10Message ws, "WARNING: " & warnText & IIf(Len(notes) > 0, " | " & notes, ""), RGB(254, 226, 226), RGB(153, 27, 27)
    End If
End Sub

' House-style counts in the retired stringer / deck input cells (now locked outputs).
Private Sub WriteHouseOutputs(ByVal ws As Worksheet, ByRef g As CrateGeom)
    Dim c As Range
    ws.Range("K4").Value = g.nSkid
    ws.Range("M4").Value = Round(g.forkGap, 4)
    If LayoutRevAtLeastAD() Then
        SyncChoicePanel ws, g.skidBuild, StrChoiceText(g.strProf, IIf(g.strOnEdge, "on edge", "flat"))
    Else
        ws.Range("J5").Value = "Stringers (" & g.strProf & IIf(g.strOnEdge, " on edge", " flat") & ")"
    End If
    ws.Range("K5").Value = g.nStr
    If g.deckPly Then
        ws.Range("L5").Value = "Deck sheets (" & g.deckMat & ")"
        ws.Range("M5").Value = g.deckPieces
        ws.Range("K6").Value = "solid"
    Else
        ws.Range("L5").Value = "Deck boards (" & g.deckProf & ")"
        ws.Range("M5").Value = g.nDeck
        ws.Range("K6").Value = Round(g.deckGap, 4)
    End If
    ws.Range("M6").Value = Round(g.hSkid, 4)
    If LayoutRevAtLeastAA() Then
        If Not g.weightSet Then
            ws.Range("K7").Value = ChrW(8211)
            SetRangeNote ws.Range("K7"), "enter weight in AE7"
        Else
            ws.Range("K7").Value = g.tier
            On Error Resume Next
            ws.Range("K7").ClearComments
            On Error GoTo 0
        End If
    Else
        ws.Range("K7").Value = g.tier
    End If
    Set c = ShopCell("ForkOpening")
    If Not c Is Nothing Then c.Value = g.forkText
End Sub

Private Function CellNum(ByVal c As Range, ByRef v As Double, ByRef isBlank As Boolean) As Boolean
    Dim s As String
    s = Trim$(CStr(c.Value & ""))
    isBlank = (Len(s) = 0)
    If isBlank Then v = 0: CellNum = True: Exit Function
    If IsNumeric(c.Value) Then v = CDbl(c.Value): CellNum = True Else CellNum = False
End Function

Private Sub CheckRange(ByRef msg As String, ByVal c As Range, ByVal label As String, ByVal lo As Double, ByVal hi As Double, _
    ByVal allowBlank As Boolean, ByVal loInclusive As Boolean, Optional ByVal wholeNumber As Boolean = False)
    Dim v As Double, b As Boolean, bad As String
    If Not CellNum(c, v, b) Then
        bad = label & " (" & c.Address(False, False) & ") must be a number, not """ & CStr(c.Value & "") & """"
    ElseIf b Then
        If Not allowBlank Then bad = label & " (" & c.Address(False, False) & ") is blank"
    ElseIf (loInclusive And v < lo) Or (Not loInclusive And v <= lo) Or v > hi Then
        bad = label & " (" & c.Address(False, False) & ") = " & NumTxt(v) & " is out of range: must be " & _
              IIf(loInclusive, "from " & NumTxt(lo), "more than " & NumTxt(lo)) & " up to " & NumTxt(hi)
    ElseIf wholeNumber And v <> Int(v) Then
        bad = label & " (" & c.Address(False, False) & ") must be a whole number"
    End If
    If Len(bad) > 0 Then msg = msg & IIf(Len(msg) > 0, " | ", "") & bad
End Sub

' Positive numbers with sane shop maximums; returns "" when every input is usable.
Public Function ValidateDesignerInputs(Optional ByVal ws As Worksheet) As String
    Dim msg As String
    Dim wtLb As Double, wtCls As String
    If ws Is Nothing Then Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    CheckRange msg, ws.Range("K2"), "Product length", 0, 480, False, False
    CheckRange msg, ws.Range("M2"), "Product width", 0, 480, False, False
    CheckRange msg, ws.Range("K3"), "Product height (0 = pallet)", 0, 240, False, True
    CheckRange msg, ws.Range("M3"), "Air gap per side", 0, 24, True, True
    CheckRange msg, ws.Range("K11"), "Top gap", 0, 24, True, True
    CheckRange msg, ws.Range("M11"), "Bottom cushion gap", 0, 24, True, True
    On Error Resume Next
    If LayoutRevAtLeastZ() Then
        If WeightInput(ThisWorkbook.Names("JobWeight").RefersToRange.Value, wtLb, wtCls) Then
            If wtLb <= 0 Or wtLb > 20000 Then
                msg = msg & IIf(Len(msg) > 0, " | ", "") & "Product weight must be from 1 to 20000 lb or a listed class"
            End If
        End If
    Else
        CheckRange msg, ThisWorkbook.Names("JobWeight").RefersToRange, "Product weight (lb)", 0, 20000, True, True
    End If
    On Error GoTo 0
    CheckShop msg, "ScabLenFactor", "Scab length factor", 0, 20, False
    CheckShop msg, "GussetThick", "Gusset thickness", 0, 1.5, False
    CheckShop msg, "SpliceFastPerSide", "Splice fasteners per side", 1, 50, True, True
    CheckShop msg, "SpliceKeepOut", "Splice keep-out distance", 0, 60, True
    CheckShop msg, "SpliceStagger", "Splice stagger", 0, 120, True
    CheckShop msg, "LiftPoints", "Lift / tie-down points", 0, 240, False
    ValidateHouseInputs msg
    ValidateDesignerInputs = msg
End Function

' HOUSE STYLE INPUTS (AH36:AH59; AH35 SkidBuild is superseded by opt_Skid). Span limits and the 4-way notch
' size are required (the reference values are pre-filled); the other numbers may be blank, which the
' generator reports as a warning or note.
Private Sub ValidateHouseInputs(ByRef msg As String)
    Dim c As Range, s As Variant, a As Double, b As Double
    CheckHouse msg, "PSkidMax", "Max skid spacing", 5.5, 240, True, False, "27.25"
    CheckHouse msg, "SStrMax", "Max stringer spacing", 5.5, 240, True, False, "12.8125"
    CheckHouse msg, "SVertMax", "Max vertical stud spacing", 0, 240, False, False, "53"
    CheckHouse msg, "HRailMax", "Max horizontal rail spacing", 0, 240, False, False, "29"
    CheckHouse msg, "SLidMax", "Max lid cleat spacing (long)", 0, 240, False, False, "56.125"
    CheckHouse msg, "SLidShortMax", "Max lid cleat spacing (short)", 0, 240, False, False, "28"
    CheckHouse msg, "DeckGapMin", "Minimum deck gap", 0, 5, True, False, "0.1"
    CheckHouse msg, "DeckFit", "Deck fit clearance", 0, 2, True, False, "0"
    CheckHouse msg, "DeckGapMax", "Maximum deck gap", 0, 12, False, True
    CheckHouse msg, "ForkHMin", "Minimum fork-entry height", 0, 24, False, True
    CheckHouse msg, "ForkGapMin", "Least gap between skids", 0, 240, False, True
    CheckHouse msg, "LidJoistMaxSp", "Lid joist max spacing", 0, 240, False, True
    CheckHouse msg, "TierWA", "Tier A max weight", 0, 100000, False, True
    CheckHouse msg, "TierWB", "Tier B max weight", 0, 100000, False, True
    CheckHouse msg, "TierWC", "Tier C max weight", 0, 100000, False, True
    CheckHouse msg, "TierTB", "Tier B sheathing thickness", 0, 3, False, True
    CheckHouse msg, "TierTC", "Tier C sheathing thickness", 0, 3, False, True
    CheckHouse msg, "FastSpacing", "Fastener spacing", 0, 48, False, True
    CheckHouse msg, "NotchWidth", "4-way NotchWidth", 0, 48, False, False, "9"
    CheckHouse msg, "NotchDepth", "4-way NotchDepth", 0, 6, False, False, "1.5"
    For Each s In Array("DiagBracing", "StackLid")
        Set c = ShopCell(CStr(s))
        If Not c Is Nothing Then
            Select Case UCase$(Trim$(CStr(c.Value & "")))
                Case "", "YES", "NO"
                Case Else: msg = msg & IIf(Len(msg) > 0, " | ", "") & ShopLabel(CStr(s)) & " must be Yes or No, not """ & CStr(c.Value & "") & """"
            End Select
        End If
    Next s
    If CellPos("TierWA", a) And CellPos("TierWB", b) Then
        If b < a Then msg = msg & IIf(Len(msg) > 0, " | ", "") & "Tier B max weight (" & ShopCell("TierWB").Address(False, False) & ") must not be below Tier A max weight"
    End If
    If CellPos("TierWB", a) And CellPos("TierWC", b) Then
        If b < a Then msg = msg & IIf(Len(msg) > 0, " | ", "") & "Tier C max weight (" & ShopCell("TierWC").Address(False, False) & ") must not be below Tier B max weight"
    End If
End Sub

Private Function CellPos(ByVal nm As String, ByRef v As Double) As Boolean
    Dim c As Range
    Set c = ShopCell(nm)
    If c Is Nothing Then Exit Function
    If Len(Trim$(CStr(c.Value & ""))) = 0 Or Not IsNumeric(c.Value) Then Exit Function
    v = CDbl(c.Value)
    CellPos = (v > 0)
End Function

Private Sub CheckHouse(ByRef msg As String, ByVal nm As String, ByVal label As String, ByVal lo As Double, ByVal hi As Double, _
    ByVal loInclusive As Boolean, ByVal allowBlank As Boolean, Optional ByVal refVal As String = "")
    Dim c As Range, before As String
    Set c = ShopCell(nm)
    If c Is Nothing Then Exit Sub
    before = msg
    CheckRange msg, c, label, lo, hi, allowBlank, loInclusive
    If msg <> before And Len(refVal) > 0 And Len(Trim$(CStr(c.Value & ""))) = 0 Then
        msg = msg & " - enter it (reference value " & refVal & ", confirm)"
    End If
End Sub

Private Function ShopCellValue(ByVal nm As String) As Variant
    Dim c As Range
    Set c = ShopCell(nm)
    If c Is Nothing Then ShopCellValue = "" Else ShopCellValue = c.Value
End Function

Private Sub CheckShop(ByRef msg As String, ByVal nm As String, ByVal label As String, ByVal lo As Double, ByVal hi As Double, _
    ByVal loInclusive As Boolean, Optional ByVal wholeNumber As Boolean = False)
    Dim c As Range
    Set c = ShopCell(nm)
    If Not c Is Nothing Then CheckRange msg, c, label, lo, hi, True, loInclusive, wholeNumber
End Sub

Public Sub GenerateCrateFromSize()
    GenerateCrate False
End Sub

' silent = True is for the test harness only (no confirm / result dialogs).
Public Sub GenerateCrate(ByVal silent As Boolean)
    Dim ws As Worksheet
    Dim g As CrateGeom
    Dim prodL As Double, prodW As Double, prodH As Double, gap As Double, t As Double
    Dim ans As VbMsgBoxResult
    Dim modeMsg As String, reorientMsg As String, warnText As String, inputErr As String, noteText As String
    Dim lumberRow As Long, panelRow As Long
    Dim layDown As Boolean
    Dim i As Long, sp As Double, grade As String

    Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    On Error Resume Next
    ws.Unprotect Password:=""
    On Error GoTo 0
    ShowSkidBuildSuperseded ws
    If LayoutRevAtLeastX() Then EnsureT10DisplayLayout ws

    inputErr = ValidateDesignerInputs(ws)
    If Len(inputErr) > 0 Then
        ClearGeneratedResults ws, inputErr
        If LayoutRevAtLeastZ() Then ClearDesignRuleResults
        ApplyT10Message ws, "INPUT ERROR: " & inputErr, RGB(254, 226, 226), RGB(153, 27, 27)
        UpdateStatusLine ws, "GENERATE FAILED - " & inputErr & ". Old results cleared; fix the input and press Generate."
        If Not silent And Application.UserControl And Application.Visible Then
            MsgBox "Fix these inputs, then Generate again:" & vbCrLf & vbCrLf & _
                Replace(inputErr, " | ", vbCrLf), vbExclamation, "Generate"
        End If
        ProtectDesignerSheet ws
        Exit Sub
    End If

    prodL = Val(ws.Range("K2").Value & "")
    prodW = Val(ws.Range("M2").Value & "")
    prodH = Val(ws.Range("K3").Value & "")
    gap = Val(ws.Range("M3").Value & "")
    If gap < 0 Then gap = 0

    layDown = IsYesCell(ws.Range("M10").Value)
    If IsNumeric(ws.Range("K11").Value) And Len(CStr(ws.Range("K11").Value & "")) > 0 Then
        g.topGap = Application.Max(0, CDbl(ws.Range("K11").Value))
    Else
        g.topGap = gap
    End If
    g.botGap = Application.Max(0, Val(ws.Range("M11").Value & ""))

    g.palletOnly = (prodH <= 0)

    ' Orientation: keep L/W/H as entered (H up) unless lay-down is allowed.
    reorientMsg = ""
    If layDown And Not g.palletOnly Then
        If prodL < prodH And prodL <= prodW Then
            reorientMsg = Dims3(prodL, prodW, prodH)
            t = prodL: prodL = prodH: prodH = t
        ElseIf prodW < prodH Then
            reorientMsg = Dims3(prodL, prodW, prodH)
            t = prodW: prodW = prodH: prodH = t
        End If
        If Len(reorientMsg) > 0 Then reorientMsg = reorientMsg & " reoriented to " & Dims3(prodL, prodW, prodH) & " - part lies on side"
    End If
    g.prodL = prodL: g.prodW = prodW: g.prodH = prodH: g.gap = gap

    If LayoutRevAtLeastAD() Then EffBaselineCompute g
    ComputeHouseGeom g
    If Len(g.fail) > 0 Then
        ClearGeneratedResults ws, g.fail
        If LayoutRevAtLeastZ() Then ClearDesignRuleResults
        ApplyT10Message ws, "DESIGN FAIL: " & g.fail & " - nothing generated", RGB(254, 226, 226), RGB(153, 27, 27)
        ws.Range("P10").Value = "DESIGN FAIL - see status line"
        ws.Range("P10:S11").Interior.Color = RGB(254, 243, 199)
        MarkExportStale "design failed"
        UpdateStatusLine ws, "GENERATE FAILED - " & g.fail & ". Old results cleared; fix the input and press Generate."
        If Not silent And Application.UserControl And Application.Visible Then
            MsgBox "DESIGN FAIL - nothing was generated:" & vbCrLf & vbCrLf & _
                Replace(g.fail, " | ", vbCrLf), vbCritical, "Generate"
        End If
        ProtectDesignerSheet ws
        Exit Sub
    End If
    BuildHouseMembers g
    PlanHouseBom g
    If LayoutRevAtLeastZ() Then FinishDesignRules g

    warnText = reorientMsg
    If Len(g.warn) > 0 Then warnText = warnText & IIf(Len(warnText) > 0, " | ", "") & g.warn
    If Len(gSpWarn) > 0 Then warnText = warnText & IIf(Len(warnText) > 0, " | ", "") & gSpWarn
    If gOutN > 30 Then warnText = warnText & IIf(Len(warnText) > 0, " | ", "") & _
        "Lumber BOM needs " & gOutN & " lines but the Designer holds 30 - lines after row 42 are missing"
    If gPanN > 30 Then warnText = warnText & IIf(Len(warnText) > 0, " | ", "") & _
        "Panel BOM needs " & gPanN & " lines but the Designer holds 30 - lines after row 42 are missing"
    noteText = g.note
    If Len(ShopText("FastType")) = 0 Or Not ShopNum("FastSpacing", sp) Then noteText = noteText & IIf(Len(noteText) > 0, " | ", "") & _
        "Fastener type / spacing (" & ShopCellAddr("FastType") & ", " & ShopCellAddr("FastSpacing") & ") blank: no sheathing fastener line on the BOM"
    grade = ShopText("SpeciesGrade")
    If Len(grade) = 0 Then
        noteText = noteText & IIf(Len(noteText) > 0, " | ", "") & "Lumber species / grade (" & ShopCellAddr("SpeciesGrade") & ") not set"
    Else
        noteText = noteText & IIf(Len(noteText) > 0, " | ", "") & "Lumber species / grade: " & grade
    End If

    modeMsg = IIf(g.palletOnly, "HOUSE-STYLE PALLET", "HOUSE-STYLE CRATE") & vbCrLf & _
              "Clear inside " & Dims3(g.l, g.w, g.h) & " (long x short x high)" & vbCrLf & _
              "Outside " & Dims3(g.ODL, g.ODW, g.ODH) & vbCrLf & _
              "Skids: " & g.nSkid & " x " & g.skidBuild & " across the short side, fork gaps " & NumTxt(g.forkGap) & " in" & vbCrLf & _
              "Stringers: " & g.nStr & " x " & g.strProf & IIf(g.strOnEdge, " on edge", " flat") & " along the long side" & vbCrLf & _
              IIf(g.deckPly, "Deck: " & g.deckPieces & " x " & g.deckMat & " sheet" & IIf(g.nBlk > 0, ", blocking at " & g.nBlk & " seam(s)", ""), _
                  "Deck: " & g.nDeck & " x " & g.deckProf & " flat, gap " & NumTxt(g.deckGap) & " in" & _
                  IIf(g.hasFiller, " + filler " & NumTxt(g.fillerW) & " in", "")) & vbCrLf & _
              g.forkText
    If Not g.palletOnly Then
        modeMsg = modeMsg & vbCrLf & "Walls: " & IIf(g.hasWalls, g.wallMat & ", " & g.frameOpt & " frames outside", _
                  "(none) - open " & g.frameOpt & " frames with diagonals") & vbCrLf & _
                  "Lid: " & IIf(g.hasLid, g.lidMat & " with " & g.lidProf & " cleats on top" & IIf(g.nJ > 0, ", " & g.nJ & " joists under", ""), "(none)")
    End If
    If Len(warnText) > 0 Then modeMsg = modeMsg & vbCrLf & vbCrLf & "WARNING: " & Replace(warnText, " | ", vbCrLf & "WARNING: ")

    If Not silent Then
        ans = MsgBox(modeMsg & vbCrLf & vbCrLf & "Replace current lumber + panel BOM?", vbOKCancel + vbQuestion, "Generate")
        If ans <> vbOK Then
            ProtectDesignerSheet ws
            Exit Sub
        End If
    End If

    Application.EnableEvents = False
    gNestRefreshing = True

    ws.Range("B13:F42").ClearContents
    ws.Range(ws.Cells(13, 15), ws.Cells(42, 17)).ClearContents
    ws.Range(ws.Cells(13, 18), ws.Cells(42, 20)).ClearContents

    lumberRow = 13
    For i = 1 To gOutN
        PutLumber ws, lumberRow, gOutDesc(i), gOutProf(i), gOutCut(i), gOutQty(i), gOutNote(i)
    Next i

    panelRow = 13
    For i = 1 To gPanN
        PutPanel ws, panelRow, gPanDesc(i), gPanMat(i), gPanW(i), gPanH(i), gPanQty(i), gPanNote(i)
    Next i
    WriteHardwareBom ws, g
    SetBomSource "generated"

    WriteHouseOutputs ws, g
    WriteGeometryOutputs ws, g, warnText, noteText

    gNestRefreshing = False
    Application.EnableEvents = True
    Application.Calculate
    AppendJobTbdWarning ws
    WriteSWExportPlacement g

    RefreshPanelNest
    If LayoutRevAtLeastAD() Then EffWriteSummary g: ProtectDesignerSheet ws
    ShowViewBoth
    On Error Resume Next
    ws.Range("K2").Select
    On Error GoTo 0

    If Not silent Then
        If g.palletOnly Then
            MsgBox "Pallet generated." & vbCrLf & modeMsg, IIf(Len(warnText) > 0, vbExclamation, vbInformation), "Generate Pallet"
        Else
            MsgBox "Crate generated." & vbCrLf & modeMsg, IIf(Len(warnText) > 0, vbExclamation, vbInformation), "Generate Crate"
        End If
    End If
    UpdatePalletModeUI ws
    UpdateStatusLine ws
End Sub

Private Function NormNone(ByVal s As String) As String
    Dim u As String
    u = LCase$(Trim$(s))
    u = Replace(u, " ", "")
    If u = "" Or u = "(none)" Or u = "none" Or u = "-" Or u = "n/a" Then
        NormNone = ""
    Else
        NormNone = Trim$(s)
    End If
End Function









Public Sub UpdatePalletModeUI(Optional ByVal ws As Worksheet)
    Dim pallet As Boolean
    Dim wasProt As Boolean
    On Error Resume Next
    If ws Is Nothing Then Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    wasProt = ws.ProtectContents
    ws.Unprotect Password:=""
    pallet = (Val(ws.Range("K3").Value & "") <= 0)

    If pallet Then
        ws.Range("N3").Value = "Wall (crate only)"
        ws.Range("N3").Font.Color = RGB(100, 116, 139)
        ws.Range("N3").Font.Size = 8
        ws.Range("N3").Interior.Color = RGB(226, 232, 240)
        ws.Range("N6").Value = "Lid (crate only)"
        ws.Range("N6").Font.Color = RGB(100, 116, 139)
        ws.Range("N6").Font.Size = 8
        ws.Range("N6").Interior.Color = RGB(226, 232, 240)
        ws.Range("N4").Interior.Color = RGB(236, 239, 244)
        ws.Range("N4").Font.Color = RGB(100, 116, 139)
        ws.Range("N4").Locked = True
        ws.Range("N5").Interior.Color = RGB(236, 239, 244)
        ws.Range("N5").Font.Color = RGB(100, 116, 139)
        ws.Range("N5").Locked = True
    Else
        If LayoutRevAtLeastAA() Then
            ' Rev AA: one header; the "< walls" / "< lid" labels sit beside N4 / N5 in O4 / O5.
            ws.Range("N3").Value = "Sheathing material"
            ws.Range("N6").Value = ""
        Else
            ws.Range("N3").Value = "Wall material"
            ws.Range("N6").Value = "Lid material"
        End If
        ws.Range("N3").Font.Color = RGB(100, 116, 139)
        ws.Range("N3").Font.Size = 8
        ws.Range("N3").Interior.Color = RGB(226, 232, 240)
        ws.Range("N6").Font.Color = RGB(100, 116, 139)
        ws.Range("N6").Font.Size = 8
        ws.Range("N6").Interior.Color = RGB(226, 232, 240)
        ws.Range("N4").Interior.Color = RGB(252, 245, 228)
        ws.Range("N4").Font.Color = RGB(0, 0, 0)
        ws.Range("N4").Font.Bold = True
        ws.Range("N4").Locked = False
        ws.Range("N5").Interior.Color = RGB(252, 245, 228)
        ws.Range("N5").Font.Color = RGB(0, 0, 0)
        ws.Range("N5").Font.Bold = True
        ws.Range("N5").Locked = False
    End If

    LockDesignerInputs ws
    If wasProt Then
        ws.Protect Password:="", DrawingObjects:=False, Contents:=True, Scenarios:=True
    End If
    On Error GoTo 0
End Sub


' INPUT cells unlocked; retired inputs (pack 4 cells, SkidBuild AH35) and the house-style outputs in
' K4:M7 / K10 locked; the CONSTRUCTION OPTIONS cells unlocked.
Private Sub LockDesignerInputs(ByVal ws As Worksheet)
    Dim nm As Variant, c As Range
    ws.Range("K2:K3").Locked = False
    ws.Range("M2:M3").Locked = False
    ws.Range("D3").Locked = False
    ws.Range("K11").Locked = False
    ws.Range("M10:M11").Locked = False
    ws.Range("K4:K7,M4:M7,K10").Locked = True
    ws.Range("AH14:AH23").Locked = False
    ws.Range("AH14,AH15,AH23").Locked = True
    ws.Range("AH35:AH59").Locked = False
    ws.Range("AH35").Locked = True
    If LayoutRevAtLeastAD() Then ws.Range("J4:J6").Locked = False
    For Each nm In Split(OPTION_INPUTS, ",")
        Set c = ShopCell(CStr(nm))
        If Not c Is Nothing Then c.MergeArea.Locked = False
    Next nm
End Sub

Public Sub ProtectDesignerSheet(Optional ByVal ws As Worksheet)
    On Error Resume Next
    If ws Is Nothing Then Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    LockDesignerInputs ws
    ws.Range("B13:F42").Locked = False
    ws.Range("O13:T42").Locked = False
    If Val(ws.Range("K3").Value & "") > 0 Then
        ws.Range("N4:N5").Locked = False
    Else
        ws.Range("N4:N5").Locked = True
    End If
    ApplyBomProfileDropdowns ws
    ws.Protect Password:="", DrawingObjects:=False, Contents:=True, Scenarios:=True
    On Error GoTo 0
End Sub




Public Sub ShadePooledRows()
    Dim ws As Worksheet, r As Long
    Dim g As Long, inp As Long
    Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    On Error Resume Next
    ws.Unprotect Password:=""
    g = RGB(226, 232, 240)
    inp = RGB(252, 245, 228)
    For r = 13 To 42
        If CStr(ws.Cells(r, 7).Value & "") = "pooled" Or CStr(ws.Cells(r, 7).Value & "") = "(pooled)" Then
            ws.Range(ws.Cells(r, 1), ws.Cells(r, 12)).Interior.Color = g
        ElseIf Len(Trim$(CStr(ws.Cells(r, 2).Value & ""))) > 0 Or Len(Trim$(CStr(ws.Cells(r, 3).Value & ""))) > 0 Then
            ws.Range(ws.Cells(r, 2), ws.Cells(r, 6)).Interior.Color = inp
            ws.Cells(r, 1).Interior.ColorIndex = -4142
            ws.Range(ws.Cells(r, 7), ws.Cells(r, 12)).Interior.ColorIndex = -4142
        End If
        If CStr(ws.Cells(r, 21).Value & "") = "pooled" Or CStr(ws.Cells(r, 21).Value & "") = "(pooled)" Then
            ws.Range(ws.Cells(r, 14), ws.Cells(r, 26)).Interior.Color = g
        ElseIf Len(Trim$(CStr(ws.Cells(r, 15).Value & ""))) > 0 Or Len(Trim$(CStr(ws.Cells(r, 16).Value & ""))) > 0 Then
            ws.Range(ws.Cells(r, 15), ws.Cells(r, 17)).Interior.Color = inp
            ws.Range(ws.Cells(r, 18), ws.Cells(r, 20)).Interior.Color = inp
            ws.Cells(r, 14).Interior.ColorIndex = -4142
            ws.Range(ws.Cells(r, 21), ws.Cells(r, 26)).Interior.ColorIndex = -4142
        End If
    Next r
End Sub





