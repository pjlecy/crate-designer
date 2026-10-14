import os
W=os.environ.get('REVAI_WORK','.')
import re
bas = open(os.environ['REVAI_ROOT']+'/sw_macros/ExportCrateWeldment.bas', encoding='ascii').read().replace('\r\n','\n')
def rep(s, a, b, count=1):
    assert s.count(a) == count, (a, s.count(a)); return s.replace(a, b)
bas = rep(bas, 'Attribute VB_Name = "ExportCrateWeldment"', 'Attribute VB_Name = "SWWeldment"')
bas = rep(bas, "' SolidWorks VBA macro SOURCE", "' Rev AI: this module lives INSIDE the workbook and drives SolidWorks over COM.\n' No .swp / .bas import is needed. Excel's Export to SolidWorks calls SWW_RunExport.\n' (Original header follows.)\n' SolidWorks VBA macro SOURCE")
bas = re.sub(r'(?m)^(Sub|Function) ', r'Private \1 ', bas)
assert not re.search(r'(?m)^Public ', bas)
bas = rep(bas, 'Application.SldWorks', 'SwwApp()', 3)
bas = rep(bas, 'Dim gDrawMsg As String\n', '''Dim gDrawMsg As String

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
''')
bas = rep(bas, '''    Set fso = CreateObject("Scripting.FileSystemObject")
    DesignerRoot = ""
''', '''    Set fso = CreateObject("Scripting.FileSystemObject")
    DesignerRoot = ""

    ' Rev AI: running inside the workbook, so the designer folder is the workbook folder.
    If Len(ThisWorkbook.Path) > 0 Then
        If fso.FolderExists(ThisWorkbook.Path) Then
            DesignerRoot = ThisWorkbook.Path
            Exit Function
        End If
    End If
''')
# ReadDrawingCells: read the live cells by name instead of unzipping the saved file
i = bas.index('Private Sub ReadDrawingCells('); j = bas.index('End Sub', i) + len('End Sub')
bas = bas[:i] + '''Private Sub ReadDrawingCells(ByVal root As String, ByRef templateSpec As String, ByRef exportFlag As String, ByRef readOk As Boolean)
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
End Sub''' + bas[j:]
open(W+'/src_new_SWWeldment.txt','wb').write(bas.replace('\n','\r\n').encode('cp1252'))

ui = open(W+'/src/UIHelpers.txt','rb').read().decode('cp1252')
nl = '\r\n'
u = ui.replace('\r\n','\n')
u = rep(u, '    macroPath = root & "\\sw_macros\\ExportCrateWeldment.swp"\n', '')
i = u.index('    If Not fso.FileExists(macroPath) Then'); j = u.index('    End If\n', u.index('GoTo Finish', i)) + len('    End If\n')
u = u[:i] + '''    ' Rev AI: the SolidWorks export code is inside this workbook (module SWWeldment).
    EnsureDefaultProfiles root
''' + u[j:]
u = rep(u, '''    If swApp Is Nothing Then
        exePath = FindSolidWorksExe()''', '''    If swApp Is Nothing Then
        statusCell.Value = "Starting SolidWorks..."
        On Error Resume Next
        Set swApp = CreateObject("SldWorks.Application")
        On Error GoTo 0
    End If

    If swApp Is Nothing Then
        exePath = FindSolidWorksExe()''')
i = u.index('    swApp.Visible = True\n    launched = False'); j = u.index('AfterRun:\n')
u = u[:i] + '''    swApp.Visible = True
    launched = False
    statusCell.Value = "Building the crate in SolidWorks (" & n & " members)..."
    DoEvents
    Err.Clear
    On Error Resume Next
    SWWeldment.SWW_RunExport swApp
    runErr = Err.Number
    exePath = Err.Description
    On Error GoTo 0
    launched = (runErr = 0)

''' + u[j:]
i = u.index('    If Not launched Then', u.index('AfterRun:')); j = u.index('Finish:\n', i)
u = u[:i] + '''    If Not launched Then
        statusCell.Value = "SolidWorks export stopped: error " & runErr & " " & exePath
        If Not silent Then
            MsgBox "SolidWorks export stopped with error " & runErr & ":" & vbCrLf & exePath & vbCrLf & vbCrLf & _
                   "See Exports\\crate_designer_log.txt.", vbExclamation, "Export to SolidWorks"
        End If
    Else
        statusCell.Value = "SolidWorks export finished (" & n & " members) - see the SolidWorks report"
    End If

''' + u[j:]
u = u.replace('''                       "  1. Optional: run CreateLumberProfiles once" & vbCrLf & _
                       "  2. Tools > Macro > Run > ExportCrateWeldment.swp (main)" & vbCrLf & _
                       "     (builds solids even without weldment profiles)", _''', '''                       "open this workbook and click Export to SolidWorks.", _''')
u = rep(u, 'Private Function FindSolidWorksExe() As String', '''' Rev AI: default sw_profiles\\profile_map.csv (actual dressed sizes) so no extra folder is needed.
' Without .sldlfp profile files the export builds solid boxes, which is the tested SW 2024 path.
Private Sub EnsureDefaultProfiles(ByVal root As String)
    Dim fso As Object, ts As Object, d As String
    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    d = root & "\\sw_profiles"
    If Not fso.FolderExists(d) Then fso.CreateFolder d
    If Not fso.FileExists(d & "\\profile_map.csv") Then
        Set ts = fso.CreateTextFile(d & "\\profile_map.csv", True)
        ts.WriteLine "ProfileKey,File,WidthIn,HeightIn,Notes"
        ts.WriteLine "1x4,1x4.sldlfp,3.5,0.75,default"
        ts.WriteLine "1x6,1x6.sldlfp,5.5,0.75,default"
        ts.WriteLine "2x3,2x3.sldlfp,2.5,1.5,default"
        ts.WriteLine "2x4,2x4.sldlfp,3.5,1.5,default"
        ts.WriteLine "2x6,2x6.sldlfp,5.5,1.5,default"
        ts.WriteLine "2x8,2x8.sldlfp,7.25,1.5,default"
        ts.WriteLine "4x4,4x4.sldlfp,3.5,3.5,default"
        ts.WriteLine "4x6,4x6.sldlfp,5.5,3.5,default"
        ts.WriteLine "6x6,6x6.sldlfp,5.5,5.5,default"
        ts.Close
    End If
    If Not fso.FolderExists(root & "\\Exports") Then fso.CreateFolder root & "\\Exports"
    On Error GoTo 0
End Sub

Private Function FindSolidWorksExe() As String''')
assert 'RunMacro2' not in u and 'macroPath' in u
open(W+'/src_new_UIHelpers.txt','wb').write(u.replace('\n','\r\n').encode('cp1252'))
print('ok')
