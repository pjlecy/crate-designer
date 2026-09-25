import shutil, sys, tempfile
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from xl_safe import excel_app, run_macro

DBG = '''
Public Function DbgHdr() As String
    Dim s As String
    On Error Resume Next
    s = "names=" & ThisWorkbook.Names("JobNo").RefersToRange.Text
    If Err.Number <> 0 Then s = s & " ERR1 " & Err.Description: Err.Clear
    Application.PrintCommunication = False
    If Err.Number <> 0 Then s = s & " ERR2 " & Err.Description: Err.Clear
    ThisWorkbook.Worksheets("Cut List").PageSetup.LeftHeader = "vba " & ThisWorkbook.Names("JobNo").RefersToRange.Text
    If Err.Number <> 0 Then s = s & " ERR3 " & Err.Description: Err.Clear
    Application.PrintCommunication = True
    If Err.Number <> 0 Then s = s & " ERR4 " & Err.Description: Err.Clear
    DbgHdr = s & " | hdr=" & ThisWorkbook.Worksheets("Cut List").PageSetup.LeftHeader
End Function

Public Function DbgHdr3() As String
    Dim s As String, nm As Variant
    On Error Resume Next
    For Each nm In Array("Designer Calculator", "Cut List", "Purchase Summary", "Layout")
        s = s & nm & " prot=" & ThisWorkbook.Worksheets(CStr(nm)).ProtectContents
        ThisWorkbook.Worksheets(CStr(nm)).PageSetup.LeftHeader = "nobatch " & nm
        If Err.Number <> 0 Then s = s & " ERR " & Err.Description: Err.Clear
        s = s & " -> " & ThisWorkbook.Worksheets(CStr(nm)).PageSetup.LeftHeader & "; "
    Next nm
    DbgHdr3 = s
End Function

Private Function NT(ByVal nm As String) As String
    On Error Resume Next
    NT = Trim$(CStr(ThisWorkbook.Names(nm).RefersToRange.Text & ""))
End Function

Public Function DbgHdr2() As String
    Dim lh As String
    lh = "&B" & Replace("Job " & NT("JobNo"), "&", "&&") & "&B"
    UpdatePrintHeaders
    DbgHdr2 = "lh=" & lh & " | after=" & ThisWorkbook.Worksheets("Cut List").PageSetup.LeftHeader & " | des=" & ThisWorkbook.Worksheets("Designer Calculator").PageSetup.LeftHeader
End Function
'''

src = Path(sys.argv[1]).resolve()
tmp = Path(tempfile.mkdtemp()) / src.name
shutil.copy2(src, tmp)
with excel_app(need_vbom=True) as xl:
    wb = xl.Workbooks.Open(str(tmp), UpdateLinks=0)
    try:
        ws = wb.Worksheets("Designer Calculator")
        ws.Unprotect("")
        ws.Range("AE2").Value = "T-77"
        m = wb.VBProject.VBComponents.Add(1)
        m.CodeModule.AddFromString(DBG)
        run_macro(xl, "ProtectDesignerSheet")
        print(run_macro(xl, "DbgHdr3"))
        print(run_macro(xl, "DbgHdr2"))
        print(run_macro(xl, "DbgHdr"))
    finally:
        wb.Close(False)
