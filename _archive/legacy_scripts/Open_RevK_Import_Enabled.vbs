Dim fso, root, xl, wb
Set fso = CreateObject("Scripting.FileSystemObject")
root = fso.GetParentFolderName(fso.GetParentFolderName(fso.GetParentFolderName(WScript.ScriptFullName)))
Set xl = CreateObject("Excel.Application")
xl.Visible = True
xl.AutomationSecurity = 1
Set wb = xl.Workbooks.Open(root & "\_archive\old_revisions\Lumber_Efficiency_Designer_Calculator_RevK.xlsm")
xl.StatusBar = "Rev K opened with macros enabled"
