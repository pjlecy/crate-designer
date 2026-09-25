Dim xl, wb
Set xl = CreateObject("Excel.Application")
xl.Visible = True
xl.AutomationSecurity = 1
Set wb = xl.Workbooks.Open("c:\\Users\\fp6016aa\\Documents\\crate designer\\Lumber_Efficiency_Designer_Calculator_RevK.xlsm")
xl.StatusBar = "Rev K opened with macros enabled"
