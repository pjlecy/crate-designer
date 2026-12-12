Option Explicit

Private Sub Workbook_Open()
    On Error Resume Next
    Dim ws As Worksheet
    Dim xlMsg As String, folderMsg As String
    xlMsg = CheckExcelVersion()
    folderMsg = DesignerFolderOk()
    If Len(xlMsg) > 0 Then ShowStatusMsg xlMsg, True
    If Len(folderMsg) > 0 Then UpdateStatusLine , folderMsg
    Set ws = Me.Worksheets("Designer Calculator")
    ws.Activate
    ActiveWindow.ScrollRow = 1
    ActiveWindow.ScrollColumn = 1
    ws.Range("A1").Select
    ws.Shapes("btnImportSWBom").OnAction = "'" & Me.Name & "'!ImportSolidWorksBOM"
    ws.Shapes("btnClearBom").OnAction = "'" & Me.Name & "'!ClearDesignerBOM"
    ws.Shapes("btnViewLumber").OnAction = "'" & Me.Name & "'!ShowViewLumber"
    ws.Shapes("btnViewPanels").OnAction = "'" & Me.Name & "'!ShowViewPanels"
    ws.Shapes("btnViewBoth").OnAction = "'" & Me.Name & "'!ShowViewBoth"
    ws.Shapes("btnCutList").OnAction = "'" & Me.Name & "'!OpenCutList"
    ws.Shapes("btnPurchase").OnAction = "'" & Me.Name & "'!OpenPurchaseSummary"
    ws.Shapes("btnGenerate").OnAction = "'" & Me.Name & "'!GenerateCrateFromSize"
    ws.Shapes("btnRecalcTiny").OnAction = "'" & Me.Name & "'!RecalcNestManual"
    ws.Shapes("btnExportSW").OnAction = "'" & Me.Name & "'!ExportToSolidWorks"
    ws.Shapes("btnPrintTraveler").OnAction = "'" & Me.Name & "'!PrintTraveler"
    ws.Shapes("btnSaveJob").OnAction = "'" & Me.Name & "'!SaveJob"
    ws.Shapes("btnLoadJob").OnAction = "'" & Me.Name & "'!LoadJob"
    If Len(xlMsg) = 0 And Len(folderMsg) = 0 Then UpdateStatusLine ws
    If Not ws.ProtectContents Then ProtectDesignerSheet ws
    ws.Range("A1").Select
    On Error GoTo 0
End Sub

Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
    On Error Resume Next
    Dim ws As Worksheet
    Set ws = Me.Worksheets("Designer Calculator")
    ws.Unprotect Password:=""
    ws.Range("P8").Value = ""
    ProtectDesignerSheet ws
    On Error GoTo 0
End Sub

Private Sub Workbook_BeforePrint(Cancel As Boolean)
    On Error Resume Next
    UpdatePrintHeaders
End Sub
