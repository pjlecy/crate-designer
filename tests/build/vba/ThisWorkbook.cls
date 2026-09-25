
Private Sub Workbook_Open()
    On Error Resume Next
    Dim ws As Worksheet
    Set ws = Me.Worksheets("Designer Calculator")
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
End Sub

Private Sub Workbook_BeforePrint(Cancel As Boolean)
    On Error Resume Next
    UpdatePrintHeaders
End Sub
