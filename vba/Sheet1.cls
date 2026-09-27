
Private Sub Worksheet_Change(ByVal Target As Range)
    Dim hit As Range
    Dim hitH As Range
    On Error GoTo Done
    Set hitH = Intersect(Target, Me.Range("K3"))
    If Not hitH Is Nothing Then
        UpdatePalletModeUI Me
    End If
    If Not Intersect(Target, Me.Range("K2:K3,M2:M3,N4:N5,K11,M10:M11,AH14:AH23,AH35:AH59,AF62:AH81,AE7")) Is Nothing Then
        MarkGeometryStale Me
    End If
    If gNestRefreshing Then GoTo Done
    If Not Intersect(Target, Me.Range("AH115:AH127")) Is Nothing Then
        If LayoutRevAtLeastAD() Then MarkGeometryStale Me: RefreshStockPlan
    End If
    If Not Intersect(Target, Me.Range("D3")) Is Nothing Then
        If Not CheckKerfCell(Me) Then GoTo Done
        MarkExportStale "kerf changed"
        If LayoutRevAtLeastAD() Then RefreshStockPlan
    End If
    If Not Intersect(Target, Me.Range("B13:F42")) Is Nothing Then
        SetBomSource "edited"
        MarkExportStale "lumber BOM edited by hand"
        If LayoutRevAtLeastAD() Then RefreshStockPlan
    End If
    Set hit = Intersect(Target, Me.Range("O13:T42"))
    If hit Is Nothing Then GoTo Done
    SetBomSource "edited"
    MarkExportStale "panel BOM edited by hand"
    Application.EnableEvents = False
    RefreshPanelNest
Done:
    Application.EnableEvents = True
End Sub
