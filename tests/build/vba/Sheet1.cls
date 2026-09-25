
Private Sub Worksheet_Change(ByVal Target As Range)
    Dim hit As Range
    Dim hitH As Range
    On Error GoTo Done
    Set hitH = Intersect(Target, Me.Range("K3"))
    If Not hitH Is Nothing Then
        UpdatePalletModeUI Me
    End If
    If Not Intersect(Target, Me.Range("K2:K7,M2:M6,N4:N5,K10:K11,M10:M11")) Is Nothing Then
        MarkGeometryStale Me
    End If
    Set hit = Intersect(Target, Me.Range("O13:T42"))
    If hit Is Nothing Then GoTo Done
    If gNestRefreshing Then GoTo Done
    Application.EnableEvents = False
    RefreshPanelNest
Done:
    Application.EnableEvents = True
End Sub
