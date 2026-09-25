
Private Sub Worksheet_Change(ByVal Target As Range)
    Dim hit As Range
    Dim hitH As Range
    On Error GoTo Done
    Set hitH = Intersect(Target, Me.Range("K3"))
    If Not hitH Is Nothing Then
        UpdatePalletModeUI Me
    End If
    Set hit = Intersect(Target, Me.Range("O13:T42"))
    If hit Is Nothing Then GoTo Done
    If gNestRefreshing Then GoTo Done
    Application.EnableEvents = False
    RefreshPanelNest
Done:
    Application.EnableEvents = True
End Sub
