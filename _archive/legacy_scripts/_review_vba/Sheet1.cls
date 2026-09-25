
Private Sub Worksheet_Change(ByVal Target As Range)
    Dim hit As Range
    On Error GoTo Done
    Set hit = Intersect(Target, Me.Range("O13:T42"))
    If hit Is Nothing Then Exit Sub
    If gNestRefreshing Then Exit Sub
    Application.EnableEvents = False
    RefreshPanelNest
Done:
    Application.EnableEvents = True
End Sub
