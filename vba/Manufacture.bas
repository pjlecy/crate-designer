Attribute VB_Name = "Manufacture"
Option Explicit

' Rev AB manufacturability (Peter): rule 4 cut checks (cuts under CutMinLen, cuts longer than the longest
' stock), the unique-cut-length count for the status line, and the SolidWorks colour table (SWColorTable on
' the Designer, "R,G,B" per part group) read for the SW Export colour column.

Public gRuleCutsStat As String
Public gRuleCutsDet As String
Public gUniqueCuts As Long

Private mColors As Object

' After PlanHouseBom: unique lumber cut lengths (profile + length, after splicing), short cuts and cuts
' over the longest stock stick. Adds warnings / notes to g; rule result text for the RuleCuts row.
Public Sub EvaluateCutRules(ByRef g As CrateGeom)
    Dim d As Object, i As Long, k As String, nShort As Long, shortTxt As String, nOver As Long, overTxt As String
    Dim nSpl As Long, ls As Double, sd As Object, sp As Object
    gRuleCutsStat = "": gRuleCutsDet = "": gUniqueCuts = 0
    Set d = CreateObject("Scripting.Dictionary")
    Set sd = CreateObject("Scripting.Dictionary")
    Set sp = CreateObject("Scripting.Dictionary")
    For i = 1 To gOutN
        If gOutQty(i) > 0 And Len(gOutProf(i)) > 0 Then
            k = LCase$(gOutProf(i)) & "|" & Format(gOutCut(i), "0.0000")
            If Not d.Exists(k) Then d.Add k, True
            If g.cutMin > 0 And gOutCut(i) < g.cutMin - 0.000001 Then
                nShort = nShort + gOutQty(i)
                If Not sd.Exists(k) Then sd.Add k, True: shortTxt = shortTxt & IIf(Len(shortTxt) > 0, ", ", "") & gOutDesc(i) & " " & NumTxt(gOutCut(i)) & " in"
            End If
            ls = MaxStockLen(gOutProf(i))
            If ls <= 0 Then ls = MAX_STOCK_LEN
            If gOutCut(i) > ls + 0.0001 Then
                nOver = nOver + gOutQty(i)
                overTxt = overTxt & IIf(Len(overTxt) > 0, ", ", "") & gOutDesc(i) & " " & NumTxt(gOutCut(i)) & " in (longest " & gOutProf(i) & " " & NumTxt(ls) & " in)"
            End If
        End If
    Next i
    For i = 1 To gMemN
        ls = MaxStockLen(gMemProf(i))
        If ls <= 0 Then ls = MAX_STOCK_LEN
        If gMemCut(i) > ls + 0.0001 Then
            nSpl = nSpl + 1
            k = gMemDesc(i) & " " & gMemProf(i)
            If Not sp.Exists(k) Then sp.Add k, NumTxt(gMemCut(i))
        End If
    Next i
    gUniqueCuts = d.Count
    If Not RuleCutsCellExists() Then Exit Sub
    If nShort > 0 Then AddWarn g, "Rule 4: " & nShort & " lumber cut(s) under " & NumTxt(g.cutMin) & " in (" & ShopCellAddr("CutMinLen") & "): " & shortTxt & _
        " - hard to cut and nail safely; check the layout"
    If nOver > 0 Then AddWarn g, "Rule 4: " & nOver & " lumber cut(s) longer than the longest stock: " & overTxt
    If nSpl > 0 Then AddNote g, "Rule 4: " & nSpl & " member(s) longer than the longest stock are spliced (" & JoinKeys(sp) & ")"
    If nShort > 0 Or nOver > 0 Then gRuleCutsStat = "needs attention" Else gRuleCutsStat = "OK"
    gRuleCutsDet = gUniqueCuts & " unique cut lengths" & _
        IIf(g.cutQ > 0, "; cuts on " & NumTxt(g.cutQ) & " in", "; rounding off") & _
        IIf(g.cutMin > 0, "; under " & NumTxt(g.cutMin) & " in: " & nShort, "; min length off") & _
        "; over stock: " & nOver & IIf(nSpl > 0, " (" & nSpl & " spliced)", "")
    If g.runners Then gRuleForkDet = gRuleForkDet & IIf(Len(gRuleForkDet) > 0, "; ", "") & _
        "1x4 runners below the skids: forks enter above them, opening height unchanged"
End Sub

Private Function JoinKeys(ByVal d As Object) As String
    Dim k As Variant
    For Each k In d.Keys
        JoinKeys = JoinKeys & IIf(Len(JoinKeys) > 0, ", ", "") & CStr(k) & " " & d(k) & " in"
    Next k
End Function

Public Function RuleCutsCellExists() As Boolean
    RuleCutsCellExists = Not (ShopCell("RuleCuts") Is Nothing)
End Function

Public Sub WriteCutRuleResult()
    Dim c As Range
    On Error Resume Next
    Set c = ShopCell("RuleCuts")
    If c Is Nothing Then Exit Sub
    c.Value = gRuleCutsStat
    With c.Offset(0, 1)
        .Value = gRuleCutsDet
        .Font.Size = 8
        .Font.Color = RGB(100, 116, 139)
        .WrapText = False
    End With
    On Error GoTo 0
End Sub

Public Sub RestoreCutRuleGlobals()
    Dim c As Range, t As String, p As Long
    If Len(gRuleCutsStat) > 0 Then Exit Sub
    On Error Resume Next
    Set c = ShopCell("RuleCuts")
    If c Is Nothing Then Exit Sub
    gRuleCutsStat = CStr(c.Value & ""): gRuleCutsDet = CStr(c.Offset(0, 1).Value & "")
    t = gRuleCutsDet: p = InStr(t, " unique cut lengths")
    If p > 1 Then gUniqueCuts = Val(Left$(t, p - 1))
    On Error GoTo 0
End Sub

Public Sub ClearCutRuleResult()
    gRuleCutsStat = "": gRuleCutsDet = "": gUniqueCuts = 0
    On Error Resume Next
    ShopCell("RuleCuts").Resize(1, 2).ClearContents
    On Error GoTo 0
End Sub

' Status-line phrase: "14 unique cuts" (+ ", short cuts" when rule 4 flags something).
Public Function CutsStatusShort() As String
    RestoreCutRuleGlobals
    If Len(gRuleCutsStat) = 0 Then Exit Function
    CutsStatusShort = gUniqueCuts & " unique cuts" & IIf(gRuleCutsStat = "needs attention", " (cuts need attention)", "")
End Function

' ---------------------------------------------------------------- SolidWorks colours

' Rev AC: realistic defaults - SPF / pine lumber in light blond tones (slightly different per group), OSB sheets tan.
Public Function SWColorDefault(ByVal rowLabel As String) As String
    Select Case rowLabel
        Case "Skids": SWColorDefault = "205,172,122"
        Case "Stringers": SWColorDefault = "214,181,131"
        Case "Deck": SWColorDefault = "226,196,146"
        Case "OSB walls": SWColorDefault = "196,158,104"
        Case "Wall frames": SWColorDefault = "222,190,140"
        Case "Lid": SWColorDefault = "196,158,104"
        Case "Braces": SWColorDefault = "210,176,124"
        Case "Runners": SWColorDefault = "200,166,116"
        Case Else: SWColorDefault = ""
    End Select
End Function

' Colour-table row for a SW Export group (memKey = the member's line key, mid rails are braces). Rev AC: the Lid row is the lid OSB sheet; lid cleats are pine like the wall frames.
Public Function SWColorRow(ByVal group As String, ByVal memKey As String) As String
    Dim k As String
    k = Split(memKey & "|", "|")(0)
    Select Case group
        Case "Skid": SWColorRow = "Skids"
        Case "Stringer": SWColorRow = "Stringers"
        Case "Deck", "DeckFiller", "PanelDeck": SWColorRow = "Deck"
        Case "PanelSide", "PanelEnd": SWColorRow = "OSB walls"
        Case "SideRail", "EndRail"
            If k = "SideMidRail" Or k = "EndMidRail" Then SWColorRow = "Braces" Else SWColorRow = "Wall frames"
        Case "SideVert", "EndVert": SWColorRow = "Wall frames"
        Case "Diag", "DeckBlock": SWColorRow = "Braces"
        Case "PanelLid": SWColorRow = "Lid"
        Case "LidCleat", "LidCross", "LidJoist": SWColorRow = "Wall frames"
        Case "Runner": SWColorRow = "Runners"
    End Select
End Function

' Re-read SWColorTable (call once per export).
Public Sub LoadSWColors()
    Dim rng As Range, r As Long, lbl As String, v As String, p() As String, ok As Boolean, i As Long, n As Long
    Set mColors = CreateObject("Scripting.Dictionary")
    mColors.CompareMode = 1
    On Error Resume Next
    Set rng = ThisWorkbook.Names("SWColorTable").RefersToRange
    On Error GoTo 0
    If rng Is Nothing Then Exit Sub
    For r = 1 To rng.Rows.Count
        lbl = Trim$(CStr(rng.Cells(r, 1).Value & ""))
        v = Trim$(CStr(rng.Cells(r, rng.Columns.Count).Value & ""))
        p = Split(Replace(Replace(v, ";", ","), " ", ""), ",")
        ok = (Len(lbl) > 0 And UBound(p) = 2)
        If ok Then
            For i = 0 To 2
                If Not IsNumeric(p(i)) Then
                    ok = False
                ElseIf Val(p(i)) < 0 Or Val(p(i)) > 255 Then
                    ok = False
                End If
            Next i
        End If
        If ok Then mColors(lbl) = CLng(Val(p(0))) & ";" & CLng(Val(p(1))) & ";" & CLng(Val(p(2)))
    Next r
End Sub

' "R;G;B" for the SW Export colour column ("" = no colour / table missing).
Public Function SWColorFor(ByVal group As String, ByVal memKey As String) As String
    Dim rowNm As String
    If mColors Is Nothing Then LoadSWColors
    rowNm = SWColorRow(group, memKey)
    If Len(rowNm) = 0 Then Exit Function
    If mColors.Exists(rowNm) Then SWColorFor = mColors(rowNm)
    If Len(SWColorFor) = 0 Then SWColorFor = Replace(SWColorDefault(rowNm), ",", ";")
End Function
