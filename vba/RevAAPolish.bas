Attribute VB_Name = "RevAAPolish"
Option Explicit

' Rev AA polish (fix pack 12): first-page declutter, notes block, links, purchase grand total.

Private Const INPUT_FILL As Long = 15005180   ' RGB(252,245,228) cream
Private Const HEAD_FILL As Long = 4738084     ' RGB(36,76,72)
Private Const WHITE As Long = 16777215
Private Const SLATE As Long = 9139300         ' RGB(100,116,139)
Private Const FLOW_HINT As String = "Size > Options > Generate > Export > Cut List"

Private mAAErrors As String

Public Function RevAALastErrors() As String
    RevAALastErrors = mAAErrors
End Function

Public Sub ApplyRevAAPolish()
    Dim stepName As String
    mAAErrors = ""
    Dim wb As Workbook, ws As Worksheet, ps As Worksheet, sl As Worksheet, st As Worksheet, cut As Worksheet
    Application.EnableEvents = False
    Set wb = ThisWorkbook
    Set ws = wb.Worksheets("Designer Calculator")
    On Error Resume Next
    ws.Unprotect Password:=""
    On Error Resume Next
    Set ps = wb.Worksheets("Purchase Summary")
    If Not ps Is Nothing Then ps.Unprotect Password:=""
    Set sl = wb.Worksheets("Stock Lumber")
    If Not sl Is Nothing Then sl.Unprotect Password:=""
    Set st = wb.Worksheets("Stock Sheets")
    If Not st Is Nothing Then st.Unprotect Password:=""
    Set cut = wb.Worksheets("Cut List")
    If Not cut Is Nothing Then cut.Unprotect Password:=""
    EnsureRevWStyles ws
    On Error GoTo StepErr

    stepName = "AA_FixWeightLabel": AA_FixWeightLabel ws
    stepName = "AA_RestoreWasteEfficiencyHeaders": AA_RestoreWasteEfficiencyHeaders ws
    stepName = "AA_PurchaseGrandTotal": AA_PurchaseGrandTotal ps
    stepName = "AA_PurchaseNote": AA_PurchaseNote ps
    stepName = "AA_DeckGapLabel": AA_DeckGapLabel ws
    stepName = "AA_ClearRetiredCells": AA_ClearRetiredCells ws
    stepName = "AA_HideAD35": AA_HideAD35 ws
    stepName = "AA_HideStaleHints": AA_HideStaleHints ws
    stepName = "AA_MaterialLabels": AA_MaterialLabels ws
    stepName = "AA_RemoveT10Display": AA_RemoveT10Display ws
    stepName = "AA_DesignRulesLabels": AA_DesignRulesLabels ws
    stepName = "AA_RuleInputsCream": AA_RuleInputsCream ws
    stepName = "AA_OptionHints": AA_OptionHints ws
    stepName = "AA_FixValidation": AA_FixValidation ws
    stepName = "AA_NotesBlock": AA_NotesBlock ws
    stepName = "AA_SideSectionLinks": AA_SideSectionLinks ws
    stepName = "AA_FirstPageLinks": AA_FirstPageLinks ws
    stepName = "AA_FixRow1Buttons": AA_FixRow1Buttons ws
    stepName = "AA_HideHelperColumns": AA_HideHelperColumns ws
    stepName = "AA_StockSheetWording": AA_StockSheetWording sl, st, ps
    stepName = "AA_J4M4AlertStyles": AA_J4M4AlertStyles ws
    stepName = "AA_StatusRow": AA_StatusRow ws
    stepName = "AA_SetPrintArea": AA_SetPrintArea ws
    stepName = "AA_FixRow8Buttons": AA_FixRow8Buttons ws

    stepName = "UpdateStatusLine": UpdateStatusLine ws
    stepName = "RefreshT10Display": RefreshT10Display ws
    Application.EnableEvents = True
    Exit Sub
StepErr:
    mAAErrors = mAAErrors & stepName & ": " & Err.Number & " " & Err.Description & vbLf
    Resume Next
End Sub

Private Sub AA_FixWeightLabel(ByVal ws As Worksheet)
    Dim ae6 As Range
    ws.Unprotect Password:=""
    Set ae6 = ws.Range("AE6:AH6")
    ae6.ClearContents
    On Error Resume Next
    ae6.Interior.Color = INPUT_FILL
    ae6.Font.Color = RGB(0, 0, 0)
    ae6.Font.Bold = False
    ae6.Locked = False
    On Error GoTo 0
    With ws.Range("AD7")
        .Value = "Weight (lb or class)"
        .Font.Size = 9
        .Font.Color = SLATE
        .Font.Bold = False
    End With
    SetRangeNote ws.Range("AD7"), "Optional. Type pounds or pick a class (under 500 lb / 500-1500 lb / over 1500 lb). Blank = house style assumed."
End Sub

Private Sub AA_RestoreWasteEfficiencyHeaders(ByVal ws As Worksheet)
    Dim hdr As Range
    On Error Resume Next
    ws.Range("G5:I5").MergeArea.UnMerge
    On Error GoTo 0
    Set hdr = ws.Range("G5:H5")
    hdr.ClearContents
    On Error Resume Next
    hdr.Merge
    On Error GoTo 0
    With ws.Range("G5")
        .Value = "Waste (in)"
        .Font.Size = 9
        .Font.Bold = True
        .Font.Color = RGB(0, 0, 0)
        .Interior.Color = RGB(241, 245, 249)
        .HorizontalAlignment = xlCenter
    End With
    With ws.Range("I5")
        .ClearContents
        .Value = "Efficiency"
        .Font.Size = 9
        .Font.Bold = True
        .Font.Color = RGB(0, 0, 0)
        .Interior.Color = RGB(241, 245, 249)
        .HorizontalAlignment = xlCenter
    End With
End Sub

Private Sub AA_PurchaseGrandTotal(ByVal ps As Worksheet)
    ' AA item 1: G5 shows the combined cost (same as C22). C21 keeps the lumber-only SUMIF
    ' so there is no circular reference; C22 still = lumber + sheets.
    Dim lumberFx As String
    If ps Is Nothing Then Exit Sub
    ps.Unprotect Password:=""
    lumberFx = CStr(ps.Range("G5").MergeArea.Cells(1, 1).Formula)
    If InStr(1, lumberFx, "SUMIF", vbTextCompare) = 0 Then lumberFx = CStr(ps.Range("C21").Formula)
    If InStr(1, lumberFx, "SUMIF", vbTextCompare) = 0 Then lumberFx = "=SUMIF($G$40:$G$139,""<>TBD"",$G$40:$G$139)"
    If CStr(ps.Range("I5").Formula) = lumberFx Then ps.Range("I5").ClearContents
    ps.Range("C21").Formula = lumberFx
    ps.Range("C22").Formula = "=N(C21)+N(G26)"
    ps.Range("G4").MergeArea.Cells(1, 1).Value = "Grand total (lumber + sheets)"
    With ps.Range("G5").MergeArea.Cells(1, 1)
        .Formula = "=C22"
        .NumberFormat = "$#,##0.00"
    End With
End Sub

Private Sub AA_PurchaseNote(ByVal ps As Worksheet)
    If ps Is Nothing Then Exit Sub
    With ps.Range("A2").MergeArea.Cells(1, 1)
        .Value = "Lumber (top) + sheets (below). Panel BOM is on Designer Calculator (Panels); the nest updates automatically on Generate."
        .Font.Size = 9
        .WrapText = True
    End With
End Sub

Private Sub AA_DeckGapLabel(ByVal ws As Worksheet)
    With ws.Range("J6").MergeArea.Cells(1, 1)
        .Value = "Deck gap (in)"
        On Error Resume Next
        .Font.Size = 9
        On Error GoTo 0
    End With
End Sub

Private Sub AA_ClearRetiredCells(ByVal ws As Worksheet)
    Dim addrs As Variant, i As Long
    addrs = Array("K10", "AD14", "AD15", "AD23")
    For i = LBound(addrs) To UBound(addrs)
        AA_NeutralCell ws.Range(CStr(addrs(i)))
    Next i
End Sub

Private Sub AA_HideAD35(ByVal ws As Worksheet)
    On Error Resume Next
    ws.Range("AD35:AH35").NumberFormat = ";;;"
    ws.Range("AD35:AH35").Interior.Pattern = xlNone
    ws.Range("AD35:AH35").Font.Italic = False
    On Error GoTo 0
End Sub

Private Sub AA_NeutralCell(ByVal rng As Range)
    On Error Resume Next
    rng.Hyperlinks.Delete
    rng.MergeArea.UnMerge
    rng.MergeArea.ClearContents
    rng.Interior.Pattern = xlNone
    rng.Font.Italic = False
    rng.Font.Color = RGB(0, 0, 0)
    rng.Font.Size = 9
    rng.Locked = True
    On Error GoTo 0
End Sub

Private Sub AA_HideStaleHints(ByVal ws As Worksheet)
    On Error Resume Next
    ws.Range("J8").MergeArea.ClearContents
    ws.Range("H3").MergeArea.ClearContents
    ws.Range("E7").MergeArea.ClearContents
    On Error GoTo 0
    SetRangeNote ws.Range("G3"), "No unit col/suffix on the size inputs"
    SetRangeNote ws.Range("C7"), "Lumber $ + Sheets $ (live from Purchase Summary grand total)"
    AA_HideCell ws.Range("E10")
    AA_HideCell ws.Range("F10")
    AA_HideCell ws.Range("G10")
End Sub

Private Sub AA_HideCell(ByVal c As Range)
    On Error Resume Next
    c.MergeArea.UnMerge
    c.ClearComments
    c.NumberFormat = ";;;"
    c.Interior.Pattern = xlNone
    c.Locked = True
    On Error GoTo 0
End Sub

Private Sub AA_MaterialLabels(ByVal ws As Worksheet)
    Dim n3 As Range
    ws.Unprotect Password:=""
    On Error Resume Next
    ws.Range("N3").MergeArea.UnMerge
    On Error GoTo 0
    Set n3 = ws.Range("N3").MergeArea.Cells(1, 1)
    n3.Value = "Sheathing material"
    On Error Resume Next
    n3.Font.Size = 9
    n3.Font.Color = SLATE
    On Error GoTo 0
    ws.Range("N6").ClearContents
    ws.Range("O4").Value = "< walls"
    ws.Range("O5").Value = "< lid"
    With ws.Range("O4")
        .Font.Size = 8
        .Font.Color = SLATE
        .Font.Italic = True
    End With
    With ws.Range("O5")
        .Font.Size = 8
        .Font.Color = SLATE
        .Font.Italic = True
    End With
    ws.Range("Q5").Value = "Panel lines"
End Sub

Private Sub AA_RemoveT10Display(ByVal ws As Worksheet)
    On Error Resume Next
    ws.Range("AB10:AE10").UnMerge
    ws.Range("AB10:AE10").ClearContents
    ws.Range("AB10:AE10").ClearComments
    ws.Range("AB10:AE10").Interior.Pattern = xlNone
    ws.Range("AB10:AE10").Locked = True
    On Error GoTo 0
End Sub

Private Sub AA_DesignRulesLabels(ByVal ws As Worksheet)
    On Error Resume Next
    ws.Range("AD83:AI83").MergeArea.UnMerge
    ws.Range("AD83:AI83").Merge
    On Error GoTo 0
    ws.Range("AD83").Value = "DESIGN RULES - editable; 'confirm' = shop default, not a published source"
    With ws.Range("AD83").MergeArea
        .Interior.Color = HEAD_FILL
        .Font.Color = WHITE
        .Font.Bold = True
        .Font.Size = 9
        .WrapText = True
    End With
    ws.Range("AD83").VerticalAlignment = xlTop
    ws.Range("AD83").ShrinkToFit = False
    If ws.Rows(83).RowHeight < 30 Then ws.Rows(83).RowHeight = 30
    If LayoutRevAtLeastAC() Then  ' Rev AC per-wall rule 1 (RevACSetup.AC_Rule1Label uses the same text)
        ws.Range("AD84").Value = "Rule 1: max panel span (in) across the sheet strong axis; walls add verticals OR rails only where a bay's short side is over; blank = off"
    Else
        ws.Range("AD84").Value = "Rule 1: max unsupported panel span (in); blank = off"
    End If
    ws.Range("AD88").Value = "Rule 2: suggest 4-way entry when L or W over (in)"
    ws.Range("AD95").Value = "Rule 1 - wall/lid cleats"
    ws.Range("AD96").Value = "Rule 2 - fork & handling"
    ws.Range("AD97").Value = "Rule 3 - tip-over & stacking"
    Dim lblAddrs As Variant, li As Long
    lblAddrs = Array("AD84", "AD88", "AD95", "AD96", "AD97")
    For li = LBound(lblAddrs) To UBound(lblAddrs)
        On Error Resume Next
        With ws.Range(CStr(lblAddrs(li))).MergeArea.Cells(1, 1)
            .WrapText = False
            .ShrinkToFit = False
            .Font.Size = 9
        End With
        ws.Range(CStr(lblAddrs(li))).MergeArea.UnMerge
        On Error GoTo 0
    Next li
    ws.Range("AD50").Value = "Tier A max weight (lb) - applies to AE7 weight"
    ws.Range("AD51").Value = "Tier B max weight (lb) - applies to AE7 weight"
    ws.Range("AD52").Value = "Tier C max weight (lb) - applies to AE7 weight"
    ws.Range("AD34").MergeArea.Cells(1, 1).Value = "HOUSE STYLE INPUTS - confirm span limits & notch (* = required)"
    SetRangeNote ws.Range("AD34"), "Confirm span limits and the 4-way notch size for your shop. * = required."
    ws.Columns("AH").ColumnWidth = 24
End Sub

Private Sub AA_RuleInputsCream(ByVal ws As Worksheet)
    Dim r As Long
    On Error GoTo RuleDone
    For r = 84 To 93
        On Error Resume Next
        With ws.Range("AH" & r).MergeArea.Cells(1, 1)
            .Interior.Color = INPUT_FILL
            .Font.Color = RGB(0, 0, 0)
            .Locked = False
        End With
        On Error GoTo 0
    Next r
    Dim wt As Range
    On Error Resume Next
    Set wt = ThisWorkbook.Names("JobWeight").RefersToRange
    If Not wt Is Nothing Then
        wt.Validation.Delete
        ' Info-style dropdown: pick a class or type pounds (no thousands commas: Excel splits list items on commas).
        wt.Validation.Add Type:=3, AlertStyle:=3, Formula1:="under 500 lb,500-1500 lb,over 1500 lb"
        wt.Validation.IgnoreBlank = True
        wt.Validation.InCellDropdown = True
        wt.Validation.ShowInput = True
        wt.Validation.InputTitle = "Product weight"
        wt.Validation.InputMessage = "Type pounds or pick a class"
        wt.Validation.ShowError = False
    End If
    On Error GoTo 0
RuleDone:
End Sub

Private Sub AA_OptionHints(ByVal ws As Worksheet)
    ws.Unprotect Password:=""
    AA_OptionHint ws, 64, "AF64", "2x6 stacked flat x2"
    AA_OptionHint ws, 66, "AF66", "2x6"
    AA_OptionHint ws, 68, "AF68", "flat"
    AA_OptionHint ws, 70, "AF70", "2x6 boards"
    AA_OptionHint ws, 74, "AF74", "2x4 flat"
    AA_OptionHint ws, 78, "AF78", "2x4"
    AA_OptionHint ws, 80, "AF80", "2-way"
    On Error Resume Next
    ws.Range("AF72").Validation.Delete
    ws.Range("AF76").Validation.Delete
    On Error GoTo 0
End Sub

Private Sub AA_OptionHint(ByVal ws As Worksheet, ByVal rowNum As Long, ByVal addr As String, ByVal defaultVal As String)
    Dim c As Range
    On Error Resume Next
    ws.Range("AG" & rowNum).ClearContents
    Set c = ws.Range("AI" & rowNum).MergeArea.Cells(1, 1)
    c.Formula = "=IF(LEN(TRIM(" & addr & "))=0,""default: " & defaultVal & ""","""")"
    c.Font.Italic = True
    c.Font.Color = SLATE
    c.Font.Size = 9
    On Error GoTo 0
End Sub

Private Sub AA_FixValidation(ByVal ws As Worksheet)
    On Error Resume Next
    ws.Range("AF72").Validation.Delete
    ws.Range("AF76").Validation.Delete
    On Error GoTo 0
End Sub

Private Sub AA_NotesBlock(ByVal ws As Worksheet)
    Dim r As Long, lbl As String, expl As String
    On Error GoTo NotesDone
    ws.Range("A82:I103").Interior.Pattern = xlNone
    ws.Range("A82:I103").Font.Color = RGB(0, 0, 0)
    On Error Resume Next
    ws.Range("A82:I82").MergeArea.UnMerge
    ws.Range("A82:I82").Merge
    On Error GoTo 0
    ws.Range("A82").Value = "NOTES & REFERENCE"
    ws.Range("A82").Interior.Color = HEAD_FILL
    ws.Range("A82").Font.Color = WHITE
    ws.Range("A82").Font.Bold = True
    ws.Range("A82").Font.Size = 9
    ws.Range("A83").Value = FLOW_HINT
    ws.Range("A83").Font.Size = 9
    ws.Range("A83").Font.Italic = True
    AA_ColorKey ws, 84
    For r = 88 To 99
        lbl = Trim$(CStr(ws.Range("A" & r).Value & ""))
        expl = CStr(ws.Range("B" & r).Value & "")
        If Len(lbl) > 0 And Len(Trim$(expl)) > 0 Then
            If Left$(expl, Len(lbl) + 3) <> lbl & " - " Then ws.Range("B" & r).Value = lbl & " - " & expl
            ws.Range("A" & r).MergeArea.Cells(1, 1).ClearContents
        End If
        ws.Range("A" & r & ":I" & r).Interior.Pattern = xlNone
        ws.Range("A" & r & ":I" & r).Font.Size = 9
        ws.Range("A" & r & ":I" & r).Font.Color = RGB(0, 0, 0)
    Next r
    ws.Range("A99").Value = "Status detail (full text)"
    ws.Range("A99").Font.Bold = True
    ws.Range("A99").Font.Size = 9
    On Error Resume Next
    ws.Range("A100:H103").UnMerge
    ws.Range("A100:H103").Merge
    On Error GoTo 0
    ws.Range("A100").WrapText = True
    ws.Range("A100").VerticalAlignment = xlTop
    ws.Range("A100").Font.Size = 9
    ws.Range("A100").Font.Color = RGB(0, 0, 0)
    ws.Range("A100:H103").Interior.Pattern = xlNone
    On Error Resume Next
    ws.Range("A100:H103").Locked = False
    On Error GoTo 0
    ws.Range("B92").Interior.Pattern = xlNone
    ws.Range("B95").Interior.Pattern = xlNone
    ws.Range("B96").Interior.Pattern = xlNone
    ws.Range("B96").Locked = True
NotesDone:
End Sub

Private Sub AA_ColorKey(ByVal ws As Worksheet, ByVal rowNum As Long)
    Dim items As Variant, fills As Variant, i As Long, c As Range
    items = Array("Cream = input", "* = required", "Green = result")
    fills = Array(RGB(252, 245, 228), RGB(252, 245, 228), RGB(236, 253, 245))
    For i = 0 To 2
        Set c = ws.Cells(rowNum, 1 + i * 3)
        On Error Resume Next
        c.Resize(1, 2).Merge
        On Error GoTo 0
        c.Value = items(i)
        c.Interior.Color = fills(i)
        c.Font.Color = RGB(0, 0, 0)
        c.Font.Size = 9
        c.Font.Bold = (i = 1)
    Next i
End Sub

Private Sub AA_SideSectionLinks(ByVal ws As Worksheet)
    AA_BackLink ws, "AD12", "A1", "SHOP SETTINGS & RULES (shop-wide - rarely changed)"
    AA_BackLink ws, "AI83", "J9", "< Top"
    AA_BackLink ws, "AI34", "J9", "< Top"
    AA_BackLink ws, "AI62", "J9", "< Top"
End Sub

Private Sub AA_BackLink(ByVal ws As Worksheet, ByVal addr As String, ByVal target As String, ByVal txt As String)
    Dim c As Range
    Set c = ws.Range(addr)
    On Error Resume Next
    c.Hyperlinks.Delete
    On Error GoTo 0
    If InStr(1, txt, "Back", vbTextCompare) > 0 Then
        c.Value = txt
        c.Font.Size = 9
        c.Font.Color = RGB(37, 99, 235)
        c.Font.Underline = xlUnderlineStyleSingle
        On Error Resume Next
        ws.Hyperlinks.Add Anchor:=c, Address:="", SubAddress:="'" & ws.Name & "'!" & target, TextToDisplay:=txt
        On Error GoTo 0
    Else
        c.Value = txt
        c.Font.Size = 9
        c.Font.Bold = True
        c.Font.Color = SLATE
        c.WrapText = False
        If ws.Rows(c.Row).RowHeight < 15 Then ws.Rows(c.Row).RowHeight = 15
    End If
End Sub

Private Sub AA_FirstPageLinks(ByVal ws As Worksheet)
    Dim c As Range
    On Error Resume Next
    ws.Range("J1").Hyperlinks.Delete
    ws.Range("A2").Hyperlinks.Delete
    ws.Range("J10:K10").Hyperlinks.Delete
    On Error GoTo 0
    On Error Resume Next
    ws.Hyperlinks.Add Anchor:=ws.Range("J1").MergeArea.Cells(1, 1), Address:="", SubAddress:="'" & ws.Name & "'!AD62", _
        TextToDisplay:="More options >"
    On Error GoTo 0
    With ws.Range("J1").MergeArea.Cells(1, 1)
        .Font.Color = WHITE
        .Font.Underline = xlUnderlineStyleSingle
        .Font.Size = 9
    End With
    On Error Resume Next
    ws.Hyperlinks.Add Anchor:=ws.Range("A2"), Address:="", SubAddress:="'" & ws.Name & "'!AD1", TextToDisplay:="Job header >"
    On Error GoTo 0
    With ws.Range("A2")
        .Font.Color = WHITE
        .Font.Underline = xlUnderlineStyleSingle
        .Font.Size = 9
    End With
    On Error Resume Next
    ws.Range("J10:K10").Merge
    On Error GoTo 0
    On Error Resume Next
    ws.Hyperlinks.Add Anchor:=ws.Range("J10"), Address:="", SubAddress:="'" & ws.Name & "'!AD83", _
        TextToDisplay:="Settings & design rules >"
    On Error GoTo 0
    With ws.Range("J10")
        .Font.Size = 9
        .Font.Color = RGB(37, 99, 235)
        .Font.Underline = xlUnderlineStyleSingle
    End With
End Sub

Private Sub AA_FixRow1Buttons(ByVal ws As Worksheet)
    Dim titleRight As Single, sh As Shape
    titleRight = ws.Range("A1").Left + Len(CStr(ws.Range("A1").Text)) * 6.5
    If titleRight < 280 Then titleRight = 280
    On Error Resume Next
    ws.Shapes("btnSaveJob").Left = titleRight + 8
    ws.Shapes("btnLoadJob").Left = ws.Shapes("btnSaveJob").Left + 104
    ws.Shapes("btnPrintTraveler").Left = ws.Shapes("btnLoadJob").Left + 104
    For Each sh In ws.Shapes
        If sh.Top < ws.Rows(2).Top And Left$(sh.Name, 3) = "btn" Then
            If sh.Left + sh.Width > ws.Range("A1").Left + ws.Range("A1").Width - 2 And sh.Top < ws.Rows(2).Top Then
                sh.Top = ws.Rows(2).Top + 1
            End If
        End If
    Next sh
    On Error GoTo 0
End Sub

Private Sub AA_HideHelperColumns(ByVal ws As Worksheet)
    ws.Columns("AA").Hidden = True
    If Not ws.Columns("AB").Hidden Then ws.Columns("AB").Hidden = True
End Sub

Private Sub AA_StockSheetWording(ByVal sl As Worksheet, ByVal st As Worksheet, ByVal ps As Worksheet)
    Dim rep As String
    rep = "Cream = editable"
    If Not sl Is Nothing Then
        RevWReplaceYellowOnSheet sl, rep
        sl.Columns("Z:AA").Hidden = True
    End If
    If Not st Is Nothing Then
        RevWReplaceYellowOnSheet st, rep
        st.Columns("Z").Hidden = True
        AA_ReplaceOnSheet st, "Material names must match Panel Calculator.", _
            "Material names must match the Designer N4/N5 list."
    End If
End Sub

Private Sub RevWReplaceYellowOnSheet(ByVal sh As Worksheet, ByVal rep As String)
    Dim c As Range, t As String
    On Error Resume Next
    Set c = sh.Range("A2")
    t = CStr(c.Value & "")
    If InStr(1, t, "Yellow = editable", vbTextCompare) > 0 Then
        c.Value = Replace(t, "Yellow = editable", rep, , , vbTextCompare)
    End If
    On Error GoTo 0
End Sub

Private Sub AA_ReplaceOnSheet(ByVal sh As Worksheet, ByVal findTxt As String, ByVal rep As String)
    Dim c As Range, t As String
    On Error Resume Next
    Set c = sh.Range("A2")
    t = CStr(c.Value & "")
    If InStr(1, t, findTxt, vbTextCompare) > 0 Then
        c.Value = Replace(t, findTxt, rep, , , vbTextCompare)
    End If
    On Error GoTo 0
End Sub

Private Sub AA_J4M4AlertStyles(ByVal ws As Worksheet)
    Dim lbls As Variant, li As Long
    lbls = Array("J4", "J5", "J6", "J7", "L4", "L5", "L6", "L7")
    For li = LBound(lbls) To UBound(lbls)
        With ws.Range(CStr(lbls(li)))
            .Interior.Pattern = xlNone
            .Font.Color = SLATE
            .Font.Size = 9
            .Font.Bold = False
        End With
    Next li
    lbls = Array("K4", "K5", "K6", "K7", "M4", "M5", "M6", "M7")
    For li = LBound(lbls) To UBound(lbls)
        With ws.Range(CStr(lbls(li)))
            .Interior.Color = RGB(236, 253, 245)
            .Font.Color = RGB(22, 101, 52)
            .Font.Size = 9
        End With
    Next li
End Sub

Private Sub AA_StatusRow(ByVal ws As Worksheet)
    ws.Range("J9:M9").WrapText = True
    ws.Range("J9:M9").Font.Size = 8
    ws.Rows(9).RowHeight = 42
End Sub

Private Sub AA_SetPrintArea(ByVal ws As Worksheet)
    If LayoutRevAtLeastAB() Then ws.PageSetup.PrintArea = "$A$1:$AN$113" Else ws.PageSetup.PrintArea = "$A$1:$AN$103"  ' Rev AB: colour table rows 105-113
End Sub

Private Sub AA_FixRow8Buttons(ByVal ws As Worksheet)
    RevWFixButtons ws
    On Error Resume Next
    ws.Shapes("btnClearBom").Left = 1015
    On Error GoTo 0
End Sub
