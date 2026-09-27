Attribute VB_Name = "RevADSetup"
Option Explicit

' Rev AD setup: EFFICIENCY settings block (AD115:AI125), efficiency summary block (AD127:AI139), 16 ft stock rows,
' Stock Plan sheet and the formula wraps that make the BOM / Cut List / Purchase Summary read the Stock Plan when it is
' valid (they fall back to the Rev AC formulas when it is not, e.g. after a hand edit with events off).

Private mADErrors As String

Public Function RevADLastErrors() As String
    RevADLastErrors = mADErrors
End Function

Public Sub ApplyRevADSetup()
    Dim stepName As String
    Dim ws As Worksheet
    mADErrors = ""
    Application.EnableEvents = False
    Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    ws.Unprotect Password:=""
    On Error GoTo StepErr

    stepName = "AD_SettingsBlock": AD_SettingsBlock ws
    stepName = "AD_SummaryBlock": AD_SummaryBlock ws
    stepName = "AD_StockRows": AD_StockRows
    stepName = "AD_FillBallparkPrices": AD_FillBallparkPrices
    stepName = "AD_StockPlan": AD_StockPlan
    stepName = "AD_WrapBomFormulas": AD_WrapBomFormulas ws
    stepName = "AD_WrapPurchase": AD_WrapPurchase
    stepName = "AD_WrapCutList": AD_WrapCutList
    stepName = "AD_SkidNote": AD_SkidNote ws
    stepName = "EnsureChoicePanel": EnsureChoicePanel ws

    Application.EnableEvents = True
    Exit Sub
StepErr:
    mADErrors = mADErrors & stepName & ": " & Err.Number & " " & Err.Description & vbLf
    Resume Next
End Sub

Private Sub AD_SettingsBlock(ByVal ws As Worksheet)
    On Error Resume Next
    ws.Range("AD83").Copy
    ws.Range("AD115").PasteSpecial Paste:=xlPasteFormats
    Application.CutCopyMode = False
    On Error GoTo 0
    ws.Range("AD115").Value = _
        "EFFICIENCY (Rev AD) - optimiser limits; 'confirm' = shop default, not a published source; blank a row = house style for it"

    RuleInputRow ws, 116, "NestStockLens", _
        "Stock lengths the lumber nest may buy (in, comma list; the length must also be Active on Stock Lumber; off = Rev AC next-fit nest)", "", _
        "shop default - confirm (8, 10, 12, 16 ft)"
    RuleInputRow ws, 117, "LoadSizing", _
        "Size skids / stringers / deck boards from the job weight AE7 (Yes = on when a weight in lb is entered; blank = house style)", "", _
        "Rev AD - load sizing is off without a weight"
    RuleInputRow ws, 118, "SafetyFactor", "Load sizing: safety factor on bending (x)", 2, "shop default - confirm"
    RuleInputRow ws, 119, "MemberFb", _
        "Load sizing: allowable bending stress of the lumber before the safety factor (psi)", 875, _
        "shop default - confirm (No.2 SPF / pine ballpark)"
    RuleInputRow ws, 120, "NearLimit", "Flag a member as near its limit when its strength margin is under (x)", 1.15, "shop default - confirm"
    RuleInputRow ws, 121, "DeckGapLoadMax", "Deck boards: largest gap between boards when the load allows spacing them (in)", 2, "shop default - confirm"
    RuleInputRow ws, 122, "SkidSpanMax", "Largest clear span between skids before a middle skid is added (in)", 48, "shop default - confirm"
    RuleInputRow ws, 123, "SnapTol", "Shorten deck boards by up to (in) when that saves stock (inside size unchanged)", 0.25, "shop default - confirm"
    RuleInputRow ws, 124, "AutoSkidList", "Skid options load sizing may choose (comma list, from the Skid dropdown)", "", "shop default - confirm"
    RuleInputRow ws, 125, "AutoStrList", "Stringer options load sizing may choose (profile + flat / on edge, comma list)", "", "shop default - confirm"
    RuleInputRow ws, 126, "LoadSizeMaxRise", "Load sizing may raise the base (skid + stringer height, so the OD height) by at most (in; blank = no limit)", 0.5, "shop default - confirm"

    If Len(Trim$(CStr(ws.Range("AH116").Value & ""))) = 0 Then
        ws.Range("AH116").NumberFormat = "@"
        ws.Range("AH116").Value = "96,120,144,192"
    End If
    If Len(Trim$(CStr(ws.Range("AH117").Value & ""))) = 0 Then ws.Range("AH117").Value = "Yes"
    If Len(Trim$(CStr(ws.Range("AH124").Value & ""))) = 0 Then ws.Range("AH124").Value = "2x6 stacked flat x2,4x4"
    If Len(Trim$(CStr(ws.Range("AH125").Value & ""))) = 0 Then ws.Range("AH125").Value = "2x4 flat,2x6 flat,2x6 on edge"
    With ws.Range("AH117")
        .Validation.Delete
        .Validation.Add Type:=3, AlertStyle:=1, Formula1:="Yes,No"
        .Validation.IgnoreBlank = True
    End With
End Sub

Private Sub AD_SummaryBlock(ByVal ws As Worksheet)
    On Error Resume Next
    ws.Range("AD115").Copy
    ws.Range("AD127").PasteSpecial Paste:=xlPasteFormats
    Application.CutCopyMode = False
    On Error GoTo 0
    ws.Range("AD127").Value = _
        "EFFICIENCY SUMMARY (Rev AD) - this design vs the house-style baseline (same inputs, efficiency features off, Rev AC nest)"
    ws.Range("AD128").Value = "Measure"
    ws.Range("AF128").Value = "Baseline"
    ws.Range("AG128").Value = "This design"
    ws.Range("AH128").Value = "Change"
    ws.Range("AI128").Value = "Note"
    With ws.Range("AD128:AI128")
        .Font.Size = 9
        .Font.Bold = True
    End With
    ws.Range("AD129").Value = "Pieces (lumber + sheet)"
    ws.Range("AD130").Value = "Lumber boards bought"
    ws.Range("AD131").Value = "Board feet bought"
    ws.Range("AD132").Value = "Lumber waste %"
    ws.Range("AD133").Value = "Sheets bought"
    ws.Range("AD134").Value = "Sheet waste %"
    ws.Range("AD135").Value = "Cost $ (priced stock only)"
    ws.Range("AD136").Value = "Strength margin (1.00 = at the limit)"
    ws.Range("AD137").Value = "What changed"
    ws.Range("AD129:AD137").Font.Size = 9
    ws.Range("AF129:AI137").ClearContents
    With ws.Range("AF129:AH136")
        .Interior.Color = RGB(241, 245, 249)
        .Locked = True
    End With
    On Error Resume Next
    ThisWorkbook.Names("EffSummary").Delete
    ThisWorkbook.Names.Add Name:="EffSummary", RefersTo:="='Designer Calculator'!$AD$127:$AI$137"
    On Error GoTo 0
End Sub

Private Sub AD_StockRows()
    Dim sl As Worksheet, specs As Variant, i As Long, prof As String, ln As Double, price As Double
    Dim r As Long, found As Boolean, blankR As Long
    Set sl = ThisWorkbook.Worksheets("Stock Lumber")
    sl.Unprotect Password:=""
    specs = Array(Array("2x4", 192, 17.6), Array("2x6", 192, 25.6))
    For i = LBound(specs) To UBound(specs)
        prof = CStr(specs(i)(0))
        ln = CDbl(specs(i)(1))
        price = CDbl(specs(i)(2))
        found = False
        blankR = 0
        For r = 5 To 103
            If Trim$(CStr(sl.Cells(r, 1).Value & "")) = prof And Val(sl.Cells(r, 2).Value & "") = ln Then
                found = True
                Exit For
            End If
            If blankR = 0 And Len(Trim$(CStr(sl.Cells(r, 1).Value & ""))) = 0 Then blankR = r
        Next r
        If Not found And blankR > 0 Then
            sl.Cells(blankR, 1).Value = prof
            sl.Cells(blankR, 2).Value = ln
            sl.Cells(blankR, 3).Value = "Yes"
            sl.Cells(blankR, 4).Value = ""
            sl.Cells(blankR, 5).Value = "Rev AD ballpark 16 ft - replace with a quote"
            sl.Cells(blankR, 6).Value = price
        End If
    Next i
End Sub

' Rev AD (Peter approved 27 Sep 2026): every active stock row gets a price. Blank / TBD prices are filled with
' ballpark US retail estimates in line with the existing ballpark rows (about the same $ per lineal foot as the
' same profile, a little more per foot for 16 ft). Supplier 'Ballpark avg', note 'Ballpark avg - replace w/ quote'.
' A price already entered is never changed. Unpriced-stock flagging stays as a safety net for new rows.
Private Sub AD_FillBallparkPrices()
    Dim sl As Worksheet, st As Worksheet, specs As Variant, i As Long, r As Long
    Set sl = ThisWorkbook.Worksheets("Stock Lumber")
    sl.Unprotect Password:=""
    specs = Array( _
        Array("1x4", 96, 4.5), Array("1x4", 120, 5.65), Array("1x4", 144, 6.75), _
        Array("2x8", 120, 20.75), Array("2x8", 144, 24.9), Array("2x8", 192, 33.6), _
        Array("4x4", 192, 36.8), _
        Array("4x6", 96, 28), Array("4x6", 120, 35), Array("4x6", 144, 42), Array("4x6", 192, 57.6), _
        Array("6x6", 96, 45), Array("6x6", 120, 56.25), Array("6x6", 144, 67.5), Array("6x6", 192, 92))
    For r = 5 To 103
        If Len(Trim$(CStr(sl.Cells(r, 1).Value & ""))) > 0 And PosNum(sl.Cells(r, 6).Value) <= 0 Then
            For i = LBound(specs) To UBound(specs)
                If Trim$(CStr(sl.Cells(r, 1).Value & "")) = specs(i)(0) And Abs(Val(sl.Cells(r, 2).Value & "") - specs(i)(1)) < 0.001 Then
                    sl.Cells(r, 4).Value = "Ballpark avg"
                    sl.Cells(r, 5).Value = "Ballpark avg - replace w/ quote"
                    sl.Cells(r, 6).Value = specs(i)(2)
                    sl.Cells(r, 6).NumberFormat = "$#,##0.00"
                    Exit For
                End If
            Next i
        End If
    Next r
    Set st = ThisWorkbook.Worksheets("Stock Sheets")
    st.Unprotect Password:=""
    specs = Array(Array("Plywood 1/4", 25), Array("Plywood 3/8", 35), Array("Plywood 5/8", 56), Array("OSB 1/2", 32))
    For r = 5 To 54
        If Len(Trim$(CStr(st.Cells(r, 1).Value & ""))) > 0 And PosNum(st.Cells(r, 7).Value) <= 0 Then
            For i = LBound(specs) To UBound(specs)
                If StrComp(Trim$(CStr(st.Cells(r, 1).Value & "")), specs(i)(0), vbTextCompare) = 0 And _
                    Val(st.Cells(r, 2).Value & "") = 48 And Val(st.Cells(r, 3).Value & "") = 96 Then
                    st.Cells(r, 5).Value = "Ballpark avg"
                    st.Cells(r, 6).Value = "Ballpark avg - replace w/ quote"
                    st.Cells(r, 7).Value = specs(i)(1)
                    Exit For
                End If
            Next i
        End If
    Next r
End Sub

Private Sub AD_StockPlan()
    EnsureStockPlanSheet
End Sub

Private Sub AD_WrapBomFormulas(ByVal ws As Worksheet)
    Dim r As Long, cols As Variant, ci As Long, c As Long, cell As Range, f As String, old As String, k As String
    cols = Array(7, 9, 10, 28, 29)
    For r = 13 To 42
        k = "TRIM($C" & r & ")"
        For ci = LBound(cols) To UBound(cols)
            c = cols(ci)
            Set cell = ws.Cells(r, c)
            f = cell.Formula2
            If Left$(f, 1) <> "=" Then GoTo NextCol
            If InStr(f, "StockPlanOK") > 0 Then GoTo NextCol
            old = Mid$(f, 2)
            Select Case c
                Case 7
                    cell.Formula2 = "=LET(o_," & old & ",p_,IF(IFERROR(StockPlanOK,FALSE),IFERROR(XLOOKUP(" & k & ",SP_Prof,SP_Pref),""""),""""),IF(OR(ISNUMBER(o_),o_=""Mixed""),IF(p_="""",o_,p_),o_))"
                Case 9
                    cell.Formula2 = "=LET(o_," & old & ",p_,IF(IFERROR(StockPlanOK,FALSE),IFERROR(XLOOKUP(" & k & ",SP_Prof,SP_Boards),""""),""""),IF(AND(ISNUMBER(o_),p_<>""""),p_,o_))"
                Case 10
                    cell.Formula2 = "=LET(o_," & old & ",p_,IF(IFERROR(StockPlanOK,FALSE),IFERROR(XLOOKUP(" & k & ",SP_Prof,SP_Rem),""""),""""),IF(AND(ISNUMBER(o_),p_<>""""),p_,o_))"
                Case 28
                    cell.Formula2 = "=LET(o_," & old & ",p_,IF(IFERROR(StockPlanOK,FALSE),IFERROR(XLOOKUP(" & k & ",SP_Prof,SP_Alloc),""""),""""),IF(AND(ISNUMBER($I" & r & "),p_<>""""),p_,o_))"
                Case 29
                    cell.Formula2 = "=LET(o_," & old & ",p_,IF(IFERROR(StockPlanOK,FALSE),IFERROR(XLOOKUP(" & k & ",SP_Prof,SP_Plan),""""),""""),IF(AND($G" & r & "=""Mixed"",ISNUMBER($I" & r & "),p_<>""""),p_,o_))"
            End Select
NextCol:
        Next ci
    Next r
End Sub

Private Sub AD_WrapPurchase()
    Dim ps As Worksheet, r As Long, wasProt As Boolean, f As String, old As String
    Set ps = ThisWorkbook.Worksheets("Purchase Summary")
    wasProt = ps.ProtectContents
    ps.Unprotect Password:=""
    For r = 40 To 139
        f = ps.Cells(r, 4).Formula2
        If Left$(f, 1) <> "=" Then GoTo NextPurRow
        If InStr(f, "StockPlanOK") > 0 Then GoTo NextPurRow
        old = Mid$(f, 2)
        ps.Cells(r, 4).Formula2 = "=LET(o_," & old & ",IF(AND(IFERROR(StockPlanOK,FALSE),$A" & r & "<>""""),IF(UPPER(TRIM($C" & r & "))<>""YES"",0,SUMIFS(SP_LCnt,SP_LProf,TRIM($A" & r & "),SP_LLen,$B" & r & ")),o_))"
NextPurRow:
    Next r
    If wasProt Then ps.Protect Password:="", DrawingObjects:=False, Contents:=True, Scenarios:=True
End Sub

Private Sub AD_WrapCutList()
    Dim cut As Worksheet, wasProt As Boolean, f As String, old As String
    Set cut = ThisWorkbook.Worksheets("Cut List")
    wasProt = cut.ProtectContents
    cut.Unprotect Password:=""
    f = cut.Range("A6").Formula2
    If Left$(f, 1) = "=" And InStr(f, "StockPlanOK") = 0 Then
        old = Mid$(f, 2)
        cut.Range("A6").Formula2 = "=IF(IFERROR(StockPlanOK,FALSE),LET(t_,TAKE('Stock Plan'!$N$8:$U$1500,MAX(1,'Stock Plan'!$N$6)),IF(t_="""","""",t_))," & old & ")"
    End If
    If wasProt Then cut.Protect Password:="", DrawingObjects:=False, Contents:=True, Scenarios:=True
End Sub

Private Sub AD_SkidNote(ByVal ws As Worksheet)
    ws.Range("AD65").Value = OptionNote("opt_skid")
    ws.Range("AD67").Value = OptionNote("opt_strprof")
End Sub
