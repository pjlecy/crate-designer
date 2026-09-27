Attribute VB_Name = "RevABSetup"
Option Explicit

' Rev AB setup: runners option, rule 4 cuts result, manufacturing inputs, SolidWorks colour table.

Private Const INPUT_FILL As Long = 15005180   ' RGB(252,245,228) cream
Private Const HEAD_FILL As Long = 4738084     ' RGB(36,76,72)
Private Const WHITE As Long = 16777215
Private Const SLATE As Long = 9139300         ' RGB(100,116,139)

Private mABErrors As String

Public Function RevABLastErrors() As String
    RevABLastErrors = mABErrors
End Function

Public Sub ApplyRevABSetup()
    Dim stepName As String
    Dim ws As Worksheet
    mABErrors = ""
    Application.EnableEvents = False
    Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    ws.Unprotect Password:=""
    On Error GoTo StepErr

    stepName = "AB_RunnersOption": AB_RunnersOption ws
    stepName = "AB_RuleCutsRow": AB_RuleCutsRow ws
    stepName = "AB_ManufacturingInputs": AB_ManufacturingInputs ws
    stepName = "AB_ColorTable": AB_ColorTable ws
    stepName = "AB_PrintArea": AB_PrintArea ws
    stepName = "AB_StockLumber1x4": AB_StockLumber1x4

    Application.EnableEvents = True
    Exit Sub
StepErr:
    mABErrors = mABErrors & stepName & ": " & Err.Number & " " & Err.Description & vbLf
    Resume Next
End Sub

Private Sub AB_RunnersOption(ByVal ws As Worksheet)
    Dim lblSrc As Range, lblDst As Range
    ws.Unprotect Password:=""
    On Error Resume Next
    ws.Range("AD82:AI82").UnMerge
    On Error GoTo 0
    ws.Range("AD82:AI82").ClearContents
    ws.Range("AD80:AI80").Copy
    ws.Range("AD82:AI82").PasteSpecial Paste:=xlPasteFormats
    Application.CutCopyMode = False

    Set lblSrc = ws.Range("AD80").MergeArea
    On Error Resume Next
    ws.Range("AD82").MergeArea.UnMerge
    On Error GoTo 0
    If lblSrc.Cells.Count > 1 Then
        Set lblDst = ws.Range(ws.Cells(82, lblSrc.Column), ws.Cells(82, lblSrc.Column + lblSrc.Columns.Count - 1))
        On Error Resume Next
        lblDst.Merge
        On Error GoTo 0
    End If

    ws.Range("AD82").Value = "Runners (1x4 under skids)"

    ws.Range("AF82").MergeArea.ClearContents
    ws.Range("AF82").MergeArea.Interior.Color = INPUT_FILL
    ws.Range("AF82").MergeArea.Locked = False
    With ws.Range("AF82")
        .Validation.Delete
        .Validation.Add Type:=3, AlertStyle:=1, Formula1:="No,Yes"
        .Validation.IgnoreBlank = True
        .Validation.InCellDropdown = True
    End With

    With ws.Range("AI82").MergeArea.Cells(1, 1)
        .Formula = "=IF(LEN(TRIM(AF82))=0,""default: No"","""")"
        .Font.Italic = True
        .Font.Color = SLATE
        .Font.Size = 9
    End With

    On Error Resume Next
    ThisWorkbook.Names("opt_Runners").Delete
    ThisWorkbook.Names.Add Name:="opt_Runners", RefersTo:="='" & ws.Name & "'!$AF$82"
    On Error GoTo 0
End Sub

Private Sub AB_RuleCutsRow(ByVal ws As Worksheet)
    RuleResultRow ws, 98, "RuleCuts", "Rule 4 cuts"
End Sub

Private Sub AB_ManufacturingInputs(ByVal ws As Worksheet)
    Dim rng As Range
    Set rng = ws.Range("AD99:AI104")
    On Error Resume Next
    rng.UnMerge
    On Error GoTo 0
    rng.ClearContents
    rng.Interior.Pattern = xlNone

    RuleBand ws, "AD100:AI100", "MANUFACTURING (Rev AB) - blank = off"
    RuleInputRow ws, 101, "CutRound", "Round every cut length and the outside size to (in); blank = off", 0.25, _
        "shop rule (Peter, Rev AB): nearest 1/4 in"
    RuleInputRow ws, 102, "CutMinLen", "Flag lumber cuts shorter than (in)", 6, "shop rule (Peter, Rev AB)"
    RuleInputRow ws, 103, "RunnerMidOver", _
        "Runners: add a middle 1x4 runner when the skid length (outside width) is over (in)", 48, "shop default - confirm"
End Sub

Private Sub AB_ColorTable(ByVal ws As Worksheet)
    Dim specs As Variant, i As Long, r As Long
    Dim lbl As String, defVal As String

    RuleBand ws, "AD105:AI105", "SW MODEL COLORS (R, G, B 0-255) - edit to recolour the SolidWorks model"
    specs = Array( _
        Array(106, "Skids", "110,70,40"), _
        Array(107, "Stringers", "160,100,50"), _
        Array(108, "Deck", "222,184,135"), _
        Array(109, "OSB walls", "230,205,150"), _
        Array(110, "Wall frames", "190,140,80"), _
        Array(111, "Lid", "150,170,110"), _
        Array(112, "Braces", "200,110,60"), _
        Array(113, "Runners", "90,90,90"))

    For i = LBound(specs) To UBound(specs)
        r = CLng(specs(i)(0))
        lbl = CStr(specs(i)(1))
        defVal = CStr(specs(i)(2))
        On Error Resume Next
        ws.Range("AD" & r).MergeArea.UnMerge
        ws.Range("AD" & r & ":AG" & r).Merge
        On Error GoTo 0
        With ws.Range("AD" & r)
            .Value = lbl
            .Font.Size = 9
        End With
        With ws.Range("AH" & r)
            .NumberFormat = "@"
            If Len(Trim$(CStr(.Value & ""))) = 0 Then .Value = defVal
            .Interior.Color = INPUT_FILL
            .Locked = False
            .Font.Size = 9
            .HorizontalAlignment = xlCenter
        End With
    Next i

    RefreshSWColorSwatches ws

    On Error Resume Next
    ThisWorkbook.Names("SWColorTable").Delete
    ThisWorkbook.Names.Add Name:="SWColorTable", RefersTo:="='" & ws.Name & "'!$AD$106:$AH$113"
    On Error GoTo 0
End Sub

Public Sub RefreshSWColorSwatches(ByVal ws As Worksheet)
    Dim r As Long, txt As String
    Dim rv As Long, gv As Long, bv As Long
    For r = 106 To 113
        txt = Trim$(CStr(ws.Range("AH" & r).Value & ""))
        If ParseRgbTriple(txt, rv, gv, bv) Then
            With ws.Range("AI" & r)
                .ClearContents
                .Interior.Color = RGB(rv, gv, bv)
            End With
        End If
    Next r
End Sub

Private Function ParseRgbTriple(ByVal txt As String, ByRef r As Long, ByRef g As Long, ByRef b As Long) As Boolean
    Dim parts As Variant
    parts = Split(txt, ",")
    If UBound(parts) <> 2 Then Exit Function
    r = CLng(Val(Trim$(parts(0))))
    g = CLng(Val(Trim$(parts(1))))
    b = CLng(Val(Trim$(parts(2))))
    ParseRgbTriple = True
End Function

' Runners use 1x4 at 8 / 10 / 12 ft. The rows exist from the catalog (ballpark prices); Peter: price TBD.
Private Sub AB_StockLumber1x4()
    Dim sl As Worksheet, r As Long, lens As Variant, L As Variant, found As Boolean, lastR As Long
    Set sl = ThisWorkbook.Worksheets("Stock Lumber")
    sl.Unprotect Password:=""
    lens = Array(96, 120, 144)
    For Each L In lens
        found = False
        For r = 5 To 104
            If Trim$(CStr(sl.Cells(r, 1).Value & "")) = "1x4" And Val(sl.Cells(r, 2).Value & "") = L Then
                found = True
                sl.Cells(r, 3).Value = "Yes"
                sl.Cells(r, 6).Value = "TBD"
                sl.Cells(r, 5).Value = "Rev AB runners under the skids - price TBD"
            End If
            If Len(Trim$(CStr(sl.Cells(r, 1).Value & ""))) > 0 Then lastR = r
        Next r
        If Not found And lastR < 104 Then
            lastR = lastR + 1
            sl.Cells(lastR, 1).Value = "1x4": sl.Cells(lastR, 2).Value = L: sl.Cells(lastR, 3).Value = "Yes"
            sl.Cells(lastR, 5).Value = "Rev AB runners under the skids - price TBD": sl.Cells(lastR, 6).Value = "TBD"
        End If
    Next L
End Sub

Private Sub AB_PrintArea(ByVal ws As Worksheet)
    ws.PageSetup.PrintArea = "$A$1:$AN$113"
End Sub
