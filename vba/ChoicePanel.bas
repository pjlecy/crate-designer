Attribute VB_Name = "ChoicePanel"
Option Explicit

' Rev AD: Skid / Stringer choices on the Designer summary panel (J4 / J5 dropdowns).
' Single source of truth = the CONSTRUCTION OPTIONS cells (opt_Skid AF64, opt_StrProf AF66, opt_StrOrient AF68).
' J4 / J5 only mirror them: picking in J4 / J5 writes the option cells, editing the option cells rewrites J4 / J5.
' The house default (2x6 stacked flat x2 / 2x6 flat) is written as a BLANK option cell, as before, so load sizing
' may still size the member when a weight is entered (an explicit choice fixes the member).

Public Const PANEL_SKID As String = "J4"
Public Const PANEL_STR As String = "J5"
Public Const PANEL_RUN As String = "J6"   ' Runners (opt_Runners AF82); the deck gap value K6 carries its own label
Private Const DECKGAP_FMT As String = """Deck gap ""General;;""Deck gap 0"";""Deck ""@"

Private Function OptCell(ByVal nm As String) As Range
    On Error Resume Next
    Set OptCell = ShopCell(nm)
    If Not OptCell Is Nothing Then Set OptCell = OptCell.MergeArea.Cells(1, 1)
End Function

Private Function OptRaw(ByVal nm As String) As String
    Dim c As Range
    Set c = OptCell(nm)
    If c Is Nothing Then Exit Function
    If IsError(c.Value) Then Exit Function
    OptRaw = Trim$(CStr(c.Value & ""))
End Function

Private Function PKey(ByVal s As String) As String
    PKey = LCase$(Replace(Replace(Replace(Trim$(s), " ", ""), ChrW(215), "x"), "-", ""))
End Function

' Listed value of an option list for raw text ("" if not listed).
Private Function Listed(ByVal nm As String, ByVal raw As String) As String
    Dim it As Variant
    For Each it In Split(OptionList(nm), ",")
        If PKey(CStr(it)) = PKey(raw) Then Listed = CStr(it): Exit Function
    Next it
End Function

Private Function DefaultOf(ByVal nm As String) As String
    DefaultOf = Split(OptionList(nm), ",")(0)
End Function

Public Function IsSquareProf(ByVal prof As String) As Boolean
    Dim t As Double, w As Double
    If LumberSize(prof, t, w) Then IsSquareProf = (Abs(t - w) < 0.001)
End Function

Public Function StrChoiceText(ByVal prof As String, ByVal orient As String) As String
    If IsSquareProf(prof) Then
        StrChoiceText = prof
    Else
        StrChoiceText = prof & " " & IIf(LCase$(Trim$(orient)) = "on edge", "on edge", "flat")
    End If
End Function

' J5 list: every stringer size x orientation (square sizes once).
Public Function PanelStrList() As String
    Dim p As Variant, s As String
    For Each p In Split(OptionList("opt_strprof"), ",")
        If IsSquareProf(CStr(p)) Then
            s = s & "," & p
        Else
            s = s & "," & p & " flat," & p & " on edge"
        End If
    Next p
    PanelStrList = Mid$(s, 2)
End Function

Public Function PanelSkidList() As String
    PanelSkidList = OptionList("opt_skid")
End Function

' What the option cells say, as panel text (blank = default; unlisted text shown as typed).
Public Function PanelSkidText() As String
    Dim raw As String, v As String
    raw = OptRaw("opt_Skid")
    If Len(raw) = 0 Then PanelSkidText = DefaultOf("opt_skid"): Exit Function
    v = Listed("opt_skid", raw)
    If Len(v) = 0 Then
        If InStr(1, raw, "ply", vbTextCompare) > 0 Then v = SkidFromBuild(raw)
    End If
    If Len(v) = 0 Then v = raw
    PanelSkidText = v
End Function

Public Function PanelRunText() As String
    Dim v As String
    v = Listed("opt_runners", OptRaw("opt_Runners"))
    If Len(OptRaw("opt_Runners")) = 0 Then v = DefaultOf("opt_runners")
    If Len(v) = 0 Then v = OptRaw("opt_Runners")
    PanelRunText = v
End Function

Public Function PanelStrText() As String
    Dim rp As String, ro As String, p As String, o As String
    rp = OptRaw("opt_StrProf"): ro = OptRaw("opt_StrOrient")
    If Len(rp) = 0 Then p = DefaultOf("opt_strprof") Else p = Listed("opt_strprof", rp)
    If Len(p) = 0 Then p = rp
    If Len(ro) = 0 Then o = DefaultOf("opt_strorient") Else o = Listed("opt_strorient", ro)
    If Len(o) = 0 Then o = ro
    PanelStrText = StrChoiceText(p, o)
End Function

Private Function FmtTxt(ByVal s As String) As String
    FmtTxt = Replace(s, """", "")
End Function

' Rewrite J4 / J5 from the option cells. usedSkid / usedStr = the members the last Generate used (load sizing may
' differ from a blank = default choice); when they differ the label carries a * and a note says what was used.
Public Sub SyncChoicePanel(Optional ByVal ws As Worksheet, Optional ByVal usedSkid As String = "", Optional ByVal usedStr As String = "")
    Dim ev As Boolean, wasProt As Boolean, sk As String, st As String
    If Not LayoutRevAtLeastAD() Then Exit Sub
    If ws Is Nothing Then Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    On Error Resume Next
    ev = Application.EnableEvents
    Application.EnableEvents = False
    wasProt = ws.ProtectContents
    If wasProt Then ws.Unprotect Password:=""
    sk = PanelSkidText(): st = PanelStrText()
    ws.Range(PANEL_SKID).Value = sk
    ws.Range(PANEL_STR).Value = st
    ws.Range(PANEL_RUN).Value = PanelRunText()
    ws.Range(PANEL_RUN).NumberFormat = """Runners 1x4 ""@"
    ws.Range("K6").NumberFormat = DECKGAP_FMT
    ws.Range(PANEL_SKID).ClearComments
    ws.Range(PANEL_STR).ClearComments
    If Len(usedSkid) > 0 And PKey(usedSkid) <> PKey(sk) Then
        ws.Range(PANEL_SKID).NumberFormat = """Skids* ""@"
        SetRangeNote ws.Range(PANEL_SKID), "Load sizing (weight AE7) used " & usedSkid & " for this job. Choose a skid here to fix it."
    Else
        ws.Range(PANEL_SKID).NumberFormat = """Skids ""@"
    End If
    If Len(usedStr) > 0 And PKey(usedStr) <> PKey(st) Then
        ws.Range(PANEL_STR).NumberFormat = """Stringers* ""@"
        SetRangeNote ws.Range(PANEL_STR), "Load sizing (weight AE7) used " & usedStr & " for this job. Choose a stringer here to fix it."
    Else
        ws.Range(PANEL_STR).NumberFormat = """Stringers ""@"
    End If
    If wasProt Then ws.Protect Password:="", DrawingObjects:=False, Contents:=True, Scenarios:=True
    Application.EnableEvents = ev
    On Error GoTo 0
End Sub

' A pick in J4 / J5 -> the option cells (default = blank, as the option cells use it), then J4 / J5 re-read them.
Public Sub PanelChoiceChanged(ByVal ws As Worksheet, ByVal Target As Range)
    Dim ev As Boolean, wasProt As Boolean, v As String, p As String, o As String, it As Variant, hit As Boolean
    If Not LayoutRevAtLeastAD() Then Exit Sub
    On Error Resume Next
    ev = Application.EnableEvents
    Application.EnableEvents = False
    wasProt = ws.ProtectContents
    If wasProt Then ws.Unprotect Password:=""
    If Not Intersect(Target, ws.Range(PANEL_SKID)) Is Nothing Then
        v = Trim$(CStr(ws.Range(PANEL_SKID).Value & ""))
        If Len(v) = 0 Then
            OptCell("opt_Skid").Value = ""
        ElseIf Len(Listed("opt_skid", v)) > 0 Then
            v = Listed("opt_skid", v)
            If v = DefaultOf("opt_skid") Then OptCell("opt_Skid").Value = "" Else OptCell("opt_Skid").Value = v
        End If
    End If
    If Not Intersect(Target, ws.Range(PANEL_STR)) Is Nothing Then
        v = Trim$(CStr(ws.Range(PANEL_STR).Value & ""))
        hit = False
        If Len(v) = 0 Then
            p = "": o = "": hit = True
        Else
            For Each it In Split(PanelStrList(), ",")
                If PKey(CStr(it)) = PKey(v) Then
                    hit = True
                    If InStr(1, CStr(it), " on edge", vbTextCompare) > 0 Then
                        p = Split(CStr(it), " ")(0): o = "on edge"
                    ElseIf InStr(1, CStr(it), " flat", vbTextCompare) > 0 Then
                        p = Split(CStr(it), " ")(0): o = ""
                    Else
                        p = CStr(it): o = ""
                    End If
                    Exit For
                End If
            Next it
            If hit And p = DefaultOf("opt_strprof") Then p = ""
        End If
        If hit Then
            OptCell("opt_StrProf").Value = p
            OptCell("opt_StrOrient").Value = o
        End If
    End If
    If Not Intersect(Target, ws.Range(PANEL_RUN)) Is Nothing Then
        v = Listed("opt_runners", Trim$(CStr(ws.Range(PANEL_RUN).Value & "")))
        If Len(Trim$(CStr(ws.Range(PANEL_RUN).Value & ""))) = 0 Or v = DefaultOf("opt_runners") Then
            OptCell("opt_Runners").Value = ""
        ElseIf Len(v) > 0 Then
            OptCell("opt_Runners").Value = v
        End If
    End If
    If wasProt Then ws.Protect Password:="", DrawingObjects:=False, Contents:=True, Scenarios:=True
    Application.EnableEvents = ev
    On Error GoTo 0
    SyncChoicePanel ws
End Sub

' Build-time / repair: J4 / J5 as cream input dropdowns with an input message naming the option cells.
Public Sub EnsureChoicePanel(Optional ByVal ws As Worksheet)
    Dim wasProt As Boolean, c As Variant, r As Range
    If Not LayoutRevAtLeastAD() Then Exit Sub
    If ws Is Nothing Then Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    On Error Resume Next
    wasProt = ws.ProtectContents
    If wasProt Then ws.Unprotect Password:=""
    For Each c In Array(PANEL_SKID, PANEL_STR, PANEL_RUN)
        Set r = ws.Range(CStr(c))
        r.Validation.Delete
        If c = PANEL_SKID Then
            r.Validation.Add Type:=3, AlertStyle:=1, Formula1:=PanelSkidList()
            r.Validation.InputTitle = "Skids"
            r.Validation.InputMessage = "Pick the skid. Same setting as Skid (" & ShopCellAddr("opt_Skid") & ") in CONSTRUCTION OPTIONS; change either one."
        ElseIf c = PANEL_RUN Then
            r.Validation.Add Type:=3, AlertStyle:=1, Formula1:=OptionList("opt_runners")
            r.Validation.InputTitle = "Runners"
            r.Validation.InputMessage = "1x4 runners under the skids (Yes / No). Same setting as Runners (" & ShopCellAddr("opt_Runners") & _
                "); works with any skid. 1x4 price is TBD on Stock Lumber."
        Else
            r.Validation.Add Type:=3, AlertStyle:=1, Formula1:=PanelStrList()
            r.Validation.InputTitle = "Stringers"
            r.Validation.InputMessage = "Pick the stringer. Same setting as Stringer size (" & ShopCellAddr("opt_StrProf") & ") + orientation (" & _
                ShopCellAddr("opt_StrOrient") & "); change either one."
        End If
        r.Validation.IgnoreBlank = True
        r.Validation.InCellDropdown = True
        r.Validation.ShowInput = True
        r.Locked = False
        r.Interior.Color = RGB(252, 245, 228)
        r.Font.Color = RGB(0, 0, 0)
        r.Font.Size = 9
        r.Font.Bold = False
        r.HorizontalAlignment = xlLeft
        r.ShrinkToFit = True
        r.WrapText = False
    Next c
    ws.Range("K6").NumberFormat = DECKGAP_FMT
    ws.Range("K6").ShrinkToFit = True
    ' The stringer size cell offers 4x4 too (the option list grew).
    ApplyOptionDropdowns ws
    If wasProt Then ws.Protect Password:="", DrawingObjects:=False, Contents:=True, Scenarios:=True
    On Error GoTo 0
    SyncChoicePanel ws
End Sub
