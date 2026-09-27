Attribute VB_Name = "RevACSetup"
Option Explicit

' Rev AC setup: SolidWorks colour table defaults (pine lumber, OSB sheets tan); rule 1 label (walls add verticals OR
' rails only where a bay's short side is over PanelSpanMax).

Private mACErrors As String

Public Function RevACLastErrors() As String
    RevACLastErrors = mACErrors
End Function

Public Sub ApplyRevACSetup()
    Dim stepName As String
    Dim ws As Worksheet
    mACErrors = ""
    Application.EnableEvents = False
    Set ws = ThisWorkbook.Worksheets("Designer Calculator")
    ws.Unprotect Password:=""
    On Error GoTo StepErr

    stepName = "AC_ColorDefaults": AC_ColorDefaults ws
    stepName = "AC_Rule1Label": AC_Rule1Label ws

    Application.EnableEvents = True
    Exit Sub
StepErr:
    mACErrors = mACErrors & stepName & ": " & Err.Number & " " & Err.Description & vbLf
    Resume Next
End Sub

Private Sub AC_ColorDefaults(ByVal ws As Worksheet)
    Dim r As Long, lbl As String, v As String
    For r = 106 To 113
        lbl = Trim$(CStr(ws.Range("AD" & r).Value & ""))
        v = SWColorDefault(lbl)
        If Len(v) > 0 Then
            ws.Range("AH" & r).NumberFormat = "@"
            ws.Range("AH" & r).Value = v
        End If
    Next r
    RefreshSWColorSwatches ws
    ws.Range("AD105").MergeArea.Cells(1, 1).Value = "SW MODEL COLORS (R, G, B 0-255) - pine lumber, OSB sheets tan - edit to recolour the SolidWorks model"
End Sub

' Rule 1 row (PanelSpanMax): wording for the Rev AC per-wall rule; the value is left as the user set it.
Private Sub AC_Rule1Label(ByVal ws As Worksheet)
    Dim c As Range
    Set c = ThisWorkbook.Names("PanelSpanMax").RefersToRange
    ws.Range("AD" & c.Row).MergeArea.Cells(1, 1).Value = "Rule 1: max panel span (in) across the sheet strong axis; walls add verticals OR rails only where a bay's short side is over; blank = off"
    ws.Range("AI" & c.Row).Value = "shop default - confirm (Peter's start value; 7/16 OSB is commonly stamped 24/16 - check the stamp; lay the sheet strong axis as the Rule 1 note says)"
End Sub
