Attribute VB_Name = "ThisWorkbook"
Option Explicit

' Opening the workbook must never start a run: it only draws the buttons and
' refreshes the status line. Nothing is imported, coded or sent without a click.

Private Sub Workbook_Open()
    On Error Resume Next
    EnsureButtons
    Recalculate
    RefreshStatus
    On Error GoTo 0
End Sub

Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
    On Error Resume Next
    RefreshStatus
    On Error GoTo 0
End Sub
