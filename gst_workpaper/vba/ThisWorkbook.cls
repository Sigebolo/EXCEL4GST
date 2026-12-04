Attribute VB_Name = "ThisWorkbook"
Option Explicit

' Opening the workbook must never start a run: it only draws the buttons and
' refreshes the status line. Nothing is imported, coded or sent without a click.

Private Sub Workbook_Open()
    On Error Resume Next
    EnsureButtons
    EnsureButtons SHEET_HISTORY
    Recalculate
    RefreshStatus
    On Error GoTo 0
End Sub

Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
    On Error Resume Next
    RefreshStatus
    On Error GoTo 0
End Sub

' A person's answer is final: typing or pasting a code on Coding[Code] marks
' the row reviewed by them, and no later rule or model run may overwrite it.
Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    Dim coding As ListObject
    Dim codeCol As Long
    Dim txCol As Long
    Dim methodCol As Long
    Dim statusCol As Long
    Dim reviewedByCol As Long
    Dim reviewedAtCol As Long
    Dim data As Range
    Dim hit As Range
    Dim codeCell As Range
    Dim rowIndex As Long

    On Error GoTo CleanFail

    If Sh.Name = SHEET_HISTORY Then
        HistorySheetChange Target
        Exit Sub
    End If
    If Sh.Name <> SHEET_CODING Then Exit Sub

    Set coding = Tbl(T_CODING)
    If coding Is Nothing Then Exit Sub
    If coding.DataBodyRange Is Nothing Then Exit Sub

    codeCol = ColIdx(coding, "Code")
    If codeCol = 0 Then Exit Sub

    Set data = coding.DataBodyRange
    Set hit = Application.Intersect(Target, data.Columns(codeCol))
    If hit Is Nothing Then Exit Sub

    txCol = ColIdx(coding, "Tx ID")
    methodCol = ColIdx(coding, "Method")
    statusCol = ColIdx(coding, "Status")
    reviewedByCol = ColIdx(coding, "Reviewed By")
    reviewedAtCol = ColIdx(coding, "Reviewed At")
    If txCol = 0 Then Exit Sub

    Application.EnableEvents = False

    For Each codeCell In hit.Cells
        rowIndex = codeCell.Row - data.Row + 1
        If Len(Trim$(CStr(data.Cells(rowIndex, txCol).Value & ""))) > 0 Then
            If Len(Trim$(CStr(codeCell.Value & ""))) > 0 Then
                If methodCol > 0 Then data.Cells(rowIndex, methodCol).Value = "Manual"
                If statusCol > 0 Then data.Cells(rowIndex, statusCol).Value = "Coded"
                If reviewedByCol > 0 Then data.Cells(rowIndex, reviewedByCol).Value = Application.UserName
                If reviewedAtCol > 0 Then
                    With data.Cells(rowIndex, reviewedAtCol)
                        .Value = Now
                        .NumberFormat = "yyyy-mm-dd hh:mm"
                    End With
                End If
                codeCell.NumberFormat = "@"
                If IsNumeric(codeCell.Value) Then codeCell.Value = CStr(codeCell.Value)
            End If
        End If
    Next codeCell

CleanExit:
    Application.EnableEvents = True
    Exit Sub

CleanFail:
    Resume CleanExit
End Sub
