Attribute VB_Name = "modGSTW_Checks"
Option Explicit

' Checks live as formulas on the Checks sheet so the result is visible and
' auditable. The macros only summarise them - they never overwrite a PASS.

Public Function CheckSummary() As String
    Dim lo As ListObject
    Dim i As Long
    Dim failed As Long
    Dim failing As String
    Dim warning As Long
    Dim result As String

    Set lo = RequireTbl(T_CHECKS)
    Recalculate

    For i = 1 To DataRows(lo)
        result = UCase$(CellText(lo, i, "Result"))
        If result = "FAIL" Then
            failed = failed + 1
            failing = failing & "  - " & CellText(lo, i, "Check") & " (" & CellText(lo, i, "Severity") & ")" & vbCrLf
            If UCase$(CellText(lo, i, "Severity")) = "WARNING" Then warning = warning + 1
        End If
    Next i

    If failed = 0 Then
        CheckSummary = "All checks pass. The return is ready to review and file."
    Else
        CheckSummary = failed & " check(s) failing (" & warning & " warning):" & vbCrLf & failing & vbCrLf & _
                       "Fix the blocking ones before filing. The Checks sheet shows what each one proves."
    End If
End Function
