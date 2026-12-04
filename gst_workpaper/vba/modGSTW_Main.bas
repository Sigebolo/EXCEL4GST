Attribute VB_Name = "modGSTW_Main"
Option Explicit

' Button entry points. Each one is a complete step: it brackets the workbook
' work (screen off, manual calculation), reports its own error to the Audit
' sheet, and never leaves the workbook half-calculated.

' The error text of the step that just failed, read before BusyEnd runs.
Private failText As String

Public Sub GSTW_ImportBankFile()
    Dim picked As Variant
    Dim result As String

    On Error GoTo Fail

    picked = Application.GetOpenFilename( _
        "Bank export (*.csv;*.txt),*.csv;*.txt,All files (*.*),*.*", , _
        "Choose the bank export")
    If VarType(picked) = vbBoolean Then Exit Sub
    If Len(CStr(picked)) = 0 Then Exit Sub

    BusyBegin
    result = ImportBankFile(CStr(picked))

    ' Import is the one click: once rows land, the rules and the workpaper
    ' rebuild follow immediately. Only the paid LLM step waits for a yes.
    If LastImportCount > 0 Then
        Say "Coding with rules and rebuilding the workpaper..."
        result = result & vbCrLf & vbCrLf & AutoCode()
        result = result & vbCrLf & vbCrLf & BuildWorkpaper()
    End If
    BusyEnd

    AuditLog "Step", "Import bank file"
    ShowSummary "Import", result
    RefreshStatus
    Exit Sub

Fail:
    ' Read the cause first: BusyEnd's On Error Resume Next resets Err.
    failText = Err.Description
    BusyEnd
    ReportError "Import bank file", failText
End Sub

Public Sub GSTW_AutoCode()
    Dim result As String

    On Error GoTo Fail
    BusyBegin
    result = AutoCode()
    BusyEnd

    ShowSummary "Auto-code", result
    RefreshStatus
    Exit Sub

Fail:
    ' Read the cause first: BusyEnd's On Error Resume Next resets Err.
    failText = Err.Description
    BusyEnd
    ReportError "Auto-code with rules", failText
End Sub

Public Sub GSTW_LLMCode()
    Dim result As String
    Dim pending As Long

    On Error GoTo Fail

    pending = UncodedCount()
    If pending = 0 Then
        ShowSummary "LLM code", "Every row is already coded. Nothing was sent."
        Exit Sub
    End If

    If Not Confirm(pending & " bank line(s) still have no code." & vbCrLf & vbCrLf & _
                   "If you continue, the date, description and amount of each line are sent over " & _
                   "the internet to the AI service below, and the provider may charge for it:" & vbCrLf & vbCrLf & _
                   "  " & CfgText("Cfg_LLMModel") & vbCrLf & "  " & CfgText("Cfg_LLMEndpoint") & vbCrLf & vbCrLf & _
                   "Yes = send them.  No = leave them for you to code by hand.", "Send to the AI?") Then
        Exit Sub
    End If

    BusyBegin
    result = CodeWithLLM()
    BusyEnd

    ShowSummary "LLM code", result
    RefreshStatus
    Exit Sub

Fail:
    ' Read the cause first: BusyEnd's On Error Resume Next resets Err.
    failText = Err.Description
    BusyEnd
    ReportError "Code with the LLM", failText
End Sub

Public Sub GSTW_BuildWorkpaper()
    Dim result As String
    Dim checks As String

    On Error GoTo Fail
    BusyBegin
    result = BuildWorkpaper()
    checks = CheckSummary()
    BusyEnd

    ShowSummary "Workpaper", result & vbCrLf & vbCrLf & checks
    RefreshStatus
    Exit Sub

Fail:
    ' Read the cause first: BusyEnd's On Error Resume Next resets Err.
    failText = Err.Description
    BusyEnd
    ReportError "Build workpaper", failText
End Sub

Public Sub GSTW_RunAll()
    Dim pending As Long
    Dim result As String
    Dim checks As String

    On Error GoTo Fail

    BusyBegin
    result = AutoCode()
    BusyEnd

    pending = UncodedCount()
    If pending > 0 Then
        If Len(CfgText("Cfg_LLMKey")) > 0 Then
            ' The rules result is shown first on its own, so "Yes" can only
            ' mean "send to the AI".
            ShowSummary "Coding with rules done", result
            If Confirm(pending & " bank line(s) are still uncoded." & vbCrLf & vbCrLf & _
                       "Send them to the AI now (" & CfgText("Cfg_LLMModel") & ")? The date, description " & _
                       "and amount of each line go over the internet, and the provider may charge for it." & _
                       vbCrLf & vbCrLf & "Yes = send them.  No = update the workpaper without them.", _
                       "Send to the AI?") Then
                BusyBegin
                result = result & vbCrLf & vbCrLf & CodeWithLLM()
                BusyEnd
            End If
        Else
            result = result & vbCrLf & vbCrLf & _
                     "No API key in Setup: " & pending & " row(s) are waiting for a key or for manual coding."
        End If
    End If

    BusyBegin
    result = result & vbCrLf & vbCrLf & BuildWorkpaper()
    checks = CheckSummary()
    BusyEnd

    ShowSummary "Run all", result & vbCrLf & vbCrLf & checks
    RefreshStatus
    Exit Sub

Fail:
    ' Read the cause first: BusyEnd's On Error Resume Next resets Err.
    failText = Err.Description
    BusyEnd
    ReportError "Run all", failText
End Sub

Public Sub GSTW_MarkReviewed()
    Dim result As String

    On Error GoTo Fail
    result = MarkSelectedReviewed()
    If Len(result) > 0 Then
        ShowSummary "Review", result
        RefreshStatus
    End If
    Exit Sub

Fail:
    ' Read the cause first: BusyEnd's On Error Resume Next resets Err.
    failText = Err.Description
    ReportError "Mark reviewed", failText
End Sub

Public Sub GSTW_LearnNow()
    Dim result As String

    On Error GoTo Fail
    BusyBegin
    ' Uses the Memory sheet as it stands, so a row deleted there is really
    ' forgotten instead of being reloaded from the file.
    result = LearnFromWorkpaper()
    BusyEnd

    ShowSummary "Learn", result
    RefreshStatus
    Exit Sub

Fail:
    ' Read the cause first: BusyEnd's On Error Resume Next resets Err.
    failText = Err.Description
    BusyEnd
    ReportError "Learn from this workpaper", failText
End Sub

Public Sub GSTW_ClearKey()
    If Not Confirm("Remove the API key from this workbook?" & vbCrLf & vbCrLf & _
                   "The key is stored only in Setup. Clearing it is safe once the coding is done, " & _
                   "and is required before the workbook leaves your machine.", "Clear API key") Then
        Exit Sub
    End If

    On Error GoTo Fail
    CfgSet "Cfg_LLMKey", ""
    AuditLog "Key", "API key cleared from Setup by " & CurrentUser()
    ShowSummary "Clear API key", "The API key has been removed from this workbook."
    RefreshStatus
    Exit Sub

Fail:
    ' Read the cause first: BusyEnd's On Error Resume Next resets Err.
    failText = Err.Description
    ReportError "Clear API key", failText
End Sub

Public Sub GSTW_Recalc()
    On Error GoTo Fail
    BusyBegin
    Recalculate
    BusyEnd
    RefreshStatus
    Exit Sub

Fail:
    ' Read the cause first: BusyEnd's On Error Resume Next resets Err.
    failText = Err.Description
    BusyEnd
    ReportError "Recalculate", failText
End Sub

' --- Support ------------------------------------------------------------

Public Function UncodedCount() As Long
    Dim coding As ListObject
    Dim i As Long

    Set coding = Tbl(T_CODING)
    If coding Is Nothing Then Exit Function

    For i = 1 To DataRows(coding)
        If Len(CellText(coding, i, "Tx ID")) > 0 Then
            If Len(CellText(coding, i, "Code")) = 0 Then UncodedCount = UncodedCount + 1
        End If
    Next i
End Function

Private Sub BusyBegin()
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual
End Sub

Private Sub BusyEnd()
    On Error Resume Next
    Application.Calculation = xlCalculationAutomatic
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.StatusBar = False
End Sub
