Attribute VB_Name = "modGSTW_UI"
Option Explicit

' The workbook ships without buttons because the template is generated outside
' Excel. On first open this module draws them, so the file stays generated and
' the UI stays one click away.

Private Const SHAPE_PREFIX As String = "btnGSTW_"
Private Const SHAPE_ROUNDED As Long = 5       ' msoShapeRoundedRectangle
Private Const SHAPE_NO_FILL_LINE As Long = 0  ' msoFalse

Public Sub EnsureButtons(Optional ByVal sheetName As String = "")
    Dim ws As Worksheet
    Dim i As Long
    Dim spec As Variant
    Dim shp As Object
    Dim topCell As Range
    Dim buttonWidth As Double
    Dim buttonHeight As Double
    Dim rowsWithButtons As Variant
    Dim target As String
    Dim textColour As Long
    Dim isTool As Boolean

    If Len(sheetName) = 0 Then target = SHEET_HOME Else target = sheetName
    Select Case target
        Case SHEET_HOME
            Set ws = RequireSheet(SHEET_HOME)
        Case SHEET_HISTORY
            Set ws = RequireSheet(SHEET_HISTORY)
        Case Else
            Exit Sub
    End Select

    ' Remove only our own shapes; never touch anything the user drew.
    For i = ws.Shapes.Count To 1 Step -1
        If Left$(ws.Shapes(i).Name, Len(SHAPE_PREFIX)) = SHAPE_PREFIX Then
            ws.Shapes(i).Delete
        End If
    Next i

    Select Case ws.Name
        Case SHEET_HOME
            rowsWithButtons = Array(12, 14, 16, 18, 20, 22, 24, 26, 28, 30)
        Case SHEET_HISTORY
            rowsWithButtons = Array(4, 6)
        Case Else
            Exit Sub
    End Select

    For i = LBound(rowsWithButtons) To UBound(rowsWithButtons)
        ws.Rows(rowsWithButtons(i)).RowHeight = 24
        If i < UBound(rowsWithButtons) Then ws.Rows(rowsWithButtons(i) + 1).RowHeight = 8
    Next i

    spec = Actions(ws)
    For i = LBound(spec) To UBound(spec)
        Set topCell = ws.Range("B" & CStr(rowsWithButtons(i)))
        buttonWidth = ws.Range("B" & CStr(rowsWithButtons(i)) & ":E" & CStr(rowsWithButtons(i))).Width - 6
        buttonHeight = 26

        Set shp = ws.Shapes.AddShape(SHAPE_ROUNDED, topCell.Left, topCell.Top - 1, buttonWidth, buttonHeight)
        shp.Name = SHAPE_PREFIX & Format$(i + 1, "00")
        ' Primary steps: the colour chosen on Setup. Tools: white, grey outline.
        shp.Fill.ForeColor.RGB = ButtonColour()
        textColour = RGB(255, 255, 255)
        isTool = False
        Select Case CStr(spec(i)(0))
            Case "Run steps 2-4", "Mark selected rows as reviewed", _
                 "Learn from this workpaper", "Clear the API key from this workbook", _
                 "Recalculate"
                shp.Fill.ForeColor.RGB = RGB(255, 255, 255)
                textColour = RGB(51, 65, 85)
                isTool = True
        End Select
        If isTool Then
            shp.Line.Visible = -1  ' msoTrue
            shp.Line.ForeColor.RGB = RGB(203, 213, 225)
            shp.Line.Weight = 0.75
        Else
            shp.Line.Visible = SHAPE_NO_FILL_LINE
        End If
        shp.Shadow.Visible = SHAPE_NO_FILL_LINE
        shp.OnAction = CStr(spec(i)(1))

        With shp.TextFrame2
            .VerticalAnchor = 3 ' msoAnchorMiddle
            .MarginLeft = 8
            .MarginRight = 8
            With .TextRange
                .Text = CStr(spec(i)(0))
                .Font.Size = 10
                .Font.Bold = -1  ' msoTrue
                .Font.Fill.ForeColor.RGB = textColour
                .Font.Name = "Segoe UI"
                .ParagraphFormat.Alignment = 2 ' msoAlignCenter
            End With
        End With
    Next i
End Sub

' The step-button colour is the accountant's choice (Setup > Button colour):
' a named shade from the dropdown or any #RRGGBB. Anything unreadable falls
' back to Slate, so a typo can never leave the buttons invisible.
Public Function ButtonColour() As Long
    Dim choice As String
    Dim hexText As String

    ButtonColour = RGB(51, 65, 85) ' Slate
    On Error Resume Next
    choice = Trim$(CfgText("Cfg_ButtonColour"))
    On Error GoTo 0

    Select Case LCase$(choice)
        Case "", "slate": ButtonColour = RGB(51, 65, 85)
        Case "graphite": ButtonColour = RGB(38, 38, 38)
        Case "navy": ButtonColour = RGB(30, 58, 95)
        Case "steel": ButtonColour = RGB(71, 98, 130)
        Case "teal": ButtonColour = RGB(17, 94, 89)
        Case "forest": ButtonColour = RGB(39, 82, 60)
        Case "plum": ButtonColour = RGB(88, 54, 87)
        Case "copper": ButtonColour = RGB(154, 82, 46)
        Case Else
            hexText = Replace(choice, "#", "")
            If Len(hexText) = 6 And hexText Like "[0-9A-Fa-f][0-9A-Fa-f][0-9A-Fa-f][0-9A-Fa-f][0-9A-Fa-f][0-9A-Fa-f]" Then
                ButtonColour = RGB(CLng("&H" & Mid$(hexText, 1, 2)), _
                                   CLng("&H" & Mid$(hexText, 3, 2)), _
                                   CLng("&H" & Mid$(hexText, 5, 2)))
            End If
    End Select
End Function

' Rows of (caption, macro) kept in one place so the buttons and the Guide
' cannot drift apart. Home and History each get their own set.
Private Function Actions(ByVal ws As Worksheet) As Variant
    Select Case ws.Name
        Case SHEET_HISTORY
            Actions = Array( _
                Array("Scan again", "GSTW_HistoryScanAgain"), _
                Array("Finish", "GSTW_HistoryFinish"))
            Exit Function
    End Select

    Actions = Array( _
        Array("0   Eat old workpapers", "GSTW_EatOldWorkpapers"), _
        Array("1   Import bank file", "GSTW_ImportBankFile"), _
        Array("2   Auto-code with rules", "GSTW_AutoCode"), _
        Array("3   Code the rest with the AI", "GSTW_LLMCode"), _
        Array("4   Build workpaper and checks", "GSTW_BuildWorkpaper"), _
        Array("Run steps 2-4", "GSTW_RunAll"), _
        Array("Mark selected rows as reviewed", "GSTW_MarkReviewed"), _
        Array("Learn from this workpaper", "GSTW_LearnNow"), _
        Array("Clear the API key from this workbook", "GSTW_ClearKey"), _
        Array("Recalculate", "GSTW_Recalc"))
End Function

Public Sub RefreshStatus()
    Dim ws As Worksheet
    Dim uncoded As String
    Dim review As String
    Dim box15 As String

    On Error Resume Next
    Set ws = Sh(SHEET_HOME)
    If ws Is Nothing Then Exit Sub

    uncoded = CStr(ws.Range("KPI_Uncoded").Value)
    review = CStr(ws.Range("KPI_Review").Value)
    box15 = Format$(ws.Range("KPI_Box15").Value, "#,##0.00")

    Application.StatusBar = "GST workpaper ready  |  uncoded " & uncoded & _
                            "  |  review " & review & "  |  Box 15 " & box15
    On Error GoTo 0
End Sub

Public Sub ReportError(ByVal step As String, ByVal message As String, _
                       Optional ByVal auditDetail As String = "")
    Dim shown As String
    Dim logged As String

    SayDone
    shown = PlainMessage(message)
    If Len(auditDetail) > 0 Then
        logged = auditDetail
    Else
        logged = message
    End If
    AuditLog "ERROR " & step, logged
    MsgBox "The workbook stopped at: " & step & "." & vbCrLf & _
           shown & vbCrLf & vbCrLf & _
           DataNoteFor(step) & vbCrLf & vbCrLf & _
           "Fix the problem above, then run the step again.", _
           vbExclamation, "GST workpaper"
End Sub

' What the failed step may have written must be told truthfully, per step, so
' the accountant knows whether pressing the button again is safe. Finish saves
' Memory before its sheet updates, so it can leave learned rows behind; a
' blanket "nothing changed" would be a lie after that point.
Private Function DataNoteFor(ByVal step As String) As String
    If InStr(1, step, "Finish", vbTextCompare) > 0 Then
        DataNoteFor = "Memory may already hold newly learned rows and some " & _
                      "History rows may have been written. Check the Audit sheet. " & _
                      "Finishing again is safe: a file is never learned twice."
    ElseIf InStr(1, step, "Import", vbTextCompare) > 0 Then
        DataNoteFor = "Bank lines added before the stop stay on the Bank sheet. Before importing " & _
                      "again, check 'Bank total agrees with the coding total' on the Checks sheet."
    ElseIf InStr(1, step, "LLM", vbTextCompare) > 0 Or InStr(1, step, "Auto-code", vbTextCompare) > 0 Then
        DataNoteFor = "Codes already written are kept and the rest stay uncoded. " & _
                      "It is safe to run the step again."
    ElseIf InStr(1, step, "Build", vbTextCompare) > 0 Or InStr(1, step, "Recalc", vbTextCompare) > 0 Then
        DataNoteFor = "Your coding was not changed. It is safe to run the step again."
    Else
        DataNoteFor = "Some rows may have been written; check the Audit sheet."
    End If
End Function

' Keep internal routine names out of the popup. The audit log still gets the
' full text, so a reviewer can trace exactly which helper failed.
Private Function PlainMessage(ByVal message As String) As String
    Dim text As String

    text = message
    text = StripPrefix(text, "ApplyMappingList: ")
    text = StripPrefix(text, "RequireTbl: ")
    text = StripPrefix(text, "RequireCol: ")
    text = StripPrefix(text, "modGSTW_Table: ")
    text = StripPrefix(text, "modGSTW_Import: ")
    text = StripPrefix(text, "modGSTW_LLM: ")
    text = StripPrefix(text, "modGSTW_Table ")
    text = StripPrefix(text, "modGSTW_Import ")
    text = StripPrefix(text, "modGSTW_LLM ")
    PlainMessage = text
End Function

Private Function StripPrefix(ByVal text As String, ByVal prefix As String) As String
    If Len(text) >= Len(prefix) Then
        If StrComp(Left$(text, Len(prefix)), prefix, vbTextCompare) = 0 Then
            StripPrefix = Mid$(text, Len(prefix) + 1)
            Exit Function
        End If
    End If
    StripPrefix = text
End Function

Public Function Confirm(ByVal message As String, Optional ByVal title As String = "GST workpaper") As Boolean
    Confirm = (MsgBox(message, vbQuestion + vbYesNo, title) = vbYes)
End Function

Public Sub ShowSummary(ByVal title As String, ByVal message As String)
    SayDone
    MsgBox message, vbInformation, title
End Sub
