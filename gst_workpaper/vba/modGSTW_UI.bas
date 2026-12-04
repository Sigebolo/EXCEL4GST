Attribute VB_Name = "modGSTW_UI"
Option Explicit

' The workbook ships without buttons because the template is generated outside
' Excel. On first open this module draws them, so the file stays generated and
' the UI stays one click away.

Private Const SHAPE_PREFIX As String = "btnGSTW_"
Private Const SHAPE_ROUNDED As Long = 5       ' msoShapeRoundedRectangle
Private Const SHAPE_NO_FILL_LINE As Long = 0  ' msoFalse

Public Sub EnsureButtons()
    Dim history As Worksheet

    DrawButtons RequireSheet(SHEET_HOME), Actions(SHEET_HOME), _
                Array(12, 14, 16, 18, 20, 22, 24, 26, 28, 30)

    ' The History sheet carries its own two buttons: answer the mapping list,
    ' then finish. They sit above the mapping table.
    Set history = Sh(SHEET_HISTORY)
    If Not history Is Nothing Then
        DrawButtons history, Actions(SHEET_HISTORY), Array(4, 6)
    End If
End Sub

' Draw one sheet's buttons at the given rows, in column B.
Private Sub DrawButtons(ByVal ws As Worksheet, ByVal spec As Variant, ByVal rowsWithButtons As Variant)
    Dim i As Long
    Dim shp As Object
    Dim topCell As Range
    Dim buttonWidth As Double
    Dim caption As String
    Dim rowNumber As Long

    ' Remove only our own shapes; never touch anything the user drew.
    For i = ws.Shapes.Count To 1 Step -1
        If Left$(ws.Shapes(i).Name, Len(SHAPE_PREFIX)) = SHAPE_PREFIX Then
            ws.Shapes(i).Delete
        End If
    Next i

    For i = LBound(rowsWithButtons) To UBound(rowsWithButtons)
        rowNumber = CLng(rowsWithButtons(i))
        ws.Rows(rowNumber).RowHeight = 24
        If i < UBound(rowsWithButtons) Then
            If CLng(rowsWithButtons(i + 1)) > rowNumber + 1 Then ws.Rows(rowNumber + 1).RowHeight = 6
        End If
    Next i

    For i = LBound(spec) To UBound(spec)
        If i <= UBound(rowsWithButtons) Then
            rowNumber = CLng(rowsWithButtons(i))
            caption = CStr(spec(i)(0))
            Set topCell = ws.Range("B" & CStr(rowNumber))
            buttonWidth = ws.Range("B" & CStr(rowNumber) & ":E" & CStr(rowNumber)).Width - 6

            Set shp = ws.Shapes.AddShape(SHAPE_ROUNDED, topCell.Left, topCell.Top - 1, buttonWidth, 26)
            shp.Name = SHAPE_PREFIX & Format$(i + 1, "00")
            ' Numbered steps are the main path; everything else is a utility. The
            ' caption decides, not the position, so adding a step cannot silently
            ' turn the next button grey.
            If IsStepCaption(caption) Then
                shp.Fill.ForeColor.RGB = RGB(15, 118, 110)
            Else
                shp.Fill.ForeColor.RGB = RGB(71, 85, 105)
            End If
            shp.Line.Visible = SHAPE_NO_FILL_LINE
            shp.Shadow.Visible = SHAPE_NO_FILL_LINE
            shp.OnAction = CStr(spec(i)(1))

            With shp.TextFrame2
                .VerticalAnchor = 3 ' msoAnchorMiddle
                .MarginLeft = 8
                .MarginRight = 8
                With .TextRange
                    .Text = caption
                    .Font.Size = 11
                    .Font.Bold = -1  ' msoTrue
                    .Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
                    .ParagraphFormat.Alignment = 2 ' msoAlignCenter
                End With
            End With
        End If
    Next i
End Sub

Private Function IsStepCaption(ByVal caption As String) As Boolean
    Dim code As Long

    If Len(caption) = 0 Then Exit Function
    code = AscW(Left$(caption, 1))
    IsStepCaption = (code >= 48 And code <= 57)
End Function

' Rows of (caption, macro) kept in one place so the buttons and the Guide
' cannot drift apart. `slot` names the sheet they are drawn on.
Private Function Actions(ByVal slot As String) As Variant
    If slot = SHEET_HISTORY Then
        Actions = Array( _
            Array("Scan again", "ScanAgain"), _
            Array("Finish", "FinishHistory"))
    Else
        Actions = Array( _
            Array("0   Eat old workpapers", "GSTW_EatOldWorkpapers"), _
            Array("1   Import bank file", "GSTW_ImportBankFile"), _
            Array("2   Auto-code with rules", "GSTW_AutoCode"), _
            Array("3   Code the rest with the LLM", "GSTW_LLMCode"), _
            Array("4   Build workpaper and checks", "GSTW_BuildWorkpaper"), _
            Array("Run steps 2-4", "GSTW_RunAll"), _
            Array("Mark selected rows as reviewed", "GSTW_MarkReviewed"), _
            Array("Learn from this workpaper", "GSTW_LearnNow"), _
            Array("Clear the API key from this workbook", "GSTW_ClearKey"), _
            Array("Recalculate", "GSTW_Recalc"))
    End If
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

Public Sub ReportError(ByVal step As String, ByVal message As String)
    SayDone
    AuditLog "ERROR " & step, message
    MsgBox "The workbook stopped at: " & step & vbCrLf & vbCrLf & _
           message & vbCrLf & vbCrLf & _
           "Nothing was posted and the bank data is unchanged. Fix the message, then run the step again.", _
           vbExclamation, "GST workpaper"
End Sub

Public Function Confirm(ByVal message As String, Optional ByVal title As String = "GST workpaper") As Boolean
    Confirm = (MsgBox(message, vbQuestion + vbYesNo, title) = vbYes)
End Function

Public Sub ShowSummary(ByVal title As String, ByVal message As String)
    SayDone
    MsgBox message, vbInformation, title
End Sub
