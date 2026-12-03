Attribute VB_Name = "modGSTW_Return"
Option Explicit

' The workpaper summary is rebuilt from the tables every time it is asked for.
' The rows are written live (SUMIFS by account code), so nothing is a stored
' total that can drift after a recode, and the print area is set from the rows
' just written instead of a hard-coded 3968/1968/2148.

Private Const WORKPAPER_FIRST_ROW As Long = 7

Public Function BuildWorkpaper() As String
    Dim coding As ListObject
    Dim coa As ListObject
    Dim ws As Worksheet
    Dim i As Long
    Dim code As String
    Dim account As String
    Dim kind As String
    Dim treatment As String
    Dim taxable As String
    Dim section As String
    Dim rowCursor As Long
    Dim lastRow As Long
    Dim uncoded As Long
    Dim built As Long

    Dim gross As Object
    Dim gst As Object
    Dim net As Object
    Dim info As Object
    Dim attnIds() As String
    Dim attnMemos() As String
    Dim attnAmounts() As Double
    Dim attnWhy() As String
    Dim attnCount As Long

    Set coding = RequireTbl(T_CODING)
    Set coa = RequireTbl(T_COA)
    Set ws = RequireSheet(SHEET_WORKPAPER)

    ' The account, treatment and GST columns are formulas; this reads them, so
    ' they must be current even when the caller is running with manual
    ' calculation (the import path does).
    Recalculate

    Set gross = CreateObject("Scripting.Dictionary")
    Set gst = CreateObject("Scripting.Dictionary")
    Set net = CreateObject("Scripting.Dictionary")
    Set info = CreateObject("Scripting.Dictionary")

    ReDim attnIds(1 To DataRows(coding) + 1)
    ReDim attnMemos(1 To DataRows(coding) + 1)
    ReDim attnAmounts(1 To DataRows(coding) + 1)
    ReDim attnWhy(1 To DataRows(coding) + 1)

    For i = 1 To DataRows(coding)
        If Len(CellText(coding, i, "Tx ID")) > 0 Then
            code = CellText(coding, i, "Code")
            If Len(code) = 0 Or CellText(coding, i, "Status") = "Review" Then
                attnCount = attnCount + 1
                attnIds(attnCount) = CellText(coding, i, "Tx ID")
                attnMemos(attnCount) = CellText(coding, i, "Memo")
                attnAmounts(attnCount) = CellNum(coding, i, "Amount")
                If Len(code) = 0 Then
                    attnWhy(attnCount) = "Uncoded - not in the return yet"
                Else
                    attnWhy(attnCount) = "Review: " & CellText(coding, i, "Reason")
                End If
            End If
            If Len(code) = 0 Then
                uncoded = uncoded + 1
            Else
                If Not gross.Exists(code) Then
                    gross(code) = 0
                    gst(code) = 0
                    net(code) = 0
                    info(code) = Array(CellText(coding, i, "Account"), CellText(coding, i, "Type"), _
                                      CellText(coding, i, "GST Treatment"), CellText(coding, i, "Taxable"))
                End If
                gross(code) = CDbl(gross(code)) + CellNum(coding, i, "Amount")
                gst(code) = CDbl(gst(code)) + CellNum(coding, i, "GST")
                net(code) = CDbl(net(code)) + CellNum(coding, i, "Net")
            End If
        End If
    Next i

    ' Clear only the summary body, never the header or the title block. Merged
    ' section headers from the previous build must be released first, or the
    ' next build writes into a merge and the rows land in the wrong place.
    lastRow = LastUsedRow(ws, 3)
    If lastRow >= WORKPAPER_FIRST_ROW Then
        ws.Range(ws.Cells(WORKPAPER_FIRST_ROW, 2), ws.Cells(lastRow, 7)).UnMerge
        ws.Range(ws.Cells(WORKPAPER_FIRST_ROW, 2), ws.Cells(lastRow, 7)).Clear
    End If

    rowCursor = WORKPAPER_FIRST_ROW

    Dim order As Variant
    order = Array("Taxable income", "Zero-rated income", "Non-taxable income", _
                  "Taxable purchases and expenses", "Non-taxable purchases and expenses", _
                  "Other - not in the return")

    Dim s As Long
    Dim key As Variant
    Dim sectionStart As Long
    Dim sectionEnd As Long

    For s = LBound(order) To UBound(order)
        section = CStr(order(s))

        ' Group the codes for this section once, so the sheet order follows the
        ' chart rather than a random dictionary order.
        Dim codes() As String
        Dim codeCount As Long
        codeCount = 0
        ReDim codes(1 To gross.Count + 1)
        For Each key In gross.Keys
            If SectionOf(info(key)) = section Then
                codeCount = codeCount + 1
                codes(codeCount) = CStr(key)
            End If
        Next key

        If codeCount > 0 Then
            SortStrings codes, codeCount

            ws.Cells(rowCursor, 2).Value = section
            ws.Range(ws.Cells(rowCursor, 2), ws.Cells(rowCursor, 7)).Merge
            With ws.Cells(rowCursor, 2)
                .Font.Bold = True
                .Font.Size = 11
                .Font.Color = RGB(255, 255, 255)
                .Interior.Color = RGB(31, 41, 55)
                .HorizontalAlignment = xlLeft
            End With
            ws.Rows(rowCursor).RowHeight = 20
            rowCursor = rowCursor + 1

            sectionStart = rowCursor
            For i = 1 To codeCount
                code = codes(i)
                ws.Cells(rowCursor, 2).NumberFormat = "@"
                ws.Cells(rowCursor, 2).Value = code
                ws.Cells(rowCursor, 3).Value = CStr(info(code)(0))
                ws.Cells(rowCursor, 4).Formula = "=SUMIFS(tblCoding[Amount],tblCoding[Code],""" & EscapeCode(code) & """)"
                ws.Cells(rowCursor, 5).Formula = "=SUMIFS(tblCoding[GST],tblCoding[Code],""" & EscapeCode(code) & """)"
                ws.Cells(rowCursor, 6).Formula = "=SUMIFS(tblCoding[Net],tblCoding[Code],""" & EscapeCode(code) & """)"
                ws.Cells(rowCursor, 4).Resize(1, 3).NumberFormat = "#,##0.00;[Red](#,##0.00)"
                rowCursor = rowCursor + 1
            Next i
            sectionEnd = rowCursor - 1

            ws.Cells(rowCursor, 3).Value = "Subtotal " & LCase$(section)
            ws.Cells(rowCursor, 4).Formula = "=SUM(D" & sectionStart & ":D" & sectionEnd & ")"
            ws.Cells(rowCursor, 5).Formula = "=SUM(E" & sectionStart & ":E" & sectionEnd & ")"
            ws.Cells(rowCursor, 6).Formula = "=SUM(F" & sectionStart & ":F" & sectionEnd & ")"
            ws.Cells(rowCursor, 3).Resize(1, 4).Font.Bold = True
            ws.Cells(rowCursor, 3).Resize(1, 4).Interior.Color = RGB(241, 245, 249)
            ws.Cells(rowCursor, 4).Resize(1, 3).NumberFormat = "#,##0.00;[Red](#,##0.00)"
            rowCursor = rowCursor + 2
            built = built + codeCount
        End If
    Next s

    ' Grand total over the section subtotals that were actually written.
    ws.Cells(rowCursor, 3).Value = "Grand total"
    ws.Cells(rowCursor, 3).Font.Bold = True
    ws.Cells(rowCursor, 4).Formula = GrandTotalFormula(ws, WORKPAPER_FIRST_ROW, rowCursor - 1)
    ws.Cells(rowCursor, 4).Resize(1, 3).Font.Bold = True
    ws.Cells(rowCursor, 4).Resize(1, 3).NumberFormat = "#,##0.00;[Red](#,##0.00)"
    ws.Cells(rowCursor, 3).Resize(1, 4).Interior.Color = RGB(226, 232, 240)
    rowCursor = rowCursor + 2

    ' The workpaper itself says what is not ready, largest first, so the
    ' accountant opens one sheet and sees the work instead of hunting rows.
    If attnCount > 0 Then
        SortAttention attnIds, attnMemos, attnAmounts, attnWhy, attnCount

        ws.Cells(rowCursor, 2).Value = "Needs attention (" & attnCount & ")"
        ws.Range(ws.Cells(rowCursor, 2), ws.Cells(rowCursor, 7)).Merge
        With ws.Cells(rowCursor, 2)
            .Font.Bold = True
            .Font.Color = RGB(255, 255, 255)
            .Interior.Color = RGB(185, 28, 28)
        End With
        rowCursor = rowCursor + 1

        ws.Cells(rowCursor, 2).Value = "Tx ID"
        ws.Cells(rowCursor, 3).Value = "Memo"
        ws.Cells(rowCursor, 4).Value = "Amount"
        ws.Cells(rowCursor, 5).Value = "Why"
        ws.Cells(rowCursor, 2).Resize(1, 4).Font.Bold = True
        ws.Cells(rowCursor, 2).Resize(1, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
        rowCursor = rowCursor + 1

        Dim shown As Long
        shown = attnCount
        If shown > 40 Then shown = 40
        For i = 1 To shown
            ws.Cells(rowCursor, 2).NumberFormat = "@"
            ws.Cells(rowCursor, 2).Value = attnIds(i)
            ws.Cells(rowCursor, 3).Value = Left$(attnMemos(i), 70)
            ws.Cells(rowCursor, 4).Value = attnAmounts(i)
            ws.Cells(rowCursor, 4).NumberFormat = "#,##0.00;[Red](#,##0.00)"
            ws.Cells(rowCursor, 5).Value = attnWhy(i)
            ws.Cells(rowCursor, 5).Font.Italic = True
            rowCursor = rowCursor + 1
        Next i
        If attnCount > shown Then
            ws.Cells(rowCursor, 3).Value = "... and " & (attnCount - shown) & " more on the Coding sheet"
            ws.Cells(rowCursor, 3).Font.Italic = True
            rowCursor = rowCursor + 1
        End If
        rowCursor = rowCursor + 1
    End If

    ws.Cells(rowCursor, 2).Value = "Built " & Format$(Now, "yyyy-mm-dd hh:mm") & "  |  " & _
        built & " account(s)" & _
        IIf(uncoded > 0, "  |  " & uncoded & " transaction(s) still uncoded - this summary is incomplete", "")
    ws.Cells(rowCursor, 2).Font.Italic = True
    ws.Cells(rowCursor, 2).Font.Size = 9
    ws.Cells(rowCursor, 2).Font.Color = IIf(uncoded > 0, RGB(185, 28, 28), RGB(100, 116, 139))
    ws.Range(ws.Cells(rowCursor, 2), ws.Cells(rowCursor, 7)).Merge

    ws.PageSetup.PrintArea = "A1:G" & CStr(rowCursor)
    ws.Cells(6, 4).Resize(1, 3).NumberFormat = "#,##0.00;[Red](#,##0.00)"

    Recalculate
    AuditLog "Workpaper", built & " account row(s) rebuilt, " & uncoded & " uncoded transaction(s)"

    ' Persist what this job taught us, so the next period starts ahead. A
    ' read-only folder or a missing script runtime must never fail a build.
    Dim learned As String
    If UCase$(CfgText("Cfg_LearnAuto")) <> "N" Then
        On Error Resume Next
        learned = LearnFromWorkpaper()
        If Err.Number <> 0 Then
            Err.Clear
            learned = ""
        End If
        On Error GoTo 0
    End If

    BuildWorkpaper = "Workpaper rebuilt: " & built & " account(s)." & vbCrLf & _
        IIf(uncoded = 0, "Every transaction is coded.", uncoded & " transaction(s) are still uncoded - the summary is incomplete until they are.")
    If Len(learned) > 0 Then BuildWorkpaper = BuildWorkpaper & vbCrLf & vbCrLf & learned
End Function

Private Function GrandTotalFormula(ByVal ws As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long) As String
    ' Sum every "Subtotal ..." row written in this block. The macro knows the
    ' rows because it just wrote them; the sheet carries no fixed range.
    Dim r As Long
    Dim parts As String

    For r = firstRow To lastRow
        If left$(CStr(ws.Cells(r, 3).Value), 8) = "Subtotal" Then
            parts = parts & IIf(Len(parts) > 0, ",", "") & "D" & r
        End If
    Next r

    If Len(parts) = 0 Then parts = "D" & firstRow
    GrandTotalFormula = "=SUM(" & parts & ")"
End Function

' Largest exposure first: an uncoded $12,000 payment matters more than an
' uncoded $4 coffee, and the reviewer starts at the top.
Private Sub SortAttention(ByRef ids() As String, ByRef memos() As String, _
                          ByRef amounts() As Double, ByRef why() As String, ByVal count As Long)
    Dim i As Long
    Dim j As Long
    Dim best As Long
    Dim tmpText As String
    Dim tmpAmount As Double

    For i = 1 To count - 1
        best = i
        For j = i + 1 To count
            If Abs(amounts(j)) > Abs(amounts(best)) Then best = j
        Next j
        If best <> i Then
            tmpText = ids(i): ids(i) = ids(best): ids(best) = tmpText
            tmpText = memos(i): memos(i) = memos(best): memos(best) = tmpText
            tmpText = why(i): why(i) = why(best): why(best) = tmpText
            tmpAmount = amounts(i): amounts(i) = amounts(best): amounts(best) = tmpAmount
        End If
    Next i
End Sub

Private Function SectionOf(ByVal entry As Variant) As String
    Dim kind As String
    Dim treatment As String
    Dim taxable As String

    kind = LCase$(CStr(entry(1)))
    treatment = LCase$(CStr(entry(2)))
    taxable = UCase$(CStr(entry(3)))

    If kind = "income" Then
        If treatment = "zero" Then
            SectionOf = "Zero-rated income"
        ElseIf taxable = "YES" Then
            SectionOf = "Taxable income"
        Else
            SectionOf = "Non-taxable income"
        End If
    ElseIf kind = "expense" Or kind = "asset" Then
        If taxable = "YES" Then
            SectionOf = "Taxable purchases and expenses"
        Else
            SectionOf = "Non-taxable purchases and expenses"
        End If
    Else
        SectionOf = "Other - not in the return"
    End If
End Function

Private Function EscapeCode(ByVal code As String) As String
    EscapeCode = Replace(code, """", """""")
End Function

Private Sub SortStrings(ByRef values() As String, ByVal count As Long)
    Dim i As Long
    Dim j As Long
    Dim temp As String

    For i = 2 To count
        temp = values(i)
        j = i - 1
        Do While j >= 1
            If StrComp(values(j), temp, vbTextCompare) > 0 Then
                values(j + 1) = values(j)
                j = j - 1
            Else
                Exit Do
            End If
        Loop
        values(j + 1) = temp
    Next i
End Sub
