Attribute VB_Name = "modGSTW_History"
Option Explicit

Private Const ARRAY_CHUNK As Long = 256
Private Const MAX_HEADER_ROWS As Long = 30
Private Const HEADERMAP_FILE As String = "GST_HeaderMap.csv"
Private Const HEADERMAP_HEADER As String = "Heading,Code,Set By,Set At"
Private Const NEW_ACCOUNT As String = "NEW"
Private Const NEW_ACCOUNT_LABEL As String = "NEW - Add as new account"
Private Const EXPENSE_MIN As Long = 300
Private Const EXPENSE_MAX As Long = 499

Private Type HistoryCandidate
    FileName As String
    SheetName As String
    RowNumber As Long
    Layout As String
    Payee As String
    Heading As String
    Code As String
    Status As String
    Reason As String
End Type

Private Type HistoryRow
    FileName As String
    SheetName As String
    RowNumber As Long
    Layout As String
    Payee As String
    Heading As String
    Code As String
    Status As String
    Reason As String
End Type

Private mCandidates() As HistoryCandidate
Private mCandidateCount As Long
Private mHistoryRows() As HistoryRow
Private mHistoryRowCount As Long
Private mFiles() As String
Private mFileCount As Long
Private mLayoutOverrides As Object
Private mSkipReasons As Object
Private mVerticalSheets As Long
Private mHorizontalSheets As Long
Private mSkipSheets As Long
Private mCodeNorm As Variant
Private mPayeeNorm As Variant
Private mBookNorm As Variant
Private mTotalNorm As Variant
Private mHeaderMap As Object
Private mHeaderBy As Object
Private mHeaderAt As Object
Private mHeaderHeading As Object
Private mHeaderLoaded As Boolean
Private mChartMap As Object
Private mChartCodeSet As Object

Public Sub GSTW_EatOldWorkpapers()
    RunScan False
End Sub

Public Sub GSTW_HistoryScanAgain()
    RunScan True
End Sub

Public Sub GSTW_HistoryFinish()
    FinishHistory
End Sub

' Finish itself is the next task. The scan calls this automatically when every
' heading already maps; the placeholder text is kept so older builds still say
' what happened instead of failing silently.
Public Sub FinishHistory()
    MsgBox "Finish not built yet.", vbInformation, "GST workpaper"
    ' The old placeholder was: MsgBox "Eat old workpapers is not built yet."
End Sub

Private Sub RunScan(ByVal rescan As Boolean)
    Dim files() As String
    Dim i As Long
    Dim stateSaved As Boolean
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevAlerts As Boolean
    Dim summary As String

    On Error GoTo Fail

    If rescan Then
        If mFileCount = 0 Then
            MsgBox "There is nothing to scan again yet. Run Eat old workpapers first.", _
                   vbInformation, "GST workpaper"
            Exit Sub
        End If
        ReadLayoutOverrides
        ReDim files(1 To mFileCount)
        For i = 1 To mFileCount
            files(i) = mFiles(i)
        Next i
    Else
        If Not PickSources(files) Then Exit Sub
        Set mLayoutOverrides = Nothing
    End If

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    stateSaved = True
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False

    ResetHistory
    LoadHeaderMap
    If Not rescan Then ResetFiles
    For i = LBound(files) To UBound(files)
        AddScannedFile files(i)
        Say "Reading " & FileNameOf(files(i)) & " (" & i & " of " & UBound(files) & ")"
        ScanFile files(i)
    Next i
    WriteMappingList
    ResolveCandidateRows
    ResolveHistoryRows
    WriteHistoryTable

    RestoreApp prevScreen, prevEvents, prevAlerts
    stateSaved = False
    SayDone
    summary = HistorySummary()
    ShowSummary "Eat old workpapers", summary
    If Not HasUnmappedHeadings() Then FinishHistory
    Exit Sub

Fail:
    If stateSaved Then RestoreApp prevScreen, prevEvents, prevAlerts
    SayDone
    MsgBox "Eat old workpapers stopped: " & Err.Description, vbExclamation, "GST workpaper"
End Sub

Private Sub RestoreApp(ByVal screenOn As Boolean, ByVal eventsOn As Boolean, ByVal alertsOn As Boolean)
    On Error Resume Next
    Application.DisplayAlerts = alertsOn
    Application.EnableEvents = eventsOn
    Application.ScreenUpdating = screenOn
    On Error GoTo 0
End Sub

Private Function PickSources(ByRef files() As String) As Boolean
    Dim answer As Long
    Dim fd As Object
    Dim folder As String
    Dim i As Long
    Dim picked As Collection

    answer = MsgBox("Choose old workpapers to read." & vbCrLf & vbCrLf & _
                    "Yes = pick a folder" & vbCrLf & _
                    "No = pick one or more files" & vbCrLf & _
                    "Cancel = stop", vbYesNoCancel + vbQuestion, "Eat old workpapers")
    If answer = vbCancel Then Exit Function

    Set picked = New Collection
    If answer = vbYes Then
        Set fd = Application.FileDialog(msoFileDialogFolderPicker)
        With fd
            .Title = "Choose the folder of old workpapers"
            .AllowMultiSelect = False
            If .Show <> -1 Then Exit Function
            folder = CStr(.SelectedItems(1))
        End With
        CollectFolderFiles folder, picked
    Else
        Set fd = Application.FileDialog(msoFileDialogFilePicker)
        With fd
            .Title = "Choose old workpapers"
            .AllowMultiSelect = True
            .Filters.Clear
            .Filters.Add "Workpapers", "*.xlsx;*.xlsm;*.xls;*.csv"
            .Filters.Add "All files", "*.*"
            If .Show <> -1 Then Exit Function
            For i = 1 To .SelectedItems.Count
                If IsSupportedFile(CStr(.SelectedItems(i))) Then picked.Add CStr(.SelectedItems(i))
            Next i
        End With
    End If

    If picked.Count = 0 Then
        MsgBox "No .xlsx, .xlsm, .xls or .csv files were chosen.", vbInformation, "GST workpaper"
        Exit Function
    End If

    ReDim files(1 To picked.Count)
    For i = 1 To picked.Count
        files(i) = CStr(picked(i))
    Next i
    PickSources = True
End Function

Private Sub CollectFolderFiles(ByVal folder As String, ByVal picked As Collection)
    Dim name As String
    Dim path As String
    Dim sep As String

    sep = Application.PathSeparator
    If Right$(folder, 1) <> sep Then folder = folder & sep
    name = Dir$(folder & "*.*")
    Do While Len(name) > 0
        If Left$(name, 1) <> "~" Then
            path = folder & name
            If IsSupportedFile(path) Then picked.Add path
        End If
        name = Dir$
    Loop
End Sub

Private Function IsSupportedFile(ByVal path As String) As Boolean
    Dim dot As Long
    Dim ext As String

    dot = InStrRev(path, ".")
    If dot = 0 Then Exit Function
    ext = LCase$(Mid$(path, dot + 1))
    Select Case ext
        Case "xlsx", "xlsm", "xls", "csv"
            IsSupportedFile = True
    End Select
End Function

Private Function FileNameOf(ByVal path As String) As String
    Dim sep As Long
    sep = InStrRev(path, Application.PathSeparator)
    If sep > 0 Then
        FileNameOf = Mid$(path, sep + 1)
    Else
        FileNameOf = path
    End If
End Function

Private Sub AddScannedFile(ByVal path As String)
    Dim i As Long

    For i = 1 To mFileCount
        If StrComp(mFiles(i), path, vbTextCompare) = 0 Then Exit Sub
    Next i

    If mFileCount = 0 Then
        ReDim mFiles(1 To ARRAY_CHUNK)
    ElseIf mFileCount >= UBound(mFiles) Then
        ReDim Preserve mFiles(1 To UBound(mFiles) + ARRAY_CHUNK)
    End If
    mFileCount = mFileCount + 1
    mFiles(mFileCount) = path
End Sub

Private Sub ResetFiles()
    Erase mFiles
    mFileCount = 0
End Sub

Private Sub ResetHistory()
    Erase mCandidates
    Erase mHistoryRows
    mCandidateCount = 0
    mHistoryRowCount = 0
    mVerticalSheets = 0
    mHorizontalSheets = 0
    mSkipSheets = 0
    Set mSkipReasons = CreateObject("Scripting.Dictionary")
    mSkipReasons.CompareMode = 1
    Set mChartMap = Nothing
    Set mChartCodeSet = Nothing
    mHeaderLoaded = False
End Sub

Private Sub ReadLayoutOverrides()
    Dim lo As ListObject
    Dim i As Long
    Dim key As String
    Dim value As String

    Set mLayoutOverrides = CreateObject("Scripting.Dictionary")
    mLayoutOverrides.CompareMode = 1
    Set lo = Tbl(T_HISTORY)
    If lo Is Nothing Then Exit Sub

    For i = 1 To DataRows(lo)
        key = UCase$(CellText(lo, i, "File") & vbTab & CellText(lo, i, "Sheet"))
        value = CellText(lo, i, "Layout")
        If Len(key) > 1 Then
            If StrComp(value, "Vertical", vbTextCompare) = 0 Or _
               StrComp(value, "Horizontal", vbTextCompare) = 0 Or _
               StrComp(value, "Skip", vbTextCompare) = 0 Then
                If Not mLayoutOverrides.Exists(key) Then mLayoutOverrides.Add key, value
            End If
        End If
    Next i
End Sub

Private Function LayoutOverrideFor(ByVal fileLabel As String, ByVal sheetName As String) As String
    Dim key As String

    If mLayoutOverrides Is Nothing Then Exit Function
    key = UCase$(fileLabel & vbTab & sheetName)
    If mLayoutOverrides.Exists(key) Then LayoutOverrideFor = CStr(mLayoutOverrides(key))
End Function

Private Sub ScanFile(ByVal path As String)
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim fileLabel As String
    Dim opened As Boolean
    Dim desc As String

    fileLabel = FileNameOf(path)
    On Error GoTo Fail
    Set wb = Workbooks.Open(path, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
    opened = True
    For Each ws In wb.Worksheets
        ScanSheet ws, fileLabel
    Next ws
    wb.Close SaveChanges:=False
    opened = False
    Exit Sub

Fail:
    desc = Err.Description
    If opened Then
        On Error Resume Next
        wb.Close SaveChanges:=False
        On Error GoTo 0
    End If
    NoteSkip "could not read"
    AddHistoryRow fileLabel, "", 0, "Skip", "", "", "", "Skipped", _
                  "could not read: " & desc
End Sub

Private Sub ScanSheet(ByVal ws As Worksheet, ByVal fileLabel As String)
    Dim used As Range
    Dim data As Variant
    Dim scalarData(1 To 1, 1 To 1) As Variant
    Dim rowCount As Long
    Dim colCount As Long
    Dim firstRow As Long
    Dim headerRow As Long
    Dim payeeCol As Long
    Dim codeCol As Long
    Dim layout As String
    Dim overrideLayout As String

    On Error GoTo Fail

    Set used = ws.UsedRange
    If used Is Nothing Then
        SkipSheet fileLabel, ws.Name, "no workpaper table found"
        Exit Sub
    End If

    rowCount = used.Rows.Count
    colCount = used.Columns.Count
    firstRow = used.Row
    If rowCount < 1 Or colCount < 1 Then
        SkipSheet fileLabel, ws.Name, "no workpaper table found"
        Exit Sub
    End If

    data = used.Value2
    If IsEmpty(data) Then
        SkipSheet fileLabel, ws.Name, "no workpaper table found"
        Exit Sub
    End If
    If Not IsArray(data) Then
        scalarData(1, 1) = data
        data = scalarData
    End If

    headerRow = FindHeaderRow(data, rowCount, colCount, layout, payeeCol, codeCol)
    If headerRow = 0 Then
        SkipSheet fileLabel, ws.Name, "no workpaper table found"
        Exit Sub
    End If

    overrideLayout = LayoutOverrideFor(fileLabel, ws.Name)
    If Len(overrideLayout) > 0 Then layout = overrideLayout

    If StrComp(layout, "Skip", vbTextCompare) = 0 Then
        SkipSheet fileLabel, ws.Name, "layout set to Skip"
        Exit Sub
    End If

    If StrComp(layout, "Vertical", vbTextCompare) = 0 Then
        mVerticalSheets = mVerticalSheets + 1
        ReadVertical data, ws.Name, fileLabel, headerRow, rowCount, colCount, _
                     payeeCol, codeCol, firstRow
    ElseIf StrComp(layout, "Horizontal", vbTextCompare) = 0 Then
        mHorizontalSheets = mHorizontalSheets + 1
        ReadHorizontal data, ws.Name, fileLabel, headerRow, rowCount, colCount, _
                       payeeCol, firstRow
    Else
        SkipSheet fileLabel, ws.Name, "no workpaper table found"
    End If
    Exit Sub

Fail:
    SkipSheet fileLabel, ws.Name, "could not read: " & Err.Description
End Sub

Private Sub SkipSheet(ByVal fileLabel As String, ByVal sheetName As String, ByVal reason As String)
    NoteSkip reason
    mSkipSheets = mSkipSheets + 1
    AddHistoryRow fileLabel, sheetName, 0, "Skip", "", "", "", "Skipped", reason
End Sub

Private Function FindHeaderRow(ByVal data As Variant, ByVal rowCount As Long, ByVal colCount As Long, _
                               ByRef layout As String, ByRef payeeCol As Long, ByRef codeCol As Long) As Long
    Dim r As Long
    Dim lastRow As Long

    EnsureHeadingCaches
    lastRow = rowCount
    If lastRow > MAX_HEADER_ROWS Then lastRow = MAX_HEADER_ROWS

    For r = 1 To lastRow
        DetectLayout data, r, rowCount, colCount, layout, payeeCol, codeCol
        If Len(layout) > 0 Then
            FindHeaderRow = r
            Exit Function
        End If
    Next r

    layout = "Skip"
    payeeCol = 0
    codeCol = 0
End Function

Private Sub DetectLayout(ByVal data As Variant, ByVal rowIndex As Long, ByVal rowCount As Long, _
                         ByVal colCount As Long, ByRef layout As String, ByRef payeeCol As Long, _
                         ByRef codeCol As Long)
    Dim candidatePayee As Long
    Dim candidateCode As Long

    layout = ""
    payeeCol = 0
    codeCol = 0

    candidateCode = FindHeadingColumn(data, rowIndex, colCount, mCodeNorm)
    candidatePayee = FindHeadingColumn(data, rowIndex, colCount, mPayeeNorm)

    If candidateCode > 0 Then
        layout = "Vertical"
        payeeCol = candidatePayee
        codeCol = candidateCode
    ElseIf candidatePayee > 0 Then
        If CountNumericAccountColumns(data, rowIndex, rowCount, colCount, candidatePayee) >= 2 Then
            layout = "Horizontal"
            payeeCol = candidatePayee
            codeCol = 0
        End If
    End If
End Sub

Private Function FindHeadingColumn(ByVal data As Variant, ByVal rowIndex As Long, _
                                   ByVal colCount As Long, ByVal headings As Variant) As Long
    Dim c As Long
    Dim k As Long
    Dim normal As String

    For c = 1 To colCount
        normal = NormHeading(CellString(data(rowIndex, c)))
        If Len(normal) > 0 Then
            For k = LBound(headings) To UBound(headings)
                If normal = CStr(headings(k)) Then
                    FindHeadingColumn = c
                    Exit Function
                End If
            Next k
        End If
    Next c
End Function

Private Function CountNumericAccountColumns(ByVal data As Variant, ByVal headerRow As Long, _
                                            ByVal rowCount As Long, ByVal colCount As Long, _
                                            ByVal payeeCol As Long) As Long
    Dim c As Long
    Dim r As Long
    Dim normal As String
    Dim total As Long

    For c = 1 To colCount
        If c <> payeeCol Then
            normal = NormHeading(CellString(data(headerRow, c)))
            If Len(normal) > 0 Then
                If Not IsBookkeepingHeading(normal) Then
                    For r = headerRow + 1 To rowCount
                        If IsNumberCell(data(r, c)) Then
                            total = total + 1
                            Exit For
                        End If
                    Next r
                End If
            End If
        End If
    Next c
    CountNumericAccountColumns = total
End Function

Private Sub ReadVertical(ByVal data As Variant, ByVal sheetName As String, ByVal fileLabel As String, _
                         ByVal headerRow As Long, ByVal rowCount As Long, ByVal colCount As Long, _
                         ByVal payeeCol As Long, ByVal codeCol As Long, ByVal firstRow As Long)
    Dim r As Long
    Dim actualRow As Long
    Dim payee As String
    Dim code As String

    If codeCol = 0 Then
        SkipSheet fileLabel, sheetName, "no code column for Vertical layout"
        Exit Sub
    End If

    For r = headerRow + 1 To rowCount
        actualRow = firstRow + r - 1
        If IsTotalRow(data, r, colCount) Then
            AddSkippedRow fileLabel, sheetName, actualRow, "Vertical", "total row"
        Else
            If payeeCol > 0 Then payee = CellString(data(r, payeeCol)) Else payee = ""
            code = CellString(data(r, codeCol))

            If Len(payee) = 0 Then
                AddSkippedRow fileLabel, sheetName, actualRow, "Vertical", "blank payee"
            ElseIf Len(code) = 0 Then
                AddSkippedRow fileLabel, sheetName, actualRow, "Vertical", "empty code"
            Else
                AddCandidate fileLabel, sheetName, actualRow, "Vertical", payee, code, code, "Ready", ""
                AddHistoryRow fileLabel, sheetName, actualRow, "Vertical", payee, code, code, "Ready", ""
            End If
        End If
    Next r
End Sub

Private Sub ReadHorizontal(ByVal data As Variant, ByVal sheetName As String, ByVal fileLabel As String, _
                           ByVal headerRow As Long, ByVal rowCount As Long, ByVal colCount As Long, _
                           ByVal payeeCol As Long, ByVal firstRow As Long)
    Dim r As Long
    Dim c As Long
    Dim actualRow As Long
    Dim payee As String
    Dim normal As String
    Dim value As Variant
    Dim hits As Long
    Dim hitCol As Long
    Dim hasText As Boolean
    Dim heading As String

    For r = headerRow + 1 To rowCount
        actualRow = firstRow + r - 1
        If IsTotalRow(data, r, colCount) Then
            AddSkippedRow fileLabel, sheetName, actualRow, "Horizontal", "total row"
        Else
            If payeeCol > 0 Then payee = CellString(data(r, payeeCol)) Else payee = ""

            If Len(payee) = 0 Then
                AddSkippedRow fileLabel, sheetName, actualRow, "Horizontal", "blank payee"
            Else
                hits = 0
                hitCol = 0
                hasText = False

                For c = 1 To colCount
                    If c <> payeeCol Then
                        normal = NormHeading(CellString(data(headerRow, c)))
                        If Len(normal) > 0 Then
                            If Not IsBookkeepingHeading(normal) Then
                                value = data(r, c)
                                If IsNumberCell(value) Then
                                    hits = hits + 1
                                    If hitCol = 0 Then hitCol = c
                                ElseIf Len(CellString(value)) > 0 Then
                                    hasText = True
                                End If
                            End If
                        End If
                    End If
                Next c

                If hits >= 2 Then
                    NoteSkip "split row"
                    AddHistoryRow fileLabel, sheetName, actualRow, "Horizontal", payee, "", "", _
                                  "Split row", hits & " account columns have amounts"
                ElseIf hasText Then
                    AddSkippedRow fileLabel, sheetName, actualRow, "Horizontal", "amount is text"
                ElseIf hits = 1 Then
                    heading = CellString(data(headerRow, hitCol))
                    AddCandidate fileLabel, sheetName, actualRow, "Horizontal", payee, heading, "", "Ready", ""
                    AddHistoryRow fileLabel, sheetName, actualRow, "Horizontal", payee, heading, "", "Ready", ""
                Else
                    AddSkippedRow fileLabel, sheetName, actualRow, "Horizontal", "no amount"
                End If
            End If
        End If
    Next r
End Sub

Private Sub AddSkippedRow(ByVal fileLabel As String, ByVal sheetName As String, ByVal rowNumber As Long, _
                          ByVal layout As String, ByVal reason As String)
    NoteSkip reason
    AddHistoryRow fileLabel, sheetName, rowNumber, layout, "", "", "", "Skipped", reason
End Sub

Private Sub NoteSkip(ByVal reason As String)
    If mSkipReasons Is Nothing Then
        Set mSkipReasons = CreateObject("Scripting.Dictionary")
        mSkipReasons.CompareMode = 1
    End If
    If mSkipReasons.Exists(reason) Then
        mSkipReasons(reason) = CLng(mSkipReasons(reason)) + 1
    Else
        mSkipReasons.Add reason, 1
    End If
End Sub

Private Function IsTotalRow(ByVal data As Variant, ByVal rowIndex As Long, ByVal colCount As Long) As Boolean
    Dim c As Long
    Dim k As Long
    Dim normal As String

    EnsureHeadingCaches
    For c = 1 To colCount
        normal = NormHeading(CellString(data(rowIndex, c)))
        If Len(normal) > 0 Then
            For k = LBound(mTotalNorm) To UBound(mTotalNorm)
                If normal = CStr(mTotalNorm(k)) Then
                    IsTotalRow = True
                    Exit Function
                End If
            Next k
        End If
    Next c
End Function

Private Function IsBookkeepingHeading(ByVal normal As String) As Boolean
    Dim k As Long

    EnsureHeadingCaches
    For k = LBound(mBookNorm) To UBound(mBookNorm)
        If normal = CStr(mBookNorm(k)) Then
            IsBookkeepingHeading = True
            Exit Function
        End If
    Next k
End Function

Private Sub EnsureHeadingCaches()
    If Not IsArray(mCodeNorm) Then mCodeNorm = NormalisedAliases(CodeHeadings())
    If Not IsArray(mPayeeNorm) Then mPayeeNorm = NormalisedAliases(PayeeHeadings())
    If Not IsArray(mBookNorm) Then mBookNorm = NormalisedAliases(BookkeepingHeadings())
    If Not IsArray(mTotalNorm) Then mTotalNorm = NormalisedAliases(TotalRowHeadings())
End Sub

Private Function NormalisedAliases(ByVal values As Variant) As Variant
    Dim i As Long
    Dim out() As String

    ReDim out(LBound(values) To UBound(values))
    For i = LBound(values) To UBound(values)
        out(i) = NormHeading(CStr(values(i)))
    Next i
    NormalisedAliases = out
End Function

Private Function CodeHeadings() As Variant
    CodeHeadings = Array("Code", "Account", "Account Code", "A/C", "GL", "GL Code", _
                         ChrW$(&H79D1) & ChrW$(&H76EE), ChrW$(&H7F16) & ChrW$(&H7801))
End Function

Private Function PayeeHeadings() As Variant
    PayeeHeadings = Array("Paid to", "Payee", "Description", "Details", "Particulars", _
                          "Memo", "Narrative", "Other Party", "Name", _
                          ChrW$(&H6536) & ChrW$(&H6B3E) & ChrW$(&H65B9), _
                          ChrW$(&H63CF) & ChrW$(&H8FF0))
End Function

Private Function BookkeepingHeadings() As Variant
    BookkeepingHeadings = Array("Date", "Ref", "Reference", "Amount", "Total", "Totals", _
                                "Bank", "Balance", "GST", "Net", "Gross", "Month", _
                                "Notes", "Comment", "Type", "Tran Type")
End Function

Private Function TotalRowHeadings() As Variant
    TotalRowHeadings = Array("Total", "Subtotal", "Sub-total", "Grand total", _
                             ChrW$(&H5408) & ChrW$(&H8BA1), _
                             ChrW$(&H5C0F) & ChrW$(&H8BA1), _
                             "Balance b/f", "Brought forward")
End Function

Public Function NormHeading(ByVal value As String) As String
    Dim i As Long
    Dim ch As String
    Dim code As Long
    Dim out As String
    Dim folded As String

    value = Trim$(value)
    For i = 1 To Len(value)
        ch = Mid$(value, i, 1)
        code = AscW(ch)
        If code < 0 Then code = code + 65536

        folded = ""
        Select Case code
            Case &H100, &H101: folded = "A"
            Case &H112, &H113: folded = "E"
            Case &H12A, &H12B: folded = "I"
            Case &H14C, &H14D: folded = "O"
            Case &H16A, &H16B: folded = "U"
        End Select

        If Len(folded) > 0 Then
            out = out & folded
        ElseIf (code >= 48 And code <= 57) Or _
               (code >= 65 And code <= 90) Or _
               (code >= 97 And code <= 122) Then
            out = out & UCase$(ch)
        ElseIf code > 127 And IsHeadingLetter(code) Then
            out = out & UCase$(ch)
        End If
    Next i
    NormHeading = out
End Function

Private Function IsHeadingLetter(ByVal code As Long) As Boolean
    Select Case code
        Case &HC0 To &HD6, &HD8 To &HF6, &HF8 To &H2AF
            IsHeadingLetter = True
        Case &H370 To &H37D, &H37F To &H3FF
            IsHeadingLetter = True
        Case &H400 To &H4FF
            IsHeadingLetter = True
        Case &H531 To &H556, &H561 To &H587
            IsHeadingLetter = True
        Case &H900 To &H97F
            IsHeadingLetter = True
        Case &H1E00 To &H1EFF
            IsHeadingLetter = True
        Case &H3041 To &H3096, &H30A1 To &H30FA, &H30FC To &H30FF
            IsHeadingLetter = True
        Case &H3400 To &H4DBF
            IsHeadingLetter = True
        Case &H4E00 To &H9FFF
            IsHeadingLetter = True
        Case &HAC00 To &HD7AF
            IsHeadingLetter = True
        Case &HF900 To &HFAFF
            IsHeadingLetter = True
        Case &H20000 To &H2FA1F
            IsHeadingLetter = True
    End Select
End Function

Private Function CellString(ByVal value As Variant) As String
    If IsEmpty(value) Then Exit Function
    If IsNull(value) Then Exit Function
    If IsError(value) Then Exit Function
    If VarType(value) = vbString Then
        CellString = Trim$(CStr(value))
    ElseIf IsNumeric(value) Then
        If value = Fix(value) Then
            CellString = Format$(value, "0")
        Else
            CellString = Trim$(CStr(value))
        End If
    Else
        CellString = Trim$(CStr(value))
    End If
End Function

Private Function IsNumberCell(ByVal value As Variant) As Boolean
    If IsEmpty(value) Then Exit Function
    If IsNull(value) Then Exit Function
    If IsError(value) Then Exit Function
    If VarType(value) = vbString Then
        If Len(Trim$(CStr(value))) = 0 Then Exit Function
    End If
    IsNumberCell = IsNumeric(value)
End Function

Private Sub AddCandidate(ByVal fileLabel As String, ByVal sheetName As String, ByVal rowNumber As Long, _
                         ByVal layout As String, ByVal payee As String, ByVal heading As String, _
                         ByVal code As String, ByVal status As String, ByVal reason As String)
    If mCandidateCount = 0 Then
        ReDim mCandidates(1 To ARRAY_CHUNK)
    ElseIf mCandidateCount >= UBound(mCandidates) Then
        ReDim Preserve mCandidates(1 To UBound(mCandidates) + ARRAY_CHUNK)
    End If
    mCandidateCount = mCandidateCount + 1
    mCandidates(mCandidateCount).FileName = fileLabel
    mCandidates(mCandidateCount).SheetName = sheetName
    mCandidates(mCandidateCount).RowNumber = rowNumber
    mCandidates(mCandidateCount).Layout = layout
    mCandidates(mCandidateCount).Payee = payee
    mCandidates(mCandidateCount).Heading = heading
    mCandidates(mCandidateCount).Code = code
    mCandidates(mCandidateCount).Status = status
    mCandidates(mCandidateCount).Reason = reason
End Sub

Private Sub AddHistoryRow(ByVal fileLabel As String, ByVal sheetName As String, ByVal rowNumber As Long, _
                          ByVal layout As String, ByVal payee As String, ByVal heading As String, _
                          ByVal code As String, ByVal status As String, ByVal reason As String)
    If mHistoryRowCount = 0 Then
        ReDim mHistoryRows(1 To ARRAY_CHUNK)
    ElseIf mHistoryRowCount >= UBound(mHistoryRows) Then
        ReDim Preserve mHistoryRows(1 To UBound(mHistoryRows) + ARRAY_CHUNK)
    End If
    mHistoryRowCount = mHistoryRowCount + 1
    mHistoryRows(mHistoryRowCount).FileName = fileLabel
    mHistoryRows(mHistoryRowCount).SheetName = sheetName
    mHistoryRows(mHistoryRowCount).RowNumber = rowNumber
    mHistoryRows(mHistoryRowCount).Layout = layout
    mHistoryRows(mHistoryRowCount).Payee = payee
    mHistoryRows(mHistoryRowCount).Heading = heading
    mHistoryRows(mHistoryRowCount).Code = code
    mHistoryRows(mHistoryRowCount).Status = status
    mHistoryRows(mHistoryRowCount).Reason = reason
End Sub

Private Function CandidateHeadingText(ByVal index As Long) As String
    If index < 1 Or index > mCandidateCount Then Exit Function
    CandidateHeadingText = mCandidates(index).Heading
    If Len(CandidateHeadingText) = 0 Then CandidateHeadingText = mCandidates(index).Code
End Function

Private Sub WriteMappingList()
    Dim lo As ListObject
    Dim i As Long
    Dim heading As String
    Dim normal As String
    Dim payee As String
    Dim code As String
    Dim status As String
    Dim key As Variant
    Dim counts As Object
    Dim samples As Object
    Dim sampleCounts As Object
    Dim written As Object

    Set lo = Tbl(T_HEADERMAP)
    If lo Is Nothing Then Exit Sub
    If Not lo.DataBodyRange Is Nothing Then lo.DataBodyRange.Delete

    Set counts = CreateObject("Scripting.Dictionary")
    Set samples = CreateObject("Scripting.Dictionary")
    Set sampleCounts = CreateObject("Scripting.Dictionary")
    Set written = CreateObject("Scripting.Dictionary")
    counts.CompareMode = 1
    samples.CompareMode = 1
    sampleCounts.CompareMode = 1
    written.CompareMode = 1

    For i = 1 To mCandidateCount
        heading = CandidateHeadingText(i)
        normal = NormHeading(heading)
        If Len(normal) > 0 Then
            If Not counts.Exists(normal) Then
                counts.Add normal, 0
                samples.Add normal, ""
                sampleCounts.Add normal, 0
                written.Add normal, heading
            End If
            counts(normal) = CLng(counts(normal)) + 1

            payee = mCandidates(i).Payee
            If CLng(sampleCounts(normal)) < 3 Then
                If InStr(1, "|" & CStr(samples(normal)) & "|", "|" & payee & "|", vbTextCompare) = 0 Then
                    If Len(CStr(samples(normal))) > 0 Then samples(normal) = samples(normal) & "; "
                    samples(normal) = samples(normal) & payee
                    sampleCounts(normal) = CLng(sampleCounts(normal)) + 1
                End If
            End If
        End If
    Next i

    For Each key In counts.Keys
        heading = CStr(written(key))
        status = MappingStatus(heading, code)
        If StrComp(status, "Choose", vbTextCompare) = 0 Then code = ""
        AddMapRow lo, heading, CLng(counts(key)), CStr(samples(key)), code, status
    Next key
End Sub

Private Sub AddMapRow(ByVal lo As ListObject, ByVal heading As String, ByVal rowsUsed As Long, _
                      ByVal samples As String, ByVal code As String, ByVal status As String)
    Dim rowIndex As Long

    lo.ListRows.Add
    rowIndex = lo.ListRows.Count
    SetMapCell lo, rowIndex, "Heading", heading
    SetMapCell lo, rowIndex, "Rows", CStr(rowsUsed)
    SetMapCell lo, rowIndex, "Samples", samples
    SetMapCell lo, rowIndex, "Code", code
    SetMapCell lo, rowIndex, "Status", status
    If StrComp(status, "Choose", vbTextCompare) = 0 Then
        SetMapCell lo, rowIndex, "New Type", "Expense"
        SetMapCell lo, rowIndex, "New GST", "Standard"
    End If
End Sub

Private Sub SetMapCell(ByVal lo As ListObject, ByVal rowIndex As Long, ByVal header As String, _
                       ByVal value As String)
    Dim idx As Long

    idx = ColIdx(lo, header)
    If idx = 0 Then Exit Sub
    If lo.DataBodyRange Is Nothing Then Exit Sub
    With lo.DataBodyRange.Cells(rowIndex, idx)
        If StrComp(header, "Code", vbTextCompare) = 0 Then .NumberFormat = "@"
        .Value = value
    End With
End Sub

Private Function MappingStatus(ByVal heading As String, ByRef code As String) As String
    Dim normal As String

    code = ""
    normal = NormHeading(heading)
    If Len(normal) = 0 Then
        MappingStatus = "Choose"
        Exit Function
    End If

    EnsureHeaderMapLoaded
    If mHeaderMap.Exists(normal) Then
        code = Trim$(CStr(mHeaderMap(normal)))
        If UCase$(code) = "IGNORE" Then
            code = "IGNORE"
            MappingStatus = "Ignored"
            Exit Function
        End If
        If ChartCodeExists(code) Then
            MappingStatus = "Auto (remembered)"
            Exit Function
        End If
        code = ""
    End If

    code = ChartCodeForNormal(normal)
    If Len(code) > 0 Then
        MappingStatus = "Auto (chart)"
    Else
        MappingStatus = "Choose"
    End If
End Function

Private Sub ResolveCandidateRows()
    Dim i As Long
    Dim code As String

    For i = 1 To mCandidateCount
        code = ResolveHeading(CandidateHeadingText(i))
        If UCase$(code) = "IGNORE" Then
            mCandidates(i).Code = ""
            mCandidates(i).Status = "Ignored"
            mCandidates(i).Reason = "heading ignored"
        ElseIf Len(code) > 0 Then
            mCandidates(i).Code = code
            mCandidates(i).Status = "Ready"
            mCandidates(i).Reason = ""
        Else
            mCandidates(i).Code = ""
            mCandidates(i).Status = "Needs mapping"
            mCandidates(i).Reason = "heading not in chart"
        End If
    Next i
End Sub

Private Sub ResolveHistoryRows()
    Dim i As Long
    Dim source As String
    Dim code As String

    For i = 1 To mHistoryRowCount
        If StrComp(mHistoryRows(i).Status, "Ready", vbTextCompare) = 0 Or _
           StrComp(mHistoryRows(i).Status, "Needs mapping", vbTextCompare) = 0 Or _
           StrComp(mHistoryRows(i).Status, "Ignored", vbTextCompare) = 0 Then
            source = mHistoryRows(i).Heading
            If Len(source) = 0 Then source = mHistoryRows(i).Code
            If Len(source) > 0 Then
                code = ResolveHeading(source)
                If UCase$(code) = "IGNORE" Then
                    mHistoryRows(i).Code = ""
                    mHistoryRows(i).Status = "Ignored"
                    mHistoryRows(i).Reason = "heading ignored"
                ElseIf Len(code) > 0 Then
                    mHistoryRows(i).Code = code
                    mHistoryRows(i).Status = "Ready"
                    mHistoryRows(i).Reason = ""
                Else
                    mHistoryRows(i).Code = ""
                    mHistoryRows(i).Status = "Needs mapping"
                    mHistoryRows(i).Reason = "heading not in chart"
                End If
            End If
        End If
    Next i
End Sub

Private Function UnmappedHeadingCount() As Long
    Dim lo As ListObject
    Dim i As Long
    Dim n As Long

    Set lo = Tbl(T_HEADERMAP)
    If lo Is Nothing Then Exit Function
    For i = 1 To DataRows(lo)
        If StrComp(CellText(lo, i, "Status"), "Choose", vbTextCompare) = 0 Then n = n + 1
    Next i
    UnmappedHeadingCount = n
End Function

Private Function HasUnmappedHeadings() As Boolean
    HasUnmappedHeadings = (UnmappedHeadingCount() > 0)
End Function

Public Sub HistorySheetChange(ByVal Target As Range)
    Dim lo As ListObject
    Dim data As Range
    Dim watch As Range
    Dim hit As Range
    Dim idx As Long
    Dim i As Long

    On Error GoTo CleanExit

    Set lo = Tbl(T_HEADERMAP)
    If lo Is Nothing Then Exit Sub
    If lo.DataBodyRange Is Nothing Then Exit Sub

    Set data = lo.DataBodyRange
    idx = ColIdx(lo, "Code")
    If idx > 0 Then Set watch = data.Columns(idx)
    idx = ColIdx(lo, "New Type")
    If idx > 0 Then
        If watch Is Nothing Then
            Set watch = data.Columns(idx)
        Else
            Set watch = Application.Union(watch, data.Columns(idx))
        End If
    End If
    idx = ColIdx(lo, "New GST")
    If idx > 0 Then
        If watch Is Nothing Then
            Set watch = data.Columns(idx)
        Else
            Set watch = Application.Union(watch, data.Columns(idx))
        End If
    End If
    If watch Is Nothing Then Exit Sub

    Set hit = Application.Intersect(Target, watch)
    If hit Is Nothing Then Exit Sub

    Application.EnableEvents = False
    For i = 1 To DataRows(lo)
        If Not Application.Intersect(hit, data.Rows(i)) Is Nothing Then
            ApplyMappingRow i
        End If
    Next i

CleanExit:
    Application.EnableEvents = True
End Sub

Public Sub ApplyMappingRow(ByVal rowIndex As Long)
    Dim lo As ListObject
    Dim heading As String
    Dim token As String
    Dim kind As String
    Dim gst As String
    Dim code As String
    Dim existing As String
    Dim saved As String

    Set lo = Tbl(T_HEADERMAP)
    If lo Is Nothing Then Exit Sub
    If rowIndex < 1 Or rowIndex > DataRows(lo) Then Exit Sub

    heading = CellText(lo, rowIndex, "Heading")
    If Len(heading) = 0 Then Exit Sub
    token = LeadingToken(CellText(lo, rowIndex, "Code"))
    kind = CellText(lo, rowIndex, "New Type")
    gst = CellText(lo, rowIndex, "New GST")
    If Len(kind) = 0 Then kind = "Expense"
    If Len(gst) = 0 Then gst = "Standard"

    If UCase$(token) = NEW_ACCOUNT Then
        existing = ResolveHeading(heading)
        If Len(existing) > 0 And UCase$(existing) <> "IGNORE" Then
            code = existing
        Else
            code = NextChartCode(kind)
            AddChartAccount heading, code, kind, gst
        End If
        SetHeaderMapEntry heading, code
        SetMapCell lo, rowIndex, "Code", code
        SetMapCell lo, rowIndex, "Status", "New account"
        SetMapCell lo, rowIndex, "New Type", kind
        SetMapCell lo, rowIndex, "New GST", gst
    ElseIf UCase$(token) = "IGNORE" Then
        SetHeaderMapEntry heading, "IGNORE"
        SetMapCell lo, rowIndex, "Code", "IGNORE"
        SetMapCell lo, rowIndex, "Status", "Ignored"
    ElseIf Len(token) > 0 Then
        If ChartCodeExists(token) Then
            SetHeaderMapEntry heading, token
            SetMapCell lo, rowIndex, "Code", token
            SetMapCell lo, rowIndex, "Status", "Auto (remembered)"
        Else
            SetMapCell lo, rowIndex, "Status", "Choose"
        End If
    Else
        RemoveHeaderMapEntry heading
        SetMapCell lo, rowIndex, "Code", ""
        SetMapCell lo, rowIndex, "Status", "Choose"
    End If

    saved = SaveHeaderMap()
    ResolveCandidateRows
    ResolveHistoryRows
    WriteHistoryTable
End Sub

Private Function LeadingToken(ByVal value As String) As String
    Dim pos As Long

    value = Trim$(value)
    pos = InStr(1, value, " ", vbBinaryCompare)
    If pos > 0 Then
        LeadingToken = Left$(value, pos - 1)
    Else
        LeadingToken = value
    End If
End Function

Private Sub AddChartAccount(ByVal heading As String, ByVal code As String, _
                            ByVal kind As String, ByVal gst As String)
    ' Add as new account: append a row to tblCOA and resize the table range.
    Dim coa As ListObject
    Dim rowRange As Range
    Dim lastRow As Long

    Set coa = RequireTbl(T_COA)
    lastRow = coa.Range.Rows.Count
    coa.Resize coa.Range.Resize(lastRow + 1, coa.Range.Columns.Count)
    Set rowRange = coa.Range.Rows(lastRow + 1)

    WriteChartCell coa, rowRange, "Code", code
    WriteChartCell coa, rowRange, "Account", heading
    WriteChartCell coa, rowRange, "Type", kind
    WriteChartCell coa, rowRange, "GST Treatment", gst
    WriteChartCell coa, rowRange, "Keywords", ""
    WriteChartCell coa, rowRange, "Active", "Y"
    WriteChartCell coa, rowRange, "Notes", "Added from historical heading"
    WriteChartCell coa, rowRange, "Judgement", ""

    Set mChartMap = Nothing
    Set mChartCodeSet = Nothing
End Sub

Private Sub WriteChartCell(ByVal coa As ListObject, ByVal rowRange As Range, _
                           ByVal header As String, ByVal value As String)
    Dim idx As Long

    idx = ColIdx(coa, header)
    If idx = 0 Then Exit Sub
    With rowRange.Cells(1, idx)
        If StrComp(header, "Code", vbTextCompare) = 0 Then .NumberFormat = "@"
        .Value = value
    End With
End Sub

Private Function NextChartCode(ByVal kind As String) As String
    Dim lo As ListObject
    Dim i As Long
    Dim candidate As Long
    Dim codeValue As Long
    Dim maxKindNumeric As Long
    Dim minCode As Long
    Dim maxCode As Long
    Dim used As Object

    Set lo = RequireTbl(T_COA)
    Set used = CreateObject("Scripting.Dictionary")

    Select Case UCase$(kind)
        Case "INCOME"
            minCode = 200
            maxCode = 299
        Case "EXPENSE"
            minCode = EXPENSE_MIN
            maxCode = EXPENSE_MAX
        Case "ASSET"
            minCode = 1000
            maxCode = 1999
        Case "LIABILITY"
            minCode = 2000
            maxCode = 2999
        Case "EQUITY"
            minCode = 3000
            maxCode = 3999
        Case Else
            minCode = EXPENSE_MIN
            maxCode = EXPENSE_MAX
    End Select

    For i = 1 To DataRows(lo)
        If IsNumeric(CellText(lo, i, "Code")) Then
            codeValue = CLng(Val(CellText(lo, i, "Code")))
            used(codeValue) = True
            If StrComp(CellText(lo, i, "Type"), kind, vbTextCompare) = 0 Then
                If codeValue > maxKindNumeric Then maxKindNumeric = codeValue
            End If
        End If
    Next i

    For candidate = minCode To maxCode Step 10
        If Not used.Exists(candidate) Then
            NextChartCode = CStr(candidate)
            Exit Function
        End If
    Next candidate

    If maxKindNumeric >= minCode Then
        candidate = maxKindNumeric + 10
    Else
        candidate = minCode
    End If
    Do While used.Exists(candidate)
        candidate = candidate + 10
    Loop
    NextChartCode = CStr(candidate)
End Function

Public Function HeaderMapPath() As String
    Dim configured As String
    Dim path As String
    Dim folder As String

    configured = CfgText("Cfg_HeaderMapPath")
    If Len(configured) = 0 Then configured = HEADERMAP_FILE
    configured = Replace(configured, "/", "\")

    If IsAbsolutePathName(configured) Then
        path = configured
    Else
        If Len(ThisWorkbook.Path) = 0 Then Exit Function
        path = ThisWorkbook.Path & "\" & configured
    End If

    folder = ParentFolderName(path)
    If Len(folder) = 0 Then Exit Function
    EnsureFolder folder
    HeaderMapPath = path
End Function

Public Sub LoadHeaderMap()
    Dim path As String
    Dim text As String
    Dim lines() As String
    Dim fields() As String
    Dim i As Long
    Dim heading As String
    Dim code As String
    Dim normal As String

    Set mHeaderMap = CreateObject("Scripting.Dictionary")
    Set mHeaderBy = CreateObject("Scripting.Dictionary")
    Set mHeaderAt = CreateObject("Scripting.Dictionary")
    Set mHeaderHeading = CreateObject("Scripting.Dictionary")
    mHeaderMap.CompareMode = 1
    mHeaderBy.CompareMode = 1
    mHeaderAt.CompareMode = 1
    mHeaderHeading.CompareMode = 1
    mHeaderLoaded = True

    path = HeaderMapPath()
    If Len(path) = 0 Then Exit Sub
    text = ReadAllText(path)
    If Len(text) = 0 Then Exit Sub

    text = Replace(text, vbCrLf, vbLf)
    text = Replace(text, vbCr, vbLf)
    lines = Split(text, vbLf)
    For i = LBound(lines) To UBound(lines)
        If Len(Trim$(lines(i))) > 0 Then
            If Left$(Trim$(lines(i)), 1) <> "#" Then
                fields = ParseCsvLine(lines(i))
                If UBound(fields) >= 1 Then
                    heading = Trim$(fields(0))
                    code = Trim$(fields(1))
                    normal = NormHeading(heading)
                    If Len(normal) > 0 And Len(code) > 0 Then
                        If Not IsHeaderMapHeader(heading, code) Then
                            If Not mHeaderMap.Exists(normal) Then
                                mHeaderMap.Add normal, code
                                mHeaderHeading.Add normal, heading
                                If UBound(fields) >= 2 Then
                                    mHeaderBy.Add normal, fields(2)
                                Else
                                    mHeaderBy.Add normal, ""
                                End If
                                If UBound(fields) >= 3 Then
                                    mHeaderAt.Add normal, fields(3)
                                Else
                                    mHeaderAt.Add normal, ""
                                End If
                            End If
                        End If
                    End If
                End If
            End If
        End If
    Next i
End Sub

Private Function IsHeaderMapHeader(ByVal heading As String, ByVal code As String) As Boolean
    IsHeaderMapHeader = (NormHeading(heading) = "HEADING" And NormHeading(code) = "CODE")
End Function

Private Sub EnsureHeaderMapLoaded()
    If Not mHeaderLoaded Then LoadHeaderMap
End Sub

Public Function SaveHeaderMap() As String
    Dim path As String
    Dim text As String
    Dim key As Variant
    Dim n As Long

    EnsureHeaderMapLoaded
    path = HeaderMapPath()
    If Len(path) = 0 Then
        SaveHeaderMap = "Not saved: save the workbook first, so the header map can sit beside it."
        Exit Function
    End If

    text = CsvLine(Array("Heading", "Code", "Set By", "Set At")) & vbCrLf
    For Each key In mHeaderMap.Keys
        text = text & CsvLine(Array(HeaderMapHeading(CStr(key)), CStr(mHeaderMap(key)), _
                                    HeaderMapBy(CStr(key)), HeaderMapAt(CStr(key)))) & vbCrLf
        n = n + 1
    Next key

    If WriteAllText(path, text) Then
        SaveHeaderMap = "Header map saved: " & n & " heading(s) to " & path
    Else
        SaveHeaderMap = "Not saved: " & path & " is open in another program or locked."
    End If
End Function

Private Function HeaderMapHeading(ByVal key As String) As String
    If mHeaderHeading.Exists(key) Then HeaderMapHeading = CStr(mHeaderHeading(key))
    If Len(HeaderMapHeading) = 0 Then HeaderMapHeading = key
End Function

Private Function HeaderMapBy(ByVal key As String) As String
    If mHeaderBy.Exists(key) Then HeaderMapBy = CStr(mHeaderBy(key))
End Function

Private Function HeaderMapAt(ByVal key As String) As String
    If mHeaderAt.Exists(key) Then HeaderMapAt = CStr(mHeaderAt(key))
End Function

Private Sub SetHeaderMapEntry(ByVal heading As String, ByVal code As String)
    Dim normal As String

    normal = NormHeading(heading)
    If Len(normal) = 0 Then Exit Sub
    EnsureHeaderMapLoaded

    If mHeaderMap.Exists(normal) Then
        mHeaderMap(normal) = code
    Else
        mHeaderMap.Add normal, code
        mHeaderHeading.Add normal, heading
        mHeaderBy.Add normal, ""
        mHeaderAt.Add normal, ""
    End If
    mHeaderBy(normal) = CurrentUser()
    mHeaderAt(normal) = Format$(Now, "yyyy-mm-dd hh:mm")
End Sub

Private Sub RemoveHeaderMapEntry(ByVal heading As String)
    Dim normal As String

    normal = NormHeading(heading)
    If Len(normal) = 0 Then Exit Sub
    EnsureHeaderMapLoaded
    If mHeaderMap.Exists(normal) Then
        mHeaderMap.Remove normal
        If mHeaderHeading.Exists(normal) Then mHeaderHeading.Remove normal
        If mHeaderBy.Exists(normal) Then mHeaderBy.Remove normal
        If mHeaderAt.Exists(normal) Then mHeaderAt.Remove normal
    End If
End Sub

Public Function ResolveHeading(ByVal heading As String) As String
    Dim normal As String
    Dim code As String

    normal = NormHeading(heading)
    If Len(normal) = 0 Then Exit Function

    EnsureHeaderMapLoaded
    If mHeaderMap.Exists(normal) Then
        code = Trim$(CStr(mHeaderMap(normal)))
        If UCase$(code) = "IGNORE" Then
            ResolveHeading = "IGNORE"
            Exit Function
        End If
        If ChartCodeExists(code) Then
            ResolveHeading = code
            Exit Function
        End If
    End If

    ResolveHeading = ChartCodeForNormal(normal)
End Function

Private Sub EnsureChartLookup()
    Dim lo As ListObject
    Dim i As Long
    Dim normal As String
    Dim code As String

    If Not mChartMap Is Nothing Then Exit Sub

    Set mChartMap = CreateObject("Scripting.Dictionary")
    Set mChartCodeSet = CreateObject("Scripting.Dictionary")
    mChartMap.CompareMode = 1
    mChartCodeSet.CompareMode = 1

    Set lo = Tbl(T_COA)
    If lo Is Nothing Then Exit Sub
    For i = 1 To DataRows(lo)
        code = CellText(lo, i, "Code")
        If Len(code) > 0 Then
            If Not mChartCodeSet.Exists(UCase$(code)) Then mChartCodeSet.Add UCase$(code), True

            normal = NormHeading(code)
            If Len(normal) > 0 Then
                If Not mChartMap.Exists(normal) Then mChartMap.Add normal, code
            End If

            normal = NormHeading(CellText(lo, i, "Account"))
            If Len(normal) > 0 Then
                If Not mChartMap.Exists(normal) Then mChartMap.Add normal, code
            End If
        End If
    Next i
End Sub

Private Function ChartCodeForNormal(ByVal normal As String) As String
    If Len(normal) = 0 Then Exit Function
    EnsureChartLookup
    If mChartMap Is Nothing Then Exit Function
    If mChartMap.Exists(normal) Then ChartCodeForNormal = CStr(mChartMap(normal))
End Function

Private Function ChartCodeExists(ByVal code As String) As Boolean
    code = Trim$(code)
    If Len(code) = 0 Then Exit Function
    EnsureChartLookup
    If mChartCodeSet Is Nothing Then Exit Function
    ChartCodeExists = mChartCodeSet.Exists(UCase$(code))
End Function

Private Function IsAbsolutePathName(ByVal path As String) As Boolean
    If Len(path) >= 2 Then
        If Mid$(path, 2, 1) = ":" Then
            IsAbsolutePathName = True
            Exit Function
        End If
    End If
    If Left$(path, 2) = "\\" Then IsAbsolutePathName = True
End Function

Private Function ParentFolderName(ByVal path As String) As String
    Dim i As Long

    For i = Len(path) To 1 Step -1
        If Mid$(path, i, 1) = "\" Then
            ParentFolderName = Left$(path, i - 1)
            Exit Function
        End If
    Next i
End Function

Private Sub EnsureFolder(ByVal folder As String)
    Dim fso As Object
    Dim parent As String

    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso Is Nothing Then
        Err.Clear
        On Error GoTo 0
        Exit Sub
    End If
    If fso.FolderExists(folder) Then
        Err.Clear
        On Error GoTo 0
        Exit Sub
    End If
    parent = fso.GetParentFolderName(folder)
    If Len(parent) > 0 Then
        If Not fso.FolderExists(parent) Then EnsureFolder parent
    End If
    fso.CreateFolder folder
    Err.Clear
    On Error GoTo 0
End Sub

Private Sub WriteHistoryTable()
    Dim lo As ListObject
    Dim i As Long

    Set lo = Tbl(T_HISTORY)
    If lo Is Nothing Then Exit Sub
    If Not lo.DataBodyRange Is Nothing Then lo.DataBodyRange.Delete
    For i = 1 To mHistoryRowCount
        WriteHistoryRow lo, i
    Next i
End Sub

Private Sub WriteHistoryRow(ByVal lo As ListObject, ByVal index As Long)
    Dim rowRange As Range

    Set rowRange = lo.ListRows.Add.Range
    rowRange.Cells(1, RequireCol(lo, "File")).Value = mHistoryRows(index).FileName
    rowRange.Cells(1, RequireCol(lo, "Sheet")).Value = mHistoryRows(index).SheetName
    rowRange.Cells(1, RequireCol(lo, "Row")).Value = mHistoryRows(index).RowNumber
    rowRange.Cells(1, RequireCol(lo, "Layout")).Value = mHistoryRows(index).Layout
    rowRange.Cells(1, RequireCol(lo, "Payee")).Value = mHistoryRows(index).Payee
    rowRange.Cells(1, RequireCol(lo, "Heading")).Value = mHistoryRows(index).Heading
    rowRange.Cells(1, RequireCol(lo, "Code")).NumberFormat = "@"
    rowRange.Cells(1, RequireCol(lo, "Code")).Value = mHistoryRows(index).Code
    rowRange.Cells(1, RequireCol(lo, "Status")).Value = mHistoryRows(index).Status
    rowRange.Cells(1, RequireCol(lo, "Reason")).Value = mHistoryRows(index).Reason
End Sub

Private Function HistorySummary() As String
    Dim msg As String
    Dim skips As String

    msg = "Read " & mFileCount & " file(s): " & mVerticalSheets & " vertical, " & _
          mHorizontalSheets & " horizontal, " & mSkipSheets & " skipped sheet(s)." & vbCrLf & _
          mCandidateCount & " candidate row(s) ready on History."
    skips = HistorySkipSummary()
    If Len(skips) > 0 Then msg = msg & vbCrLf & "Skipped rows: " & skips
    msg = msg & vbCrLf & vbCrLf & _
          "Source files were opened read-only and not saved." & vbCrLf & _
          "Change a Layout on History and press Scan again if needed."
    HistorySummary = msg
End Function

Public Function HistorySkipSummary() As String
    Dim key As Variant
    Dim out As String

    If Not mSkipReasons Is Nothing Then
        For Each key In mSkipReasons.Keys
            If Len(out) > 0 Then out = out & ", "
            out = out & CStr(key) & " (" & mSkipReasons(key) & ")"
        Next key
    End If
    HistorySkipSummary = out
End Function

Public Function HistoryCandidateCount() As Long
    HistoryCandidateCount = mCandidateCount
End Function

Public Function HistoryCandidateFile(ByVal index As Long) As String
    If index >= 1 And index <= mCandidateCount Then HistoryCandidateFile = mCandidates(index).FileName
End Function

Public Function HistoryCandidateSheet(ByVal index As Long) As String
    If index >= 1 And index <= mCandidateCount Then HistoryCandidateSheet = mCandidates(index).SheetName
End Function

Public Function HistoryCandidateRow(ByVal index As Long) As Long
    If index >= 1 And index <= mCandidateCount Then HistoryCandidateRow = mCandidates(index).RowNumber
End Function

Public Function HistoryCandidateLayout(ByVal index As Long) As String
    If index >= 1 And index <= mCandidateCount Then HistoryCandidateLayout = mCandidates(index).Layout
End Function

Public Function HistoryCandidatePayee(ByVal index As Long) As String
    If index >= 1 And index <= mCandidateCount Then HistoryCandidatePayee = mCandidates(index).Payee
End Function

Public Function HistoryCandidateHeading(ByVal index As Long) As String
    If index >= 1 And index <= mCandidateCount Then HistoryCandidateHeading = mCandidates(index).Heading
End Function

Public Function HistoryCandidateCode(ByVal index As Long) As String
    If index >= 1 And index <= mCandidateCount Then HistoryCandidateCode = mCandidates(index).Code
End Function

Public Function HistoryCandidateStatus(ByVal index As Long) As String
    If index >= 1 And index <= mCandidateCount Then HistoryCandidateStatus = mCandidates(index).Status
End Function

Public Function HistoryCandidateReason(ByVal index As Long) As String
    If index >= 1 And index <= mCandidateCount Then HistoryCandidateReason = mCandidates(index).Reason
End Function

Public Function HistoryScannedFileCount() As Long
    HistoryScannedFileCount = mFileCount
End Function

Public Function HistoryScannedFile(ByVal index As Long) As String
    If index >= 1 And index <= mFileCount Then HistoryScannedFile = mFiles(index)
End Function
