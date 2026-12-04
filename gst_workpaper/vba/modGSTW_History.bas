Attribute VB_Name = "modGSTW_History"
Option Explicit

Private Const ARRAY_CHUNK As Long = 256
Private Const MAX_HEADER_ROWS As Long = 30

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

Public Sub GSTW_EatOldWorkpapers()
    RunScan False
End Sub

Public Sub GSTW_HistoryScanAgain()
    RunScan True
End Sub

Public Sub GSTW_HistoryFinish()
    MsgBox "Eat old workpapers is not built yet.", vbInformation, "GST workpaper"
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
    If Not rescan Then ResetFiles
    For i = LBound(files) To UBound(files)
        AddScannedFile files(i)
        Say "Reading " & FileNameOf(files(i)) & " (" & i & " of " & UBound(files) & ")"
        ScanFile files(i)
    Next i
    WriteHistoryTable

    RestoreApp prevScreen, prevEvents, prevAlerts
    stateSaved = False
    SayDone
    summary = HistorySummary()
    ShowSummary "Eat old workpapers", summary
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
                AddCandidate fileLabel, sheetName, actualRow, "Vertical", payee, "", code, "Ready", ""
                AddHistoryRow fileLabel, sheetName, actualRow, "Vertical", payee, "", code, "Ready", ""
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

Private Function NormHeading(ByVal value As String) As String
    Dim i As Long
    Dim ch As String
    Dim code As Long
    Dim out As String

    value = Trim$(value)
    For i = 1 To Len(value)
        ch = Mid$(value, i, 1)
        code = AscW(ch)
        If code < 0 Then code = code + 65536
        If (code >= 48 And code <= 57) Or _
           (code >= 65 And code <= 90) Or _
           (code >= 97 And code <= 122) Then
            out = out & UCase$(ch)
        ElseIf (code >= &H4E00 And code <= &H9FFF) Or _
               (code >= &H3400 And code <= &H4DBF) Or _
               (code >= &HF900 And code <= &HFAFF) Then
            out = out & ch
        End If
    Next i
    NormHeading = out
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
