Attribute VB_Name = "modGSTW_History"
Option Explicit

' Eat old workpapers. Every client already has years of hand-coded GST files;
' this module reads them once and turns the decisions in them into memory.
'
' Rules that keep it honest:
'   - a source file is opened read-only and closed without saving, inside a
'     handler that always closes it, so a crash cannot leave a client file
'     locked or changed;
'   - a heading maps to a chart code only when it equals a tblCOA Code or
'     Account name after NormHeading, or when the header map already holds it.
'     Nothing is guessed by similarity: an unknown heading is asked once;
'   - the answer is written to GST_HeaderMap.csv beside the memory file, so the
'     next file and the next job never ask it again;
'   - a client heading that is not in the chart can become a client account
'     (Add as new account), because the client's old headings are their chart.
'
' Writing the candidates to Memory is the Finish step and is not in this
' module yet; Finish saves the mapping answers and says so plainly.

Private Const DEFAULT_MAP_FILE As String = "GST_HeaderMap.csv"
Private Const MAP_VERSION As String = "GSTW-HEADERMAP-1"
Private Const CODE_IGNORE As String = "IGNORE"
Private Const CODE_NEW As String = "NEW"
Private Const NEW_ACCOUNT_LABEL As String = "NEW - Add as new account"
Private Const NEW_CAPTION As String = NEW_ACCOUNT_LABEL
Private Const HEADERMAP_HEADER As String = "Heading,Code,Set By,Set At"
Private Const EXPENSE_MIN As Long = 300
Private Const EXPENSE_MAX As Long = 499
Private Const HEADER_SCAN_ROWS As Long = 30
Private Const MAX_COLUMNS As Long = 60
' Hidden helper columns the builder lays out (builder.HEADER_MAP_HELPER_COL / _LABEL_COL).
Private Const CHOICE_FIRST_ROW As Long = 2
Private Const CHOICE_CODE_COL As Long = 26     ' Z
Private Const CHOICE_LABEL_COL As Long = 27    ' AA
Private Const CHOICE_NAME As String = "HeaderMapCodeList"
' The reason the accountant's own Skip carries; LayoutOverrides keys on it so
' the choice survives the next scan (R2.6, R10.1).
Private Const ACCOUNTANT_SKIP As String = "skipped by the accountant"
' A History row as buffered: the nine table columns, then the date key the
' copy pass compares (scan-time only, never written to tblHistory, R9).
Private Const ITEM_DATE As Long = 9
Private Const ITEM_HASH As Long = 10
Private currentFileHash As String
Private filePaths As Object
' CRC-32 tables (R11.1, R11.11): built once per Excel session, so the timed
' FileIdentity call is the byte loop only.
Private crcTable256(0 To 255) As Long
Private crcTablePair(0 To 65535) As Long
Private crcTablesReady As Boolean
' R8.6: why a bank statement is left out, and what the accountant sets to read
' it anyway. The reference model carries the same string.
Private Const BANK_STATEMENT_REASON As String = "bank statement columns - set Layout to Vertical to read it"
' R8.7: a payee heading with only bank-side columns next to it.
Private Const PAYEE_ONLY_REASON As String = "only bank-side columns next to the payee - set Layout to Horizontal to read it"

Private headerMap As Object       ' NormHeading -> chart code or IGNORE
' Writing an answer to the mapping list raises Workbook_SheetChange, which
' sends the same edit straight back here. Without this flag that would recurse
' until the stack gave out.
Private inMappingApply As Boolean
' Headings answered on the mapping list since the last scan. Each answer is
' applied at once and leaves the list, so the list itself cannot be counted.
Private answeredThisRun As Long
' A real workpaper has sheets of 10,000 rows. Rows found by a scan are held
' here and written to tblHistory in one block, instead of one ListRows.Add
' (and three COM writes) per row.
Private pendingRows As Collection
Private buffering As Boolean
' NormHeading -> chart code, and the set of chart codes, built once per run
' instead of walking tblCOA for every History row.
Private chartByHeading As Object
Private chartCodes As Object
Private headerText As Object      ' NormHeading -> heading as written
Private mapSetBy As Object
Private mapSetAt As Object
Private mapLoaded As Boolean
Private lastFolder As String
Private filesRead As Long
Private sheetsRead As Long

' --- Entry points --------------------------------------------------------

' The buttons and ThisWorkbook call these names.
Public Sub GSTW_EatOldWorkpapers()
    EatOldWorkpapers
End Sub

Public Sub GSTW_HistoryScanAgain()
    ScanAgain
End Sub

Public Sub GSTW_HistoryFinish()
    FinishHistory
End Sub

' ThisWorkbook sends every History edit here. Only an answer in the mapping
' list matters: applying it writes the header map and re-resolves the rows.
Public Sub HistorySheetChange(ByVal Target As Range)
    Dim mapTable As ListObject
    Dim codeColumn As Long
    Dim hit As Range

    On Error GoTo Fail

    If Target Is Nothing Then Exit Sub
    Set mapTable = Tbl(T_HEADERMAP)
    If mapTable Is Nothing Then Exit Sub
    If mapTable.DataBodyRange Is Nothing Then Exit Sub

    codeColumn = ColIdx(mapTable, "Code")
    If codeColumn = 0 Then Exit Sub

    Set hit = Application.Intersect(Target, mapTable.DataBodyRange.Columns(codeColumn))
    If hit Is Nothing Then Exit Sub

    ApplyMappingList
    Exit Sub

Fail:
    ' A mapping edit must never stop the accountant from typing.
    Err.Clear
End Sub

Public Sub EatOldWorkpapers()
    Dim folder As String

    On Error GoTo Fail

    folder = PickSources()
    If Len(folder) = 0 Then Exit Sub

    lastFolder = folder
    RunScan folder
    Exit Sub

Fail:
    RestoreApp
    ReportError "Eat old workpapers", Err.Description
End Sub

Public Sub ScanAgain()
    On Error GoTo Fail

    If Len(lastFolder) = 0 Then
        EatOldWorkpapers
        Exit Sub
    End If

    RunScan lastFolder
    Exit Sub

Fail:
    RestoreApp
    ReportError "Scan again", Err.Description
End Sub

' Old-template workbooks have no History tables. Give the accountant the plain
' three-part story instead of the technical RequireTbl text, and leave the
' workbook untouched.
Private Sub WarnOldTemplate()
    MsgBox "This workbook was made from an older template, so the History sheet it needs is missing." & vbCrLf & vbCrLf & _
           "Nothing was learned and no file was changed." & vbCrLf & vbCrLf & _
           "Download the current template, open it, then run 0. Eat old workpapers again.", _
           vbExclamation, "GST workpaper"
End Sub

' Finish: answers become memory. Every coded row is written as a payee-level
' rule (blank Amount) with Source = History; the same payee seen twice counts
' its Uses twice, and a second code for one payee stays a second row so the
' next statement asks instead of guessing (R5.3, R5.4). A file a previous
' Finish already learned is skipped, so pressing Finish twice cannot double
' the counts (R5.5). Nothing a person reviewed is deleted or relabelled (R5.6).
Public Sub FinishHistory()
    Dim remaining As Long
    Dim ready As Long
    Dim hand As Long
    Dim imported As Long
    Dim stats As Object
    Dim learned As Long
    Dim merged As Long
    Dim saved As String

    On Error GoTo Fail

    If Tbl(T_HISTORY) Is Nothing Or Tbl(T_HEADERMAP) Is Nothing Then
        AuditLog "ERROR Finish", "old template: History tables missing"
        WarnOldTemplate
        Exit Sub
    End If

    LoadHeaderMap
    ' Counted before applying: the answers typed on the mapping list are the
    ' headings a person had to settle.
    hand = HandMappedCount()
    remaining = ApplyMappingList()
    If remaining > 0 Then
        ShowSummary "Eat old workpapers", UnansweredHeadings() & " heading(s) still need an answer." & vbCrLf & vbCrLf & _
            "On the History sheet pick a chart account, IGNORE, or NEW - Add as new account " & _
            "for each one, then press Finish again."
        Exit Sub
    End If

    ready = CountStatus("Ready")

    ' Merge into what the memory file already holds, never over it.
    EnsureMemoryLoaded True

    Set stats = CreateObject("Scripting.Dictionary")
    learned = LearnHistory(stats, merged, imported)
    saved = SaveMemory()
    SaveHeaderMap
    RefreshChoices
    AuditHistory stats, learned, merged
    AuditLog "History", "Finish: " & learned & " new rule(s), " & merged & " updated, " & _
                         imported & " file(s) already imported, header map " & HeaderMapPath()

    ShowSummary "Eat old workpapers", FinishText(ready, learned, merged, imported, hand, stats, saved)
    ActivateHistory
    Exit Sub

Fail:
    ' The popup gets plain words; the audit row keeps the source that failed
    ' so a reviewer can still trace it.
    If Len(Err.Source) > 0 Then
        ReportError "Finish the old workpapers", Err.Description, _
                    Err.Source & ": " & Err.Description
    Else
        ReportError "Finish the old workpapers", Err.Description
    End If
End Sub

' One pass over the History rows: learn every Ready row, and collect the
' per-file counts the audit row and the summary need.
Private Function LearnHistory(ByVal stats As Object, ByRef merged As Long, _
                              ByRef imported As Long) As Long
    Dim history As ListObject
    Dim i As Long
    Dim fileLabel As String
    Dim stat As Object
    Dim payee As String
    Dim code As String
    Dim outcome As Long
    Dim key As Variant

    Set history = RequireTbl(T_HISTORY)

    For i = 1 To DataRows(history)
        fileLabel = CellText(history, i, "File")
        If Len(fileLabel) > 0 Then
            Set stat = StatFor(stats, fileLabel)
            NoteSheet stat, CellText(history, i, "Sheet"), CellText(history, i, "Layout")

            If CellText(history, i, "Status") = "Ready" Then
                payee = CellText(history, i, "Payee")
                code = CellText(history, i, "Code")
                NoteCode stat, payee, code

                ' Rows of a file the audit row already marks as imported are
                ' re-read, not re-learned: neither the per-file count nor the
                ' memory may move on a second Finish (R5.5).
                If Not CBool(stat("imported")) Then
                    outcome = RememberHistory(payee, code, fileLabel)
                    If outcome = 1 Then
                        LearnHistory = LearnHistory + 1
                    ElseIf outcome = 2 Then
                        merged = merged + 1
                    End If
                    stat("learned") = CLng(stat("learned")) + 1
                End If
            Else
                NoteSkip stat, CellText(history, i, "Reason")
            End If
        End If
    Next i

    For Each key In stats.Keys
        Set stat = stats(CStr(key))
        If CBool(stat("identity")) Then imported = imported + 1
    Next key
End Function

Private Function StatFor(ByVal stats As Object, ByVal fileLabel As String) As Object
    Dim stat As Object
    Dim fullPath As String
    Dim token As String

    If Not stats.Exists(fileLabel) Then
        Set stat = CreateObject("Scripting.Dictionary")
        Set stat("sheets") = CreateObject("Scripting.Dictionary")   ' sheet -> layout
        Set stat("skipped") = CreateObject("Scripting.Dictionary")  ' reason -> count
        Set stat("codes") = CreateObject("Scripting.Dictionary")    ' payee key -> codes
        stat("learned") = 0&
        fullPath = ""
        If Not filePaths Is Nothing Then
            If filePaths.Exists(fileLabel) Then fullPath = CStr(filePaths(fileLabel))
        End If
        stat("path") = fullPath
        token = TokenForFile(fileLabel)
        stat("token") = token
        stat("verdict") = ImportVerdict(fileLabel, token, fullPath)
        ' R11.10: identity, changed and legacy name-only all suppress learning;
        ' a same-name file is a different file and is learned.
        stat("imported") = (stat("verdict") = "identity" Or stat("verdict") = "changed" _
                            Or stat("verdict") = "name-only")
        stat("identity") = (stat("verdict") = "identity")
        Set stats(fileLabel) = stat
    End If
    Set StatFor = stats(fileLabel)
End Function

Private Sub NoteSheet(ByVal stat As Object, ByVal sheetName As String, ByVal layoutText As String)
    Dim sheets As Object

    If Len(sheetName) = 0 Then Exit Sub
    Set sheets = stat("sheets")
    If Not sheets.Exists(sheetName) Then sheets(sheetName) = layoutText
End Sub

Private Sub NoteCode(ByVal stat As Object, ByVal payee As String, ByVal code As String)
    Dim codes As Object
    Dim byCode As Object
    Dim key As String

    key = UCase$(Trim$(MemoSignature(payee)))
    If Len(key) = 0 Or Len(Trim$(code)) = 0 Then Exit Sub

    Set codes = stat("codes")
    If Not codes.Exists(key) Then
        Set byCode = CreateObject("Scripting.Dictionary")
        Set codes(key) = byCode
    End If
    Set byCode = codes(key)
    If Not byCode.Exists(UCase$(Trim$(code))) Then byCode(UCase$(Trim$(code))) = True
End Sub

Private Sub NoteSkip(ByVal stat As Object, ByVal reason As String)
    Dim skipped As Object
    Dim text As String

    text = Trim$(reason)
    If Len(text) = 0 Then text = "skipped"

    Set skipped = stat("skipped")
    If skipped.Exists(text) Then
        skipped(text) = CLng(skipped(text)) + 1
    Else
        skipped(text) = 1&
    End If
End Sub

' A file is learned once. The audit row is the record, so a second Finish on
' the same folder finds it and leaves the counts alone (R5.5).
Private Function HistoryAlreadyImported(ByVal fileLabel As String) As Boolean
    Dim fp As String
    fp = ""
    If Not filePaths Is Nothing Then
        If filePaths.Exists(fileLabel) Then fp = CStr(filePaths(fileLabel))
    End If
    HistoryAlreadyImported = (ImportVerdict(fileLabel, TokenForFile(fileLabel), fp) <> "none")
End Function

Private Function ImportVerdict(ByVal fileLabel As String, ByVal token As String, ByVal fullPath As String) As String
    Dim audit As ListObject
    Dim i As Long
    Dim detail As String
    Dim namePart As String
    Dim rowToken As String
    Dim rowPath As String
    Dim identity As Boolean
    Dim changed As Boolean
    Dim nameOnly As Boolean
    Dim sameName As Boolean

    Set audit = Tbl(T_AUDIT)
    If audit Is Nothing Then
        ImportVerdict = "none"
        Exit Function
    End If

    For i = 1 To DataRows(audit)
        If CellText(audit, i, "Action") = "History file" Then
            detail = CellText(audit, i, "Detail")
            namePart = detail
            If InStr(detail, " | ") > 0 Then namePart = Left$(detail, InStr(detail, " | ") - 1)
            rowToken = ""
            Dim p As Variant
            For Each p In Split(detail, " | ")
                If Left$(CStr(p), 3) = "id=" And Len(CStr(p)) > 3 Then
                    rowToken = CStr(p)
                    Exit For
                End If
            Next p
            rowPath = ParseDetailField(detail, "path")

            ' R11.3: content identity decides first, whatever the name or
            ' folder - a file copied under a new name is already imported.
            If Len(token) > 0 And Len(rowToken) > 0 And rowToken = token Then
                identity = True
            ElseIf StrComp(Trim$(namePart), fileLabel, vbTextCompare) = 0 Then
                ' The name-based branches are decided only after identity.
                If Len(rowToken) > 0 Then
                    If Len(rowPath) > 0 And StrComp(rowPath, fullPath, vbTextCompare) = 0 Then
                        changed = True
                    Else
                        sameName = True
                    End If
                Else
                    nameOnly = True
                End If
            End If
        End If
    Next i

    If identity Then
        ImportVerdict = "identity"
    ElseIf changed Then
        ImportVerdict = "changed"
    ElseIf nameOnly Then
        ImportVerdict = "name-only"
    ElseIf sameName Then
        ImportVerdict = "same-name"
    Else
        ImportVerdict = "none"
    End If
End Function

Private Function ParseDetailField(ByVal detail As String, ByVal field As String) As String
    Dim parts() As String
    Dim p As Variant
    parts = Split(detail, " | ")
    For Each p In parts
        If Left$(CStr(p), Len(field) + 1) = field & "=" Then
            ParseDetailField = Mid$(CStr(p), Len(field) + 2)
            Exit Function
        End If
    Next p
End Function

Private Function TokenForFile(ByVal fileLabel As String) As String
    Dim history As ListObject
    Dim i As Long
    Dim ci As Long
    Set history = Tbl(T_HISTORY)
    If history Is Nothing Then Exit Function
    ci = 0
    Dim c As Long
    For c = 1 To history.ListColumns.Count
        If StrComp(history.ListColumns(c).Name, "File Hash", vbTextCompare) = 0 Then ci = c: Exit For
    Next c
    If ci = 0 Then Exit Function
    For i = 1 To DataRows(history)
        If CellText(history, i, "File") = fileLabel Then
            TokenForFile = CStr(history.DataBodyRange.Cells(i, ci).Value)
            Exit Function
        End If
    Next i
End Function

' R5.7: one audit row per file - name, layout per sheet, rules, conflicts and
' the skip reasons. The file name comes first so the next run can match it.
Private Sub AuditHistory(ByVal stats As Object, ByVal learned As Long, ByVal merged As Long)
    Dim key As Variant
    Dim stat As Object
    Dim token As String
    Dim fullPath As String

    For Each key In stats.Keys
        Set stat = stats(CStr(key))
        ' The row is also the "this file was already imported" marker, so a
        ' second Finish must not write it again.
        If Not CBool(stat("imported")) Then
            token = ""
            fullPath = ""
            If stat.Exists("token") Then token = CStr(stat("token"))
            If stat.Exists("path") Then fullPath = CStr(stat("path"))
            If Len(token) = 0 Then token = TokenForFile(CStr(key))
            AuditLog "History file", CStr(key) & " | " & token & " | path=" & fullPath & " | " & _
                     SheetText(stat) & " | " & CLng(stat("learned")) & " row(s) | " & _
                     ConflictCount(stat) & " conflict(s)" & SkipText(stat)
        End If
    Next key
End Sub

Private Function SheetText(ByVal stat As Object) As String
    Dim sheets As Object
    Dim key As Variant
    Dim out As String

    Set sheets = stat("sheets")
    For Each key In sheets.Keys
        If Len(out) > 0 Then out = out & ", "
        out = out & CStr(key) & " " & CStr(sheets(CStr(key)))
    Next key
    SheetText = out
End Function

' How many payees this file codes two ways: those stay in Review next time.
Private Function ConflictCount(ByVal stat As Object) As Long
    Dim codes As Object
    Dim key As Variant
    Dim byCode As Object

    Set codes = stat("codes")
    For Each key In codes.Keys
        Set byCode = codes(CStr(key))
        If byCode.Count > 1 Then ConflictCount = ConflictCount + 1
    Next key
End Function

Private Function SkipText(ByVal stat As Object) As String
    Dim skipped As Object
    Dim key As Variant
    Dim total As Long
    Dim out As String

    Set skipped = stat("skipped")
    For Each key In skipped.Keys
        total = total + CLng(skipped(CStr(key)))
        If Len(out) > 0 Then out = out & ", "
        out = out & CStr(key) & " " & CLng(skipped(CStr(key)))
    Next key
    If total > 0 Then SkipText = " | skipped " & total & " (" & out & ")"
End Function

' Headings the accountant answered on the mapping list since the last scan.
Private Function HandMappedCount() As Long
    HandMappedCount = answeredThisRun
End Function

' R7.1: one message, every number the accountant needs to judge the run.
Private Function FinishText(ByVal ready As Long, ByVal learned As Long, ByVal merged As Long, _
                            ByVal imported As Long, ByVal hand As Long, ByVal stats As Object, _
                            ByVal saved As String) As String
    Dim key As Variant
    Dim note As Variant
    Dim stat As Object
    Dim sheets As Object
    Dim files As Long
    Dim totalSheets As Long
    Dim vertical As Long
    Dim horizontal As Long
    Dim conflicts As Long
    Dim changedFiles As Long
    Dim sameNameFiles As Long
    Dim nameOnlyFiles As Long
    Dim out As String

    For Each key In stats.Keys
        Set stat = stats(CStr(key))
        files = files + 1
        Set sheets = stat("sheets")
        totalSheets = totalSheets + sheets.Count
        conflicts = conflicts + ConflictCount(stat)
        If CStr(stat("verdict")) = "changed" Then
            changedFiles = changedFiles + 1
        ElseIf CStr(stat("verdict")) = "same-name" Then
            sameNameFiles = sameNameFiles + 1
        ElseIf CStr(stat("verdict")) = "name-only" Then
            nameOnlyFiles = nameOnlyFiles + 1
        End If
        For Each note In sheets.Keys
            If CStr(sheets(CStr(note))) = "Vertical" Then
                vertical = vertical + 1
            ElseIf CStr(sheets(CStr(note))) = "Horizontal" Then
                horizontal = horizontal + 1
            End If
        Next note
    Next key

    out = "Read " & files & " file(s), " & totalSheets & " sheet(s)" & _
          " (" & vertical & " vertical, " & horizontal & " horizontal)." & vbCrLf & _
          "Learned " & learned & " rule(s), " & merged & " already known, from " & ready & " coded row(s)." & vbCrLf
    If conflicts > 0 Then
        out = out & "Conflicts: " & conflicts & " payee(s) coded two ways - they stay in Review on the next statement." & vbCrLf
    Else
        out = out & "No payee is coded two ways in these files." & vbCrLf
    End If
    out = out & "Headings answered on the mapping list: " & hand & vbCrLf
    If imported > 0 Then
        out = out & imported & " file(s) were already imported and were not counted again." & vbCrLf
    End If
    If changedFiles > 0 Then
        out = out & changedFiles & " file(s) changed since they were imported - delete their Audit row to learn them again." & vbCrLf
    End If
    If sameNameFiles > 0 Then
        out = out & sameNameFiles & " file(s) share a name with an earlier import but are different files (their codes were learned)." & vbCrLf
    End If
    If nameOnlyFiles > 0 Then
        out = out & nameOnlyFiles & " file(s) matched by name only - an older import; delete its Audit row to learn it." & vbCrLf
    End If
    out = out & LeftOutText(stats)
    FinishText = out & vbCrLf & "Header map: " & HeaderMapPath() & vbCrLf & "Memory: " & saved
End Function

' R10.2: what the scan left out, read back from the History rows themselves,
' so a Finish after save / close / reopen says the same.
Private Function LeftOutText(ByVal stats As Object) As String
    Dim key As Variant
    Dim reasonKey As Variant
    Dim skipped As Object
    Dim copySheets As Long
    Dim idleSheets As Long
    Dim notTables As Long

    For Each key In stats.Keys
        Set skipped = stats(CStr(key))("skipped")
        For Each reasonKey In skipped.Keys
            ' R9.4 (round 2): a whole copy reads "all N rows already on
            ' <sheet>"; matched by its fixed opening, since N and the sheet
            ' vary. A partial copy starts with the number, so it does not hit.
            If Left$(CStr(reasonKey), 4) = "all " And _
               InStr(1, CStr(reasonKey), " rows already on ", vbBinaryCompare) > 0 Then
                copySheets = copySheets + CLng(skipped(CStr(reasonKey)))
            ElseIf Left$(CStr(reasonKey), 18) = "no learnable rows:" Then
                idleSheets = idleSheets + CLng(skipped(CStr(reasonKey)))
            ElseIf CStr(reasonKey) = "no workpaper table found" _
                    Or CStr(reasonKey) = BANK_STATEMENT_REASON _
                    Or CStr(reasonKey) = PAYEE_ONLY_REASON Then
                ' R10.3: the bank-statement and payee-only reasons are sheets
                ' with no workpaper table too.
                notTables = notTables + CLng(skipped(CStr(reasonKey)))
            End If
        Next reasonKey
    Next key
    If copySheets + idleSheets + notTables = 0 Then Exit Function
    LeftOutText = "Left out: " & copySheets & " copy sheet(s), " & idleSheets & " sheet(s) with nothing to learn, " & _
                  notTables & " sheet(s) with no workpaper table." & vbCrLf
End Function

' --- Scan ----------------------------------------------------------------

Private Sub RunScan(ByVal folder As String)
    Dim paths As Collection
    Dim overrides As Object
    Dim i As Long
    Dim unmapped As Long

    If Tbl(T_HISTORY) Is Nothing Or Tbl(T_HEADERMAP) Is Nothing Then
        WarnOldTemplate
        Exit Sub
    End If

    Set paths = SourceFiles(folder)
    If paths.Count = 0 Then
        ShowSummary "Eat old workpapers", "No .xlsx, .xlsm, .xls or .csv file was found in:" & vbCrLf & folder
        Exit Sub
    End If

    On Error GoTo Fail

    Set overrides = LayoutOverrides()
    BusyBegin
    LoadHeaderMap True
    ResetChartIndex
    answeredThisRun = 0
    ClearTable RequireTbl(T_HEADERMAP)
    ClearTable RequireTbl(T_HISTORY)
    RefreshChoices
    filesRead = 0
    sheetsRead = 0
    Set filePaths = CreateObject("Scripting.Dictionary")

    Set pendingRows = New Collection
    buffering = True
    For i = 1 To paths.Count
        Say "Reading " & FileNameOf(CStr(paths(i))) & " (" & i & " of " & paths.Count & ")"
        ScanFile CStr(paths(i)), overrides
    Next i
    buffering = False
    Trace "flush " & pendingRows.Count & " row(s)"
    Say "Writing " & pendingRows.Count & " row(s) to the History sheet..."
    FlushHistoryRows
    Trace "flushed; building the mapping list"

    ' Built while events are still off: each row written to the mapping list
    ' would otherwise raise Workbook_SheetChange and rebuild the list mid-loop.
    inMappingApply = True
    BuildMappingList
    inMappingApply = False
    RestoreApp
    unmapped = CountStatus("Needs mapping")

    If unmapped = 0 Then
        AuditLog "History", "Read " & filesRead & " file(s), " & sheetsRead & " sheet(s): every heading mapped"
        FinishHistory
        Exit Sub
    End If

    ActivateHistory
    AuditLog "History", "Read " & filesRead & " file(s), " & sheetsRead & " sheet(s): " & _
                         UnansweredHeadings() & " heading(s) need a mapping"
    ShowSummary "Eat old workpapers", "Read " & filesRead & " file(s), " & sheetsRead & " sheet(s)." & vbCrLf & vbCrLf & _
        UnansweredHeadings() & " heading(s) are not in the chart. They are listed on the History sheet - " & _
        "pick a code, add it as a new account, or ignore the column, then press Finish." & vbCrLf & vbCrLf & _
        "No source file was changed."
    Exit Sub

Fail:
    Dim scanFailText As String
    scanFailText = Err.Description
    buffering = False
    Set pendingRows = Nothing
    inMappingApply = False
    RestoreApp
    ReportError "Eat old workpapers", scanFailText
End Sub

Private Function PickSources() As String
    Dim dialog As Object
    Dim picked As Variant

    On Error Resume Next
    Set dialog = Application.FileDialog(4)  ' msoFileDialogFolderPicker
    If Not dialog Is Nothing Then
        dialog.Title = "Choose the folder of old workpapers"
        If dialog.Show = -1 Then
            If dialog.SelectedItems.Count > 0 Then PickSources = CStr(dialog.SelectedItems(1))
        End If
        Exit Function
    End If
    Err.Clear
    On Error GoTo 0

    picked = Application.GetOpenFilename( _
        "Old workpapers (*.xlsx;*.xlsm;*.xls;*.csv),*.xlsx;*.xlsm;*.xls;*.csv", , _
        "Choose an old workpaper")
    If VarType(picked) = vbBoolean Then Exit Function
    PickSources = ParentFolder(CStr(picked))
End Function

Private Function SourceFiles(ByVal folder As String) As Collection
    Dim fso As Object
    Dim directory As Object
    Dim file As Object
    Dim paths As Collection
    Dim extension As String

    Set paths = New Collection

    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso Is Nothing Then
        Err.Clear
        On Error GoTo 0
        Set SourceFiles = paths
        Exit Function
    End If
    If Not fso.FolderExists(folder) Then
        Err.Clear
        On Error GoTo 0
        Set SourceFiles = paths
        Exit Function
    End If
    Set directory = fso.GetFolder(folder)
    Err.Clear
    On Error GoTo 0

    On Error Resume Next
    For Each file In directory.Files
        extension = LCase$(fso.GetExtensionName(file.Name))
        If Left$(file.Name, 2) <> "~$" Then
            If extension = "xlsx" Or extension = "xlsm" Or extension = "xls" Or extension = "csv" Then
                paths.Add file.Path
            End If
        End If
    Next file
    Err.Clear
    On Error GoTo 0

    Set SourceFiles = paths
End Function

Private Sub ScanFile(ByVal path As String, ByVal overrides As Object)
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim label As String
    Dim opened As Boolean
    Dim message As String
    Dim previousSecurity As Long
    Dim fileStart As Long

    label = FileNameOf(path)
    currentFileHash = FileIdentity(path)
    If filePaths Is Nothing Then Set filePaths = CreateObject("Scripting.Dictionary")
    If Not filePaths.Exists(label) Then filePaths(label) = path

    ' A file already open in Excel (often this workbook itself, saved in the
    ' same folder) would be handed back by Workbooks.Open and then closed
    ' without saving, losing the user's edits. Leave it alone.
    If IsOpenWorkbook(path) Then
        WriteHistoryRow label, "", 0, "Skip", "", "", "", "Skipped", "open in Excel - close it and scan again"
        Exit Sub
    End If

    On Error GoTo Failed
    ' An old workpaper is usually an .xlsm with its own Workbook_Open and
    ' sheet events. Reading it must never run them: they can show a hidden
    ' dialog or loop, and the scan would wait for ever.
    previousSecurity = Application.AutomationSecurity
    Application.AutomationSecurity = 3  ' msoAutomationSecurityForceDisable
    Trace "open " & label
    Set wb = Workbooks.Open(Filename:=path, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False, _
                            Notify:=False, Password:="")
    Application.AutomationSecurity = previousSecurity
    opened = True
    filesRead = filesRead + 1

    fileStart = PendingCount() + 1
    For Each ws In wb.Worksheets
        Trace "sheet " & label & " / " & ws.Name
        ScanSheet ws, label, overrides
        Trace "done  " & label & " / " & ws.Name & " (" & PendingCount() & " rows buffered)"
    Next ws
    ' R9: the same transactions pasted to another tab are not new evidence.
    DropCopies fileStart

    wb.Close SaveChanges:=False
    opened = False
    Exit Sub

Failed:
    message = Err.Description
    On Error Resume Next
    Application.AutomationSecurity = previousSecurity
    Trace "failed " & label & ": " & message
    If opened Then wb.Close SaveChanges:=False
    WriteHistoryRow label, "", 0, "Skip", "", "", "", "Skipped", "could not read: " & message
    Err.Clear
    On Error GoTo 0
End Sub

Private Function IsOpenWorkbook(ByVal path As String) As Boolean
    Dim wb As Workbook
    For Each wb In Application.Workbooks
        If StrComp(wb.FullName, path, vbTextCompare) = 0 Then
            IsOpenWorkbook = True
            Exit Function
        End If
    Next wb
End Function

' UsedRange keeps every row that was ever formatted; a sheet formatted down to
' row 5000 would otherwise produce thousands of "payee is blank" rows. Walk
' back to the last row that holds a value.
Private Function LastValueRow(ByVal ws As Worksheet, ByVal lastRow As Long, ByVal lastCol As Long) As Long
    Dim found As Range
    On Error Resume Next
    Set found = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol)).Find( _
        What:="*", LookIn:=xlValues, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    On Error GoTo 0
    If found Is Nothing Then Exit Function
    LastValueRow = found.Row
End Function

Private Sub ScanSheet(ByVal ws As Worksheet, ByVal fileLabel As String, ByVal overrides As Object)
    Dim lastRow As Long
    Dim lastCol As Long
    Dim headerRow As Long
    Dim layoutText As String
    Dim forced As String
    Dim sheetStart As Long

    lastRow = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    lastCol = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    If lastCol > MAX_COLUMNS Then lastCol = MAX_COLUMNS
    If lastRow >= 2 And lastCol >= 1 Then lastRow = LastValueRow(ws, lastRow, lastCol)
    If lastRow < 2 Or lastCol < 2 Then
        WriteHistoryRow fileLabel, ws.Name, 0, "Skip", "", "", "", "Skipped", "no workpaper table found"
        Exit Sub
    End If

    ' R2.6 / R10.1: the accountant may overrule the detected layout and scan again.
    forced = UCase$(OverrideFor(overrides, fileLabel, ws.Name))
    ' R10.2 (round 2d): the accountant's Skip is written before anything else,
    ' whatever the sheet holds - a skip on a sheet whose detection fails must
    ' come back as `skipped by the accountant`, not as a scan reason, or the
    ' skip would evaporate on the next scan.
    If forced = "SKIP" Then
        WriteHistoryRow fileLabel, ws.Name, 0, "Skip", "", "", "", "Skipped", ACCOUNTANT_SKIP
        Exit Sub
    End If

    Trace "  rows " & lastRow & " cols " & lastCol & ": detecting layout"
    layoutText = DetectLayout(ws, 1, lastRow, lastCol, headerRow)
    Trace "  layout " & layoutText & ", header row " & headerRow
    ' R8.6: the header row belongs to a bank statement. A forced layout reads
    ' it as today; otherwise one Row-0 line names the override.
    If headerRow > 0 And Len(forced) = 0 Then
        If IsBankStatementRow(ws, headerRow, lastCol) Then
            WriteHistoryRow fileLabel, ws.Name, 0, "Skip", "", "", "", "Skipped", BANK_STATEMENT_REASON
            Exit Sub
        End If
    End If
    If headerRow = 0 And (forced = "VERTICAL" Or forced = "HORIZONTAL") Then
        headerRow = FirstPayeeRow(ws, 1, lastRow, lastCol)
        If headerRow = 0 Then
            WriteHistoryRow fileLabel, ws.Name, 0, "Skip", "", "", "", "Skipped", _
                             "no payee heading in the first 30 rows - Layout cannot be forced"
            Exit Sub
        End If
    End If
    If headerRow = 0 Then
        ' Reaching this branch, forced is "": a forced V/H either read above
        ' or already exited saying it cannot be forced; a forced Skip has
        ' already been written above.
        Dim payeeRow As Long
        payeeRow = FirstPayeeRow(ws, 1, lastRow, lastCol)
        ' R8.7 (round 2b): the payee heading must have a bookkeeping heading
        ' beside it - a bank-side paste, not a title-row sheet like "Name:".
        If payeeRow > 0 And RowHasBookkeepingHeading(ws, payeeRow, lastCol) Then
            WriteHistoryRow fileLabel, ws.Name, 0, "Skip", "", "", "", "Skipped", PAYEE_ONLY_REASON
        Else
            WriteHistoryRow fileLabel, ws.Name, 0, "Skip", "", "", "", "Skipped", "no workpaper table found"
        End If
        Exit Sub
    End If

    If forced = "VERTICAL" Then
        layoutText = "Vertical"
    ElseIf forced = "HORIZONTAL" Then
        layoutText = "Horizontal"
    End If

    sheetsRead = sheetsRead + 1
    sheetStart = PendingCount() + 1

    If layoutText = "Vertical" Then
        ReadVertical ws, fileLabel, headerRow, lastRow, lastCol
    Else
        ' R10.1 (round 2b): under a forced Horizontal the bank-side words
        ' count as account columns, so the override can read the sheet.
        ReadHorizontal ws, fileLabel, headerRow, lastRow, lastCol, _
                       (forced = "HORIZONTAL")
    End If

    ' R8.4: a forced layout shows every row; otherwise a sheet that teaches
    ' nothing costs one History row.
    If forced <> "VERTICAL" And forced <> "HORIZONTAL" Then
        CollapseIfNothingToLearn fileLabel, ws.Name, sheetStart
    End If
End Sub

' The first row in the first 30 that looks like a header row. A code column
' means vertical; a payee column plus two numeric columns below means
' horizontal. Never a guess: no header, no rows.
Private Function DetectLayout(ByVal ws As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, _
                              ByVal lastCol As Long, ByRef headerRow As Long) As String
    Dim bottom As Long
    Dim r As Long
    Dim c As Long
    Dim codeCol As Long
    Dim payeeCol As Long

    bottom = firstRow + HEADER_SCAN_ROWS - 1
    If bottom > lastRow Then bottom = lastRow

    For r = firstRow To bottom
        codeCol = 0
        payeeCol = 0
        For c = 1 To lastCol
            If codeCol = 0 Then
                If IsCodeHeading(SafeText(ws.Cells(r, c).Value)) Then codeCol = c
            End If
            If payeeCol = 0 Then
                If IsPayeeHeading(SafeText(ws.Cells(r, c).Value)) Then payeeCol = c
            End If
        Next c

        If codeCol > 0 Then
            headerRow = r
            DetectLayout = "Vertical"
            Exit Function
        End If

        If payeeCol > 0 Then
            If NumericColumnsBelow(ws, r, payeeCol, lastRow, lastCol) >= 2 Then
                headerRow = r
                DetectLayout = "Horizontal"
                Exit Function
            End If
        End If
    Next r

    headerRow = 0
End Function

Private Function NumericColumnsBelow(ByVal ws As Worksheet, ByVal headerRow As Long, ByVal payeeCol As Long, _
                                     ByVal lastRow As Long, ByVal lastCol As Long) As Long
    Dim bottom As Long
    Dim c As Long
    Dim r As Long

    bottom = headerRow + 25
    If bottom > lastRow Then bottom = lastRow

    ' R8.3: only a named, non-bookkeeping column can be an account column.
    For c = 1 To lastCol
        If c <> payeeCol And IsAccountHeading(SafeText(ws.Cells(headerRow, c).Value)) Then
            For r = headerRow + 1 To bottom
                If IsNumberValue(ws.Cells(r, c).Value) Then
                    NumericColumnsBelow = NumericColumnsBelow + 1
                    Exit For
                End If
            Next r
        End If
    Next c
End Function

Private Sub ReadVertical(ByVal ws As Worksheet, ByVal fileLabel As String, ByVal headerRow As Long, _
                         ByVal lastRow As Long, ByVal lastCol As Long)
    Dim block As Variant
    Dim codeCol As Long
    Dim payeeCol As Long
    Dim r As Long
    Dim blockRow As Long
    Dim payee As String
    Dim codeValue As String
    Dim blankRows As Long
    Dim dateCol As Long

    FindColumn ws, headerRow, lastCol, "code", codeCol
    FindColumn ws, headerRow, lastCol, "payee", payeeCol
    FindColumn ws, headerRow, lastCol, "date", dateCol

    If codeCol = 0 Or payeeCol = 0 Then
        WriteHistoryRow fileLabel, ws.Name, headerRow, "Vertical", "", "", "", "Skipped", _
                         "no payee or code column"
        Exit Sub
    End If

    block = ReadBlock(ws, headerRow + 1, lastRow, lastCol)

    For r = headerRow + 1 To lastRow
        blockRow = r - headerRow
        payee = BlockText(block, blockRow, payeeCol)

        If Len(payee) = 0 Then
            blankRows = blankRows + 1
        ElseIf IsTotalRow(block, blockRow, lastCol) Then
            SkipRow fileLabel, ws.Name, r, "Vertical", "total row"
        Else
            codeValue = BlockText(block, blockRow, codeCol)
            If Len(codeValue) = 0 Then
                SkipRow fileLabel, ws.Name, r, "Vertical", "code is blank"
            Else
                WriteResolved fileLabel, ws.Name, r, "Vertical", payee, codeValue, _
                              RowDateKey(block, blockRow, dateCol)
            End If
        End If
    Next r
    NoteBlankRows fileLabel, ws.Name, headerRow, "Vertical", blankRows
End Sub

' Formula-filled sheets carry thousands of rows with no payee. They are
' counted, not listed: one History row says how many (R3.5).
Private Sub NoteBlankRows(ByVal fileLabel As String, ByVal sheetName As String, ByVal headerRow As Long, _
                          ByVal layoutText As String, ByVal count As Long)
    If count = 0 Then Exit Sub
    SkipRow fileLabel, sheetName, headerRow, layoutText, BlankPayeeReason(count)
End Sub

Private Function BlankPayeeReason(ByVal count As Long) As String
    BlankPayeeReason = count & " row(s) with a blank payee"
End Function

Private Sub ReadHorizontal(ByVal ws As Worksheet, ByVal fileLabel As String, ByVal headerRow As Long, _
                           ByVal lastRow As Long, ByVal lastCol As Long, _
                           Optional ByVal bankSideAreAccounts As Boolean = False)
    Dim block As Variant
    Dim payeeCol As Long
    Dim r As Long
    Dim blockRow As Long
    Dim c As Long
    Dim payee As String
    Dim headings() As String
    Dim chosen As String
    Dim numericCount As Long
    Dim textCount As Long
    Dim blankRows As Long
    Dim dateCol As Long

    FindColumn ws, headerRow, lastCol, "payee", payeeCol
    FindColumn ws, headerRow, lastCol, "date", dateCol
    If payeeCol = 0 Then
        WriteHistoryRow fileLabel, ws.Name, headerRow, "Horizontal", "", "", "", "Skipped", _
                         "no payee column"
        Exit Sub
    End If

    ' Read the heading row once: every data row tests the same words.
    ReDim headings(1 To lastCol)
    For c = 1 To lastCol
        headings(c) = SafeText(ws.Cells(headerRow, c).Value)
    Next c

    block = ReadBlock(ws, headerRow + 1, lastRow, lastCol)

    For r = headerRow + 1 To lastRow
        blockRow = r - headerRow
        payee = BlockText(block, blockRow, payeeCol)

        If Len(payee) = 0 Then
            blankRows = blankRows + 1
        ElseIf IsTotalRow(block, blockRow, lastCol) Then
            SkipRow fileLabel, ws.Name, r, "Horizontal", "total row"
        Else
            numericCount = 0
            textCount = 0
            chosen = ""

            For c = 1 To lastCol
                If c <> payeeCol Then
                    If IsAccountHeading(headings(c), bankSideAreAccounts) Then
                        If IsNumberValue(BlockValue(block, blockRow, c)) Then
                            numericCount = numericCount + 1
                            chosen = headings(c)
                        ElseIf Len(BlockText(block, blockRow, c)) > 0 Then
                            textCount = textCount + 1
                        End If
                    End If
                End If
            Next c

            If numericCount = 0 Then
                If textCount > 0 Then
                    SkipRow fileLabel, ws.Name, r, "Horizontal", "amount is text"
                Else
                    SkipRow fileLabel, ws.Name, r, "Horizontal", "no amount in an account column"
                End If
            ElseIf numericCount > 1 Then
                WriteHistoryRow fileLabel, ws.Name, r, "Horizontal", payee, "", "", "Split row", _
                                 "numbers in 2 or more account columns"
            Else
                WriteResolved fileLabel, ws.Name, r, "Horizontal", payee, chosen, _
                              RowDateKey(block, blockRow, dateCol)
            End If
        End If
    Next r
    NoteBlankRows fileLabel, ws.Name, headerRow, "Horizontal", blankRows
End Sub

' --- Sheets that teach nothing, and copies (R8.4, R9) ----------------------

' The first row in the first 30 with a payee heading: where a forced layout
' reads from when detection found no table (R10.1).
Private Function FirstPayeeRow(ByVal ws As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, _
                               ByVal lastCol As Long) As Long
    Dim bottom As Long
    Dim r As Long
    Dim c As Long

    bottom = firstRow + HEADER_SCAN_ROWS - 1
    If bottom > lastRow Then bottom = lastRow
    For r = firstRow To bottom
        For c = 1 To lastCol
            If IsPayeeHeading(SafeText(ws.Cells(r, c).Value)) Then
                FirstPayeeRow = r
                Exit Function
            End If
        Next c
    Next r
End Function

' R8.7 (round 2b): does this row hold at least one bookkeeping heading (the
' full R2.5 + R8.1 list) in another column? Distinguishes a bank-side paste
' (Particulars next to PAID) from a title-row sheet (Name: + a name).
' Mirrors row_has_bookkeeping_heading.
Private Function RowHasBookkeepingHeading(ByVal ws As Worksheet, ByVal row As Long, _
                                          ByVal lastCol As Long) As Boolean
    Dim c As Long

    For c = 1 To lastCol
        If IsBookkeepingHeading(SafeText(ws.Cells(row, c).Value)) Then
            RowHasBookkeepingHeading = True
            Exit Function
        End If
    Next c
End Function

' R8.6: a header row is a bank statement when it holds all of PARTICULARS,
' CODE and REFERENCE (the NZ bank export columns) - even when it also has a
' code or payee heading. BALANCE alone does not decide (round 2b): a cashbook
' keeps a running balance. Mirrors is_bank_statement_row.
Private Function IsBankStatementRow(ByVal ws As Worksheet, ByVal headerRow As Long, _
                                    ByVal lastCol As Long) As Boolean
    Dim c As Long
    Dim norm As String
    Dim particulars As Boolean
    Dim code As Boolean
    Dim reference As Boolean

    For c = 1 To lastCol
        norm = NormHeading(SafeText(ws.Cells(headerRow, c).Value))
        Select Case norm
            Case "PARTICULARS"
                particulars = True
            Case "CODE"
                code = True
            Case "REFERENCE"
                reference = True
        End Select
    Next c
    IsBankStatementRow = (particulars And code And reference)
End Function

' Value2 gives a date as its serial day; text dates compare as normalised text.
Private Function DateKey(ByVal value As Variant) As String
    On Error Resume Next
    If IsNumberValue(value) Then
        DateKey = CStr(Int(CDbl(value)))
    ElseIf VarType(value) = vbDate Then
        DateKey = CStr(Int(CDbl(value)))
    Else
        DateKey = NormHeading(Trim$(CStr(value & "")))
    End If
    On Error GoTo 0
End Function

Private Function RowDateKey(ByRef block As Variant, ByVal blockRow As Long, ByVal dateCol As Long) As String
    If dateCol = 0 Then Exit Function
    RowDateKey = DateKey(BlockValue(block, blockRow, dateCol))
End Function

Private Function IsCandidateItem(ByVal item As Variant) As Boolean
    Select Case CStr(item(7))
        Case "Ready", "Needs mapping", "Ignored"
            IsCandidateItem = True
    End Select
End Function

' R8.4: a sheet with no Ready / Needs mapping / Ignored row is one Row-0 line
' that says what it held, instead of every split and skipped row.
Private Sub CollapseIfNothingToLearn(ByVal fileLabel As String, ByVal sheetName As String, _
                                     ByVal firstIndex As Long)
    Dim i As Long
    Dim splits As Long
    Dim total As Long

    total = PendingCount() - firstIndex + 1
    If total <= 1 Then Exit Sub
    For i = firstIndex To pendingRows.Count
        If IsCandidateItem(pendingRows(i)) Then Exit Sub
        If CStr(pendingRows(i)(7)) = "Split row" Then splits = splits + 1
    Next i
    For i = pendingRows.Count To firstIndex Step -1
        pendingRows.Remove i
    Next i
    WriteHistoryRow fileLabel, sheetName, 0, "Skip", "", "", "", "Skipped", _
                    "no learnable rows: " & splits & " split, " & (total - splits) & " skipped"
End Sub

' What a copy repeats whatever its layout: the payee and the code (or the
' heading while it has none).
Private Function CopyBase(ByVal item As Variant) As String
    If Len(CStr(item(6))) > 0 Then
        CopyBase = NormHeading(CStr(item(4))) & "|" & CStr(item(6))
    Else
        CopyBase = NormHeading(CStr(item(4))) & "|" & NormHeading(CStr(item(5)))
    End If
End Function

Private Sub Bump(ByVal counts As Object, ByVal key As String)
    If counts.Exists(key) Then
        counts(key) = CLng(counts(key)) + 1
    Else
        counts(key) = 1&
    End If
End Sub

Private Function CountOf(ByVal counts As Object, ByVal key As String) As Long
    If counts.Exists(key) Then CountOf = CLng(counts(key))
End Function

' R9: per file, a candidate row already on a higher-ranked sheet is a copy -
' written nowhere, learned never. Sheets rank by candidate count, then tab
' order. A row is the n-th occurrence of its identity on its sheet; it is a
' copy of sheet A when A holds at least n of it. The identity is payee + code
' or heading, plus the date when both sheets have one. Mirrors drop_copies.
Private Sub DropCopies(ByVal firstIndex As Long)
    Dim n As Long
    Dim items() As Variant
    Dim isCopy() As Boolean
    Dim sheetIx() As Long
    Dim sheetOf As Object
    Dim sheetCount As Long
    Dim cand() As Long
    Dim dated() As Boolean
    Dim tallyU() As Object
    Dim tallyD() As Object
    Dim rank() As Long
    Dim reason() As String
    Dim full() As Boolean
    Dim layoutOf() As String
    Dim i As Long
    Dim j As Long
    Dim r As Long
    Dim q As Long
    Dim s As Long
    Dim o As Long
    Dim tmp As Long
    Dim base As String
    Dim dkey As String
    Dim seenU As Object
    Dim seenD As Object
    Dim bySource As Object
    Dim copies As Long
    Dim hit As Boolean
    Dim srcName As Variant
    Dim best As String
    Dim sheetNames() As String
    Dim emitted() As Boolean

    n = PendingCount() - firstIndex + 1
    If n < 2 Then Exit Sub

    ReDim items(1 To n)
    ReDim isCopy(1 To n)
    ReDim sheetIx(1 To n)
    Set sheetOf = CreateObject("Scripting.Dictionary")
    For i = 1 To n
        items(i) = pendingRows(firstIndex + i - 1)
        If Not sheetOf.Exists(CStr(items(i)(1))) Then sheetOf(CStr(items(i)(1))) = sheetOf.Count + 1
        sheetIx(i) = CLng(sheetOf(CStr(items(i)(1))))
    Next i
    sheetCount = sheetOf.Count
    If sheetCount < 2 Then Exit Sub

    ReDim cand(1 To sheetCount)
    ReDim dated(1 To sheetCount)
    ReDim tallyU(1 To sheetCount)
    ReDim tallyD(1 To sheetCount)
    ReDim reason(1 To sheetCount)
    ReDim full(1 To sheetCount)
    ReDim layoutOf(1 To sheetCount)
    ReDim sheetNames(1 To sheetCount)
    ReDim emitted(1 To sheetCount)
    For s = 1 To sheetCount
        Set tallyU(s) = CreateObject("Scripting.Dictionary")
        Set tallyD(s) = CreateObject("Scripting.Dictionary")
    Next s
    For i = 1 To n
        s = sheetIx(i)
        sheetNames(s) = CStr(items(i)(1))
        If IsCandidateItem(items(i)) Then
            cand(s) = cand(s) + 1
            layoutOf(s) = CStr(items(i)(3))
            If Len(CStr(items(i)(ITEM_DATE))) > 0 Then dated(s) = True
            Bump tallyU(s), CopyBase(items(i))
            Bump tallyD(s), CopyBase(items(i)) & "|" & CStr(items(i)(ITEM_DATE))
        End If
    Next i

    ' Rank: most candidates first, tab order breaks ties.
    ReDim rank(1 To sheetCount)
    For s = 1 To sheetCount
        rank(s) = s
    Next s
    For r = 1 To sheetCount - 1
        For q = r + 1 To sheetCount
            If cand(rank(q)) > cand(rank(r)) Or _
               (cand(rank(q)) = cand(rank(r)) And rank(q) < rank(r)) Then
                tmp = rank(r)
                rank(r) = rank(q)
                rank(q) = tmp
            End If
        Next q
    Next r

    For r = 2 To sheetCount
        s = rank(r)
        If cand(s) > 0 Then
            Set seenU = CreateObject("Scripting.Dictionary")
            Set seenD = CreateObject("Scripting.Dictionary")
            Set bySource = CreateObject("Scripting.Dictionary")
            copies = 0
            For i = 1 To n
                If sheetIx(i) = s Then
                    If IsCandidateItem(items(i)) Then
                        base = CopyBase(items(i))
                        Bump seenU, base
                        dkey = base & "|" & CStr(items(i)(ITEM_DATE))
                        If dated(s) Then Bump seenD, dkey
                        For q = 1 To r - 1
                            o = rank(q)
                            If dated(s) And dated(o) Then
                                hit = (CountOf(tallyD(o), dkey) >= CountOf(seenD, dkey))
                            Else
                                hit = (CountOf(tallyU(o), base) >= CountOf(seenU, base))
                            End If
                            If hit Then
                                isCopy(i) = True
                                Bump bySource, sheetNames(o)
                                copies = copies + 1
                                Exit For
                            End If
                        Next q
                    End If
                End If
            Next i
            If copies > 0 Then
                best = ""
                For Each srcName In bySource.Keys
                    If Len(best) = 0 Then
                        best = CStr(srcName)
                    ElseIf CLng(bySource(CStr(srcName))) > CLng(bySource(best)) Then
                        best = CStr(srcName)
                    End If
                Next srcName
                If copies = cand(s) Then
                    ' R9.4 (round 2): the ranked sheet may be the later paste,
                    ' so the line says where the rows are, not which tab is
                    ' the original.
                    full(s) = True
                    reason(s) = "all " & copies & " rows already on " & best
                Else
                    reason(s) = copies & " row(s) already on " & best
                End If
            End If
        End If
    Next r

    ' Rebuild this file's buffered rows: a whole copy is one Row-0 line, a
    ' partial copy keeps its own rows plus one Row-0 note at the end.
    For i = pendingRows.Count To firstIndex Step -1
        pendingRows.Remove i
    Next i
    For i = 1 To n
        s = sheetIx(i)
        If full(s) Then
            If Not emitted(s) Then
                pendingRows.Add Array(CStr(items(i)(0)), sheetNames(s), 0, "Skip", "", "", "", _
                                      "Skipped", reason(s), "", currentFileHash)
                emitted(s) = True
            End If
        Else
            If Not isCopy(i) Then pendingRows.Add items(i)
            If Len(reason(s)) > 0 Then
                If i = n Then
                    hit = True
                Else
                    hit = (sheetIx(i + 1) <> s)
                End If
                If hit Then
                    pendingRows.Add Array(CStr(items(i)(0)), sheetNames(s), 0, layoutOf(s), "", "", "", _
                                          "Skipped", reason(s), "", currentFileHash)
                End If
            End If
        End If
    Next i
End Sub

' --- Heading resolution --------------------------------------------------

' The only comparison used for headings, chart names and the header map: upper
' case, letters, digits and CJK only.
Public Function NormHeading(ByVal text As String) As String
    Dim i As Long
    Dim code As Long
    Dim out As String

    text = UCase$(Trim$(text))
    For i = 1 To Len(text)
        code = AscW(Mid$(text, i, 1))
        If code < 0 Then code = code + 65536
        If IsHeadingChar(code) Then out = out & Mid$(text, i, 1)
    Next i

    NormHeading = out
End Function

Private Function IsHeadingChar(ByVal code As Long) As Boolean
    If code >= 48 And code <= 57 Then        ' 0-9
        IsHeadingChar = True
    ElseIf code >= 65 And code <= 90 Then    ' A-Z
        IsHeadingChar = True
    ElseIf code >= 192 And code <= 591 Then  ' Latin extended, macrons
        IsHeadingChar = True
    ElseIf code >= 880 And code <= 1279 Then ' Greek, Cyrillic
        IsHeadingChar = True
    ElseIf code >= 12352 And code <= 12543 Then  ' Hiragana, Katakana
        IsHeadingChar = True
    ElseIf code >= 13312 And code <= 19903 Then  ' CJK ext A
        IsHeadingChar = True
    ElseIf code >= 19968 And code <= 40959 Then  ' CJK
        IsHeadingChar = True
    ElseIf code >= 44032 And code <= 55203 Then  ' Hangul
        IsHeadingChar = True
    ElseIf code >= 65296 And code <= 65305 Then  ' full width digits
        IsHeadingChar = True
    ElseIf code >= 65313 And code <= 65338 Then  ' full width A-Z
        IsHeadingChar = True
    End If
End Function

' A chart code, IGNORE, or "" when nothing proves an answer. Never a guess:
' only an exact norm match against a tblCOA Code or Account name, or an entry
' the accountant saved in the header map.
Public Function ResolveHeading(ByVal heading As String) As String
    Dim norm As String

    norm = NormHeading(heading)
    If Len(norm) = 0 Then Exit Function

    EnsureChartIndex
    If chartByHeading.Exists(norm) Then
        ResolveHeading = CStr(chartByHeading(norm))
        Exit Function
    End If

    If headerMap Is Nothing Then Exit Function
    If Not headerMap.Exists(norm) Then Exit Function
    ' The header map is shared across a client's jobs. A remembered code this
    ' chart does not have is asked again instead of being used blind.
    If CStr(headerMap(norm)) <> CODE_IGNORE Then
        If Not chartCodes.Exists(CStr(headerMap(norm))) Then Exit Function
    End If
    ResolveHeading = CStr(headerMap(norm))
End Function

Private Function ChartHasCode(ByVal code As String) As Boolean
    EnsureChartIndex
    ChartHasCode = chartCodes.Exists(Trim$(code))
End Function

Private Sub ResetChartIndex()
    Set chartByHeading = Nothing
    Set chartCodes = Nothing
End Sub

' One pass over tblCOA. A heading matches a chart code or an account name,
' and the first chart row wins, exactly as the row-by-row walk did.
Private Sub EnsureChartIndex()
    Dim coa As ListObject
    Dim i As Long
    Dim code As String
    Dim normCode As String
    Dim normAccount As String

    If Not chartByHeading Is Nothing Then Exit Sub
    Set chartByHeading = CreateObject("Scripting.Dictionary")
    Set chartCodes = CreateObject("Scripting.Dictionary")
    chartCodes.CompareMode = 1 ' TextCompare

    Set coa = Tbl(T_COA)
    If coa Is Nothing Then Exit Sub
    For i = 1 To DataRows(coa)
        code = CellText(coa, i, "Code")
        If Len(code) > 0 Then
            If Not chartCodes.Exists(code) Then chartCodes(code) = True
            normCode = NormHeading(code)
            normAccount = NormHeading(CellText(coa, i, "Account"))
            If Len(normCode) > 0 And Not chartByHeading.Exists(normCode) Then chartByHeading(normCode) = code
            If Len(normAccount) > 0 And Not chartByHeading.Exists(normAccount) Then chartByHeading(normAccount) = code
        End If
    Next i
End Sub

' --- Header map file -----------------------------------------------------

Public Function HeaderMapPath() As String
    Dim configured As String
    Dim folder As String
    Dim fso As Object

    configured = CfgText("Cfg_HeaderMapPath")
    If Len(configured) = 0 Then configured = DEFAULT_MAP_FILE
    configured = Replace(configured, "/", "\")

    If IsAbsolutePath(configured) Then
        HeaderMapPath = configured
    Else
        If Len(ThisWorkbook.Path) = 0 Then Exit Function
        HeaderMapPath = ThisWorkbook.Path & "\" & configured
    End If

    folder = ParentFolder(HeaderMapPath)
    If Len(folder) = 0 Then Exit Function

    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso Is Nothing Then
        If Not fso.FolderExists(folder) Then MakeFolder fso, folder
    End If
    Err.Clear
    On Error GoTo 0
End Function

Public Sub LoadHeaderMap(Optional ByVal force As Boolean = False)
    Dim path As String
    Dim text As String
    Dim lines() As String
    Dim fields() As String
    Dim i As Long
    Dim heading As String
    Dim norm As String
    Dim code As String
    Dim headerFields() As String
    Dim headingWord As String

    If mapLoaded And Not force Then Exit Sub

    Set headerMap = CreateObject("Scripting.Dictionary")
    Set headerText = CreateObject("Scripting.Dictionary")
    Set mapSetBy = CreateObject("Scripting.Dictionary")
    Set mapSetAt = CreateObject("Scripting.Dictionary")
    mapLoaded = True

    path = HeaderMapPath()
    If Len(path) = 0 Then Exit Sub

    On Error Resume Next
    If Not FileExists(path) Then Exit Sub
    Err.Clear
    On Error GoTo 0

    text = ReadAllText(path)
    ' A UTF-8 BOM would otherwise become part of the first heading.
    If Len(text) > 0 Then
        If Left$(text, 1) = ChrW(&HFEFF) Then text = Mid$(text, 2)
    End If
    If Len(text) = 0 Then Exit Sub

    ' VBA cannot index the result of a function call, so the declared header
    ' is split once here and the first column name is reused per line.
    headerFields = Split(HEADERMAP_HEADER, ",")
    headingWord = NormHeading(CStr(headerFields(LBound(headerFields))))

    lines = Split(Replace(text, vbCrLf, vbLf), vbLf)
    For i = LBound(lines) To UBound(lines)
        If Len(Trim$(lines(i))) > 0 Then
            If Left$(Trim$(lines(i)), 1) <> "#" Then
                fields = ParseCsvLine(lines(i))
                heading = Trim$(FieldOf(fields, 1))
                norm = NormHeading(heading)
                code = Trim$(FieldOf(fields, 2))
                ' Skip the header row, named by HEADERMAP_HEADER itself.
                If norm <> headingWord Then
                    If Len(norm) > 0 And Len(code) > 0 Then
                        headerMap(norm) = code
                        headerText(norm) = heading
                        mapSetBy(norm) = FieldOf(fields, 3)
                        mapSetAt(norm) = FieldOf(fields, 4)
                    End If
                End If
            End If
        End If
    Next i
End Sub

Public Function SaveHeaderMap() As String
    Dim path As String
    Dim text As String
    Dim keys() As Variant
    Dim i As Long
    Dim j As Long
    Dim swap As Variant
    Dim norm As String

    path = HeaderMapPath()
    If Len(path) = 0 Then
        SaveHeaderMap = "Not saved: save the workbook first, so the header map can sit beside it."
        Exit Function
    End If

    text = "# " & MAP_VERSION & " - how the old workpapers' headings are coded. " & _
           "Keep this file with the client's workpapers." & vbCrLf
    text = text & CsvLine(Array("Heading", "Code", "Set By", "Set At")) & vbCrLf

    If Not headerMap Is Nothing Then
        If headerMap.Count > 0 Then
            ReDim keys(0 To headerMap.Count - 1)
            i = 0
            For Each swap In headerMap.Keys
                keys(i) = CStr(swap)
                i = i + 1
            Next swap
            ' Plain insertion sort: a small, stable file the accountant can read.
            For i = 0 To UBound(keys) - 1
                For j = i + 1 To UBound(keys)
                    If CStr(keys(j)) < CStr(keys(i)) Then
                        swap = keys(i)
                        keys(i) = keys(j)
                        keys(j) = swap
                    End If
                Next j
            Next i
            For i = 0 To UBound(keys)
                norm = CStr(keys(i))
                text = text & CsvLine(Array(HeadingAsWritten(norm), CStr(headerMap(norm)), _
                                            MapSetByText(norm), MapSetAtText(norm))) & vbCrLf
            Next i
        End If
    End If

    If WriteAllText(path, text) Then
        SaveHeaderMap = "Header map saved to " & path
    Else
        SaveHeaderMap = "Not saved: " & path & " is not writable."
    End If
End Function

Private Function HeadingAsWritten(ByVal norm As String) As String
    If headerText Is Nothing Then
        HeadingAsWritten = norm
    ElseIf headerText.Exists(norm) Then
        HeadingAsWritten = CStr(headerText(norm))
    Else
        HeadingAsWritten = norm
    End If
End Function

Private Function MapSetByText(ByVal norm As String) As String
    If mapSetBy Is Nothing Then Exit Function
    If mapSetBy.Exists(norm) Then MapSetByText = CStr(mapSetBy(norm))
End Function

Private Function MapSetAtText(ByVal norm As String) As String
    If mapSetAt Is Nothing Then Exit Function
    If mapSetAt.Exists(norm) Then MapSetAtText = CStr(mapSetAt(norm))
End Function

' --- Mapping list --------------------------------------------------------

Private Sub BuildMappingList()
    Dim history As ListObject
    Dim mapTable As ListObject
    Dim i As Long
    Dim norm As String
    Dim heading As String
    Dim payee As String
    Dim key As Variant
    Dim counts As Object
    Dim sampleCount As Object
    Dim samples As Object
    Dim written As Object
    Dim order As Collection
    Dim lr As ListRow
    Dim n As Long
    Dim statuses As Variant
    Dim headings As Variant
    Dim payees As Variant

    Set history = RequireTbl(T_HISTORY)
    Set mapTable = RequireTbl(T_HEADERMAP)

    ClearTable mapTable

    Set counts = CreateObject("Scripting.Dictionary")
    Set sampleCount = CreateObject("Scripting.Dictionary")
    Set samples = CreateObject("Scripting.Dictionary")
    Set written = CreateObject("Scripting.Dictionary")
    Set order = New Collection

    n = DataRows(history)
    If n > 0 Then
        statuses = ColumnValues(history, RequireCol(history, "Status"))
        headings = ColumnValues(history, RequireCol(history, "Heading"))
        payees = ColumnValues(history, RequireCol(history, "Payee"))
    End If

    For i = 1 To n
        If SafeText(statuses(i, 1)) = "Needs mapping" Then
            heading = SafeText(headings(i, 1))
            norm = NormHeading(heading)
            If Len(norm) > 0 Then
                If Not counts.Exists(norm) Then
                    counts(norm) = 0
                    sampleCount(norm) = 0
                    samples(norm) = ""
                    written(norm) = heading
                    order.Add norm
                End If
                counts(norm) = counts(norm) + 1

                payee = SafeText(payees(i, 1))
                If CLng(sampleCount(norm)) < 3 And Len(payee) > 0 Then
                    If InStr(1, CStr(samples(norm)), payee, vbTextCompare) = 0 Then
                        If Len(CStr(samples(norm))) > 0 Then samples(norm) = CStr(samples(norm)) & "; "
                        samples(norm) = CStr(samples(norm)) & payee
                        sampleCount(norm) = CLng(sampleCount(norm)) + 1
                    End If
                End If
            End If
        End If
    Next i

    For Each key In order
        norm = CStr(key)
        ' ClearTable keeps one blank placeholder row; fill it before adding.
        If AppendableRows(mapTable, "Heading") = 0 And DataRows(mapTable) = 1 Then
            Set lr = mapTable.ListRows(1)
        Else
            Set lr = mapTable.ListRows.Add
        End If
        lr.Range.Value = Array(CStr(written(norm)), CLng(counts(norm)), CStr(samples(norm)), _
                               "", "Choose", "Expense", "Standard")
    Next key
End Sub

' Headings on the mapping list that still have no answer. This is the number
' the accountant has to act on; CountStatus counts History rows instead.
Private Function UnansweredHeadings() As Long
    Dim mapTable As ListObject
    Dim i As Long

    Set mapTable = Tbl(T_HEADERMAP)
    If mapTable Is Nothing Then Exit Function
    For i = 1 To DataRows(mapTable)
        If Len(CellText(mapTable, i, "Heading")) > 0 And Len(CellText(mapTable, i, "Code")) = 0 Then
            UnansweredHeadings = UnansweredHeadings + 1
        End If
    Next i
End Function

' Read the answers and make them true: appending new accounts, writing the
' header map, then re-resolving every row. Returns how many headings still
' have no answer.
Private Function ApplyMappingList() As Long
    Dim mapTable As ListObject
    Dim i As Long
    Dim heading As String
    Dim norm As String
    Dim raw As String
    Dim token As String
    Dim code As String
    Dim statusText As String
    Dim changed As Boolean
    Dim prevEvents As Boolean
    Dim failMessage As String
    Dim failed As Boolean

    If inMappingApply Then Exit Function
    inMappingApply = True

    ' Our own writes must not come back through Workbook_SheetChange.
    prevEvents = Application.EnableEvents
    Application.EnableEvents = False
    On Error GoTo Fail

    Set mapTable = RequireTbl(T_HEADERMAP)
    If headerMap Is Nothing Then LoadHeaderMap
    ResetChartIndex

    For i = 1 To DataRows(mapTable)
        heading = CellText(mapTable, i, "Heading")
        norm = NormHeading(heading)
        raw = CellText(mapTable, i, "Code")
        token = LeadingToken(raw)
        code = ""
        statusText = ""

        If Len(norm) > 0 And Len(token) > 0 Then
            If UCase$(token) = CODE_IGNORE Then
                code = CODE_IGNORE
                statusText = "Ignored"
            ElseIf UCase$(token) = CODE_NEW Then
                code = AddAsNewAccount(heading, CellText(mapTable, i, "New Type"), _
                                       CellText(mapTable, i, "New GST"))
                ResetChartIndex
                If Len(code) > 0 Then statusText = "New account"
            ElseIf ChartHasCode(token) Then
                code = token
                statusText = "Auto (chart)"
            End If
        End If

        If Len(code) > 0 Then
            headerMap(norm) = code
            headerText(norm) = heading
            mapSetBy(norm) = CurrentUser()
            mapSetAt(norm) = Format$(Now, "yyyy-mm-dd hh:mm")
            SetCodeText mapTable, i, ChoiceText(code)
            SetCell mapTable, i, "Status", statusText
            changed = True
            answeredThisRun = answeredThisRun + 1
        End If
    Next i

    If changed Then
        SaveHeaderMap
        RefreshChoices
    End If

    ResolveHistory
    BuildMappingList
    ApplyMappingList = CountStatus("Needs mapping")
    GoTo Done

Fail:
    ' A mapping error must stop Finish, never look like "all mapped": keep
    ' the plain message, restore the world, then hand the error to the caller.
    ' The internal source stays on Err.Raise so the audit row can record it.
    ' The flag, not Len(failMessage), decides failure: an error raised with an
    ' empty description must still reach Finish instead of looking like 0 left.
    failed = True
    failMessage = Err.Description
    If Len(failMessage) = 0 Then
        failMessage = "Mapping failed (error " & Err.Number & ")"
    End If
    Err.Clear

Done:
    Application.EnableEvents = prevEvents
    inMappingApply = False
    If failed Then
        On Error GoTo 0
        Err.Raise vbObjectError + 7001, "ApplyMappingList", failMessage
    End If
End Function

' "310 Accounting fees" -> "310"; "NEW - Add as new account" -> "NEW";
' "IGNORE" -> "IGNORE". The leading token is the answer; the rest is the label.
Private Function LeadingToken(ByVal raw As String) As String
    Dim text As String
    Dim cut As Long

    text = Trim$(raw)
    If Len(text) = 0 Then Exit Function
    cut = InStr(1, text, " ")
    If cut > 0 Then text = Left$(text, cut - 1)
    LeadingToken = text
End Function

' The dropdown label an answer should show, so a typed "310" becomes
' "310 Accounting fees" and the list stays readable.
Private Function ChoiceText(ByVal code As String) As String
    Dim coa As ListObject
    Dim i As Long

    If UCase$(code) = CODE_IGNORE Then
        ChoiceText = CODE_IGNORE
        Exit Function
    End If
    If UCase$(code) = CODE_NEW Then
        ChoiceText = NEW_CAPTION
        Exit Function
    End If

    Set coa = Tbl(T_COA)
    If Not coa Is Nothing Then
        For i = 1 To DataRows(coa)
            If StrComp(CellText(coa, i, "Code"), code, vbTextCompare) = 0 Then
                ChoiceText = CellText(coa, i, "Code") & " " & CellText(coa, i, "Account")
                Exit Function
            End If
        Next i
    End If

    ChoiceText = code
End Function

' Re-resolve every row from the chart and the header map. Rows that were
' skipped or split keep their reason; only a heading's answer changes.
' Every answer on the mapping list re-resolves the whole sheet, so this reads
' the Heading and Status columns once and writes Code, Status and Reason back
' as three blocks; a 20,000-row History stays a sub-second step.
Private Sub ResolveHistory()
    Dim history As ListObject
    Dim n As Long
    Dim i As Long
    Dim headingCol As Long
    Dim statusCol As Long
    Dim codeCol As Long
    Dim reasonCol As Long
    Dim headings As Variant
    Dim statuses As Variant
    Dim codes As Variant
    Dim reasons As Variant
    Dim resolved As String

    Set history = RequireTbl(T_HISTORY)
    n = DataRows(history)
    If n = 0 Then Exit Sub

    headingCol = RequireCol(history, "Heading")
    statusCol = RequireCol(history, "Status")
    codeCol = RequireCol(history, "Code")
    reasonCol = RequireCol(history, "Reason")

    headings = ColumnValues(history, headingCol)
    statuses = ColumnValues(history, statusCol)
    codes = ColumnValues(history, codeCol)
    reasons = ColumnValues(history, reasonCol)

    For i = 1 To n
        Select Case SafeText(statuses(i, 1))
            Case "Ready", "Needs mapping", "Ignored"
                resolved = ResolveHeading(SafeText(headings(i, 1)))
                If resolved = CODE_IGNORE Then
                    codes(i, 1) = ""
                    statuses(i, 1) = "Ignored"
                    reasons(i, 1) = "column ignored"
                ElseIf Len(resolved) > 0 Then
                    codes(i, 1) = resolved
                    statuses(i, 1) = "Ready"
                    reasons(i, 1) = "mapped to " & resolved
                Else
                    codes(i, 1) = ""
                    statuses(i, 1) = "Needs mapping"
                    reasons(i, 1) = "heading is not in the chart"
                End If
        End Select
    Next i

    With history.DataBodyRange
        .Columns(codeCol).NumberFormat = "@"
        .Columns(codeCol).Value = codes
        .Columns(statusCol).Value = statuses
        .Columns(reasonCol).Value = reasons
    End With
End Sub

' A table column as a 1-based (n, 1) array, even when the table has one row.
Private Function ColumnValues(ByVal lo As ListObject, ByVal col As Long) As Variant
    Dim v As Variant
    Dim one(1 To 1, 1 To 1) As Variant
    v = lo.DataBodyRange.Columns(col).Value
    If IsArray(v) Then
        ColumnValues = v
    Else
        one(1, 1) = v
        ColumnValues = one
    End If
End Function

' --- Add as new account (workpaper-v2 V4.1, V4.2) -----------------------
' The client's old headings are the client's chart: append the account below
' tblCOA, resize the table, and remember the heading. The next free expense
' code is 300-499 in tens; past 499 it continues in the 500s rather than fail.
Private Function AddAsNewAccount(ByVal heading As String, ByVal typeText As String, _
                                 ByVal gstText As String) As String
    Dim coa As ListObject
    Dim kind As String
    Dim treatment As String
    Dim code As String
    Dim target As Range

    Set coa = Tbl(T_COA)
    If coa Is Nothing Then Exit Function
    If Len(Trim$(heading)) = 0 Then Exit Function

    kind = Trim$(typeText)
    If Not IsAccountType(kind) Then kind = "Expense"
    treatment = Trim$(gstText)
    If Not IsGstTreatment(treatment) Then treatment = "Standard"

    code = NextExpenseCode(coa)
    If Len(code) = 0 Then Exit Function

    ' Write the row just below the table, then resize. A ListRow would resize
    ' too; resizing explicitly is what the design names, and it keeps the
    ' header formats and the named range in step.
    Set target = coa.Range.Worksheet.Cells(coa.Range.Row + coa.Range.Rows.Count, coa.Range.Column)
    target.NumberFormat = "@"
    target.Value = code                          ' Code, always text
    target.Offset(0, 1).Value = heading          ' Account, as written
    target.Offset(0, 2).Value = kind             ' Type
    target.Offset(0, 3).Value = treatment        ' GST Treatment
    target.Offset(0, 5).Value = "Y"              ' Active
    target.Offset(0, 6).Value = "Added from old workpapers"
    ' Judgement, where the chart has that column, is the accountant's call and
    ' is left blank for the next review.

    coa.Resize coa.Range.Resize(coa.Range.Rows.Count + 1, coa.Range.Columns.Count)

    AddAsNewAccount = code
End Function

Private Function NextExpenseCode(ByVal coa As ListObject) As String
    Dim used As Object
    Dim i As Long
    Dim candidate As Long

    Set used = CreateObject("Scripting.Dictionary")
    For i = 1 To DataRows(coa)
        If Len(CellText(coa, i, "Code")) > 0 Then used(CellText(coa, i, "Code")) = True
    Next i

    For candidate = EXPENSE_MIN To EXPENSE_MAX Step 10
        If Not used.Exists(CStr(candidate)) Then
            NextExpenseCode = CStr(candidate)
            Exit Function
        End If
    Next candidate

    ' Past the expense range the next free ten still beats failing.
    candidate = EXPENSE_MAX + 10
    Do While used.Exists(CStr(candidate))
        candidate = candidate + 10
    Loop
    NextExpenseCode = CStr(candidate)
End Function

Private Function IsAccountType(ByVal text As String) As Boolean
    IsAccountType = (InStr(1, "|Income|Expense|Asset|Liability|Equity|", "|" & text & "|", _
                           vbTextCompare) > 0)
End Function

Private Function IsGstTreatment(ByVal text As String) As Boolean
    IsGstTreatment = (InStr(1, "|Standard|Standard 50%|Zero|Exempt|None|", "|" & text & "|", _
                            vbTextCompare) > 0)
End Function

' --- History rows --------------------------------------------------------

Private Sub WriteResolved(ByVal fileLabel As String, ByVal sheetName As String, ByVal rowNumber As Long, _
                          ByVal layoutText As String, ByVal payee As String, ByVal heading As String, _
                          Optional ByVal dateKey As String = "")
    Dim resolved As String
    Dim statusText As String
    Dim reason As String

    resolved = ResolveHeading(heading)

    If resolved = CODE_IGNORE Then
        statusText = "Ignored"
        reason = "column ignored"
        WriteHistoryRow fileLabel, sheetName, rowNumber, layoutText, payee, heading, "", statusText, reason, dateKey
    ElseIf Len(resolved) > 0 Then
        statusText = "Ready"
        reason = "mapped to " & resolved
        WriteHistoryRow fileLabel, sheetName, rowNumber, layoutText, payee, heading, resolved, statusText, reason, dateKey
    Else
        statusText = "Needs mapping"
        reason = "heading is not in the chart"
        WriteHistoryRow fileLabel, sheetName, rowNumber, layoutText, payee, heading, "", statusText, reason, dateKey
    End If
End Sub

Private Sub SkipRow(ByVal fileLabel As String, ByVal sheetName As String, ByVal rowNumber As Long, _
                    ByVal layoutText As String, ByVal reason As String)
    WriteHistoryRow fileLabel, sheetName, rowNumber, layoutText, "", "", "", "Skipped", reason
End Sub

Private Sub WriteHistoryRow(ByVal fileLabel As String, ByVal sheetName As String, ByVal rowNumber As Long, _
                            ByVal layoutText As String, ByVal payee As String, ByVal heading As String, _
                            ByVal code As String, ByVal statusText As String, ByVal reason As String, _
                            Optional ByVal dateKey As String = "")
    Dim lr As ListRow

    If buffering Then
        pendingRows.Add Array(fileLabel, sheetName, rowNumber, layoutText, payee, heading, code, _
                              statusText, reason, dateKey, currentFileHash)
        Exit Sub
    End If

    Set lr = HistoryTable().ListRows.Add
    lr.Range.Value = Array(fileLabel, sheetName, rowNumber, layoutText, payee, heading, code, _
                           statusText, reason, currentFileHash)
    ' The row write can coerce "0100" to 100; rewrite the Code cell as text so
    ' a leading-zero chart code survives the round trip.
    SetCodeText HistoryTable(), lr.Index, code
End Sub

Private Function CountStatus(ByVal statusText As String) As Long
    Dim history As ListObject
    Dim i As Long

    Set history = Tbl(T_HISTORY)
    If history Is Nothing Then Exit Function

    For i = 1 To DataRows(history)
        If CellText(history, i, "Status") = statusText Then CountStatus = CountStatus + 1
    Next i
End Function

Private Function LayoutOverrides() As Object
    Dim history As ListObject
    Dim overrides As Object
    Dim skipSheets As Object
    Dim forceSheets As Object
    Dim pinnedSheets As Object
    Dim i As Long
    Dim key As String
    Dim layoutText As String
    Dim vKey As Variant

    Set overrides = CreateObject("Scripting.Dictionary")
    Set history = Tbl(T_HISTORY)
    If history Is Nothing Then
        Set LayoutOverrides = overrides
        Exit Function
    End If

    ' R2.6, R10.1, R10.1a (round 2c): an explicit order per File|Sheet key,
    ' so the outcome never depends on row order.
    '   1. skip   - the accountant typed Skip into the Layout of a row of a
    '               read sheet (Status <> Skipped), or the ACCOUNTANT_SKIP
    '               Row-0 line still shows Layout = Skip;
    '   2. force  - a Row-0 Skipped line whose Layout is Vertical/Horizontal:
    '               the accountant overrode a left-out sheet or undid a skip;
    '   3. pinned - any other row with Layout Vertical/Horizontal (R10.1a):
    '               a read sheet keeps its layout.
    ' Skip wins over everything for that sheet.
    Set skipSheets = CreateObject("Scripting.Dictionary")
    Set forceSheets = CreateObject("Scripting.Dictionary")
    Set pinnedSheets = CreateObject("Scripting.Dictionary")
    For i = 1 To DataRows(history)
        key = OverrideKey(CellText(history, i, "File"), CellText(history, i, "Sheet"))
        layoutText = UCase$(CellText(history, i, "Layout"))
        If CellText(history, i, "Status") <> "Skipped" And layoutText = "SKIP" Then
            skipSheets(key) = True
        ElseIf Val(CellText(history, i, "Row")) = 0 And _
               CellText(history, i, "Reason") = ACCOUNTANT_SKIP And layoutText = "SKIP" Then
            skipSheets(key) = True
        ElseIf CellText(history, i, "Status") = "Skipped" And _
               Val(CellText(history, i, "Row")) = 0 And _
               (layoutText = "VERTICAL" Or layoutText = "HORIZONTAL") Then
            forceSheets(key) = CellText(history, i, "Layout")
        ElseIf layoutText = "VERTICAL" Or layoutText = "HORIZONTAL" Then
            If Not pinnedSheets.Exists(key) Then pinnedSheets(key) = CellText(history, i, "Layout")
        End If
    Next i

    For Each vKey In skipSheets.Keys
        overrides(CStr(vKey)) = "Skip"
    Next vKey
    For Each vKey In forceSheets.Keys
        If Not overrides.Exists(CStr(vKey)) Then overrides(CStr(vKey)) = CStr(forceSheets(CStr(vKey)))
    Next vKey
    For Each vKey In pinnedSheets.Keys
        If Not overrides.Exists(CStr(vKey)) Then overrides(CStr(vKey)) = CStr(pinnedSheets(CStr(vKey)))
    Next vKey

    Set LayoutOverrides = overrides
End Function

Private Function OverrideFor(ByVal overrides As Object, ByVal fileLabel As String, _
                             ByVal sheetName As String) As String
    Dim key As String

    If overrides Is Nothing Then Exit Function
    key = OverrideKey(fileLabel, sheetName)
    If overrides.Exists(key) Then OverrideFor = CStr(overrides(key))
End Function

Private Function OverrideKey(ByVal fileLabel As String, ByVal sheetName As String) As String
    OverrideKey = UCase$(fileLabel & "|" & sheetName)
End Function

Private Sub ActivateHistory()
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = Sh(SHEET_HISTORY)
    If ws Is Nothing Then Exit Sub
    ws.Activate
    EnsureButtons SHEET_HISTORY
    On Error GoTo 0
End Sub

' Rewrite the hidden Code dropdown from the current chart, so an account just
' added appears in the list without rebuilding the workbook.
' The Code dropdown on the mapping list reads the name HeaderMapCodeList,
' which points at the hidden labelled helper column (AA) the builder made:
' IGNORE, NEW, then "code account" per chart row. Column Z keeps the plain
' codes for older files. Both sit outside every table on the sheet, so a
' refresh can never overwrite the mapping list itself.
Private Sub RefreshChoices()
    Dim ws As Worksheet
    Dim coa As ListObject
    Dim i As Long
    Dim row As Long
    Dim oldLast As Long
    Dim code As String

    On Error Resume Next
    Set ws = Sh(SHEET_HISTORY)
    If ws Is Nothing Then Exit Sub
    Set coa = Tbl(T_COA)
    On Error GoTo 0

    oldLast = ws.Cells(ws.Rows.Count, CHOICE_LABEL_COL).End(xlUp).Row
    If ws.Cells(ws.Rows.Count, CHOICE_CODE_COL).End(xlUp).Row > oldLast Then
        oldLast = ws.Cells(ws.Rows.Count, CHOICE_CODE_COL).End(xlUp).Row
    End If
    If oldLast >= CHOICE_FIRST_ROW Then
        ws.Range(ws.Cells(CHOICE_FIRST_ROW, CHOICE_CODE_COL), ws.Cells(oldLast, CHOICE_LABEL_COL)).ClearContents
    End If

    ws.Cells(CHOICE_FIRST_ROW, CHOICE_CODE_COL).Value = CODE_IGNORE
    ws.Cells(CHOICE_FIRST_ROW, CHOICE_LABEL_COL).Value = CODE_IGNORE
    ws.Cells(CHOICE_FIRST_ROW + 1, CHOICE_LABEL_COL).Value = NEW_CAPTION

    row = CHOICE_FIRST_ROW + 2
    If Not coa Is Nothing Then
        For i = 1 To DataRows(coa)
            code = CellText(coa, i, "Code")
            If Len(code) > 0 Then
                ws.Cells(row - 1, CHOICE_CODE_COL).NumberFormat = "@"
                ws.Cells(row - 1, CHOICE_CODE_COL).Value = code
                ws.Cells(row, CHOICE_LABEL_COL).NumberFormat = "@"
                ws.Cells(row, CHOICE_LABEL_COL).Value = Trim$(code & " " & CellText(coa, i, "Account"))
                row = row + 1
            End If
        Next i
    End If

    On Error Resume Next
    ThisWorkbook.Names(CHOICE_NAME).RefersTo = "='" & ws.Name & "'!" & _
        ws.Range(ws.Cells(CHOICE_FIRST_ROW, CHOICE_LABEL_COL), ws.Cells(row - 1, CHOICE_LABEL_COL)).Address
    Err.Clear
    On Error GoTo 0
End Sub

' --- Heading vocabulary --------------------------------------------------

Private Function IsCodeHeading(ByVal text As String) As Boolean
    IsCodeHeading = InNormList(NormHeading(text), "|CODE|ACCOUNT|ACCOUNTCODE|AC|GL|GLCODE|" & _
                               ChrW$(&H79D1) & ChrW$(&H76EE) & "|" & _
                               ChrW$(&H7F16) & ChrW$(&H7801) & "|")
End Function

Private Function IsPayeeHeading(ByVal text As String) As Boolean
    IsPayeeHeading = InNormList(NormHeading(text), "|PAIDTO|PAYEE|DESCRIPTION|DETAILS|PARTICULARS|" & _
                                "MEMO|NARRATIVE|OTHERPARTY|NAME|" & _
                                ChrW$(&H6536) & ChrW$(&H6B3E) & ChrW$(&H65B9) & "|" & _
                                ChrW$(&H63CF) & ChrW$(&H8FF0) & "|")
End Function

' R2.5: structure and money columns that never hold a coding decision,
' whatever the layout.
Private Function IsLedgerHeading(ByVal text As String) As Boolean
    IsLedgerHeading = InNormList(NormHeading(text), "|DATE|REF|REFERENCE|AMOUNT|TOTAL|TOTALS|" & _
                                 "BANK|BALANCE|GST|NET|GROSS|MONTH|NOTES|COMMENT|TYPE|TRANTYPE|")
End Function

' R8.1: bank-side columns of a statement paste - the money moved, not the
' account it was coded to. Under a forced Horizontal (R10.1) they count as
' account columns, so the override can read the sheet.
Private Function IsBankSideHeading(ByVal text As String) As Boolean
    IsBankSideHeading = InNormList(NormHeading(text), "|PAID|RECEIVED|DEBIT|DEBITS|CREDIT|CREDITS|" & _
                                   "WITHDRAWAL|WITHDRAWALS|DEPOSIT|DEPOSITS|MONEYIN|MONEYOUT|")
End Function

' The full bookkeeping list the R8.1/R8.2 rules use: both lists together.
Private Function IsBookkeepingHeading(ByVal text As String) As Boolean
    IsBookkeepingHeading = (IsLedgerHeading(text) Or IsBankSideHeading(text))
End Function

' R8.1, R8.2, R10.1: an account column has a heading, and not a bookkeeping
' one - except that a forced Horizontal reads the bank-side words as accounts,
' so the override promised by the R8.7 reason can actually read the sheet. The
' R2.5 ledger words never count.
Private Function IsAccountHeading(ByVal text As String, _
                                  Optional ByVal bankSideAreAccounts As Boolean = False) As Boolean
    If Len(NormHeading(text)) = 0 Then Exit Function
    If bankSideAreAccounts And IsBankSideHeading(text) Then
        IsAccountHeading = True
        Exit Function
    End If
    IsAccountHeading = Not IsBookkeepingHeading(text)
End Function

Private Function IsTotalRow(ByRef block As Variant, ByVal blockRow As Long, ByVal lastCol As Long) As Boolean
    Dim c As Long
    Dim last As Long

    last = lastCol
    If last > 4 Then last = 4

    For c = 1 To last
        If InNormList(NormHeading(BlockText(block, blockRow, c)), "|TOTAL|SUBTOTAL|GRANDTOTAL|" & _
                      "BALANCEBF|BROUGHTFORWARD|" & _
                      ChrW$(&H5408) & ChrW$(&H8BA1) & "|" & _
                      ChrW$(&H5C0F) & ChrW$(&H8BA1) & "|") Then
            IsTotalRow = True
            Exit Function
        End If
    Next c
End Function

Private Function InNormList(ByVal norm As String, ByVal list As String) As Boolean
    If Len(norm) = 0 Then Exit Function
    InNormList = (InStr(1, list, "|" & norm & "|", vbBinaryCompare) > 0)
End Function

Private Sub FindColumn(ByVal ws As Worksheet, ByVal headerRow As Long, ByVal lastCol As Long, _
                       ByVal kind As String, ByRef columnIndex As Long)
    Dim c As Long
    Dim text As String

    For c = 1 To lastCol
        text = SafeText(ws.Cells(headerRow, c).Value)
        Select Case kind
            Case "code"
                If IsCodeHeading(text) Then
                    columnIndex = c
                    Exit Sub
                End If
            Case "payee"
                If IsPayeeHeading(text) Then
                    columnIndex = c
                    Exit Sub
                End If
            Case "date"
                If NormHeading(text) = "DATE" Then
                    columnIndex = c
                    Exit Sub
                End If
        End Select
    Next c
End Sub

' --- Values --------------------------------------------------------------

Private Function ReadBlock(ByVal ws As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, _
                           ByVal lastCol As Long) As Variant
    Dim block As Variant
    Dim oneCell(1 To 1, 1 To 1) As Variant

    block = ws.Range(ws.Cells(firstRow, 1), ws.Cells(lastRow, lastCol)).Value2
    If IsArray(block) Then
        ReadBlock = block
    Else
        oneCell(1, 1) = block
        ReadBlock = oneCell
    End If
End Function

Private Function BlockText(ByRef block As Variant, ByVal rowIndex As Long, ByVal colIndex As Long) As String
    On Error Resume Next
    BlockText = Trim$(CStr(block(rowIndex, colIndex) & ""))
    On Error GoTo 0
End Function

Private Function BlockValue(ByRef block As Variant, ByVal rowIndex As Long, ByVal colIndex As Long) As Variant
    On Error Resume Next
    BlockValue = block(rowIndex, colIndex)
    On Error GoTo 0
End Function

Private Function IsNumberValue(ByVal value As Variant) As Boolean
    If IsEmpty(value) Then Exit Function
    If IsNull(value) Then Exit Function
    Select Case VarType(value)
        Case vbDouble, vbLong, vbInteger, vbSingle, vbCurrency, vbDecimal
            IsNumberValue = True
    End Select
End Function

' --- Small helpers -------------------------------------------------------

Private Function FieldOf(fields() As String, ByVal index As Long) As String
    If index < 1 Then Exit Function
    If index > UBound(fields) + 1 Then Exit Function
    FieldOf = Trim$(fields(index - 1))
End Function

Private Function FileNameOf(ByVal path As String) As String
    Dim cut As Long

    cut = InStrRev(path, "\")
    If cut > 0 Then
        FileNameOf = Mid$(path, cut + 1)
    Else
        FileNameOf = path
    End If
End Function

Private Sub BuildCrcTables()
    Dim i As Long
    Dim j As Long
    Dim crc As Long
    Dim b1 As Long

    If crcTablesReady Then Exit Sub
    For i = 0 To 255
        crc = i
        For j = 0 To 7
            If (crc And 1) <> 0 Then
                crc = (Int(crc / 2) And &H7FFFFFFF) Xor &HEDB88320
            Else
                crc = Int(crc / 2) And &H7FFFFFFF
            End If
        Next j
        crcTable256(i) = crc
    Next i
    ' R11.11: a two-byte table halves the byte loop and the divisions, so a
    ' ~5 MB file hashes under the 2 s target on this machine.
    For i = 0 To 65535
        crc = crcTable256(i And &HFF)
        b1 = (i \ &H100) And &HFF
        crc = crcTable256((crc Xor b1) And &HFF) Xor ((crc And &HFFFFFF00) \ &H100 And &HFFFFFF)
        crcTablePair(i) = crc
    Next i
    crcTablesReady = True
End Sub

Private Function FileIdentity(ByVal path As String) As String
    Dim fnum As Integer
    Dim longs() As Long
    Dim remBytes() As Byte
    Dim n As Long
    Dim crc As Long
    Dim i As Long
    Dim k As Long
    Dim count As Long
    Dim w As Long

    BuildCrcTables

    On Error GoTo Fail
    fnum = FreeFile
    Open path For Binary Access Read Shared As #fnum
    n = LOF(fnum)
    count = n \ 4
    If count > 0 Then
        ReDim longs(0 To count - 1)
        Get #fnum, , longs
    End If
    If n - count * 4 > 0 Then
        ReDim remBytes(0 To n - count * 4 - 1)
        Get #fnum, , remBytes
    End If
    Close #fnum

    crc = &HFFFFFFFF
    For k = 0 To count - 1
        w = longs(k)
        crc = crcTablePair((crc Xor (w And &HFFFF&)) And &HFFFF&) Xor (((crc And &HFFFF0000) \ &H10000) And &HFFFF&)
        crc = crcTablePair((crc Xor (((w And &HFFFF0000) \ &H10000) And &HFFFF&)) And &HFFFF&) Xor (((crc And &HFFFF0000) \ &H10000) And &HFFFF&)
    Next k
    If n - count * 4 > 0 Then
        For i = 0 To UBound(remBytes)
            crc = crcTable256((crc Xor remBytes(i)) And &HFF) Xor ((crc And &HFFFFFF00) \ &H100 And &HFFFFFF)
        Next i
    End If
    crc = crc Xor &HFFFFFFFF
    FileIdentity = "id=crc32:" & Right$("00000000" & Hex$(crc), 8) & ":" & CStr(n)
    Exit Function
Fail:
    On Error Resume Next
    Close #fnum
    FileIdentity = ""
End Function

Private Function ParentFolder(ByVal path As String) As String
    Dim cut As Long
    cut = InStrRev(path, "\")
    If cut > 1 Then ParentFolder = Left$(path, cut - 1)
End Function

Private Function IsAbsolutePath(ByVal path As String) As Boolean
    If Left$(path, 2) = "\\" Then
        IsAbsolutePath = True
    ElseIf Mid$(path, 2, 1) = ":" Then
        IsAbsolutePath = True
    End If
End Function

Private Function FileExists(ByVal path As String) As Boolean
    Dim fso As Object

    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso Is Nothing Then FileExists = fso.FileExists(path)
    On Error GoTo 0
End Function

Private Sub MakeFolder(ByVal fso As Object, ByVal folder As String)
    Dim parent As String

    If Len(folder) = 0 Then Exit Sub
    If fso.FolderExists(folder) Then Exit Sub
    parent = fso.GetParentFolderName(folder)
    If Len(parent) > 0 Then MakeFolder fso, parent
    On Error Resume Next
    fso.CreateFolder folder
    Err.Clear
    On Error GoTo 0
End Sub

' Empty a table down to one blank row. Deleting the last row is not allowed,
' and a protected sheet would loop forever, so an error clears instead.
Private Sub ClearTable(ByVal lo As ListObject)
    Do While lo.ListRows.Count > 1
        On Error Resume Next
        lo.ListRows(lo.ListRows.Count).Delete
        If Err.Number <> 0 Then
            Err.Clear
            On Error GoTo 0
            Exit Do
        End If
        On Error GoTo 0
    Loop

    On Error Resume Next
    If Not lo.DataBodyRange Is Nothing Then lo.DataBodyRange.ClearContents
    Err.Clear
    On Error GoTo 0
End Sub

' One RequireTbl per run, not per row: a 10k-row file would otherwise walk
' every worksheet looking for the table on every write.
Private Function PendingCount() As Long
    If Not pendingRows Is Nothing Then PendingCount = pendingRows.Count
End Function

' Opt-in heartbeat for diagnosing a scan: create %TEMP%\gstw_trace.on and each
' file and sheet appends one line to %TEMP%\gstw_trace.log. Off by default; it
' never writes client data beyond file and sheet names.
Private Sub Trace(ByVal text As String)
    Dim path As String
    Dim f As Integer
    On Error Resume Next
    If Len(Dir$(Environ$("TEMP") & "\gstw_trace.on")) = 0 Then Exit Sub
    path = Environ$("TEMP") & "\gstw_trace.log"
    f = FreeFile
    Open path For Append As #f
    Print #f, Format$(Now, "hh:nn:ss") & "  " & text
    Close #f
    On Error GoTo 0
End Sub

Private Function HistoryTable() As ListObject
    Set HistoryTable = RequireTbl(T_HISTORY)
End Function

' Write every buffered scan row in one block. ClearTable leaves one blank
' placeholder row, which the first buffered row fills.
Private Sub FlushHistoryRows()
    Dim lo As ListObject
    Dim n As Long
    Dim existing As Long
    Dim cols As Long
    Dim arr() As Variant
    Dim i As Long
    Dim c As Long
    Dim item As Variant
    Dim target As Range

    If pendingRows Is Nothing Then Exit Sub
    n = pendingRows.Count
    If n = 0 Then
        Set pendingRows = Nothing
        Exit Sub
    End If

    Set lo = RequireTbl(T_HISTORY)
    cols = lo.ListColumns.Count
    existing = AppendableRows(lo, "File")

    ReDim arr(1 To n, 1 To cols)
    i = 0
    For Each item In pendingRows
        i = i + 1
        For c = 1 To cols
            Dim bufIdx As Long
            If StrComp(lo.ListColumns(c).Name, "File Hash", vbTextCompare) = 0 Then
                bufIdx = ITEM_HASH
            Else
                bufIdx = c - 1
            End If
            If bufIdx <= UBound(item) Then arr(i, c) = item(bufIdx)
        Next c
    Next item

    lo.Resize lo.Range.Resize(lo.HeaderRowRange.Rows.Count + existing + n, lo.Range.Columns.Count)
    Set target = lo.DataBodyRange.Rows(existing + 1).Resize(n, cols)
    ' Codes are identifiers: "0100" must stay "0100". Sheet names like the
    ' month tab "202104" are identifiers too - written as numbers they come
    ' back from the History table as 202104.0 and the next scan cannot find
    ' the sheet's overrides (R10.1a).
    target.Columns(RequireCol(lo, "Code")).NumberFormat = "@"
    target.Columns(RequireCol(lo, "File")).NumberFormat = "@"
    target.Columns(RequireCol(lo, "Sheet")).NumberFormat = "@"
    target.Columns(RequireCol(lo, "Payee")).NumberFormat = "@"
    target.Columns(RequireCol(lo, "Heading")).NumberFormat = "@"
    target.Value = arr
    Set pendingRows = Nothing
End Sub

Private Sub BusyBegin()
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual
End Sub

Private Sub RestoreApp()
    On Error Resume Next
    Application.Calculation = xlCalculationAutomatic
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.StatusBar = False
    On Error GoTo 0
End Sub
