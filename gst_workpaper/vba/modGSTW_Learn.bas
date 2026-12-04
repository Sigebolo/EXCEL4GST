Attribute VB_Name = "modGSTW_Learn"
Option Explicit

' Learning. A GST job is not a one-off: the same supplier, subscription and
' standing order come back every period, and the accountant has already decided
' what they are. This module writes those decisions to a small CSV beside the
' workbook and reads it before the next job calls the model, so the second
' workpaper costs nothing for anything the first one taught it.
'
' What is learned, and what is not:
'   - a row the accountant reviewed or typed by hand is learned as Reviewed;
'   - an LLM answer the accountant kept (confidence >= 0.9) is learned as LLM;
'   - rule and memory hits are NOT learned again; they would only echo the
'     workbook back to itself and inflate the evidence.
'
' Lookup is deterministic: exact payee+amount beats payee alone, a human entry
' outranks an LLM entry, and two different codes for one payee are shown as
' Review instead of one being picked silently. A correction made inside the
' same job replaces that job's earlier answer; a disagreement between two
' different jobs is kept as a conflict so the accountant can settle it.

Private Const DEFAULT_FILE As String = "GST_Memory.csv"
Private Const MEMORY_VERSION As String = "GSTW-MEMORY-1"
Private Const AMOUNT_TOLERANCE As Double = 0.005
Private Const MIN_LEARN_CONFIDENCE As Double = 0.9
Private Const TRUST_REVIEWED As Long = 2
Private Const TRUST_LLM As Long = 1
Private Const MEMORY_COLUMNS As Long = 9

Private loadedOnce As Boolean
Private loadedFrom As String

' --- Entry points --------------------------------------------------------

' Harvest every code a human stands behind, merge it into the memory file and
' save. Called by BuildWorkpaper (automatic) and by the Learn button (on demand).
Public Function LearnFromWorkpaper(Optional ByVal reload As Boolean = False) As String
    Dim coding As ListObject
    Dim i As Long
    Dim learned As Long
    Dim refreshed As Long
    Dim trust As Long
    Dim source As String
    Dim outcome As Long
    Dim saved As String

    If Tbl(T_MEMORY) Is Nothing Then
        LearnFromWorkpaper = "This workbook has no Memory sheet, so learned codes cannot be kept. " & _
                             "Rebuild it from the current template."
        Exit Function
    End If

    EnsureMemoryLoaded reload
    Set coding = RequireTbl(T_CODING)

    For i = 1 To DataRows(coding)
        If Len(CellText(coding, i, "Tx ID")) > 0 Then
            If Len(CellText(coding, i, "Code")) > 0 Then
                If UCase$(CellText(coding, i, "Status")) <> "EXCLUDED" Then
                    trust = -1
                    source = ""

                    If Len(CellText(coding, i, "Reviewed By")) > 0 Then
                        trust = TRUST_REVIEWED
                        source = "Reviewed"
                    ElseIf Len(CellText(coding, i, "Method")) = 0 Then
                        ' A typed code carries no method; only a person types one.
                        trust = TRUST_REVIEWED
                        source = "Manual"
                    ElseIf UCase$(CellText(coding, i, "Method")) = "MANUAL" Then
                        trust = TRUST_REVIEWED
                        source = "Manual"
                    ElseIf UCase$(CellText(coding, i, "Method")) = "LLM" Then
                        If CellNum(coding, i, "Confidence") >= MIN_LEARN_CONFIDENCE Then
                            trust = TRUST_LLM
                            source = "LLM"
                        End If
                    End If

                    If trust >= 0 Then
                        outcome = RememberOne(CellText(coding, i, "Memo"), CellNum(coding, i, "Amount"), _
                                              CellText(coding, i, "Code"), trust, source)
                        If outcome = 1 Then learned = learned + 1
                        If outcome = 2 Then refreshed = refreshed + 1
                    End If
                End If
            End If
        End If
    Next i

    If learned + refreshed > 0 Then
        saved = SaveMemory()
        AuditLog "Learn", learned & " new code(s), " & refreshed & " refreshed from " & JobLabel()
    Else
        saved = "Nothing new to remember: code or review a row, then run this again."
    End If

    LearnFromWorkpaper = "Learning: " & learned & " new, " & refreshed & " refreshed." & vbCrLf & _
                        "  " & saved
End Function

' The code a previous job gave this payee, or "" when there is nothing to go on.
' Ambiguous memory returns the leading code with a low confidence, so the row
' lands in Review with both codes named in the reason.
Public Function LearnedCode(ByVal signature As String, ByVal amount As Double, _
                            ByRef confidence As Double, ByRef reason As String, _
                            Optional ByVal legacySignature As String = "") As String
    Dim lo As ListObject
    Dim i As Long
    Dim key As String
    Dim code As String
    Dim amountText As String
    Dim exact As Boolean
    Dim weight As Double
    Dim weights As Object
    Dim usesTotal As Object
    Dim trustSeen As Object
    Dim exactSeen As Object
    Dim lastSeen As Object
    Dim topCode As String
    Dim secondCode As String
    Dim topWeight As Double
    Dim secondWeight As Double
    Dim bestTrust As Long
    Dim entry As Variant
    Dim matches As Object
    Dim rowKey As String
    Dim matchType As Long
    Dim compactKey As String
    Dim compactSig As String
    Dim legacyKey As String
    Dim legacyCompact As String
    Dim bestLen As Long
    Dim bestKey As String
    Dim anyExact As Boolean
    Dim useCode1 As String
    Dim useCode2 As String
    Dim useTop1 As Double
    Dim useTop2 As Double
    Dim useWeight1 As Double
    Dim useWeight2 As Double
    Dim useValue As Double
    Dim weightValue As Double
    Dim label1 As String
    Dim label2 As String

    confidence = 0
    reason = ""

    Set lo = Tbl(T_MEMORY)
    If lo Is Nothing Then Exit Function

    key = UCase$(Trim$(signature))
    legacyKey = UCase$(Trim$(legacySignature))
    If Len(key) = 0 Then Exit Function

    Set weights = CreateObject("Scripting.Dictionary")
    Set usesTotal = CreateObject("Scripting.Dictionary")
    Set trustSeen = CreateObject("Scripting.Dictionary")
    Set exactSeen = CreateObject("Scripting.Dictionary")
    Set lastSeen = CreateObject("Scripting.Dictionary")
    Set matches = CreateObject("Scripting.Dictionary")
    compactSig = Replace(key, " ", "")
    legacyCompact = Replace(legacyKey, " ", "")

    For i = 1 To DataRows(lo)
        rowKey = UCase$(Trim$(CellText(lo, i, "Key")))
        If Len(rowKey) > 0 Then
            ' Try the current signature first; fall back to the pre-V3 one so
            ' memory rows loaded from an older CSV still match.
            matchType = SignatureMatchType(rowKey, key, compactSig)
            If matchType = 0 And Len(legacyKey) > 0 Then
                matchType = SignatureMatchType(rowKey, legacyKey, legacyCompact)
            End If

            If matchType > 0 Then
                matches(i) = matchType
                If matchType = 1 Then
                    anyExact = True
                Else
                    compactKey = Replace(rowKey, " ", "")
                    If Len(compactKey) > bestLen Then
                        bestLen = Len(compactKey)
                        bestKey = rowKey
                    End If
                End If
            End If
        End If
    Next i

    If matches.Count = 0 Then Exit Function

    For i = 1 To DataRows(lo)
        If matches.Exists(i) Then
            matchType = CLng(matches(i))
            If (anyExact And matchType = 1) Or _
               (Not anyExact And matchType > 1 And _
                Len(Replace(UCase$(Trim$(CellText(lo, i, "Key"))), " ", "")) = bestLen) Then
                code = CellText(lo, i, "Code")
                If Len(code) > 0 Then
                    amountText = CellText(lo, i, "Amount")
                    exact = False
                    If Len(amountText) > 0 Then
                        exact = (Abs(Val(Replace(amountText, ",", ".")) - amount) <= AMOUNT_TOLERANCE)
                    End If

                    ' Every remembered row is a payee-level hint; an exact amount is
                    ' a much stronger one. A blank Amount was entered by hand and
                    ' covers the payee whatever the amount.
                    weight = (1 + CellNum(lo, i, "Trust"))
                    If exact Then weight = weight * 3

                    If Not weights.Exists(code) Then
                        weights(code) = 0
                        usesTotal(code) = 0
                        trustSeen(code) = 0
                        exactSeen(code) = False
                        lastSeen(code) = ""
                    End If
                    weights(code) = weights(code) + weight
                    usesTotal(code) = usesTotal(code) + CellNum(lo, i, "Uses")
                    If exact Then exactSeen(code) = True
                    If CellNum(lo, i, "Trust") > trustSeen(code) Then
                        trustSeen(code) = CLng(CellNum(lo, i, "Trust"))
                    End If
                    If StrComp(CellText(lo, i, "Last Seen"), CStr(lastSeen(code)), vbTextCompare) > 0 Then
                        lastSeen(code) = CellText(lo, i, "Last Seen")
                    End If
                End If
            End If
        End If
    Next i

    For Each entry In weights.Keys
        If CDbl(weights(entry)) > topWeight Then
            secondWeight = topWeight
            secondCode = topCode
            topWeight = CDbl(weights(entry))
            topCode = CStr(entry)
        ElseIf CDbl(weights(entry)) > secondWeight Then
            secondWeight = CDbl(weights(entry))
            secondCode = CStr(entry)
        End If
    Next entry

    If topWeight <= 0 Then Exit Function

    If secondWeight > 0 And topWeight < secondWeight * 1.5 Then
        useTop1 = -1
        useTop2 = -1
        useWeight1 = -1
        useWeight2 = -1
        For Each entry In usesTotal.Keys
            useValue = CDbl(usesTotal(entry))
            weightValue = CDbl(weights(entry))
            If Len(useCode1) = 0 Or useValue > useTop1 Or _
               (useValue = useTop1 And weightValue > useWeight1) Then
                useCode2 = useCode1
                useTop2 = useTop1
                useWeight2 = useWeight1
                useCode1 = CStr(entry)
                useTop1 = useValue
                useWeight1 = weightValue
            ElseIf Len(useCode2) = 0 Or useValue > useTop2 Or _
                   (useValue = useTop2 And weightValue > useWeight2) Then
                useCode2 = CStr(entry)
                useTop2 = useValue
                useWeight2 = weightValue
            End If
        Next entry

        label1 = useCode1
        label2 = useCode2
        If Len(ChartAccountName(useCode1)) > 0 Then label1 = label1 & " " & ChartAccountName(useCode1)
        If Len(ChartAccountName(useCode2)) > 0 Then label2 = label2 & " " & ChartAccountName(useCode2)

        LearnedCode = useCode1
        confidence = 0.5
        reason = "Choose: " & label1 & " (" & CStr(CLng(useTop1)) & ChrW$(&HD7) & ") or " & _
                 label2 & " (" & CStr(CLng(useTop2)) & ChrW$(&HD7) & ")"
        Exit Function
    End If

    bestTrust = CLng(trustSeen(topCode))
    confidence = 0.82 + 0.03 * bestTrust
    If CBool(exactSeen(topCode)) Then confidence = confidence + 0.08
    If confidence > 0.97 Then confidence = 0.97

    LearnedCode = topCode
    reason = "Learned from an earlier workpaper: " & topCode & " used " & _
             CLng(usesTotal(topCode)) & " time(s)"
    If CBool(exactSeen(topCode)) Then
        reason = reason & " for this amount"
    Else
        reason = reason & " for this payee - check the amount"
    End If
    If Len(CStr(lastSeen(topCode))) > 0 Then reason = reason & ", last " & CStr(lastSeen(topCode))
    If Not anyExact And Len(bestKey) > 0 Then reason = reason & " (matched '" & bestKey & "')"
End Function

Private Function SignatureMatchType(ByVal rowKey As String, ByVal key As String, _
                                    ByVal compactSig As String) As Long
    Dim compactKey As String

    If rowKey = key Then
        SignatureMatchType = 1
    ElseIf Len(key) > Len(rowKey) Then
        If Left$(key, Len(rowKey) + 1) = rowKey & " " Then
            If WordCount(rowKey) >= 2 Then SignatureMatchType = 2
        End If
    End If
    If SignatureMatchType = 0 Then
        compactKey = Replace(rowKey, " ", "")
        If Len(compactKey) >= 6 Then
            If Left$(compactSig, Len(compactKey)) = compactKey Then SignatureMatchType = 3
        End If
    End If
End Function

Private Function WordCount(ByVal text As String) As Long
    Dim parts() As String
    Dim i As Long
    Dim count As Long

    parts = Split(Trim$(text), " ")
    For i = LBound(parts) To UBound(parts)
        If Len(parts(i)) > 0 Then count = count + 1
    Next i
    WordCount = count
End Function

Private Function ChartAccountName(ByVal code As String) As String
    Dim coa As ListObject
    Dim i As Long

    Set coa = Tbl(T_COA)
    If coa Is Nothing Then Exit Function
    For i = 1 To DataRows(coa)
        If StrComp(CellText(coa, i, "Code"), code, vbTextCompare) = 0 Then
            ChartAccountName = CellText(coa, i, "Account")
            Exit Function
        End If
    Next i
End Function

' --- Memory file ---------------------------------------------------------

Public Function MemoryPath() As String
    Dim configured As String
    Dim path As String
    Dim folder As String
    Dim fso As Object

    configured = CfgText("Cfg_MemoryPath")
    If Len(configured) = 0 Then configured = DEFAULT_FILE
    configured = Replace(configured, "/", "\")

    If IsAbsolutePath(configured) Then
        path = configured
    Else
        If Len(ThisWorkbook.Path) = 0 Then Exit Function
        path = ThisWorkbook.Path & "\" & configured
    End If

    folder = ParentFolder(path)
    If Len(folder) = 0 Then Exit Function

    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso Is Nothing Then
        If Not fso.FolderExists(folder) Then MakeFolder fso, folder
    End If
    Err.Clear
    On Error GoTo 0

    MemoryPath = path
End Function

Public Function SaveMemory() As String
    Dim lo As ListObject
    Dim path As String
    Dim text As String
    Dim i As Long
    Dim n As Long
    Dim tmp As String
    Dim fso As Object

    Set lo = RequireTbl(T_MEMORY)
    path = MemoryPath()
    If Len(path) = 0 Then
        SaveMemory = "Not saved: save the workbook first, so the memory file can sit beside it."
        Exit Function
    End If

    text = "# " & MEMORY_VERSION & " - codes learned by the GST workpaper. Keep this file with the client's workpapers." & vbCrLf
    text = text & CsvLine(Array("Key", "Amount", "Code", "Uses", "Trust", "Source", _
                                "Last Seen", "Workpaper", "Sample")) & vbCrLf

    For i = 1 To DataRows(lo)
        If Len(CellText(lo, i, "Key")) > 0 And Len(CellText(lo, i, "Code")) > 0 Then
            text = text & CsvLine(Array( _
                UCase$(CellText(lo, i, "Key")), _
                FormatAmount(lo.DataBodyRange.Cells(i, ColIdx(lo, "Amount")).Value), _
                CellText(lo, i, "Code"), _
                CStr(CLng(NumOrZero(lo.DataBodyRange.Cells(i, ColIdx(lo, "Uses")).Value))), _
                CStr(CLng(NumOrZero(lo.DataBodyRange.Cells(i, ColIdx(lo, "Trust")).Value))), _
                CellText(lo, i, "Source"), _
                CellText(lo, i, "Last Seen"), _
                CellText(lo, i, "Workpaper"), _
                CellText(lo, i, "Sample"))) & vbCrLf
            n = n + 1
        End If
    Next i

    tmp = path & ".tmp"
    If Not WriteAllText(tmp, text) Then
        SaveMemory = "Not saved: the folder is not writable."
        Exit Function
    End If

    Dim copied As Boolean
    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso Is Nothing Then
        If fso.FileExists(path) Then fso.CopyFile path, path & ".bak", True
        Err.Clear
        fso.CopyFile tmp, path, True
        If Err.Number = 0 Then
            copied = True
            fso.DeleteFile tmp, True
        End If
    End If
    If Not copied Then
        ' No Scripting runtime, or the file is locked by another program.
        Err.Clear
        Kill path
        Err.Clear
        Name tmp As path
        If Err.Number = 0 Then copied = True
    End If
    Err.Clear
    On Error GoTo 0

    If Not copied Then
        SaveMemory = "Not saved: " & path & " is open in another program or locked."
        Exit Function
    End If

    SaveMemory = n & " code(s) saved to " & path
End Function

Private Function LoadMemoryFrom(ByVal path As String) As String
    Dim fso As Object
    Dim text As String
    Dim lines() As String
    Dim fields() As String
    Dim headerAt As Long
    Dim map As Object
    Dim entries As Collection
    Dim item As Variant
    Dim arr() As Variant
    Dim i As Long
    Dim r As Long
    Dim c As Long
    Dim key As String
    Dim code As String
    Dim lo As ListObject

    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso Is Nothing Then
        LoadMemoryFrom = "The memory file could not be read (Scripting runtime unavailable)."
        Exit Function
    End If
    If Not fso.FileExists(path) Then
        ClearMemory
        LoadMemoryFrom = "No memory file yet: the first reviewed workpaper creates " & fso.GetFileName(path) & "."
        Exit Function
    End If
    Err.Clear
    On Error GoTo 0

    text = ReadAllText(path)
    ' A UTF-8 BOM would otherwise become part of the first header name and the
    ' whole file would silently fail its header check.
    If Len(text) > 0 Then
        If Left$(text, 1) = ChrW(&HFEFF) Then text = Mid$(text, 2)
    End If
    If Len(text) = 0 Then
        LoadMemoryFrom = "The memory file is empty; nothing was loaded."
        Exit Function
    End If

    lines = Split(Replace(text, vbCrLf, vbLf), vbLf)
    headerAt = -1
    For i = LBound(lines) To UBound(lines)
        If Len(Trim$(lines(i))) > 0 Then
            If Left$(Trim$(lines(i)), 1) <> "#" Then
                fields = ParseCsvLine(lines(i))
                If IsHeaderRow(fields) Then
                    headerAt = i
                    Set map = ColumnMap(fields)
                    Exit For
                End If
            End If
        End If
    Next i

    If headerAt < 0 Then
        LoadMemoryFrom = "The memory file has no header row; it was left untouched."
        Exit Function
    End If

    Set entries = New Collection
    For i = headerAt + 1 To UBound(lines)
        If Len(Trim$(lines(i))) > 0 Then
            fields = ParseCsvLine(lines(i))
            key = FieldAt(fields, map, "key")
            code = FieldAt(fields, map, "code")
            If Len(key) > 0 And Len(code) > 0 Then
                entries.Add Array(UCase$(Trim$(key)), _
                                 AmountOrBlank(FieldAt(fields, map, "amount")), _
                                 Trim$(code), _
                                 WholeOrZero(FieldAt(fields, map, "uses")), _
                                 WholeOrZero(FieldAt(fields, map, "trust")), _
                                 FieldAt(fields, map, "source"), _
                                 FieldAt(fields, map, "last seen"), _
                                 FieldAt(fields, map, "workpaper"), _
                                 FieldAt(fields, map, "sample"))
            End If
        End If
    Next i

    Set lo = RequireTbl(T_MEMORY)
    ClearMemoryBody lo
    SizeMemoryRows lo, entries.Count

    If entries.Count > 0 Then
        ReDim arr(1 To entries.Count, 1 To MEMORY_COLUMNS)
        For r = 1 To entries.Count
            item = entries(r)
            For c = 0 To MEMORY_COLUMNS - 1
                arr(r, c + 1) = item(c)
            Next c
        Next r
        ' A code is an identifier: keep the Code column text so CSV codes like
        ' 0100 are written back with their leading zero, not as the number 100.
        With lo.DataBodyRange
            .Columns(ColIdx(lo, "Code")).NumberFormat = "@"
            .Value = arr
        End With
    End If

    LoadMemoryFrom = entries.Count & " remembered code(s) loaded from " & fso.GetFileName(path) & "."
End Function

' --- Merge and lookup plumbing ------------------------------------------

' 1 = a new payee/amount was added, 2 = an existing entry was refreshed or
' corrected, 0 = nothing to do.
Private Function RememberOne(ByVal memo As String, ByVal amount As Double, ByVal code As String, _
                             ByVal trust As Long, ByVal source As String) As Long
    RememberOne = RememberCore(memo, amount, code, trust, source, JobLabel(), _
                               True, False, (source = "Reviewed" Or source = "Manual"))
End Function

' A row read from an old workpaper. Empty amount means payee-level (R5.1), so a
' blank Amount cell is written, never 0. Two codes for one payee in one old
' file are a conflict, not a change of mind, so both rows are kept (R5.4).
Public Function RememberHistory(ByVal payee As String, ByVal code As String, _
                                ByVal fileLabel As String) As Long
    RememberHistory = RememberCore(payee, Empty, code, TRUST_REVIEWED, "History", _
                                   "History: " & fileLabel, False, True, False)
End Function

' The shared body of RememberOne and RememberHistory. amount is a Variant so a
' history row can pass Empty and get a blank Amount cell.
Private Function RememberCore(ByVal memo As String, ByVal amount As Variant, _
                              ByVal code As String, ByVal trust As Long, _
                              ByVal source As String, ByVal job As String, _
                              ByVal sameJobReplaces As Boolean, _
                              ByVal countEveryHit As Boolean, _
                              ByVal forgetConflicts As Boolean) As Long
    Dim lo As ListObject
    Dim i As Long
    Dim key As String
    Dim rowAmount As String
    Dim sameAmount As Boolean
    Dim idx As Long
    Dim blankRow As Long

    Set lo = RequireTbl(T_MEMORY)
    key = UCase$(Trim$(MemoSignature(memo)))
    If Len(key) = 0 Then Exit Function
    code = Trim$(code)
    If Len(code) = 0 Then Exit Function

    ' A person has decided. Any earlier answer for the same payee and amount is
    ' superseded, so a conflict cannot survive the review that settles it.
    If forgetConflicts Then DropConflictingRows lo, key, amount, code

    If DataRows(lo) = 1 Then
        If Len(CellText(lo, 1, "Key")) = 0 Then blankRow = 1
    End If

    For i = 1 To DataRows(lo)
        If UCase$(CellText(lo, i, "Key")) = key Then
            rowAmount = CellText(lo, i, "Amount")
            If IsEmpty(amount) Then
                ' A blank Amount is a payee-level rule, so only a blank row matches.
                sameAmount = (Len(rowAmount) = 0)
            Else
                sameAmount = (Len(rowAmount) = 0)
                If Not sameAmount Then
                    sameAmount = (Abs(Val(Replace(rowAmount, ",", ".")) - amount) <= AMOUNT_TOLERANCE)
                End If
            End If

            If sameAmount Then
                If UCase$(CellText(lo, i, "Code")) = UCase$(code) Then
                    If countEveryHit Then
                        SetCell lo, i, "Uses", CellNum(lo, i, "Uses") + 1
                    ElseIf StrComp(CellText(lo, i, "Workpaper"), job, vbTextCompare) <> 0 Then
                        SetCell lo, i, "Uses", CellNum(lo, i, "Uses") + 1
                    End If
                    ' Provenance is never relabelled: a history row keeps its
                    ' Workpaper and Source, but may still raise Uses and Last Seen.
                    If UCase$(CellText(lo, i, "Source")) <> "HISTORY" Then
                        If trust > CellNum(lo, i, "Trust") Then
                            SetCell lo, i, "Trust", trust
                            SetCell lo, i, "Source", source
                        End If
                        SetCell lo, i, "Workpaper", job
                    End If
                    SetCell lo, i, "Last Seen", Format$(Date, "yyyy-mm-dd")
                    RememberCore = 2
                    Exit Function
                ElseIf sameJobReplaces Then
                    If StrComp(CellText(lo, i, "Workpaper"), job, vbTextCompare) = 0 Then
                        If UCase$(CellText(lo, i, "Source")) <> "HISTORY" Then
                            ' The accountant changed their mind inside the same job: replace it.
                            SetCodeText lo, i, code
                            SetCell lo, i, "Trust", trust
                            SetCell lo, i, "Source", source
                            SetCell lo, i, "Last Seen", Format$(Date, "yyyy-mm-dd")
                            SetCell lo, i, "Sample", Left$(memo, 80)
                            RememberCore = 2
                            Exit Function
                        End If
                    End If
                End If
                ' Different jobs disagree: keep both rows, so Lookup can flag it.
            End If
        End If
    Next i

    If blankRow > 0 Then
        idx = blankRow
    Else
        lo.ListRows.Add
        idx = lo.ListRows.Count
    End If

    SetCell lo, idx, "Key", key
    If IsEmpty(amount) Then
        SetCell lo, idx, "Amount", Empty
    Else
        SetCell lo, idx, "Amount", amount
    End If
    SetCodeText lo, idx, code
    SetCell lo, idx, "Uses", 1
    SetCell lo, idx, "Trust", trust
    SetCell lo, idx, "Source", source
    SetCell lo, idx, "Last Seen", Format$(Date, "yyyy-mm-dd")
    SetCell lo, idx, "Workpaper", job
    SetCell lo, idx, "Sample", Left$(memo, 80)
    RememberCore = 1
End Function

' Delete other codes remembered for the same payee and the same amount. A
' blank Amount is a deliberate "any amount" rule and is left alone; a numeric
' amount only speaks for itself, so only numeric matches are removed.
Private Sub DropConflictingRows(ByVal lo As ListObject, ByVal key As String, _
                            ByVal amount As Double, ByVal keepCode As String)
    Dim i As Long
    Dim rowAmount As String

    For i = DataRows(lo) To 1 Step -1
        If UCase$(CellText(lo, i, "Key")) = key Then
            rowAmount = CellText(lo, i, "Amount")
            If Len(rowAmount) > 0 Then
                If Abs(Val(Replace(rowAmount, ",", ".")) - amount) <= AMOUNT_TOLERANCE Then
                    If UCase$(CellText(lo, i, "Code")) <> UCase$(keepCode) Then
                        On Error Resume Next
                        lo.ListRows(i).Delete
                        If Err.Number <> 0 Then
                            Err.Clear
                            ' Excel will not delete the last row of a table.
                            lo.DataBodyRange.Rows(i).ClearContents
                        End If
                        Err.Clear
                        On Error GoTo 0
                    End If
                End If
            End If
        End If
    Next i
End Sub

Private Function JobLabel() As String
    Dim label As String
    Dim periodEnd As Variant

    label = CfgText("Cfg_ClientName")
    If Len(label) = 0 Then label = ThisWorkbook.Name
    On Error Resume Next
    periodEnd = CfgGet("Cfg_PeriodEnd")
    If IsDate(periodEnd) Then label = label & " " & Format$(CDate(periodEnd), "yyyy-mm-dd")
    Err.Clear
    On Error GoTo 0
    JobLabel = label
End Function

Public Function EnsureMemoryLoaded(Optional ByVal force As Boolean = False) As String
    Dim path As String
    Dim message As String

    If Tbl(T_MEMORY) Is Nothing Then Exit Function
    path = MemoryPath()
    If Len(path) = 0 Then Exit Function

    If loadedOnce And Not force Then
        If StrComp(path, loadedFrom, vbTextCompare) = 0 Then Exit Function
    End If

    loadedOnce = False
    message = LoadMemoryFrom(path)
    loadedFrom = path
    loadedOnce = True
    EnsureMemoryLoaded = message
End Function

Private Sub ClearMemory()
    Dim lo As ListObject
    Set lo = Tbl(T_MEMORY)
    If lo Is Nothing Then Exit Sub
    ClearMemoryBody lo
End Sub

Private Sub ClearMemoryBody(ByVal lo As ListObject)
    On Error Resume Next
    If Not lo.DataBodyRange Is Nothing Then lo.DataBodyRange.ClearContents
    Err.Clear
    On Error GoTo 0
End Sub

Private Sub SizeMemoryRows(ByVal lo As ListObject, ByVal needed As Long)
    If needed < 1 Then needed = 1
    Do While lo.ListRows.Count < needed
        lo.ListRows.Add
    Loop
    Do While lo.ListRows.Count > needed
        lo.ListRows(lo.ListRows.Count).Delete
    Loop
End Sub

' --- Small helpers -------------------------------------------------------

Private Function IsAbsolutePath(ByVal path As String) As Boolean
    If Left$(path, 2) = "\\" Then
        IsAbsolutePath = True
    ElseIf Mid$(path, 2, 1) = ":" Then
        IsAbsolutePath = True
    End If
End Function

Private Function ParentFolder(ByVal path As String) As String
    Dim i As Long
    For i = Len(path) To 1 Step -1
        If Mid$(path, i, 1) = "\" Then
            ParentFolder = Left$(path, i - 1)
            Exit Function
        End If
    Next i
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

Private Function FormatAmount(ByVal value As Variant) As String
    If IsEmpty(value) Then Exit Function
    If IsNull(value) Then Exit Function
    If IsNumeric(value) Then FormatAmount = Trim$(Str$(CDbl(value)))
End Function

Private Function AmountOrBlank(ByVal text As String) As Variant
    Dim v As Double
    text = Trim$(text)
    If Len(text) = 0 Then
        AmountOrBlank = ""
        Exit Function
    End If
    On Error Resume Next
    v = CDbl(text)
    If Err.Number <> 0 Then
        Err.Clear
        ' Written with Str$, so the decimal point is always a dot.
        v = Val(Replace(text, ",", "."))
    End If
    On Error GoTo 0
    AmountOrBlank = v
End Function

Private Function WholeOrZero(ByVal text As String) As Long
    text = Trim$(text)
    If Len(text) = 0 Then Exit Function
    If IsNumeric(text) Then
        WholeOrZero = CLng(Val(Replace(text, ",", ".")))
    Else
        WholeOrZero = CLng(Val(text))
    End If
End Function

Private Function IsHeaderRow(fields() As String) As Boolean
    Dim hasKey As Boolean
    Dim hasCode As Boolean
    Dim i As Long
    For i = LBound(fields) To UBound(fields)
        If LCase$(Trim$(fields(i))) = "key" Then hasKey = True
        If LCase$(Trim$(fields(i))) = "code" Then hasCode = True
    Next i
    IsHeaderRow = hasKey And hasCode
End Function

Private Function ColumnMap(fields() As String) As Object
    Dim map As Object
    Dim i As Long
    Set map = CreateObject("Scripting.Dictionary")
    For i = LBound(fields) To UBound(fields)
        map(LCase$(Trim$(fields(i)))) = i + 1
    Next i
    Set ColumnMap = map
End Function

Private Function FieldAt(fields() As String, ByVal map As Object, ByVal name As String) As String
    Dim idx As Long
    If map Is Nothing Then Exit Function
    If Not map.Exists(name) Then Exit Function
    idx = CLng(map(name))
    If idx < 1 Then Exit Function
    If idx > UBound(fields) + 1 Then Exit Function
    FieldAt = Trim$(fields(idx - 1))
End Function

' Minimal RFC4180: quoted fields, doubled quotes inside them, commas inside
' quotes. Bank memos contain commas, so this cannot be a Split().
Public Function ParseCsvLine(ByVal line As String) As String()
    Dim fields() As String
    Dim field As String
    Dim i As Long
    Dim n As Long
    Dim ch As String
    Dim inQuotes As Boolean

    ReDim fields(0 To 15)
    i = 1
    Do While i <= Len(line)
        ch = Mid$(line, i, 1)
        If inQuotes Then
            If ch = """" Then
                If Mid$(line, i + 1, 1) = """" Then
                    field = field & """"
                    i = i + 1
                Else
                    inQuotes = False
                End If
            Else
                field = field & ch
            End If
        Else
            Select Case ch
                Case """"
                    inQuotes = True
                Case ","
                    fields(n) = field
                    n = n + 1
                    If n > UBound(fields) Then ReDim Preserve fields(0 To n + 15)
                    field = ""
                Case Else
                    field = field & ch
            End Select
        End If
        i = i + 1
    Loop
    fields(n) = field
    ReDim Preserve fields(0 To n)
    ParseCsvLine = fields
End Function

Public Function CsvLine(ByVal values As Variant) As String
    Dim i As Long
    Dim out As String
    For i = LBound(values) To UBound(values)
        If i > LBound(values) Then out = out & ","
        out = out & CsvField(CStr(values(i) & ""))
    Next i
    CsvLine = out
End Function

Private Function CsvField(ByVal value As String) As String
    If InStr(1, value, ",", vbBinaryCompare) > 0 _
       Or InStr(1, value, """", vbBinaryCompare) > 0 _
       Or InStr(1, value, vbCr, vbBinaryCompare) > 0 _
       Or InStr(1, value, vbLf, vbBinaryCompare) > 0 Then
        CsvField = """" & Replace(value, """", """""") & """"
    Else
        CsvField = value
    End If
End Function

' UTF-8 through ADODB when it is available (NZ memos carry macrons), with a
' plain ANSI file fallback so the feature still works on an odd install.
Public Function ReadAllText(ByVal path As String) As String
    Dim stream As Object
    Dim fnum As Integer
    Dim line As String

    On Error Resume Next
    Set stream = CreateObject("ADODB.Stream")
    If Not stream Is Nothing Then
        stream.Type = 2
        stream.Charset = "utf-8"
        stream.Open
        If Err.Number = 0 Then
            stream.LoadFromFile path
            If Err.Number = 0 Then
                ReadAllText = stream.ReadText(-1)
                stream.Close
                If Err.Number = 0 Then Exit Function
            End If
        End If
        Err.Clear
        stream.Close
    End If
    On Error GoTo 0

    fnum = FreeFile
    On Error GoTo Failed
    Open path For Input As #fnum
    Do Until EOF(fnum)
        Line Input #fnum, line
        ReadAllText = ReadAllText & line & vbLf
    Loop
    Close #fnum
    On Error GoTo 0
    Exit Function

Failed:
    On Error GoTo 0
    ReadAllText = ""
End Function

Public Function WriteAllText(ByVal path As String, ByVal text As String) As Boolean
    Dim stream As Object
    Dim fnum As Integer

    On Error Resume Next
    Set stream = CreateObject("ADODB.Stream")
    If Not stream Is Nothing Then
        stream.Type = 2
        stream.Charset = "utf-8"
        stream.Open
        If Err.Number = 0 Then
            stream.WriteText text
            stream.Position = 0
            stream.SaveToFile path, 2
            stream.Close
            If Err.Number = 0 Then
                WriteAllText = True
                Exit Function
            End If
        End If
        Err.Clear
        stream.Close
    End If
    On Error GoTo 0

    fnum = FreeFile
    On Error GoTo Failed
    Open path For Output As #fnum
    Print #fnum, text;
    Close #fnum
    WriteAllText = True
    Exit Function

Failed:
    On Error GoTo 0
End Function
