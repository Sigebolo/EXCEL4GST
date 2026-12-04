Attribute VB_Name = "modGSTW_Import"
Option Explicit

' Bank import. NZ bank exports are not standardised: headers move, dates come
' as 16/05/2025 or 16-Mar-25, amounts carry commas and brackets, and some
' banks split debit/credit. This module normalises all of that before a row is
' allowed into the table, and it refuses a row it has already seen.

Private Const SUMMARY_WORDS As String = "opening balance|closing balance|balance brought forward|" & _
    "balance carried forward|total|subtotal|summary|gst return|amount brought forward"

' Set by the last successful import; the Home button uses it to decide whether
' to chain straight into rules and the workpaper rebuild.
Public LastImportCount As Long

Public Function ImportBankFile(ByVal filePath As String) As String
    Dim ws As Worksheet
    Dim bankTbl As ListObject
    Dim codingTbl As ListObject
    Dim lines() As String
    Dim text As String
    Dim delimiter As String
    Dim headers() As String
    Dim headerRow As Long
    Dim hasHeader As Boolean
    Dim firstDataRow As Long
    Dim n As Long
    Dim i As Long
    Dim fields() As String

    Dim colDate As Long
    Dim colMemo As Long
    Dim colAmount As Long
    Dim colDebit As Long
    Dim colCredit As Long
    Dim colBalance As Long

    Dim ids() As String
    Dim dates() As Date
    Dim memos() As String
    Dim amounts() As Double
    Dim balances() As Double
    Dim fingerprints() As String

    Dim occurrences As Object
    Dim base As String
    Dim legacyBase As String
    Dim occurrence As Long

    Dim accepted As Long
    Dim duplicates As Long
    Dim skipped As Long
    Dim total As Long
    Dim serial As Long
    Dim txId As String
    Dim memo As String

    Set ws = RequireSheet(SHEET_BANK)
    Set bankTbl = RequireTbl(T_TX)
    Set codingTbl = RequireTbl(T_CODING)

    text = ReadTextFile(filePath)
    If Len(text) = 0 Then
        Err.Raise vbObjectError + 2001, "modGSTW_Import", "The file is empty: " & filePath
    End If

    If Left$(text, 1) = ChrW(&HFEFF) Then text = Mid$(text, 2)
    text = Replace(Replace(text, vbCrLf, vbLf), vbCr, vbLf)
    lines = Split(text, vbLf)
    If UBound(lines) < 0 Then
        Err.Raise vbObjectError + 2002, "modGSTW_Import", "The file has no lines."
    End If

    delimiter = DetectDelimiter(lines)

    ' Header row: the first line that looks like a transaction header. Bank
    ' exports sometimes lead with account-name bunting; skipping two lines of
    ' it is not a reason to fail.
    headerRow = FindHeaderRow(lines, delimiter)
    hasHeader = (headerRow >= 0)
    If hasHeader Then
        headers = SplitLine(lines(headerRow), delimiter)
    Else
        headerRow = 0
        headers = SplitLine(lines(0), delimiter)
    End If

    colDate = FindColumn(headers, "date,transaction date,txn date,processed date,value date,posted date,posting date")
    colMemo = FindColumn(headers, "memo,description,details,particulars,reference,narrative,payee,transaction,other party")
    colAmount = FindColumn(headers, "amount,transaction amount,value,net amount")
    colDebit = FindColumn(headers, "debit,withdrawal,withdrawals,money out,paid out,dr")
    colCredit = FindColumn(headers, "credit,deposit,deposits,money in,paid in,cr")
    colBalance = FindColumn(headers, "balance,running balance,closing balance,ledger balance")

    If Not hasHeader Then
        ' No header at all: use the ANZ/Westpac positional shape - but only if
        ' the first line really looks like a transaction row, never a title.
        If UBound(SplitLine(lines(0), delimiter)) < 2 Then
            Err.Raise vbObjectError + 2007, "modGSTW_Import", _
                "No header row was found in the first 30 lines, and the first line does not " & _
                "look like a transaction row. Export the statement as CSV and try again."
        End If
        colDate = 1
        colMemo = 2
        colAmount = 3
        colBalance = 4
    End If

    If colDate = 0 Or colMemo = 0 Then
        Err.Raise vbObjectError + 2003, "modGSTW_Import", _
            "Could not find a date column and a description column in the header. " & _
            "The first row was: " & Join(SplitLine(lines(0), delimiter), " | ")
    End If
    If colAmount = 0 And colDebit = 0 And colCredit = 0 Then
        Err.Raise vbObjectError + 2004, "modGSTW_Import", _
            "Could not find an amount column, or debit and credit columns, in the header."
    End If

    ' No header: lines(0) is the first transaction, not a header to skip.
    firstDataRow = IIf(hasHeader, headerRow + 1, 0)

    ' Existing fingerprints: an import must never double-count a line. Rows
    ' written before occurrence numbers existed have no "#n" suffix, so read
    ' them as occurrence 1.
    Dim seen As Object
    Set seen = CreateObject("Scripting.Dictionary")
    ' Fingerprints written before V3 used an ASCII-only memo rule. Keep a
    ' snapshot of the stored rows so a legacy hash can still be recognised,
    ' without letting a newly accepted row hide a later line in this file.
    Dim legacyStored As Object
    Set legacyStored = CreateObject("Scripting.Dictionary")
    Dim existing As Long
    For existing = 1 To DataRows(bankTbl)
        Dim fp As String
        fp = CellText(bankTbl, existing, "Fingerprint")
        If Len(fp) > 0 Then
            If InStr(fp, "#") = 0 Then fp = fp & "#1"
            seen(fp) = True
            legacyStored(fp) = True
        End If
    Next existing

    ' Identical real lines are told apart by how often the base fingerprint has
    ' already appeared in this file: the first is "#1", the second "#2", ...
    Set occurrences = CreateObject("Scripting.Dictionary")
    serial = NextTransactionSerial(bankTbl)

    total = UBound(lines) - firstDataRow + 1
    If total < 1 Then
        Err.Raise vbObjectError + 2005, "modGSTW_Import", "The file has a header but no transaction lines."
    End If

    ReDim ids(1 To total)
    ReDim dates(1 To total)
    ReDim memos(1 To total)
    ReDim amounts(1 To total)
    ReDim balances(1 To total)
    ReDim fingerprints(1 To total)

    For i = firstDataRow To UBound(lines)
        If Len(Trim$(lines(i))) > 0 Then
            fields = SplitLine(lines(i), delimiter)
            memo = FieldAt(fields, colMemo)

            If Not IsSummaryLine(memo) Then
                Dim parsedDate As Date
                parsedDate = ParseDateToken(FieldAt(fields, colDate))
                If parsedDate > 0 Then
                    Dim amount As Double
                    amount = ParseAmount(FieldAt(fields, colAmount))
                    If colAmount = 0 Then
                        ' Some exports already sign the Debit column; money out
                        ' is negative either way.
                        amount = Abs(ParseAmount(FieldAt(fields, colCredit))) - Abs(ParseAmount(FieldAt(fields, colDebit)))
                    End If
                    Dim balance As Double
                    balance = ParseAmount(FieldAt(fields, colBalance))

                    Dim fingerprint As String
                    base = FingerprintOf(parsedDate, memo, amount, balance)
                    legacyBase = FingerprintOfLegacy(parsedDate, memo, amount, balance)
                    If occurrences.Exists(base) Then
                        occurrence = occurrences(base) + 1
                    Else
                        occurrence = 1
                    End If
                    occurrences(base) = occurrence
                    fingerprint = base & "#" & CStr(occurrence)

                    If seen.Exists(fingerprint) Or _
                       legacyStored.Exists(legacyBase) Or _
                       legacyStored.Exists(legacyBase & "#" & CStr(occurrence)) Then
                        duplicates = duplicates + 1
                    Else
                        accepted = accepted + 1
                        serial = serial + 1
                        txId = "TX" & Format$(serial, "00000")
                        ids(accepted) = txId
                        dates(accepted) = parsedDate
                        memos(accepted) = memo
                        amounts(accepted) = Round(amount, 2)
                        balances(accepted) = Round(balance, 2)
                        fingerprints(accepted) = fingerprint
                        seen(fingerprint) = True
                    End If
                Else
                    skipped = skipped + 1
                End If
            Else
                skipped = skipped + 1
            End If
        End If
    Next i

    If accepted = 0 Then
        LastImportCount = 0
        ImportBankFile = "Imported 0 transactions." & vbCrLf & _
                         duplicates & " duplicate line(s) skipped, " & skipped & " line(s) not a transaction." & vbCrLf & _
                         "No rows were added."
        Exit Function
    End If

    PurgeBlankRows bankTbl, "ID"
    PurgeBlankRows codingTbl, "Tx ID"

    WriteBankRows ws, bankTbl, accepted, ids, dates, memos, amounts, balances, _
                  FileNameOf(filePath), fingerprints
    WriteCodingRows codingTbl, accepted, ids, dates, memos, amounts

    LastImportCount = accepted
    Recalculate
    AuditLog "Import", "Imported " & accepted & " of " & total & " lines from " & FileNameOf(filePath) & _
             " (" & duplicates & " duplicates, " & skipped & " skipped)", fingerprints(1)

    ImportBankFile = "Imported " & accepted & " transactions from " & FileNameOf(filePath) & "." & vbCrLf & _
                     duplicates & " duplicate line(s) skipped, " & skipped & " line(s) that are not transactions." & vbCrLf & _
                     "Next: run Auto-code with rules."
End Function

' --- File reading -------------------------------------------------------

Private Function ReadTextFile(ByVal filePath As String) As String
    Dim stream As Object
    On Error GoTo Fallback

    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2           ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.LoadFromFile filePath
    ReadTextFile = stream.ReadText(-1)   ' adReadAll
    stream.Close
    Exit Function

Fallback:
    On Error GoTo Fail
    Dim fnum As Integer
    fnum = FreeFile
    Open filePath For Binary As #fnum
    ReadTextFile = Input$(LOF(fnum), fnum)
    Close #fnum
    Exit Function

Fail:
    Err.Raise vbObjectError + 2006, "modGSTW_Import", "Could not read " & filePath & ": " & Err.Description
End Function

Private Function FileNameOf(ByVal filePath As String) As String
    Dim p As Long
    p = InStrRev(filePath, "\")
    FileNameOf = Mid$(filePath, p + 1)
End Function

' --- CSV shape ----------------------------------------------------------

Private Function DetectDelimiter(ByRef lines() As String) As String
    Dim candidates As Variant
    Dim best As String
    Dim i As Long
    Dim j As Long
    Dim fields As Long
    Dim scanned As Long
    Dim score As Long
    Dim bestScore As Long
    Dim totalFields As Long
    Dim bestFields As Long
    Dim parts() As String

    ' Score each candidate over the first ten non-empty lines, not just the
    ' first one: a semicolon export with a title line above the header would
    ' otherwise be read as a comma file and fail on the header.
    candidates = Array(",", ";", vbTab, "|")
    best = ","
    For j = LBound(candidates) To UBound(candidates)
        score = 0
        totalFields = 0
        scanned = 0
        For i = 0 To UBound(lines)
            If Len(Trim$(lines(i))) > 0 Then
                parts = SplitLine(lines(i), CStr(candidates(j)))
                fields = UBound(parts) + 1
                If fields >= 3 Then score = score + 1
                totalFields = totalFields + fields
                scanned = scanned + 1
                If scanned >= 10 Then Exit For
            End If
        Next i
        If score > bestScore Or (score = bestScore And totalFields > bestFields) Then
            bestScore = score
            bestFields = totalFields
            best = CStr(candidates(j))
        End If
    Next j
    DetectDelimiter = best
End Function

Public Function SplitLine(ByVal line As String, ByVal delimiter As String) As String()
    Dim out() As String
    Dim buffer As String
    Dim inQuotes As Boolean
    Dim i As Long
    Dim ch As String

    ReDim out(0 To 0)
    inQuotes = False

    For i = 1 To Len(line)
        ch = Mid$(line, i, 1)
        If ch = """" Then
            If inQuotes Then
                If Mid$(line, i + 1, 1) = """" Then
                    buffer = buffer & """"
                    i = i + 1
                Else
                    inQuotes = False
                End If
            Else
                inQuotes = True
            End If
        ElseIf Not inQuotes And Mid$(line, i, Len(delimiter)) = delimiter Then
            out(UBound(out)) = Trim$(buffer)
            buffer = ""
            ReDim Preserve out(0 To UBound(out) + 1)
            i = i + Len(delimiter) - 1
        Else
            buffer = buffer & ch
        End If
    Next i
    out(UBound(out)) = Trim$(buffer)
    SplitLine = out
End Function

Private Function FindHeaderRow(ByRef lines() As String, ByVal delimiter As String) As Long
    Dim i As Long
    Dim limit As Long
    Dim fields() As String
    Dim dates As Long
    Dim memos As Long
    Dim amounts As Long

    limit = UBound(lines)
    ' Statements can carry a block of account bunting; ten lines was too tight.
    If limit > 29 Then limit = 29

    For i = 0 To limit
        If Len(Trim$(lines(i))) > 0 Then
            fields = SplitLine(lines(i), delimiter)
            dates = FindColumn(fields, "date,transaction date,txn date,processed date,value date,posted date")
            memos = FindColumn(fields, "memo,description,details,particulars,reference,narrative,payee,transaction")
            amounts = FindColumn(fields, "amount,transaction amount,value,net amount,debit,credit,money in,money out")
            If dates > 0 And memos > 0 And amounts > 0 Then
                FindHeaderRow = i
                Exit Function
            End If
        End If
    Next i
    FindHeaderRow = -1
End Function

Private Function FindColumn(ByRef headers() As String, ByVal synonyms As String) As Long
    Dim list As Variant
    Dim i As Long
    Dim h As Long

    list = Split(synonyms, ",")
    For i = LBound(list) To UBound(list)
        For h = LBound(headers) To UBound(headers)
            If StrComp(Trim$(headers(h)), Trim$(CStr(list(i))), vbTextCompare) = 0 Then
                FindColumn = h + 1
                Exit Function
            End If
        Next h
    Next i
    FindColumn = 0
End Function

Private Function FieldAt(ByRef fields() As String, ByVal oneBasedIndex As Long) As String
    If oneBasedIndex < 1 Then Exit Function
    If oneBasedIndex - 1 > UBound(fields) Then Exit Function
    FieldAt = fields(oneBasedIndex - 1)
End Function

Private Function IsSummaryLine(ByVal memo As String) As Boolean
    Dim words As Variant
    Dim i As Long
    Dim padded As String

    If Len(Trim$(memo)) = 0 Then Exit Function
    ' Whole words only: "TOTALENERGIES" is a fuel station, not a total line.
    padded = " " & LCase$(Trim$(memo)) & " "
    words = Split(SUMMARY_WORDS, "|")
    For i = LBound(words) To UBound(words)
        If InStr(1, padded, " " & CStr(words(i)) & " ", vbTextCompare) > 0 Then
            IsSummaryLine = True
            Exit Function
        End If
    Next i
End Function

' --- Values -------------------------------------------------------------

Public Function ParseDateToken(ByVal token As String) As Date
    Dim cleaned As String
    Dim parts() As String
    Dim a As String
    Dim b As String
    Dim c As String
    Dim y As Long
    Dim m As Long
    Dim d As Long
    Dim order As String

    cleaned = Trim$(token)
    If Len(cleaned) = 0 Then Exit Function

    ' Drop a time part ("2025-05-16 00:00:00", "2025-05-16T00:00:00"). Only
    ' strip the T when the token really carries a time, or "16-OCT-25" loses
    ' everything from the T in OCT.
    If InStr(1, cleaned, "T") > 0 And InStr(1, cleaned, ":") > 0 Then cleaned = Split(cleaned, "T")(0)
    If InStr(1, cleaned, ":") > 0 Then cleaned = Trim$(Split(cleaned, " ")(0))

    cleaned = Replace(cleaned, ".", "/")
    cleaned = Replace(cleaned, "-", "/")
    cleaned = Replace(cleaned, vbTab, "/")
    cleaned = Replace(cleaned, "  ", "/")
    cleaned = Replace(cleaned, " ", "/")
    Do While InStr(cleaned, "//") > 0
        cleaned = Replace(cleaned, "//", "/")
    Loop

    parts = Split(cleaned, "/")

    ' Some exports carry no year on the line ("16-Mar"); the period in Setup is
    ' the only sensible year to use.
    If UBound(parts) = 1 Then
        If MonthFromName(parts(1)) > 0 Then
            d = Val(parts(0))
            m = MonthFromName(parts(1))
            y = PeriodYear()
        Else
            Exit Function
        End If
        If d >= 1 And d <= 31 Then ParseDateToken = SafeDate(y, m, d)
        Exit Function
    End If

    If UBound(parts) < 2 Then Exit Function

    a = parts(0)
    b = parts(1)
    c = parts(2)

    If Len(a) = 4 Then
        y = Val(a): m = Val(b): d = Val(c)
    ElseIf Len(c) = 4 Or Len(c) = 2 Then
        If MonthFromName(b) > 0 Then
            d = Val(a): m = MonthFromName(b): y = Val(c)
        ElseIf MonthFromName(a) > 0 Then
            m = MonthFromName(a): d = Val(b): y = Val(c)
        Else
            order = UCase$(CfgText("Cfg_DateOrder"))
            If order = "MDY" Then
                m = Val(a): d = Val(b)
            ElseIf order = "DMY" Then
                d = Val(a): m = Val(b)
            ElseIf Val(a) > 12 Then
                d = Val(a): m = Val(b)
            ElseIf Val(b) > 12 Then
                m = Val(a): d = Val(b)
            Else
                d = Val(a): m = Val(b)   ' NZ default
            End If
            y = Val(c)
        End If
    Else
        Exit Function
    End If

    If y < 100 Then
        If y < 70 Then y = y + 2000 Else y = y + 1900
    End If

    If y < 1900 Or y > 2200 Then Exit Function
    If m < 1 Or m > 12 Then Exit Function
    If d < 1 Or d > 31 Then Exit Function

    ParseDateToken = SafeDate(y, m, d)
End Function

Private Function SafeDate(ByVal y As Long, ByVal m As Long, ByVal d As Long) As Date
    On Error GoTo BadDate
    SafeDate = DateSerial(y, m, d)
    If Day(SafeDate) <> d Or Month(SafeDate) <> m Then SafeDate = 0
    Exit Function
BadDate:
    SafeDate = 0
End Function

Private Function PeriodYear() As Long
    Dim periodEnd As Date
    periodEnd = CfgDate("Cfg_PeriodEnd")
    If periodEnd > 0 Then
        PeriodYear = Year(periodEnd)
    Else
        PeriodYear = Year(Date)
    End If
End Function

Private Function MonthFromName(ByVal token As String) As Long
    Dim names As Variant
    Dim i As Long
    Dim probe As String

    names = Array("jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec")
    probe = LCase$(Left$(Trim$(token), 3))
    For i = LBound(names) To UBound(names)
        If probe = CStr(names(i)) Then
            MonthFromName = i + 1
            Exit Function
        End If
    Next i
End Function

Public Function ParseAmount(ByVal token As String) As Double
    Dim s As String
    Dim negative As Boolean
    Dim i As Long
    Dim ch As String
    Dim filtered As String
    Dim seenDot As Boolean

    s = Trim$(token)
    If Len(s) = 0 Then Exit Function
    s = Replace(s, Chr$(160), " ")

    If Left$(s, 1) = "(" And Right$(s, 1) = ")" Then
        negative = True
        s = Mid$(s, 2, Len(s) - 2)
    End If
    If Right$(s, 1) = "-" Then
        negative = True
        s = Left$(s, Len(s) - 1)
    End If
    If Left$(s, 1) = "-" Then
        negative = True
        s = Mid$(s, 2)
    End If

    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then
            filtered = filtered & ch
        ElseIf ch = "." And Not seenDot Then
            filtered = filtered & ch
            seenDot = True
        End If
    Next i

    If Len(filtered) = 0 Or filtered = "." Then Exit Function
    ParseAmount = CDbl(filtered)
    If negative Then ParseAmount = -ParseAmount
End Function

Private Function FingerprintOf(ByVal d As Date, ByVal memo As String, ByVal amount As Double, _
                               ByVal balance As Double) As String
    Dim key As String
    key = Format$(d, "yyyymmdd") & "|" & NormaliseMemo(memo) & "|" & _
          Format$(amount, "0.00") & "|" & Format$(balance, "0.00")
    FingerprintOf = SimpleHash(key)
End Function

' The hash a pre-V3 workbook stored for this line. New rows still use
' FingerprintOf, but a re-import has to recognise the old hash as the same line.
Private Function FingerprintOfLegacy(ByVal d As Date, ByVal memo As String, ByVal amount As Double, _
                                     ByVal balance As Double) As String
    Dim key As String
    key = Format$(d, "yyyymmdd") & "|" & NormaliseMemoLegacy(memo) & "|" & _
          Format$(amount, "0.00") & "|" & Format$(balance, "0.00")
    FingerprintOfLegacy = SimpleHash(key)
End Function

' Frozen copy of the pre-V3 ASCII-only memo rule, used only to recognise
' fingerprints and memory keys written by older workbooks. Do not change it.
Public Function NormaliseMemoLegacy(ByVal memo As String) As String
    Dim i As Long
    Dim ch As String
    Dim out As String
    Dim lastSpace As Boolean

    memo = UCase$(Trim$(memo))
    For i = 1 To Len(memo)
        ch = Mid$(memo, i, 1)
        If (ch >= "A" And ch <= "Z") Or (ch >= "0" And ch <= "9") Then
            out = out & ch
            lastSpace = False
        ElseIf Not lastSpace Then
            out = out & " "
            lastSpace = True
        End If
    Next i
    NormaliseMemoLegacy = Trim$(out)
End Function

Public Function NormaliseMemo(ByVal memo As String) As String
    Dim i As Long
    Dim ch As String
    Dim code As Long
    Dim out As String
    Dim folded As String
    Dim lastSpace As Boolean

    memo = Trim$(memo)
    For i = 1 To Len(memo)
        ch = Mid$(memo, i, 1)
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
            lastSpace = False
        ElseIf (ch >= "A" And ch <= "Z") Or (ch >= "a" And ch <= "z") Or (ch >= "0" And ch <= "9") Then
            out = out & UCase$(ch)
            lastSpace = False
        ElseIf (AscW(ch) > 127 Or code > 32767) And IsLetterCode(code) Then
            out = out & UCase$(ch)
            lastSpace = False
        ElseIf Not lastSpace Then
            out = out & " "
            lastSpace = True
        End If
    Next i
    NormaliseMemo = Trim$(out)
End Function

Private Function IsLetterCode(ByVal code As Long) As Boolean
    Select Case code
        Case &HC0 To &HD6, &HD8 To &HF6, &HF8 To &H2AF
            IsLetterCode = True
        Case &H370 To &H37D, &H37F To &H3FF
            IsLetterCode = True
        Case &H400 To &H4FF
            IsLetterCode = True
        Case &H531 To &H556, &H561 To &H587
            IsLetterCode = True
        Case &H900 To &H97F
            IsLetterCode = True
        Case &H1E00 To &H1EFF
            IsLetterCode = True
        Case &H3041 To &H3096, &H30A1 To &H30FA, &H30FC To &H30FF
            IsLetterCode = True
        Case &H3400 To &H4DBF
            IsLetterCode = True
        Case &H4E00 To &H9FFF
            IsLetterCode = True
        Case &HAC00 To &HD7AF
            IsLetterCode = True
        Case &HF900 To &HFAFF
            IsLetterCode = True
        Case &H20000 To &H2FA1F
            IsLetterCode = True
    End Select
End Function

Private Function NextTransactionSerial(ByVal lo As ListObject) As Long
    Dim i As Long
    Dim current As String
    Dim highest As Long

    For i = 1 To DataRows(lo)
        current = CellText(lo, i, "ID")
        If Left$(current, 2) = "TX" Then
            If Val(Mid$(current, 3)) > highest Then highest = Val(Mid$(current, 3))
        End If
    Next i
    NextTransactionSerial = highest
End Function

' --- Table writes -------------------------------------------------------

Private Sub WriteBankRows(ByVal ws As Worksheet, ByVal lo As ListObject, ByVal n As Long, _
                          ByRef ids() As String, ByRef dates() As Date, ByRef memos() As String, _
                          ByRef amounts() As Double, ByRef balances() As Double, _
                          ByVal source As String, ByRef fingerprints() As String)
    Dim existing As Long
    Dim firstRow As Long
    Dim i As Long
    Dim values() As Variant

    existing = AppendableRows(lo, "ID")
    lo.Resize lo.Range.Resize(existing + n + 1, lo.ListColumns.Count)
    firstRow = lo.Range.Row + 1 + existing

    ReDim values(1 To n, 1 To 1)
    For i = 1 To n
        values(i, 1) = ids(i)
    Next i
    ws.Cells(firstRow, RequireCol(lo, "ID")).Resize(n, 1).Value = values

    For i = 1 To n
        values(i, 1) = dates(i)
    Next i
    ws.Cells(firstRow, RequireCol(lo, "Date")).Resize(n, 1).Value = values
    ws.Cells(firstRow, RequireCol(lo, "Date")).Resize(n, 1).NumberFormat = "dd mmm yyyy"

    For i = 1 To n
        values(i, 1) = memos(i)
    Next i
    ws.Cells(firstRow, RequireCol(lo, "Memo")).Resize(n, 1).Value = values

    For i = 1 To n
        values(i, 1) = amounts(i)
    Next i
    ws.Cells(firstRow, RequireCol(lo, "Amount")).Resize(n, 1).Value = values
    ws.Cells(firstRow, RequireCol(lo, "Amount")).Resize(n, 1).NumberFormat = "#,##0.00;[Red](#,##0.00)"

    For i = 1 To n
        values(i, 1) = balances(i)
    Next i
    ws.Cells(firstRow, RequireCol(lo, "Balance")).Resize(n, 1).Value = values
    ws.Cells(firstRow, RequireCol(lo, "Balance")).Resize(n, 1).NumberFormat = "#,##0.00;[Red](#,##0.00)"

    For i = 1 To n
        values(i, 1) = source
    Next i
    ws.Cells(firstRow, RequireCol(lo, "Source")).Resize(n, 1).Value = values

    For i = 1 To n
        values(i, 1) = fingerprints(i)
    Next i
    ws.Cells(firstRow, RequireCol(lo, "Fingerprint")).Resize(n, 1).Value = values
    ws.Cells(firstRow, RequireCol(lo, "Fingerprint")).Resize(n, 1).NumberFormat = "@"

    For i = 1 To n
        values(i, 1) = Now
    Next i
    ws.Cells(firstRow, RequireCol(lo, "Imported")).Resize(n, 1).Value = values
    ws.Cells(firstRow, RequireCol(lo, "Imported")).Resize(n, 1).NumberFormat = "yyyy-mm-dd hh:mm"
End Sub

Private Sub WriteCodingRows(ByVal lo As ListObject, ByVal n As Long, _
                            ByRef ids() As String, ByRef dates() As Date, _
                            ByRef memos() As String, ByRef amounts() As Double)
    Dim ws As Worksheet
    Dim existing As Long
    Dim firstRow As Long
    Dim i As Long
    Dim values() As Variant

    Set ws = lo.Parent
    existing = AppendableRows(lo, "Tx ID")
    lo.Resize lo.Range.Resize(existing + n + 1, lo.ListColumns.Count)
    firstRow = lo.Range.Row + 1 + existing

    ReDim values(1 To n, 1 To 1)
    For i = 1 To n
        values(i, 1) = ids(i)
    Next i
    ws.Cells(firstRow, RequireCol(lo, "Tx ID")).Resize(n, 1).Value = values

    For i = 1 To n
        values(i, 1) = dates(i)
    Next i
    ws.Cells(firstRow, RequireCol(lo, "Date")).Resize(n, 1).Value = values
    ws.Cells(firstRow, RequireCol(lo, "Date")).Resize(n, 1).NumberFormat = "dd mmm yyyy"

    For i = 1 To n
        values(i, 1) = memos(i)
    Next i
    ws.Cells(firstRow, RequireCol(lo, "Memo")).Resize(n, 1).Value = values

    For i = 1 To n
        values(i, 1) = amounts(i)
    Next i
    ws.Cells(firstRow, RequireCol(lo, "Amount")).Resize(n, 1).Value = values
    ws.Cells(firstRow, RequireCol(lo, "Amount")).Resize(n, 1).NumberFormat = "#,##0.00;[Red](#,##0.00)"

    For i = 1 To n
        values(i, 1) = "Uncoded"
    Next i
    ws.Cells(firstRow, RequireCol(lo, "Status")).Resize(n, 1).Value = values

    ' The calculated columns carry the chart lookup and the GST arithmetic.
    ' They are written per row so a code can never be typed against stale
    ' formulas, and the GST101 boxes can never read a manually pasted number.
    ws.Cells(firstRow, RequireCol(lo, "Account")).Resize(n, 1).Formula = _
        "=IFERROR(VLOOKUP([@Code],tblCOA[[Code]:[Account]],2,FALSE),"""")"
    ws.Cells(firstRow, RequireCol(lo, "Type")).Resize(n, 1).Formula = _
        "=IFERROR(VLOOKUP([@Code],tblCOA[[Code]:[Type]],3,FALSE),"""")"
    ws.Cells(firstRow, RequireCol(lo, "GST Treatment")).Resize(n, 1).Formula = _
        "=IFERROR(VLOOKUP([@Code],tblCOA[[Code]:[GST Treatment]],4,FALSE),"""")"
    ws.Cells(firstRow, RequireCol(lo, "Taxable")).Resize(n, 1).Formula = _
        "=IF(OR([@[GST Treatment]]=""Standard"",[@[GST Treatment]]=""Standard 50%""),""Yes"",""No"")"
    ws.Cells(firstRow, RequireCol(lo, "GST")).Resize(n, 1).Formula = _
        "=IF(OR([@Amount]="""",[@Code]=""""),0,IF([@Taxable]=""Yes"",IF([@[GST Treatment]]=""Standard 50%""," & _
        "ROUND(([@Amount]-[@Amount]/(1+Cfg_GSTRate))*0.5,2),ROUND([@Amount]-[@Amount]/(1+Cfg_GSTRate),2)),0))"
    ws.Cells(firstRow, RequireCol(lo, "Net")).Resize(n, 1).Formula = "=[@Amount]-[@GST]"

    ws.Cells(firstRow, RequireCol(lo, "Amount")).Resize(n, 1).NumberFormat = "#,##0.00;[Red](#,##0.00)"
    ws.Cells(firstRow, RequireCol(lo, "GST")).Resize(n, 1).NumberFormat = "#,##0.00;[Red](#,##0.00)"
    ws.Cells(firstRow, RequireCol(lo, "Net")).Resize(n, 1).NumberFormat = "#,##0.00;[Red](#,##0.00)"
End Sub
