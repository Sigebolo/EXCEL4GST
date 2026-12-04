Attribute VB_Name = "modGSTW_Rules"
Option Explicit

' Deterministic coding. The model is the fallback, never the first move:
' 1. a payee already coded in this workbook, with the same amount, is coded the
'    same way (memory, highest confidence);
' 2. the same payee is coded the same way (memory);
' 3. otherwise the memory file written by earlier workpapers is asked: a payee
'    the accountant already coded is coded the same way, with an exact amount
'    scoring higher than the payee alone;
' 4. otherwise the chart keywords are scored, whole words only, and the most
'    specific account wins.
' Anything the rules cannot separate stays uncoded for the LLM or the
' accountant. Every result carries its Method, so a reviewer can tell a proof
' from a guess - Memory means this workbook, Learned means an earlier job.

Public Function AutoCode() As String
    Dim coding As ListObject
    Dim coa As ListObject
    Dim i As Long
    Dim codedByMemory As Long
    Dim codedByLearned As Long
    Dim codedByRule As Long
    Dim leftUncoded As Long
    Dim memo As String
    Dim amount As Double
    Dim suggestion As String
    Dim confidence As Double
    Dim reason As String
    Dim status As String
    Dim method As String
    Dim memory As Object
    Dim exactMemory As Object
    Dim chart As Object
    Dim judgement As Object
    Dim signature As String
    Dim legacySignature As String

    Set coding = RequireTbl(T_CODING)
    Set coa = RequireTbl(T_COA)

    Set memory = BuildMemory(coding, False)
    Set exactMemory = BuildMemory(coding, True)
    Set chart = BuildChart(coa)
    Set judgement = BuildJudgement(coa)

    ' Load the codes earlier workpapers taught us, once per session.
    EnsureMemoryLoaded

    Say "Scoring " & DataRows(coding) & " rows against the chart..."

    For i = 1 To DataRows(coding)
        If Len(CellText(coding, i, "Tx ID")) > 0 Then
            If UCase$(CellText(coding, i, "Method")) <> "MANUAL" And _
               Len(CellText(coding, i, "Reviewed By")) = 0 And _
               (CellText(coding, i, "Status") = "Uncoded" Or Len(CellText(coding, i, "Code")) = 0) Then
                memo = CellText(coding, i, "Memo")
                amount = CellNum(coding, i, "Amount")
                signature = MemoSignature(memo)
                legacySignature = MemoSignatureLegacy(memo)

                suggestion = ""
                confidence = 0
                reason = ""
                method = ""

                If exactMemory.Exists(signature & "|" & Format$(amount, "0.00")) Then
                    suggestion = CStr(exactMemory(signature & "|" & Format$(amount, "0.00")))
                    confidence = 0.98
                    reason = "Same payee and amount coded earlier in this workbook"
                    method = "Memory"
                ElseIf memory.Exists(signature) Then
                    suggestion = CStr(memory(signature))
                    confidence = 0.94
                    reason = "Same payee coded earlier in this workbook"
                    method = "Memory"
                Else
                    ' What previous workpapers decided for this payee.
                    suggestion = LearnedCode(signature, amount, confidence, reason, legacySignature)
                    If Len(suggestion) > 0 Then
                        method = "Learned"
                    Else
                        ScoreChart chart, memo, amount, suggestion, confidence, reason
                        If Len(suggestion) > 0 Then method = "Rule"
                    End If
                End If

                ' Memory and learned codes come from files shared across jobs.
                ' A code this chart does not have (an account added in another
                ' workbook) would land with a blank Account and miss GST101:
                ' leave the row uncoded and say why.
                If Len(suggestion) > 0 And (method = "Memory" Or method = "Learned") Then
                    If Not chart.Exists(suggestion) Then
                        SetCell coding, i, "Reason", "Learned code " & suggestion & _
                                " is not in this workbook's chart - add it on COA or choose another code"
                        suggestion = ""
                        method = ""
                    End If
                End If

                If Len(suggestion) > 0 Then
                    status = "Coded"
                    If confidence < CfgNum("Cfg_MinConfidence") Then status = "Review"
                    ' A chart keyword is only a guess for accounts that need the
                    ' accountant's call; memory and learned codes are evidence.
                    If method = "Rule" Then
                        If judgement.Exists(suggestion) Then
                            status = "Review"
                            reason = "Accountant decides: " & CStr(judgement(suggestion)) & _
                                     " (business or private?)"
                        End If
                    End If
                    SetCodeText coding, i, suggestion
                    SetCell coding, i, "Method", method
                    SetCell coding, i, "Confidence", confidence
                    SetCell coding, i, "Reason", reason
                    SetCell coding, i, "Status", status
                    If method = "Memory" Then
                        codedByMemory = codedByMemory + 1
                    ElseIf method = "Learned" Then
                        codedByLearned = codedByLearned + 1
                    Else
                        codedByRule = codedByRule + 1
                    End If
                Else
                    leftUncoded = leftUncoded + 1
                End If
            End If
        End If
    Next i

    Recalculate
    AuditLog "Auto-code", codedByMemory & " by payee memory, " & codedByLearned & _
             " from earlier workpapers, " & codedByRule & _
             " by chart keyword, " & leftUncoded & " left for the LLM or review"

    AutoCode = "Rules coded " & (codedByMemory + codedByLearned + codedByRule) & " row(s)." & vbCrLf & _
               "  " & codedByMemory & " from a payee already coded in this workbook" & vbCrLf & _
               "  " & codedByLearned & " from a code an earlier workpaper learned" & vbCrLf & _
               "  " & codedByRule & " from chart keywords" & vbCrLf & _
               "  " & leftUncoded & " still uncoded" & vbCrLf & vbCrLf & _
               "Next: LLM code for the leftovers, or code them by hand."
End Function

' A payee signature: letters and digits only, so "BUNNINGS 4835****1088" and
' "Bunnings-9518" do not become two different suppliers.
Public Function MemoSignature(ByVal memo As String) As String
    MemoSignature = SignatureFromNormalised(NormaliseMemo(memo))
End Function

' The signature a pre-V3 workbook used for the same memo. Memory keys written
' with the old ASCII rule still have to match, without rewriting the rows.
Public Function MemoSignatureLegacy(ByVal memo As String) As String
    MemoSignatureLegacy = SignatureFromNormalised(NormaliseMemoLegacy(memo))
End Function

Private Function SignatureFromNormalised(ByVal normal As String) As String
    Dim tokens() As String
    Dim i As Long
    Dim out As String

    tokens = Split(normal, " ")
    ' First three tokens carry the supplier on a bank line; the rest are card
    ' numbers, times and reference junk.
    For i = LBound(tokens) To UBound(tokens)
        If Len(tokens(i)) > 0 And i < 3 Then
            If Len(out) > 0 Then out = out & " "
            out = out & tokens(i)
        End If
    Next i
    SignatureFromNormalised = Left$(out, 40)
End Function

' WithIncludeAmount = True keys the memory by payee and exact amount, which
' catches a standing order and a subscription without coding the same
' supplier's one-off purchase with the subscription account.
Private Function BuildMemory(ByVal coding As ListObject, ByVal withAmount As Boolean) As Object
    Dim dict As Object
    Dim i As Long
    Dim code As String
    Dim signature As String
    Dim key As String

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = 1 ' TextCompare

    For i = 1 To DataRows(coding)
        ' Only a settled row may teach the next one. A Review row, an LLM
        ' answer below the confidence bar or an ambiguous keyword tie must not
        ' come back as a confident "same payee" code.
        If CellText(coding, i, "Status") = "Coded" Then
            code = CellText(coding, i, "Code")
            signature = MemoSignature(CellText(coding, i, "Memo"))
            If Len(code) > 0 And Len(signature) > 0 Then
                key = signature
                If withAmount Then key = key & "|" & Format$(CellNum(coding, i, "Amount"), "0.00")
                If Not dict.Exists(key) Then dict(key) = code
            End If
        End If
    Next i
    Set BuildMemory = dict
End Function

' Chart entry: code|account|type|treatment|keywords
Private Function BuildChart(ByVal coa As ListObject) As Object
    Dim dict As Object
    Dim i As Long
    Dim code As String
    Dim active As String

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = 1

    For i = 1 To DataRows(coa)
        active = UCase$(CellText(coa, i, "Active"))
        code = CellText(coa, i, "Code")
        If Len(code) > 0 And (active = "Y" Or active = "YES" Or Len(active) = 0) Then
            If Not dict.Exists(code) Then
                dict(code) = Array(CellText(coa, i, "Account"), CellText(coa, i, "Type"), _
                                   CellText(coa, i, "GST Treatment"), CellText(coa, i, "Keywords"))
            End If
        End If
    Next i
    Set BuildChart = dict
End Function

' Accounts flagged Judgement = Y need the accountant to say whether the cost is
' business or private. An older workbook without the column has no such accounts.
Private Function BuildJudgement(ByVal coa As ListObject) As Object
    Dim dict As Object
    Dim i As Long
    Dim code As String
    Dim flag As String

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = 1

    If ColIdx(coa, "Judgement") = 0 Then
        Set BuildJudgement = dict
        Exit Function
    End If

    For i = 1 To DataRows(coa)
        code = CellText(coa, i, "Code")
        flag = UCase$(CellText(coa, i, "Judgement"))
        If Len(code) > 0 And (flag = "Y" Or flag = "YES") Then
            If Not dict.Exists(code) Then
                dict(code) = CellText(coa, i, "Account")
            End If
        End If
    Next i
    Set BuildJudgement = dict
End Function

Private Sub ScoreChart(ByVal chart As Object, ByVal memo As String, ByVal amount As Double, _
                       ByRef bestCode As String, ByRef bestConfidence As Double, ByRef bestReason As String)
    Dim key As Variant
    Dim entry As Variant
    Dim keywords As Variant
    Dim i As Long
    Dim hits As Long
    Dim score As Double
    Dim bestScore As Double
    Dim secondScore As Double
    Dim matched As String
    Dim bestAccount As String
    Dim paddedMemo As String

    paddedMemo = " " & LCase$(memo) & " "
    bestScore = 0
    secondScore = 0

    For Each key In chart.Keys
        entry = chart(key)
        If SignCompatible(CStr(entry(1)), amount, memo) Then
            keywords = Split(CStr(entry(3)), ";")
            hits = 0
            score = 0
            matched = ""
            For i = LBound(keywords) To UBound(keywords)
                If Len(Trim$(keywords(i))) > 0 Then
                    If ContainsWords(paddedMemo, LCase$(Trim$(keywords(i)))) Then
                        hits = hits + 1
                        ' A longer keyword is a stronger signal than a short one.
                        score = score + 1 + Len(Trim$(keywords(i))) / 20
                        If Len(matched) = 0 Then matched = Trim$(keywords(i))
                    End If
                End If
            Next i

            If score > bestScore Then
                secondScore = bestScore
                bestScore = score
                bestCode = CStr(key)
                bestAccount = CStr(entry(0))
                bestReason = "Keyword '" & matched & "' points to " & bestAccount
            ElseIf score = bestScore And score > 0 Then
                secondScore = score
            End If
        End If
    Next key

    If bestScore = 0 Then
        bestCode = ""
        bestConfidence = 0
        bestReason = ""
        Exit Sub
    End If

    If bestScore > secondScore Then
        bestConfidence = 0.85
        If bestScore >= 2.5 Then bestConfidence = 0.9
    Else
        ' Two accounts matched equally: suggest, but do not claim it is coded.
        bestConfidence = 0.5
        bestReason = "Keyword matched more than one account - choose the right one"
    End If
End Sub

' Whole-word containment, so "z" (the fuel brand) does not match every memo
' with a z in it and "rates" does not match "corporate".
Private Function ContainsWords(ByVal paddedMemo As String, ByVal keyword As String) As Boolean
    ContainsWords = (InStr(1, paddedMemo, " " & keyword & " ", vbTextCompare) > 0)
End Function

' The best few rule candidates, sent to the model as a shortlist. It makes the
' model cheaper and more accurate: it can accept a candidate instead of
' inventing one, and a reviewer can see what the rules already suspected.
Public Function CandidateCodes(ByVal coa As ListObject, ByVal memo As String, _
                               ByVal amount As Double, ByVal limit As Long) As String
    Dim chart As Object
    Dim key As Variant
    Dim entry As Variant
    Dim keywords As Variant
    Dim i As Long
    Dim score As Double
    Dim paddedMemo As String
    Dim scores As Object

    Set chart = BuildChart(coa)
    Set scores = CreateObject("Scripting.Dictionary")
    paddedMemo = " " & LCase$(memo) & " "

    For Each key In chart.Keys
        entry = chart(key)
        If SignCompatible(CStr(entry(1)), amount, memo) Then
            keywords = Split(CStr(entry(3)), ";")
            score = 0
            For i = LBound(keywords) To UBound(keywords)
                If Len(Trim$(keywords(i))) > 0 Then
                    If ContainsWords(paddedMemo, LCase$(Trim$(keywords(i)))) Then
                        score = score + 1 + Len(Trim$(keywords(i))) / 20
                    End If
                End If
            Next i
            If score > 0 Then scores(CStr(key)) = score
        End If
    Next key

    Dim picked As Long
    Dim bestCode As String
    Dim best As Double
    Dim shortlist As String

    Do While picked < limit And scores.Count > 0
        best = -1
        bestCode = ""
        For Each key In scores.Keys
            If CDbl(scores(key)) > best Then
                best = CDbl(scores(key))
                bestCode = CStr(key)
            End If
        Next key
        If Len(bestCode) = 0 Then Exit Do
        If Len(shortlist) > 0 Then shortlist = shortlist & ","
        shortlist = shortlist & bestCode
        scores.Remove bestCode
        picked = picked + 1
    Loop

    CandidateCodes = shortlist
End Function

' A bank line out of the account cannot be income, and a line into the account
' cannot be a purchase, unless the memo says refund or credit note. This stops
' the keyword engine from coding a supplier refund as an expense.
Private Function SignCompatible(ByVal accountType As String, ByVal amount As Double, _
                                ByVal memo As String) As Boolean
    Dim kind As String
    Dim isRefund As Boolean

    kind = LCase$(Trim$(accountType))
    isRefund = (InStr(1, memo, "refund", vbTextCompare) > 0) Or _
               (InStr(1, memo, "credit note", vbTextCompare) > 0)

    If kind = "income" Then
        SignCompatible = (amount >= 0) Or isRefund
    ElseIf kind = "expense" Or kind = "asset" Then
        SignCompatible = (amount <= 0) Or isRefund
    Else
        SignCompatible = True
    End If
End Function

' Reviewers clear the Review queue from the Home sheet: select the rows on
' Coding, then press the button. Only Status/Reviewed change; the code stays as
' the reviewer left it, and the audit line records who signed it off.
Public Function MarkSelectedReviewed() As String
    Dim coding As ListObject
    Dim i As Long
    Dim marked As Long
    Dim firstRow As Long
    Dim lastRow As Long
    Dim r As Long

    Set coding = RequireTbl(T_CODING)

    If ActiveSheet.Name <> coding.Parent.Name Then
        MsgBox "Select the row(s) to mark on the Coding sheet first.", vbInformation, "GST workpaper"
        Exit Function
    End If

    If TypeName(Selection) <> "Range" Then Exit Function

    firstRow = Selection.Row
    lastRow = Selection.Row + Selection.Rows.Count - 1

    For i = 1 To DataRows(coding)
        r = coding.Range.Row + i
        If r >= firstRow And r <= lastRow Then
            If Len(CellText(coding, i, "Tx ID")) > 0 Then
                If Len(CellText(coding, i, "Code")) > 0 Then
                    SetCell coding, i, "Status", "Coded"
                    SetCell coding, i, "Reviewed By", CurrentUser()
                    SetCell coding, i, "Reviewed At", Now
                    If Len(CellText(coding, i, "Method")) = 0 Then SetCell coding, i, "Method", "Manual"
                    marked = marked + 1
                End If
            End If
        End If
    Next i

    Recalculate
    AuditLog "Review", marked & " row(s) marked reviewed by " & CurrentUser()
    MarkSelectedReviewed = marked & " row(s) marked as reviewed."
End Function
