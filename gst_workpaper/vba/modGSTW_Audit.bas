Attribute VB_Name = "modGSTW_Audit"
Option Explicit

' Append-only evidence. Every import, rule pass and LLM request leaves a row
' here and in LLMLog, so a reviewer can see what the workbook did, with what
' model, and that the response was not edited afterwards.

Public Sub AuditLog(ByVal action As String, ByVal detail As String, _
                    Optional ByVal payload As String = "")
    On Error Resume Next

    Dim lo As ListObject
    Dim lr As ListRow
    Dim rowRange As Range

    Set lo = Tbl(T_AUDIT)
    If lo Is Nothing Then Exit Sub

    Set lr = NextLogRow(lo, "Action")
    If lr Is Nothing Then Exit Sub
    Set rowRange = lr.Range

    rowRange.Cells(1, RequireCol(lo, "Timestamp")).Value = Now
    rowRange.Cells(1, RequireCol(lo, "User")).Value = CurrentUser()
    rowRange.Cells(1, RequireCol(lo, "Action")).Value = action
    rowRange.Cells(1, RequireCol(lo, "Detail")).Value = Left$(detail, 500)
    rowRange.Cells(1, RequireCol(lo, "Payload hash")).Value = HashText(payload)
End Sub

Public Sub LogLLM(ByVal requestId As String, ByVal model As String, ByVal rowCount As Long, _
                  ByVal promptTokens As Long, ByVal completionTokens As Long, _
                  ByVal latencyMs As Long, ByVal httpStatus As Long, _
                  ByVal response As String, ByVal note As String)
    On Error Resume Next

    Dim lo As ListObject
    Dim lr As ListRow
    Dim rowRange As Range

    Set lo = Tbl(T_LLMLOG)
    If lo Is Nothing Then Exit Sub

    Set lr = NextLogRow(lo, "Request")
    If lr Is Nothing Then Exit Sub
    Set rowRange = lr.Range

    rowRange.Cells(1, RequireCol(lo, "Request")).Value = requestId
    rowRange.Cells(1, RequireCol(lo, "Timestamp")).Value = Now
    rowRange.Cells(1, RequireCol(lo, "Model")).Value = model
    rowRange.Cells(1, RequireCol(lo, "Rows")).Value = rowCount
    rowRange.Cells(1, RequireCol(lo, "Prompt tokens")).Value = promptTokens
    rowRange.Cells(1, RequireCol(lo, "Completion tokens")).Value = completionTokens
    rowRange.Cells(1, RequireCol(lo, "Latency ms")).Value = latencyMs
    rowRange.Cells(1, RequireCol(lo, "HTTP")).Value = httpStatus
    rowRange.Cells(1, RequireCol(lo, "Response hash")).Value = HashText(response)
    rowRange.Cells(1, RequireCol(lo, "Note")).Value = note
End Sub

' First empty row of a log table, or a new row when the table has no blank.
Private Function NextLogRow(ByVal lo As ListObject, ByVal keyHeader As String) As ListRow
    Dim idx As Long
    idx = ColIdx(lo, keyHeader)
    If idx = 0 Then Exit Function

    If lo.DataBodyRange Is Nothing Then
        Set NextLogRow = lo.ListRows.Add
        Exit Function
    End If

    If Len(Trim$(CStr(lo.DataBodyRange.Cells(1, idx).Value & ""))) = 0 Then
        Set NextLogRow = lo.ListRows(1)
    Else
        Set NextLogRow = lo.ListRows.Add
    End If
End Function

Public Function CurrentUser() As String
    Dim name As String
    name = Environ$("USERNAME")
    If Len(name) = 0 Then name = Application.UserName
    CurrentUser = name
End Function

' SHA-256 when .NET exposes it, otherwise a deterministic 32-bit hash. The
' column records which scheme produced the value ("sha256"/"fnv" prefix), so a
' reviewer never mistakes one for the other.
Public Function HashText(ByVal text As String) As String
    On Error GoTo Fallback

    Dim enc As Object
    Dim sha As Object
    Dim bytes As Variant
    Dim digest As Variant
    Dim i As Long
    Dim out As String

    If Len(text) = 0 Then
        HashText = ""
        Exit Function
    End If

    Set enc = CreateObject("System.Text.UTF8Encoding")
    bytes = enc.GetBytes_4(text)
    Set sha = CreateObject("System.Security.Cryptography.SHA256Managed")
    digest = sha.ComputeHash_2(bytes)

    For i = LBound(digest) To UBound(digest)
        out = out & Right$("0" & Hex$(digest(i)), 2)
    Next i
    HashText = "sha256:" & LCase$(out)
    Exit Function

Fallback:
    HashText = "fnv:" & SimpleHash(text)
End Function

Public Function SimpleHash(ByVal text As String) As String
    Dim i As Long
    Dim d As Double
    Dim code As Long

    d = 5381
    For i = 1 To Len(text)
        code = AscW(Mid$(text, i, 1))
        If code < 0 Then code = code + 65536
        d = (d * 33# + code)
        d = d - Int(d / 2147483647#) * 2147483647#
    Next i
    SimpleHash = Right$("00000000" & Hex$(CLng(d)), 8)
End Function
