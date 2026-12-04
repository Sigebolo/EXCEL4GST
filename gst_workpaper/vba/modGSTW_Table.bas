Attribute VB_Name = "modGSTW_Table"
Option Explicit

' Table and workbook plumbing. Nothing in this workbook addresses a sheet by
' index or a range by row number: the macros resolve tables by name and read
' rows from the table body, so adding rows can never leave a stale sum behind.

Public Const SHEET_HOME As String = "Home"
Public Const SHEET_SETUP As String = "Setup"
Public Const SHEET_COA As String = "COA"
Public Const SHEET_BANK As String = "Bank"
Public Const SHEET_CODING As String = "Coding"
Public Const SHEET_RETURN As String = "GST101"
Public Const SHEET_WORKPAPER As String = "Workpaper"
Public Const SHEET_CHECKS As String = "Checks"
Public Const SHEET_MEMORY As String = "Memory"
Public Const SHEET_HISTORY As String = "History"
Public Const SHEET_LLMLOG As String = "LLMLog"
Public Const SHEET_AUDIT As String = "Audit"

Public Const T_COA As String = "tblCOA"
Public Const T_TX As String = "tblTx"
Public Const T_CODING As String = "tblCoding"
Public Const T_CHECKS As String = "tblChecks"
Public Const T_MEMORY As String = "tblMemory"
Public Const T_HISTORY As String = "tblHistory"
Public Const T_HEADERMAP As String = "tblHeaderMap"
Public Const T_LLMLOG As String = "tblLLMLog"
Public Const T_AUDIT As String = "tblAudit"

' --- Sheets -------------------------------------------------------------

Public Function Sh(ByVal name As String) As Worksheet
    On Error Resume Next
    Set Sh = ThisWorkbook.Worksheets(name)
    On Error GoTo 0
End Function

Public Function RequireSheet(ByVal name As String) As Worksheet
    Dim ws As Worksheet
    Set ws = Sh(name)
    If ws Is Nothing Then
        Err.Raise vbObjectError + 1001, "modGSTW_Table", _
                  "This workbook is missing the '" & name & "' sheet. Rebuild the workbook from the downloaded template."
    End If
    Set RequireSheet = ws
End Function

' --- Tables -------------------------------------------------------------

Public Function Tbl(ByVal tableName As String) As ListObject
    Dim ws As Worksheet
    Dim lo As ListObject
    For Each ws In ThisWorkbook.Worksheets
        For Each lo In ws.ListObjects
            If StrComp(lo.Name, tableName, vbTextCompare) = 0 Then
                Set Tbl = lo
                Exit Function
            End If
        Next lo
    Next ws
End Function

Public Function RequireTbl(ByVal tableName As String) As ListObject
    Dim lo As ListObject
    Set lo = Tbl(tableName)
    If lo Is Nothing Then
        Err.Raise vbObjectError + 1002, "modGSTW_Table", _
                  "This workbook is missing the '" & tableName & "' table. Rebuild the workbook from the downloaded template."
    End If
    Set RequireTbl = lo
End Function

Public Function ColIdx(ByVal lo As ListObject, ByVal header As String) As Long
    On Error Resume Next
    ColIdx = lo.ListColumns(header).Index
    On Error GoTo 0
End Function

Public Function RequireCol(ByVal lo As ListObject, ByVal header As String) As Long
    Dim idx As Long
    idx = ColIdx(lo, header)
    If idx = 0 Then
        Err.Raise vbObjectError + 1003, "modGSTW_Table", _
                  "The table '" & lo.Name & "' has no '" & header & "' column."
    End If
    RequireCol = idx
End Function

' Rows that actually carry a key. A template table may contain one blank row,
' and a blank row must never be counted, coded or summed.
Public Function DataRows(ByVal lo As ListObject) As Long
    If lo.DataBodyRange Is Nothing Then Exit Function
    DataRows = lo.DataBodyRange.Rows.Count
End Function

Public Function CellText(ByVal lo As ListObject, ByVal rowIndex As Long, ByVal header As String) As String
    Dim idx As Long
    idx = ColIdx(lo, header)
    If idx = 0 Then Exit Function
    CellText = SafeText(lo.DataBodyRange.Cells(rowIndex, idx).Value)
End Function

' A cell showing #N/A or #REF! holds an Error variant; "& """ on it raises
' run-time error 13. Read it as blank so one bad cell cannot stop a step.
Public Function SafeText(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    If IsNull(v) Or IsEmpty(v) Then Exit Function
    SafeText = Trim$(CStr(v))
End Function

Public Function CellNum(ByVal lo As ListObject, ByVal rowIndex As Long, ByVal header As String) As Double
    Dim idx As Long
    idx = ColIdx(lo, header)
    If idx = 0 Then Exit Function
    CellNum = NumOrZero(lo.DataBodyRange.Cells(rowIndex, idx).Value)
End Function

Public Sub SetCell(ByVal lo As ListObject, ByVal rowIndex As Long, ByVal header As String, ByVal value As Variant)
    Dim idx As Long
    idx = ColIdx(lo, header)
    If idx = 0 Then Exit Sub
    lo.DataBodyRange.Cells(rowIndex, idx).Value = value
End Sub

' A code is an identifier, not a number: write it as text so a numeric-looking
' code still matches the chart's Code column in a VLOOKUP.
Public Sub SetCodeText(ByVal lo As ListObject, ByVal rowIndex As Long, ByVal code As String)
    Dim idx As Long
    idx = ColIdx(lo, "Code")
    If idx = 0 Then Exit Sub
    With lo.DataBodyRange.Cells(rowIndex, idx)
        .NumberFormat = "@"
        .Value = code
    End With
End Sub

Public Function AppendRow(ByVal lo As ListObject) As ListRow
    Set AppendRow = lo.ListRows.Add
End Function

' Delete placeholder rows so the first real import does not sit under a blank.
' Excel refuses to delete the only data row of a table; that one is cleared and
' the import writer reuses it.
Public Sub PurgeBlankRows(ByVal lo As ListObject, ByVal keyHeader As String)
    Dim idx As Long
    Dim i As Long
    Dim keyValue As String
    idx = ColIdx(lo, keyHeader)
    If idx = 0 Then Exit Sub
    If lo.DataBodyRange Is Nothing Then Exit Sub
    For i = lo.DataBodyRange.Rows.Count To 1 Step -1
        If i <= lo.ListRows.Count Then
            keyValue = Trim$(CStr(lo.DataBodyRange.Cells(i, idx).Value & ""))
            If Len(keyValue) = 0 Then
                On Error Resume Next
                lo.ListRows(i).Delete
                Err.Clear
                On Error GoTo 0
            End If
        End If
    Next i
End Sub

' The number of rows a writer can append after, treating a single blank
' placeholder row as appendable space rather than data.
Public Function AppendableRows(ByVal lo As ListObject, ByVal keyHeader As String) As Long
    Dim existing As Long
    existing = DataRows(lo)
    If existing = 1 Then
        If Len(CellText(lo, 1, keyHeader)) = 0 Then existing = 0
    End If
    AppendableRows = existing
End Function

Public Function LastUsedRow(ByVal ws As Worksheet, ByVal columnIndex As Long) As Long
    LastUsedRow = ws.Cells(ws.Rows.Count, columnIndex).End(xlUp).Row
End Function

' --- Config (named cells on Setup) --------------------------------------

Public Function CfgGet(ByVal name As String) As Variant
    Dim nm As Name
    Set nm = ThisWorkbook.Names(name)
    CfgGet = nm.RefersToRange.Value
End Function

Public Function CfgText(ByVal name As String) As String
    On Error Resume Next
    CfgText = Trim$(CStr(CfgGet(name) & ""))
    On Error GoTo 0
End Function

Public Function CfgNum(ByVal name As String) As Double
    On Error Resume Next
    CfgNum = NumOrZero(CfgGet(name))
    On Error GoTo 0
End Function

Public Function CfgDate(ByVal name As String) As Date
    Dim v As Variant
    On Error Resume Next
    v = CfgGet(name)
    If IsDate(v) Then CfgDate = CDate(v)
    On Error GoTo 0
End Function

Public Sub CfgSet(ByVal name As String, ByVal value As Variant)
    Dim nm As Name
    Set nm = ThisWorkbook.Names(name)
    nm.RefersToRange.Value = value
End Sub

Public Function NumOrZero(ByVal value As Variant) As Double
    If IsEmpty(value) Then Exit Function
    If IsNull(value) Then Exit Function
    If IsNumeric(value) Then
        NumOrZero = CDbl(value)
    ElseIf IsDate(value) Then
        NumOrZero = CDbl(CDate(value))
    End If
End Function

' --- Calculation / UI glue ----------------------------------------------

Public Sub Recalculate()
    Application.CalculateFullRebuild
End Sub

Public Sub Say(ByVal message As String)
    Application.StatusBar = message
    DoEvents
End Sub

Public Sub SayDone()
    Application.StatusBar = False
End Sub

Public Function SheetDisplayName(ByVal ws As Worksheet) As String
    SheetDisplayName = ws.Name
End Function
