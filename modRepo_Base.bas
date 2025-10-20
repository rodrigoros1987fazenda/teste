Attribute VB_Name = "modRepo_Base"
Option Explicit

' ============================================================================
' Module: modRepo_Base
' Description: Utilitários de apoio para operações CRUD em ListObjects.
' ============================================================================

Public Function Repo_GetTable(ByVal shName As String, ByVal tblName As String) As ListObject
    On Error GoTo EH

    Dim wb As Workbook
    Dim ws As Worksheet

    Set wb = ThisWorkbook

    For Each ws In wb.Worksheets
        If StrComp(ws.Name, shName, vbTextCompare) = 0 Then
            On Error Resume Next
            Set Repo_GetTable = ws.ListObjects(tblName)
            On Error GoTo EH
            Exit For
        End If
    Next ws

    Exit Function
EH:
    MsgBox "Ocorreu um erro em Repo_GetTable: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Repo_FindRowById(ByVal lo As ListObject, ByVal idColName As String, ByVal idValue As String) As ListRow
    On Error GoTo EH

    Dim colIndex As Long
    Dim lr As ListRow

    If lo Is Nothing Then Exit Function
    If lo.DataBodyRange Is Nothing Then Exit Function

    On Error Resume Next
    colIndex = lo.ListColumns(idColName).Index
    On Error GoTo EH

    If colIndex = 0 Then Exit Function

    For Each lr In lo.ListRows
        If Nz(lr.Range.Cells(1, colIndex).Value, "") = idValue Then
            Set Repo_FindRowById = lr
            Exit For
        End If
    Next lr

    Exit Function
EH:
    MsgBox "Ocorreu um erro em Repo_FindRowById: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Repo_AddRow(ByVal lo As ListObject) As ListRow
    On Error GoTo EH

    If lo Is Nothing Then Exit Function

    Set Repo_AddRow = lo.ListRows.Add

    Exit Function
EH:
    MsgBox "Ocorreu um erro em Repo_AddRow: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Sub Repo_SetValue(ByVal row As ListRow, ByVal colName As String, ByVal val As Variant)
    On Error GoTo EH

    Dim colIndex As Long

    If row Is Nothing Then Exit Sub
    If row.Parent Is Nothing Then Exit Sub

    On Error Resume Next
    colIndex = row.Parent.ListColumns(colName).Index
    On Error GoTo EH

    If colIndex = 0 Then Exit Sub

    row.Range.Cells(1, colIndex).Value = val

    Exit Sub
EH:
    MsgBox "Ocorreu um erro em Repo_SetValue: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Public Function Repo_GetValue(ByVal row As ListRow, ByVal colName As String) As Variant
    On Error GoTo EH

    Dim colIndex As Long

    Repo_GetValue = ""

    If row Is Nothing Then Exit Function
    If row.Parent Is Nothing Then Exit Function

    On Error Resume Next
    colIndex = row.Parent.ListColumns(colName).Index
    On Error GoTo EH

    If colIndex = 0 Then Exit Function

    Repo_GetValue = Nz(row.Range.Cells(1, colIndex).Value, "")

    Exit Function
EH:
    MsgBox "Ocorreu um erro em Repo_GetValue: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Sub Repo_SoftDelete(ByVal row As ListRow, Optional ByVal colName As String = "Ativo")
    On Error GoTo EH

    If row Is Nothing Then Exit Sub

    Repo_SetValue row, colName, False

    Exit Sub
EH:
    MsgBox "Ocorreu um erro em Repo_SoftDelete: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Public Function Repo_TextMatch(ByVal v As Variant, ByVal q As String) As Boolean
    On Error GoTo EH

    Dim baseText As String
    Dim queryText As String

    baseText = LCase$(CStr(Nz(v, "")))
    queryText = LCase$(Nz(q, ""))

    If Len(queryText) = 0 Then
        Repo_TextMatch = True
    Else
        Repo_TextMatch = (InStr(1, baseText, queryText, vbTextCompare) > 0)
    End If

    Exit Function
EH:
    MsgBox "Ocorreu um erro em Repo_TextMatch: " & Err.Description, vbExclamation, "RRConsultoria"
End Function
