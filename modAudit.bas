Attribute VB_Name = "modAudit"
Option Explicit

' =============================================================================
' Module: modAudit
' Description: Registro de alterações em tabelas críticas.
' =============================================================================

Public Sub Audit_Ensure()
    On Error Resume Next

    Dim ws As Worksheet
    Dim headers As Variant

    headers = Array("DataHora", "Usuario", "Tabela", "Acao", "ID", "Coluna", "ValorAntes", "ValorDepois", "Contexto")

    Set ws = EnsureSheet("_AUDIT")
    Call EnsureTable(ws, "T_AUDIT", headers)
End Sub

Public Sub Audit_Log(ByVal tabela As String, ByVal acao As String, ByVal id As String, _
                     Optional ByVal col As String = "", _
                     Optional ByVal antes As Variant, _
                     Optional ByVal depois As Variant, _
                     Optional ByVal contexto As String = "")
    On Error Resume Next

    Dim ws As Worksheet
    Dim lo As ListObject
    Dim lr As ListRow

    Set ws = EnsureSheet("_AUDIT")
    Set lo = EnsureTable(ws, "T_AUDIT", Array("DataHora", "Usuario", "Tabela", "Acao", "ID", "Coluna", "ValorAntes", "ValorDepois", "Contexto"))
    If lo Is Nothing Then Exit Sub

    Set lr = lo.ListRows.Add
    With lr.Range
        .Cells(1, 1).Value = FxNowStr()
        .Cells(1, 2).Value = Security_CurrentUser()
        .Cells(1, 3).Value = tabela
        .Cells(1, 4).Value = acao
        .Cells(1, 5).Value = id
        .Cells(1, 6).Value = col
        .Cells(1, 7).Value = antes
        .Cells(1, 8).Value = depois
        .Cells(1, 9).Value = contexto
    End With
End Sub

Public Sub Audit_Wrap_SetValue(ByVal lo As ListObject, ByVal row As ListRow, ByVal colName As String, ByVal newVal As Variant, ByVal idColName As String)
    On Error Resume Next

    Dim colIndex As Long
    Dim idIndex As Long
    Dim targetCell As Range
    Dim oldVal As Variant
    Dim recordId As String

    If row Is Nothing Then Exit Sub
    If lo Is Nothing Then Exit Sub

    colIndex = lo.ListColumns(colName).Index
    idIndex = lo.ListColumns(idColName).Index
    If colIndex = 0 Or idIndex = 0 Then Exit Sub

    Set targetCell = row.Range.Cells(1, colIndex)
    oldVal = targetCell.Value
    If oldVal = newVal Then Exit Sub

    Set targetCell = row.Range.Cells(1, colIndex)
    targetCell.Value = newVal

    recordId = CStr(Nz(row.Range.Cells(1, idIndex).Value, ""))
    Audit_Log lo.Name, "UPDATE", recordId, colName, oldVal, newVal
End Sub
