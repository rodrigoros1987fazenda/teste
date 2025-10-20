Attribute VB_Name = "modLog"
Option Explicit

' =============================================================================
' Module: modLog
' Description: Rotinas de registro de LOG para o Mini-ERP RRConsultoria.
' =============================================================================

Public Sub Log_Add(ByVal entidade As String, ByVal id As String, ByVal acao As String, Optional ByVal detalhe As String = "")
    On Error Resume Next

    Dim wsLog As Worksheet
    Dim loLog As ListObject
    Dim logRow As ListRow
    Dim headers As Variant

    headers = Array("DataHora", "Usuario", "Entidade", "ID", "Acao", "Detalhe")

    Set wsLog = EnsureSheet("_LOG")
    If wsLog Is Nothing Then Exit Sub

    Set loLog = EnsureTable(wsLog, "T_LOG", headers)
    If loLog Is Nothing Then Exit Sub

    Set logRow = loLog.ListRows.Add
    If logRow Is Nothing Then Exit Sub

    With logRow.Range
        .Cells(1, 1).Value = FxNowStr()
        .Cells(1, 2).Value = Environ$("Username")
        .Cells(1, 3).Value = Nz(entidade)
        .Cells(1, 4).Value = Nz(id)
        .Cells(1, 5).Value = Nz(acao)
        .Cells(1, 6).Value = Nz(detalhe)
    End With
End Sub
