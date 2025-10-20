Attribute VB_Name = "modRepo_Pagar"
Option Explicit

' ============================================================================
' Module: modRepo_Pagar
' Description: Repositório para títulos a pagar (T_PAGAR).
' ============================================================================

Public Function Pag_Save(ByVal dto As Object) As String
    On Error GoTo EH

    Dim ws As Worksheet
    Dim lo As ListObject
    Dim row As ListRow
    Dim isNew As Boolean
    Dim id As String
    Dim statusValue As String

    If dto Is Nothing Then Err.Raise vbObjectError + 200, "Pag_Save", "Dados inválidos para salvar o título."

    Set ws = EnsureSheet("_FIN_PAGAR")
    Set lo = EnsureTable(ws, "T_PAGAR", Array("ID_Pag", "Fornecedor", "Emissao", "Vencimento", "Valor", "Categoria", "CentroCusto", "Status", "Forma", "Competencia"))

    id = Nz(GetDictValue(dto, "ID_Pag"), vbNullString)

    If Len(id) = 0 Then
        id = "PAG-" & FxNextSeq("PAG", 7, True)
        isNew = True
    End If

    Set row = Repo_FindRowById(lo, "ID_Pag", id)
    If row Is Nothing Then
        Set row = Repo_AddRow(lo)
    End If

    Repo_SetValue row, "ID_Pag", id
    Repo_SetValue row, "Fornecedor", Nz(GetDictValue(dto, "Fornecedor"), vbNullString)
    Repo_SetValue row, "Emissao", Nz(GetDictValue(dto, "Emissao"), vbNullString)
    Repo_SetValue row, "Vencimento", Nz(GetDictValue(dto, "Vencimento"), vbNullString)
    Repo_SetValue row, "Valor", Nz(GetDictValue(dto, "Valor"), 0#)
    Repo_SetValue row, "Categoria", Nz(GetDictValue(dto, "Categoria"), vbNullString)
    Repo_SetValue row, "CentroCusto", Nz(GetDictValue(dto, "CentroCusto"), vbNullString)

    statusValue = Nz(GetDictValue(dto, "Status"), vbNullString)
    If Len(statusValue) = 0 Then
        If isNew Then
            statusValue = "A_VENCER"
        Else
            statusValue = Nz(Repo_GetValue(row, "Status"), "A_VENCER")
        End If
    End If

    Repo_SetValue row, "Status", statusValue
    Repo_SetValue row, "Forma", Nz(GetDictValue(dto, "Forma"), vbNullString)
    Repo_SetValue row, "Competencia", Nz(GetDictValue(dto, "Competencia"), vbNullString)

    Pag_Save = id

    If isNew Then
        Log_Add "FIN_PAGAR", id, "PAG_SAVE", "Título criado."
    Else
        Log_Add "FIN_PAGAR", id, "PAG_SAVE", "Título atualizado."
    End If

    Exit Function
EH:
    MsgBox "Não foi possível salvar o título a pagar: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Pag_Get(ByVal id As String) As Object
    On Error GoTo EH

    Dim lo As ListObject
    Dim row As ListRow
    Dim result As Object

    Set lo = Repo_GetTable("_FIN_PAGAR", "T_PAGAR")
    If lo Is Nothing Then Err.Raise vbObjectError + 201, "Pag_Get", "Tabela de pagamentos não encontrada."

    Set row = Repo_FindRowById(lo, "ID_Pag", id)
    If row Is Nothing Then Exit Function

    Set result = CreateObject("Scripting.Dictionary")
    CopyRowToDict row, result
    Set Pag_Get = result

    Exit Function
EH:
    MsgBox "Não foi possível obter o título a pagar: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Pag_ListByStatus(ByVal status As String) As Collection
    On Error GoTo EH

    Dim lo As ListObject
    Dim row As ListRow
    Dim col As New Collection
    Dim targetStatus As String
    Dim includeAll As Boolean

    Set lo = Repo_GetTable("_FIN_PAGAR", "T_PAGAR")
    If lo Is Nothing Then
        Set Pag_ListByStatus = col
        Exit Function
    End If

    includeAll = (Len(Trim$(status)) = 0 Or UCase$(Trim$(status)) = "TODOS")
    targetStatus = UCase$(Trim$(status))

    If Not lo.DataBodyRange Is Nothing Then
        For Each row In lo.ListRows
            If includeAll Or UCase$(Nz(Repo_GetValue(row, "Status"), "")) = targetStatus Then
                col.Add RowToDict(row)
            End If
        Next row
    End If

    Set Pag_ListByStatus = col
    Exit Function
EH:
    MsgBox "Não foi possível listar títulos por status: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Pag_ListByPeriodo(ByVal dtIni As Date, ByVal dtFim As Date) As Collection
    On Error GoTo EH

    Dim lo As ListObject
    Dim row As ListRow
    Dim col As New Collection
    Dim venc As Variant

    Set lo = Repo_GetTable("_FIN_PAGAR", "T_PAGAR")
    If lo Is Nothing Then
        Set Pag_ListByPeriodo = col
        Exit Function
    End If

    If Not lo.DataBodyRange Is Nothing Then
        For Each row In lo.ListRows
            venc = Nz(Repo_GetValue(row, "Vencimento"), vbNullString)
            If IsDate(venc) Then
                If CDate(venc) >= dtIni And CDate(venc) <= dtFim Then
                    col.Add RowToDict(row)
                End If
            End If
        Next row
    End If

    Set Pag_ListByPeriodo = col
    Exit Function
EH:
    MsgBox "Não foi possível listar títulos por período: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Sub Pag_Baixar(ByVal id As String, ByVal dataPgto As Date, Optional ByVal valorPago As Double = -1, Optional ByVal forma As String = "DINHEIRO")
    On Error GoTo EH

    Dim lo As ListObject
    Dim row As ListRow
    Dim valorTitulo As Double
    Dim historico As String

    Set lo = Repo_GetTable("_FIN_PAGAR", "T_PAGAR")
    If lo Is Nothing Then Err.Raise vbObjectError + 202, "Pag_Baixar", "Tabela de pagamentos não encontrada."

    Set row = Repo_FindRowById(lo, "ID_Pag", id)
    If row Is Nothing Then Err.Raise vbObjectError + 203, "Pag_Baixar", "Título informado não existe."

    valorTitulo = CDbl(Nz(Repo_GetValue(row, "Valor"), 0#))
    If valorPago < 0 Then valorPago = valorTitulo

    Repo_SetValue row, "Status", "PAGO"
    Repo_SetValue row, "Forma", Nz(forma, "DINHEIRO")
    Repo_SetValue row, "Competencia", Nz(Repo_GetValue(row, "Competencia"), vbNullString)

    historico = "Pagamento " & id
    Caixa_Add "SAIDA", dataPgto, valorPago, id, historico

    Log_Add "FIN_PAGAR", id, "PAG_BAIXA", "Título pago em " & Format$(dataPgto, "dd/mm/yyyy")

    Exit Sub
EH:
    MsgBox "Não foi possível baixar o título a pagar: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Public Sub Pag_Cancelar(ByVal id As String, ByVal motivo As String)
    On Error GoTo EH

    Dim lo As ListObject
    Dim row As ListRow

    Set lo = Repo_GetTable("_FIN_PAGAR", "T_PAGAR")
    If lo Is Nothing Then Err.Raise vbObjectError + 204, "Pag_Cancelar", "Tabela de pagamentos não encontrada."

    Set row = Repo_FindRowById(lo, "ID_Pag", id)
    If row Is Nothing Then Err.Raise vbObjectError + 205, "Pag_Cancelar", "Título informado não existe."

    Repo_SetValue row, "Status", "CANCELADO"

    Log_Add "FIN_PAGAR", id, "PAG_CANCELA", "Cancelado: " & Nz(motivo, "")

    Exit Sub
EH:
    MsgBox "Não foi possível cancelar o título a pagar: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Function GetDictValue(ByVal dto As Object, ByVal key As String) As Variant
    If dto Is Nothing Then Exit Function
    If dto.Exists(key) Then
        GetDictValue = dto(key)
    Else
        GetDictValue = vbNullString
    End If
End Function

Private Sub CopyRowToDict(ByVal row As ListRow, ByVal target As Object)
    Dim col As ListColumn
    For Each col In row.Parent.ListColumns
        target(col.Name) = Nz(row.Range.Cells(1, col.Index).Value, "")
    Next col
End Sub

Private Function RowToDict(ByVal row As ListRow) As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    CopyRowToDict row, dict
    Set RowToDict = dict
End Function
