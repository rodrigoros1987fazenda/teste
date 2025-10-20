Attribute VB_Name = "modRepo_Receber"
Option Explicit

' ============================================================================
' Module: modRepo_Receber
' Description: Repositório para títulos a receber (T_RECEBER).
' ============================================================================

Public Function Rec_Save(ByVal dto As Object) As String
    On Error GoTo EH

    Dim ws As Worksheet
    Dim lo As ListObject
    Dim row As ListRow
    Dim isNew As Boolean
    Dim id As String
    Dim statusValue As String

    If dto Is Nothing Then Err.Raise vbObjectError + 100, "Rec_Save", "Dados inválidos para salvar o título."

    Set ws = EnsureSheet("_FIN_RECEBER")
    Set lo = EnsureTable(ws, "T_RECEBER", Array("ID_Rec", "ID_OS", "Cliente", "Emissao", "Vencimento", "Valor", "Status", "Forma", "Competencia"))

    id = Nz(GetDictValue(dto, "ID_Rec"), vbNullString)

    If Len(id) = 0 Then
        id = "REC-" & FxNextSeq("REC", 7, True)
        isNew = True
    End If

    Set row = Repo_FindRowById(lo, "ID_Rec", id)
    If row Is Nothing Then
        Set row = Repo_AddRow(lo)
    End If

    Repo_SetValue row, "ID_Rec", id
    Repo_SetValue row, "ID_OS", Nz(GetDictValue(dto, "ID_OS"), vbNullString)
    Repo_SetValue row, "Cliente", Nz(GetDictValue(dto, "Cliente"), vbNullString)
    Repo_SetValue row, "Emissao", Nz(GetDictValue(dto, "Emissao"), vbNullString)
    Repo_SetValue row, "Vencimento", Nz(GetDictValue(dto, "Vencimento"), vbNullString)
    Repo_SetValue row, "Valor", Nz(GetDictValue(dto, "Valor"), 0#)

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

    Rec_Save = id

    If isNew Then
        Log_Add "FIN_RECEBER", id, "REC_SAVE", "Título criado."
    Else
        Log_Add "FIN_RECEBER", id, "REC_SAVE", "Título atualizado."
    End If

    Exit Function
EH:
    MsgBox "Não foi possível salvar o título a receber: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Rec_Get(ByVal id As String) As Object
    On Error GoTo EH

    Dim lo As ListObject
    Dim row As ListRow
    Dim result As Object

    Set lo = Repo_GetTable("_FIN_RECEBER", "T_RECEBER")
    If lo Is Nothing Then Err.Raise vbObjectError + 101, "Rec_Get", "Tabela de recebíveis não encontrada."

    Set row = Repo_FindRowById(lo, "ID_Rec", id)
    If row Is Nothing Then Exit Function

    Set result = CreateObject("Scripting.Dictionary")
    CopyRowToDict row, result

    Set Rec_Get = result
    Exit Function
EH:
    MsgBox "Não foi possível obter o título a receber: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Rec_ListByStatus(ByVal status As String) As Collection
    On Error GoTo EH

    Dim lo As ListObject
    Dim row As ListRow
    Dim col As New Collection
    Dim targetStatus As String
    Dim includeAll As Boolean

    Set lo = Repo_GetTable("_FIN_RECEBER", "T_RECEBER")
    If lo Is Nothing Then
        Set Rec_ListByStatus = col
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

    Set Rec_ListByStatus = col
    Exit Function
EH:
    MsgBox "Não foi possível listar títulos por status: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Rec_ListByPeriodo(ByVal dtIni As Date, ByVal dtFim As Date) As Collection
    On Error GoTo EH

    Dim lo As ListObject
    Dim row As ListRow
    Dim col As New Collection
    Dim venc As Variant

    Set lo = Repo_GetTable("_FIN_RECEBER", "T_RECEBER")
    If lo Is Nothing Then
        Set Rec_ListByPeriodo = col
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

    Set Rec_ListByPeriodo = col
    Exit Function
EH:
    MsgBox "Não foi possível listar títulos por período: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Sub Rec_Baixar(ByVal id As String, ByVal dataPgto As Date, Optional ByVal valorPago As Double = -1, Optional ByVal forma As String = "DINHEIRO")
    On Error GoTo EH

    Dim lo As ListObject
    Dim row As ListRow
    Dim valorTitulo As Double
    Dim historico As String

    Set lo = Repo_GetTable("_FIN_RECEBER", "T_RECEBER")
    If lo Is Nothing Then Err.Raise vbObjectError + 102, "Rec_Baixar", "Tabela de recebíveis não encontrada."

    Set row = Repo_FindRowById(lo, "ID_Rec", id)
    If row Is Nothing Then Err.Raise vbObjectError + 103, "Rec_Baixar", "Título informado não existe."

    valorTitulo = CDbl(Nz(Repo_GetValue(row, "Valor"), 0#))
    If valorPago < 0 Then valorPago = valorTitulo

    Repo_SetValue row, "Status", "RECEBIDO"
    Repo_SetValue row, "Forma", Nz(forma, "DINHEIRO")
    Repo_SetValue row, "Competencia", Nz(Repo_GetValue(row, "Competencia"), vbNullString)

    historico = "Recebimento " & id
    Caixa_Add "ENTRADA", dataPgto, valorPago, id, historico

    Log_Add "FIN_RECEBER", id, "REC_BAIXA", "Título baixado em " & Format$(dataPgto, "dd/mm/yyyy")

    Exit Sub
EH:
    MsgBox "Não foi possível baixar o título a receber: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Public Sub Rec_Cancelar(ByVal id As String, ByVal motivo As String)
    On Error GoTo EH

    Dim lo As ListObject
    Dim row As ListRow

    Set lo = Repo_GetTable("_FIN_RECEBER", "T_RECEBER")
    If lo Is Nothing Then Err.Raise vbObjectError + 104, "Rec_Cancelar", "Tabela de recebíveis não encontrada."

    Set row = Repo_FindRowById(lo, "ID_Rec", id)
    If row Is Nothing Then Err.Raise vbObjectError + 105, "Rec_Cancelar", "Título informado não existe."

    Repo_SetValue row, "Status", "CANCELADO"

    Log_Add "FIN_RECEBER", id, "REC_CANCELA", "Cancelado: " & Nz(motivo, "")

    Exit Sub
EH:
    MsgBox "Não foi possível cancelar o título a receber: " & Err.Description, vbExclamation, "RRConsultoria"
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
