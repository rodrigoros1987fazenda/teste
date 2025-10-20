Attribute VB_Name = "modRepo_Pedido"
Option Explicit

' ============================================================================
' Module: modRepo_Pedido
' Description: Persistência de pedidos de venda para o Mini-ERP RRConsultoria.
' ============================================================================

Private Const SHEET_NAME As String = "_D_Pedido"
Private Const TABLE_NAME As String = "T_Pedido"

Private Function DtoValue(ByVal dto As Object, ByVal key As String, Optional ByVal defaultValue As Variant) As Variant
    If dto Is Nothing Then
        DtoValue = defaultValue
    ElseIf TypeName(dto) = "Dictionary" Or TypeName(dto) = "Scripting.Dictionary" Then
        If dto.Exists(key) Then
            DtoValue = dto.Item(key)
        Else
            DtoValue = defaultValue
        End If
    Else
        On Error Resume Next
        DtoValue = dto.Item(key)
        If Err.Number <> 0 Then
            DtoValue = defaultValue
            Err.Clear
        End If
        On Error GoTo 0
    End If
End Function

Private Function EnsurePedidoTable() As ListObject
    Dim ws As Worksheet
    Dim headers As Variant

    headers = Array("ID_Pedido", "Data", "ID_Cliente", "Descricao", _
                    "Tipo", "PrecoPedido", "Prazo", "Status", "Obs")

    Set ws = EnsureSheet(SHEET_NAME)
    Set EnsurePedidoTable = EnsureTable(ws, TABLE_NAME, headers)
End Function

Public Function Pedido_Save(ByVal dto As Object) As String
    On Error GoTo EH

    Dim lo As ListObject
    Dim row As ListRow
    Dim id As String
    Dim isNew As Boolean
    Dim existing As ListRow

    If dto Is Nothing Then Err.Raise vbObjectError + 515, , "DTO inválido." & _
        " Informe os dados do pedido."

    Set lo = EnsurePedidoTable()

    id = Nz(DtoValue(dto, "ID_Pedido", ""), "")
    If Len(id) = 0 Then
        id = "PED-" & FxNextSeq("PED", 6, True)
        isNew = True
    Else
        Set existing = Repo_FindRowById(lo, "ID_Pedido", id)
    End If

    If existing Is Nothing Then
        Set row = Repo_AddRow(lo)
    Else
        Set row = existing
    End If

    Repo_SetValue row, "ID_Pedido", id
    Repo_SetValue row, "Data", Nz(DtoValue(dto, "Data", Date), Date)
    Repo_SetValue row, "ID_Cliente", Nz(DtoValue(dto, "ID_Cliente", ""), "")
    Repo_SetValue row, "Descricao", Nz(DtoValue(dto, "Descricao", ""), "")
    Repo_SetValue row, "Tipo", Nz(DtoValue(dto, "Tipo", "Produto"), "Produto")
    Repo_SetValue row, "PrecoPedido", Nz(DtoValue(dto, "PrecoPedido", 0#), 0#)
    Repo_SetValue row, "Prazo", Nz(DtoValue(dto, "Prazo", ""), "")
    If isNew Then
        Repo_SetValue row, "Status", "REGISTRADO"
    Else
        Repo_SetValue row, "Status", Nz(DtoValue(dto, "Status", Repo_GetValue(row, "Status")), Repo_GetValue(row, "Status"))
    End If
    Repo_SetValue row, "Obs", Nz(DtoValue(dto, "Obs", ""), "")

    If isNew Then
        Log_Add "PEDIDO", id, "CREATE", "Pedido registrado"
    Else
        Log_Add "PEDIDO", id, "UPDATE", "Pedido atualizado"
    End If

    Pedido_Save = id
    Exit Function
EH:
    MsgBox "Erro ao salvar pedido: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Pedido_Get(ByVal id As String) As Object
    On Error GoTo EH

    Dim lo As ListObject
    Dim row As ListRow
    Dim result As Object
    Dim col As ListColumn

    If Len(id) = 0 Then Err.Raise vbObjectError + 516, , "Informe o ID do pedido."

    Set lo = Repo_GetTable(SHEET_NAME, TABLE_NAME)
    If lo Is Nothing Then Err.Raise vbObjectError + 517, , "Tabela de pedidos não encontrada."

    Set row = Repo_FindRowById(lo, "ID_Pedido", id)
    If row Is Nothing Then Err.Raise vbObjectError + 518, , "Pedido não localizado."

    Set result = CreateObject("Scripting.Dictionary")
    For Each col In lo.ListColumns
        result(col.Name) = Repo_GetValue(row, col.Name)
    Next col

    Set Pedido_Get = result
    Exit Function
EH:
    MsgBox "Erro ao obter pedido: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Pedido_List(ByVal q As String) As Collection
    On Error GoTo EH

    Dim lo As ListObject
    Dim result As New Collection
    Dim row As ListRow
    Dim matchField As String
    Dim dto As Object

    Set lo = Repo_GetTable(SHEET_NAME, TABLE_NAME)
    If lo Is Nothing Then
        Set Pedido_List = result
        Exit Function
    End If

    If Not lo.DataBodyRange Is Nothing Then
        For Each row In lo.ListRows
            If Len(q) = 0 _
               Or Repo_TextMatch(Repo_GetValue(row, "Descricao"), q) _
               Or Repo_TextMatch(Repo_GetValue(row, "ID_Cliente"), q) Then
                Set dto = CreateObject("Scripting.Dictionary")
                dto("ID_Pedido") = Repo_GetValue(row, "ID_Pedido")
                dto("Descricao") = Repo_GetValue(row, "Descricao")
                dto("ID_Cliente") = Repo_GetValue(row, "ID_Cliente")
                dto("Status") = Repo_GetValue(row, "Status")
                result.Add dto
            End If
        Next row
    End If

    Set Pedido_List = result
    Exit Function
EH:
    MsgBox "Erro ao listar pedidos: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Sub Pedido_MarcarConvertido(ByVal id As String)
    On Error GoTo EH

    Dim lo As ListObject
    Dim row As ListRow

    If Len(id) = 0 Then Exit Sub

    Set lo = Repo_GetTable(SHEET_NAME, TABLE_NAME)
    If lo Is Nothing Then Exit Sub

    Set row = Repo_FindRowById(lo, "ID_Pedido", id)
    If row Is Nothing Then Exit Sub

    Repo_SetValue row, "Status", "CONVERTIDO"
    Log_Add "PEDIDO", id, "CONVERTIDO", "Pedido convertido em OS"
    Exit Sub
EH:
    MsgBox "Erro ao marcar pedido convertido: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

