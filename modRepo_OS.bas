Attribute VB_Name = "modRepo_OS"
Option Explicit

' ============================================================================
' Module: modRepo_OS
' Description: Operações de cabeçalho, itens e status de Ordens de Serviço.
' ============================================================================

Private Const SHEET_HDR As String = "_OS_HDR"
Private Const TABLE_HDR As String = "T_OS_HDR"
Private Const SHEET_ITENS As String = "_OS_ITENS"
Private Const TABLE_ITENS As String = "T_OS_ITENS"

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

Private Function EnsureHeaderTable() As ListObject
    Dim headers As Variant
    headers = Array("ID_OS", "DataAbertura", "ID_Cliente", "Descricao", "Prazo", "Status", _
                    "ModoOperacao", "PrecoAlvo", "PrecoFechado", "MarkupUsado", "Tolerancia", _
                    "MotivoPreco", "Resp", "Prioridade", "DataFechamento")
    Set EnsureHeaderTable = EnsureTable(EnsureSheet(SHEET_HDR), TABLE_HDR, headers)
End Function

Private Function EnsureItemTable() As ListObject
    Dim headers As Variant
    headers = Array("ID_OS", "SeqItem", "ID_ProdServ", "Descricao", "Qtde", "UM", "PrecoUnitPrev", _
                    "Roteiro_Seq", "Roteiro_Processo", "Roteiro_Maq", "Roteiro_SetupPrev", "Roteiro_TempoUnitPrev")
    Set EnsureItemTable = EnsureTable(EnsureSheet(SHEET_ITENS), TABLE_ITENS, headers)
End Function

Public Function OS_CreateFromPedido(ByVal idPedido As String, ByVal hdr As Object) As String
    On Error GoTo EH

    Dim lo As ListObject
    Dim row As ListRow
    Dim pedido As Object
    Dim idOS As String

    If Len(idPedido) = 0 Then Err.Raise vbObjectError + 610, , "Informe o pedido para criar a OS."

    Set pedido = Pedido_Get(idPedido)

    idOS = "OS-" & Format$(Date, "yyyy") & "-" & FxNextSeq("OS", 5, True)

    Set lo = EnsureHeaderTable()
    Set row = Repo_AddRow(lo)

    Repo_SetValue row, "ID_OS", idOS
    Repo_SetValue row, "DataAbertura", Nz(DtoValue(hdr, "DataAbertura", Date), Date)
    Repo_SetValue row, "ID_Cliente", Nz(DtoValue(hdr, "ID_Cliente", Nz(pedido("ID_Cliente"), "")), "")
    Repo_SetValue row, "Descricao", Nz(DtoValue(hdr, "Descricao", Nz(pedido("Descricao"), "")), "")
    Repo_SetValue row, "Prazo", Nz(DtoValue(hdr, "Prazo", Nz(pedido("Prazo"), "")), "")
    Repo_SetValue row, "Status", "ABERTA"
    Repo_SetValue row, "ModoOperacao", Nz(DtoValue(hdr, "ModoOperacao", Cfg_Get("ModoOperacao", "FERRAMENTARIA")), Cfg_Get("ModoOperacao", "FERRAMENTARIA"))
    Repo_SetValue row, "PrecoAlvo", Nz(DtoValue(hdr, "PrecoAlvo", Nz(pedido("PrecoPedido"), 0#)), 0#)
    Repo_SetValue row, "Resp", Nz(DtoValue(hdr, "Resp", ""), "")
    Repo_SetValue row, "Prioridade", Nz(DtoValue(hdr, "Prioridade", "Normal"), "Normal")
    Repo_SetValue row, "Tolerancia", Cfg_Get("ToleranciaPrecoProduto", "0,05")

    Log_Add "OS", idOS, "OS_CREATE", "OS criada a partir do pedido " & idPedido
    Pedido_MarcarConvertido idPedido

    OS_CreateFromPedido = idOS
    Exit Function
EH:
    MsgBox "Erro ao criar OS: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Sub OS_SaveHeader(ByVal hdr As Object)
    On Error GoTo EH

    Dim lo As ListObject
    Dim row As ListRow
    Dim idOS As String

    If hdr Is Nothing Then Err.Raise vbObjectError + 611, , "Informe os dados do cabeçalho."

    idOS = Nz(DtoValue(hdr, "ID_OS", ""), "")
    If Len(idOS) = 0 Then Err.Raise vbObjectError + 612, , "Informe o ID_OS."

    Set lo = EnsureHeaderTable()
    Set row = Repo_FindRowById(lo, "ID_OS", idOS)
    If row Is Nothing Then Set row = Repo_AddRow(lo)

    Repo_SetValue row, "ID_OS", idOS
    Repo_SetValue row, "DataAbertura", Nz(DtoValue(hdr, "DataAbertura", Repo_GetValue(row, "DataAbertura")), Repo_GetValue(row, "DataAbertura"))
    Repo_SetValue row, "ID_Cliente", Nz(DtoValue(hdr, "ID_Cliente", Repo_GetValue(row, "ID_Cliente")), Repo_GetValue(row, "ID_Cliente"))
    Repo_SetValue row, "Descricao", Nz(DtoValue(hdr, "Descricao", Repo_GetValue(row, "Descricao")), Repo_GetValue(row, "Descricao"))
    Repo_SetValue row, "Prazo", Nz(DtoValue(hdr, "Prazo", Repo_GetValue(row, "Prazo")), Repo_GetValue(row, "Prazo"))
    Repo_SetValue row, "Status", Nz(DtoValue(hdr, "Status", Repo_GetValue(row, "Status")), Repo_GetValue(row, "Status"))
    Repo_SetValue row, "ModoOperacao", Nz(DtoValue(hdr, "ModoOperacao", Repo_GetValue(row, "ModoOperacao")), Repo_GetValue(row, "ModoOperacao"))
    Repo_SetValue row, "PrecoAlvo", Nz(DtoValue(hdr, "PrecoAlvo", Repo_GetValue(row, "PrecoAlvo")), Repo_GetValue(row, "PrecoAlvo"))
    Repo_SetValue row, "PrecoFechado", Nz(DtoValue(hdr, "PrecoFechado", Repo_GetValue(row, "PrecoFechado")), Repo_GetValue(row, "PrecoFechado"))
    Repo_SetValue row, "MarkupUsado", Nz(DtoValue(hdr, "MarkupUsado", Repo_GetValue(row, "MarkupUsado")), Repo_GetValue(row, "MarkupUsado"))
    Repo_SetValue row, "Tolerancia", Nz(DtoValue(hdr, "Tolerancia", Repo_GetValue(row, "Tolerancia")), Repo_GetValue(row, "Tolerancia"))
    Repo_SetValue row, "MotivoPreco", Nz(DtoValue(hdr, "MotivoPreco", Repo_GetValue(row, "MotivoPreco")), Repo_GetValue(row, "MotivoPreco"))
    Repo_SetValue row, "Resp", Nz(DtoValue(hdr, "Resp", Repo_GetValue(row, "Resp")), Repo_GetValue(row, "Resp"))
    Repo_SetValue row, "Prioridade", Nz(DtoValue(hdr, "Prioridade", Repo_GetValue(row, "Prioridade")), Repo_GetValue(row, "Prioridade"))
    Repo_SetValue row, "DataFechamento", Nz(DtoValue(hdr, "DataFechamento", Repo_GetValue(row, "DataFechamento")), Repo_GetValue(row, "DataFechamento"))

    Log_Add "OS", idOS, "OS_SAVE_HDR", "Cabeçalho atualizado"
    Exit Sub
EH:
    MsgBox "Erro ao salvar cabeçalho da OS: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Public Function OS_AddItem(ByVal idOS As String, ByVal dto As Object) As Long
    On Error GoTo EH

    Dim lo As ListObject
    Dim row As ListRow
    Dim seq As Long
    Dim item As ListRow

    If Len(idOS) = 0 Then Err.Raise vbObjectError + 620, , "Informe o ID da OS."

    Set lo = EnsureItemTable()

    seq = 0
    If Not lo.DataBodyRange Is Nothing Then
        For Each item In lo.ListRows
                If StrComp(Repo_GetValue(item, "ID_OS"), idOS, vbTextCompare) = 0 Then
                    If CLng(Nz(Repo_GetValue(item, "SeqItem"), 0)) > seq Then
                        seq = CLng(Nz(Repo_GetValue(item, "SeqItem"), 0))
                    End If
            End If
        Next item
    End If
    seq = seq + 1

    Set row = Repo_AddRow(lo)
    Repo_SetValue row, "ID_OS", idOS
    Repo_SetValue row, "SeqItem", seq
    Repo_SetValue row, "ID_ProdServ", Nz(DtoValue(dto, "ID_ProdServ", ""), "")
    Repo_SetValue row, "Descricao", Nz(DtoValue(dto, "Descricao", ""), "")
    Repo_SetValue row, "Qtde", Nz(DtoValue(dto, "Qtde", 1), 1)
    Repo_SetValue row, "UM", Nz(DtoValue(dto, "UM", "UN"), "UN")
    Repo_SetValue row, "PrecoUnitPrev", Nz(DtoValue(dto, "PrecoUnitPrev", 0#), 0#)
    Repo_SetValue row, "Roteiro_Seq", Nz(DtoValue(dto, "Roteiro_Seq", 0), 0)
    Repo_SetValue row, "Roteiro_Processo", Nz(DtoValue(dto, "Roteiro_Processo", ""), "")
    Repo_SetValue row, "Roteiro_Maq", Nz(DtoValue(dto, "Roteiro_Maq", ""), "")
    Repo_SetValue row, "Roteiro_SetupPrev", Nz(DtoValue(dto, "Roteiro_SetupPrev", 0#), 0#)
    Repo_SetValue row, "Roteiro_TempoUnitPrev", Nz(DtoValue(dto, "Roteiro_TempoUnitPrev", 0#), 0#)

    Log_Add "OS", idOS, "OS_ADD_ITEM", "Item " & seq & " registrado"
    OS_AddItem = seq
    Exit Function
EH:
    MsgBox "Erro ao adicionar item: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function OS_ListByStatus(ByVal status As String) As Collection
    On Error GoTo EH

    Dim lo As ListObject
    Dim col As ListRow
    Dim dto As Object
    Dim result As New Collection

    Set lo = Repo_GetTable(SHEET_HDR, TABLE_HDR)
    If lo Is Nothing Then
        Set OS_ListByStatus = result
        Exit Function
    End If

    If lo.DataBodyRange Is Nothing Then
        Set OS_ListByStatus = result
        Exit Function
    End If

    For Each col In lo.ListRows
        If Len(status) = 0 Or StrComp(Repo_GetValue(col, "Status"), status, vbTextCompare) = 0 Then
            Set dto = CreateObject("Scripting.Dictionary")
            dto("ID_OS") = Repo_GetValue(col, "ID_OS")
            dto("Descricao") = Repo_GetValue(col, "Descricao")
            dto("Status") = Repo_GetValue(col, "Status")
            dto("Prazo") = Repo_GetValue(col, "Prazo")
            result.Add dto
        End If
    Next col

    Set OS_ListByStatus = result
    Exit Function
EH:
    MsgBox "Erro ao listar OS: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function OS_Get(ByVal idOS As String) As Object
    On Error GoTo EH

    Dim lo As ListObject
    Dim row As ListRow
    Dim dto As Object
    Dim col As ListColumn

    If Len(idOS) = 0 Then Err.Raise vbObjectError + 621, , "Informe o ID da OS."

    Set lo = Repo_GetTable(SHEET_HDR, TABLE_HDR)
    If lo Is Nothing Then Err.Raise vbObjectError + 622, , "Tabela de OS não encontrada."

    Set row = Repo_FindRowById(lo, "ID_OS", idOS)
    If row Is Nothing Then Err.Raise vbObjectError + 623, , "OS não localizada."

    Set dto = CreateObject("Scripting.Dictionary")
    For Each col In lo.ListColumns
        dto(col.Name) = Repo_GetValue(row, col.Name)
    Next col

    Set OS_Get = dto
    Exit Function
EH:
    MsgBox "Erro ao obter OS: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Sub OS_SetStatus(ByVal idOS As String, ByVal novoStatus As String)
    On Error GoTo EH

    Dim lo As ListObject
    Dim row As ListRow
    Dim itens As ListObject
    Dim temItem As Boolean
    Dim itemRow As ListRow

    If Len(idOS) = 0 Then Err.Raise vbObjectError + 624, , "Informe o ID da OS."

    Set lo = EnsureHeaderTable()
    Set row = Repo_FindRowById(lo, "ID_OS", idOS)
    If row Is Nothing Then Err.Raise vbObjectError + 625, , "OS não localizada."

    If StrComp(novoStatus, "EMPRODUCAO", vbTextCompare) = 0 Then
        Set itens = EnsureItemTable()
        temItem = False
        If Not itens.DataBodyRange Is Nothing Then
            For Each itemRow In itens.ListRows
                If StrComp(Repo_GetValue(itemRow, "ID_OS"), idOS, vbTextCompare) = 0 Then
                    temItem = True
                    Exit For
                End If
            Next itemRow
        End If
        If Not temItem Then Err.Raise vbObjectError + 626, , "Inclua ao menos um item antes de liberar."
    End If

    Repo_SetValue row, "Status", novoStatus
    If StrComp(novoStatus, "FECHADA", vbTextCompare) = 0 Then
        Repo_SetValue row, "DataFechamento", Date
    ElseIf StrComp(novoStatus, "ABERTA", vbTextCompare) = 0 Then
        Repo_SetValue row, "DataFechamento", ""
    End If
    Log_Add "OS", idOS, "OS_SET_STATUS", "Status definido para " & novoStatus
    Exit Sub
EH:
    MsgBox "Erro ao alterar status da OS: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

