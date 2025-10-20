Attribute VB_Name = "modOS"
Option Explicit

' ============================================================================
' Module: modOS
' Description: Regras de negócio de Ordens de Serviço.
' ============================================================================

Private Function EnsureReceberTable() As ListObject
    Dim headers As Variant
    headers = Array("ID_Rec", "ID_OS", "Cliente", "Emissao", "Vencimento", "Valor", "Status", "Forma", "Competencia")
    Set EnsureReceberTable = EnsureTable(EnsureSheet("_FIN_RECEBER"), "T_RECEBER", headers)
End Function

Private Function SafeDtoValue(ByVal dto As Object, ByVal key As String, Optional ByVal defaultValue As Variant) As Variant
    If dto Is Nothing Then
        SafeDtoValue = defaultValue
    ElseIf TypeName(dto) = "Dictionary" Or TypeName(dto) = "Scripting.Dictionary" Then
        If dto.Exists(key) Then
            SafeDtoValue = dto.Item(key)
        Else
            SafeDtoValue = defaultValue
        End If
    Else
        On Error Resume Next
        SafeDtoValue = dto.Item(key)
        If Err.Number <> 0 Then
            SafeDtoValue = defaultValue
            Err.Clear
        End If
        On Error GoTo 0
    End If
End Function

Public Function OS_Abrir_FromPedido(ByVal idPedido As String) As String
    On Error GoTo EH

    Dim pedido As Object
    Dim hdr As Object

    Set pedido = Pedido_Get(idPedido)
    Set hdr = CreateObject("Scripting.Dictionary")
    hdr("ID_Cliente") = Nz(pedido("ID_Cliente"), "")
    hdr("Descricao") = Nz(pedido("Descricao"), "")
    hdr("Prazo") = Nz(pedido("Prazo"), "")
    hdr("PrecoAlvo") = Nz(pedido("PrecoPedido"), 0#)
    hdr("ModoOperacao") = Cfg_Get("ModoOperacao", "FERRAMENTARIA")

    OS_Abrir_FromPedido = OS_CreateFromPedido(idPedido, hdr)
    Exit Function
EH:
    MsgBox "Erro ao abrir OS do pedido: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Sub OS_Liberar(ByVal idOS As String)
    On Error GoTo EH

    OS_SetStatus idOS, "EMPRODUCAO"
    Reserva_GerarPorOS idOS
    Log_Add "OS", idOS, "OS_LIBERAR", "OS liberada para produção"
    Exit Sub
EH:
    MsgBox "Erro ao liberar OS: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Public Sub OS_Pausar(ByVal idOS As String)
    On Error GoTo EH
    OS_SetStatus idOS, "PAUSADA"
    Exit Sub
EH:
    MsgBox "Erro ao pausar OS: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Public Sub OS_Reabrir(ByVal idOS As String)
    On Error GoTo EH
    OS_SetStatus idOS, "EMPRODUCAO"
    Exit Sub
EH:
    MsgBox "Erro ao reabrir OS: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Public Sub OS_AguardandoFechamento(ByVal idOS As String)
    On Error GoTo EH

    If Apont_ExisteAberto(idOS) Then
        Err.Raise vbObjectError + 910, , "Existe apontamento em aberto. Finalize antes de prosseguir."
    End If

    OS_SetStatus idOS, "AGUARDANDO_FECHAMENTO"
    Exit Sub
EH:
    MsgBox "Erro ao mover OS para aguardando fechamento: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Public Sub OS_Fechar(ByVal idOS As String, ByRef precoFinal As Double)
    On Error GoTo EH

    Dim hdr As Object
    Dim custos As Object
    Dim markupCfg As Double
    Dim toleranciaCfg As Double
    Dim precoPedido As Double
    Dim modoOperacao As String
    Dim minimo As Double
    Dim maximo As Double
    Dim receberLo As ListObject
    Dim recRow As ListRow
    Dim idReceber As String

    If Apont_ExisteAberto(idOS) Then
        Err.Raise vbObjectError + 911, , "Há apontamentos em aberto para esta OS."
    End If

    Estoque_BaixaDefinitivaPorOS idOS

    Set hdr = OS_Get(idOS)
    Set custos = OS_CalcularCustos(idOS)

    modoOperacao = Nz(hdr("ModoOperacao"), Cfg_Get("ModoOperacao", "FERRAMENTARIA"))
    precoPedido = CDbl(ParseDouble(Nz(hdr("PrecoAlvo"), 0)))
    markupCfg = CDbl(ParseDouble(Cfg_Get("MarkupPadrao", "0,25")))
    toleranciaCfg = CDbl(ParseDouble(Cfg_Get("ToleranciaPrecoProduto", "0,05")))

    Select Case UCase$(modoOperacao)
        Case "FERRAMENTARIA"
            precoFinal = custos("Total") * (1 + markupCfg)
        Case Else
            minimo = precoPedido * (1 - toleranciaCfg)
            maximo = precoPedido * (1 + toleranciaCfg)
            precoFinal = custos("Total")
            If precoPedido > 0 Then precoFinal = precoPedido
            If precoFinal < minimo Or precoFinal > maximo Then
                hdr("MotivoPreco") = "Fora da tolerância (Sugerido: " & Format$(minimo, "0.00") & " - " & Format$(maximo, "0.00") & ")"
            End If
    End Select

    hdr("PrecoFechado") = precoFinal
    hdr("MarkupUsado") = markupCfg
    hdr("Status") = "FECHADA"

    OS_SaveHeader hdr
    OS_SetStatus idOS, "FECHADA"

    Set receberLo = EnsureReceberTable()
    idReceber = "REC-" & FxNextSeq("REC", 6, True)
    Set recRow = Repo_AddRow(receberLo)
    Repo_SetValue recRow, "ID_Rec", idReceber
    Repo_SetValue recRow, "ID_OS", idOS
    Repo_SetValue recRow, "Cliente", Nz(hdr("ID_Cliente"), "")
    Repo_SetValue recRow, "Emissao", Date
    Repo_SetValue recRow, "Vencimento", Date
    Repo_SetValue recRow, "Valor", precoFinal
    Repo_SetValue recRow, "Status", "ABERTO"
    Repo_SetValue recRow, "Forma", "BOLETO"
    Repo_SetValue recRow, "Competencia", Format$(Date, "yyyymm")

    Log_Add "OS", idOS, "OS_FECHAR", "OS fechada. Preço final: " & Format$(precoFinal, "0.00")
    Exit Sub
EH:
    MsgBox "Erro ao fechar OS: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Public Function OS_CalcularCustos(ByVal idOS As String) As Object
    On Error GoTo EH

    Dim resumo As Object
    Dim aponts As Collection
    Dim apont As Object
    Dim funcTable As ListObject
    Dim maqTable As ListObject
    Dim funcRow As ListRow
    Dim maqRow As ListRow
    Dim horas As Double
    Dim custoHoraFunc As Double
    Dim custoHoraMaq As Double
    Dim loEstoque As ListObject
    Dim row As ListRow

    Set resumo = CreateObject("Scripting.Dictionary")
    resumo("Materiais") = 0#
    resumo("Func") = 0#
    resumo("Maq") = 0#

    Set loEstoque = Repo_GetTable("_ESTOQUE", "T_EstoqueMov")
    If Not loEstoque Is Nothing And Not loEstoque.DataBodyRange Is Nothing Then
        For Each row In loEstoque.ListRows
            If StrComp(Repo_GetValue(row, "DocRef"), idOS, vbTextCompare) = 0 Then
                If Repo_TextMatch(Repo_GetValue(row, "TipoMov"), "BAIXA_DEF") Then
                    resumo("Materiais") = resumo("Materiais") + CDbl(Nz(Repo_GetValue(row, "Qtde"), 0)) * CDbl(Nz(Repo_GetValue(row, "CustoUnit"), 0))
                End If
            End If
        Next row
    End If

    Set aponts = Apont_ListByOS(idOS)
    Set funcTable = Repo_GetTable("_D_Func", "T_Funcionarios")
    Set maqTable = Repo_GetTable("_D_Maquina", "T_Maquinas")

    For Each apont In aponts
        horas = 0
        If Nz(apont("DataFim"), "") <> "" Then
            horas = (CDate(apont("DataFim")) - CDate(apont("DataIni"))) * 24
            If horas < 0 Then horas = 0
        End If

        custoHoraFunc = 0
        If Not funcTable Is Nothing And Not funcTable.DataBodyRange Is Nothing Then
            For Each funcRow In funcTable.ListRows
                If StrComp(Repo_GetValue(funcRow, "ID_Func"), Nz(apont("ID_Func"), ""), vbTextCompare) = 0 Then
                    custoHoraFunc = CDbl(ParseDouble(Nz(Repo_GetValue(funcRow, "CustoHora"), 0)))
                    Exit For
                End If
            Next funcRow
        End If
        resumo("Func") = resumo("Func") + horas * custoHoraFunc

        custoHoraMaq = 0
        If Not maqTable Is Nothing And Not maqTable.DataBodyRange Is Nothing Then
            For Each maqRow In maqTable.ListRows
                If StrComp(Repo_GetValue(maqRow, "ID_Maq"), Nz(apont("ID_Maq"), ""), vbTextCompare) = 0 Then
                    custoHoraMaq = CDbl(ParseDouble(Nz(Repo_GetValue(maqRow, "CustoHora"), 0)))
                    Exit For
                End If
            Next maqRow
        End If
        resumo("Maq") = resumo("Maq") + horas * custoHoraMaq
    Next apont

    resumo("Total") = resumo("Materiais") + resumo("Func") + resumo("Maq")

    Set OS_CalcularCustos = resumo
    Exit Function
EH:
    MsgBox "Erro ao calcular custos da OS: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

