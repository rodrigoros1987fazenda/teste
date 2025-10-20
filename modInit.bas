Attribute VB_Name = "modInit"
Option Explicit

Public Sub Init_All()
    On Error GoTo EH

    ' Protege a aplicação durante a rotina de inicialização.
    SafeApp False

    ' Configurações e LOG sempre garantidos primeiro.
    Cfg_Ensure
    Cfg_Advanced_Ensure
    Call EnsureLogInfrastructure
    Security_Ensure
    Audit_Ensure

    ' Garante cadastros, produção, estoque e financeiro.
    EnsureDomainTables

    ' Garante folhas de impressão visíveis e limpas.
    PreparePrintSheets

    ' Oculta o back-end mantendo apenas as folhas liberadas.
    HideBackEnd

    ' Registra o término da configuração e abre a tela inicial.
    Log_Add "SYSTEM", "-", "INIT", "Setup concluído"
    frmHome_Show

    SafeApp True
    Exit Sub

EH:
    SafeApp True
    MsgBox "Ocorreu um erro durante a inicialização: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub EnsureLogInfrastructure()
    Dim ws As Worksheet

    Set ws = EnsureSheet("_LOG")
    Call EnsureTable(ws, "T_LOG", Array("DataHora", "Usuario", "Entidade", "ID", "Acao", "Detalhe"))
End Sub

Private Sub EnsureDomainTables()
    ' Cadastros principais.
    EnsureTableOnSheet "_D_Cliente", "T_Clientes", Array("ClienteID", "Nome", "Documento", "Telefone", "Email", "Ativo")
    EnsureTableOnSheet "_D_Fornecedor", "T_Fornecedores", Array("FornecedorID", "Nome", "Documento", "Telefone", "Email", "Ativo")
    EnsureTableOnSheet "_D_Func", "T_Funcionarios", Array("FuncionarioID", "Nome", "Cargo", "Telefone", "Email", "Ativo")
    EnsureTableOnSheet "_D_Maquina", "T_Maquinas", Array("MaquinaID", "Descricao", "Modelo", "NumeroSerie", "Ativa")
    EnsureTableOnSheet "_D_Processo", "T_Processos", Array("ProcessoID", "Descricao", "CentroCusto", "Ativo")
    EnsureTableOnSheet "_D_Material", "T_Material", Array("MaterialID", "Descricao", "Unidade", "CustoPadrao", "Ativo")
    EnsureTableOnSheet "_D_Produto", "T_Produto", Array("ProdutoID", "Descricao", "Tipo", "Unidade", "PrecoBase", "Ativo")

    ' Ordem de serviço e apontamentos.
    EnsureTableOnSheet "_OS_HDR", "T_OS_HDR", Array("ID_OS", "DataAbertura", "ID_Cliente", "Descricao", "Prazo", "Status", _
                                                  "ModoOperacao", "PrecoAlvo", "PrecoFechado", "MarkupUsado", "Tolerancia", _
                                                  "MotivoPreco", "Resp", "Prioridade", "DataFechamento")
    EnsureTableOnSheet "_OS_ITENS", "T_OS_ITENS", Array("ID_OS", "SeqItem", "ID_ProdServ", "Descricao", "Qtde", "UM", _
                                                     "PrecoUnitPrev", "Roteiro_Seq", "Roteiro_Processo", "Roteiro_Maq", _
                                                     "Roteiro_SetupPrev", "Roteiro_TempoUnitPrev")
    EnsureTableOnSheet "_APONT", "T_APONT", Array("ID_Apont", "ID_OS", "SeqItem", "DataIni", "DataFim", "ID_Func", "ID_Maq", _
                                               "ID_Processo", "QtdeBoa", "QtdeRefugo", "Obs", "LotePapelID")
    EnsureTableOnSheet "_APONT_PARADA", "T_PARADA", Array("ID_Parada", "DataIni", "DataFim", "ID_Maq", "Motivo", "OS_Ref", "Obs")

    ' Estoque e reservas.
    EnsureTableOnSheet "_ESTOQUE", "T_EstoqueMov", Array("ID_Item", "TipoItem", "Data", "TipoMov", "Qtde", "UM", "CustoUnit", _
                                                        "DocRef", "SaldoResult", "Motivo", "Lote")
    EnsureTableOnSheet "_RESERVA", "T_Reserva", Array("ID_OS", "ID_Material", "QtdePrev", "UM")

    ' Financeiro.
    EnsureTableOnSheet "_FIN_RECEBER", "T_RECEBER", Array("ID_Rec", "ID_OS", "Cliente", "Emissao", "Vencimento", "Valor", "Status", "Forma", "Competencia")
    EnsureTableOnSheet "_FIN_PAGAR", "T_PAGAR", Array("ID_Pag", "Fornecedor", "Emissao", "Vencimento", "Valor", "Categoria", "CentroCusto", "Status", "Forma", "Competencia")
    EnsureTableOnSheet "_FIN_CAIXA", "T_CAIXA", Array("ID_Cx", "Data", "Tipo", "Valor", "DocRef", "Historico", "SaldoAcumulado")

    ' Indicadores Lean.
    EnsureTableOnSheet "_LEAN_DASH", "T_KPI_DIA", Array("Data", "Maq", "OEE", "Disponibilidade", "Performance", "Qualidade", "Takt", "WIP", "Throughput")
End Sub

Private Sub PreparePrintSheets()
    Dim wsPrnOS As Worksheet
    Dim wsPrnRecibo As Worksheet
    Dim wsPrnLean As Worksheet
    Dim wsPrnLead As Worksheet

    Set wsPrnOS = EnsureSheet("_PRN_OS", True)
    wsPrnOS.Cells.Clear
    wsPrnOS.Visible = xlSheetVisible

    Set wsPrnRecibo = EnsureSheet("_PRN_RECIBO", True)
    wsPrnRecibo.Cells.Clear
    wsPrnRecibo.Visible = xlSheetVisible

    Set wsPrnLean = EnsureSheet("_PRN_LEAN_OEE", True)
    wsPrnLean.Cells.Clear
    wsPrnLean.Visible = xlSheetVisible

    Set wsPrnLead = EnsureSheet("_PRN_LEAN_LEAD", True)
    wsPrnLead.Cells.Clear
    wsPrnLead.Visible = xlSheetVisible
End Sub

Private Sub EnsureTableOnSheet(ByVal sheetName As String, ByVal tableName As String, ByVal headers As Variant, Optional ByVal startCell As String = "A1")
    Dim ws As Worksheet

    Set ws = EnsureSheet(sheetName)
    Call EnsureTable(ws, tableName, headers, startCell)
End Sub

Private Sub HideBackEnd()
    Dim wb As Workbook
    Dim ws As Worksheet

    Set wb = ThisWorkbook

    For Each ws In wb.Worksheets
        If Left$(ws.Name, 1) = "_" Then
            Select Case UCase$(ws.Name)
                Case "_PRN_OS", "_PRN_RECIBO", "_PRN_LEAN_OEE", "_PRN_LEAN_LEAD", "_CFG"
                    ws.Visible = xlSheetVisible
                Case Else
                    ws.Visible = xlSheetVeryHidden
            End Select
        End If
    Next ws
End Sub

Public Sub frmHome_Show()
    On Error GoTo EH

    Dim frm As Object

    Set frm = VBA.UserForms.Add("frmHome")
    frm.Show
    Unload frm
    Set frm = Nothing

    Exit Sub
EH:
    If Not frm Is Nothing Then
        On Error Resume Next
        Unload frm
        Set frm = Nothing
        On Error GoTo 0
    End If

    MsgBox "Não foi possível abrir a tela inicial: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub
