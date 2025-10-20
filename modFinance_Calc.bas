Attribute VB_Name = "modFinance_Calc"
Option Explicit

' ============================================================================
' Module: modFinance_Calc
' Description: Cálculos de DRE, balanço simplificado e ponto de equilíbrio.
' ============================================================================

Public Function DRE_Calcular(ByVal periodoIni As Date, ByVal periodoFim As Date) As Object
    On Error GoTo EH

    Dim result As Object
    Dim receitaBruta As Double
    Dim impostosPerc As Double
    Dim impostosValor As Double
    Dim receitaLiquida As Double
    Dim cmv As Double
    Dim despesasFixas As Double
    Dim lucroOperacional As Double

    receitaBruta = SomaReceitaRecebida(periodoIni, periodoFim)
    impostosPerc = ParseDouble(Nz(Cfg_Get("AliquotaImpostosReceita", "6"), "6")) / 100#
    impostosValor = receitaBruta * impostosPerc
    receitaLiquida = receitaBruta - impostosValor
    cmv = SomaBaixasDef(periodoIni, periodoFim)
    despesasFixas = SomaPagamentosFixos(periodoIni, periodoFim)
    lucroOperacional = receitaLiquida - cmv - despesasFixas

    Set result = CreateObject("Scripting.Dictionary")
    result("ReceitaBruta") = receitaBruta
    result("ImpostosPerc") = impostosPerc
    result("Impostos") = impostosValor
    result("ReceitaLiquida") = receitaLiquida
    result("CMV") = cmv
    result("DespesasFixas") = despesasFixas
    result("LucroOperacional") = lucroOperacional

    Set DRE_Calcular = result
    Exit Function
EH:
    MsgBox "Não foi possível calcular a DRE: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Balanco_Simplificado(ByVal dataRef As Date) As Object
    On Error GoTo EH

    Dim result As Object
    Dim caixaSaldo As Double
    Dim estoqueValor As Double
    Dim aPagar As Double
    Dim aReceber As Double
    Dim ativos As Double
    Dim passivos As Double

    caixaSaldo = Caixa_SaldoEm(dataRef)
    estoqueValor = 0# ' Placeholder: avaliação de estoque não implementada nesta fase.
    aPagar = SomaAPagarAberto(dataRef)
    aReceber = SomaAReceberAberto(dataRef)

    ativos = caixaSaldo + estoqueValor
    passivos = aPagar + aReceber

    Set result = CreateObject("Scripting.Dictionary")
    result("Caixa") = caixaSaldo
    result("Estoque") = estoqueValor
    result("APagarAberto") = aPagar
    result("AReceberAberto") = aReceber
    result("Ativos") = ativos
    result("Passivos") = passivos
    result("PatrimonioLiquido") = ativos - passivos

    Set Balanco_Simplificado = result
    Exit Function
EH:
    MsgBox "Não foi possível calcular o balanço simplificado: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function PE_Calcular(ByVal receitaMensal As Double, ByVal custosFixos As Double, ByVal margemContrib As Double) As Double
    On Error GoTo EH

    If margemContrib <= 0 Then Err.Raise vbObjectError + 400, "PE_Calcular", "Informe uma margem de contribuição maior que zero."
    PE_Calcular = custosFixos / margemContrib
    Exit Function
EH:
    MsgBox "Não foi possível calcular o ponto de equilíbrio: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Private Function SomaReceitaRecebida(ByVal dtIni As Date, ByVal dtFim As Date) As Double
    Dim lo As ListObject
    Dim row As ListRow
    Dim emissao As Variant
    Dim status As String

    Set lo = Repo_GetTable("_FIN_RECEBER", "T_RECEBER")
    If lo Is Nothing Then Exit Function
    If lo.DataBodyRange Is Nothing Then Exit Function

    For Each row In lo.ListRows
        status = UCase$(Nz(Repo_GetValue(row, "Status"), vbNullString))
        If status = "RECEBIDO" Then
            emissao = Nz(Repo_GetValue(row, "Emissao"), vbNullString)
            If IsDate(emissao) Then
                If CDate(emissao) >= dtIni And CDate(emissao) <= dtFim Then
                    SomaReceitaRecebida = SomaReceitaRecebida + CDbl(Nz(Repo_GetValue(row, "Valor"), 0#))
                End If
            End If
        End If
    Next row
End Function

Private Function SomaBaixasDef(ByVal dtIni As Date, ByVal dtFim As Date) As Double
    Dim lo As ListObject
    Dim row As ListRow
    Dim dataMov As Variant

    Set lo = Repo_GetTable("_ESTOQUE", "T_EstoqueMov")
    If lo Is Nothing Then Exit Function
    If lo.DataBodyRange Is Nothing Then Exit Function

    For Each row In lo.ListRows
        If UCase$(Nz(Repo_GetValue(row, "TipoMov"), vbNullString)) = "BAIXA_DEF" Then
            dataMov = Nz(Repo_GetValue(row, "Data"), vbNullString)
            If IsDate(dataMov) Then
                If CDate(dataMov) >= dtIni And CDate(dataMov) <= dtFim Then
                    SomaBaixasDef = SomaBaixasDef + CDbl(Nz(Repo_GetValue(row, "CustoUnit"), 0#)) * CDbl(Nz(Repo_GetValue(row, "Qtde"), 0#))
                End If
            End If
        End If
    Next row
End Function

Private Function SomaPagamentosFixos(ByVal dtIni As Date, ByVal dtFim As Date) As Double
    Dim lo As ListObject
    Dim row As ListRow
    Dim emissao As Variant
    Dim categoria As String
    Dim status As String

    Set lo = Repo_GetTable("_FIN_PAGAR", "T_PAGAR")
    If lo Is Nothing Then Exit Function
    If lo.DataBodyRange Is Nothing Then Exit Function

    For Each row In lo.ListRows
        categoria = UCase$(Nz(Repo_GetValue(row, "Categoria"), vbNullString))
        status = UCase$(Nz(Repo_GetValue(row, "Status"), vbNullString))
        If categoria = "FIXA" And status = "PAGO" Then
            emissao = Nz(Repo_GetValue(row, "Emissao"), vbNullString)
            If IsDate(emissao) Then
                If CDate(emissao) >= dtIni And CDate(emissao) <= dtFim Then
                    SomaPagamentosFixos = SomaPagamentosFixos + CDbl(Nz(Repo_GetValue(row, "Valor"), 0#))
                End If
            End If
        End If
    Next row
End Function

Private Function SomaAPagarAberto(ByVal dataRef As Date) As Double
    Dim lo As ListObject
    Dim row As ListRow
    Dim status As String
    Dim venc As Variant

    Set lo = Repo_GetTable("_FIN_PAGAR", "T_PAGAR")
    If lo Is Nothing Then Exit Function
    If lo.DataBodyRange Is Nothing Then Exit Function

    For Each row In lo.ListRows
        status = UCase$(Nz(Repo_GetValue(row, "Status"), vbNullString))
        If status = "A_VENCER" Or status = "VENCIDO" Then
            venc = Nz(Repo_GetValue(row, "Vencimento"), vbNullString)
            If IsDate(venc) Then
                If CDate(venc) >= dataRef Then
                    SomaAPagarAberto = SomaAPagarAberto + CDbl(Nz(Repo_GetValue(row, "Valor"), 0#))
                End If
            Else
                SomaAPagarAberto = SomaAPagarAberto + CDbl(Nz(Repo_GetValue(row, "Valor"), 0#))
            End If
        End If
    Next row
End Function

Private Function SomaAReceberAberto(ByVal dataRef As Date) As Double
    Dim lo As ListObject
    Dim row As ListRow
    Dim status As String
    Dim venc As Variant

    Set lo = Repo_GetTable("_FIN_RECEBER", "T_RECEBER")
    If lo Is Nothing Then Exit Function
    If lo.DataBodyRange Is Nothing Then Exit Function

    For Each row In lo.ListRows
        status = UCase$(Nz(Repo_GetValue(row, "Status"), vbNullString))
        If status = "A_VENCER" Or status = "VENCIDO" Then
            venc = Nz(Repo_GetValue(row, "Vencimento"), vbNullString)
            If IsDate(venc) Then
                If CDate(venc) >= dataRef Then
                    SomaAReceberAberto = SomaAReceberAberto + CDbl(Nz(Repo_GetValue(row, "Valor"), 0#))
                End If
            Else
                SomaAReceberAberto = SomaAReceberAberto + CDbl(Nz(Repo_GetValue(row, "Valor"), 0#))
            End If
        End If
    Next row
End Function
