Attribute VB_Name = "modFluxoCaixa"
Option Explicit

' ============================================================================
' Module: modFluxoCaixa
' Description: Geração de fluxo de caixa projetado.
' ============================================================================

Public Function Fluxo_Gerar(ByVal dtIni As Date, ByVal dtFim As Date) As Object
    On Error GoTo EH

    Dim result As Object
    Dim entradas As New Collection
    Dim saidas As New Collection
    Dim projecao As New Collection
    Dim saldoInicial As Double
    Dim entradasDaily As Object
    Dim saidasDaily As Object
    Dim dia As Date
    Dim key As String
    Dim saldo As Double

    Set result = CreateObject("Scripting.Dictionary")
    Set entradasDaily = CreateObject("Scripting.Dictionary")
    Set saidasDaily = CreateObject("Scripting.Dictionary")

    saldoInicial = Caixa_SaldoEm(DateAdd("d", -1, dtIni))
    result("SaldoInicial") = saldoInicial

    PreencherEntradas dtIni, dtFim, entradas, entradasDaily
    PreencherSaidas dtIni, dtFim, saidas, saidasDaily

    saldo = saldoInicial
    For dia = dtIni To dtFim
        key = Format$(dia, "yyyymmdd")
        saldo = saldo + Nz(GetDictNumber(entradasDaily, key), 0#) - Nz(GetDictNumber(saidasDaily, key), 0#)
        projecao.Add CriarLinhaProjecao(dia, saldo)
    Next dia

    result("Entradas") = entradas
    result("Saidas") = saidas
    result("Projecao") = projecao

    Set Fluxo_Gerar = result
    Exit Function
EH:
    MsgBox "Não foi possível gerar o fluxo de caixa: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Fluxo_TabelaDestino(Optional ByVal shName As String = "_FIN_FLUXO") As ListObject
    On Error GoTo EH

    Dim ws As Worksheet

    Set ws = EnsureSheet(shName, True)
    Set Fluxo_TabelaDestino = EnsureTable(ws, "T_FLUXO", Array("Data", "Entradas", "Saidas", "Saldo"))

    Exit Function
EH:
    MsgBox "Não foi possível garantir a tabela de fluxo de caixa: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Sub Fluxo_PreencherTabela(ByVal dtIni As Date, ByVal dtFim As Date)
    On Error GoTo EH

    Dim lo As ListObject
    Dim info As Object
    Dim dia As Date
    Dim row As ListRow
    Dim entradasDaily As Object
    Dim saidasDaily As Object
    Dim key As String
    Dim saldo As Double

    If dtFim < dtIni Then Err.Raise vbObjectError + 300, "Fluxo_PreencherTabela", "Período inválido."

    Set info = Fluxo_Gerar(dtIni, dtFim)
    Set lo = Fluxo_TabelaDestino()

    If Not lo.DataBodyRange Is Nothing Then
        lo.DataBodyRange.Delete
    End If

    Set entradasDaily = AgruparPorData(info("Entradas"))
    Set saidasDaily = AgruparPorData(info("Saidas"))
    saldo = Nz(info("SaldoInicial"), 0#)

    For dia = dtIni To dtFim
        key = Format$(dia, "yyyymmdd")
        Set row = Repo_AddRow(lo)
        Repo_SetValue row, "Data", dia
        Repo_SetValue row, "Entradas", Nz(GetDictNumber(entradasDaily, key), 0#)
        Repo_SetValue row, "Saidas", Nz(GetDictNumber(saidasDaily, key), 0#)
        saldo = saldo + Nz(GetDictNumber(entradasDaily, key), 0#) - Nz(GetDictNumber(saidasDaily, key), 0#)
        Repo_SetValue row, "Saldo", saldo
    Next dia

    Exit Sub
EH:
    MsgBox "Não foi possível preencher a tabela de fluxo de caixa: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub PreencherEntradas(ByVal dtIni As Date, ByVal dtFim As Date, ByRef destino As Collection, ByRef acumulado As Object)
    Dim lo As ListObject
    Dim row As ListRow
    Dim venc As Variant
    Dim status As String
    Dim item As Object
    Dim key As String

    Set lo = Repo_GetTable("_FIN_RECEBER", "T_RECEBER")
    If lo Is Nothing Then Exit Sub
    If lo.DataBodyRange Is Nothing Then Exit Sub

    For Each row In lo.ListRows
        status = UCase$(Nz(Repo_GetValue(row, "Status"), vbNullString))
        If status = "A_VENCER" Or status = "VENCIDO" Then
            venc = Nz(Repo_GetValue(row, "Vencimento"), vbNullString)
            If IsDate(venc) Then
                If CDate(venc) >= dtIni And CDate(venc) <= dtFim Then
                    Set item = CreateObject("Scripting.Dictionary")
                    item("Data") = CDate(venc)
                    item("Valor") = CDbl(Nz(Repo_GetValue(row, "Valor"), 0#))
                    item("Fonte") = Nz(Repo_GetValue(row, "Cliente"), vbNullString)
                    item("DocRef") = Nz(Repo_GetValue(row, "ID_Rec"), vbNullString)
                    destino.Add item

                    key = Format$(item("Data"), "yyyymmdd")
                    acumulado(key) = Nz(GetDictNumber(acumulado, key), 0#) + item("Valor")
                End If
            End If
        End If
    Next row
End Sub

Private Sub PreencherSaidas(ByVal dtIni As Date, ByVal dtFim As Date, ByRef destino As Collection, ByRef acumulado As Object)
    Dim lo As ListObject
    Dim row As ListRow
    Dim venc As Variant
    Dim status As String
    Dim item As Object
    Dim key As String

    Set lo = Repo_GetTable("_FIN_PAGAR", "T_PAGAR")
    If lo Is Nothing Then Exit Sub
    If lo.DataBodyRange Is Nothing Then Exit Sub

    For Each row In lo.ListRows
        status = UCase$(Nz(Repo_GetValue(row, "Status"), vbNullString))
        If status = "A_VENCER" Or status = "VENCIDO" Then
            venc = Nz(Repo_GetValue(row, "Vencimento"), vbNullString)
            If IsDate(venc) Then
                If CDate(venc) >= dtIni And CDate(venc) <= dtFim Then
                    Set item = CreateObject("Scripting.Dictionary")
                    item("Data") = CDate(venc)
                    item("Valor") = CDbl(Nz(Repo_GetValue(row, "Valor"), 0#))
                    item("Fonte") = Nz(Repo_GetValue(row, "Fornecedor"), vbNullString)
                    item("DocRef") = Nz(Repo_GetValue(row, "ID_Pag"), vbNullString)
                    destino.Add item

                    key = Format$(item("Data"), "yyyymmdd")
                    acumulado(key) = Nz(GetDictNumber(acumulado, key), 0#) + item("Valor")
                End If
            End If
        End If
    Next row
End Sub

Private Function CriarLinhaProjecao(ByVal dia As Date, ByVal saldo As Double) As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict("Data") = dia
    dict("SaldoProjetado") = saldo
    Set CriarLinhaProjecao = dict
End Function

Private Function AgruparPorData(ByVal itens As Collection) As Object
    Dim dict As Object
    Dim idx As Long
    Dim item As Object
    Dim key As String

    Set dict = CreateObject("Scripting.Dictionary")

    For idx = 1 To itens.Count
        Set item = itens(idx)
        key = Format$(item("Data"), "yyyymmdd")
        dict(key) = Nz(GetDictNumber(dict, key), 0#) + Nz(item("Valor"), 0#)
    Next idx

    Set AgruparPorData = dict
End Function

Private Function GetDictNumber(ByVal dict As Object, ByVal key As String) As Double
    If dict.Exists(key) Then
        GetDictNumber = CDbl(dict(key))
    Else
        GetDictNumber = 0#
    End If
End Function
