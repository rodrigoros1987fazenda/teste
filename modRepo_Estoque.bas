Attribute VB_Name = "modRepo_Estoque"
Option Explicit

' ============================================================================
' Module: modRepo_Estoque
' Description: Registro de movimentações de estoque vinculadas a OS.
' ============================================================================

Private Const SHEET_NAME As String = "_ESTOQUE"
Private Const TABLE_NAME As String = "T_EstoqueMov"

Private Function EnsureEstoqueTable() As ListObject
    Dim headers As Variant
    headers = Array("ID_Item", "TipoItem", "Data", "TipoMov", "Qtde", "UM", "CustoUnit", _
                    "DocRef", "SaldoResult", "Motivo", "Lote")
    Set EnsureEstoqueTable = EnsureTable(EnsureSheet(SHEET_NAME), TABLE_NAME, headers)
End Function

Public Sub Estoque_BaixaProvisoria(ByVal idOS As String, ByVal idMaterial As String, ByVal qtde As Double, ByVal um As String, Optional ByVal motivo As String = "CONSUMO_PRODUCAO")
    On Error GoTo EH

    Dim lo As ListObject
    Dim row As ListRow

    If Len(idOS) = 0 Or Len(idMaterial) = 0 Then Exit Sub

    Set lo = EnsureEstoqueTable()
    Set row = Repo_AddRow(lo)

    Repo_SetValue row, "ID_Item", idMaterial
    Repo_SetValue row, "TipoItem", "MATERIAL"
    Repo_SetValue row, "Data", Now
    Repo_SetValue row, "TipoMov", "BAIXA_PROV"
    Repo_SetValue row, "Qtde", qtde
    Repo_SetValue row, "UM", Nz(um, "UN")
    Repo_SetValue row, "CustoUnit", 0#
    Repo_SetValue row, "DocRef", idOS
    Repo_SetValue row, "SaldoResult", ""
    Repo_SetValue row, "Motivo", motivo
    Repo_SetValue row, "Lote", ""

    Log_Add "ESTOQUE", idOS, "BAIXA_PROV", "Material " & idMaterial & " - " & qtde
    Exit Sub
EH:
    MsgBox "Erro na baixa provisória: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Public Sub Estoque_BaixaDefinitivaPorOS(ByVal idOS As String)
    On Error GoTo EH

    Dim lo As ListObject
    Dim row As ListRow
    Dim reservas As Collection
    Dim resumoDict As Object
    Dim key As Variant
    Dim consumido As Double
    Dim reservado As Double
    Dim reservaItem As Object

    If Len(idOS) = 0 Then Exit Sub

    Set lo = EnsureEstoqueTable()
    If lo.DataBodyRange Is Nothing Then Exit Sub

    Set reservas = Reserva_List(idOS)

    For Each row In lo.ListRows
        If StrComp(Repo_GetValue(row, "DocRef"), idOS, vbTextCompare) = 0 Then
            If StrComp(Repo_GetValue(row, "TipoMov"), "BAIXA_PROV", vbTextCompare) = 0 Then
                Repo_SetValue row, "TipoMov", "BAIXA_DEF"
                Log_Add "ESTOQUE", idOS, "BAIXA_DEF", "Material " & Repo_GetValue(row, "ID_Item")
            End If
        End If
    Next row

    ' Ajustes simples comparando reservas x consumos definitivos
    If reservas.Count > 0 Then
        Set resumoDict = CreateObject("Scripting.Dictionary")
        For Each row In lo.ListRows
            If StrComp(Repo_GetValue(row, "DocRef"), idOS, vbTextCompare) = 0 Then
                If StrComp(Repo_GetValue(row, "TipoMov"), "BAIXA_DEF", vbTextCompare) = 0 Then
                    key = Repo_GetValue(row, "ID_Item")
                    If Not resumoDict.Exists(key) Then resumoDict.Add key, 0#
                    resumoDict(key) = resumoDict(key) + CDbl(Nz(Repo_GetValue(row, "Qtde"), 0))
                End If
            End If
        Next row

        For Each key In resumoDict.Keys
            consumido = resumoDict(key)
            reservado = 0
            For Each reservaItem In reservas
                If StrComp(reservaItem("ID_Material"), key, vbTextCompare) = 0 Then
                    reservado = reservado + CDbl(Nz(reservaItem("QtdePrev"), 0))
                End If
            Next reservaItem

            If Abs(consumido - reservado) > 0.0001 Then
                Estoque_Ajuste key, consumido - reservado, idOS, "AJUSTE_OPERACIONAL"
            End If
        Next key
    End If

    Exit Sub
EH:
    MsgBox "Erro na baixa definitiva: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Public Sub Estoque_EntradaAjuste(ByVal idMaterial As String, ByVal qtde As Double, ByVal idOS As String, Optional ByVal motivo As String = "AJUSTE_ENTRADA")
    On Error GoTo EH

    Dim lo As ListObject
    Dim row As ListRow

    Set lo = EnsureEstoqueTable()
    Set row = Repo_AddRow(lo)

    Repo_SetValue row, "ID_Item", idMaterial
    Repo_SetValue row, "TipoItem", "MATERIAL"
    Repo_SetValue row, "Data", Now
    Repo_SetValue row, "TipoMov", "AJUSTE_ENTRADA"
    Repo_SetValue row, "Qtde", qtde
    Repo_SetValue row, "UM", "UN"
    Repo_SetValue row, "DocRef", idOS
    Repo_SetValue row, "Motivo", motivo

    Log_Add "ESTOQUE", idOS, "AJUSTE_ENTRADA", "Material " & idMaterial & " +" & qtde
    Exit Sub
EH:
    MsgBox "Erro ao lançar ajuste de entrada: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Public Sub Estoque_Ajuste(ByVal idMaterial As String, ByVal diff As Double, ByVal idOS As String, Optional ByVal motivo As String = "AJUSTE_OPERACIONAL")
    On Error GoTo EH

    If diff = 0 Then Exit Sub

    If diff > 0 Then
        Estoque_EntradaAjuste idMaterial, diff, idOS, motivo
    Else
        Dim lo As ListObject
        Dim row As ListRow
        Set lo = EnsureEstoqueTable()
        Set row = Repo_AddRow(lo)
        Repo_SetValue row, "ID_Item", idMaterial
        Repo_SetValue row, "TipoItem", "MATERIAL"
        Repo_SetValue row, "Data", Now
        Repo_SetValue row, "TipoMov", "AJUSTE_SAIDA"
        Repo_SetValue row, "Qtde", Abs(diff)
        Repo_SetValue row, "UM", "UN"
        Repo_SetValue row, "DocRef", idOS
        Repo_SetValue row, "Motivo", motivo
        Log_Add "ESTOQUE", idOS, "AJUSTE_SAIDA", "Material " & idMaterial & " -" & Abs(diff)
    End If
    Exit Sub
EH:
    MsgBox "Erro ao lançar ajuste: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

