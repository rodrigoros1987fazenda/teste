Attribute VB_Name = "modAlerts"
Option Explicit

' =============================================================================
' Module: modAlerts
' Description: Regras para alertas operacionais.
' =============================================================================

Public Function Alerts_EstoqueBaixo() As Collection
    On Error GoTo EH

    Dim results As Collection
    Dim loMaterial As ListObject
    Dim lr As ListRow
    Dim minIndex As Long
    Dim descIndex As Long
    Dim idIndex As Long
    Dim estoqueAtual As Double
    Dim estoqueMin As Double
    Dim item As Object

    Set results = New Collection
    Set loMaterial = Repo_GetTable("_D_Material", "T_Material")
    If loMaterial Is Nothing Then GoTo ExitPoint
    If loMaterial.DataBodyRange Is Nothing Then GoTo ExitPoint

    On Error Resume Next
    idIndex = loMaterial.ListColumns("ID_Material").Index
    minIndex = loMaterial.ListColumns("EstoqueMin").Index
    descIndex = loMaterial.ListColumns("Descricao").Index
    On Error GoTo EH

    If idIndex = 0 Or minIndex = 0 Then GoTo ExitPoint

    For Each lr In loMaterial.ListRows
        estoqueMin = CDbl(Nz(lr.Range.Cells(1, minIndex).Value, 0))
        If estoqueMin > 0 Then
            estoqueAtual = GetEstoqueAtual(CStr(Nz(lr.Range.Cells(1, idIndex).Value, "")))
            If estoqueAtual < estoqueMin Then
                Set item = CreateObject("Scripting.Dictionary")
                item("ID") = CStr(Nz(lr.Range.Cells(1, idIndex).Value, ""))
                item("Descricao") = CStr(Nz(lr.Range.Cells(1, descIndex).Value, ""))
                item("EstoqueAtual") = estoqueAtual
                item("EstoqueMin") = estoqueMin
                results.Add item
            End If
        End If
    Next lr

ExitPoint:
    Set Alerts_EstoqueBaixo = results
    Exit Function
EH:
    Set results = New Collection
    Set Alerts_EstoqueBaixo = results
End Function

Public Function Alerts_ReceberVencendo(ByVal dias As Long) As Collection
    On Error GoTo EH

    Dim results As Collection
    Dim loRec As ListObject
    Dim lr As ListRow
    Dim vencIndex As Long
    Dim statusIndex As Long
    Dim idIndex As Long
    Dim cliIndex As Long
    Dim valorIndex As Long
    Dim dtVenc As Date
    Dim status As String
    Dim item As Object

    Set results = New Collection
    Set loRec = Repo_GetTable("_FIN_RECEBER", "T_RECEBER")
    If loRec Is Nothing Then GoTo ExitPoint
    If loRec.DataBodyRange Is Nothing Then GoTo ExitPoint

    On Error Resume Next
    idIndex = loRec.ListColumns("ID_Rec").Index
    cliIndex = loRec.ListColumns("Cliente").Index
    vencIndex = loRec.ListColumns("Vencimento").Index
    valorIndex = loRec.ListColumns("Valor").Index
    statusIndex = loRec.ListColumns("Status").Index
    On Error GoTo EH

    For Each lr In loRec.ListRows
        status = UCase$(CStr(Nz(lr.Range.Cells(1, statusIndex).Value, "")))
        If status = "A_VENCER" Or status = "VENCIDO" Then
            dtVenc = Nz(lr.Range.Cells(1, vencIndex).Value, 0)
            If dtVenc <> 0 Then
                If dtVenc <= Date + dias Then
                    Set item = CreateObject("Scripting.Dictionary")
                    item("ID") = CStr(Nz(lr.Range.Cells(1, idIndex).Value, ""))
                    item("Cliente") = CStr(Nz(lr.Range.Cells(1, cliIndex).Value, ""))
                    item("Vencimento") = dtVenc
                    item("Valor") = CDbl(Nz(lr.Range.Cells(1, valorIndex).Value, 0))
                    item("Status") = status
                    results.Add item
                End If
            End If
        End If
    Next lr

ExitPoint:
    Set Alerts_ReceberVencendo = results
    Exit Function
EH:
    Set results = New Collection
    Set Alerts_ReceberVencendo = results
End Function

Public Function Alerts_PagarVencendo(ByVal dias As Long) As Collection
    On Error GoTo EH

    Dim results As Collection
    Dim loPag As ListObject
    Dim lr As ListRow
    Dim vencIndex As Long
    Dim statusIndex As Long
    Dim idIndex As Long
    Dim fornIndex As Long
    Dim valorIndex As Long
    Dim dtVenc As Date
    Dim status As String
    Dim item As Object

    Set results = New Collection
    Set loPag = Repo_GetTable("_FIN_PAGAR", "T_PAGAR")
    If loPag Is Nothing Then GoTo ExitPoint
    If loPag.DataBodyRange Is Nothing Then GoTo ExitPoint

    On Error Resume Next
    idIndex = loPag.ListColumns("ID_Pag").Index
    fornIndex = loPag.ListColumns("Fornecedor").Index
    vencIndex = loPag.ListColumns("Vencimento").Index
    valorIndex = loPag.ListColumns("Valor").Index
    statusIndex = loPag.ListColumns("Status").Index
    On Error GoTo EH

    For Each lr In loPag.ListRows
        status = UCase$(CStr(Nz(lr.Range.Cells(1, statusIndex).Value, "")))
        If status = "A_VENCER" Or status = "VENCIDO" Then
            dtVenc = Nz(lr.Range.Cells(1, vencIndex).Value, 0)
            If dtVenc <> 0 Then
                If dtVenc <= Date + dias Then
                    Set item = CreateObject("Scripting.Dictionary")
                    item("ID") = CStr(Nz(lr.Range.Cells(1, idIndex).Value, ""))
                    item("Fornecedor") = CStr(Nz(lr.Range.Cells(1, fornIndex).Value, ""))
                    item("Vencimento") = dtVenc
                    item("Valor") = CDbl(Nz(lr.Range.Cells(1, valorIndex).Value, 0))
                    item("Status") = status
                    results.Add item
                End If
            End If
        End If
    Next lr

ExitPoint:
    Set Alerts_PagarVencendo = results
    Exit Function
EH:
    Set results = New Collection
    Set Alerts_PagarVencendo = results
End Function

Private Function GetEstoqueAtual(ByVal idMaterial As String) As Double
    Dim loMov As ListObject
    Dim lr As ListRow
    Dim idIndex As Long
    Dim saldoIndex As Long
    Dim qtdeIndex As Long
    Dim ultimoSaldo As Double

    Set loMov = Repo_GetTable("_ESTOQUE", "T_EstoqueMov")
    If loMov Is Nothing Then Exit Function
    If loMov.DataBodyRange Is Nothing Then Exit Function

    On Error Resume Next
    idIndex = loMov.ListColumns("ID_Item").Index
    saldoIndex = loMov.ListColumns("SaldoResult").Index
    If saldoIndex = 0 Then
        qtdeIndex = loMov.ListColumns("Qtde").Index
    End If
    On Error GoTo 0

    If idIndex = 0 Then Exit Function

    For Each lr In loMov.ListRows
        If StrComp(CStr(Nz(lr.Range.Cells(1, idIndex).Value, "")), idMaterial, vbTextCompare) = 0 Then
            If saldoIndex > 0 Then
                If LenB(CStr(Nz(lr.Range.Cells(1, saldoIndex).Value, ""))) > 0 Then
                    ultimoSaldo = CDbl(Nz(lr.Range.Cells(1, saldoIndex).Value, 0))
                End If
            ElseIf qtdeIndex > 0 Then
                ultimoSaldo = ultimoSaldo + CDbl(Nz(lr.Range.Cells(1, qtdeIndex).Value, 0))
            End If
        End If
    Next lr

    GetEstoqueAtual = ultimoSaldo
End Function
