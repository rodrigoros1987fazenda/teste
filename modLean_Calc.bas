Attribute VB_Name = "modLean_Calc"
Option Explicit

' =============================================================================
' Module: modLean_Calc
' Description: Cálculos de indicadores Lean (OEE, Lead Time, Throughput, Takt).
' =============================================================================

Private Const DASH_SHEET As String = "_LEAN_DASH"
Private Const DASH_TABLE As String = "T_KPI_DIA"

Private Function EnsureDashTable() As ListObject
    Dim headers As Variant
    headers = Array("Data", "Maq", "OEE", "Disponibilidade", "Performance", "Qualidade", "Takt", "WIP", "Throughput")
    Set EnsureDashTable = EnsureTable(EnsureSheet(DASH_SHEET), DASH_TABLE, headers)
End Function

Public Function Lean_OEE_Dia(ByVal dataRef As Date, Optional ByVal idMaq As String = "") As Object
    On Error GoTo EH

    Dim inicioDia As Date
    Dim fimDia As Date
    Dim horasPlanejadas As Double
    Dim tempoPlanejadoSeg As Double
    Dim tempoParadaSeg As Double
    Dim tempoProducaoSeg As Double
    Dim qtdeBoa As Double
    Dim qtdeRefugo As Double
    Dim disponibilidade As Double
    Dim performance As Double
    Dim qualidade As Double
    Dim oee As Double
    Dim takt As Double
    Dim cycleSeg As Double
    Dim teorica As Double
    Dim apontLo As ListObject
    Dim paradaLo As ListObject
    Dim row As ListRow
    Dim dict As Object
    Dim filtroMaq As String
    Dim dtIni As Date
    Dim dtFim As Date
    Dim totalQty As Double

    inicioDia = DateSerial(Year(dataRef), Month(dataRef), Day(dataRef))
    fimDia = inicioDia + 1
    filtroMaq = Trim$(idMaq)

    horasPlanejadas = Cfg_GetNum("Lean_HorasPlanejadasDia", 8#)
    If horasPlanejadas <= 0 Then horasPlanejadas = 8#
    tempoPlanejadoSeg = horasPlanejadas * 3600#

    tempoParadaSeg = 0
    Set paradaLo = Repo_GetTable("_APONT_PARADA", "T_PARADA")
    If Not paradaLo Is Nothing And Not paradaLo.DataBodyRange Is Nothing Then
        For Each row In paradaLo.ListRows
            If Len(filtroMaq) = 0 Or StrComp(Repo_GetValue(row, "ID_Maq"), filtroMaq, vbTextCompare) = 0 Then
                If Nz(Repo_GetValue(row, "DataIni"), "") <> "" Then dtIni = CDate(Repo_GetValue(row, "DataIni")) Else dtIni = 0
                If Nz(Repo_GetValue(row, "DataFim"), "") <> "" Then dtFim = CDate(Repo_GetValue(row, "DataFim")) Else dtFim = 0
                If dtIni <> 0 And dtFim <> 0 Then
                    If dtFim > dtIni Then
                        If dtIni < fimDia And dtFim > inicioDia Then
                            tempoParadaSeg = tempoParadaSeg + (Application.WorksheetFunction.Min(dtFim, fimDia) - _
                                                               Application.WorksheetFunction.Max(dtIni, inicioDia)) * 86400#
                        End If
                    End If
                End If
            End If
        Next row
    End If

    tempoProducaoSeg = 0
    qtdeBoa = 0
    qtdeRefugo = 0
    Set apontLo = Repo_GetTable("_APONT", "T_APONT")
    If Not apontLo Is Nothing And Not apontLo.DataBodyRange Is Nothing Then
        For Each row In apontLo.ListRows
            If Len(filtroMaq) = 0 Or StrComp(Repo_GetValue(row, "ID_Maq"), filtroMaq, vbTextCompare) = 0 Then
                If Nz(Repo_GetValue(row, "DataIni"), "") <> "" Then dtIni = CDate(Repo_GetValue(row, "DataIni")) Else dtIni = 0
                If Nz(Repo_GetValue(row, "DataFim"), "") <> "" Then
                    dtFim = CDate(Repo_GetValue(row, "DataFim"))
                Else
                    dtFim = dtIni
                End If

                If dtIni <> 0 And dtIni >= inicioDia And dtIni < fimDia Then
                    If dtFim < dtIni Then dtFim = dtIni
                    tempoProducaoSeg = tempoProducaoSeg + (dtFim - dtIni) * 86400#
                    qtdeBoa = qtdeBoa + CDbl(Nz(Repo_GetValue(row, "QtdeBoa"), 0))
                    qtdeRefugo = qtdeRefugo + CDbl(Nz(Repo_GetValue(row, "QtdeRefugo"), 0))
                End If
            End If
        Next row
    End If

    disponibilidade = 0
    If tempoPlanejadoSeg > 0 Then
        disponibilidade = Application.Max(0#, tempoPlanejadoSeg - tempoParadaSeg) / tempoPlanejadoSeg
    End If

    cycleSeg = Cfg_GetNum("Lean_CicloPadraoSeg", 60#)
    If cycleSeg <= 0 Then cycleSeg = 60#

    teorica = 0
    If tempoProducaoSeg > 0 Then teorica = tempoProducaoSeg / cycleSeg

    performance = 0
    If teorica > 0 Then
        performance = qtdeBoa / teorica
    ElseIf qtdeBoa > 0 Then
        performance = 1
    End If

    totalQty = qtdeBoa + qtdeRefugo
    qualidade = 0
    If totalQty > 0 Then qualidade = qtdeBoa / totalQty

    oee = disponibilidade * performance * qualidade

    takt = 0
    If qtdeBoa > 0 Then
        takt = tempoPlanejadoSeg / qtdeBoa
    End If

    Set dict = CreateObject("Scripting.Dictionary")
    dict("Data") = inicioDia
    dict("Maq") = IIf(Len(filtroMaq) = 0, "TODAS", filtroMaq)
    dict("OEE") = oee
    dict("Disponibilidade") = disponibilidade
    dict("Performance") = performance
    dict("Qualidade") = qualidade
    dict("Takt") = takt
    dict("WIP") = Lean_WIP_Dia(inicioDia)
    dict("Throughput") = Lean_ThroughputDia(inicioDia, filtroMaq)

    Set Lean_OEE_Dia = dict
    Exit Function
EH:
    MsgBox "Erro ao calcular OEE: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Private Function Lean_WIP_Dia(ByVal dataRef As Date) As Double
    Dim lo As ListObject
    Dim row As ListRow
    Dim aberto As Date
    Dim fechado As Date
    Dim status As String
    Dim wipCount As Long

    wipCount = 0
    Set lo = Repo_GetTable("_OS_HDR", "T_OS_HDR")
    If lo Is Nothing Or lo.DataBodyRange Is Nothing Then Exit Function

    For Each row In lo.ListRows
        aberto = 0
        fechado = 0
        If Nz(Repo_GetValue(row, "DataAbertura"), "") <> "" Then aberto = CDate(Repo_GetValue(row, "DataAbertura"))
        If Nz(Repo_GetValue(row, "DataFechamento"), "") <> "" Then fechado = CDate(Repo_GetValue(row, "DataFechamento"))
        status = Nz(Repo_GetValue(row, "Status"), "")

        If aberto <> 0 Then
            If (aberto <= dataRef) And (fechado = 0 Or fechado >= dataRef) Then
                If StrComp(status, "FECHADA", vbTextCompare) <> 0 Then
                    wipCount = wipCount + 1
                End If
            End If
        End If
    Next row

    Lean_WIP_Dia = wipCount
End Function

Private Function Lean_ThroughputDia(ByVal dataRef As Date, ByVal idMaq As String) As Double
    Dim lo As ListObject
    Dim row As ListRow
    Dim fechado As Date
    Dim throughputCount As Long

    throughputCount = 0
    Set lo = Repo_GetTable("_OS_HDR", "T_OS_HDR")
    If lo Is Nothing Or lo.DataBodyRange Is Nothing Then Exit Function

    For Each row In lo.ListRows
        If Nz(Repo_GetValue(row, "DataFechamento"), "") <> "" Then
            fechado = CDate(Repo_GetValue(row, "DataFechamento"))
            If fechado = dataRef Then
                throughputCount = throughputCount + 1
            End If
        End If
    Next row

    Lean_ThroughputDia = throughputCount
End Function

Public Function Lean_LeadTime_OS(ByVal idOS As String) As Double
    On Error GoTo EH

    Dim hdr As Object
    Dim dataAbertura As Date
    Dim dataFechamento As Date
    Dim status As String

    Set hdr = OS_Get(idOS)
    If hdr Is Nothing Then Exit Function

    If Nz(hdr("DataAbertura"), "") <> "" Then dataAbertura = CDate(hdr("DataAbertura"))
    If Nz(hdr("DataFechamento"), "") <> "" Then dataFechamento = CDate(hdr("DataFechamento"))
    status = Nz(hdr("Status"), "")

    If dataAbertura = 0 Then Exit Function

    If dataFechamento = 0 Then
        If StrComp(status, "FECHADA", vbTextCompare) = 0 Then
            dataFechamento = Date
        Else
            dataFechamento = Now
        End If
    End If

    Lean_LeadTime_OS = dataFechamento - dataAbertura
    Exit Function
EH:
    MsgBox "Erro ao calcular Lead Time: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Lean_Throughput(ByVal dtIni As Date, ByVal dtFim As Date) As Double
    On Error GoTo EH

    Dim lo As ListObject
    Dim row As ListRow
    Dim fechado As Date
    Dim dias As Double
    Dim total As Long

    Set lo = Repo_GetTable("_OS_HDR", "T_OS_HDR")
    If lo Is Nothing Or lo.DataBodyRange Is Nothing Then Exit Function

    For Each row In lo.ListRows
        If Nz(Repo_GetValue(row, "DataFechamento"), "") <> "" Then
            fechado = CDate(Repo_GetValue(row, "DataFechamento"))
            If fechado >= dtIni And fechado <= dtFim Then
                total = total + 1
            End If
        End If
    Next row

    dias = dtFim - dtIni + 1
    If dias <= 0 Then dias = 1

    Lean_Throughput = total / dias
    Exit Function
EH:
    MsgBox "Erro ao calcular Throughput: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Lean_TaktTime(ByVal demandaDia As Double, ByVal horasDisponiveis As Double) As Double
    If demandaDia <= 0 Or horasDisponiveis <= 0 Then
        Lean_TaktTime = 0
    Else
        Lean_TaktTime = (horasDisponiveis * 3600#) / demandaDia
    End If
End Function

Public Sub Lean_PreencherTabelaDia(ByVal dtIni As Date, ByVal dtFim As Date, Optional ByVal idMaq As String = "")
    On Error GoTo EH

    Dim lo As ListObject
    Dim dia As Date
    Dim dict As Object
    Dim row As ListRow
    Dim aux As Date

    If dtIni = 0 Or dtFim = 0 Then Err.Raise vbObjectError + 1400, , "Informe um período válido."
    If dtIni > dtFim Then
        aux = dtIni
        dtIni = dtFim
        dtFim = aux
    End If

    Set lo = EnsureDashTable()

    If Not lo.DataBodyRange Is Nothing Then lo.DataBodyRange.Delete

    For dia = dtIni To dtFim
        Set dict = Lean_OEE_Dia(dia, idMaq)
        Set row = Repo_AddRow(lo)
        Repo_SetValue row, "Data", dict("Data")
        Repo_SetValue row, "Maq", dict("Maq")
        Repo_SetValue row, "OEE", dict("OEE")
        Repo_SetValue row, "Disponibilidade", dict("Disponibilidade")
        Repo_SetValue row, "Performance", dict("Performance")
        Repo_SetValue row, "Qualidade", dict("Qualidade")
        Repo_SetValue row, "Takt", dict("Takt")
        Repo_SetValue row, "WIP", dict("WIP")
        Repo_SetValue row, "Throughput", dict("Throughput")
    Next dia

    Exit Sub
EH:
    MsgBox "Erro ao preencher tabela Lean: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub
