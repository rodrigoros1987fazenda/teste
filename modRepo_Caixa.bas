Attribute VB_Name = "modRepo_Caixa"
Option Explicit

' ============================================================================
' Module: modRepo_Caixa
' Description: Repositório para movimentos de caixa (T_CAIXA).
' ============================================================================

Public Function Caixa_Add(ByVal tipo As String, ByVal dataMov As Date, ByVal valor As Double, ByVal docRef As String, ByVal historico As String) As String
    On Error GoTo EH

    Dim ws As Worksheet
    Dim lo As ListObject
    Dim row As ListRow
    Dim id As String

    Set ws = EnsureSheet("_FIN_CAIXA")
    Set lo = EnsureTable(ws, "T_CAIXA", Array("ID_Cx", "Data", "Tipo", "Valor", "DocRef", "Historico", "SaldoAcumulado"))

    id = "CX-" & FxNextSeq("CX", 8, True)

    Set row = Repo_AddRow(lo)
    Repo_SetValue row, "ID_Cx", id
    Repo_SetValue row, "Data", dataMov
    Repo_SetValue row, "Tipo", UCase$(Nz(tipo, ""))
    Repo_SetValue row, "Valor", Nz(valor, 0#)
    Repo_SetValue row, "DocRef", Nz(docRef, vbNullString)
    Repo_SetValue row, "Historico", Nz(historico, vbNullString)

    Caixa_RecalcularSaldo

    Caixa_Add = id

    Log_Add "FIN_CAIXA", id, "CX_ADD", "Movimento registrado: " & Nz(tipo, "")

    Exit Function
EH:
    MsgBox "Não foi possível registrar o movimento de caixa: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Sub Caixa_RecalcularSaldo()
    On Error GoTo EH

    Dim lo As ListObject
    Dim rngSort As Range
    Dim row As ListRow
    Dim saldo As Double
    Dim tipo As String

    Set lo = Repo_GetTable("_FIN_CAIXA", "T_CAIXA")
    If lo Is Nothing Then Exit Sub

    If lo.DataBodyRange Is Nothing Then Exit Sub

    Set rngSort = lo.Range
    rngSort.Sort Key1:=lo.ListColumns("Data").Range, Order1:=xlAscending, _
                 Key2:=lo.ListColumns("ID_Cx").Range, Order2:=xlAscending, Header:=xlYes

    saldo = 0#
    For Each row In lo.ListRows
        tipo = UCase$(Nz(Repo_GetValue(row, "Tipo"), vbNullString))
        Select Case tipo
            Case "ENTRADA"
                saldo = saldo + CDbl(Nz(Repo_GetValue(row, "Valor"), 0#))
            Case "SAIDA"
                saldo = saldo - CDbl(Nz(Repo_GetValue(row, "Valor"), 0#))
            Case Else
                saldo = saldo + CDbl(Nz(Repo_GetValue(row, "Valor"), 0#))
        End Select
        Repo_SetValue row, "SaldoAcumulado", saldo
    Next row

    Log_Add "FIN_CAIXA", "-", "CX_RECALC", "Saldo recalculado"

    Exit Sub
EH:
    MsgBox "Não foi possível recalcular o saldo de caixa: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Public Function Caixa_SaldoEm(ByVal dataRef As Date) As Double
    On Error GoTo EH

    Dim lo As ListObject
    Dim row As ListRow
    Dim saldo As Double
    Dim dataMov As Variant
    Dim tipo As String

    saldo = 0#
    Set lo = Repo_GetTable("_FIN_CAIXA", "T_CAIXA")
    If lo Is Nothing Then
        Caixa_SaldoEm = 0#
        Exit Function
    End If

    If lo.DataBodyRange Is Nothing Then
        Caixa_SaldoEm = 0#
        Exit Function
    End If

    For Each row In lo.ListRows
        dataMov = Nz(Repo_GetValue(row, "Data"), vbNullString)
        If IsDate(dataMov) Then
            If CDate(dataMov) <= dataRef Then
                tipo = UCase$(Nz(Repo_GetValue(row, "Tipo"), vbNullString))
                Select Case tipo
                    Case "ENTRADA"
                        saldo = saldo + CDbl(Nz(Repo_GetValue(row, "Valor"), 0#))
                    Case "SAIDA"
                        saldo = saldo - CDbl(Nz(Repo_GetValue(row, "Valor"), 0#))
                    Case Else
                        saldo = saldo + CDbl(Nz(Repo_GetValue(row, "Valor"), 0#))
                End Select
            End If
        End If
    Next row

    Caixa_SaldoEm = saldo
    Exit Function
EH:
    MsgBox "Não foi possível obter o saldo do caixa: " & Err.Description, vbExclamation, "RRConsultoria"
End Function
