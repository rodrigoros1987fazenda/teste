Attribute VB_Name = "modRepo_Reserva"
Option Explicit

' ============================================================================
' Module: modRepo_Reserva
' Description: Rotinas para reservas de materiais vinculadas à OS.
' ============================================================================

Private Const SHEET_NAME As String = "_RESERVA"
Private Const TABLE_NAME As String = "T_Reserva"

Private Function EnsureReservaTable() As ListObject
    Dim headers As Variant
    headers = Array("ID_OS", "ID_Material", "QtdePrev", "UM")
    Set EnsureReservaTable = EnsureTable(EnsureSheet(SHEET_NAME), TABLE_NAME, headers)
End Function

Public Sub Reserva_GerarPorOS(ByVal idOS As String)
    On Error GoTo EH

    Dim itens As ListObject
    Dim row As ListRow
    Dim materialInfo As Variant
    Dim parts As Variant
    Dim pair As Variant
    Dim matId As String
    Dim qty As Double
    Dim um As String
    Dim colReserva As ListObject
    Dim reservaRow As ListRow
    Dim produtoRow As ListRow
    Dim produtos As ListObject
    Dim bom As String

    If Len(idOS) = 0 Then Err.Raise vbObjectError + 710, , "Informe o ID da OS."

    Set colReserva = EnsureReservaTable()
    Set itens = Repo_GetTable("_OS_ITENS", "T_OS_ITENS")
    Set produtos = Repo_GetTable("_D_Produto", "T_Produto")

    If itens Is Nothing Then Exit Sub

    ' Remove reservas anteriores da mesma OS para manter idempotência
    If Not colReserva.DataBodyRange Is Nothing Then
        For Each reservaRow In colReserva.ListRows
            If StrComp(Repo_GetValue(reservaRow, "ID_OS"), idOS, vbTextCompare) = 0 Then
                reservaRow.Delete
            End If
        Next reservaRow
    End If

    If itens.DataBodyRange Is Nothing Then Exit Sub

    For Each row In itens.ListRows
        If StrComp(Repo_GetValue(row, "ID_OS"), idOS, vbTextCompare) <> 0 Then GoTo ContinueItem

        matId = ""
        qty = 0
        um = "UN"

        If Not produtos Is Nothing Then
            bom = ""
            If Not produtos.DataBodyRange Is Nothing Then
                For Each produtoRow In produtos.ListRows
                    If StrComp(Repo_GetValue(produtoRow, "ID_ProdServ"), Repo_GetValue(row, "ID_ProdServ"), vbTextCompare) = 0 Then
                        bom = Nz(Repo_GetValue(produtoRow, "BOM"), "")
                        Exit For
                    End If
                Next produtoRow
            End If

            If Len(bom) > 0 Then
                parts = Split(bom, ";")
                For Each pair In parts
                    materialInfo = Split(pair, ":")
                    If UBound(materialInfo) >= 1 Then
                        matId = Trim$(materialInfo(0))
                        qty = CDbl(ParseDouble(Trim$(materialInfo(1)))) * CDbl(Nz(Repo_GetValue(row, "Qtde"), 1))
                        um = Nz(Repo_GetValue(row, "UM"), "UN")
                        Set reservaRow = Repo_AddRow(colReserva)
                        Repo_SetValue reservaRow, "ID_OS", idOS
                        Repo_SetValue reservaRow, "ID_Material", matId
                        Repo_SetValue reservaRow, "QtdePrev", qty
                        Repo_SetValue reservaRow, "UM", um
                    End If
                Next pair
            End If
        End If

ContinueItem:
    Next row

    Log_Add "OS", idOS, "RESERVA_GERADA", "Reservas previstas registradas"
    Exit Sub
EH:
    MsgBox "Erro ao gerar reservas: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Public Function Reserva_List(ByVal idOS As String) As Collection
    On Error GoTo EH

    Dim lo As ListObject
    Dim row As ListRow
    Dim dto As Object
    Dim result As New Collection

    Set lo = Repo_GetTable(SHEET_NAME, TABLE_NAME)
    If lo Is Nothing Or lo.DataBodyRange Is Nothing Then
        Set Reserva_List = result
        Exit Function
    End If

    For Each row In lo.ListRows
        If StrComp(Repo_GetValue(row, "ID_OS"), idOS, vbTextCompare) = 0 Then
            Set dto = CreateObject("Scripting.Dictionary")
            dto("ID_OS") = Repo_GetValue(row, "ID_OS")
            dto("ID_Material") = Repo_GetValue(row, "ID_Material")
            dto("QtdePrev") = Repo_GetValue(row, "QtdePrev")
            dto("UM") = Repo_GetValue(row, "UM")
            result.Add dto
        End If
    Next row

    Set Reserva_List = result
    Exit Function
EH:
    MsgBox "Erro ao listar reservas: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

