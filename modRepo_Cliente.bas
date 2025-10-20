Attribute VB_Name = "modRepo_Cliente"
Option Explicit

' ============================================================================
' Module: modRepo_Cliente
' Description: Repositório de acesso a dados para clientes.
' ============================================================================

Private Const CLIENT_SHEET As String = "_D_Cliente"
Private Const CLIENT_TABLE As String = "T_Clientes"
Private Const CLIENT_ID_COLUMN As String = "ID_Cliente"

Public Function Cliente_Save(ByVal dto As Object) As String
    On Error GoTo EH

    Dim lo As ListObject
    Dim targetRow As ListRow
    Dim idValue As String
    Dim isNew As Boolean
    Dim key As Variant

    ' Espera-se que dto seja um Scripting.Dictionary criado via CreateObject.
    Set lo = Repo_GetTable(CLIENT_SHEET, CLIENT_TABLE)
    If lo Is Nothing Then
        MsgBox "Tabela de clientes não encontrada (" & CLIENT_SHEET & "!" & CLIENT_TABLE & ").", _
               vbExclamation, "RRConsultoria"
        Exit Function
    End If

    If dto Is Nothing Then
        MsgBox "Os dados informados para salvar o cliente são inválidos.", vbExclamation, "RRConsultoria"
        Exit Function
    End If

    If dto.Exists(CLIENT_ID_COLUMN) Then
        idValue = CStr(Nz(dto(CLIENT_ID_COLUMN), ""))
    Else
        idValue = ""
    End If

    If Len(idValue) = 0 Then
        isNew = True
        idValue = "CLI-" & FxNextSeq("CLI", 6)
        Set targetRow = Repo_AddRow(lo)
        Repo_SetValue targetRow, CLIENT_ID_COLUMN, idValue
        Repo_SetValue targetRow, "Ativo", True
    Else
        Set targetRow = Repo_FindRowById(lo, CLIENT_ID_COLUMN, idValue)
        If targetRow Is Nothing Then
            MsgBox "O cliente informado não foi encontrado: " & idValue, vbExclamation, "RRConsultoria"
            Exit Function
        End If
    End If

    For Each key In dto.Keys
        If StrComp(CStr(key), CLIENT_ID_COLUMN, vbTextCompare) <> 0 Then
            Repo_SetValue targetRow, CStr(key), dto(key)
        End If
    Next key

    If isNew Then
        Repo_SetValue targetRow, "Ativo", True
    End If

    Cliente_Save = idValue

    If isNew Then
        Log_Add "CLIENTE", idValue, "CREATE", "Cadastro criado com sucesso."
    Else
        Log_Add "CLIENTE", idValue, "UPDATE", "Cadastro atualizado com sucesso."
    End If

    Exit Function
EH:
    MsgBox "Ocorreu um erro ao salvar o cliente: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Cliente_Get(ByVal id As String) As Object
    On Error GoTo EH

    Dim lo As ListObject
    Dim targetRow As ListRow
    Dim col As ListColumn
    Dim dict As Object

    If Len(Trim$(id)) = 0 Then Exit Function

    Set lo = Repo_GetTable(CLIENT_SHEET, CLIENT_TABLE)
    If lo Is Nothing Then
        MsgBox "Tabela de clientes não encontrada (" & CLIENT_SHEET & "!" & CLIENT_TABLE & ").", _
               vbExclamation, "RRConsultoria"
        Exit Function
    End If

    Set targetRow = Repo_FindRowById(lo, CLIENT_ID_COLUMN, id)
    If targetRow Is Nothing Then Exit Function

    Set dict = CreateObject("Scripting.Dictionary")
    For Each col In lo.ListColumns
        dict(col.Name) = Nz(targetRow.Range.Cells(1, col.Index).Value, "")
    Next col

    Set Cliente_Get = dict
    Exit Function
EH:
    MsgBox "Ocorreu um erro ao obter o cliente: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Cliente_List(ByVal q As String) As Collection
    On Error GoTo EH

    Dim lo As ListObject
    Dim lr As ListRow
    Dim col As ListColumn
    Dim dict As Object
    Dim matchQuery As String

    Set Cliente_List = New Collection

    Set lo = Repo_GetTable(CLIENT_SHEET, CLIENT_TABLE)
    If lo Is Nothing Then
        MsgBox "Tabela de clientes não encontrada (" & CLIENT_SHEET & "!" & CLIENT_TABLE & ").", _
               vbExclamation, "RRConsultoria"
        Exit Function
    End If

    If lo.DataBodyRange Is Nothing Then Exit Function

    matchQuery = Nz(q, "")

    For Each lr In lo.ListRows
        If Repo_TextMatch(Repo_GetValue(lr, "Razao"), matchQuery) _
           Or Repo_TextMatch(Repo_GetValue(lr, "Fantasia"), matchQuery) _
           Or Repo_TextMatch(Repo_GetValue(lr, "CNPJ_CPF"), matchQuery) Then

            Set dict = CreateObject("Scripting.Dictionary")
            For Each col In lo.ListColumns
                dict(col.Name) = Nz(lr.Range.Cells(1, col.Index).Value, "")
            Next col
            Cliente_List.Add dict
        End If
    Next lr

    Exit Function
EH:
    MsgBox "Ocorreu um erro ao listar os clientes: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Sub Cliente_Inativar(ByVal id As String, ByVal motivo As String)
    On Error GoTo EH

    Dim lo As ListObject
    Dim targetRow As ListRow
    Dim detail As String

    If Len(Trim$(id)) = 0 Then
        MsgBox "Informe um código de cliente válido para inativar.", vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    Set lo = Repo_GetTable(CLIENT_SHEET, CLIENT_TABLE)
    If lo Is Nothing Then
        MsgBox "Tabela de clientes não encontrada (" & CLIENT_SHEET & "!" & CLIENT_TABLE & ").", _
               vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    Set targetRow = Repo_FindRowById(lo, CLIENT_ID_COLUMN, id)
    If targetRow Is Nothing Then
        MsgBox "O cliente informado não foi encontrado: " & id, vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    Repo_SoftDelete targetRow, "Ativo"

    If Len(Trim$(motivo)) > 0 Then
        detail = "Motivo: " & motivo
    Else
        detail = ""
    End If

    Log_Add "CLIENTE", id, "INACTIVATE", detail

    Exit Sub
EH:
    MsgBox "Ocorreu um erro ao inativar o cliente: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub
