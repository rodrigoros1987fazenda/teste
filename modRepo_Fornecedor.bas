Attribute VB_Name = "modRepo_Fornecedor"
Option Explicit

' ============================================================================
' Module: modRepo_Fornecedor
' Description: Repositório de acesso a dados para fornecedores.
' ============================================================================

Private Const SUPPLIER_SHEET As String = "_D_Fornecedor"
Private Const SUPPLIER_TABLE As String = "T_Fornecedores"
Private Const SUPPLIER_ID_COLUMN As String = "ID_Fornecedor"

Public Function Fornecedor_Save(ByVal dto As Object) As String
    On Error GoTo EH

    Dim lo As ListObject
    Dim targetRow As ListRow
    Dim idValue As String
    Dim isNew As Boolean
    Dim key As Variant

    ' Espera-se que dto seja um Scripting.Dictionary criado via CreateObject.
    Set lo = Repo_GetTable(SUPPLIER_SHEET, SUPPLIER_TABLE)
    If lo Is Nothing Then
        MsgBox "Tabela de fornecedores não encontrada (" & SUPPLIER_SHEET & "!" & SUPPLIER_TABLE & ").", _
               vbExclamation, "RRConsultoria"
        Exit Function
    End If

    If dto Is Nothing Then
        MsgBox "Os dados informados para salvar o fornecedor são inválidos.", vbExclamation, "RRConsultoria"
        Exit Function
    End If

    If dto.Exists(SUPPLIER_ID_COLUMN) Then
        idValue = CStr(Nz(dto(SUPPLIER_ID_COLUMN), ""))
    Else
        idValue = ""
    End If

    If Len(idValue) = 0 Then
        isNew = True
        idValue = "FOR-" & FxNextSeq("FOR", 6)
        Set targetRow = Repo_AddRow(lo)
        Repo_SetValue targetRow, SUPPLIER_ID_COLUMN, idValue
        Repo_SetValue targetRow, "Ativo", True
    Else
        Set targetRow = Repo_FindRowById(lo, SUPPLIER_ID_COLUMN, idValue)
        If targetRow Is Nothing Then
            MsgBox "O fornecedor informado não foi encontrado: " & idValue, vbExclamation, "RRConsultoria"
            Exit Function
        End If
    End If

    For Each key In dto.Keys
        If StrComp(CStr(key), SUPPLIER_ID_COLUMN, vbTextCompare) <> 0 Then
            Repo_SetValue targetRow, CStr(key), dto(key)
        End If
    Next key

    If isNew Then
        Repo_SetValue targetRow, "Ativo", True
    End If

    Fornecedor_Save = idValue

    If isNew Then
        Log_Add "FORNECEDOR", idValue, "CREATE", "Cadastro criado com sucesso."
    Else
        Log_Add "FORNECEDOR", idValue, "UPDATE", "Cadastro atualizado com sucesso."
    End If

    Exit Function
EH:
    MsgBox "Ocorreu um erro ao salvar o fornecedor: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Fornecedor_Get(ByVal id As String) As Object
    On Error GoTo EH

    Dim lo As ListObject
    Dim targetRow As ListRow
    Dim col As ListColumn
    Dim dict As Object

    If Len(Trim$(id)) = 0 Then Exit Function

    Set lo = Repo_GetTable(SUPPLIER_SHEET, SUPPLIER_TABLE)
    If lo Is Nothing Then
        MsgBox "Tabela de fornecedores não encontrada (" & SUPPLIER_SHEET & "!" & SUPPLIER_TABLE & ").", _
               vbExclamation, "RRConsultoria"
        Exit Function
    End If

    Set targetRow = Repo_FindRowById(lo, SUPPLIER_ID_COLUMN, id)
    If targetRow Is Nothing Then Exit Function

    Set dict = CreateObject("Scripting.Dictionary")
    For Each col In lo.ListColumns
        dict(col.Name) = Nz(targetRow.Range.Cells(1, col.Index).Value, "")
    Next col

    Set Fornecedor_Get = dict
    Exit Function
EH:
    MsgBox "Ocorreu um erro ao obter o fornecedor: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Fornecedor_List(ByVal q As String) As Collection
    On Error GoTo EH

    Dim lo As ListObject
    Dim lr As ListRow
    Dim col As ListColumn
    Dim dict As Object
    Dim matchQuery As String

    Set Fornecedor_List = New Collection

    Set lo = Repo_GetTable(SUPPLIER_SHEET, SUPPLIER_TABLE)
    If lo Is Nothing Then
        MsgBox "Tabela de fornecedores não encontrada (" & SUPPLIER_SHEET & "!" & SUPPLIER_TABLE & ").", _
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
            Fornecedor_List.Add dict
        End If
    Next lr

    Exit Function
EH:
    MsgBox "Ocorreu um erro ao listar os fornecedores: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Sub Fornecedor_Inativar(ByVal id As String, ByVal motivo As String)
    On Error GoTo EH

    Dim lo As ListObject
    Dim targetRow As ListRow
    Dim detail As String

    If Len(Trim$(id)) = 0 Then
        MsgBox "Informe um código de fornecedor válido para inativar.", vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    Set lo = Repo_GetTable(SUPPLIER_SHEET, SUPPLIER_TABLE)
    If lo Is Nothing Then
        MsgBox "Tabela de fornecedores não encontrada (" & SUPPLIER_SHEET & "!" & SUPPLIER_TABLE & ").", _
               vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    Set targetRow = Repo_FindRowById(lo, SUPPLIER_ID_COLUMN, id)
    If targetRow Is Nothing Then
        MsgBox "O fornecedor informado não foi encontrado: " & id, vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    Repo_SoftDelete targetRow, "Ativo"

    If Len(Trim$(motivo)) > 0 Then
        detail = "Motivo: " & motivo
    Else
        detail = ""
    End If

    Log_Add "FORNECEDOR", id, "INACTIVATE", detail

    Exit Sub
EH:
    MsgBox "Ocorreu um erro ao inativar o fornecedor: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub
