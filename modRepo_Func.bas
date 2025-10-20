Attribute VB_Name = "modRepo_Func"
Option Explicit

' ============================================================================
' Module: modRepo_Func
' Description: Repositório de acesso a dados para funcionários.
' ============================================================================

Private Const FUNC_SHEET As String = "_D_Func"
Private Const FUNC_TABLE As String = "T_Funcionarios"
Private Const FUNC_ID_COLUMN As String = "ID_Func"

Public Function Funcionario_Save(ByVal dto As Object) As String
    On Error GoTo EH

    Dim lo As ListObject
    Dim targetRow As ListRow
    Dim idValue As String
    Dim isNew As Boolean
    Dim key As Variant
    Dim salarioMensal As Double
    Dim custoHoraTexto As String
    Dim admissaoTexto As String
    Dim admissaoData As Date

    ' Espera-se que dto seja um Scripting.Dictionary criado via CreateObject.
    Set lo = Repo_GetTable(FUNC_SHEET, FUNC_TABLE)
    If lo Is Nothing Then
        MsgBox "Tabela de funcionários não encontrada (" & FUNC_SHEET & "!" & FUNC_TABLE & ").", _
               vbExclamation, "RRConsultoria"
        Exit Function
    End If

    If dto Is Nothing Then
        MsgBox "Os dados informados para salvar o funcionário são inválidos.", vbExclamation, "RRConsultoria"
        Exit Function
    End If

    If dto.Exists(FUNC_ID_COLUMN) Then
        idValue = CStr(Nz(dto(FUNC_ID_COLUMN), ""))
    Else
        idValue = ""
    End If

    If Len(idValue) = 0 Then
        isNew = True
        idValue = "FUN-" & FxNextSeq("FUN", 6)
        Set targetRow = Repo_AddRow(lo)
        Repo_SetValue targetRow, FUNC_ID_COLUMN, idValue
        Repo_SetValue targetRow, "Ativo", True
    Else
        Set targetRow = Repo_FindRowById(lo, FUNC_ID_COLUMN, idValue)
        If targetRow Is Nothing Then
            MsgBox "O funcionário informado não foi encontrado: " & idValue, vbExclamation, "RRConsultoria"
            Exit Function
        End If
    End If

    If dto.Exists("SalarioMensal") Then
        salarioMensal = ParseDouble(CStr(Nz(dto("SalarioMensal"), "0")))
        dto("SalarioMensal") = salarioMensal
    Else
        salarioMensal = 0
    End If

    If dto.Exists("CustoHora") Then
        custoHoraTexto = CStr(Nz(dto("CustoHora"), ""))
    Else
        custoHoraTexto = ""
    End If

    If salarioMensal > 0 Then
        If Len(Trim$(custoHoraTexto)) = 0 Then
            dto("CustoHora") = CalcCustoHora(salarioMensal)
        Else
            dto("CustoHora") = ParseDouble(custoHoraTexto)
        End If
    ElseIf Len(Trim$(custoHoraTexto)) > 0 Then
        dto("CustoHora") = ParseDouble(custoHoraTexto)
    Else
        dto("CustoHora") = ""
    End If

    If dto.Exists("Admissao") Then
        admissaoTexto = Trim$(CStr(Nz(dto("Admissao"), "")))
        If Len(admissaoTexto) = 0 Then
            dto("Admissao") = ""
        Else
            admissaoData = ParseDate(admissaoTexto)
            If admissaoData = 0 Then
                dto("Admissao") = ""
            Else
                dto("Admissao") = admissaoData
            End If
        End If
    End If

    For Each key In dto.Keys
        If StrComp(CStr(key), FUNC_ID_COLUMN, vbTextCompare) <> 0 Then
            Repo_SetValue targetRow, CStr(key), dto(key)
        End If
    Next key

    If isNew Then
        Repo_SetValue targetRow, "Ativo", True
    End If

    Funcionario_Save = idValue

    If isNew Then
        Log_Add "FUNCIONARIO", idValue, "CREATE", "Cadastro criado com sucesso."
    Else
        Log_Add "FUNCIONARIO", idValue, "UPDATE", "Cadastro atualizado com sucesso."
    End If

    Exit Function
EH:
    MsgBox "Ocorreu um erro ao salvar o funcionário: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Funcionario_Get(ByVal id As String) As Object
    On Error GoTo EH

    Dim lo As ListObject
    Dim targetRow As ListRow
    Dim col As ListColumn
    Dim dict As Object

    If Len(Trim$(id)) = 0 Then Exit Function

    Set lo = Repo_GetTable(FUNC_SHEET, FUNC_TABLE)
    If lo Is Nothing Then
        MsgBox "Tabela de funcionários não encontrada (" & FUNC_SHEET & "!" & FUNC_TABLE & ").", _
               vbExclamation, "RRConsultoria"
        Exit Function
    End If

    Set targetRow = Repo_FindRowById(lo, FUNC_ID_COLUMN, id)
    If targetRow Is Nothing Then Exit Function

    Set dict = CreateObject("Scripting.Dictionary")
    For Each col In lo.ListColumns
        dict(col.Name) = Nz(targetRow.Range.Cells(1, col.Index).Value, "")
    Next col

    Set Funcionario_Get = dict
    Exit Function
EH:
    MsgBox "Ocorreu um erro ao obter o funcionário: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Funcionario_List(ByVal q As String) As Collection
    On Error GoTo EH

    Dim lo As ListObject
    Dim lr As ListRow
    Dim col As ListColumn
    Dim dict As Object
    Dim matchQuery As String

    Set Funcionario_List = New Collection

    Set lo = Repo_GetTable(FUNC_SHEET, FUNC_TABLE)
    If lo Is Nothing Then
        MsgBox "Tabela de funcionários não encontrada (" & FUNC_SHEET & "!" & FUNC_TABLE & ").", _
               vbExclamation, "RRConsultoria"
        Exit Function
    End If

    If lo.DataBodyRange Is Nothing Then Exit Function

    matchQuery = Nz(q, "")

    For Each lr In lo.ListRows
        If Repo_TextMatch(Repo_GetValue(lr, "Nome"), matchQuery) _
           Or Repo_TextMatch(Repo_GetValue(lr, "CPF"), matchQuery) _
           Or Repo_TextMatch(Repo_GetValue(lr, "Matricula"), matchQuery) Then

            Set dict = CreateObject("Scripting.Dictionary")
            For Each col In lo.ListColumns
                dict(col.Name) = Nz(lr.Range.Cells(1, col.Index).Value, "")
            Next col
            Funcionario_List.Add dict
        End If
    Next lr

    Exit Function
EH:
    MsgBox "Ocorreu um erro ao listar os funcionários: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Sub Funcionario_Inativar(ByVal id As String, ByVal motivo As String)
    On Error GoTo EH

    Dim lo As ListObject
    Dim targetRow As ListRow
    Dim detail As String

    If Len(Trim$(id)) = 0 Then
        MsgBox "Informe um código de funcionário válido para inativar.", vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    Set lo = Repo_GetTable(FUNC_SHEET, FUNC_TABLE)
    If lo Is Nothing Then
        MsgBox "Tabela de funcionários não encontrada (" & FUNC_SHEET & "!" & FUNC_TABLE & ").", _
               vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    Set targetRow = Repo_FindRowById(lo, FUNC_ID_COLUMN, id)
    If targetRow Is Nothing Then
        MsgBox "O funcionário informado não foi encontrado: " & id, vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    Repo_SoftDelete targetRow, "Ativo"

    If Len(Trim$(motivo)) > 0 Then
        detail = "Motivo: " & motivo
    Else
        detail = ""
    End If

    Log_Add "FUNCIONARIO", id, "INACTIVATE", detail

    Exit Sub
EH:
    MsgBox "Ocorreu um erro ao inativar o funcionário: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub
