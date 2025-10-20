Attribute VB_Name = "modRepo_Maquina"
Option Explicit

' ============================================================================
' Module: modRepo_Maquina
' Description: Repositório de acesso a dados para máquinas.
' ============================================================================

Private Const MAQ_SHEET As String = "_D_Maquina"
Private Const MAQ_TABLE As String = "T_Maquinas"
Private Const MAQ_ID_COLUMN As String = "ID_Maq"

Public Function Maquina_Save(ByVal dto As Object) As String
    On Error GoTo EH

    Dim lo As ListObject
    Dim targetRow As ListRow
    Dim idValue As String
    Dim isNew As Boolean
    Dim key As Variant
    Dim descricao As String
    Dim custoTexto As String
    Dim custoValor As Double

    ' Espera-se que dto seja um Scripting.Dictionary criado via CreateObject.
    Set lo = Repo_GetTable(MAQ_SHEET, MAQ_TABLE)
    If lo Is Nothing Then
        MsgBox "Tabela de máquinas não encontrada (" & MAQ_SHEET & "!" & MAQ_TABLE & ").", _
               vbExclamation, "RRConsultoria"
        Exit Function
    End If

    If dto Is Nothing Then
        MsgBox "Os dados informados para salvar a máquina são inválidos.", vbExclamation, "RRConsultoria"
        Exit Function
    End If

    If dto.Exists(MAQ_ID_COLUMN) Then
        idValue = CStr(Nz(dto(MAQ_ID_COLUMN), ""))
    Else
        idValue = ""
    End If

    If Len(idValue) = 0 Then
        isNew = True
        idValue = "MAQ-" & FxNextSeq("MAQ", 6)
        Set targetRow = Repo_AddRow(lo)
        Repo_SetValue targetRow, MAQ_ID_COLUMN, idValue
        Repo_SetValue targetRow, "Ativo", True
    Else
        Set targetRow = Repo_FindRowById(lo, MAQ_ID_COLUMN, idValue)
        If targetRow Is Nothing Then
            MsgBox "A máquina informada não foi encontrada: " & idValue, vbExclamation, "RRConsultoria"
            Exit Function
        End If
    End If

    If dto.Exists("Descricao") Then
        descricao = Trim$(CStr(Nz(dto("Descricao"), "")))
    Else
        descricao = ""
    End If

    If Len(descricao) = 0 Then
        MsgBox "Informe a descrição da máquina.", vbExclamation, "RRConsultoria"
        Exit Function
    End If

    If dto.Exists("CustoHora") Then
        custoTexto = Trim$(CStr(Nz(dto("CustoHora"), "")))
    Else
        custoTexto = ""
    End If

    If Len(custoTexto) = 0 Then
        custoValor = 0
    Else
        Dim normalized As String
        normalized = Replace(custoTexto, " ", vbNullString)
        normalized = Replace(normalized, ".", vbNullString)
        normalized = Replace(normalized, ",", ".")
        If Not IsNumeric(normalized) Then
            MsgBox "Informe um valor numérico válido para o custo hora.", vbExclamation, "RRConsultoria"
            Exit Function
        End If
        custoValor = ParseDouble(custoTexto)
    End If

    dto("Descricao") = descricao
    dto("CustoHora") = custoValor

    For Each key In dto.Keys
        If StrComp(CStr(key), MAQ_ID_COLUMN, vbTextCompare) <> 0 Then
            Repo_SetValue targetRow, CStr(key), dto(key)
        End If
    Next key

    If isNew Then
        Repo_SetValue targetRow, "Ativo", True
    End If

    Maquina_Save = idValue

    If isNew Then
        Log_Add "MAQUINA", idValue, "CREATE", "Cadastro de máquina criado."
    Else
        Log_Add "MAQUINA", idValue, "UPDATE", "Cadastro de máquina atualizado."
    End If

    Exit Function
EH:
    MsgBox "Ocorreu um erro ao salvar a máquina: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Maquina_Get(ByVal id As String) As Object
    On Error GoTo EH

    Dim lo As ListObject
    Dim targetRow As ListRow
    Dim col As ListColumn
    Dim dict As Object

    If Len(Trim$(id)) = 0 Then Exit Function

    Set lo = Repo_GetTable(MAQ_SHEET, MAQ_TABLE)
    If lo Is Nothing Then
        MsgBox "Tabela de máquinas não encontrada (" & MAQ_SHEET & "!" & MAQ_TABLE & ").", _
               vbExclamation, "RRConsultoria"
        Exit Function
    End If

    Set targetRow = Repo_FindRowById(lo, MAQ_ID_COLUMN, id)
    If targetRow Is Nothing Then Exit Function

    Set dict = CreateObject("Scripting.Dictionary")
    For Each col In lo.ListColumns
        dict(col.Name) = Nz(targetRow.Range.Cells(1, col.Index).Value, "")
    Next col

    Set Maquina_Get = dict
    Exit Function
EH:
    MsgBox "Ocorreu um erro ao obter a máquina: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Maquina_List(ByVal q As String) As Collection
    On Error GoTo EH

    Dim lo As ListObject
    Dim lr As ListRow
    Dim col As ListColumn
    Dim dict As Object
    Dim matchQuery As String

    Set Maquina_List = New Collection

    Set lo = Repo_GetTable(MAQ_SHEET, MAQ_TABLE)
    If lo Is Nothing Then
        MsgBox "Tabela de máquinas não encontrada (" & MAQ_SHEET & "!" & MAQ_TABLE & ").", _
               vbExclamation, "RRConsultoria"
        Exit Function
    End If

    If lo.DataBodyRange Is Nothing Then Exit Function

    matchQuery = Nz(q, "")

    For Each lr In lo.ListRows
        If Repo_TextMatch(Repo_GetValue(lr, "Descricao"), matchQuery) _
           Or Repo_TextMatch(Repo_GetValue(lr, "Setor"), matchQuery) _
           Or Repo_TextMatch(Repo_GetValue(lr, "TagPatrimonial"), matchQuery) Then

            Set dict = CreateObject("Scripting.Dictionary")
            For Each col In lo.ListColumns
                dict(col.Name) = Nz(lr.Range.Cells(1, col.Index).Value, "")
            Next col
            Maquina_List.Add dict
        End If
    Next lr

    Exit Function
EH:
    MsgBox "Ocorreu um erro ao listar as máquinas: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Sub Maquina_Inativar(ByVal id As String, ByVal motivo As String)
    On Error GoTo EH

    Dim lo As ListObject
    Dim targetRow As ListRow
    Dim detail As String

    If Len(Trim$(id)) = 0 Then
        MsgBox "Informe um código de máquina válido para inativar.", vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    Set lo = Repo_GetTable(MAQ_SHEET, MAQ_TABLE)
    If lo Is Nothing Then
        MsgBox "Tabela de máquinas não encontrada (" & MAQ_SHEET & "!" & MAQ_TABLE & ").", _
               vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    Set targetRow = Repo_FindRowById(lo, MAQ_ID_COLUMN, id)
    If targetRow Is Nothing Then
        MsgBox "A máquina informada não foi encontrada: " & id, vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    Repo_SoftDelete targetRow, "Ativo"

    If Len(Trim$(motivo)) > 0 Then
        detail = "Motivo: " & motivo
    Else
        detail = ""
    End If

    Log_Add "MAQUINA", id, "INACTIVATE", detail

    Exit Sub
EH:
    MsgBox "Ocorreu um erro ao inativar a máquina: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub
