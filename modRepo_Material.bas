Attribute VB_Name = "modRepo_Material"
Option Explicit

' =============================================================================
' Module: modRepo_Material
' Description: Repositório de acesso a dados para materiais.
' =============================================================================

Private Const MAT_SHEET As String = "_D_Material"
Private Const MAT_TABLE As String = "T_Material"
Private Const MAT_ID_COLUMN As String = "ID_Material"

Public Function Material_Save(ByVal dto As Object) As String
    On Error GoTo EH

    Dim lo As ListObject
    Dim targetRow As ListRow
    Dim idValue As String
    Dim isNew As Boolean
    Dim key As Variant
    Dim descricao As String
    Dim unidade As String
    Dim estoqueMin As Double
    Dim estoqueMax As Double
    Dim estoqueMinText As String
    Dim estoqueMaxText As String

    ' Espera-se que dto seja um Scripting.Dictionary criado via CreateObject.
    Set lo = Repo_GetTable(MAT_SHEET, MAT_TABLE)
    If lo Is Nothing Then
        MsgBox "Tabela de materiais não encontrada (" & MAT_SHEET & "!" & MAT_TABLE & ").", _
               vbExclamation, "RRConsultoria"
        Exit Function
    End If

    If dto Is Nothing Then
        MsgBox "Os dados informados para salvar o material são inválidos.", vbExclamation, "RRConsultoria"
        Exit Function
    End If

    If dto.Exists(MAT_ID_COLUMN) Then
        idValue = CStr(Nz(dto(MAT_ID_COLUMN), ""))
    Else
        idValue = ""
    End If

    If Len(idValue) = 0 Then
        isNew = True
        idValue = "MAT-" & FxNextSeq("MAT", 6)
        Set targetRow = Repo_AddRow(lo)
        Repo_SetValue targetRow, MAT_ID_COLUMN, idValue
        Repo_SetValue targetRow, "Ativo", True
    Else
        Set targetRow = Repo_FindRowById(lo, MAT_ID_COLUMN, idValue)
        If targetRow Is Nothing Then
            MsgBox "O material informado não foi encontrado: " & idValue, vbExclamation, "RRConsultoria"
            Exit Function
        End If
    End If

    descricao = Trim$(CStr(Nz(dto("Descricao"), "")))
    If Len(descricao) = 0 Then
        MsgBox "Informe a descrição do material.", vbExclamation, "RRConsultoria"
        Exit Function
    End If

    unidade = Trim$(CStr(Nz(dto("UM"), "")))
    If Len(unidade) = 0 Then
        MsgBox "Informe a unidade de medida do material.", vbExclamation, "RRConsultoria"
        Exit Function
    End If

    estoqueMinText = Trim$(CStr(Nz(dto("EstoqueMin"), "")))
    If Len(estoqueMinText) > 0 Then
        If Not IsNumericText(estoqueMinText) Then
            MsgBox "Informe um valor numérico válido para o estoque mínimo.", vbExclamation, "RRConsultoria"
            Exit Function
        End If
    End If
    estoqueMin = ParseDouble(estoqueMinText)
    If estoqueMin < 0 Then
        MsgBox "O estoque mínimo não pode ser negativo.", vbExclamation, "RRConsultoria"
        Exit Function
    End If
    dto("EstoqueMin") = estoqueMin

    estoqueMaxText = Trim$(CStr(Nz(dto("EstoqueMax"), "")))
    If Len(estoqueMaxText) > 0 Then
        If Not IsNumericText(estoqueMaxText) Then
            MsgBox "Informe um valor numérico válido para o estoque máximo.", vbExclamation, "RRConsultoria"
            Exit Function
        End If
    End If
    estoqueMax = ParseDouble(estoqueMaxText)
    If estoqueMax < 0 Then
        MsgBox "O estoque máximo não pode ser negativo.", vbExclamation, "RRConsultoria"
        Exit Function
    End If
    dto("EstoqueMax") = estoqueMax

    If Not NormalizeNumericField(dto, "CustoMedio") Then Exit Function
    If Not NormalizeNumericField(dto, "LeadTimeDias") Then Exit Function
    If Not NormalizeNumericField(dto, "MultiploCompra") Then Exit Function

    If dto.Exists("Validade") Then
        Dim validadeTexto As String
        Dim validadeData As Date
        validadeTexto = Trim$(CStr(Nz(dto("Validade"), "")))
        If Len(validadeTexto) = 0 Then
            dto("Validade") = ""
        Else
            validadeData = ParseDate(validadeTexto)
            If validadeData = 0 Then
                MsgBox "Informe uma data válida para validade (ou deixe em branco).", vbExclamation, "RRConsultoria"
                Exit Function
            End If
            dto("Validade") = validadeData
        End If
    End If

    dto("Descricao") = descricao
    dto("UM") = unidade

    For Each key In dto.Keys
        If StrComp(CStr(key), MAT_ID_COLUMN, vbTextCompare) <> 0 Then
            Repo_SetValue targetRow, CStr(key), dto(key)
        End If
    Next key

    If isNew Then
        Repo_SetValue targetRow, "Ativo", True
    End If

    Material_Save = idValue

    If isNew Then
        Log_Add "MATERIAL", idValue, "CREATE", "Cadastro de material criado."
    Else
        Log_Add "MATERIAL", idValue, "UPDATE", "Cadastro de material atualizado."
    End If

    Exit Function
EH:
    MsgBox "Ocorreu um erro ao salvar o material: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Material_Get(ByVal id As String) As Object
    On Error GoTo EH

    Dim lo As ListObject
    Dim targetRow As ListRow
    Dim col As ListColumn
    Dim dict As Object

    If Len(Trim$(id)) = 0 Then Exit Function

    Set lo = Repo_GetTable(MAT_SHEET, MAT_TABLE)
    If lo Is Nothing Then
        MsgBox "Tabela de materiais não encontrada (" & MAT_SHEET & "!" & MAT_TABLE & ").", _
               vbExclamation, "RRConsultoria"
        Exit Function
    End If

    Set targetRow = Repo_FindRowById(lo, MAT_ID_COLUMN, id)
    If targetRow Is Nothing Then Exit Function

    Set dict = CreateObject("Scripting.Dictionary")
    For Each col In lo.ListColumns
        dict(col.Name) = Nz(targetRow.Range.Cells(1, col.Index).Value, "")
    Next col

    Set Material_Get = dict
    Exit Function
EH:
    MsgBox "Ocorreu um erro ao obter o material: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Material_List(ByVal q As String) As Collection
    On Error GoTo EH

    Dim lo As ListObject
    Dim lr As ListRow
    Dim col As ListColumn
    Dim dict As Object
    Dim matchQuery As String

    Set Material_List = New Collection

    Set lo = Repo_GetTable(MAT_SHEET, MAT_TABLE)
    If lo Is Nothing Then
        MsgBox "Tabela de materiais não encontrada (" & MAT_SHEET & "!" & MAT_TABLE & ").", _
               vbExclamation, "RRConsultoria"
        Exit Function
    End If

    If lo.DataBodyRange Is Nothing Then Exit Function

    matchQuery = Nz(q, "")

    For Each lr In lo.ListRows
        If Repo_TextMatch(Repo_GetValue(lr, "Descricao"), matchQuery) _
           Or Repo_TextMatch(Repo_GetValue(lr, "Grupo"), matchQuery) _
           Or Repo_TextMatch(Repo_GetValue(lr, "NCM"), matchQuery) Then

            Set dict = CreateObject("Scripting.Dictionary")
            For Each col In lo.ListColumns
                dict(col.Name) = Nz(lr.Range.Cells(1, col.Index).Value, "")
            Next col
            Material_List.Add dict
        End If
    Next lr

    Exit Function
EH:
    MsgBox "Ocorreu um erro ao listar os materiais: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Sub Material_Inativar(ByVal id As String, ByVal motivo As String)
    On Error GoTo EH

    Dim lo As ListObject
    Dim targetRow As ListRow
    Dim detail As String

    If Len(Trim$(id)) = 0 Then
        MsgBox "Informe um código de material válido para inativar.", vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    Set lo = Repo_GetTable(MAT_SHEET, MAT_TABLE)
    If lo Is Nothing Then
        MsgBox "Tabela de materiais não encontrada (" & MAT_SHEET & "!" & MAT_TABLE & ").", _
               vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    Set targetRow = Repo_FindRowById(lo, MAT_ID_COLUMN, id)
    If targetRow Is Nothing Then
        MsgBox "Material não encontrado: " & id, vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    Repo_SoftDelete targetRow, "Ativo"

    detail = "Motivo: " & Nz(motivo, "")
    Log_Add "MATERIAL", id, "INATIVAR", detail

    Exit Sub
EH:
    MsgBox "Ocorreu um erro ao inativar o material: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Function NormalizeNumericField(ByVal dto As Object, _
                                       ByVal fieldName As String) As Boolean
    Dim textValue As String

    NormalizeNumericField = True
    If Not dto.Exists(fieldName) Then Exit Function

    textValue = Trim$(CStr(Nz(dto(fieldName), "")))
    If Len(textValue) = 0 Then
        dto(fieldName) = 0
        Exit Function
    End If

    If Not IsNumericText(textValue) Then
        MsgBox "Informe um valor numérico válido para " & fieldName & ".", vbExclamation, "RRConsultoria"
        NormalizeNumericField = False
        Exit Function
    End If

    dto(fieldName) = ParseDouble(textValue)
End Function

Private Function IsNumericText(ByVal textValue As String) As Boolean
    Dim normalized As String

    normalized = Replace(textValue, " ", vbNullString)
    normalized = Replace(normalized, ".", vbNullString)
    normalized = Replace(normalized, ",", ".")

    IsNumericText = IsNumeric(normalized)
End Function

