Attribute VB_Name = "modRepo_Produto"
Option Explicit

' =============================================================================
' Module: modRepo_Produto
' Description: Repositório de acesso a dados para produtos e serviços.
' =============================================================================

Private Const PROD_SHEET As String = "_D_Produto"
Private Const PROD_TABLE As String = "T_Produto"
Private Const PROD_ID_COLUMN As String = "ID_ProdServ"

Public Function Produto_Save(ByVal dto As Object) As String
    On Error GoTo EH

    Dim lo As ListObject
    Dim targetRow As ListRow
    Dim idValue As String
    Dim isNew As Boolean
    Dim descricao As String
    Dim tipoEntrada As String
    Dim tipoValidado As String
    Dim precoTexto As String
    Dim precoValor As Double
    Dim key As Variant

    ' Espera-se que dto seja um Scripting.Dictionary criado via CreateObject.
    Set lo = Repo_GetTable(PROD_SHEET, PROD_TABLE)
    If lo Is Nothing Then
        MsgBox "Tabela de produtos não encontrada (" & PROD_SHEET & "!" & PROD_TABLE & ").", _
               vbExclamation, "RRConsultoria"
        Exit Function
    End If

    If dto Is Nothing Then
        MsgBox "Os dados informados para salvar o produto são inválidos.", vbExclamation, "RRConsultoria"
        Exit Function
    End If

    If dto.Exists(PROD_ID_COLUMN) Then
        idValue = CStr(Nz(dto(PROD_ID_COLUMN), ""))
    Else
        idValue = ""
    End If

    If Len(idValue) = 0 Then
        isNew = True
        idValue = "PRO-" & FxNextSeq("PRO", 6)
        Set targetRow = Repo_AddRow(lo)
        Repo_SetValue targetRow, PROD_ID_COLUMN, idValue
        Repo_SetValue targetRow, "Ativo", True
    Else
        Set targetRow = Repo_FindRowById(lo, PROD_ID_COLUMN, idValue)
        If targetRow Is Nothing Then
            MsgBox "O produto informado não foi encontrado: " & idValue, vbExclamation, "RRConsultoria"
            Exit Function
        End If
    End If

    descricao = Trim$(CStr(Nz(dto("Descricao"), "")))
    If Len(descricao) = 0 Then
        MsgBox "Informe a descrição do produto.", vbExclamation, "RRConsultoria"
        Exit Function
    End If

    tipoEntrada = Trim$(CStr(Nz(dto("Tipo"), "")))
    If Len(tipoEntrada) = 0 Then
        MsgBox "Informe o tipo do produto.", vbExclamation, "RRConsultoria"
        Exit Function
    End If

    tipoValidado = MatchTipo(tipoEntrada)
    If Len(tipoValidado) = 0 Then
        MsgBox "Tipo de produto inválido. Use Produto, Serviço, Kit ou Projeto.", vbExclamation, "RRConsultoria"
        Exit Function
    End If

    precoTexto = Trim$(CStr(Nz(dto("PrecoTabela"), "")))
    If Len(precoTexto) > 0 Then
        If Not IsNumericText(precoTexto) Then
            MsgBox "Informe um valor numérico válido para o preço de tabela.", vbExclamation, "RRConsultoria"
            Exit Function
        End If
        precoValor = ParseDouble(precoTexto)
    Else
        precoValor = 0
    End If

    dto("Descricao") = descricao
    dto("Tipo") = tipoValidado
    dto("PrecoTabela") = precoValor

    For Each key In dto.Keys
        If StrComp(CStr(key), PROD_ID_COLUMN, vbTextCompare) <> 0 Then
            Repo_SetValue targetRow, CStr(key), dto(key)
        End If
    Next key

    If isNew Then
        Repo_SetValue targetRow, "Ativo", True
    End If

    Produto_Save = idValue

    If isNew Then
        Log_Add "PRODUTO", idValue, "CREATE", "Cadastro de produto criado."
    Else
        Log_Add "PRODUTO", idValue, "UPDATE", "Cadastro de produto atualizado."
    End If

    Exit Function
EH:
    MsgBox "Ocorreu um erro ao salvar o produto: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Produto_Get(ByVal id As String) As Object
    On Error GoTo EH

    Dim lo As ListObject
    Dim targetRow As ListRow
    Dim col As ListColumn
    Dim dict As Object

    If Len(Trim$(id)) = 0 Then Exit Function

    Set lo = Repo_GetTable(PROD_SHEET, PROD_TABLE)
    If lo Is Nothing Then
        MsgBox "Tabela de produtos não encontrada (" & PROD_SHEET & "!" & PROD_TABLE & ").", _
               vbExclamation, "RRConsultoria"
        Exit Function
    End If

    Set targetRow = Repo_FindRowById(lo, PROD_ID_COLUMN, id)
    If targetRow Is Nothing Then Exit Function

    Set dict = CreateObject("Scripting.Dictionary")
    For Each col In lo.ListColumns
        dict(col.Name) = Nz(targetRow.Range.Cells(1, col.Index).Value, "")
    Next col

    Set Produto_Get = dict
    Exit Function
EH:
    MsgBox "Ocorreu um erro ao obter o produto: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Produto_List(ByVal q As String) As Collection
    On Error GoTo EH

    Dim lo As ListObject
    Dim lr As ListRow
    Dim col As ListColumn
    Dim dict As Object
    Dim matchQuery As String

    Set Produto_List = New Collection

    Set lo = Repo_GetTable(PROD_SHEET, PROD_TABLE)
    If lo Is Nothing Then
        MsgBox "Tabela de produtos não encontrada (" & PROD_SHEET & "!" & PROD_TABLE & ").", _
               vbExclamation, "RRConsultoria"
        Exit Function
    End If

    If lo.DataBodyRange Is Nothing Then Exit Function

    matchQuery = Nz(q, "")

    For Each lr In lo.ListRows
        If Repo_TextMatch(Repo_GetValue(lr, "Descricao"), matchQuery) _
           Or Repo_TextMatch(Repo_GetValue(lr, "Tipo"), matchQuery) _
           Or Repo_TextMatch(Repo_GetValue(lr, "ID_ProdServ"), matchQuery) Then

            Set dict = CreateObject("Scripting.Dictionary")
            For Each col In lo.ListColumns
                dict(col.Name) = Nz(lr.Range.Cells(1, col.Index).Value, "")
            Next col
            Produto_List.Add dict
        End If
    Next lr

    Exit Function
EH:
    MsgBox "Ocorreu um erro ao listar os produtos: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Sub Produto_Inativar(ByVal id As String, ByVal motivo As String)
    On Error GoTo EH

    Dim lo As ListObject
    Dim targetRow As ListRow
    Dim detail As String

    If Len(Trim$(id)) = 0 Then
        MsgBox "Informe um código de produto válido para inativar.", vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    Set lo = Repo_GetTable(PROD_SHEET, PROD_TABLE)
    If lo Is Nothing Then
        MsgBox "Tabela de produtos não encontrada (" & PROD_SHEET & "!" & PROD_TABLE & ").", _
               vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    Set targetRow = Repo_FindRowById(lo, PROD_ID_COLUMN, id)
    If targetRow Is Nothing Then
        MsgBox "Produto não encontrado: " & id, vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    Repo_SoftDelete targetRow, "Ativo"

    detail = "Motivo: " & Nz(motivo, "")
    Log_Add "PRODUTO", id, "INATIVAR", detail

    Exit Sub
EH:
    MsgBox "Ocorreu um erro ao inativar o produto: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Function MatchTipo(ByVal tipoEntrada As String) As String
    Dim tipos As Variant
    Dim i As Long

    tipos = Array("Produto", "Serviço", "Kit", "Projeto")

    For i = LBound(tipos) To UBound(tipos)
        If StrComp(tipoEntrada, CStr(tipos(i)), vbTextCompare) = 0 Then
            MatchTipo = CStr(tipos(i))
            Exit For
        End If
    Next i
End Function

Private Function IsNumericText(ByVal textValue As String) As Boolean
    Dim normalized As String

    normalized = Replace(textValue, " ", vbNullString)
    normalized = Replace(normalized, ".", vbNullString)
    normalized = Replace(normalized, ",", ".")

    IsNumericText = IsNumeric(normalized)
End Function
