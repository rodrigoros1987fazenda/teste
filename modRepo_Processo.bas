Attribute VB_Name = "modRepo_Processo"
Option Explicit

' ============================================================================
' Module: modRepo_Processo
' Description: Repositório de processos produtivos (CRUD sobre T_Processos).
' ============================================================================

Private Const PRC_SHEET As String = "_D_Processo"
Private Const PRC_TABLE As String = "T_Processos"
Private Const PRC_ID_COLUMN As String = "ID_Processo"

Public Function Processo_Save(ByVal dto As Object) As String
    On Error GoTo EH

    Dim lo As ListObject
    Dim targetRow As ListRow
    Dim idValue As String
    Dim isNew As Boolean
    Dim key As Variant
    Dim descricao As String
    Dim seqTexto As String
    Dim seqValor As Double
    Dim normalized As String

    ' Espera-se que dto seja um Scripting.Dictionary criado via CreateObject.
    Set lo = Repo_GetTable(PRC_SHEET, PRC_TABLE)
    If lo Is Nothing Then
        MsgBox "Tabela de processos não encontrada (" & PRC_SHEET & "!" & PRC_TABLE & ").", _
               vbExclamation, "RRConsultoria"
        Exit Function
    End If

    If dto Is Nothing Then
        MsgBox "Os dados informados para salvar o processo são inválidos.", vbExclamation, "RRConsultoria"
        Exit Function
    End If

    If dto.Exists(PRC_ID_COLUMN) Then
        idValue = CStr(Nz(dto(PRC_ID_COLUMN), ""))
    Else
        idValue = ""
    End If

    If Len(idValue) = 0 Then
        isNew = True
        idValue = "PRC-" & FxNextSeq("PRC", 6)
        Set targetRow = Repo_AddRow(lo)
        Repo_SetValue targetRow, PRC_ID_COLUMN, idValue
        Repo_SetValue targetRow, "Ativo", True
    Else
        Set targetRow = Repo_FindRowById(lo, PRC_ID_COLUMN, idValue)
        If targetRow Is Nothing Then
            MsgBox "O processo informado não foi encontrado: " & idValue, vbExclamation, "RRConsultoria"
            Exit Function
        End If
    End If

    descricao = Trim$(CStr(Nz(dto("Descricao"), "")))
    If Len(descricao) = 0 Then
        MsgBox "Informe a descrição do processo.", vbExclamation, "RRConsultoria"
        Exit Function
    End If

    seqTexto = Trim$(CStr(Nz(dto("SeqPadrao"), "")))
    If Len(seqTexto) = 0 Then
        seqValor = 0
    Else
        normalized = Replace(seqTexto, ".", "")
        normalized = Replace(normalized, ",", ".")
        If Not IsNumeric(normalized) Then
            MsgBox "Informe um valor numérico válido para a sequência padrão.", vbExclamation, "RRConsultoria"
            Exit Function
        End If
        seqValor = ParseDouble(seqTexto)
    End If

    dto("Descricao") = descricao
    dto("SeqPadrao") = seqValor

    For Each key In dto.Keys
        If StrComp(CStr(key), PRC_ID_COLUMN, vbTextCompare) <> 0 Then
            Repo_SetValue targetRow, CStr(key), dto(key)
        End If
    Next key

    If isNew Then
        Repo_SetValue targetRow, "Ativo", True
    End If

    Processo_Save = idValue

    If isNew Then
        Log_Add "PROCESSO", idValue, "CREATE", "Cadastro de processo criado."
    Else
        Log_Add "PROCESSO", idValue, "UPDATE", "Cadastro de processo atualizado."
    End If

    Exit Function
EH:
    MsgBox "Ocorreu um erro ao salvar o processo: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Processo_Get(ByVal id As String) As Object
    On Error GoTo EH

    Dim lo As ListObject
    Dim targetRow As ListRow
    Dim col As ListColumn
    Dim dict As Object

    If Len(Trim$(id)) = 0 Then Exit Function

    Set lo = Repo_GetTable(PRC_SHEET, PRC_TABLE)
    If lo Is Nothing Then
        MsgBox "Tabela de processos não encontrada (" & PRC_SHEET & "!" & PRC_TABLE & ").", _
               vbExclamation, "RRConsultoria"
        Exit Function
    End If

    Set targetRow = Repo_FindRowById(lo, PRC_ID_COLUMN, id)
    If targetRow Is Nothing Then Exit Function

    Set dict = CreateObject("Scripting.Dictionary")
    For Each col In lo.ListColumns
        dict(col.Name) = Nz(targetRow.Range.Cells(1, col.Index).Value, "")
    Next col

    Set Processo_Get = dict
    Exit Function
EH:
    MsgBox "Ocorreu um erro ao obter o processo: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Processo_List(ByVal q As String) As Collection
    On Error GoTo EH

    Dim lo As ListObject
    Dim lr As ListRow
    Dim col As ListColumn
    Dim dict As Object
    Dim matchQuery As String

    Set Processo_List = New Collection

    Set lo = Repo_GetTable(PRC_SHEET, PRC_TABLE)
    If lo Is Nothing Then
        MsgBox "Tabela de processos não encontrada (" & PRC_SHEET & "!" & PRC_TABLE & ").", _
               vbExclamation, "RRConsultoria"
        Exit Function
    End If

    If lo.DataBodyRange Is Nothing Then Exit Function

    matchQuery = Trim$(q)

    For Each lr In lo.ListRows
        If Len(matchQuery) = 0 _
           Or Repo_TextMatch(Repo_GetValue(lr, "Descricao"), matchQuery) _
           Or Repo_TextMatch(Repo_GetValue(lr, "Obs"), matchQuery) Then
            Set dict = CreateObject("Scripting.Dictionary")
            For Each col In lo.ListColumns
                dict(col.Name) = Nz(lr.Range.Cells(1, col.Index).Value, "")
            Next col
            Processo_List.Add dict
        End If
    Next lr

    Exit Function
EH:
    MsgBox "Ocorreu um erro ao listar os processos: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Sub Processo_Inativar(ByVal id As String, ByVal motivo As String)
    On Error GoTo EH

    Dim lo As ListObject
    Dim targetRow As ListRow

    If Len(Trim$(id)) = 0 Then Exit Sub

    Set lo = Repo_GetTable(PRC_SHEET, PRC_TABLE)
    If lo Is Nothing Then
        MsgBox "Tabela de processos não encontrada (" & PRC_SHEET & "!" & PRC_TABLE & ").", _
               vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    Set targetRow = Repo_FindRowById(lo, PRC_ID_COLUMN, id)
    If targetRow Is Nothing Then Exit Sub

    Repo_SoftDelete targetRow

    Log_Add "PROCESSO", id, "INATIVAR", Nz(motivo, "")

    Exit Sub
EH:
    MsgBox "Ocorreu um erro ao inativar o processo: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

