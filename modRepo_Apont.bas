Attribute VB_Name = "modRepo_Apont"
Option Explicit

' ============================================================================
' Module: modRepo_Apont
' Description: Registro de apontamentos de produção.
' ============================================================================

Private Const SHEET_NAME As String = "_APONT"
Private Const TABLE_NAME As String = "T_APONT"

Private Function EnsureApontTable() As ListObject
    Dim headers As Variant
    headers = Array("ID_Apont", "ID_OS", "SeqItem", "DataIni", "DataFim", "ID_Func", "ID_Maq", _
                    "ID_Processo", "QtdeBoa", "QtdeRefugo", "Obs", "LotePapelID")
    Set EnsureApontTable = EnsureTable(EnsureSheet(SHEET_NAME), TABLE_NAME, headers)
End Function

Private Function DtoVal(ByVal dto As Object, ByVal key As String, Optional ByVal defaultValue As Variant) As Variant
    If dto Is Nothing Then
        DtoVal = defaultValue
    ElseIf TypeName(dto) = "Dictionary" Or TypeName(dto) = "Scripting.Dictionary" Then
        If dto.Exists(key) Then
            DtoVal = dto.Item(key)
        Else
            DtoVal = defaultValue
        End If
    Else
        On Error Resume Next
        DtoVal = dto.Item(key)
        If Err.Number <> 0 Then
            DtoVal = defaultValue
            Err.Clear
        End If
        On Error GoTo 0
    End If
End Function

Public Function Apont_Save(ByVal dto As Object) As String
    On Error GoTo EH

    Dim lo As ListObject
    Dim row As ListRow
    Dim idOS As String
    Dim idApont As String
    Dim materiais As Collection
    Dim item As Variant
    Dim dataIni As Date
    Dim dataFim As Date
    Dim osInfo As Object

    Set lo = EnsureApontTable()

    idOS = Nz(DtoVal(dto, "ID_OS", ""), "")
    If Len(idOS) = 0 Then Err.Raise vbObjectError + 810, , "Informe a OS do apontamento."

    Set osInfo = OS_Get(idOS)
    If StrComp(Nz(osInfo("Status"), ""), "EMPRODUCAO", vbTextCompare) <> 0 Then
        Err.Raise vbObjectError + 811, , "A OS precisa estar em produção para receber apontamentos."
    End If

    dataIni = Nz(DtoVal(dto, "DataIni", Now), Now)
    dataFim = Nz(DtoVal(dto, "DataFim", 0), 0)
    If dataFim <> 0 And dataFim <= dataIni Then
        Err.Raise vbObjectError + 812, , "Data/hora final deve ser maior que a inicial."
    End If

    idApont = "AP-" & FxNextSeq("AP", 7, True)
    Set row = Repo_AddRow(lo)

    Repo_SetValue row, "ID_Apont", idApont
    Repo_SetValue row, "ID_OS", idOS
    Repo_SetValue row, "SeqItem", Nz(DtoVal(dto, "SeqItem", 0), 0)
    Repo_SetValue row, "DataIni", dataIni
    Repo_SetValue row, "DataFim", Nz(DtoVal(dto, "DataFim", ""), "")
    Repo_SetValue row, "ID_Func", Nz(DtoVal(dto, "ID_Func", ""), "")
    Repo_SetValue row, "ID_Maq", Nz(DtoVal(dto, "ID_Maq", ""), "")
    Repo_SetValue row, "ID_Processo", Nz(DtoVal(dto, "ID_Processo", ""), "")
    Repo_SetValue row, "QtdeBoa", Nz(DtoVal(dto, "QtdeBoa", 0), 0)
    Repo_SetValue row, "QtdeRefugo", Nz(DtoVal(dto, "QtdeRefugo", 0), 0)
    Repo_SetValue row, "Obs", Nz(DtoVal(dto, "Obs", ""), "")
    Repo_SetValue row, "LotePapelID", Nz(DtoVal(dto, "LotePapelID", ""), "")

    If Not dto Is Nothing Then
        On Error Resume Next
        Set materiais = dto.Item("Materiais")
        On Error GoTo EH
    End If

    If Not materiais Is Nothing Then
        For Each item In materiais
            Estoque_BaixaProvisoria idOS, Nz(item("ID"), ""), CDbl(Nz(item("Qtde"), 0)), Nz(item("UM"), "UN")
        Next item
    End If

    Log_Add "APONT", idApont, "APONT_SAVE", "Apontamento registrado para OS " & idOS
    Apont_Save = idApont
    Exit Function
EH:
    MsgBox "Erro ao registrar apontamento: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Apont_ListByOS(ByVal idOS As String) As Collection
    On Error GoTo EH

    Dim lo As ListObject
    Dim row As ListRow
    Dim dto As Object
    Dim result As New Collection

    Set lo = Repo_GetTable(SHEET_NAME, TABLE_NAME)
    If lo Is Nothing Or lo.DataBodyRange Is Nothing Then
        Set Apont_ListByOS = result
        Exit Function
    End If

    For Each row In lo.ListRows
        If StrComp(Repo_GetValue(row, "ID_OS"), idOS, vbTextCompare) = 0 Then
            Set dto = CreateObject("Scripting.Dictionary")
            dto("ID_Apont") = Repo_GetValue(row, "ID_Apont")
            dto("ID_OS") = Repo_GetValue(row, "ID_OS")
            dto("SeqItem") = Repo_GetValue(row, "SeqItem")
            dto("DataIni") = Repo_GetValue(row, "DataIni")
            dto("DataFim") = Repo_GetValue(row, "DataFim")
            dto("ID_Func") = Repo_GetValue(row, "ID_Func")
            dto("ID_Maq") = Repo_GetValue(row, "ID_Maq")
            dto("ID_Processo") = Repo_GetValue(row, "ID_Processo")
            dto("QtdeBoa") = Repo_GetValue(row, "QtdeBoa")
            dto("QtdeRefugo") = Repo_GetValue(row, "QtdeRefugo")
            dto("Obs") = Repo_GetValue(row, "Obs")
            dto("LotePapelID") = Repo_GetValue(row, "LotePapelID")
            result.Add dto
        End If
    Next row

    Set Apont_ListByOS = result
    Exit Function
EH:
    MsgBox "Erro ao listar apontamentos: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Apont_ExisteAberto(ByVal idOS As String) As Boolean
    On Error GoTo EH

    Dim lo As ListObject
    Dim row As ListRow

    Apont_ExisteAberto = False

    Set lo = Repo_GetTable(SHEET_NAME, TABLE_NAME)
    If lo Is Nothing Or lo.DataBodyRange Is Nothing Then Exit Function

    For Each row In lo.ListRows
        If StrComp(Repo_GetValue(row, "ID_OS"), idOS, vbTextCompare) = 0 Then
            If Nz(Repo_GetValue(row, "DataFim"), "") = "" Then
                Apont_ExisteAberto = True
                Exit For
            End If
        End If
    Next row
    Exit Function
EH:
    MsgBox "Erro ao verificar apontamentos abertos: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

