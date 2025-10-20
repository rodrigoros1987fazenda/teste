Attribute VB_Name = "modRepo_Parada"
Option Explicit

' =============================================================================
' Module: modRepo_Parada
' Description: Persistência e consulta de registros de paradas de máquina.
' =============================================================================

Private Const PARADA_SHEET As String = "_APONT_PARADA"
Private Const PARADA_TABLE As String = "T_PARADA"
Private Const PARADA_ID As String = "ID_Parada"

Private Function EnsureParadaTable() As ListObject
    Dim headers As Variant
    headers = Array(PARADA_ID, "DataIni", "DataFim", "ID_Maq", "Motivo", "OS_Ref", "Obs")
    Set EnsureParadaTable = EnsureTable(EnsureSheet(PARADA_SHEET), PARADA_TABLE, headers)
End Function

Private Function DtoValue(ByVal dto As Object, ByVal key As String, Optional ByVal defaultValue As Variant) As Variant
    If dto Is Nothing Then
        DtoValue = defaultValue
    ElseIf TypeName(dto) = "Dictionary" Or TypeName(dto) = "Scripting.Dictionary" Then
        If dto.Exists(key) Then
            DtoValue = dto.Item(key)
        Else
            DtoValue = defaultValue
        End If
    Else
        On Error Resume Next
        DtoValue = dto.Item(key)
        If Err.Number <> 0 Then
            DtoValue = defaultValue
            Err.Clear
        End If
        On Error GoTo 0
    End If
End Function

Public Function Parada_Save(ByVal dto As Object) As String
    On Error GoTo EH

    Dim lo As ListObject
    Dim row As ListRow
    Dim idValue As String
    Dim isNew As Boolean
    Dim dataIni As Date
    Dim dataFim As Date
    Dim key As Variant

    Set lo = EnsureParadaTable()

    If dto Is Nothing Then Err.Raise vbObjectError + 1300, , "Informe os dados da parada."

    idValue = CStr(Nz(DtoValue(dto, PARADA_ID, ""), ""))
    dataIni = ParseDate(CStr(Nz(DtoValue(dto, "DataIni", ""), "")))
    dataFim = ParseDate(CStr(Nz(DtoValue(dto, "DataFim", ""), "")))

    If dataIni = 0 Then Err.Raise vbObjectError + 1301, , "Informe a data/hora inicial da parada."
    If dataFim = 0 Then Err.Raise vbObjectError + 1302, , "Informe a data/hora final da parada."
    If dataFim <= dataIni Then Err.Raise vbObjectError + 1303, , "A data/hora final deve ser maior que a inicial."

    If Len(idValue) = 0 Then
        isNew = True
        idValue = "PD-" & FxNextSeq("PD", 7, True)
        Set row = Repo_AddRow(lo)
        Repo_SetValue row, PARADA_ID, idValue
    Else
        Set row = Repo_FindRowById(lo, PARADA_ID, idValue)
        If row Is Nothing Then
            isNew = True
            Set row = Repo_AddRow(lo)
            Repo_SetValue row, PARADA_ID, idValue
        End If
    End If

    Repo_SetValue row, "DataIni", dataIni
    Repo_SetValue row, "DataFim", dataFim
    Repo_SetValue row, "ID_Maq", Nz(DtoValue(dto, "ID_Maq", ""), "")
    Repo_SetValue row, "Motivo", Nz(DtoValue(dto, "Motivo", ""), "")
    Repo_SetValue row, "OS_Ref", Nz(DtoValue(dto, "OS_Ref", ""), "")
    Repo_SetValue row, "Obs", Nz(DtoValue(dto, "Obs", ""), "")

    ' Permite atualizar quaisquer colunas adicionais presentes no DTO.
    If TypeName(dto) = "Dictionary" Or TypeName(dto) = "Scripting.Dictionary" Then
        For Each key In dto.Keys
            If StrComp(CStr(key), PARADA_ID, vbTextCompare) <> 0 Then
                Repo_SetValue row, CStr(key), dto(key)
            End If
        Next key
    End If

    Parada_Save = idValue

    If isNew Then
        Log_Add "PARADA", idValue, "PARADA_CREATE", "Parada registrada."
    Else
        Log_Add "PARADA", idValue, "PARADA_UPDATE", "Parada atualizada."
    End If

    Exit Function
EH:
    MsgBox "Erro ao salvar parada: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Parada_List(ByVal dtIni As Date, ByVal dtFim As Date, Optional ByVal idMaq As String = "") As Collection
    On Error GoTo EH

    Dim lo As ListObject
    Dim row As ListRow
    Dim dto As Object
    Dim dataIniRow As Date
    Dim dataFimRow As Date
    Dim filtroMaq As String
    Dim result As New Collection

    Set lo = Repo_GetTable(PARADA_SHEET, PARADA_TABLE)
    If lo Is Nothing Or lo.DataBodyRange Is Nothing Then
        Set Parada_List = result
        Exit Function
    End If

    filtroMaq = Trim$(idMaq)

    For Each row In lo.ListRows
        dataIniRow = 0
        dataFimRow = 0
        If Nz(Repo_GetValue(row, "DataIni"), "") <> "" Then dataIniRow = CDate(Repo_GetValue(row, "DataIni"))
        If Nz(Repo_GetValue(row, "DataFim"), "") <> "" Then dataFimRow = CDate(Repo_GetValue(row, "DataFim"))

        If (dtIni = 0 Or dataFimRow >= dtIni) And (dtFim = 0 Or dataIniRow <= dtFim) Then
            If Len(filtroMaq) = 0 Or StrComp(Repo_GetValue(row, "ID_Maq"), filtroMaq, vbTextCompare) = 0 Then
                Set dto = CreateObject("Scripting.Dictionary")
                dto(PARADA_ID) = Repo_GetValue(row, PARADA_ID)
                dto("DataIni") = Repo_GetValue(row, "DataIni")
                dto("DataFim") = Repo_GetValue(row, "DataFim")
                dto("ID_Maq") = Repo_GetValue(row, "ID_Maq")
                dto("Motivo") = Repo_GetValue(row, "Motivo")
                dto("OS_Ref") = Repo_GetValue(row, "OS_Ref")
                dto("Obs") = Repo_GetValue(row, "Obs")
                result.Add dto
            End If
        End If
    Next row

    Set Parada_List = result
    Exit Function
EH:
    MsgBox "Erro ao listar paradas: " & Err.Description, vbExclamation, "RRConsultoria"
End Function
