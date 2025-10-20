Attribute VB_Name = "modCfg"
Option Explicit

' =============================================================================
' Module: modCfg
' Description: Rotinas de configuração para o Mini-ERP RRConsultoria.
' =============================================================================

Public Sub Cfg_Ensure()
    On Error GoTo EH

    Dim wsCfg As Worksheet
    Dim headers As Variant
    Dim loCfg As ListObject

    headers = Array("Chave", "Valor", "Descricao")

    Set wsCfg = EnsureSheet("_CFG")
    Set loCfg = EnsureTable(wsCfg, "T_CFG", headers)
    If loCfg Is Nothing Then Exit Sub

    Cfg_SetDefault "Empresa_Nome", "RRConsultoria", "Nome da empresa"
    Cfg_SetDefault "ModoOperacao", "FERRAMENTARIA", "Modo de operação (FERRAMENTARIA ou SERRALHERIA)"
    Cfg_SetDefault "MarkupPadrao", "0,25", "Markup padrão aplicado nas operações"
    Cfg_SetDefault "ToleranciaPrecoProduto", "0,05", "Tolerância percentual de preço do produto"
    Cfg_SetDefault "Receita_Politica", "FECHAMENTO", "Política de emissão de receitas"
    Cfg_SetDefault "PDF_Path", DefaultFolder(), "Caminho padrão para geração de PDFs"
    Cfg_SetDefault "Backup_Path", DefaultFolder(), "Caminho padrão para backups"

    Exit Sub
EH:
    MsgBox "Ocorreu um erro em Cfg_Ensure: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Public Sub Cfg_SetDefault(ByVal k As String, ByVal v As String, ByVal desc As String)
    On Error GoTo EH

    Dim wsCfg As Worksheet
    Dim loCfg As ListObject
    Dim headers As Variant
    Dim targetRow As Range
    Dim findCell As Range

    headers = Array("Chave", "Valor", "Descricao")

    Set wsCfg = EnsureSheet("_CFG")
    Set loCfg = EnsureTable(wsCfg, "T_CFG", headers)
    If loCfg Is Nothing Then Exit Sub

    If loCfg.DataBodyRange Is Nothing Then
        Set targetRow = loCfg.HeaderRowRange.Offset(1, 0).Resize(1, loCfg.ListColumns.Count)
        targetRow.Cells(1, 1).Value = k
        targetRow.Cells(1, 2).Value = v
        targetRow.Cells(1, 3).Value = desc
    Else
        Set findCell = loCfg.ListColumns(1).DataBodyRange.Find( _
            What:=k, _
            LookIn:=xlValues, _
            LookAt:=xlWhole, _
            SearchOrder:=xlByRows, _
            SearchDirection:=xlNext, _
            MatchCase:=False, _
            SearchFormat:=False)

        If findCell Is Nothing Then
            Set targetRow = loCfg.ListRows.Add.Range
            targetRow.Cells(1, 1).Value = k
            targetRow.Cells(1, 2).Value = v
            targetRow.Cells(1, 3).Value = desc
        Else
            findCell.Offset(0, 2).Value = desc

            If LenB(CStr(Nz(findCell.Offset(0, 1).Value, vbNullString))) = 0 Then
                findCell.Offset(0, 1).Value = v
            End If
        End If
    End If

    Exit Sub
EH:
    MsgBox "Ocorreu um erro em Cfg_SetDefault: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Public Function Cfg_Get(ByVal k As String, Optional ByVal defaultVal As String = "") As String
    On Error GoTo EH

    Dim wsCfg As Worksheet
    Dim loCfg As ListObject
    Dim headers As Variant
    Dim findCell As Range
    Dim candidate As Variant

    Cfg_Get = defaultVal

    headers = Array("Chave", "Valor", "Descricao")

    Set wsCfg = EnsureSheet("_CFG")
    Set loCfg = EnsureTable(wsCfg, "T_CFG", headers)
    If loCfg Is Nothing Then GoTo ExitPoint

    If loCfg.DataBodyRange Is Nothing Then
        GoTo ExitPoint
    End If

    Set findCell = loCfg.ListColumns(1).DataBodyRange.Find( _
        What:=k, _
        LookIn:=xlValues, _
        LookAt:=xlWhole, _
        SearchOrder:=xlByRows, _
        SearchDirection:=xlNext, _
        MatchCase:=False, _
        SearchFormat:=False)

    If Not findCell Is Nothing Then
        candidate = findCell.Offset(0, 1).Value
        If LenB(CStr(Nz(candidate, vbNullString))) <> 0 Then
            Cfg_Get = CStr(Nz(candidate, defaultVal))
        End If
    End If

ExitPoint:
    Exit Function
EH:
    MsgBox "Ocorreu um erro em Cfg_Get: " & Err.Description, vbExclamation, "RRConsultoria"
End Function
