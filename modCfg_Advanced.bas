Attribute VB_Name = "modCfg_Advanced"
Option Explicit

' =============================================================================
' Module: modCfg_Advanced
' Description: Rotinas de configuração avançada para o Mini-ERP RRConsultoria.
' =============================================================================

Public Sub Cfg_Advanced_Ensure()
    On Error GoTo EH

    Dim wsCfg As Worksheet
    Dim loCfg As ListObject
    Dim headers As Variant

    headers = Array("Chave", "Valor", "Descricao")

    Set wsCfg = EnsureSheet("_CFG")
    Set loCfg = EnsureTable(wsCfg, "T_CFG", headers)
    If loCfg Is Nothing Then Exit Sub

    EnsureCfgValue "Empresa_CNPJ", "", "CNPJ da empresa"
    EnsureCfgValue "Empresa_IE", "", "Inscrição estadual"
    EnsureCfgValue "Empresa_Endereco", "", "Endereço completo da empresa"
    EnsureCfgValue "AliquotaImpostosReceita", Format$(0.06, "0.00"), "Alíquota de impostos sobre receita"
    EnsureCfgValue "HorasUteisMesPadrao", "176", "Horas úteis padrão por mês"
    EnsureCfgValue "MarkupPadraoServ", Format$(0.25, "0.00"), "Markup padrão para serviços"
    EnsureCfgValue "ToleranciaPrecoProduto", Format$(0.05, "0.00"), "Tolerância percentual para produtos"
    EnsureCfgValue "CentroCusto_Default", "GERAL", "Centro de custo padrão"
    EnsureCfgValue "PDF_Path", DefaultFolder(), "Diretório padrão para PDFs"
    EnsureCfgValue "Backup_Path", DefaultFolder(), "Diretório padrão para backups"
    EnsureCfgValue "Export_Path", DefaultFolder(), "Diretório padrão para exportações"

    Exit Sub
EH:
    MsgBox "Erro ao garantir configurações avançadas: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub EnsureCfgValue(ByVal keyName As String, ByVal defaultValue As String, ByVal descricao As String)
    Dim currentValue As String

    currentValue = Cfg_Get(keyName, vbNullString)
    If LenB(Trim$(currentValue)) = 0 Then
        Cfg_Set keyName, defaultValue, descricao
    Else
        If LenB(descricao) > 0 Then
            Cfg_Set keyName, currentValue, descricao
        End If
    End If
End Sub

Public Sub Cfg_Set(ByVal keyName As String, ByVal value As String, Optional ByVal descricao As String = "")
    On Error GoTo EH

    Dim wsCfg As Worksheet
    Dim loCfg As ListObject
    Dim headers As Variant
    Dim findCell As Range
    Dim targetRow As ListRow

    headers = Array("Chave", "Valor", "Descricao")

    Set wsCfg = EnsureSheet("_CFG")
    Set loCfg = EnsureTable(wsCfg, "T_CFG", headers)
    If loCfg Is Nothing Then Exit Sub

    If loCfg.DataBodyRange Is Nothing Then
        Set targetRow = loCfg.ListRows.Add
    Else
        Set findCell = loCfg.ListColumns(1).DataBodyRange.Find(What:=keyName, LookIn:=xlValues, LookAt:=xlWhole)
        If findCell Is Nothing Then
            Set targetRow = loCfg.ListRows.Add
        Else
            Set targetRow = loCfg.ListRows(findCell.Row - loCfg.HeaderRowRange.Row)
        End If
    End If

    With targetRow.Range
        .Cells(1, 1).Value = keyName
        .Cells(1, 2).Value = value
        If LenB(descricao) > 0 Then
            .Cells(1, 3).Value = descricao
        End If
    End With

    Exit Sub
EH:
    MsgBox "Erro ao gravar configuração: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Public Function Cfg_GetNum(ByVal keyName As String, ByVal defaultValue As Double) As Double
    On Error GoTo EH

    Dim rawValue As String

    rawValue = Cfg_Get(keyName, CStr(defaultValue))
    rawValue = Replace(rawValue, ",", ".")

    If IsNumeric(rawValue) Then
        Cfg_GetNum = CDbl(rawValue)
    Else
        Cfg_GetNum = defaultValue
    End If

    Exit Function
EH:
    Cfg_GetNum = defaultValue
End Function
