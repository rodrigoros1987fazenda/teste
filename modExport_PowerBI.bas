Attribute VB_Name = "modExport_PowerBI"
Option Explicit

' =============================================================================
' Module: modExport_PowerBI
' Description: Preparação de camadas Dimensional/Fato para consumo pelo Power BI.
' =============================================================================

Public Sub PBI_BuildSheets(Optional ByVal dtIni As Variant, Optional ByVal dtFim As Variant)
    On Error GoTo EH

    Dim startDate As Date
    Dim endDate As Date

    DetermineDateRange startDate, endDate, dtIni, dtFim

    BuildDimClientes
    BuildDimProdutos
    BuildDimDatas startDate, endDate
    BuildFactOS
    BuildFactEstoque
    BuildFactFinanceiro

    MsgBox "Planilhas PBI atualizadas.", vbInformation, "RRConsultoria"

    Exit Sub
EH:
    MsgBox "Erro ao preparar dados para o Power BI: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Public Sub PBI_ExportCSVs()
    On Error GoTo EH

    Dim targetFolder As String
    Dim exports As Variant
    Dim idx As Long
    Dim info As Variant
    Dim lo As ListObject

    Cfg_Advanced_Ensure
    PBI_BuildSheets

    targetFolder = Cfg_Get("Export_Path", DefaultFolder())
    targetFolder = EnsureFolder(CombinePath(targetFolder, "PBI"))
    If LenB(targetFolder) = 0 Then Err.Raise vbObjectError + 1001, "modExport_PowerBI", "Diretório inválido para exportação PBI."

    exports = Array( _
        Array("PBI_DimClientes", "PBI_DimClientes"), _
        Array("PBI_DimProdutos", "PBI_DimProdutos"), _
        Array("PBI_DimDatas", "PBI_DimDatas"), _
        Array("PBI_F_OS", "PBI_F_OS"), _
        Array("PBI_F_EstoqueMov", "PBI_F_EstoqueMov"), _
        Array("PBI_F_Fin", "PBI_F_Fin") _
    )

    For idx = LBound(exports) To UBound(exports)
        info = exports(idx)
        Set lo = Repo_GetTable(CStr(info(0)), CStr(info(1)))
        If Not lo Is Nothing Then
            Export_Table lo, CombinePath(targetFolder, info(0) & ".csv")
        End If
    Next idx

    Log_Add "PBI", targetFolder, "PBI_EXPORT"
    MsgBox "Arquivos para Power BI exportados em " & targetFolder, vbInformation, "RRConsultoria"

    Exit Sub
EH:
    MsgBox "Erro ao exportar dados para o Power BI: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub BuildDimClientes()
    On Error GoTo EH

    Dim loSrc As ListObject
    Dim loDst As ListObject
    Dim headers As Variant
    Dim lr As ListRow
    Dim newRow As ListRow

    headers = Array("ID_Cliente", "Razao", "Cidade", "UF", "CNAE")

    Set loSrc = Repo_GetTable("_D_Cliente", "T_Clientes")
    Set loDst = EnsurePBITable("PBI_DimClientes", "PBI_DimClientes", headers)

    ClearTable loDst

    If loSrc Is Nothing Then Exit Sub
    If loSrc.DataBodyRange Is Nothing Then Exit Sub

    For Each lr In loSrc.ListRows
        Set newRow = loDst.ListRows.Add
        newRow.Range.Cells(1, 1).Value = Repo_GetValue(lr, "ID_Cliente")
        newRow.Range.Cells(1, 2).Value = Repo_GetValue(lr, "Razao")
        newRow.Range.Cells(1, 3).Value = Repo_GetValue(lr, "Cidade")
        newRow.Range.Cells(1, 4).Value = Repo_GetValue(lr, "UF")
        newRow.Range.Cells(1, 5).Value = Repo_GetValue(lr, "CNAE")
    Next lr

    Exit Sub
EH:
    MsgBox "Erro ao gerar DimClientes: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub BuildDimProdutos()
    On Error GoTo EH

    Dim loSrc As ListObject
    Dim loDst As ListObject
    Dim headers As Variant
    Dim lr As ListRow
    Dim newRow As ListRow

    headers = Array("ID_ProdServ", "Descricao", "Tipo", "UM")

    Set loSrc = Repo_GetTable("_D_Produto", "T_Produto")
    Set loDst = EnsurePBITable("PBI_DimProdutos", "PBI_DimProdutos", headers)

    ClearTable loDst

    If loSrc Is Nothing Then Exit Sub
    If loSrc.DataBodyRange Is Nothing Then Exit Sub

    For Each lr In loSrc.ListRows
        Set newRow = loDst.ListRows.Add
        newRow.Range.Cells(1, 1).Value = Repo_GetValue(lr, "ID_ProdServ")
        newRow.Range.Cells(1, 2).Value = Repo_GetValue(lr, "Descricao")
        newRow.Range.Cells(1, 3).Value = Repo_GetValue(lr, "Tipo")
        newRow.Range.Cells(1, 4).Value = Repo_GetValue(lr, "UM")
    Next lr

    Exit Sub
EH:
    MsgBox "Erro ao gerar DimProdutos: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub BuildDimDatas(ByVal startDate As Date, ByVal endDate As Date)
    On Error GoTo EH

    Dim loDst As ListObject
    Dim headers As Variant
    Dim curDate As Date
    Dim newRow As ListRow

    headers = Array("Data", "Ano", "Mes", "Dia", "Semana", "NomeMes")

    Set loDst = EnsurePBITable("PBI_DimDatas", "PBI_DimDatas", headers)
    ClearTable loDst

    If endDate < startDate Then Exit Sub

    curDate = startDate
    Do While curDate <= endDate
        Set newRow = loDst.ListRows.Add
        newRow.Range.Cells(1, 1).Value = curDate
        newRow.Range.Cells(1, 2).Value = Year(curDate)
        newRow.Range.Cells(1, 3).Value = Month(curDate)
        newRow.Range.Cells(1, 4).Value = Day(curDate)
        newRow.Range.Cells(1, 5).Value = WorksheetFunction.WeekNum(curDate, 2)
        newRow.Range.Cells(1, 6).Value = Format$(curDate, "mmmm")
        curDate = curDate + 1
    Loop

    Exit Sub
EH:
    MsgBox "Erro ao gerar DimDatas: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub BuildFactOS()
    On Error GoTo EH

    Dim loSrc As ListObject
    Dim loDst As ListObject
    Dim headers As Variant
    Dim lr As ListRow
    Dim newRow As ListRow

    headers = Array("ID_OS", "Cliente", "Modo", "Status", "Prazo", "Abertura", "Fechamento")

    Set loSrc = Repo_GetTable("_OS_HDR", "T_OS_HDR")
    Set loDst = EnsurePBITable("PBI_F_OS", "PBI_F_OS", headers)

    ClearTable loDst

    If loSrc Is Nothing Then Exit Sub
    If loSrc.DataBodyRange Is Nothing Then Exit Sub

    For Each lr In loSrc.ListRows
        Set newRow = loDst.ListRows.Add
        newRow.Range.Cells(1, 1).Value = Repo_GetValue(lr, "ID_OS")
        newRow.Range.Cells(1, 2).Value = Repo_GetValue(lr, "ID_Cliente")
        newRow.Range.Cells(1, 3).Value = Repo_GetValue(lr, "ModoOperacao")
        newRow.Range.Cells(1, 4).Value = Repo_GetValue(lr, "Status")
        newRow.Range.Cells(1, 5).Value = Repo_GetValue(lr, "Prazo")
        newRow.Range.Cells(1, 6).Value = Repo_GetValue(lr, "DataAbertura")
        newRow.Range.Cells(1, 7).Value = SafeRepoValue(lr, "DataFechamento")
    Next lr

    Exit Sub
EH:
    MsgBox "Erro ao gerar F_OS: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub BuildFactEstoque()
    On Error GoTo EH

    Dim loSrc As ListObject
    Dim loDst As ListObject
    Dim headers As Variant
    Dim lr As ListRow
    Dim newRow As ListRow

    headers = Array("Data", "TipoMov", "ID_Item", "Qtde", "CustoUnit")

    Set loSrc = Repo_GetTable("_ESTOQUE", "T_EstoqueMov")
    Set loDst = EnsurePBITable("PBI_F_EstoqueMov", "PBI_F_EstoqueMov", headers)

    ClearTable loDst

    If loSrc Is Nothing Then Exit Sub
    If loSrc.DataBodyRange Is Nothing Then Exit Sub

    For Each lr In loSrc.ListRows
        Set newRow = loDst.ListRows.Add
        newRow.Range.Cells(1, 1).Value = Repo_GetValue(lr, "Data")
        newRow.Range.Cells(1, 2).Value = Repo_GetValue(lr, "TipoMov")
        newRow.Range.Cells(1, 3).Value = Repo_GetValue(lr, "ID_Item")
        newRow.Range.Cells(1, 4).Value = Repo_GetValue(lr, "Qtde")
        newRow.Range.Cells(1, 5).Value = Repo_GetValue(lr, "CustoUnit")
    Next lr

    Exit Sub
EH:
    MsgBox "Erro ao gerar F_EstoqueMov: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub BuildFactFinanceiro()
    On Error GoTo EH

    Dim loDst As ListObject
    Dim headers As Variant

    headers = Array("Data", "Tipo", "Valor", "DocRef")
    Set loDst = EnsurePBITable("PBI_F_Fin", "PBI_F_Fin", headers)
    ClearTable loDst

    AppendFinanciais loDst, Repo_GetTable("_FIN_RECEBER", "T_RECEBER"), "RECEBER"
    AppendFinanciais loDst, Repo_GetTable("_FIN_PAGAR", "T_PAGAR"), "PAGAR"

    Exit Sub
EH:
    MsgBox "Erro ao gerar F_Fin: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub AppendFinanciais(ByVal loDst As ListObject, ByVal loSrc As ListObject, ByVal tipo As String)
    On Error GoTo EH

    Dim lr As ListRow
    Dim newRow As ListRow

    If loSrc Is Nothing Then Exit Sub
    If loSrc.DataBodyRange Is Nothing Then Exit Sub

    For Each lr In loSrc.ListRows
        Set newRow = loDst.ListRows.Add
        newRow.Range.Cells(1, 1).Value = Repo_GetValue(lr, "Emissao")
        newRow.Range.Cells(1, 2).Value = tipo
        newRow.Range.Cells(1, 3).Value = Repo_GetValue(lr, "Valor")
        newRow.Range.Cells(1, 4).Value = SafeDocRef(lr)
    Next lr

    Exit Sub
EH:
    MsgBox "Erro ao complementar F_Fin: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub DetermineDateRange(ByRef startDate As Date, ByRef endDate As Date, ByVal dtIni As Variant, ByVal dtFim As Variant)
    On Error GoTo EH

    If IsDate(dtIni) Then
        startDate = CDate(dtIni)
    Else
        startDate = DateSerial(Year(Date), 1, 1)
    End If

    If IsDate(dtFim) Then
        endDate = CDate(dtFim)
    Else
        endDate = Date
    End If

    If endDate < startDate Then endDate = startDate

    Exit Sub
EH:
    startDate = DateSerial(Year(Date), 1, 1)
    endDate = Date
End Sub

Private Function EnsurePBITable(ByVal sheetName As String, ByVal tableName As String, ByVal headers As Variant) As ListObject
    On Error GoTo EH

    Dim ws As Worksheet

    Set ws = EnsureSheet(sheetName, True)
    Set EnsurePBITable = EnsureTable(ws, tableName, headers)

    Exit Function
EH:
    MsgBox "Erro ao garantir tabela PBI " & tableName & ": " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Private Sub ClearTable(ByVal lo As ListObject)
    On Error GoTo EH

    If lo Is Nothing Then Exit Sub
    If Not lo.DataBodyRange Is Nothing Then
        lo.DataBodyRange.Delete
    End If

    Exit Sub
EH:
    MsgBox "Erro ao limpar tabela: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Function SafeRepoValue(ByVal lr As ListRow, ByVal columnName As String) As Variant
    On Error GoTo EH

    SafeRepoValue = Repo_GetValue(lr, columnName)
    Exit Function
EH:
    SafeRepoValue = ""
End Function

Private Function SafeDocRef(ByVal lr As ListRow) As Variant
    On Error GoTo EH

    Dim candidate As Variant

    candidate = Repo_GetValue(lr, "DocRef")
    If LenB(CStr(Nz(candidate, vbNullString))) = 0 Then
        candidate = Repo_GetValue(lr, "ID_Rec")
        If LenB(CStr(Nz(candidate, vbNullString))) = 0 Then
            candidate = Repo_GetValue(lr, "ID_Pag")
        End If
    End If

    SafeDocRef = candidate
    Exit Function
EH:
    SafeDocRef = ""
End Function

Private Function CombinePath(ByVal basePath As String, ByVal fileName As String) As String
    If LenB(basePath) = 0 Then
        CombinePath = fileName
    ElseIf Right$(basePath, 1) = Application.PathSeparator Then
        CombinePath = basePath & fileName
    Else
        CombinePath = basePath & Application.PathSeparator & fileName
    End If
End Function

Private Function EnsureFolder(ByVal folderPath As String) As String
    On Error GoTo EH

    Dim fso As Object

    If LenB(folderPath) = 0 Then Exit Function

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(folderPath) Then
        fso.CreateFolder folderPath
    End If

    EnsureFolder = folderPath
    Exit Function
EH:
    EnsureFolder = ""
End Function
