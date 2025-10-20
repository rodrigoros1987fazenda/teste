Attribute VB_Name = "modDataDict"
Option Explicit

' =============================================================================
' Module: modDataDict
' Description: Geração e exportação do dicionário de dados do Mini-ERP.
' =============================================================================

Public Sub DataDict_Refresh()
    On Error GoTo EH

    Dim wsDict As Worksheet
    Dim loDict As ListObject
    Dim headers As Variant
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim col As ListColumn
    Dim newRow As ListRow
    Dim tipo As String

    headers = Array("Sheet", "Table", "Column", "TipoInferido", "Descricao")

    Set wsDict = EnsureSheet("_DATA_DICT", True)
    Set loDict = EnsureTable(wsDict, "T_DATA_DICT", headers)

    If loDict Is Nothing Then Exit Sub

    If Not loDict.DataBodyRange Is Nothing Then
        loDict.DataBodyRange.Delete
    End If

    Set wb = Excel.ThisWorkbook

    For Each ws In wb.Worksheets
        If Left$(ws.Name, 1) = "_" Then
            For Each lo In ws.ListObjects
                For Each col In lo.ListColumns
                    tipo = InferColumnType(lo, col.Index)

                    Set newRow = loDict.ListRows.Add
                    newRow.Range.Cells(1, 1).Value = ws.Name
                    newRow.Range.Cells(1, 2).Value = lo.Name
                    newRow.Range.Cells(1, 3).Value = col.Name
                    newRow.Range.Cells(1, 4).Value = tipo
                    newRow.Range.Cells(1, 5).Value = ""
                Next col
            Next lo
        End If
    Next ws

    wsDict.Columns.AutoFit

    Exit Sub
EH:
    MsgBox "Erro ao atualizar o Data Dictionary: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Public Sub DataDict_ExportPDF()
    On Error GoTo EH

    Dim wsDict As Worksheet
    Dim targetPath As String
    Dim fileName As String

    Cfg_Advanced_Ensure
    DataDict_Refresh

    Set wsDict = EnsureSheet("_DATA_DICT", True)

    targetPath = Cfg_Get("PDF_Path", DefaultFolder())
    targetPath = EnsureExportFolder(targetPath)

    If LenB(targetPath) = 0 Then Err.Raise vbObjectError + 801, "modDataDict", "Caminho de PDF inválido."

    fileName = CombinePath(targetPath, "DataDictionary_" & Format$(Now, "yyyymmdd_hhnnss") & ".pdf")

    wsDict.ExportAsFixedFormat Type:=xlTypePDF, Filename:=fileName, OpenAfterPublish:=False
    Log_Add "DATA_DICT", fileName, "EXPORT_PDF"

    MsgBox "Dicionário exportado em " & fileName, vbInformation, "RRConsultoria"

    Exit Sub
EH:
    MsgBox "Erro ao exportar Data Dictionary: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Function InferColumnType(ByVal lo As ListObject, ByVal colIndex As Long) As String
    On Error GoTo EH

    Dim rng As Range
    Dim cell As Range
    Dim value As Variant

    InferColumnType = "Text"

    If lo.DataBodyRange Is Nothing Then Exit Function

    Set rng = lo.ListColumns(colIndex).DataBodyRange

    For Each cell In rng
        value = cell.Value
        If LenB(CStr(Nz(value, vbNullString))) > 0 Then
            If IsDate(value) Then
                InferColumnType = "Date"
            ElseIf IsNumeric(value) Then
                InferColumnType = "Number"
            Else
                InferColumnType = "Text"
            End If
            Exit Function
        End If
    Next cell

    Exit Function
EH:
    InferColumnType = "Text"
End Function

Private Function EnsureExportFolder(ByVal folderPath As String) As String
    On Error GoTo EH

    Dim fso As Object

    If LenB(folderPath) = 0 Then Exit Function

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(folderPath) Then
        fso.CreateFolder folderPath
    End If

    EnsureExportFolder = folderPath
    Exit Function
EH:
    EnsureExportFolder = ""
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
