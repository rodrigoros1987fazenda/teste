Attribute VB_Name = "modExport"
Option Explicit

' =============================================================================
' Module: modExport
' Description: Exportação de tabelas do Mini-ERP em CSV.
' =============================================================================

Public Sub Export_AllCSVs(Optional ByVal exportPath As String = "")
    On Error GoTo EH

    Dim targetFolder As String
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim exportedCount As Long

    Cfg_Advanced_Ensure

    If LenB(exportPath) = 0 Then
        targetFolder = Cfg_Get("Export_Path", DefaultFolder())
    Else
        targetFolder = exportPath
    End If

    targetFolder = EnsureExportFolder(targetFolder)
    If LenB(targetFolder) = 0 Then Err.Raise vbObjectError + 901, "modExport", "Diretório de exportação inválido."

    For Each ws In Excel.ThisWorkbook.Worksheets
        For Each lo In ws.ListObjects
            exportedCount = exportedCount + Export_Table(lo, CombinePath(targetFolder, ws.Name & "_" & lo.Name & ".csv"))
        Next lo
    Next ws

    Log_Add "EXPORT", CStr(exportedCount), "EXPORT_ALL_CSV"
    MsgBox "Exportação concluída. Arquivos gerados em " & targetFolder, vbInformation, "RRConsultoria"

    Exit Sub
EH:
    MsgBox "Erro ao exportar CSVs: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Public Function Export_Table(ByVal lo As ListObject, ByVal fullPath As String) As Long
    On Error GoTo EH

    Dim fnum As Integer
    Dim headers() As String
    Dim dataRow() As String
    Dim lr As ListRow
    Dim i As Long

    If lo Is Nothing Then Exit Function

    fnum = FreeFile
    Open fullPath For Output As #fnum

    ReDim headers(1 To lo.ListColumns.Count)
    For i = 1 To lo.ListColumns.Count
        headers(i) = CsvEscape(lo.ListColumns(i).Name)
    Next i
    Print #fnum, Join(headers, ";")

    If Not lo.DataBodyRange Is Nothing Then
        For Each lr In lo.ListRows
            ReDim dataRow(1 To lo.ListColumns.Count)
            For i = 1 To lo.ListColumns.Count
                dataRow(i) = CsvEscape(Nz(lr.Range.Cells(1, i).Value, ""))
            Next i
            Print #fnum, Join(dataRow, ";")
            Export_Table = Export_Table + 1
        Next lr
    End If

    Close #fnum
    Exit Function
EH:
    On Error Resume Next
    Close #fnum
    Err.Raise Err.Number, Err.Source, Err.Description
End Function

Public Sub Export_Zip(Optional ByVal zipName As String = "")
    ' MVP: Espaço reservado para compactação dos CSVs em arquivo ZIP.
    ' Implementação futura pode usar Shell.Application para agrupar os arquivos exportados.
    Log_Add "EXPORT", Nz(zipName, ""), "EXPORT_ZIP_STUB"
End Sub

Private Function CsvEscape(ByVal value As Variant) As String
    Dim text As String

    text = CStr(Nz(value, ""))
    text = Replace(text, """", """"")
    CsvEscape = """" & text & """"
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
