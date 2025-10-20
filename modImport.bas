Attribute VB_Name = "modImport"
Option Explicit

' =============================================================================
' Module: modImport
' Description: Importação de dados a partir de arquivos CSV padronizados.
' =============================================================================

Public Function Import_TableFromCSV(ByVal targetSheet As String, ByVal targetTable As String, ByVal csvPath As String, Optional ByVal clearBefore As Boolean = True) As Long
    On Error GoTo EH

    Dim fso As Object
    Dim wbCsv As Workbook
    Dim wsCsv As Worksheet
    Dim srcData As Variant
    Dim loTarget As ListObject
    Dim headers As Object
    Dim rowIndex As Long
    Dim colIndex As Long
    Dim dataRow As ListRow
    Dim targetCol As ListColumn
    Dim valueToAssign As Variant
    Dim totalRows As Long

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(csvPath) Then Err.Raise vbObjectError + 951, "modImport", "Arquivo CSV não encontrado: " & csvPath

    Set loTarget = Repo_GetTable(targetSheet, targetTable)
    If loTarget Is Nothing Then Err.Raise vbObjectError + 952, "modImport", "Tabela alvo não encontrada: " & targetSheet & "!" & targetTable

    If clearBefore Then
        If Not loTarget.DataBodyRange Is Nothing Then
            loTarget.DataBodyRange.Delete
        End If
    End If

    Application.Workbooks.OpenText Filename:=csvPath, DataType:=xlDelimited, Semicolon:=True, Comma:=True, ConsecutiveDelimiter:=False, Local:=True
    Set wbCsv = Application.Workbooks(Application.Workbooks.Count)
    Set wsCsv = wbCsv.Worksheets(1)

    srcData = wsCsv.UsedRange.Value

    Set headers = CreateObject("Scripting.Dictionary")
    headers.CompareMode = vbTextCompare

    For colIndex = 1 To UBound(srcData, 2)
        If LenB(CStr(Nz(srcData(1, colIndex), vbNullString))) > 0 Then
            If Not headers.Exists(CStr(srcData(1, colIndex))) Then
                headers.Add CStr(srcData(1, colIndex)), colIndex
            End If
        End If
    Next colIndex

    totalRows = UBound(srcData, 1)

    If totalRows > 1 Then
        For rowIndex = 2 To totalRows
            Set dataRow = loTarget.ListRows.Add
            For Each targetCol In loTarget.ListColumns
                valueToAssign = ""
                If headers.Exists(targetCol.Name) Then
                    valueToAssign = srcData(rowIndex, headers(targetCol.Name))
                End If
                dataRow.Range.Cells(1, targetCol.Index).Value = valueToAssign
            Next targetCol
            Import_TableFromCSV = Import_TableFromCSV + 1
        Next rowIndex
    End If

    wbCsv.Close SaveChanges:=False

    Log_Add "IMPORT", targetSheet & "!" & targetTable, "IMPORT_TABLE"

    Exit Function
EH:
    On Error Resume Next
    If Not wbCsv Is Nothing Then wbCsv.Close SaveChanges:=False
    Log_Add "IMPORT", targetSheet & "!" & targetTable, "IMPORT_ERROR"
    MsgBox "Erro ao importar " & targetSheet & "!" & targetTable & ": " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Import_AllFromFolder(ByVal folderPath As String) As Long
    On Error GoTo EH

    Dim fso As Object
    Dim fileName As String
    Dim baseName As String
    Dim sepPos As Long
    Dim sheetName As String
    Dim tableName As String
    Dim rowsImported As Long
    Dim summary As String

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(folderPath) Then Err.Raise vbObjectError + 961, "modImport", "Pasta inválida: " & folderPath

    fileName = Dir$(CombinePath(folderPath, "*.csv"))

    Do While LenB(fileName) > 0
        baseName = Left$(fileName, Len(fileName) - 4)
        sepPos = InStrRev(baseName, "_")
        If sepPos > 0 Then
            sheetName = Left$(baseName, sepPos - 1)
            tableName = Mid$(baseName, sepPos + 1)
            rowsImported = Import_TableFromCSV(sheetName, tableName, CombinePath(folderPath, fileName), True)
            summary = summary & sheetName & "!" & tableName & ": " & rowsImported & " linha(s)." & vbCrLf
            Import_AllFromFolder = Import_AllFromFolder + rowsImported
        Else
            Log_Add "IMPORT", baseName, "IMPORT_SKIP_NAMING"
        End If
        fileName = Dir$
    Loop

    If LenB(summary) = 0 Then summary = "Nenhum arquivo CSV encontrado."

    MsgBox "Importação concluída:" & vbCrLf & summary, vbInformation, "RRConsultoria"
    Log_Add "IMPORT", folderPath, "IMPORT_FOLDER"

    Exit Function
EH:
    MsgBox "Erro ao importar pasta: " & Err.Description, vbExclamation, "RRConsultoria"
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
