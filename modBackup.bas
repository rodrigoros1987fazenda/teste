Attribute VB_Name = "modBackup"
Option Explicit

' =============================================================================
' Module: modBackup
' Description: Rotinas de backup e exportação.
' =============================================================================

Public Sub Backup_SaveCopy()
    On Error GoTo EH

    Dim targetFolder As String
    Dim fileName As String

    Cfg_Advanced_Ensure

    targetFolder = Cfg_Get("Backup_Path", DefaultFolder())
    targetFolder = EnsureFolderExists(targetFolder)
    If LenB(targetFolder) = 0 Then Err.Raise vbObjectError + 701, "modBackup", "Diretório de backup inválido."

    fileName = "RRConsultoria_" & Format$(Now, "yyyymmdd_hhmm") & ".xlsb"

    Excel.ThisWorkbook.SaveCopyAs targetFolder & Application.PathSeparator & fileName
    Log_Add "BACKUP", fileName, "SAVE_COPY"

    MsgBox "Backup criado em: " & targetFolder & Application.PathSeparator & fileName, vbInformation, "RRConsultoria"
    Exit Sub
EH:
    MsgBox "Erro ao gerar backup: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Public Sub Backup_ExportAllCSVs()
    On Error GoTo EH

    Dim targetFolder As String
    Dim ws As Worksheet
    Dim lo As ListObject

    Cfg_Advanced_Ensure

    targetFolder = Cfg_Get("Export_Path", DefaultFolder())
    targetFolder = EnsureFolderExists(targetFolder)
    If LenB(targetFolder) = 0 Then Err.Raise vbObjectError + 702, "modBackup", "Diretório de exportação inválido."

    For Each ws In Excel.ThisWorkbook.Worksheets
        For Each lo In ws.ListObjects
            If Left$(lo.Name, 2) = "T_" Then
                ExportTableToCsv lo, CombinePath(targetFolder, ws.Name & "_" & lo.Name & ".csv")
            End If
        Next lo
    Next ws

    MsgBox "Exportação concluída em " & targetFolder, vbInformation, "RRConsultoria"
    Exit Sub
EH:
    MsgBox "Erro ao exportar CSVs: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Public Sub Backup_ScheduleDaily(ByVal hh As Integer, ByVal mm As Integer)
    On Error GoTo EH

    Dim runAt As Date

    runAt = TimeSerial(hh, mm, 0)
    If runAt <= Time Then
        runAt = runAt + 1
    End If

    Application.OnTime EarliestTime:=runAt, Procedure:="Backup_SaveCopy", Schedule:=True
    Log_Add "BACKUP", Format$(runAt, "yyyy-mm-dd hh:nn"), "SCHEDULE"

    MsgBox "Backup agendado para " & Format$(runAt, "dd/mm/yyyy hh:nn"), vbInformation, "RRConsultoria"
    Exit Sub
EH:
    MsgBox "Não foi possível agendar o backup: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Function EnsureFolderExists(ByVal folderPath As String) As String
    On Error GoTo EH

    Dim fso As Object

    If LenB(folderPath) = 0 Then Exit Function

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(folderPath) Then
        fso.CreateFolder folderPath
    End If

    EnsureFolderExists = folderPath
    Exit Function
EH:
    EnsureFolderExists = ""
End Function

Private Sub ExportTableToCsv(ByVal lo As ListObject, ByVal fullPath As String)
    On Error GoTo EH

    Dim fnum As Integer
    Dim headers() As String
    Dim dataRow() As String
    Dim lr As ListRow
    Dim col As ListColumn
    Dim i As Long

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
        Next lr
    End If

    Close #fnum
    Exit Sub
EH:
    On Error Resume Next
    Close #fnum
    Err.Raise Err.Number, Err.Source, Err.Description
End Sub

Private Function CsvEscape(ByVal value As Variant) As String
    Dim text As String

    text = CStr(Nz(value, ""))
    text = Replace(text, """", """"")
    CsvEscape = """" & text & """"
End Function

Private Function CombinePath(ByVal basePath As String, ByVal fileName As String) As String
    If Right$(basePath, 1) = Application.PathSeparator Then
        CombinePath = basePath & fileName
    Else
        CombinePath = basePath & Application.PathSeparator & fileName
    End If
End Function
