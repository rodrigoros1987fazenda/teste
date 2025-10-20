Attribute VB_Name = "modPrint_Lean"
Option Explicit

' =============================================================================
' Module: modPrint_Lean
' Description: Impressão/Exportação dos relatórios Lean (OEE e Lead Time).
' =============================================================================

Public Function Print_Lean_OEE_AsPDF(ByVal dtIni As Date, ByVal dtFim As Date, Optional ByVal idMaq As String = "") As String
    On Error GoTo EH

    Dim ws As Worksheet
    Dim lo As ListObject
    Dim row As ListRow
    Dim linha As Long
    Dim pathDest As String
    Dim fileName As String
    Dim headerRange As Range
    Dim dataDate As Date
    Dim filtroMaq As String

    If dtIni = 0 Or dtFim = 0 Then Err.Raise vbObjectError + 1500, , "Informe o período para o relatório de OEE."
    If dtFim < dtIni Then Err.Raise vbObjectError + 1501, , "Data final não pode ser menor que a inicial."

    filtroMaq = Trim$(idMaq)

    Set ws = EnsureSheet("_PRN_LEAN_OEE", True)
    ws.Cells.Clear

    ws.Range("A1").Value = "RRConsultoria - Relatório OEE Diário"
    ws.Range("A2").Value = "Período: " & Format$(dtIni, "dd/mm/yyyy") & " a " & Format$(dtFim, "dd/mm/yyyy")
    ws.Range("A3").Value = IIf(Len(filtroMaq) = 0, "Máquina: Todas", "Máquina: " & filtroMaq)
    ws.Range("A1:A3").Font.Bold = True

    Set headerRange = ws.Range("A5:I5")
    headerRange.Value = Array("Data", "Máquina", "OEE", "Disponibilidade", "Performance", "Qualidade", "Takt (s)", "WIP", "Throughput")
    headerRange.Font.Bold = True

    linha = 6
    Set lo = Repo_GetTable("_LEAN_DASH", "T_KPI_DIA")
    If Not lo Is Nothing And Not lo.DataBodyRange Is Nothing Then
        For Each row In lo.ListRows
            dataDate = 0
            If Nz(Repo_GetValue(row, "Data"), "") <> "" Then dataDate = CDate(Repo_GetValue(row, "Data"))
            If dataDate >= dtIni And dataDate <= dtFim Then
                If Len(filtroMaq) = 0 Or StrComp(Repo_GetValue(row, "Maq"), filtroMaq, vbTextCompare) = 0 Then
                    ws.Cells(linha, 1).Value = dataDate
                    ws.Cells(linha, 2).Value = Repo_GetValue(row, "Maq")
                    ws.Cells(linha, 3).Value = FormatPercentSafe(Repo_GetValue(row, "OEE"))
                    ws.Cells(linha, 4).Value = FormatPercentSafe(Repo_GetValue(row, "Disponibilidade"))
                    ws.Cells(linha, 5).Value = FormatPercentSafe(Repo_GetValue(row, "Performance"))
                    ws.Cells(linha, 6).Value = FormatPercentSafe(Repo_GetValue(row, "Qualidade"))
                    ws.Cells(linha, 7).Value = Nz(Repo_GetValue(row, "Takt"), 0)
                    ws.Cells(linha, 8).Value = Nz(Repo_GetValue(row, "WIP"), 0)
                    ws.Cells(linha, 9).Value = Nz(Repo_GetValue(row, "Throughput"), 0)
                    linha = linha + 1
                End If
            End If
        Next row
    End If

    If linha = 6 Then
        ws.Cells(linha, 1).Value = "Sem dados no período selecionado."
        linha = linha + 1
    End If

    With ws.Range("A5:I" & linha - 1)
        .Borders.LineStyle = xlContinuous
        .EntireColumn.AutoFit
    End With
    If linha > 6 Then
        ws.Range("C6:F" & linha - 1).NumberFormat = "0.0%"
    End If

    pathDest = NormalizeFolder(Cfg_Get("PDF_Path", DefaultFolder$()))
    fileName = pathDest & "OEE_" & Format$(dtIni, "yyyymmdd") & "_" & Format$(dtFim, "yyyymmdd") & ".pdf"

    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=fileName, Quality:=xlQualityStandard, IncludeDocProperties:=True, IgnorePrintAreas:=False

    Print_Lean_OEE_AsPDF = fileName
    Exit Function
EH:
    MsgBox "Erro ao gerar PDF do OEE: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Print_Lean_LeadTime_OS(ByVal idOS As String) As String
    On Error GoTo EH

    Dim ws As Worksheet
    Dim hdr As Object
    Dim linha As Long
    Dim lead As Double
    Dim pathDest As String
    Dim fileName As String

    If Len(Trim$(idOS)) = 0 Then Err.Raise vbObjectError + 1510, , "Informe o ID da OS."

    Set hdr = OS_Get(idOS)
    If hdr Is Nothing Then Err.Raise vbObjectError + 1511, , "OS não encontrada."

    lead = Lean_LeadTime_OS(idOS)

    Set ws = EnsureSheet("_PRN_LEAN_LEAD", True)
    ws.Cells.Clear

    ws.Range("A1").Value = "RRConsultoria - Lead Time da OS"
    ws.Range("A2").Value = "OS: " & idOS
    ws.Range("A3").Value = "Cliente: " & Nz(hdr("ID_Cliente"), "")
    ws.Range("A1:A3").Font.Bold = True

    linha = 5
    ws.Cells(linha, 1).Value = "Data de Abertura"
    ws.Cells(linha, 2).Value = Nz(hdr("DataAbertura"), "")
    linha = linha + 1
    ws.Cells(linha, 1).Value = "Prazo"
    ws.Cells(linha, 2).Value = Nz(hdr("Prazo"), "")
    linha = linha + 1
    ws.Cells(linha, 1).Value = "Status Atual"
    ws.Cells(linha, 2).Value = Nz(hdr("Status"), "")
    linha = linha + 1
    ws.Cells(linha, 1).Value = "Data de Fechamento"
    ws.Cells(linha, 2).Value = Nz(hdr("DataFechamento"), "")
    linha = linha + 1
    ws.Cells(linha, 1).Value = "Lead Time (dias)"
    ws.Cells(linha, 2).Value = Format$(lead, "0.00")

    ws.Range("A5:A" & linha).Font.Bold = True
    ws.Range("A5:B" & linha).Borders.LineStyle = xlContinuous
    ws.Columns("A:B").EntireColumn.AutoFit

    pathDest = NormalizeFolder(Cfg_Get("PDF_Path", DefaultFolder$()))
    fileName = pathDest & "LeadTime_" & Replace(idOS, "-", "_") & ".pdf"

    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=fileName, Quality:=xlQualityStandard, IncludeDocProperties:=True, IgnorePrintAreas:=False

    Print_Lean_LeadTime_OS = fileName
    Exit Function
EH:
    MsgBox "Erro ao gerar PDF do Lead Time: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Private Function FormatPercentSafe(ByVal value As Variant) As Double
    If IsNumeric(value) Then
        FormatPercentSafe = CDbl(value)
    Else
        FormatPercentSafe = 0
    End If
End Function

Private Function NormalizeFolder(ByVal folderPath As String) As String
    Dim result As String
    result = Trim$(folderPath)
    If Len(result) = 0 Then result = DefaultFolder$()
    If Len(result) = 0 Then result = CurDir$
    If Len(result) > 0 Then
        If Right$(result, 1) <> Application.PathSeparator Then
            result = result & Application.PathSeparator
        End If
    End If
    NormalizeFolder = result
End Function
