Attribute VB_Name = "modPrint_Fin"
Option Explicit

' ============================================================================
' Module: modPrint_Fin
' Description: Impressões financeiras em PDF.
' ============================================================================

Public Function Print_DRE_AsPDF(ByVal dtIni As Date, ByVal dtFim As Date) As String
    On Error GoTo EH

    Dim ws As Worksheet
    Dim info As Object
    Dim pathBase As String
    Dim filePath As String

    Set ws = EnsureSheet("_PRN_DRE", True)
    ws.Cells.Clear

    Set info = DRE_Calcular(dtIni, dtFim)

    ws.Range("A1").Value = "RRConsultoria - DRE"
    ws.Range("A1").Font.Bold = True
    ws.Range("A2").Value = "Período:" & " " & Format$(dtIni, "dd/mm/yyyy") & " a " & Format$(dtFim, "dd/mm/yyyy")

    ws.Range("A4").Value = "Receita Bruta"
    ws.Range("B4").Value = Nz(info("ReceitaBruta"), 0#)
    ws.Range("A5").Value = "Impostos (" & FormatPercent(CDbl(Nz(info("ImpostosPerc"), 0#)), 1) & ")"
    ws.Range("B5").Value = Nz(info("Impostos"), 0#)
    ws.Range("A6").Value = "Receita Líquida"
    ws.Range("B6").Value = Nz(info("ReceitaLiquida"), 0#)
    ws.Range("A7").Value = "CMV"
    ws.Range("B7").Value = Nz(info("CMV"), 0#)
    ws.Range("A8").Value = "Despesas Fixas"
    ws.Range("B8").Value = Nz(info("DespesasFixas"), 0#)
    ws.Range("A9").Value = "Lucro Operacional"
    ws.Range("B9").Value = Nz(info("LucroOperacional"), 0#)

    ws.Range("A4:B9").EntireColumn.AutoFit
    ws.Range("A4:B9").Borders.LineStyle = xlContinuous

    pathBase = Nz(Cfg_Get("PDF_Path", DefaultFolder$), DefaultFolder$)
    If Right$(pathBase, 1) <> "\" Then pathBase = pathBase & "\"
    filePath = pathBase & "DRE_" & Format$(dtIni, "yyyymmdd") & "_" & Format$(dtFim, "yyyymmdd") & ".pdf"

    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=filePath, Quality:=xlQualityStandard, IncludeDocProperties:=True, IgnorePrintAreas:=False

    Print_DRE_AsPDF = filePath

    Exit Function
EH:
    MsgBox "Não foi possível gerar o PDF da DRE: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Print_Fluxo_AsPDF(ByVal dtIni As Date, ByVal dtFim As Date) As String
    On Error GoTo EH

    Dim ws As Worksheet
    Dim lo As ListObject
    Dim pathBase As String
    Dim filePath As String

    Set lo = Fluxo_TabelaDestino()
    Fluxo_PreencherTabela dtIni, dtFim

    Set ws = lo.Parent

    pathBase = Nz(Cfg_Get("PDF_Path", DefaultFolder$), DefaultFolder$)
    If Right$(pathBase, 1) <> "\" Then pathBase = pathBase & "\"
    filePath = pathBase & "FluxoCaixa_" & Format$(dtIni, "yyyymmdd") & "_" & Format$(dtFim, "yyyymmdd") & ".pdf"

    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=filePath, Quality:=xlQualityStandard, IncludeDocProperties:=True, IgnorePrintAreas:=False

    Print_Fluxo_AsPDF = filePath

    Exit Function
EH:
    MsgBox "Não foi possível gerar o PDF do fluxo de caixa: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Print_Balanco_AsPDF(ByVal dataRef As Date) As String
    On Error GoTo EH

    Dim ws As Worksheet
    Dim info As Object
    Dim pathBase As String
    Dim filePath As String

    Set ws = EnsureSheet("_PRN_BALANCO", True)
    ws.Cells.Clear

    Set info = Balanco_Simplificado(dataRef)

    ws.Range("A1").Value = "RRConsultoria - Balanço Simplificado"
    ws.Range("A1").Font.Bold = True
    ws.Range("A2").Value = "Referência:" & " " & Format$(dataRef, "dd/mm/yyyy")

    ws.Range("A4").Value = "Ativos"
    ws.Range("A5").Value = "Caixa"
    ws.Range("B5").Value = Nz(info("Caixa"), 0#)
    ws.Range("A6").Value = "Estoque (estimado)"
    ws.Range("B6").Value = Nz(info("Estoque"), 0#)
    ws.Range("A7").Value = "Total Ativos"
    ws.Range("B7").Value = Nz(info("Ativos"), 0#)

    ws.Range("A9").Value = "Passivos"
    ws.Range("A10").Value = "A Pagar em Aberto"
    ws.Range("B10").Value = Nz(info("APagarAberto"), 0#)
    ws.Range("A11").Value = "A Receber em Aberto"
    ws.Range("B11").Value = Nz(info("AReceberAberto"), 0#)
    ws.Range("A12").Value = "Total Passivos"
    ws.Range("B12").Value = Nz(info("Passivos"), 0#)

    ws.Range("A14").Value = "Patrimônio Líquido"
    ws.Range("B14").Value = Nz(info("PatrimonioLiquido"), 0#)

    ws.Range("A4:B14").Borders.LineStyle = xlContinuous
    ws.Columns("A:B").AutoFit

    pathBase = Nz(Cfg_Get("PDF_Path", DefaultFolder$), DefaultFolder$)
    If Right$(pathBase, 1) <> "\" Then pathBase = pathBase & "\"
    filePath = pathBase & "Balanco_" & Format$(dataRef, "yyyymmdd") & ".pdf"

    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=filePath, Quality:=xlQualityStandard, IncludeDocProperties:=True, IgnorePrintAreas:=False

    Print_Balanco_AsPDF = filePath

    Exit Function
EH:
    MsgBox "Não foi possível gerar o PDF do balanço: " & Err.Description, vbExclamation, "RRConsultoria"
End Function
