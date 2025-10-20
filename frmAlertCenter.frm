VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmAlertCenter
   Caption         =   "frmAlertCenter"
   ClientHeight    =   4600
   ClientLeft      =   45
   ClientTop       =   360
   ClientWidth     =   6400
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmAlertCenter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MARGIN As Long = 12
Private Const CTRL_HEIGHT As Long = 20
Private Const LABEL_HEIGHT As Long = 14

Private mpAlerts As MSForms.MultiPage
Private lstEstoque As MSForms.ListBox
Private lstReceber As MSForms.ListBox
Private lstPagar As MSForms.ListBox
Private txtDiasReceber As MSForms.TextBox
Private txtDiasPagar As MSForms.TextBox
Private WithEvents btnAtualizar As MSForms.CommandButton
Private WithEvents btnExportCsv As MSForms.CommandButton
Private WithEvents btnExportPdf As MSForms.CommandButton
Private WithEvents btnFechar As MSForms.CommandButton

Private Sub UserForm_Initialize()
    On Error GoTo EH

    Me.Caption = "Central de Alertas"

    Set mpAlerts = Me.Controls.Add("Forms.MultiPage.1", "mpAlerts")
    With mpAlerts
        .Left = MARGIN
        .Top = MARGIN
        .Width = Me.InsideWidth - (2 * MARGIN)
        .Height = Me.InsideHeight - (CTRL_HEIGHT + 3 * MARGIN)
    End With

    BuildEstoquePage mpAlerts.Pages.Add
    BuildReceberPage mpAlerts.Pages.Add
    BuildPagarPage mpAlerts.Pages.Add

    Set btnAtualizar = AddButton("btnAtualizar", "Atualizar", MARGIN, mpAlerts.Top + mpAlerts.Height + MARGIN)
    Set btnExportCsv = AddButton("btnExportCsv", "Exportar CSV", btnAtualizar.Left + 110, btnAtualizar.Top)
    Set btnExportPdf = AddButton("btnExportPdf", "Exportar PDF", btnExportCsv.Left + 110, btnAtualizar.Top)
    Set btnFechar = AddButton("btnFechar", "Fechar", btnExportPdf.Left + 110, btnAtualizar.Top)

    LoadAlerts
    Exit Sub
EH:
    MsgBox "Erro ao abrir alertas: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub BuildEstoquePage(ByVal pg As MSForms.Page)
    pg.Caption = "Estoque"

    lstEstoque = pg.Controls.Add("Forms.ListBox.1", "lstEstoque")
    With lstEstoque
        .Left = MARGIN
        .Top = MARGIN
        .Width = pg.InsideWidth - (2 * MARGIN)
        .Height = pg.InsideHeight - (2 * MARGIN)
        .ColumnCount = 4
        .ColumnWidths = "80 pt;180 pt;70 pt;70 pt"
    End With
End Sub

Private Sub BuildReceberPage(ByVal pg As MSForms.Page)
    Dim y As Single

    pg.Caption = "Receber"

    y = MARGIN
    AddLabelToPage pg, "lblReceber", "Dias para alerta", MARGIN, y
    y = y + LABEL_HEIGHT
    Set txtDiasReceber = AddTextboxToPage(pg, "txtDiasReceber", MARGIN, y, 40)
    txtDiasReceber.Text = "7"
    y = y + CTRL_HEIGHT + MARGIN

    Set lstReceber = pg.Controls.Add("Forms.ListBox.1", "lstReceber")
    With lstReceber
        .Left = MARGIN
        .Top = y
        .Width = pg.InsideWidth - (2 * MARGIN)
        .Height = pg.InsideHeight - y - MARGIN
        .ColumnCount = 5
        .ColumnWidths = "70 pt;160 pt;80 pt;80 pt;70 pt"
    End With
End Sub

Private Sub BuildPagarPage(ByVal pg As MSForms.Page)
    Dim y As Single

    pg.Caption = "Pagar"

    y = MARGIN
    AddLabelToPage pg, "lblPagar", "Dias para alerta", MARGIN, y
    y = y + LABEL_HEIGHT
    Set txtDiasPagar = AddTextboxToPage(pg, "txtDiasPagar", MARGIN, y, 40)
    txtDiasPagar.Text = "7"
    y = y + CTRL_HEIGHT + MARGIN

    Set lstPagar = pg.Controls.Add("Forms.ListBox.1", "lstPagar")
    With lstPagar
        .Left = MARGIN
        .Top = y
        .Width = pg.InsideWidth - (2 * MARGIN)
        .Height = pg.InsideHeight - y - MARGIN
        .ColumnCount = 5
        .ColumnWidths = "70 pt;160 pt;80 pt;80 pt;70 pt"
    End With
End Sub

Private Sub LoadAlerts()
    On Error GoTo EH

    Dim estoque As Collection
    Dim rece As Collection
    Dim pagar As Collection

    lstEstoque.Clear
    lstReceber.Clear
    lstPagar.Clear

    Set estoque = Alerts_EstoqueBaixo()
    AddEstoqueToList estoque

    Set rece = Alerts_ReceberVencendo(CLng(Val(txtDiasReceber.Text)))
    AddReceberToList rece

    Set pagar = Alerts_PagarVencendo(CLng(Val(txtDiasPagar.Text)))
    AddPagarToList pagar

    Exit Sub
EH:
    MsgBox "Erro ao carregar alertas: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub AddEstoqueToList(ByVal items As Collection)
    Dim entry As Variant
    Dim idx As Long

    For Each entry In items
        lstEstoque.AddItem entry("ID")
        idx = lstEstoque.ListCount - 1
        lstEstoque.List(idx, 1) = entry("Descricao")
        lstEstoque.List(idx, 2) = FormatNumber(entry("EstoqueAtual"), 2)
        lstEstoque.List(idx, 3) = FormatNumber(entry("EstoqueMin"), 2)
    Next entry
End Sub

Private Sub AddReceberToList(ByVal items As Collection)
    Dim entry As Variant
    Dim idx As Long

    For Each entry In items
        lstReceber.AddItem entry("ID")
        idx = lstReceber.ListCount - 1
        lstReceber.List(idx, 1) = entry("Cliente")
        lstReceber.List(idx, 2) = Format$(entry("Vencimento"), "dd/mm/yyyy")
        lstReceber.List(idx, 3) = FormatNumber(entry("Valor"), 2)
        lstReceber.List(idx, 4) = entry("Status")
    Next entry
End Sub

Private Sub AddPagarToList(ByVal items As Collection)
    Dim entry As Variant
    Dim idx As Long

    For Each entry In items
        lstPagar.AddItem entry("ID")
        idx = lstPagar.ListCount - 1
        lstPagar.List(idx, 1) = entry("Fornecedor")
        lstPagar.List(idx, 2) = Format$(entry("Vencimento"), "dd/mm/yyyy")
        lstPagar.List(idx, 3) = FormatNumber(entry("Valor"), 2)
        lstPagar.List(idx, 4) = entry("Status")
    Next entry
End Sub

Private Sub btnAtualizar_Click()
    LoadAlerts
End Sub

Private Sub btnExportCsv_Click()
    On Error GoTo EH

    Dim folder As String
    Dim filePath As String
    Dim fnum As Integer
    Dim i As Long

    folder = EnsureFolder(Cfg_Get("Export_Path", DefaultFolder()))
    If LenB(folder) = 0 Then Err.Raise vbObjectError + 811, "frmAlertCenter", "Diretório de exportação inválido."

    filePath = folder & Application.PathSeparator & "AlertCenter_" & Format$(Now, "yyyymmdd_hhmm") & ".csv"

    fnum = FreeFile
    Open filePath For Output As #fnum
    Print #fnum, "Secao;Coluna1;Coluna2;Coluna3;Coluna4;Coluna5"

    For i = 0 To lstEstoque.ListCount - 1
        Print #fnum, "Estoque;" & CsvValue(lstEstoque.List(i, 0)) & ";" & CsvValue(lstEstoque.List(i, 1)) & ";" & CsvValue(lstEstoque.List(i, 2)) & ";" & CsvValue(lstEstoque.List(i, 3))
    Next i

    For i = 0 To lstReceber.ListCount - 1
        Print #fnum, "Receber;" & CsvValue(lstReceber.List(i, 0)) & ";" & CsvValue(lstReceber.List(i, 1)) & ";" & CsvValue(lstReceber.List(i, 2)) & ";" & CsvValue(lstReceber.List(i, 3)) & ";" & CsvValue(lstReceber.List(i, 4))
    Next i

    For i = 0 To lstPagar.ListCount - 1
        Print #fnum, "Pagar;" & CsvValue(lstPagar.List(i, 0)) & ";" & CsvValue(lstPagar.List(i, 1)) & ";" & CsvValue(lstPagar.List(i, 2)) & ";" & CsvValue(lstPagar.List(i, 3)) & ";" & CsvValue(lstPagar.List(i, 4))
    Next i

    Close #fnum

    MsgBox "CSV gerado em " & filePath, vbInformation, "RRConsultoria"
    Exit Sub
EH:
    On Error Resume Next
    Close #fnum
    MsgBox "Erro ao exportar CSV: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnExportPdf_Click()
    On Error GoTo EH

    Dim ws As Worksheet
    Dim currentRow As Long
    Dim i As Long
    Dim pdfPath As String
    Dim wasVisible As XlSheetVisibility

    Set ws = EnsureSheet("_PRN_ALERT")
    wasVisible = ws.Visible
    ws.Visible = xlSheetVisible
    ws.Cells.Clear

    currentRow = 1
    ws.Cells(currentRow, 1).Value = "Central de Alertas"
    ws.Cells(currentRow, 1).Font.Bold = True
    currentRow = currentRow + 2

    currentRow = WriteSection(ws, currentRow, "Estoque Baixo", lstEstoque, Array("ID", "Descrição", "Atual", "Mínimo"))
    currentRow = currentRow + 1
    currentRow = WriteSection(ws, currentRow, "Receber Vencendo", lstReceber, Array("ID", "Cliente", "Vencimento", "Valor", "Status"))
    currentRow = currentRow + 1
    currentRow = WriteSection(ws, currentRow, "Pagar Vencendo", lstPagar, Array("ID", "Fornecedor", "Vencimento", "Valor", "Status"))

    Dim basePath As String
    basePath = EnsureFolder(Cfg_Get("PDF_Path", DefaultFolder()))
    If LenB(basePath) = 0 Then Err.Raise vbObjectError + 812, "frmAlertCenter", "Caminho de PDF inválido."
    pdfPath = basePath & Application.PathSeparator & "AlertCenter_" & Format$(Now, "yyyymmdd_hhmm") & ".pdf"
    ws.Columns("A:F").AutoFit
    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=pdfPath, OpenAfterPublish:=False

    MsgBox "PDF gerado em " & pdfPath, vbInformation, "RRConsultoria"

    ws.Visible = wasVisible
    If wasVisible <> xlSheetVisible Then
        ws.Visible = xlSheetVeryHidden
    End If
    Exit Sub
EH:
    ws.Visible = wasVisible
    If wasVisible <> xlSheetVisible Then
        ws.Visible = xlSheetVeryHidden
    End If
    MsgBox "Erro ao exportar PDF: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Function WriteSection(ByVal ws As Worksheet, ByVal startRow As Long, ByVal title As String, ByVal listBox As MSForms.ListBox, ByVal headers As Variant) As Long
    Dim row As Long
    Dim col As Long
    Dim i As Long

    row = startRow
    ws.Cells(row, 1).Value = title
    ws.Cells(row, 1).Font.Bold = True
    row = row + 1

    For col = LBound(headers) To UBound(headers)
        ws.Cells(row, col + 1).Value = headers(col)
        ws.Cells(row, col + 1).Font.Bold = True
    Next col
    row = row + 1

    For i = 0 To listBox.ListCount - 1
        For col = 0 To listBox.ColumnCount - 1
            ws.Cells(row, col + 1).Value = listBox.List(i, col)
        Next col
        row = row + 1
    Next i

    With ws.Range(ws.Cells(startRow, 1), ws.Cells(row - 1, listBox.ColumnCount))
        .Borders.LineStyle = xlContinuous
    End With

    WriteSection = row
End Function

Private Sub btnFechar_Click()
    Unload Me
End Sub

Private Function AddButton(ByVal name As String, ByVal caption As String, ByVal leftPos As Single, ByVal topPos As Single) As MSForms.CommandButton
    Dim btn As MSForms.CommandButton
    Set btn = Me.Controls.Add("Forms.CommandButton.1", name)
    With btn
        .Caption = caption
        .Left = leftPos
        .Top = topPos
        .Width = 100
        .Height = 24
    End With
    Set AddButton = btn
End Function

Private Function AddTextboxToPage(ByVal pg As MSForms.Page, ByVal name As String, ByVal leftPos As Single, ByVal topPos As Single, ByVal widthVal As Single) As MSForms.TextBox
    Dim txt As MSForms.TextBox
    Set txt = pg.Controls.Add("Forms.TextBox.1", name)
    With txt
        .Left = leftPos
        .Top = topPos
        .Width = widthVal
        .Height = CTRL_HEIGHT
    End With
    Set AddTextboxToPage = txt
End Function

Private Function AddLabelToPage(ByVal pg As MSForms.Page, ByVal name As String, ByVal caption As String, ByVal leftPos As Single, ByVal topPos As Single) As MSForms.Label
    Dim lbl As MSForms.Label
    Set lbl = pg.Controls.Add("Forms.Label.1", name)
    With lbl
        .Caption = caption
        .Left = leftPos
        .Top = topPos
        .Width = pg.InsideWidth - (2 * MARGIN)
        .Height = LABEL_HEIGHT
    End With
    Set AddLabelToPage = lbl
End Function

Private Function EnsureFolder(ByVal pathName As String) As String
    On Error GoTo EH

    Dim fso As Object
    If LenB(pathName) = 0 Then Exit Function

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(pathName) Then
        fso.CreateFolder pathName
    End If
    EnsureFolder = pathName
    Exit Function
EH:
    EnsureFolder = ""
End Function

Private Function CsvValue(ByVal value As Variant) As String
    CsvValue = """" & Replace(CStr(Nz(value, "")), """", """"") & """"
End Function
