VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmMigracao
   Caption         =   "frmMigracao"
   ClientHeight    =   4200
   ClientLeft      =   45
   ClientTop       =   360
   ClientWidth     =   6800
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmMigracao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MARGIN As Long = 12
Private Const CTRL_HEIGHT As Long = 22
Private Const LABEL_HEIGHT As Long = 14

Private mpTabs As MSForms.MultiPage

Private lblExportPath As MSForms.Label
Private txtExportPath As MSForms.TextBox
Private WithEvents btnExportCSV As MSForms.CommandButton
Private WithEvents btnExportPBI As MSForms.CommandButton

Private txtImportPath As MSForms.TextBox
Private WithEvents btnImportBrowse As MSForms.CommandButton
Private WithEvents btnImportRun As MSForms.CommandButton
Private lstImportLog As MSForms.ListBox

Private WithEvents btnDictRefresh As MSForms.CommandButton
Private WithEvents btnDictPDF As MSForms.CommandButton

Private WithEvents btnFechar As MSForms.CommandButton

Private Sub UserForm_Initialize()
    On Error GoTo EH

    Dim pg As MSForms.Page
    Dim y As Single

    Set mpTabs = Me.Controls.Add("Forms.MultiPage.1", "mpTabs")
    With mpTabs
        .Left = MARGIN
        .Top = MARGIN
        .Width = Me.InsideWidth - (2 * MARGIN)
        .Height = Me.InsideHeight - 60
    End With

    If mpTabs.Pages.Count = 0 Then mpTabs.Pages.Add
    If mpTabs.Pages.Count < 2 Then mpTabs.Pages.Add
    If mpTabs.Pages.Count < 3 Then mpTabs.Pages.Add

    ' Aba Exportar
    Set pg = mpTabs.Pages(0)
    pg.Caption = "Exportar"
    y = MARGIN

    Set lblExportPath = AddLabel(pg, "lblExportPath", "Pasta alvo", MARGIN, y)
    y = y + LABEL_HEIGHT
    Set txtExportPath = AddTextbox(pg, "txtExportPath", MARGIN, y, pg.InsideWidth - (2 * MARGIN))
    txtExportPath.Enabled = False
    y = y + CTRL_HEIGHT + MARGIN

    Set btnExportCSV = AddButton(pg, "btnExportCSV", "Exportar CSV (tabelas)", MARGIN, y)
    Set btnExportPBI = AddButton(pg, "btnExportPBI", "Exportar CSV Power BI", btnExportCSV.Left + 200, y)

    ' Aba Importar
    Set pg = mpTabs.Pages(1)
    pg.Caption = "Importar"
    y = MARGIN

    Call AddLabel(pg, "lblImport", "Pasta com CSVs", MARGIN, y)
    y = y + LABEL_HEIGHT
    Set txtImportPath = AddTextbox(pg, "txtImportPath", MARGIN, y, pg.InsideWidth - 150)
    txtImportPath.Enabled = False
    Set btnImportBrowse = AddButton(pg, "btnImportBrowse", "Selecionar...", txtImportPath.Left + txtImportPath.Width + 6, y - 2)
    y = y + CTRL_HEIGHT + MARGIN

    Set btnImportRun = AddButton(pg, "btnImportRun", "Importar Tudo", MARGIN, y)
    y = y + CTRL_HEIGHT + MARGIN

    Set lstImportLog = pg.Controls.Add("Forms.ListBox.1", "lstImportLog")
    With lstImportLog
        .Left = MARGIN
        .Top = y
        .Width = pg.InsideWidth - (2 * MARGIN)
        .Height = pg.InsideHeight - y - MARGIN
    End With

    ' Aba Dicionário
    If mpTabs.Pages.Count < 3 Then mpTabs.Pages.Add
    Set pg = mpTabs.Pages(2)
    pg.Caption = "Dicionário"
    y = MARGIN

    Set btnDictRefresh = AddButton(pg, "btnDictRefresh", "Atualizar Data Dictionary", MARGIN, y)
    y = y + CTRL_HEIGHT + MARGIN
    Set btnDictPDF = AddButton(pg, "btnDictPDF", "Exportar PDF", MARGIN, y)

    ' Botão Fechar
    Set btnFechar = Me.Controls.Add("Forms.CommandButton.1", "btnFechar")
    With btnFechar
        .Caption = "Fechar"
        .Width = 90
        .Height = 26
        .Left = Me.InsideWidth - .Width - MARGIN
        .Top = Me.InsideHeight - .Height - MARGIN
    End With

    txtExportPath.Text = GetExportFolder()
    txtImportPath.Text = txtExportPath.Text

    Exit Sub
EH:
    MsgBox "Erro ao iniciar Migração: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Function AddLabel(ByVal pg As MSForms.Page, ByVal name As String, ByVal caption As String, ByVal leftPos As Single, ByVal topPos As Single) As MSForms.Label
    Dim lbl As MSForms.Label
    Set lbl = pg.Controls.Add("Forms.Label.1", name)
    With lbl
        .Caption = caption
        .Left = leftPos
        .Top = topPos
        .Width = 220
        .Height = LABEL_HEIGHT
    End With
    Set AddLabel = lbl
End Function

Private Function AddTextbox(ByVal pg As MSForms.Page, ByVal name As String, ByVal leftPos As Single, ByVal topPos As Single, ByVal widthVal As Single) As MSForms.TextBox
    Dim txt As MSForms.TextBox
    Set txt = pg.Controls.Add("Forms.TextBox.1", name)
    With txt
        .Left = leftPos
        .Top = topPos
        .Width = widthVal
        .Height = CTRL_HEIGHT
    End With
    Set AddTextbox = txt
End Function

Private Function AddButton(ByVal pg As MSForms.Page, ByVal name As String, ByVal caption As String, ByVal leftPos As Single, ByVal topPos As Single) As MSForms.CommandButton
    Dim btn As MSForms.CommandButton
    Set btn = pg.Controls.Add("Forms.CommandButton.1", name)
    With btn
        .Caption = caption
        .Left = leftPos
        .Top = topPos
        .Width = 180
        .Height = CTRL_HEIGHT + 4
    End With
    Set AddButton = btn
End Function

Private Function GetExportFolder() As String
    On Error GoTo EH

    Cfg_Advanced_Ensure
    GetExportFolder = Cfg_Get("Export_Path", DefaultFolder())

    Exit Function
EH:
    GetExportFolder = DefaultFolder()
End Function

Private Sub btnExportCSV_Click()
    On Error GoTo EH

    Export_AllCSVs txtExportPath.Text
    AppendLog "Exportação geral concluída."

    Exit Sub
EH:
    MsgBox "Falha ao exportar CSVs: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnExportPBI_Click()
    On Error GoTo EH

    PBI_ExportCSVs
    AppendLog "Exportação Power BI concluída."

    Exit Sub
EH:
    MsgBox "Falha ao exportar PBI: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnImportBrowse_Click()
    On Error GoTo EH

    Dim fd As FileDialog

    Set fd = Application.FileDialog(msoFileDialogFolderPicker)
    If fd.Show = -1 Then
        txtImportPath.Text = fd.SelectedItems(1)
    End If

    Exit Sub
EH:
    MsgBox "Não foi possível selecionar a pasta: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnImportRun_Click()
    On Error GoTo EH

    Dim pathToUse As String
    pathToUse = Trim$(txtImportPath.Text)
    If LenB(pathToUse) = 0 Then
        MsgBox "Informe uma pasta contendo os CSVs.", vbInformation, "RRConsultoria"
        Exit Sub
    End If

    Import_AllFromFolder pathToUse
    AppendLog "Importação finalizada."

    Exit Sub
EH:
    MsgBox "Falha ao importar arquivos: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnDictRefresh_Click()
    On Error GoTo EH

    DataDict_Refresh
    AppendLog "Data Dictionary atualizado."

    Exit Sub
EH:
    MsgBox "Falha ao atualizar Data Dictionary: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnDictPDF_Click()
    On Error GoTo EH

    DataDict_ExportPDF
    AppendLog "Data Dictionary exportado."

    Exit Sub
EH:
    MsgBox "Falha ao exportar Data Dictionary: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnFechar_Click()
    Unload Me
End Sub

Private Sub AppendLog(ByVal message As String)
    On Error GoTo EH

    If lstImportLog Is Nothing Then Exit Sub
    lstImportLog.AddItem Format$(Now, "dd/mm hh:nn") & " - " & message

    Exit Sub
EH:
    ' ignora problemas de log
End Sub
