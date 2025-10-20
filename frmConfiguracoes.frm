VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmConfiguracoes
   Caption         =   "frmConfiguracoes"
   ClientHeight    =   4800
   ClientLeft      =   45
   ClientTop       =   360
   ClientWidth     =   6600
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmConfiguracoes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MARGIN As Long = 12
Private Const CTRL_HEIGHT As Long = 20
Private Const LABEL_HEIGHT As Long = 14

Private mpTabs As MSForms.MultiPage
Private WithEvents btnSalvar As MSForms.CommandButton
Private WithEvents btnFechar As MSForms.CommandButton
Private WithEvents btnBackupNow As MSForms.CommandButton
Private WithEvents btnAgendarBackup As MSForms.CommandButton
Private WithEvents btnUsuarios As MSForms.CommandButton
Private WithEvents btnAlertas As MSForms.CommandButton
Private WithEvents btnBrowsePdf As MSForms.CommandButton
Private WithEvents btnBrowseBackup As MSForms.CommandButton
Private WithEvents btnBrowseExport As MSForms.CommandButton
Private txtHoraBackup As MSForms.TextBox
Private txtMinBackup As MSForms.TextBox
Private txtModoOperacao As MSForms.ComboBox
Private txtEmpresaEndereco As MSForms.TextBox
Private txtPdfPath As MSForms.TextBox
Private txtBackupPath As MSForms.TextBox
Private txtExportPath As MSForms.TextBox
Private mCfgControls As Object

Private Sub UserForm_Initialize()
    On Error GoTo EH

    Cfg_Ensure
    Cfg_Advanced_Ensure
    Security_Ensure
    Audit_Ensure

    Set mCfgControls = CreateObject("Scripting.Dictionary")

    Me.Caption = "Configurações"

    Set mpTabs = Me.Controls.Add("Forms.MultiPage.1", "mpTabs")
    With mpTabs
        .Left = MARGIN
        .Top = MARGIN
        .Width = Me.InsideWidth - (2 * MARGIN)
        .Height = Me.InsideHeight - (CTRL_HEIGHT + 3 * MARGIN)
    End With

    BuildEmpresaPage mpTabs.Pages.Add
    BuildOperacaoPage mpTabs.Pages.Add
    BuildCaminhosPage mpTabs.Pages.Add
    BuildSegurancaPage mpTabs.Pages.Add
    BuildBackupPage mpTabs.Pages.Add

    Set btnSalvar = AddButton("btnSalvar", "Salvar", Me.InsideWidth - 2 * MARGIN - 180, mpTabs.Top + mpTabs.Height + MARGIN)
    Set btnFechar = AddButton("btnFechar", "Fechar", btnSalvar.Left + 90, btnSalvar.Top)

    LoadConfigValues

    Exit Sub
EH:
    MsgBox "Erro ao abrir configurações: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub BuildEmpresaPage(ByVal pg As MSForms.Page)
    Dim y As Single

    pg.Caption = "Empresa"
    y = MARGIN

    AddLabelToPage pg, "lblNome", "Nome fantasia", MARGIN, y
    y = y + LABEL_HEIGHT
    RegisterCfgControl "Empresa_Nome", AddTextboxToPage(pg, "txtEmpresaNome", MARGIN, y, 240)
    y = y + CTRL_HEIGHT + MARGIN

    AddLabelToPage pg, "lblCNPJ", "CNPJ", MARGIN, y
    y = y + LABEL_HEIGHT
    RegisterCfgControl "Empresa_CNPJ", AddTextboxToPage(pg, "txtEmpresaCNPJ", MARGIN, y, 160)
    y = y + CTRL_HEIGHT + MARGIN

    AddLabelToPage pg, "lblIE", "Inscrição Estadual", MARGIN, y
    y = y + LABEL_HEIGHT
    RegisterCfgControl "Empresa_IE", AddTextboxToPage(pg, "txtEmpresaIE", MARGIN, y, 160)
    y = y + CTRL_HEIGHT + MARGIN

    AddLabelToPage pg, "lblEndereco", "Endereço", MARGIN, y
    y = y + LABEL_HEIGHT
    Set txtEmpresaEndereco = AddTextboxToPage(pg, "txtEmpresaEndereco", MARGIN, y, pg.InsideWidth - (2 * MARGIN))
    With txtEmpresaEndereco
        .Height = 60
        .MultiLine = True
    End With
    RegisterCfgControl "Empresa_Endereco", txtEmpresaEndereco
End Sub

Private Sub BuildOperacaoPage(ByVal pg As MSForms.Page)
    Dim y As Single

    pg.Caption = "Operação"
    y = MARGIN

    AddLabelToPage pg, "lblMarkup", "Markup serviços (%)", MARGIN, y
    y = y + LABEL_HEIGHT
    RegisterCfgControl "MarkupPadraoServ", AddTextboxToPage(pg, "txtMarkup", MARGIN, y, 120)
    y = y + CTRL_HEIGHT + MARGIN

    AddLabelToPage pg, "lblTol", "Tolerância preço produto (%)", MARGIN, y
    y = y + LABEL_HEIGHT
    RegisterCfgControl "ToleranciaPrecoProduto", AddTextboxToPage(pg, "txtTol", MARGIN, y, 120)
    y = y + CTRL_HEIGHT + MARGIN

    AddLabelToPage pg, "lblHoras", "Horas úteis/mês", MARGIN, y
    y = y + LABEL_HEIGHT
    RegisterCfgControl "HorasUteisMesPadrao", AddTextboxToPage(pg, "txtHoras", MARGIN, y, 120)
    y = y + CTRL_HEIGHT + MARGIN

    AddLabelToPage pg, "lblModo", "Modo de operação padrão", MARGIN, y
    y = y + LABEL_HEIGHT
    Set txtModoOperacao = pg.Controls.Add("Forms.ComboBox.1", "cboModo")
    With txtModoOperacao
        .Left = MARGIN
        .Top = y
        .Width = 180
        .Height = CTRL_HEIGHT
        .Style = fmStyleDropDownList
        .AddItem "FERRAMENTARIA"
        .AddItem "SERRALHERIA"
    End With
    RegisterCfgControl "ModoOperacao", txtModoOperacao
End Sub

Private Sub BuildCaminhosPage(ByVal pg As MSForms.Page)
    Dim y As Single

    pg.Caption = "Caminhos"
    y = MARGIN

    AddLabelToPage pg, "lblPdf", "PDF Path", MARGIN, y
    y = y + LABEL_HEIGHT
    Set txtPdfPath = AddTextboxToPage(pg, "txtPdf", MARGIN, y, pg.InsideWidth - (3 * MARGIN) - 80)
    RegisterCfgControl "PDF_Path", txtPdfPath
    Set btnBrowsePdf = AddButtonToPage(pg, "btnBrowsePdf", "...", txtPdfPath.Left + txtPdfPath.Width + MARGIN, y)
    btnBrowsePdf.Width = 60
    y = y + CTRL_HEIGHT + MARGIN

    AddLabelToPage pg, "lblBackup", "Backup Path", MARGIN, y
    y = y + LABEL_HEIGHT
    Set txtBackupPath = AddTextboxToPage(pg, "txtBackup", MARGIN, y, pg.InsideWidth - (3 * MARGIN) - 80)
    RegisterCfgControl "Backup_Path", txtBackupPath
    Set btnBrowseBackup = AddButtonToPage(pg, "btnBrowseBackup", "...", txtBackupPath.Left + txtBackupPath.Width + MARGIN, y)
    btnBrowseBackup.Width = 60
    y = y + CTRL_HEIGHT + MARGIN

    AddLabelToPage pg, "lblExport", "Export Path", MARGIN, y
    y = y + LABEL_HEIGHT
    Set txtExportPath = AddTextboxToPage(pg, "txtExport", MARGIN, y, pg.InsideWidth - (3 * MARGIN) - 80)
    RegisterCfgControl "Export_Path", txtExportPath
    Set btnBrowseExport = AddButtonToPage(pg, "btnBrowseExport", "...", txtExportPath.Left + txtExportPath.Width + MARGIN, y)
    btnBrowseExport.Width = 60
End Sub

Private Sub BuildSegurancaPage(ByVal pg As MSForms.Page)
    pg.Caption = "Segurança"

    AddLabelToPage pg, "lblInfo", "Gerencie perfis de acesso e usuários.", MARGIN, MARGIN
    Set btnUsuarios = AddButtonToPage(pg, "btnUsuarios", "Usuários...", MARGIN, MARGIN + LABEL_HEIGHT + MARGIN)
    Set btnAlertas = AddButtonToPage(pg, "btnAlertas", "Central de Alertas", btnUsuarios.Left + 110, btnUsuarios.Top)
End Sub

Private Sub BuildBackupPage(ByVal pg As MSForms.Page)
    Dim y As Single

    pg.Caption = "Backup"
    y = MARGIN

    AddLabelToPage pg, "lblBackupInfo", "Crie uma cópia do arquivo ou agende um backup diário.", MARGIN, y
    y = y + LABEL_HEIGHT + MARGIN

    Set btnBackupNow = AddButtonToPage(pg, "btnBackupNow", "Backup agora", MARGIN, y)
    y = y + CTRL_HEIGHT + (MARGIN * 2)

    AddLabelToPage pg, "lblHora", "Horário diário (HH:MM)", MARGIN, y
    y = y + LABEL_HEIGHT
    Set txtHoraBackup = AddTextboxToPage(pg, "txtHora", MARGIN, y, 40)
    Set txtMinBackup = AddTextboxToPage(pg, "txtMin", txtHoraBackup.Left + txtHoraBackup.Width + MARGIN, y, 40)
    txtHoraBackup.Text = "21"
    txtMinBackup.Text = "00"
    y = y + CTRL_HEIGHT + MARGIN

    Set btnAgendarBackup = AddButtonToPage(pg, "btnAgendar", "Agendar diário", MARGIN, y)
End Sub

Private Sub LoadConfigValues()
    Dim key As Variant

    For Each key In mCfgControls.Keys
        If TypeName(mCfgControls(key)) = "ComboBox" Then
            With mCfgControls(key)
                .Value = Cfg_Get(CStr(key), "")
                If .ListIndex = -1 And LenB(.Value) > 0 Then
                    .AddItem .Value
                    .Value = Cfg_Get(CStr(key), "")
                End If
            End With
        Else
            mCfgControls(key).Text = Cfg_Get(CStr(key), "")
        End If
    Next key
End Sub

Private Sub RegisterCfgControl(ByVal keyName As String, ByVal ctrl As Object)
    mCfgControls(keyName) = ctrl
End Sub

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

Private Function AddButton(ByVal name As String, ByVal caption As String, ByVal leftPos As Single, ByVal topPos As Single) As MSForms.CommandButton
    Dim btn As MSForms.CommandButton
    Set btn = Me.Controls.Add("Forms.CommandButton.1", name)
    With btn
        .Caption = caption
        .Left = leftPos
        .Top = topPos
        .Width = 90
        .Height = 24
    End With
    Set AddButton = btn
End Function

Private Function AddButtonToPage(ByVal pg As MSForms.Page, ByVal name As String, ByVal caption As String, ByVal leftPos As Single, ByVal topPos As Single) As MSForms.CommandButton
    Dim btn As MSForms.CommandButton
    Set btn = pg.Controls.Add("Forms.CommandButton.1", name)
    With btn
        .Caption = caption
        .Left = leftPos
        .Top = topPos
        .Width = 100
        .Height = 24
    End With
    Set AddButtonToPage = btn
End Function

Private Sub btnSalvar_Click()
    On Error GoTo EH

    Dim key As Variant
    Dim value As String

    For Each key In mCfgControls.Keys
        If TypeName(mCfgControls(key)) = "ComboBox" Then
            value = CStr(Nz(mCfgControls(key).Value, ""))
        Else
            value = CStr(Nz(mCfgControls(key).Text, ""))
        End If
        Cfg_Set CStr(key), value
    Next key

    MsgBox "Configurações salvas com sucesso.", vbInformation, "RRConsultoria"
    Exit Sub
EH:
    MsgBox "Erro ao salvar configurações: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnFechar_Click()
    Unload Me
End Sub

Private Sub btnBrowsePdf_Click()
    Dim folder As String
    folder = PickFolder(txtPdfPath.Text)
    If LenB(folder) > 0 Then txtPdfPath.Text = folder
End Sub

Private Sub btnBrowseBackup_Click()
    Dim folder As String
    folder = PickFolder(txtBackupPath.Text)
    If LenB(folder) > 0 Then txtBackupPath.Text = folder
End Sub

Private Sub btnBrowseExport_Click()
    Dim folder As String
    folder = PickFolder(txtExportPath.Text)
    If LenB(folder) > 0 Then txtExportPath.Text = folder
End Sub

Private Function PickFolder(ByVal initialPath As String) As String
    On Error GoTo EH

    Dim fd As FileDialog

    Set fd = Application.FileDialog(msoFileDialogFolderPicker)
    If LenB(initialPath) > 0 Then
        fd.InitialFileName = initialPath
    End If

    If fd.Show = -1 Then
        PickFolder = fd.SelectedItems(1)
    End If
    Exit Function
EH:
    MsgBox "Não foi possível selecionar a pasta: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Private Sub btnBackupNow_Click()
    Backup_SaveCopy
End Sub

Private Sub btnAgendarBackup_Click()
    On Error GoTo EH

    Dim hh As Integer
    Dim mm As Integer

    hh = CInt(Val(txtHoraBackup.Text))
    mm = CInt(Val(txtMinBackup.Text))

    If hh < 0 Or hh > 23 Or mm < 0 Or mm > 59 Then
        MsgBox "Informe hora e minuto válidos.", vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    Backup_ScheduleDaily hh, mm
    Exit Sub
EH:
    MsgBox "Erro ao agendar backup: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnUsuarios_Click()
    On Error GoTo EH
    Security_Require "CONFIG"
    VBA.UserForms.Add("frmUsuarios").Show
    Exit Sub
EH:
    MsgBox "Não foi possível abrir a gestão de usuários: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnAlertas_Click()
    On Error GoTo EH
    VBA.UserForms.Add("frmAlertCenter").Show
    Exit Sub
EH:
    MsgBox "Não foi possível abrir o centro de alertas: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub
