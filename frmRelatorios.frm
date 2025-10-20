VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmRelatorios
   Caption         =   "frmRelatorios"
   ClientHeight    =   4200
   ClientLeft      =   45
   ClientTop       =   360
   ClientWidth     =   6400
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmRelatorios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MARGIN As Long = 12
Private Const CTRL_HEIGHT As Long = 20
Private Const LABEL_HEIGHT As Long = 14

Private mpTabs As MSForms.MultiPage

Private txtDREIni As MSForms.TextBox
Private txtDREFim As MSForms.TextBox
Private WithEvents btnDREExport As MSForms.CommandButton
Private lblDREInfo As MSForms.Label

Private txtFluxoIni As MSForms.TextBox
Private txtFluxoFim As MSForms.TextBox
Private WithEvents btnFluxoGerar As MSForms.CommandButton
Private WithEvents btnFluxoExport As MSForms.CommandButton
Private lblFluxoInfo As MSForms.Label

Private txtBalancoRef As MSForms.TextBox
Private WithEvents btnBalancoExport As MSForms.CommandButton
Private lblBalancoInfo As MSForms.Label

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

    ' Aba DRE
    Set pg = mpTabs.Pages(0)
    pg.Caption = "DRE"
    y = MARGIN
    AddLabelToPage pg, "lblDREIni", "Data inicial", MARGIN, y
    y = y + LABEL_HEIGHT
    Set txtDREIni = AddTextboxToPage(pg, "txtDREIni", MARGIN, y, 120)
    y = y + CTRL_HEIGHT + MARGIN

    AddLabelToPage pg, "lblDREFim", "Data final", MARGIN, y
    y = y + LABEL_HEIGHT
    Set txtDREFim = AddTextboxToPage(pg, "txtDREFim", MARGIN, y, 120)
    y = y + CTRL_HEIGHT + MARGIN

    Set btnDREExport = AddButtonToPage(pg, "btnDREExport", "Exportar PDF", MARGIN, y)
    y = y + CTRL_HEIGHT + MARGIN
    Set lblDREInfo = AddLabelToPage(pg, "lblDREInfo", "", MARGIN, y)
    lblDREInfo.Width = pg.InsideWidth - (2 * MARGIN)
    lblDREInfo.Height = 60
    lblDREInfo.WordWrap = True

    ' Aba Fluxo de Caixa
    Set pg = mpTabs.Pages(1)
    pg.Caption = "Fluxo de Caixa"
    y = MARGIN
    AddLabelToPage pg, "lblFluxoIni", "Data inicial", MARGIN, y
    y = y + LABEL_HEIGHT
    Set txtFluxoIni = AddTextboxToPage(pg, "txtFluxoIni", MARGIN, y, 120)
    y = y + CTRL_HEIGHT + MARGIN

    AddLabelToPage pg, "lblFluxoFim", "Data final", MARGIN, y
    y = y + LABEL_HEIGHT
    Set txtFluxoFim = AddTextboxToPage(pg, "txtFluxoFim", MARGIN, y, 120)
    y = y + CTRL_HEIGHT + MARGIN

    Set btnFluxoGerar = AddButtonToPage(pg, "btnFluxoGerar", "Gerar Tabela", MARGIN, y)
    Set btnFluxoExport = AddButtonToPage(pg, "btnFluxoExport", "Exportar PDF", btnFluxoGerar.Left + 110, y)
    y = y + CTRL_HEIGHT + MARGIN
    Set lblFluxoInfo = AddLabelToPage(pg, "lblFluxoInfo", "", MARGIN, y)
    lblFluxoInfo.Width = pg.InsideWidth - (2 * MARGIN)
    lblFluxoInfo.Height = 60
    lblFluxoInfo.WordWrap = True

    ' Aba Balanço
    If mpTabs.Pages.Count < 3 Then
        mpTabs.Pages.Add
    End If
    Set pg = mpTabs.Pages(2)
    pg.Caption = "Balanço"
    y = MARGIN
    AddLabelToPage pg, "lblBalancoRef", "Data de referência", MARGIN, y
    y = y + LABEL_HEIGHT
    Set txtBalancoRef = AddTextboxToPage(pg, "txtBalancoRef", MARGIN, y, 120)
    y = y + CTRL_HEIGHT + MARGIN

    Set btnBalancoExport = AddButtonToPage(pg, "btnBalancoExport", "Exportar PDF", MARGIN, y)
    y = y + CTRL_HEIGHT + MARGIN
    Set lblBalancoInfo = AddLabelToPage(pg, "lblBalancoInfo", "", MARGIN, y)
    lblBalancoInfo.Width = pg.InsideWidth - (2 * MARGIN)
    lblBalancoInfo.Height = 60
    lblBalancoInfo.WordWrap = True

    Set btnFechar = Me.Controls.Add("Forms.CommandButton.1", "btnFechar")
    With btnFechar
        .Caption = "Fechar"
        .Left = Me.InsideWidth - 90 - MARGIN
        .Top = Me.InsideHeight - 40
        .Width = 90
        .Height = 26
    End With

    lblDREInfo.Caption = "Informe o período desejado e exporte a DRE consolidada."
    lblFluxoInfo.Caption = "Gera a série diária na aba _FIN_FLUXO; útil para validar projeções."
    lblBalancoInfo.Caption = "Exporta o balanço simplificado na data informada."

    Exit Sub
EH:
    MsgBox "Erro ao iniciar Relatórios: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Function AddLabelToPage(ByVal pg As MSForms.Page, ByVal name As String, ByVal caption As String, ByVal leftPos As Single, ByVal topPos As Single) As MSForms.Label
    Dim lbl As MSForms.Label
    Set lbl = pg.Controls.Add("Forms.Label.1", name)
    With lbl
        .Caption = caption
        .Left = leftPos
        .Top = topPos
        .Width = 220
        .Height = LABEL_HEIGHT
    End With
    Set AddLabelToPage = lbl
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

Private Function AddButtonToPage(ByVal pg As MSForms.Page, ByVal name As String, ByVal caption As String, ByVal leftPos As Single, ByVal topPos As Single) As MSForms.CommandButton
    Dim btn As MSForms.CommandButton
    Set btn = pg.Controls.Add("Forms.CommandButton.1", name)
    With btn
        .Caption = caption
        .Left = leftPos
        .Top = topPos
        .Width = 100
        .Height = 26
    End With
    Set AddButtonToPage = btn
End Function

Private Sub btnDREExport_Click()
    On Error GoTo EH

    Dim dtIni As Date
    Dim dtFim As Date
    Dim caminho As String

    dtIni = ParseDate(txtDREIni.Text)
    dtFim = ParseDate(txtDREFim.Text)

    If dtIni = 0 Or dtFim = 0 Then
        MsgBox "Informe datas válidas.", vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    caminho = Print_DRE_AsPDF(dtIni, dtFim)
    lblDREInfo.Caption = "DRE exportada para: " & caminho

    Exit Sub
EH:
    MsgBox "Não foi possível exportar a DRE: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnFluxoGerar_Click()
    On Error GoTo EH

    Dim dtIni As Date
    Dim dtFim As Date
    Dim info As Object
    Dim saldoFinal As Double
    Dim proj As Collection
    Dim ultimo As Object

    dtIni = ParseDate(txtFluxoIni.Text)
    dtFim = ParseDate(txtFluxoFim.Text)

    If dtIni = 0 Or dtFim = 0 Then
        MsgBox "Informe datas válidas.", vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    If dtFim < dtIni Then
        MsgBox "A data final deve ser maior ou igual à inicial.", vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    Fluxo_PreencherTabela dtIni, dtFim
    Set info = Fluxo_Gerar(dtIni, dtFim)

    saldoFinal = ParseDouble(Nz(info("SaldoInicial"), 0#))
    Set proj = info("Projecao")
    If Not proj Is Nothing Then
        If proj.Count > 0 Then
            Set ultimo = proj(proj.Count)
            saldoFinal = ParseDouble(Nz(ultimo("SaldoProjetado"), saldoFinal))
        End If
    End If

    lblFluxoInfo.Caption = "Tabela atualizada na aba _FIN_FLUXO. Saldo final projetado: " & Format$(saldoFinal, "#,##0.00")

    Exit Sub
EH:
    MsgBox "Não foi possível gerar o fluxo de caixa: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnFluxoExport_Click()
    On Error GoTo EH

    Dim dtIni As Date
    Dim dtFim As Date
    Dim caminho As String

    dtIni = ParseDate(txtFluxoIni.Text)
    dtFim = ParseDate(txtFluxoFim.Text)

    If dtIni = 0 Or dtFim = 0 Then
        MsgBox "Informe datas válidas.", vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    caminho = Print_Fluxo_AsPDF(dtIni, dtFim)
    lblFluxoInfo.Caption = "Fluxo exportado para: " & caminho

    Exit Sub
EH:
    MsgBox "Não foi possível exportar o fluxo de caixa: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnBalancoExport_Click()
    On Error GoTo EH

    Dim dtRef As Date
    Dim caminho As String

    dtRef = ParseDate(txtBalancoRef.Text)
    If dtRef = 0 Then
        MsgBox "Informe uma data válida.", vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    caminho = Print_Balanco_AsPDF(dtRef)
    lblBalancoInfo.Caption = "Balanço exportado para: " & caminho

    Exit Sub
EH:
    MsgBox "Não foi possível exportar o balanço: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnFechar_Click()
    Unload Me
End Sub
