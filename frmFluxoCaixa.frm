VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmFluxoCaixa
   Caption         =   "frmFluxoCaixa"
   ClientHeight    =   3200
   ClientLeft      =   45
   ClientTop       =   360
   ClientWidth     =   5200
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmFluxoCaixa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MARGIN As Long = 12
Private Const CTRL_HEIGHT As Long = 20
Private Const LABEL_HEIGHT As Long = 14

Private txtDataIni As MSForms.TextBox
Private txtDataFim As MSForms.TextBox
Private WithEvents btnGerar As MSForms.CommandButton
Private WithEvents btnExportar As MSForms.CommandButton
Private WithEvents btnFechar As MSForms.CommandButton
Private lblResumo As MSForms.Label

Private Sub UserForm_Initialize()
    On Error GoTo EH

    Dim y As Single

    y = MARGIN
    AddLabel "lblDataIni", "Data inicial", MARGIN, y
    y = y + LABEL_HEIGHT
    Set txtDataIni = AddTextbox("txtDataIni", MARGIN, y, 120)
    y = y + CTRL_HEIGHT + MARGIN

    AddLabel "lblDataFim", "Data final", MARGIN, y
    y = y + LABEL_HEIGHT
    Set txtDataFim = AddTextbox("txtDataFim", MARGIN, y, 120)
    y = y + CTRL_HEIGHT + (MARGIN * 2)

    Set btnGerar = AddButton("btnGerar", "Gerar", MARGIN, y)
    Set btnExportar = AddButton("btnExportar", "Exportar PDF", btnGerar.Left + 90, y)
    Set btnFechar = AddButton("btnFechar", "Fechar", btnExportar.Left + 110, y)

    y = y + CTRL_HEIGHT + (MARGIN * 2)
    Set lblResumo = Me.Controls.Add("Forms.Label.1", "lblResumo")
    With lblResumo
        .Left = MARGIN
        .Top = y
        .Width = Me.InsideWidth - (2 * MARGIN)
        .Height = 80
        .Caption = "Informe o período e clique em Gerar para atualizar a tabela _FIN_FLUXO."
        .WordWrap = True
    End With

    Exit Sub
EH:
    MsgBox "Erro ao inicializar Fluxo de Caixa: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Function AddLabel(ByVal name As String, ByVal caption As String, ByVal leftPos As Single, ByVal topPos As Single) As MSForms.Label
    Dim lbl As MSForms.Label
    Set lbl = Me.Controls.Add("Forms.Label.1", name)
    With lbl
        .Caption = caption
        .Left = leftPos
        .Top = topPos
        .Width = 200
        .Height = LABEL_HEIGHT
    End With
    Set AddLabel = lbl
End Function

Private Function AddTextbox(ByVal name As String, ByVal leftPos As Single, ByVal topPos As Single, ByVal widthVal As Single) As MSForms.TextBox
    Dim txt As MSForms.TextBox
    Set txt = Me.Controls.Add("Forms.TextBox.1", name)
    With txt
        .Left = leftPos
        .Top = topPos
        .Width = widthVal
        .Height = CTRL_HEIGHT
    End With
    Set AddTextbox = txt
End Function

Private Function AddButton(ByVal name As String, ByVal caption As String, ByVal leftPos As Single, ByVal topPos As Single) As MSForms.CommandButton
    Dim btn As MSForms.CommandButton
    Set btn = Me.Controls.Add("Forms.CommandButton.1", name)
    With btn
        .Caption = caption
        .Left = leftPos
        .Top = topPos
        .Width = 90
        .Height = 26
    End With
    Set AddButton = btn
End Function

Private Sub btnGerar_Click()
    On Error GoTo EH

    Dim dtIni As Date
    Dim dtFim As Date
    Dim info As Object
    Dim saldoFinal As Double
    Dim proj As Collection
    Dim ultimo As Object

    dtIni = ParseDate(txtDataIni.Text)
    dtFim = ParseDate(txtDataFim.Text)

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

    lblResumo.Caption = "Saldo inicial: " & Format$(ParseDouble(Nz(info("SaldoInicial"), 0#)), "#,##0.00") & vbCrLf & _
                        "Saldo projetado ao final do período: " & Format$(saldoFinal, "#,##0.00") & vbCrLf & _
                        "Tabela atualizada na planilha _FIN_FLUXO."

    Exit Sub
EH:
    MsgBox "Não foi possível gerar o fluxo de caixa: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnExportar_Click()
    On Error GoTo EH

    Dim dtIni As Date
    Dim dtFim As Date
    Dim caminho As String

    dtIni = ParseDate(txtDataIni.Text)
    dtFim = ParseDate(txtDataFim.Text)

    If dtIni = 0 Or dtFim = 0 Then
        MsgBox "Informe datas válidas para exportar.", vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    caminho = Print_Fluxo_AsPDF(dtIni, dtFim)
    MsgBox "Relatório exportado para: " & caminho, vbInformation, "RRConsultoria"

    Exit Sub
EH:
    MsgBox "Não foi possível exportar o fluxo de caixa: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnFechar_Click()
    Unload Me
End Sub
