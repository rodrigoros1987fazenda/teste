VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmApontarParada 
   Caption         =   "frmApontarParada"
   ClientHeight    =   3600
   ClientLeft      =   45
   ClientTop       =   360
   ClientWidth     =   6000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmApontarParada"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const CTRL_HEIGHT As Long = 18
Private Const LABEL_WIDTH As Long = 100
Private Const CTRL_WIDTH As Long = 180
Private Const GAP As Long = 8

Private txtDataIni As MSForms.TextBox
Private txtDataFim As MSForms.TextBox
Private txtMaq As MSForms.TextBox
Private cmbMotivo As MSForms.ComboBox
Private txtOSRef As MSForms.TextBox
Private txtObs As MSForms.TextBox
Private btnSalvar As MSForms.CommandButton
Private btnFechar As MSForms.CommandButton

Private Sub UserForm_Initialize()
    Dim topPos As Long

    Me.Caption = "Registrar Parada"
    Me.Width = 360
    Me.Height = 220

    topPos = GAP
    Set txtDataIni = CreateField("Início", topPos)
    topPos = topPos + CTRL_HEIGHT + GAP
    Set txtDataFim = CreateField("Fim", topPos)
    topPos = topPos + CTRL_HEIGHT + GAP
    Set txtMaq = CreateField("Máquina", topPos)
    topPos = topPos + CTRL_HEIGHT + GAP
    Set cmbMotivo = CreateCombo("Motivo", topPos)
    cmbMotivo.AddItem "Setup"
    cmbMotivo.AddItem "Falta de Material"
    cmbMotivo.AddItem "Quebra"
    cmbMotivo.AddItem "Troca Ferramenta"
    cmbMotivo.AddItem "Qualidade"
    cmbMotivo.AddItem "Outros"

    topPos = topPos + CTRL_HEIGHT + GAP
    Set txtOSRef = CreateField("OS Ref", topPos)
    topPos = topPos + CTRL_HEIGHT + GAP
    Set txtObs = CreateTextArea("Observações", topPos)
    txtObs.Height = CTRL_HEIGHT * 2

    Set btnSalvar = Me.Controls.Add("Forms.CommandButton.1", "btnSalvar")
    With btnSalvar
        .Caption = "Salvar"
        .Left = GAP
        .Top = Me.Height - 70
        .Width = 90
        .Height = 24
    End With

    Set btnFechar = Me.Controls.Add("Forms.CommandButton.1", "btnFechar")
    With btnFechar
        .Caption = "Fechar"
        .Left = btnSalvar.Left + btnSalvar.Width + GAP
        .Top = btnSalvar.Top
        .Width = 90
        .Height = 24
    End With
End Sub

Private Function CreateField(ByVal caption As String, ByVal topPos As Long) As MSForms.TextBox
    Dim lbl As MSForms.Label
    Set lbl = Me.Controls.Add("Forms.Label.1")
    With lbl
        .Caption = caption
        .Left = GAP
        .Top = topPos
        .Width = LABEL_WIDTH
        .Height = CTRL_HEIGHT
    End With

    Set CreateField = Me.Controls.Add("Forms.TextBox.1")
    With CreateField
        .Left = LABEL_WIDTH + (2 * GAP)
        .Top = topPos
        .Width = CTRL_WIDTH
        .Height = CTRL_HEIGHT
    End With
End Function

Private Function CreateCombo(ByVal caption As String, ByVal topPos As Long) As MSForms.ComboBox
    Dim lbl As MSForms.Label
    Set lbl = Me.Controls.Add("Forms.Label.1")
    With lbl
        .Caption = caption
        .Left = GAP
        .Top = topPos
        .Width = LABEL_WIDTH
        .Height = CTRL_HEIGHT
    End With

    Set CreateCombo = Me.Controls.Add("Forms.ComboBox.1")
    With CreateCombo
        .Left = LABEL_WIDTH + (2 * GAP)
        .Top = topPos
        .Width = CTRL_WIDTH
        .Height = CTRL_HEIGHT
        .Style = MSForms.fmStyleDropDownList
    End With
End Function

Private Function CreateTextArea(ByVal caption As String, ByVal topPos As Long) As MSForms.TextBox
    Dim lbl As MSForms.Label
    Set lbl = Me.Controls.Add("Forms.Label.1")
    With lbl
        .Caption = caption
        .Left = GAP
        .Top = topPos
        .Width = LABEL_WIDTH
        .Height = CTRL_HEIGHT
    End With

    Set CreateTextArea = Me.Controls.Add("Forms.TextBox.1")
    With CreateTextArea
        .Left = LABEL_WIDTH + (2 * GAP)
        .Top = topPos
        .Width = CTRL_WIDTH
        .Height = CTRL_HEIGHT * 3
        .MultiLine = True
    End With
End Function

Private Sub btnSalvar_Click()
    On Error GoTo EH

    Dim dto As Object
    Dim dataIni As Date
    Dim dataFim As Date

    dataIni = ParseDate(Trim$(txtDataIni.Text))
    dataFim = ParseDate(Trim$(txtDataFim.Text))

    If dataIni = 0 Or dataFim = 0 Then
        MsgBox "Informe datas válidas para início e fim.", vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    Set dto = CreateObject("Scripting.Dictionary")
    dto("DataIni") = dataIni
    dto("DataFim") = dataFim
    dto("ID_Maq") = Trim$(txtMaq.Text)
    dto("Motivo") = Nz(cmbMotivo.Value, "")
    dto("OS_Ref") = Trim$(txtOSRef.Text)
    dto("Obs") = Trim$(txtObs.Text)

    Parada_Save dto
    MsgBox "Parada registrada com sucesso.", vbInformation, "RRConsultoria"
    ClearFields
    Exit Sub
EH:
    MsgBox "Erro ao salvar a parada: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnFechar_Click()
    Unload Me
End Sub

Private Sub ClearFields()
    txtDataIni.Text = ""
    txtDataFim.Text = ""
    txtMaq.Text = ""
    cmbMotivo.ListIndex = -1
    txtOSRef.Text = ""
    txtObs.Text = ""
End Sub
