VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmOS_Fechar 
   Caption         =   "frmOS_Fechar"
   ClientHeight    =   3600
   ClientLeft      =   45
   ClientTop       =   360
   ClientWidth     =   5400
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmOS_Fechar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private txtOS As MSForms.TextBox
Private lblResumo As MSForms.Label
Private WithEvents btnConsolidar As MSForms.CommandButton
Private WithEvents btnCalcular As MSForms.CommandButton
Private WithEvents btnFecharOS As MSForms.CommandButton
Private WithEvents btnSair As MSForms.CommandButton

Private Sub UserForm_Initialize()
    txtOS = AddTextbox("txtOS", "ID da OS", 24, 24, 200)
    btnConsolidar = AddButton("btnConsolidar", "Consolidar", 24, 80)
    btnCalcular = AddButton("btnCalcular", "Calcular Preço", 140, 80)
    btnFecharOS = AddButton("btnFecharOS", "Fechar OS", 280, 80)
    btnSair = AddButton("btnSair", "Fechar Tela", 400, 80)

    Set lblResumo = Me.Controls.Add("Forms.Label.1", "lblResumo")
    With lblResumo
        .Left = 24
        .Top = 140
        .Width = 4800
        .Height = 2000
        .Caption = "Informe a OS e utilize as ações para consolidar e fechar."
        .WordWrap = True
    End With
End Sub

Private Function AddTextbox(ByVal name As String, ByVal caption As String, ByVal leftPos As Single, ByVal topPos As Single, ByVal widthVal As Single) As MSForms.TextBox
    Dim lbl As MSForms.Label
    Dim txt As MSForms.TextBox
    Set lbl = Me.Controls.Add("Forms.Label.1", "lbl" & name)
    lbl.Caption = caption
    lbl.Left = leftPos
    lbl.Top = topPos
    Set txt = Me.Controls.Add("Forms.TextBox.1", name)
    txt.Left = leftPos
    txt.Top = topPos + 14
    txt.Width = widthVal
    txt.Height = 20
    Set AddTextbox = txt
End Function

Private Function AddButton(ByVal name As String, ByVal caption As String, ByVal leftPos As Single, ByVal topPos As Single) As MSForms.CommandButton
    Dim btn As MSForms.CommandButton
    Set btn = Me.Controls.Add("Forms.CommandButton.1", name)
    btn.Caption = caption
    btn.Left = leftPos
    btn.Top = topPos
    btn.Width = 100
    btn.Height = 26
    Set AddButton = btn
End Function

Private Sub btnConsolidar_Click()
    On Error GoTo EH
    Dim idOS As String
    idOS = Trim$(txtOS.Text)
    If Len(idOS) = 0 Then Err.Raise vbObjectError + 1700, , "Informe o ID da OS."

    OS_AguardandoFechamento idOS
    Estoque_BaixaDefinitivaPorOS idOS
    lblResumo.Caption = "Reservas consolidadas. Verifique os custos antes de fechar."
    Exit Sub
EH:
    MsgBox "Erro ao consolidar: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnCalcular_Click()
    On Error GoTo EH
    Dim idOS As String
    Dim custos As Object
    Dim hdr As Object
    Dim markupCfg As Double
    Dim tolerancia As Double
    Dim precoPedido As Double
    Dim modo As String
    Dim precoEstimado As Double
    Dim minimo As Double
    Dim maximo As Double

    idOS = Trim$(txtOS.Text)
    If Len(idOS) = 0 Then Err.Raise vbObjectError + 1701, , "Informe o ID da OS."

    Set custos = OS_CalcularCustos(idOS)
    Set hdr = OS_Get(idOS)

    markupCfg = CDbl(ParseDouble(Cfg_Get("MarkupPadrao", "0,25")))
    tolerancia = CDbl(ParseDouble(Cfg_Get("ToleranciaPrecoProduto", "0,05")))
    precoPedido = CDbl(ParseDouble(Nz(hdr("PrecoAlvo"), 0)))
    modo = UCase$(Nz(hdr("ModoOperacao"), "FERRAMENTARIA"))

    Select Case modo
        Case "FERRAMENTARIA"
            precoEstimado = custos("Total") * (1 + markupCfg)
        Case Else
            minimo = precoPedido * (1 - tolerancia)
            maximo = precoPedido * (1 + tolerancia)
            precoEstimado = custos("Total")
            If precoPedido > 0 Then precoEstimado = precoPedido
            If precoEstimado < minimo Or precoEstimado > maximo Then
                lblResumo.Caption = "Custo Materiais: " & Format$(custos("Materiais"), "0.00") & vbCrLf & _
                                   "Custo Funcionários: " & Format$(custos("Func"), "0.00") & vbCrLf & _
                                   "Custo Máquinas: " & Format$(custos("Maq"), "0.00") & vbCrLf & _
                                   "Total: " & Format$(custos("Total"), "0.00") & vbCrLf & _
                                   "Preço estimado: " & Format$(precoEstimado, "0.00") & vbCrLf & _
                                   "Atenção: valor fora da tolerância definida." & vbCrLf
                Exit Sub
            End If
    End Select

    lblResumo.Caption = "Custo Materiais: " & Format$(custos("Materiais"), "0.00") & vbCrLf & _
                        "Custo Funcionários: " & Format$(custos("Func"), "0.00") & vbCrLf & _
                        "Custo Máquinas: " & Format$(custos("Maq"), "0.00") & vbCrLf & _
                        "Total: " & Format$(custos("Total"), "0.00") & vbCrLf & _
                        "Preço estimado: " & Format$(precoEstimado, "0.00")
    Exit Sub
EH:
    MsgBox "Erro ao calcular custos: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnFecharOS_Click()
    On Error GoTo EH
    Dim idOS As String
    Dim precoFinal As Double

    idOS = Trim$(txtOS.Text)
    If Len(idOS) = 0 Then Err.Raise vbObjectError + 1702, , "Informe o ID da OS."

    OS_Fechar idOS, precoFinal
    lblResumo.Caption = "OS fechada. Preço final: " & Format$(precoFinal, "0.00")
    Exit Sub
EH:
    MsgBox "Erro ao fechar OS: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub

