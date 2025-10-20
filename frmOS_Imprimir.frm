VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmOS_Imprimir 
   Caption         =   "frmOS_Imprimir"
   ClientHeight    =   2400
   ClientLeft      =   45
   ClientTop       =   360
   ClientWidth     =   4200
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmOS_Imprimir"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private txtID As MSForms.TextBox
Private lblInfo As MSForms.Label
Private WithEvents btnGerar As MSForms.CommandButton
Private WithEvents btnFechar As MSForms.CommandButton

Private Sub UserForm_Initialize()
    Set txtID = AddTextbox("txtID", "ID da OS", 24, 24, 180)
    btnGerar = AddButton("btnGerar", "Gerar PDF", 24, 90)
    btnFechar = AddButton("btnFechar", "Fechar", 140, 90)

    Set lblInfo = Me.Controls.Add("Forms.Label.1", "lblInfo")
    With lblInfo
        .Left = 24
        .Top = 140
        .Width = 340
        .Caption = "Informe o ID da OS e clique em Gerar PDF."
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
    btn.Height = 24
    Set AddButton = btn
End Function

Private Sub btnGerar_Click()
    On Error GoTo EH
    Dim idOS As String
    Dim pdfPath As String

    idOS = Trim$(txtID.Text)
    If Len(idOS) = 0 Then Err.Raise vbObjectError + 1500, , "Informe o ID da OS."

    pdfPath = Print_OS_AsPDF(idOS)
    lblInfo.Caption = "PDF gerado em: " & pdfPath
    Exit Sub
EH:
    MsgBox "Erro ao gerar PDF: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnFechar_Click()
    Unload Me
End Sub

