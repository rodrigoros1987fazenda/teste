VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsActionButton"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private WithEvents mButton As MSForms.CommandButton
Private mOwner As frmHome

Public Sub Initialize(ByVal targetButton As MSForms.CommandButton, ByVal ownerForm As frmHome)
    On Error GoTo EH

    Set mButton = targetButton
    Set mOwner = ownerForm

    Exit Sub
EH:
    MsgBox "Não foi possível vincular o botão de ação: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub mButton_Click()
    On Error GoTo EH

    If mOwner Is Nothing Then Exit Sub
    Dim key As String
    key = IIf(Len(mButton.Tag) > 0, CStr(mButton.Tag), mButton.Caption)
    mOwner.HandleAction key

    Exit Sub
EH:
    MsgBox "Não foi possível acionar o comando: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub
