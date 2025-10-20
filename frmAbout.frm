VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmAbout
   Caption         =   "frmAbout"
   ClientHeight    =   3600
   ClientLeft      =   45
   ClientTop       =   360
   ClientWidth     =   5400
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmAbout"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private WithEvents btnFechar As MSForms.CommandButton
Private lblInfo As MSForms.Label

Private Sub UserForm_Initialize()
    On Error GoTo EH

    Me.Caption = "Sobre o Mini-ERP RRConsultoria"
    Me.Width = 540
    Me.Height = 320

    Set lblInfo = Me.Controls.Add("Forms.Label.1", "lblInfo", True)
    With lblInfo
        .Left = 12
        .Top = 12
        .Width = Me.InsideWidth - 24
        .Height = Me.InsideHeight - 60
        .WordWrap = True
    End With

    Set btnFechar = Me.Controls.Add("Forms.CommandButton.1", "btnFechar", True)
    With btnFechar
        .Caption = "Fechar"
        .Width = 80
        .Height = 26
        .Left = Me.InsideWidth - .Width - 12
        .Top = Me.InsideHeight - .Height - 12
    End With

    lblInfo.Caption = BuildAboutText()

    Exit Sub
EH:
    UI_Err "frmAbout.Initialize", Err
End Sub

Private Function BuildAboutText() As String
    On Error GoTo EH

    Dim pdfPath As String
    Dim backupPath As String
    pdfPath = Nz(Cfg_Get("PDF_Path", DefaultFolder()), DefaultFolder())
    backupPath = Nz(Cfg_Get("Backup_Path", DefaultFolder()), DefaultFolder())

    BuildAboutText = "RRConsultoria Mini-ERP" & vbCrLf & _
                     "Versão MVP" & vbCrLf & vbCrLf & _
                     "Atalhos principais:" & vbCrLf & _
                     "Alt+C Cadastros | Alt+P Produção | Alt+F Financeiro" & vbCrLf & _
                     "Alt+R Relatórios | Alt+G Configurações | Alt+A Ajuda" & vbCrLf & vbCrLf & _
                     "Caminho de PDFs: " & pdfPath & vbCrLf & _
                     "Caminho de Backups: " & backupPath & vbCrLf & vbCrLf & _
                     "Suporte: suporte@rrconsultoria.example"
    Exit Function
EH:
    BuildAboutText = "Informações indisponíveis no momento."
End Function

Private Sub btnFechar_Click()
    Unload Me
End Sub
