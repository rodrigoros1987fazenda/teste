Attribute VB_Name = "modAdmin_Showers"
Option Explicit

Public Sub Show_frmConfiguracoes()
    On Error GoTo EH

    Dim frm As Object
    Set frm = VBA.UserForms.Add("frmConfiguracoes")
    frm.Show
    Unload frm
    Set frm = Nothing
    Exit Sub
EH:
    MsgBox "Não foi possível abrir Configurações: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Public Sub Show_frmUsuarios()
    On Error GoTo EH

    Dim frm As Object
    Set frm = VBA.UserForms.Add("frmUsuarios")
    frm.Show
    Unload frm
    Set frm = Nothing
    Exit Sub
EH:
    MsgBox "Não foi possível abrir a gestão de usuários: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Public Sub Show_frmAlertCenter()
    On Error GoTo EH

    Dim frm As Object
    Set frm = VBA.UserForms.Add("frmAlertCenter")
    frm.Show
    Unload frm
    Set frm = Nothing
    Exit Sub
EH:
    MsgBox "Não foi possível abrir a Central de Alertas: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Public Sub Show_frmMigracao()
    On Error GoTo EH

    Dim frm As Object
    Set frm = VBA.UserForms.Add("frmMigracao")
    frm.Show
    Unload frm
    Set frm = Nothing
    Exit Sub
EH:
    MsgBox "Não foi possível abrir o centro de migração: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub
