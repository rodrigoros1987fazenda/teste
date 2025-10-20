Attribute VB_Name = "modHome_Showers"
Option Explicit

'------------------------------------------------------------------------------
' Wrapper routines used by the home router to open forms with friendly errors.
'------------------------------------------------------------------------------
Public Sub Show_frmOS_Hub()
    On Error GoTo EH
    Dim frm As Object
    Set frm = VBA.UserForms.Add("frmOS_Hub")
    frm.Show
CleanExit:
    On Error Resume Next
    Set frm = Nothing
    Exit Sub
EH:
    UI_Err "Show_frmOS_Hub", Err
    Resume CleanExit
End Sub

Public Sub Show_frmOS_Abrir(Optional ByVal idOS As String = "")
    On Error GoTo EH
    Dim frm As Object
    Set frm = VBA.UserForms.Add("frmOS_Abrir")
    If Len(Trim$(idOS)) > 0 Then
        On Error Resume Next
        CallByName frm, "LoadOS", VbMethod, idOS
        On Error GoTo EH
    End If
    frm.Show
CleanExit:
    On Error Resume Next
    Set frm = Nothing
    Exit Sub
EH:
    UI_Err "Show_frmOS_Abrir", Err
    Resume CleanExit
End Sub

Public Sub Show_frmOS_Itens(ByVal idOS As String)
    On Error GoTo EH
    Dim frm As Object
    If Len(Trim$(idOS)) = 0 Then
        UI_Warn "Informe um ID de OS válido antes de abrir os itens."
        Exit Sub
    End If
    Set frm = VBA.UserForms.Add("frmOS_Itens")
    On Error Resume Next
    CallByName frm, "LoadOS", VbMethod, idOS
    On Error GoTo EH
    frm.Show
CleanExit:
    On Error Resume Next
    Set frm = Nothing
    Exit Sub
EH:
    UI_Err "Show_frmOS_Itens", Err
    Resume CleanExit
End Sub

Public Sub Show_frmOS_Apontar(Optional ByVal idOS As String = "")
    On Error GoTo EH
    Dim frm As Object
    Set frm = VBA.UserForms.Add("frmOS_Apontar")
    If Len(Trim$(idOS)) > 0 Then
        On Error Resume Next
        CallByName frm, "LoadOS", VbMethod, idOS
        On Error GoTo EH
    End If
    frm.Show
CleanExit:
    On Error Resume Next
    Set frm = Nothing
    Exit Sub
EH:
    UI_Err "Show_frmOS_Apontar", Err
    Resume CleanExit
End Sub

Public Sub Show_frmOS_Fechar(Optional ByVal idOS As String = "")
    On Error GoTo EH
    Dim frm As Object
    Set frm = VBA.UserForms.Add("frmOS_Fechar")
    If Len(Trim$(idOS)) > 0 Then
        On Error Resume Next
        CallByName frm, "LoadOS", VbMethod, idOS
        On Error GoTo EH
    End If
    frm.Show
CleanExit:
    On Error Resume Next
    Set frm = Nothing
    Exit Sub
EH:
    UI_Err "Show_frmOS_Fechar", Err
    Resume CleanExit
End Sub

Public Sub Show_frmOS_Imprimir(Optional ByVal idOS As String = "")
    On Error GoTo EH
    Dim frm As Object
    Set frm = VBA.UserForms.Add("frmOS_Imprimir")
    If Len(Trim$(idOS)) > 0 Then
        On Error Resume Next
        CallByName frm, "PresetOS", VbMethod, idOS
        On Error GoTo EH
    End If
    frm.Show
CleanExit:
    On Error Resume Next
    Set frm = Nothing
    Exit Sub
EH:
    UI_Err "Show_frmOS_Imprimir", Err
    Resume CleanExit
End Sub

Public Sub Show_frmPedido()
    On Error GoTo EH
    Dim frm As Object
    Set frm = VBA.UserForms.Add("frmPedido")
    frm.Show
CleanExit:
    On Error Resume Next
    Set frm = Nothing
    Exit Sub
EH:
    UI_Err "Show_frmPedido", Err
    Resume CleanExit
End Sub

Public Sub Show_frmAbout()
    On Error GoTo EH
    Dim frm As Object
    Set frm = VBA.UserForms.Add("frmAbout")
    frm.Show
CleanExit:
    On Error Resume Next
    Set frm = Nothing
    Exit Sub
EH:
    UI_Err "Show_frmAbout", Err
    Resume CleanExit
End Sub
