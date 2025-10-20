Attribute VB_Name = "modFinance_Showers"
Option Explicit

' ============================================================================
' Module: modFinance_Showers
' Description: Exibição centralizada das telas financeiras.
' ============================================================================

Public Sub Show_frmReceber()
    On Error GoTo EH
    VBA.UserForms.Add("frmReceber").Show
    Exit Sub
EH:
    MsgBox "Não foi possível abrir o módulo de Receber: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Public Sub Show_frmPagar()
    On Error GoTo EH
    VBA.UserForms.Add("frmPagar").Show
    Exit Sub
EH:
    MsgBox "Não foi possível abrir o módulo de Pagar: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Public Sub Show_frmFluxoCaixa()
    On Error GoTo EH
    VBA.UserForms.Add("frmFluxoCaixa").Show
    Exit Sub
EH:
    MsgBox "Não foi possível abrir o módulo de Fluxo de Caixa: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Public Sub Show_frmRelatorios()
    On Error GoTo EH
    VBA.UserForms.Add("frmRelatorios").Show
    Exit Sub
EH:
    MsgBox "Não foi possível abrir o módulo de Relatórios: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub
