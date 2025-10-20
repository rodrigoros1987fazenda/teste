Attribute VB_Name = "modCad_Showers"
Option Explicit

Public Sub Show_frmCadCliente()
    ShowDynamicForm "frmCadCliente", "cadastro de clientes"
End Sub

Public Sub Show_frmCadFornecedor()
    ShowDynamicForm "frmCadFornecedor", "cadastro de fornecedores"
End Sub

Public Sub Show_frmCadFuncionario()
    ShowDynamicForm "frmCadFuncionario", "cadastro de funcionários"
End Sub

Public Sub Show_frmCadMaquina()
    ShowDynamicForm "frmCadMaquina", "cadastro de máquinas"
End Sub

Public Sub Show_frmCadProcesso()
    ShowDynamicForm "frmCadProcesso", "cadastro de processos"
End Sub

Public Sub Show_frmCadMaterial()
    ShowDynamicForm "frmCadMaterial", "cadastro de materiais"
End Sub

Public Sub Show_frmCadProduto()
    ShowDynamicForm "frmCadProduto", "cadastro de produtos"
End Sub

Private Sub ShowDynamicForm(ByVal formName As String, ByVal friendly As String)
    On Error GoTo EH

    Dim frm As Object
    Set frm = VBA.UserForms.Add(formName)
    frm.Show

CleanExit:
    On Error Resume Next
    Set frm = Nothing
    Exit Sub
EH:
    MsgBox "Não foi possível abrir o " & friendly & ": " & Err.Description, vbExclamation, "RRConsultoria"
    Resume CleanExit
End Sub
