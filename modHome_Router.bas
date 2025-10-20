Attribute VB_Name = "modHome_Router"
Option Explicit

'------------------------------------------------------------------------------
' Central router for frmHome buttons and global search dispatch.
'------------------------------------------------------------------------------
Public Sub Home_Handle(ByVal key As String)
    On Error GoTo EH

    Dim normalized As String
    normalized = UCase$(Trim$(Nz(key, vbNullString)))

    Select Case normalized
        Case "CADASTROS"
            HandleCadastrosMenu
        Case "PRODUCAO"
            HandleProducao
        Case "FINANCEIRO"
            HandleFinanceiroMenu
        Case "RELATORIOS"
            Show_frmRelatorios
        Case "CONFIGURACOES"
            Show_frmConfiguracoes
        Case "AJUDA"
            Show_frmAbout
        Case Else
            UI_Info "Funcionalidade ainda não disponível."
    End Select

    Exit Sub
EH:
    UI_Err "Home_Handle", Err
End Sub

Public Sub Home_SearchDispatch(ByVal query As String)
    On Error GoTo EH

    Dim cleaned As String
    cleaned = Trim$(Nz(query, vbNullString))
    If Len(cleaned) = 0 Then
        UI_Warn "Informe algo para pesquisar."
        Exit Sub
    End If

    Dim upper As String
    upper = UCase$(cleaned)

    If Left$(upper, 3) = "OS-" Then
        Show_frmOS_Abrir cleaned
        Exit Sub
    End If

    Dim digits As String
    digits = OnlyDigits(cleaned)
    If Len(digits) = 11 Or Len(digits) = 14 Then
        Dim clienteId As String
        clienteId = FindClienteByDocumento(digits)
        If Len(clienteId) > 0 Then
            ShowCliente clienteId
        Else
            UI_Info "Cliente não localizado pelo documento informado."
        End If
        Exit Sub
    End If

    Dim lista As Collection
    Set lista = Cliente_List(cleaned)
    If lista Is Nothing Or lista.Count = 0 Then
        UI_Info "Nenhum resultado encontrado."
        Exit Sub
    End If

    If lista.Count = 1 Then
        ShowCliente CStr(Nz(lista(1)("ID_Cliente"), vbNullString))
        Exit Sub
    End If

    Dim prompt As String
    Dim i As Long
    prompt = "Selecione um cliente:" & vbCrLf
    For i = 1 To lista.Count
        prompt = prompt & CStr(i) & " - " & Nz(lista(i)("Razao"), vbNullString) & _
                 " (" & Nz(lista(i)("ID_Cliente"), vbNullString) & ")" & vbCrLf
    Next i

    Dim choice As Variant
    choice = Application.InputBox(prompt, "Busca Global", Type:=1)
    If VarType(choice) = vbBoolean Then Exit Sub
    If choice >= 1 And choice <= lista.Count Then
        ShowCliente CStr(Nz(lista(choice)("ID_Cliente"), vbNullString))
    Else
        UI_Warn "Opção inválida."
    End If

    Exit Sub
EH:
    UI_Err "Home_SearchDispatch", Err
End Sub

Private Sub HandleCadastrosMenu()
    Dim prompt As String
    Dim choice As Variant

    prompt = "Selecione um cadastro:" & vbCrLf & _
             "1 - Clientes" & vbCrLf & _
             "2 - Fornecedores" & vbCrLf & _
             "3 - Funcionários" & vbCrLf & _
             "4 - Máquinas" & vbCrLf & _
             "5 - Processos" & vbCrLf & _
             "6 - Materiais" & vbCrLf & _
             "7 - Produtos"

    choice = Application.InputBox(prompt, "Cadastros", Type:=1)
    If VarType(choice) = vbBoolean Then Exit Sub
    If Not IsNumeric(choice) Then
        UI_Warn "Opção inválida."
        Exit Sub
    End If
    Select Case CLng(choice)
        Case 1: Show_frmCadCliente
        Case 2: Show_frmCadFornecedor
        Case 3: Show_frmCadFuncionario
        Case 4: Show_frmCadMaquina
        Case 5: Show_frmCadProcesso
        Case 6: Show_frmCadMaterial
        Case 7: Show_frmCadProduto
        Case Else: UI_Warn "Opção inválida."
    End Select
End Sub

Private Sub HandleFinanceiroMenu()
    Dim prompt As String
    Dim choice As Variant

    prompt = "Financeiro:" & vbCrLf & _
             "1 - Contas a Receber" & vbCrLf & _
             "2 - Contas a Pagar" & vbCrLf & _
             "3 - Fluxo de Caixa" & vbCrLf & _
             "4 - Relatórios Financeiros" & vbCrLf & _
             "5 - Central de Alertas"

    choice = Application.InputBox(prompt, "Financeiro", Type:=1)
    If VarType(choice) = vbBoolean Then Exit Sub
    If Not IsNumeric(choice) Then
        UI_Warn "Opção inválida."
        Exit Sub
    End If
    Select Case CLng(choice)
        Case 1: Show_frmReceber
        Case 2: Show_frmPagar
        Case 3: Show_frmFluxoCaixa
        Case 4: Show_frmRelatorios
        Case 5: Show_frmAlertCenter
        Case Else: UI_Warn "Opção inválida."
    End Select
End Sub

Private Sub HandleProducao()
    On Error GoTo Fallback
    Show_frmOS_Hub
    Exit Sub
Fallback:
    Show_frmOS_Abrir
End Sub

Private Function FindClienteByDocumento(ByVal digits As String) As String
    On Error GoTo CleanFail

    Dim lo As ListObject
    Dim ws As Worksheet
    Dim wb As Workbook
    Dim idxDoc As Long
    Dim i As Long
    Dim doc As String

    Set lo = Repo_GetTable("_D_Cliente", "T_Clientes")
    If lo Is Nothing Then Exit Function
    If lo.DataBodyRange Is Nothing Then Exit Function

    idxDoc = GetColumnIndex(lo, "CNPJ_CPF")
    If idxDoc = 0 Then Exit Function

    Dim arr As Variant
    arr = lo.DataBodyRange.Value
    For i = 1 To UBound(arr, 1)
        doc = OnlyDigits(CStr(Nz(arr(i, idxDoc), vbNullString)))
        If Len(doc) > 0 And StrComp(doc, digits, vbTextCompare) = 0 Then
            FindClienteByDocumento = CStr(Nz(arr(i, 1), vbNullString))
            Exit Function
        End If
    Next i

    Exit Function
CleanFail:
    FindClienteByDocumento = vbNullString
End Function

Private Function GetColumnIndex(ByVal lo As ListObject, ByVal columnName As String) As Long
    Dim col As ListColumn
    For Each col In lo.ListColumns
        If StrComp(col.Name, columnName, vbTextCompare) = 0 Then
            GetColumnIndex = col.Index
            Exit For
        End If
    Next col
End Function

Private Sub ShowCliente(ByVal idCliente As String)
    On Error GoTo EH
    Dim frm As Object
    Set frm = VBA.UserForms.Add("frmCadCliente")
    If Len(Trim$(idCliente)) > 0 Then
        On Error Resume Next
        CallByName frm, "LoadClientById", VbMethod, idCliente
        On Error GoTo EH
    End If
    frm.Show
    Set frm = Nothing
    Exit Sub
EH:
    UI_Err "ShowCliente", Err
End Sub
