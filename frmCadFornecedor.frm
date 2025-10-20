VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmCadFornecedor
   Caption         =   "frmCadFornecedor"
   ClientHeight    =   5400
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   9000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmCadFornecedor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const LEFT_PANE_WIDTH As Single = 280
Private Const MARGIN As Single = 12
Private Const LABEL_HEIGHT As Single = 14
Private Const INPUT_HEIGHT As Single = 20
Private Const ROW_SPACING As Single = 6

Private txtSearch As MSForms.TextBox
Private WithEvents btnBuscar As MSForms.CommandButton
Private WithEvents lstResultados As MSForms.ListBox

Private txtRazao As MSForms.TextBox
Private txtFantasia As MSForms.TextBox
Private txtCNPJCPF As MSForms.TextBox
Private txtIE As MSForms.TextBox
Private txtIM As MSForms.TextBox
Private txtCNAE As MSForms.TextBox
Private txtEndLog As MSForms.TextBox
Private txtEndNum As MSForms.TextBox
Private txtEndBairro As MSForms.TextBox
Private txtCidade As MSForms.TextBox
Private txtUF As MSForms.TextBox
Private txtCEP As MSForms.TextBox
Private txtContato As MSForms.TextBox
Private txtTelefone As MSForms.TextBox
Private txtEmail As MSForms.TextBox
Private txtCondPag As MSForms.TextBox
Private txtLimiteCredito As MSForms.TextBox

Private lblIdValue As MSForms.Label

Private WithEvents btnNovo As MSForms.CommandButton
Private WithEvents btnSalvar As MSForms.CommandButton
Private WithEvents btnInativar As MSForms.CommandButton
Private WithEvents btnLimpar As MSForms.CommandButton
Private WithEvents btnFechar As MSForms.CommandButton

Private mCurrentId As String
Private mIsLoading As Boolean

Private Sub UserForm_Initialize()
    On Error GoTo EH

    Me.Caption = "Cadastro de Fornecedores"
    Me.Width = 760
    Me.Height = 520

    BuildLayout
    PrepareNewRecord
    LoadResults

    Exit Sub
EH:
    MsgBox "Não foi possível preparar a tela de fornecedores: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub BuildLayout()
    On Error GoTo EH

    Dim rightLeft As Single
    Dim topPos As Single
    Dim bottomButtonsTop As Single

    rightLeft = LEFT_PANE_WIDTH + (2 * MARGIN)
    topPos = MARGIN

    ' --- Área de busca e resultados ---
    AddLabel "lblSearch", "Buscar", MARGIN, topPos, LEFT_PANE_WIDTH - (2 * MARGIN)
    Set txtSearch = AddTextBox("txtSearch", MARGIN, topPos + LABEL_HEIGHT + 2, LEFT_PANE_WIDTH - (3 * MARGIN) - 60)
    txtSearch.Text = ""

    Set btnBuscar = AddButton("btnBuscar", "Buscar", txtSearch.Left + txtSearch.Width + MARGIN, txtSearch.Top, 60, INPUT_HEIGHT)

    topPos = txtSearch.Top + INPUT_HEIGHT + ROW_SPACING
    Set lstResultados = AddListBox("lstResultados", MARGIN, topPos, LEFT_PANE_WIDTH - (2 * MARGIN), Me.InsideHeight - topPos - (3 * MARGIN))
    lstResultados.ColumnCount = 4
    lstResultados.ColumnHeads = False
    lstResultados.ColumnWidths = "80 pt;180 pt;180 pt;130 pt"
    lstResultados.BoundColumn = 1

    ' --- Campo de identificação ---
    AddLabel "lblCodigo", "Código", rightLeft, MARGIN, 60
    Set lblIdValue = AddLabelControl("lblIdValue", "(novo)", rightLeft + 70, MARGIN, 150)

    topPos = MARGIN + LABEL_HEIGHT + ROW_SPACING

    ' --- Campos principais ---
    AddLabel "lblRazao", "Razão Social", rightLeft, topPos, 120
    Set txtRazao = AddTextBox("txtRazao", rightLeft, topPos + LABEL_HEIGHT + 2, 260)

    topPos = txtRazao.Top + INPUT_HEIGHT + ROW_SPACING
    AddLabel "lblFantasia", "Fantasia", rightLeft, topPos, 120
    Set txtFantasia = AddTextBox("txtFantasia", rightLeft, topPos + LABEL_HEIGHT + 2, 260)

    topPos = txtFantasia.Top + INPUT_HEIGHT + ROW_SPACING
    AddLabel "lblCNPJ", "CNPJ / CPF", rightLeft, topPos, 120
    Set txtCNPJCPF = AddTextBox("txtCNPJCPF", rightLeft, topPos + LABEL_HEIGHT + 2, 160)
    txtCNPJCPF.MaxLength = 18

    Set txtIE = AddTextBox("txtIE", rightLeft + 170, topPos + LABEL_HEIGHT + 2, 120)
    AddLabelControl "lblIE", "IE / RG", rightLeft + 170, topPos, 120

    Set txtIM = AddTextBox("txtIM", rightLeft + 300, topPos + LABEL_HEIGHT + 2, 120)
    AddLabelControl "lblIM", "IM", rightLeft + 300, topPos, 120

    topPos = txtCNPJCPF.Top + INPUT_HEIGHT + ROW_SPACING
    AddLabel "lblCNAE", "CNAE", rightLeft, topPos, 120
    Set txtCNAE = AddTextBox("txtCNAE", rightLeft, topPos + LABEL_HEIGHT + 2, 120)

    topPos = txtCNAE.Top + INPUT_HEIGHT + ROW_SPACING
    AddLabel "lblEndereco", "Logradouro", rightLeft, topPos, 120
    Set txtEndLog = AddTextBox("txtEndLog", rightLeft, topPos + LABEL_HEIGHT + 2, 220)

    Set txtEndNum = AddTextBox("txtEndNum", rightLeft + 230, topPos + LABEL_HEIGHT + 2, 60)
    AddLabelControl "lblNumero", "Número", rightLeft + 230, topPos, 60

    topPos = txtEndLog.Top + INPUT_HEIGHT + ROW_SPACING
    AddLabel "lblBairro", "Bairro", rightLeft, topPos, 120
    Set txtEndBairro = AddTextBox("txtEndBairro", rightLeft, topPos + LABEL_HEIGHT + 2, 160)

    Set txtCidade = AddTextBox("txtCidade", rightLeft + 170, topPos + LABEL_HEIGHT + 2, 140)
    AddLabelControl "lblCidade", "Cidade", rightLeft + 170, topPos, 140

    Set txtUF = AddTextBox("txtUF", rightLeft + 320, topPos + LABEL_HEIGHT + 2, 40)
    txtUF.MaxLength = 2
    AddLabelControl "lblUF", "UF", rightLeft + 320, topPos, 40

    Set txtCEP = AddTextBox("txtCEP", rightLeft + 370, topPos + LABEL_HEIGHT + 2, 80)
    txtCEP.MaxLength = 9
    AddLabelControl "lblCEP", "CEP", rightLeft + 370, topPos, 80

    topPos = txtEndBairro.Top + INPUT_HEIGHT + ROW_SPACING
    AddLabel "lblContato", "Contato", rightLeft, topPos, 120
    Set txtContato = AddTextBox("txtContato", rightLeft, topPos + LABEL_HEIGHT + 2, 160)

    Set txtTelefone = AddTextBox("txtTelefone", rightLeft + 170, topPos + LABEL_HEIGHT + 2, 120)
    AddLabelControl "lblTelefone", "Telefone", rightLeft + 170, topPos, 120

    Set txtEmail = AddTextBox("txtEmail", rightLeft + 300, topPos + LABEL_HEIGHT + 2, 150)
    AddLabelControl "lblEmail", "E-mail", rightLeft + 300, topPos, 150

    topPos = txtContato.Top + INPUT_HEIGHT + ROW_SPACING
    AddLabel "lblCondPag", "Condição de Pagamento", rightLeft, topPos, 160
    Set txtCondPag = AddTextBox("txtCondPag", rightLeft, topPos + LABEL_HEIGHT + 2, 200)

    Set txtLimiteCredito = AddTextBox("txtLimiteCredito", rightLeft + 210, topPos + LABEL_HEIGHT + 2, 80)
    txtLimiteCredito.TextAlign = fmTextAlignRight
    AddLabelControl "lblLimite", "Limite de Crédito", rightLeft + 210, topPos, 120

    ' --- Botões ---
    bottomButtonsTop = Me.InsideHeight - INPUT_HEIGHT - (2 * MARGIN)

    Set btnNovo = AddButton("btnNovo", "Novo", rightLeft, bottomButtonsTop, 60, INPUT_HEIGHT)
    Set btnSalvar = AddButton("btnSalvar", "Salvar", btnNovo.Left + btnNovo.Width + MARGIN, bottomButtonsTop, 70, INPUT_HEIGHT)
    Set btnInativar = AddButton("btnInativar", "Inativar", btnSalvar.Left + btnSalvar.Width + MARGIN, bottomButtonsTop, 70, INPUT_HEIGHT)
    Set btnLimpar = AddButton("btnLimpar", "Limpar", btnInativar.Left + btnInativar.Width + MARGIN, bottomButtonsTop, 70, INPUT_HEIGHT)
    Set btnFechar = AddButton("btnFechar", "Fechar", btnLimpar.Left + btnLimpar.Width + MARGIN, bottomButtonsTop, 70, INPUT_HEIGHT)

    Exit Sub
EH:
    MsgBox "Não foi possível montar a interface de fornecedores: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Function AddLabel(ByVal name As String, ByVal caption As String, ByVal leftPos As Single, ByVal topPos As Single, ByVal width As Single) As MSForms.Label
    Set AddLabel = AddLabelControl(name, caption, leftPos, topPos, width)
End Function

Private Function AddLabelControl(ByVal name As String, ByVal caption As String, ByVal leftPos As Single, ByVal topPos As Single, ByVal width As Single) As MSForms.Label
    Dim lbl As MSForms.Label
    Set lbl = Me.Controls.Add("Forms.Label.1", name, True)
    With lbl
        .Caption = caption
        .Left = leftPos
        .Top = topPos
        .Width = width
        .Height = LABEL_HEIGHT
        .WordWrap = False
    End With
    Set AddLabelControl = lbl
End Function

Private Function AddTextBox(ByVal name As String, ByVal leftPos As Single, ByVal topPos As Single, ByVal width As Single) As MSForms.TextBox
    Dim tb As MSForms.TextBox
    Set tb = Me.Controls.Add("Forms.TextBox.1", name, True)
    With tb
        .Left = leftPos
        .Top = topPos
        .Width = width
        .Height = INPUT_HEIGHT
    End With
    Set AddTextBox = tb
End Function

Private Function AddButton(ByVal name As String, ByVal caption As String, ByVal leftPos As Single, ByVal topPos As Single, ByVal width As Single, ByVal height As Single) As MSForms.CommandButton
    Dim btn As MSForms.CommandButton
    Set btn = Me.Controls.Add("Forms.CommandButton.1", name, True)
    With btn
        .Caption = caption
        .Left = leftPos
        .Top = topPos
        .Width = width
        .Height = height
    End With
    Set AddButton = btn
End Function

Private Function AddListBox(ByVal name As String, ByVal leftPos As Single, ByVal topPos As Single, ByVal width As Single, ByVal height As Single) As MSForms.ListBox
    Dim lb As MSForms.ListBox
    Set lb = Me.Controls.Add("Forms.ListBox.1", name, True)
    With lb
        .Left = leftPos
        .Top = topPos
        .Width = width
        .Height = height
        .MultiSelect = fmMultiSelectSingle
        .ColumnCount = 1
    End With
    Set AddListBox = lb
End Function

Private Sub btnBuscar_Click()
    On Error GoTo EH

    LoadResults

    Exit Sub
EH:
    MsgBox "Não foi possível executar a busca: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub lstResultados_Click()
    On Error GoTo EH

    Dim selectedId As String

    If mIsLoading Then Exit Sub
    If lstResultados.ListIndex < 0 Then Exit Sub

    selectedId = CStr(Nz(lstResultados.List(lstResultados.ListIndex, 0), ""))
    If Len(selectedId) = 0 Then Exit Sub

    LoadFornecedorById selectedId

    Exit Sub
EH:
    MsgBox "Não foi possível carregar o fornecedor selecionado: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnNovo_Click()
    On Error GoTo EH

    PrepareNewRecord

    Exit Sub
EH:
    MsgBox "Não foi possível iniciar um novo cadastro: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnLimpar_Click()
    On Error GoTo EH

    PrepareNewRecord

    Exit Sub
EH:
    MsgBox "Não foi possível limpar os campos: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnFechar_Click()
    On Error GoTo EH

    Unload Me

    Exit Sub
EH:
    MsgBox "Não foi possível fechar o formulário: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnInativar_Click()
    On Error GoTo EH

    Dim answer As VbMsgBoxResult

    If Len(Trim$(mCurrentId)) = 0 Then
        MsgBox "Selecione um fornecedor antes de inativar.", vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    answer = MsgBox("Confirma inativação do fornecedor " & mCurrentId & "?", vbYesNo + vbQuestion, "RRConsultoria")
    If answer <> vbYes Then Exit Sub

    Fornecedor_Inativar mCurrentId, "Inativado via frmCadFornecedor"
    MsgBox "Fornecedor inativado.", vbInformation, "RRConsultoria"

    PrepareNewRecord
    LoadResults

    Exit Sub
EH:
    MsgBox "Não foi possível inativar o fornecedor: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnSalvar_Click()
    On Error GoTo EH

    Dim dto As Object
    Dim newId As String

    If Not ValidateRequiredFields Then Exit Sub

    Set dto = BuildDtoFromForm
    newId = CStr(Nz(Fornecedor_Save(dto), ""))
    If Len(newId) = 0 Then Exit Sub

    MsgBox "Fornecedor salvo com sucesso.", vbInformation, "RRConsultoria"

    SetCurrentId newId
    LoadResults newId

    Exit Sub
EH:
    MsgBox "Não foi possível salvar o fornecedor: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Function ValidateRequiredFields() As Boolean
    On Error GoTo EH

    Dim razao As String
    Dim documento As String

    razao = Trim$(Nz(txtRazao.Text, ""))
    documento = OnlyDigits(Trim$(Nz(txtCNPJCPF.Text, "")))

    If Len(razao) = 0 Then
        MsgBox "Informe a razão social.", vbExclamation, "RRConsultoria"
        txtRazao.SetFocus
        Exit Function
    End If

    If Len(documento) = 0 Then
        MsgBox "Informe o CNPJ/CPF.", vbExclamation, "RRConsultoria"
        txtCNPJCPF.SetFocus
        Exit Function
    End If

    ValidateRequiredFields = True
    Exit Function
EH:
    MsgBox "Não foi possível validar os campos obrigatórios: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Private Function BuildDtoFromForm() As Object
    On Error GoTo EH

    Dim dto As Object

    Set dto = CreateObject("Scripting.Dictionary")

    dto("ID_Fornecedor") = Nz(mCurrentId, "")
    dto("Razao") = Trim$(Nz(txtRazao.Text, ""))
    dto("Fantasia") = Trim$(Nz(txtFantasia.Text, ""))
    dto("CNPJ_CPF") = OnlyDigits(Trim$(Nz(txtCNPJCPF.Text, "")))
    dto("IE_RG") = Trim$(Nz(txtIE.Text, ""))
    dto("IM") = Trim$(Nz(txtIM.Text, ""))
    dto("CNAE") = Trim$(Nz(txtCNAE.Text, ""))
    dto("End_Log") = Trim$(Nz(txtEndLog.Text, ""))
    dto("End_Num") = Trim$(Nz(txtEndNum.Text, ""))
    dto("End_Bairro") = Trim$(Nz(txtEndBairro.Text, ""))
    dto("Cidade") = Trim$(Nz(txtCidade.Text, ""))
    dto("UF") = UCase$(Trim$(Nz(txtUF.Text, "")))
    dto("CEP") = OnlyDigits(Trim$(Nz(txtCEP.Text, "")))
    dto("Contato") = Trim$(Nz(txtContato.Text, ""))
    dto("Telefone") = Trim$(Nz(txtTelefone.Text, ""))
    dto("Email") = Trim$(Nz(txtEmail.Text, ""))
    dto("CondPagPadrao") = Trim$(Nz(txtCondPag.Text, ""))
    dto("LimiteCredito") = ParseDouble(Nz(txtLimiteCredito.Text, "0"))

    Set BuildDtoFromForm = dto
    Exit Function
EH:
    MsgBox "Não foi possível montar os dados do fornecedor: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Private Sub LoadFornecedorById(ByVal supplierId As String)
    On Error GoTo EH

    Dim dto As Object

    If Len(Trim$(supplierId)) = 0 Then Exit Sub

    Set dto = Fornecedor_Get(supplierId)
    If dto Is Nothing Then Exit Sub

    mIsLoading = True

    txtRazao.Text = CStr(Nz(dto("Razao"), ""))
    txtFantasia.Text = CStr(Nz(dto("Fantasia"), ""))
    txtCNPJCPF.Text = CStr(Nz(dto("CNPJ_CPF"), ""))
    txtIE.Text = CStr(Nz(dto("IE_RG"), ""))
    txtIM.Text = CStr(Nz(dto("IM"), ""))
    txtCNAE.Text = CStr(Nz(dto("CNAE"), ""))
    txtEndLog.Text = CStr(Nz(dto("End_Log"), ""))
    txtEndNum.Text = CStr(Nz(dto("End_Num"), ""))
    txtEndBairro.Text = CStr(Nz(dto("End_Bairro"), ""))
    txtCidade.Text = CStr(Nz(dto("Cidade"), ""))
    txtUF.Text = CStr(Nz(dto("UF"), ""))
    txtCEP.Text = CStr(Nz(dto("CEP"), ""))
    txtContato.Text = CStr(Nz(dto("Contato"), ""))
    txtTelefone.Text = CStr(Nz(dto("Telefone"), ""))
    txtEmail.Text = CStr(Nz(dto("Email"), ""))
    txtCondPag.Text = CStr(Nz(dto("CondPagPadrao"), ""))
    txtLimiteCredito.Text = CStr(Nz(dto("LimiteCredito"), ""))

    SetCurrentId supplierId

    mIsLoading = False

    Exit Sub
EH:
    mIsLoading = False
    MsgBox "Não foi possível carregar os dados do fornecedor: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub PrepareNewRecord()
    On Error GoTo EH

    ClearFields
    SetCurrentId ""

    If Me.Visible Then
        If Not txtRazao Is Nothing Then
            txtRazao.SetFocus
        End If
    End If

    Exit Sub
EH:
    MsgBox "Não foi possível preparar um novo registro: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub ClearFields()
    On Error GoTo EH

    mIsLoading = True

    If Not txtRazao Is Nothing Then txtRazao.Text = ""
    If Not txtFantasia Is Nothing Then txtFantasia.Text = ""
    If Not txtCNPJCPF Is Nothing Then txtCNPJCPF.Text = ""
    If Not txtIE Is Nothing Then txtIE.Text = ""
    If Not txtIM Is Nothing Then txtIM.Text = ""
    If Not txtCNAE Is Nothing Then txtCNAE.Text = ""
    If Not txtEndLog Is Nothing Then txtEndLog.Text = ""
    If Not txtEndNum Is Nothing Then txtEndNum.Text = ""
    If Not txtEndBairro Is Nothing Then txtEndBairro.Text = ""
    If Not txtCidade Is Nothing Then txtCidade.Text = ""
    If Not txtUF Is Nothing Then txtUF.Text = ""
    If Not txtCEP Is Nothing Then txtCEP.Text = ""
    If Not txtContato Is Nothing Then txtContato.Text = ""
    If Not txtTelefone Is Nothing Then txtTelefone.Text = ""
    If Not txtEmail Is Nothing Then txtEmail.Text = ""
    If Not txtCondPag Is Nothing Then txtCondPag.Text = ""
    If Not txtLimiteCredito Is Nothing Then txtLimiteCredito.Text = ""

    mIsLoading = False

    Exit Sub
EH:
    mIsLoading = False
    MsgBox "Não foi possível limpar os campos do formulário: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub SetCurrentId(ByVal supplierId As String)
    On Error GoTo EH

    mCurrentId = Nz(supplierId, "")

    If Not lblIdValue Is Nothing Then
        If Len(mCurrentId) = 0 Then
            lblIdValue.Caption = "(novo)"
        Else
            lblIdValue.Caption = mCurrentId
        End If
    End If

    UpdateActionState

    Exit Sub
EH:
    MsgBox "Não foi possível atualizar o identificador atual: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub UpdateActionState()
    On Error GoTo EH

    If Not btnInativar Is Nothing Then
        btnInativar.Enabled = (Len(Trim$(mCurrentId)) > 0)
    End If

    Exit Sub
EH:
    MsgBox "Não foi possível atualizar os botões de ação: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub LoadResults(Optional ByVal selectId As String = "")
    On Error GoTo EH

    Dim results As Collection
    Dim arr() As Variant
    Dim rowDict As Object
    Dim i As Long
    Dim candidateId As String

    If lstResultados Is Nothing Then Exit Sub

    mIsLoading = True
    lstResultados.Clear

    Set results = Fornecedor_List(Nz(txtSearch.Text, ""))

    If Not results Is Nothing Then
        If results.Count > 0 Then
            ReDim arr(0 To results.Count - 1, 0 To 3)
            For i = 1 To results.Count
                Set rowDict = results(i)
                arr(i - 1, 0) = CStr(Nz(rowDict("ID_Fornecedor"), ""))
                arr(i - 1, 1) = CStr(Nz(rowDict("Razao"), ""))
                arr(i - 1, 2) = CStr(Nz(rowDict("Fantasia"), ""))
                arr(i - 1, 3) = CStr(Nz(rowDict("CNPJ_CPF"), ""))
            Next i
            lstResultados.List = arr
        End If
    End If

    mIsLoading = False

    candidateId = selectId
    If Len(candidateId) = 0 Then
        candidateId = Nz(mCurrentId, "")
    End If

    If Len(candidateId) > 0 Then
        If SelectListItemById(candidateId) Then
            LoadFornecedorById candidateId
            Exit Sub
        End If
    End If

    If lstResultados.ListCount > 0 Then
        If SelectListIndex(0) Then
            LoadFornecedorById CStr(Nz(lstResultados.List(0, 0), ""))
        End If
    Else
        PrepareNewRecord
    End If

    Exit Sub
EH:
    mIsLoading = False
    MsgBox "Não foi possível carregar a lista de fornecedores: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Function SelectListItemById(ByVal supplierId As String) As Boolean
    Dim i As Long

    If Len(supplierId) = 0 Then Exit Function
    If lstResultados Is Nothing Then Exit Function

    For i = 0 To lstResultados.ListCount - 1
        If StrComp(CStr(Nz(lstResultados.List(i, 0), "")), supplierId, vbTextCompare) = 0 Then
            SelectListIndex i
            SelectListItemById = True
            Exit For
        End If
    Next i
End Function

Private Function SelectListIndex(ByVal targetIndex As Long) As Boolean
    If lstResultados Is Nothing Then Exit Function
    If targetIndex < 0 Or targetIndex > lstResultados.ListCount - 1 Then Exit Function

    mIsLoading = True
    lstResultados.ListIndex = targetIndex
    mIsLoading = False

    SelectListIndex = True
End Function
