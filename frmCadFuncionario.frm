VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmCadFuncionario
   Caption         =   "frmCadFuncionario"
   ClientHeight    =   5400
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   9000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmCadFuncionario"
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

Private txtNome As MSForms.TextBox
Private txtCPF As MSForms.TextBox
Private txtMatricula As MSForms.TextBox
Private txtSetor As MSForms.TextBox
Private txtCargo As MSForms.TextBox
Private txtTurno As MSForms.TextBox
Private txtSalario As MSForms.TextBox
Private txtCustoHora As MSForms.TextBox
Private txtCentroCusto As MSForms.TextBox
Private txtAdmissao As MSForms.TextBox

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

    Me.Caption = "Cadastro de Funcionários"
    Me.Width = 760
    Me.Height = 520

    BuildLayout
    PrepareNewRecord
    LoadResults

    Exit Sub
EH:
    MsgBox "Não foi possível preparar a tela de funcionários: " & Err.Description, vbExclamation, "RRConsultoria"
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
    lstResultados.ColumnWidths = "80 pt;180 pt;120 pt;120 pt"
    lstResultados.BoundColumn = 1

    ' --- Campo de identificação ---
    AddLabel "lblCodigo", "Código", rightLeft, MARGIN, 60
    Set lblIdValue = AddLabelControl("lblIdValue", "(novo)", rightLeft + 70, MARGIN, 150)

    topPos = MARGIN + LABEL_HEIGHT + ROW_SPACING

    ' --- Campos principais ---
    AddLabel "lblNome", "Nome", rightLeft, topPos, 120
    Set txtNome = AddTextBox("txtNome", rightLeft, topPos + LABEL_HEIGHT + 2, 260)

    topPos = txtNome.Top + INPUT_HEIGHT + ROW_SPACING
    AddLabel "lblCPF", "CPF", rightLeft, topPos, 120
    Set txtCPF = AddTextBox("txtCPF", rightLeft, topPos + LABEL_HEIGHT + 2, 160)
    txtCPF.MaxLength = 14

    Set txtMatricula = AddTextBox("txtMatricula", rightLeft + 170, topPos + LABEL_HEIGHT + 2, 120)
    AddLabelControl "lblMatricula", "Matrícula", rightLeft + 170, topPos, 120

    topPos = txtCPF.Top + INPUT_HEIGHT + ROW_SPACING
    AddLabel "lblSetor", "Setor", rightLeft, topPos, 120
    Set txtSetor = AddTextBox("txtSetor", rightLeft, topPos + LABEL_HEIGHT + 2, 160)

    Set txtCargo = AddTextBox("txtCargo", rightLeft + 170, topPos + LABEL_HEIGHT + 2, 150)
    AddLabelControl "lblCargo", "Cargo", rightLeft + 170, topPos, 150

    topPos = txtSetor.Top + INPUT_HEIGHT + ROW_SPACING
    AddLabel "lblTurno", "Turno", rightLeft, topPos, 120
    Set txtTurno = AddTextBox("txtTurno", rightLeft, topPos + LABEL_HEIGHT + 2, 120)

    Set txtCentroCusto = AddTextBox("txtCentroCusto", rightLeft + 130, topPos + LABEL_HEIGHT + 2, 190)
    AddLabelControl "lblCentroCusto", "Centro de Custo", rightLeft + 130, topPos, 190

    topPos = txtTurno.Top + INPUT_HEIGHT + ROW_SPACING
    AddLabel "lblSalario", "Salário Mensal", rightLeft, topPos, 140
    Set txtSalario = AddTextBox("txtSalario", rightLeft, topPos + LABEL_HEIGHT + 2, 120)
    txtSalario.TextAlign = fmTextAlignRight

    Set txtCustoHora = AddTextBox("txtCustoHora", rightLeft + 130, topPos + LABEL_HEIGHT + 2, 120)
    txtCustoHora.TextAlign = fmTextAlignRight
    AddLabelControl "lblCustoHora", "Custo Hora", rightLeft + 130, topPos, 120

    topPos = txtSalario.Top + INPUT_HEIGHT + ROW_SPACING
    AddLabel "lblAdmissao", "Admissão", rightLeft, topPos, 120
    Set txtAdmissao = AddTextBox("txtAdmissao", rightLeft, topPos + LABEL_HEIGHT + 2, 120)

    ' --- Botões ---
    bottomButtonsTop = Me.InsideHeight - INPUT_HEIGHT - (2 * MARGIN)

    Set btnNovo = AddButton("btnNovo", "Novo", rightLeft, bottomButtonsTop, 60, INPUT_HEIGHT)
    Set btnSalvar = AddButton("btnSalvar", "Salvar", btnNovo.Left + btnNovo.Width + MARGIN, bottomButtonsTop, 70, INPUT_HEIGHT)
    Set btnInativar = AddButton("btnInativar", "Inativar", btnSalvar.Left + btnSalvar.Width + MARGIN, bottomButtonsTop, 70, INPUT_HEIGHT)
    Set btnLimpar = AddButton("btnLimpar", "Limpar", btnInativar.Left + btnInativar.Width + MARGIN, bottomButtonsTop, 70, INPUT_HEIGHT)
    Set btnFechar = AddButton("btnFechar", "Fechar", btnLimpar.Left + btnLimpar.Width + MARGIN, bottomButtonsTop, 70, INPUT_HEIGHT)

    Exit Sub
EH:
    MsgBox "Não foi possível montar a interface de funcionários: " & Err.Description, vbExclamation, "RRConsultoria"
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

    LoadFuncionarioById selectedId

    Exit Sub
EH:
    MsgBox "Não foi possível carregar o funcionário selecionado: " & Err.Description, vbExclamation, "RRConsultoria"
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
        MsgBox "Selecione um funcionário antes de inativar.", vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    answer = MsgBox("Confirma inativação do funcionário " & mCurrentId & "?", vbYesNo + vbQuestion, "RRConsultoria")
    If answer <> vbYes Then Exit Sub

    Funcionario_Inativar mCurrentId, "Inativado via frmCadFuncionario"
    MsgBox "Funcionário inativado.", vbInformation, "RRConsultoria"

    PrepareNewRecord
    LoadResults

    Exit Sub
EH:
    MsgBox "Não foi possível inativar o funcionário: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnSalvar_Click()
    On Error GoTo EH

    Dim dto As Object
    Dim newId As String

    If Not ValidateRequiredFields Then Exit Sub

    Set dto = BuildDtoFromForm
    newId = CStr(Nz(Funcionario_Save(dto), ""))
    If Len(newId) = 0 Then Exit Sub

    MsgBox "Funcionário salvo com sucesso.", vbInformation, "RRConsultoria"

    SetCurrentId newId
    LoadResults newId

    Exit Sub
EH:
    MsgBox "Não foi possível salvar o funcionário: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Function ValidateRequiredFields() As Boolean
    On Error GoTo EH

    Dim nome As String
    Dim documento As String

    nome = Trim$(Nz(txtNome.Text, ""))
    documento = OnlyDigits(Trim$(Nz(txtCPF.Text, "")))

    If Len(nome) = 0 Then
        MsgBox "Informe o nome do funcionário.", vbExclamation, "RRConsultoria"
        txtNome.SetFocus
        Exit Function
    End If

    If Len(documento) = 0 Then
        MsgBox "Informe o CPF.", vbExclamation, "RRConsultoria"
        txtCPF.SetFocus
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
    Dim salarioTexto As String
    Dim custoHoraTexto As String

    Set dto = CreateObject("Scripting.Dictionary")

    dto("ID_Func") = Nz(mCurrentId, "")
    dto("Nome") = Trim$(Nz(txtNome.Text, ""))
    dto("CPF") = OnlyDigits(Trim$(Nz(txtCPF.Text, "")))
    dto("Matricula") = Trim$(Nz(txtMatricula.Text, ""))
    dto("Setor") = Trim$(Nz(txtSetor.Text, ""))
    dto("Cargo") = Trim$(Nz(txtCargo.Text, ""))
    dto("Turno") = Trim$(Nz(txtTurno.Text, ""))

    salarioTexto = Trim$(Nz(txtSalario.Text, ""))
    If Len(salarioTexto) = 0 Then
        dto("SalarioMensal") = 0
    Else
        dto("SalarioMensal") = ParseDouble(salarioTexto)
    End If

    custoHoraTexto = Trim$(Nz(txtCustoHora.Text, ""))
    If Len(custoHoraTexto) = 0 Then
        dto("CustoHora") = ""
    Else
        dto("CustoHora") = ParseDouble(custoHoraTexto)
    End If

    dto("CentroCusto") = Trim$(Nz(txtCentroCusto.Text, ""))
    dto("Admissao") = Trim$(Nz(txtAdmissao.Text, ""))

    Set BuildDtoFromForm = dto
    Exit Function
EH:
    MsgBox "Não foi possível montar os dados do funcionário: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Private Sub LoadFuncionarioById(ByVal funcionarioId As String)
    On Error GoTo EH

    Dim dto As Object
    Dim admValue As Variant

    If Len(Trim$(funcionarioId)) = 0 Then Exit Sub

    Set dto = Funcionario_Get(funcionarioId)
    If dto Is Nothing Then Exit Sub

    mIsLoading = True

    txtNome.Text = CStr(Nz(dto("Nome"), ""))
    txtCPF.Text = CStr(Nz(dto("CPF"), ""))
    txtMatricula.Text = CStr(Nz(dto("Matricula"), ""))
    txtSetor.Text = CStr(Nz(dto("Setor"), ""))
    txtCargo.Text = CStr(Nz(dto("Cargo"), ""))
    txtTurno.Text = CStr(Nz(dto("Turno"), ""))
    txtSalario.Text = CStr(Nz(dto("SalarioMensal"), ""))
    txtCustoHora.Text = CStr(Nz(dto("CustoHora"), ""))
    txtCentroCusto.Text = CStr(Nz(dto("CentroCusto"), ""))

    admValue = Nz(dto("Admissao"), "")
    If IsDate(admValue) Then
        txtAdmissao.Text = Format$(CDate(admValue), "dd/mm/yyyy")
    Else
        txtAdmissao.Text = CStr(admValue)
    End If

    SetCurrentId funcionarioId

    mIsLoading = False

    Exit Sub
EH:
    mIsLoading = False
    MsgBox "Não foi possível carregar os dados do funcionário: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub PrepareNewRecord()
    On Error GoTo EH

    ClearFields
    SetCurrentId ""

    If Me.Visible Then
        If Not txtNome Is Nothing Then
            txtNome.SetFocus
        End If
    End If

    Exit Sub
EH:
    MsgBox "Não foi possível preparar um novo registro: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub ClearFields()
    On Error GoTo EH

    mIsLoading = True

    If Not txtNome Is Nothing Then txtNome.Text = ""
    If Not txtCPF Is Nothing Then txtCPF.Text = ""
    If Not txtMatricula Is Nothing Then txtMatricula.Text = ""
    If Not txtSetor Is Nothing Then txtSetor.Text = ""
    If Not txtCargo Is Nothing Then txtCargo.Text = ""
    If Not txtTurno Is Nothing Then txtTurno.Text = ""
    If Not txtSalario Is Nothing Then txtSalario.Text = ""
    If Not txtCustoHora Is Nothing Then txtCustoHora.Text = ""
    If Not txtCentroCusto Is Nothing Then txtCentroCusto.Text = ""
    If Not txtAdmissao Is Nothing Then txtAdmissao.Text = ""

    mIsLoading = False

    Exit Sub
EH:
    mIsLoading = False
    MsgBox "Não foi possível limpar os campos do formulário: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub SetCurrentId(ByVal funcionarioId As String)
    On Error GoTo EH

    mCurrentId = Nz(funcionarioId, "")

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

    Set results = Funcionario_List(Nz(txtSearch.Text, ""))

    If Not results Is Nothing Then
        If results.Count > 0 Then
            ReDim arr(0 To results.Count - 1, 0 To 3)
            For i = 1 To results.Count
                Set rowDict = results(i)
                arr(i - 1, 0) = CStr(Nz(rowDict("ID_Func"), ""))
                arr(i - 1, 1) = CStr(Nz(rowDict("Nome"), ""))
                arr(i - 1, 2) = CStr(Nz(rowDict("CPF"), ""))
                arr(i - 1, 3) = CStr(Nz(rowDict("Setor"), ""))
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
            LoadFuncionarioById candidateId
            Exit Sub
        End If
    End If

    If lstResultados.ListCount > 0 Then
        If SelectListIndex(0) Then
            LoadFuncionarioById CStr(Nz(lstResultados.List(0, 0), ""))
        End If
    Else
        PrepareNewRecord
    End If

    Exit Sub
EH:
    mIsLoading = False
    MsgBox "Não foi possível carregar a lista de funcionários: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Function SelectListItemById(ByVal funcionarioId As String) As Boolean
    Dim i As Long

    If Len(funcionarioId) = 0 Then Exit Function
    If lstResultados Is Nothing Then Exit Function

    For i = 0 To lstResultados.ListCount - 1
        If StrComp(CStr(Nz(lstResultados.List(i, 0), "")), funcionarioId, vbTextCompare) = 0 Then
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
