VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmCadMaquina
   Caption         =   "frmCadMaquina"
   ClientHeight    =   5400
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   9000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmCadMaquina"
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

Private txtDescricao As MSForms.TextBox
Private txtSetor As MSForms.TextBox
Private txtCustoHora As MSForms.TextBox
Private txtCapacidade As MSForms.TextBox
Private txtTag As MSForms.TextBox
Private txtSituacao As MSForms.TextBox
Private txtCentroTrabalho As MSForms.TextBox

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

    Me.Caption = "Cadastro de Máquinas"
    Me.Width = 720
    Me.Height = 480

    BuildLayout
    PrepareNewRecord
    LoadResults

    Exit Sub
EH:
    MsgBox "Não foi possível preparar a tela de máquinas: " & Err.Description, vbExclamation, "RRConsultoria"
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
    lstResultados.ColumnWidths = "80 pt;200 pt;120 pt;100 pt"
    lstResultados.BoundColumn = 1

    ' --- Campo de identificação ---
    AddLabel "lblCodigo", "Código", rightLeft, MARGIN, 60
    Set lblIdValue = AddLabelControl("lblIdValue", "(novo)", rightLeft + 70, MARGIN, 150)

    topPos = MARGIN + LABEL_HEIGHT + ROW_SPACING

    ' --- Campos principais ---
    AddLabel "lblDescricao", "Descrição", rightLeft, topPos, 120
    Set txtDescricao = AddTextBox("txtDescricao", rightLeft, topPos + LABEL_HEIGHT + 2, 260)

    topPos = txtDescricao.Top + INPUT_HEIGHT + ROW_SPACING
    AddLabel "lblSetor", "Setor", rightLeft, topPos, 120
    Set txtSetor = AddTextBox("txtSetor", rightLeft, topPos + LABEL_HEIGHT + 2, 180)

    topPos = txtSetor.Top + INPUT_HEIGHT + ROW_SPACING
    AddLabel "lblCustoHora", "Custo Hora", rightLeft, topPos, 120
    Set txtCustoHora = AddTextBox("txtCustoHora", rightLeft, topPos + LABEL_HEIGHT + 2, 120)
    txtCustoHora.TextAlign = fmTextAlignRight

    Set txtCapacidade = AddTextBox("txtCapacidade", rightLeft + 130, topPos + LABEL_HEIGHT + 2, 120)
    txtCapacidade.TextAlign = fmTextAlignRight
    AddLabelControl "lblCapacidade", "Capacidade", rightLeft + 130, topPos, 120

    topPos = txtCustoHora.Top + INPUT_HEIGHT + ROW_SPACING
    AddLabel "lblTag", "Tag Patrimonial", rightLeft, topPos, 140
    Set txtTag = AddTextBox("txtTag", rightLeft, topPos + LABEL_HEIGHT + 2, 180)

    topPos = txtTag.Top + INPUT_HEIGHT + ROW_SPACING
    AddLabel "lblSituacao", "Situação", rightLeft, topPos, 120
    Set txtSituacao = AddTextBox("txtSituacao", rightLeft, topPos + LABEL_HEIGHT + 2, 180)

    topPos = txtSituacao.Top + INPUT_HEIGHT + ROW_SPACING
    AddLabel "lblCentro", "Centro de Trabalho", rightLeft, topPos, 150
    Set txtCentroTrabalho = AddTextBox("txtCentroTrabalho", rightLeft, topPos + LABEL_HEIGHT + 2, 200)

    ' --- Botões ---
    bottomButtonsTop = Me.InsideHeight - INPUT_HEIGHT - (2 * MARGIN)

    Set btnNovo = AddButton("btnNovo", "Novo", rightLeft, bottomButtonsTop, 60, INPUT_HEIGHT)
    Set btnSalvar = AddButton("btnSalvar", "Salvar", btnNovo.Left + btnNovo.Width + MARGIN, bottomButtonsTop, 70, INPUT_HEIGHT)
    Set btnInativar = AddButton("btnInativar", "Inativar", btnSalvar.Left + btnSalvar.Width + MARGIN, bottomButtonsTop, 70, INPUT_HEIGHT)
    Set btnLimpar = AddButton("btnLimpar", "Limpar", btnInativar.Left + btnInativar.Width + MARGIN, bottomButtonsTop, 70, INPUT_HEIGHT)
    Set btnFechar = AddButton("btnFechar", "Fechar", btnLimpar.Left + btnLimpar.Width + MARGIN, bottomButtonsTop, 70, INPUT_HEIGHT)

    Exit Sub
EH:
    MsgBox "Não foi possível montar a interface de máquinas: " & Err.Description, vbExclamation, "RRConsultoria"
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

    LoadMaquinaById selectedId

    Exit Sub
EH:
    MsgBox "Não foi possível carregar a máquina selecionada: " & Err.Description, vbExclamation, "RRConsultoria"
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
        MsgBox "Selecione uma máquina antes de inativar.", vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    answer = MsgBox("Confirma inativação da máquina " & mCurrentId & "?", vbYesNo + vbQuestion, "RRConsultoria")
    If answer <> vbYes Then Exit Sub

    Maquina_Inativar mCurrentId, "Inativado via frmCadMaquina"
    MsgBox "Máquina inativada.", vbInformation, "RRConsultoria"

    PrepareNewRecord
    LoadResults

    Exit Sub
EH:
    MsgBox "Não foi possível inativar a máquina: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnSalvar_Click()
    On Error GoTo EH

    Dim dto As Object
    Dim newId As String

    If Not ValidateRequiredFields Then Exit Sub

    Set dto = BuildDtoFromForm
    newId = CStr(Nz(Maquina_Save(dto), ""))
    If Len(newId) = 0 Then Exit Sub

    MsgBox "Máquina salva com sucesso.", vbInformation, "RRConsultoria"

    SetCurrentId newId
    LoadResults newId

    Exit Sub
EH:
    MsgBox "Não foi possível salvar a máquina: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Function ValidateRequiredFields() As Boolean
    On Error GoTo EH

    Dim descricao As String
    Dim custoTexto As String
    Dim normalized As String

    descricao = Trim$(Nz(txtDescricao.Text, ""))
    If Len(descricao) = 0 Then
        MsgBox "Informe a descrição da máquina.", vbExclamation, "RRConsultoria"
        txtDescricao.SetFocus
        Exit Function
    End If

    custoTexto = Trim$(Nz(txtCustoHora.Text, ""))
    If Len(custoTexto) > 0 Then
        normalized = Replace(custoTexto, " ", vbNullString)
        normalized = Replace(normalized, ".", vbNullString)
        normalized = Replace(normalized, ",", ".")
        If Not IsNumeric(normalized) Then
            MsgBox "Informe um valor numérico válido para o custo hora.", vbExclamation, "RRConsultoria"
            txtCustoHora.SetFocus
            Exit Function
        End If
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

    dto("ID_Maq") = Nz(mCurrentId, "")
    dto("Descricao") = Trim$(Nz(txtDescricao.Text, ""))
    dto("Setor") = Trim$(Nz(txtSetor.Text, ""))
    dto("CustoHora") = ParseDouble(Nz(txtCustoHora.Text, "0"))
    dto("CapacidadeNominal") = Trim$(Nz(txtCapacidade.Text, ""))
    dto("TagPatrimonial") = Trim$(Nz(txtTag.Text, ""))
    dto("Situacao") = Trim$(Nz(txtSituacao.Text, ""))
    dto("CentroTrabalho") = Trim$(Nz(txtCentroTrabalho.Text, ""))

    Set BuildDtoFromForm = dto
    Exit Function
EH:
    MsgBox "Não foi possível montar os dados da máquina: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Private Sub LoadMaquinaById(ByVal machineId As String)
    On Error GoTo EH

    Dim dto As Object

    If Len(Trim$(machineId)) = 0 Then Exit Sub

    Set dto = Maquina_Get(machineId)
    If dto Is Nothing Then Exit Sub

    mIsLoading = True

    txtDescricao.Text = CStr(Nz(dto("Descricao"), ""))
    txtSetor.Text = CStr(Nz(dto("Setor"), ""))
    txtCustoHora.Text = CStr(Nz(dto("CustoHora"), ""))
    txtCapacidade.Text = CStr(Nz(dto("CapacidadeNominal"), ""))
    txtTag.Text = CStr(Nz(dto("TagPatrimonial"), ""))
    txtSituacao.Text = CStr(Nz(dto("Situacao"), ""))
    txtCentroTrabalho.Text = CStr(Nz(dto("CentroTrabalho"), ""))

    SetCurrentId machineId

    mIsLoading = False

    Exit Sub
EH:
    mIsLoading = False
    MsgBox "Não foi possível carregar os dados da máquina: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub PrepareNewRecord()
    On Error GoTo EH

    ClearFields
    SetCurrentId ""

    If Me.Visible Then
        If Not txtDescricao Is Nothing Then
            txtDescricao.SetFocus
        End If
    End If

    Exit Sub
EH:
    MsgBox "Não foi possível preparar um novo registro: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub ClearFields()
    On Error GoTo EH

    mIsLoading = True

    If Not txtDescricao Is Nothing Then txtDescricao.Text = ""
    If Not txtSetor Is Nothing Then txtSetor.Text = ""
    If Not txtCustoHora Is Nothing Then txtCustoHora.Text = ""
    If Not txtCapacidade Is Nothing Then txtCapacidade.Text = ""
    If Not txtTag Is Nothing Then txtTag.Text = ""
    If Not txtSituacao Is Nothing Then txtSituacao.Text = ""
    If Not txtCentroTrabalho Is Nothing Then txtCentroTrabalho.Text = ""

    mIsLoading = False

    Exit Sub
EH:
    mIsLoading = False
    MsgBox "Não foi possível limpar os campos do formulário: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub SetCurrentId(ByVal machineId As String)
    On Error GoTo EH

    mCurrentId = Nz(machineId, "")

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

    Set results = Maquina_List(Nz(txtSearch.Text, ""))

    If Not results Is Nothing Then
        If results.Count > 0 Then
            ReDim arr(0 To results.Count - 1, 0 To 3)
            For i = 1 To results.Count
                Set rowDict = results(i)
                arr(i - 1, 0) = CStr(Nz(rowDict("ID_Maq"), ""))
                arr(i - 1, 1) = CStr(Nz(rowDict("Descricao"), ""))
                arr(i - 1, 2) = CStr(Nz(rowDict("Setor"), ""))
                arr(i - 1, 3) = CStr(Nz(rowDict("Situacao"), ""))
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
            LoadMaquinaById candidateId
            Exit Sub
        End If
    End If

    If lstResultados.ListCount > 0 Then
        If SelectListIndex(0) Then
            LoadMaquinaById CStr(Nz(lstResultados.List(0, 0), ""))
        End If
    Else
        PrepareNewRecord
    End If

    Exit Sub
EH:
    mIsLoading = False
    MsgBox "Não foi possível carregar a lista de máquinas: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Function SelectListItemById(ByVal machineId As String) As Boolean
    Dim i As Long

    If Len(machineId) = 0 Then Exit Function
    If lstResultados Is Nothing Then Exit Function

    For i = 0 To lstResultados.ListCount - 1
        If StrComp(CStr(Nz(lstResultados.List(i, 0), "")), machineId, vbTextCompare) = 0 Then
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
