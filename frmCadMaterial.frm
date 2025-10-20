VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmCadMaterial
   Caption         =   "frmCadMaterial"
   ClientHeight    =   5400
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   9000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmCadMaterial"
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
Private txtGrupo As MSForms.TextBox
Private txtUM As MSForms.TextBox
Private txtNCM As MSForms.TextBox
Private txtCodFabricante As MSForms.TextBox
Private txtFornPadrao As MSForms.TextBox
Private txtCustoMedio As MSForms.TextBox
Private txtLeadTime As MSForms.TextBox
Private txtMultiploCompra As MSForms.TextBox
Private txtLocEnd As MSForms.TextBox
Private txtLocCol As MSForms.TextBox
Private txtLocPran As MSForms.TextBox
Private txtEstoqueMin As MSForms.TextBox
Private txtEstoqueMax As MSForms.TextBox
Private txtValidade As MSForms.TextBox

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

    Me.Caption = "Cadastro de Materiais"
    Me.Width = 760
    Me.Height = 500

    BuildLayout
    PrepareNewRecord
    LoadResults

    Exit Sub
EH:
    MsgBox "Não foi possível preparar a tela de materiais: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub BuildLayout()
    On Error GoTo EH

    Dim rightLeft As Single
    Dim topPos As Single
    Dim bottomButtonsTop As Single
    Dim col1Left As Single
    Dim col2Left As Single
    Dim col1Width As Single
    Dim col2Width As Single

    rightLeft = LEFT_PANE_WIDTH + (2 * MARGIN)
    topPos = MARGIN

    col1Left = rightLeft
    col1Width = 230
    col2Left = col1Left + col1Width + MARGIN
    col2Width = 170

    ' --- Área de busca e resultados ---
    AddLabel "lblSearch", "Buscar", MARGIN, topPos, LEFT_PANE_WIDTH - (2 * MARGIN)
    Set txtSearch = AddTextBox("txtSearch", MARGIN, topPos + LABEL_HEIGHT + 2, LEFT_PANE_WIDTH - (3 * MARGIN) - 60)
    txtSearch.Text = ""

    Set btnBuscar = AddButton("btnBuscar", "Buscar", txtSearch.Left + txtSearch.Width + MARGIN, txtSearch.Top, 60, INPUT_HEIGHT)

    topPos = txtSearch.Top + INPUT_HEIGHT + ROW_SPACING
    Set lstResultados = AddListBox("lstResultados", MARGIN, topPos, LEFT_PANE_WIDTH - (2 * MARGIN), Me.InsideHeight - topPos - (3 * MARGIN))
    lstResultados.ColumnCount = 5
    lstResultados.ColumnHeads = False
    lstResultados.ColumnWidths = "80 pt;180 pt;120 pt;60 pt;60 pt"
    lstResultados.BoundColumn = 1

    ' --- Campo de identificação ---
    AddLabel "lblCodigo", "Código", rightLeft, MARGIN, 60
    Set lblIdValue = AddLabelControl("lblIdValue", "(novo)", rightLeft + 70, MARGIN, 150)

    topPos = MARGIN + LABEL_HEIGHT + ROW_SPACING

    ' --- Campos principais ---
    AddLabel "lblDescricao", "Descrição", col1Left, topPos, col1Width + col2Width + MARGIN
    Set txtDescricao = AddTextBox("txtDescricao", col1Left, topPos + LABEL_HEIGHT + 2, col1Width + col2Width + MARGIN)

    topPos = txtDescricao.Top + INPUT_HEIGHT + ROW_SPACING
    AddLabel "lblGrupo", "Grupo", col1Left, topPos, col1Width
    Set txtGrupo = AddTextBox("txtGrupo", col1Left, topPos + LABEL_HEIGHT + 2, col1Width)

    AddLabelControl "lblUM", "UM", col2Left, topPos, col2Width
    Set txtUM = AddTextBox("txtUM", col2Left, topPos + LABEL_HEIGHT + 2, col2Width)

    topPos = txtGrupo.Top + INPUT_HEIGHT + ROW_SPACING
    AddLabel "lblNCM", "NCM", col1Left, topPos, col1Width
    Set txtNCM = AddTextBox("txtNCM", col1Left, topPos + LABEL_HEIGHT + 2, col1Width)

    AddLabelControl "lblCodFab", "Cód. Fabricante", col2Left, topPos, col2Width
    Set txtCodFabricante = AddTextBox("txtCodFabricante", col2Left, topPos + LABEL_HEIGHT + 2, col2Width)

    topPos = txtNCM.Top + INPUT_HEIGHT + ROW_SPACING
    AddLabel "lblFornPadrao", "Fornecedor Padrão", col1Left, topPos, col1Width + col2Width + MARGIN
    Set txtFornPadrao = AddTextBox("txtFornPadrao", col1Left, topPos + LABEL_HEIGHT + 2, col1Width + col2Width + MARGIN)

    topPos = txtFornPadrao.Top + INPUT_HEIGHT + ROW_SPACING
    AddLabel "lblCustoMedio", "Custo Médio", col1Left, topPos, col1Width
    Set txtCustoMedio = AddTextBox("txtCustoMedio", col1Left, topPos + LABEL_HEIGHT + 2, col1Width)
    txtCustoMedio.TextAlign = fmTextAlignRight

    AddLabelControl "lblLeadTime", "Lead Time (dias)", col2Left, topPos, col2Width
    Set txtLeadTime = AddTextBox("txtLeadTime", col2Left, topPos + LABEL_HEIGHT + 2, col2Width)
    txtLeadTime.TextAlign = fmTextAlignRight

    topPos = txtCustoMedio.Top + INPUT_HEIGHT + ROW_SPACING
    AddLabel "lblMultiplo", "Múltiplo Compra", col1Left, topPos, col1Width
    Set txtMultiploCompra = AddTextBox("txtMultiploCompra", col1Left, topPos + LABEL_HEIGHT + 2, col1Width)
    txtMultiploCompra.TextAlign = fmTextAlignRight

    AddLabelControl "lblValidade", "Validade", col2Left, topPos, col2Width
    Set txtValidade = AddTextBox("txtValidade", col2Left, topPos + LABEL_HEIGHT + 2, col2Width)

    topPos = txtMultiploCompra.Top + INPUT_HEIGHT + ROW_SPACING
    AddLabel "lblLocEnd", "Local End.", col1Left, topPos, col1Width
    Set txtLocEnd = AddTextBox("txtLocEnd", col1Left, topPos + LABEL_HEIGHT + 2, col1Width)

    AddLabelControl "lblLocCol", "Local Col.", col2Left, topPos, col2Width
    Set txtLocCol = AddTextBox("txtLocCol", col2Left, topPos + LABEL_HEIGHT + 2, col2Width)

    topPos = txtLocEnd.Top + INPUT_HEIGHT + ROW_SPACING
    AddLabel "lblLocPran", "Local Pran.", col1Left, topPos, col1Width
    Set txtLocPran = AddTextBox("txtLocPran", col1Left, topPos + LABEL_HEIGHT + 2, col1Width)

    AddLabelControl "lblEstoqueMin", "Estoque Mín.", col2Left, topPos, col2Width
    Set txtEstoqueMin = AddTextBox("txtEstoqueMin", col2Left, topPos + LABEL_HEIGHT + 2, col2Width)
    txtEstoqueMin.TextAlign = fmTextAlignRight

    topPos = txtLocPran.Top + INPUT_HEIGHT + ROW_SPACING
    AddLabel "lblEstoqueMax", "Estoque Máx.", col1Left, topPos, col1Width
    Set txtEstoqueMax = AddTextBox("txtEstoqueMax", col1Left, topPos + LABEL_HEIGHT + 2, col1Width)
    txtEstoqueMax.TextAlign = fmTextAlignRight

    bottomButtonsTop = Me.InsideHeight - INPUT_HEIGHT - (2 * MARGIN)

    Set btnNovo = AddButton("btnNovo", "Novo", rightLeft, bottomButtonsTop, 70, INPUT_HEIGHT)
    Set btnSalvar = AddButton("btnSalvar", "Salvar", btnNovo.Left + btnNovo.Width + MARGIN, bottomButtonsTop, 70, INPUT_HEIGHT)
    Set btnInativar = AddButton("btnInativar", "Inativar", btnSalvar.Left + btnSalvar.Width + MARGIN, bottomButtonsTop, 70, INPUT_HEIGHT)
    Set btnLimpar = AddButton("btnLimpar", "Limpar", btnInativar.Left + btnInativar.Width + MARGIN, bottomButtonsTop, 70, INPUT_HEIGHT)
    Set btnFechar = AddButton("btnFechar", "Fechar", btnLimpar.Left + btnLimpar.Width + MARGIN, bottomButtonsTop, 70, INPUT_HEIGHT)

    Exit Sub
EH:
    MsgBox "Não foi possível montar a interface de materiais: " & Err.Description, vbExclamation, "RRConsultoria"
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

    LoadMaterialById selectedId

    Exit Sub
EH:
    MsgBox "Não foi possível carregar o material selecionado: " & Err.Description, vbExclamation, "RRConsultoria"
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
        MsgBox "Selecione um material antes de inativar.", vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    answer = MsgBox("Confirma inativação do material " & mCurrentId & "?", vbYesNo + vbQuestion, "RRConsultoria")
    If answer <> vbYes Then Exit Sub

    Material_Inativar mCurrentId, "Inativado via frmCadMaterial"
    MsgBox "Material inativado.", vbInformation, "RRConsultoria"

    PrepareNewRecord
    LoadResults

    Exit Sub
EH:
    MsgBox "Não foi possível inativar o material: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnSalvar_Click()
    On Error GoTo EH

    Dim dto As Object
    Dim newId As String

    If Not ValidateRequiredFields Then Exit Sub

    Set dto = BuildDtoFromForm
    newId = CStr(Nz(Material_Save(dto), ""))
    If Len(newId) = 0 Then Exit Sub

    MsgBox "Material salvo com sucesso.", vbInformation, "RRConsultoria"

    SetCurrentId newId
    LoadResults newId

    Exit Sub
EH:
    MsgBox "Não foi possível salvar o material: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Function ValidateRequiredFields() As Boolean
    On Error GoTo EH

    Dim descricao As String
    Dim unidade As String

    descricao = Trim$(Nz(txtDescricao.Text, ""))
    If Len(descricao) = 0 Then
        MsgBox "Informe a descrição do material.", vbExclamation, "RRConsultoria"
        txtDescricao.SetFocus
        Exit Function
    End If

    unidade = Trim$(Nz(txtUM.Text, ""))
    If Len(unidade) = 0 Then
        MsgBox "Informe a unidade de medida.", vbExclamation, "RRConsultoria"
        txtUM.SetFocus
        Exit Function
    End If

    If Not ValidateNumericField(txtCustoMedio, "custo médio") Then Exit Function
    If Not ValidateNumericField(txtLeadTime, "lead time") Then Exit Function
    If Not ValidateNumericField(txtMultiploCompra, "múltiplo de compra") Then Exit Function
    If Not ValidateNumericField(txtEstoqueMin, "estoque mínimo", True) Then Exit Function
    If Not ValidateNumericField(txtEstoqueMax, "estoque máximo", True) Then Exit Function

    ValidateRequiredFields = True
    Exit Function
EH:
    MsgBox "Não foi possível validar os campos obrigatórios: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Private Function ValidateNumericField(ByVal txt As MSForms.TextBox, ByVal fieldLabel As String, Optional ByVal preventNegative As Boolean = False) As Boolean
    Dim valueText As String
    Dim numericValue As Double

    ValidateNumericField = False
    valueText = Trim$(Nz(txt.Text, ""))

    If Len(valueText) = 0 Then
        ValidateNumericField = True
        Exit Function
    End If

    If Not IsNumericText(valueText) Then
        MsgBox "Informe um valor numérico válido para " & fieldLabel & ".", vbExclamation, "RRConsultoria"
        txt.SetFocus
        Exit Function
    End If

    numericValue = ParseDouble(valueText)
    If preventNegative Then
        If numericValue < 0 Then
            MsgBox "O valor informado para " & fieldLabel & " não pode ser negativo.", vbExclamation, "RRConsultoria"
            txt.SetFocus
            Exit Function
        End If
    End If

    ValidateNumericField = True
End Function

Private Function BuildDtoFromForm() As Object
    On Error GoTo EH

    Dim dto As Object

    Set dto = CreateObject("Scripting.Dictionary")

    dto("ID_Material") = Nz(mCurrentId, "")
    dto("Descricao") = Trim$(Nz(txtDescricao.Text, ""))
    dto("Grupo") = Trim$(Nz(txtGrupo.Text, ""))
    dto("UM") = Trim$(Nz(txtUM.Text, ""))
    dto("NCM") = Trim$(Nz(txtNCM.Text, ""))
    dto("CodFabricante") = Trim$(Nz(txtCodFabricante.Text, ""))
    dto("FornPadrao") = Trim$(Nz(txtFornPadrao.Text, ""))
    dto("CustoMedio") = ParseDouble(Nz(txtCustoMedio.Text, "0"))
    dto("LeadTimeDias") = ParseDouble(Nz(txtLeadTime.Text, "0"))
    dto("MultiploCompra") = ParseDouble(Nz(txtMultiploCompra.Text, "0"))
    dto("Loc_End") = Trim$(Nz(txtLocEnd.Text, ""))
    dto("Loc_Col") = Trim$(Nz(txtLocCol.Text, ""))
    dto("Loc_Pran") = Trim$(Nz(txtLocPran.Text, ""))
    dto("EstoqueMin") = Trim$(Nz(txtEstoqueMin.Text, ""))
    dto("EstoqueMax") = Trim$(Nz(txtEstoqueMax.Text, ""))
    dto("Validade") = Trim$(Nz(txtValidade.Text, ""))

    Set BuildDtoFromForm = dto
    Exit Function
EH:
    MsgBox "Não foi possível montar os dados do material: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Private Sub LoadMaterialById(ByVal materialId As String)
    On Error GoTo EH

    Dim dto As Object

    If Len(Trim$(materialId)) = 0 Then Exit Sub

    Set dto = Material_Get(materialId)
    If dto Is Nothing Then Exit Sub

    mIsLoading = True

    txtDescricao.Text = CStr(Nz(dto("Descricao"), ""))
    txtGrupo.Text = CStr(Nz(dto("Grupo"), ""))
    txtUM.Text = CStr(Nz(dto("UM"), ""))
    txtNCM.Text = CStr(Nz(dto("NCM"), ""))
    txtCodFabricante.Text = CStr(Nz(dto("CodFabricante"), ""))
    txtFornPadrao.Text = CStr(Nz(dto("FornPadrao"), ""))
    txtCustoMedio.Text = CStr(Nz(dto("CustoMedio"), ""))
    txtLeadTime.Text = CStr(Nz(dto("LeadTimeDias"), ""))
    txtMultiploCompra.Text = CStr(Nz(dto("MultiploCompra"), ""))
    txtLocEnd.Text = CStr(Nz(dto("Loc_End"), ""))
    txtLocCol.Text = CStr(Nz(dto("Loc_Col"), ""))
    txtLocPran.Text = CStr(Nz(dto("Loc_Pran"), ""))
    txtEstoqueMin.Text = CStr(Nz(dto("EstoqueMin"), ""))
    txtEstoqueMax.Text = CStr(Nz(dto("EstoqueMax"), ""))
    txtValidade.Text = CStr(Nz(dto("Validade"), ""))

    SetCurrentId materialId

    mIsLoading = False

    Exit Sub
EH:
    mIsLoading = False
    MsgBox "Não foi possível carregar os dados do material: " & Err.Description, vbExclamation, "RRConsultoria"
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
    If Not txtGrupo Is Nothing Then txtGrupo.Text = ""
    If Not txtUM Is Nothing Then txtUM.Text = ""
    If Not txtNCM Is Nothing Then txtNCM.Text = ""
    If Not txtCodFabricante Is Nothing Then txtCodFabricante.Text = ""
    If Not txtFornPadrao Is Nothing Then txtFornPadrao.Text = ""
    If Not txtCustoMedio Is Nothing Then txtCustoMedio.Text = ""
    If Not txtLeadTime Is Nothing Then txtLeadTime.Text = ""
    If Not txtMultiploCompra Is Nothing Then txtMultiploCompra.Text = ""
    If Not txtLocEnd Is Nothing Then txtLocEnd.Text = ""
    If Not txtLocCol Is Nothing Then txtLocCol.Text = ""
    If Not txtLocPran Is Nothing Then txtLocPran.Text = ""
    If Not txtEstoqueMin Is Nothing Then txtEstoqueMin.Text = ""
    If Not txtEstoqueMax Is Nothing Then txtEstoqueMax.Text = ""
    If Not txtValidade Is Nothing Then txtValidade.Text = ""

    mIsLoading = False

    Exit Sub
EH:
    mIsLoading = False
    MsgBox "Não foi possível limpar os campos do formulário: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub SetCurrentId(ByVal materialId As String)
    On Error GoTo EH

    mCurrentId = Nz(materialId, "")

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

    Set results = Material_List(Nz(txtSearch.Text, ""))

    If Not results Is Nothing Then
        If results.Count > 0 Then
            ReDim arr(0 To results.Count - 1, 0 To 4)
            For i = 1 To results.Count
                Set rowDict = results(i)
                arr(i - 1, 0) = CStr(Nz(rowDict("ID_Material"), ""))
                arr(i - 1, 1) = CStr(Nz(rowDict("Descricao"), ""))
                arr(i - 1, 2) = CStr(Nz(rowDict("Grupo"), ""))
                arr(i - 1, 3) = CStr(Nz(rowDict("UM"), ""))
                arr(i - 1, 4) = FxYesNo(CoerceToBool(rowDict("Ativo"), True))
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
            LoadMaterialById candidateId
            Exit Sub
        End If
    End If

    If lstResultados.ListCount > 0 Then
        If SelectListIndex(0) Then
            LoadMaterialById CStr(Nz(lstResultados.List(0, 0), ""))
        End If
    Else
        PrepareNewRecord
    End If

    Exit Sub
EH:
    mIsLoading = False
    MsgBox "Não foi possível carregar a lista de materiais: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Function SelectListItemById(ByVal materialId As String) As Boolean
    Dim i As Long

    If Len(materialId) = 0 Then Exit Function
    If lstResultados Is Nothing Then Exit Function

    For i = 0 To lstResultados.ListCount - 1
        If StrComp(CStr(Nz(lstResultados.List(i, 0), "")), materialId, vbTextCompare) = 0 Then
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

Private Function IsNumericText(ByVal textValue As String) As Boolean
    Dim normalized As String

    normalized = Replace(textValue, " ", vbNullString)
    normalized = Replace(normalized, ".", vbNullString)
    normalized = Replace(normalized, ",", ".")

    IsNumericText = IsNumeric(normalized)
End Function

Private Function CoerceToBool(ByVal value As Variant, ByVal defaultValue As Boolean) As Boolean
    On Error GoTo EH

    If IsNull(value) Or IsEmpty(value) Then
        CoerceToBool = defaultValue
    ElseIf VarType(value) = vbString Then
        If Len(Trim$(CStr(value))) = 0 Then
            CoerceToBool = defaultValue
        Else
            CoerceToBool = CBool(value)
        End If
    Else
        CoerceToBool = CBool(value)
    End If

    Exit Function
EH:
    CoerceToBool = defaultValue
End Function

