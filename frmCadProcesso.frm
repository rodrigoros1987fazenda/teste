VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmCadProcesso 
   Caption         =   "frmCadProcesso"
   ClientHeight    =   5200
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   9000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmCadProcesso"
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
Private txtSeqPadrao As MSForms.TextBox
Private txtObs As MSForms.TextBox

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

    Me.Caption = "Cadastro de Processos"
    Me.Width = 640
    Me.Height = 420

    BuildLayout
    PrepareNewRecord
    LoadResults

    Exit Sub
EH:
    MsgBox "Não foi possível preparar a tela de processos: " & Err.Description, vbExclamation, "RRConsultoria"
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
    lstResultados.ColumnCount = 3
    lstResultados.ColumnHeads = False
    lstResultados.ColumnWidths = "90 pt;160 pt;80 pt"
    lstResultados.BoundColumn = 1

    ' --- Campo de identificação ---
    AddLabel "lblCodigo", "Código", rightLeft, MARGIN, 60
    Set lblIdValue = AddLabelControl("lblIdValue", "(novo)", rightLeft + 70, MARGIN, 150)

    topPos = MARGIN + LABEL_HEIGHT + ROW_SPACING

    ' --- Campos principais ---
    AddLabel "lblDescricao", "Descrição", rightLeft, topPos, 120
    Set txtDescricao = AddTextBox("txtDescricao", rightLeft, topPos + LABEL_HEIGHT + 2, 260)

    topPos = txtDescricao.Top + INPUT_HEIGHT + ROW_SPACING
    AddLabel "lblSeqPadrao", "Sequência Padrão", rightLeft, topPos, 120
    Set txtSeqPadrao = AddTextBox("txtSeqPadrao", rightLeft, topPos + LABEL_HEIGHT + 2, 120)
    txtSeqPadrao.TextAlign = fmTextAlignRight

    topPos = txtSeqPadrao.Top + INPUT_HEIGHT + ROW_SPACING
    AddLabel "lblObs", "Observações", rightLeft, topPos, 120
    Set txtObs = AddTextBox("txtObs", rightLeft, topPos + LABEL_HEIGHT + 2, 260)
    txtObs.Height = 100
    txtObs.MultiLine = True
    txtObs.EnterKeyBehavior = True
    txtObs.ScrollBars = fmScrollBarsVertical

    ' --- Botões ---
    bottomButtonsTop = Me.InsideHeight - INPUT_HEIGHT - (2 * MARGIN)

    Set btnNovo = AddButton("btnNovo", "Novo", rightLeft, bottomButtonsTop, 60, INPUT_HEIGHT)
    Set btnSalvar = AddButton("btnSalvar", "Salvar", btnNovo.Left + btnNovo.Width + MARGIN, bottomButtonsTop, 70, INPUT_HEIGHT)
    Set btnInativar = AddButton("btnInativar", "Inativar", btnSalvar.Left + btnSalvar.Width + MARGIN, bottomButtonsTop, 70, INPUT_HEIGHT)
    Set btnLimpar = AddButton("btnLimpar", "Limpar", btnInativar.Left + btnInativar.Width + MARGIN, bottomButtonsTop, 70, INPUT_HEIGHT)
    Set btnFechar = AddButton("btnFechar", "Fechar", btnLimpar.Left + btnLimpar.Width + MARGIN, bottomButtonsTop, 70, INPUT_HEIGHT)

    Exit Sub
EH:
    MsgBox "Não foi possível montar a interface de processos: " & Err.Description, vbExclamation, "RRConsultoria"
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

    LoadProcessoById selectedId

    Exit Sub
EH:
    MsgBox "Não foi possível carregar o processo selecionado: " & Err.Description, vbExclamation, "RRConsultoria"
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
        MsgBox "Selecione um processo antes de inativar.", vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    answer = MsgBox("Confirma inativação do processo " & mCurrentId & "?", vbYesNo + vbQuestion, "RRConsultoria")
    If answer <> vbYes Then Exit Sub

    Processo_Inativar mCurrentId, "Inativado via frmCadProcesso"
    MsgBox "Processo inativado.", vbInformation, "RRConsultoria"

    PrepareNewRecord
    LoadResults

    Exit Sub
EH:
    MsgBox "Não foi possível inativar o processo: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnSalvar_Click()
    On Error GoTo EH

    Dim dto As Object
    Dim newId As String

    If Not ValidateRequiredFields Then Exit Sub

    Set dto = BuildDtoFromForm
    newId = CStr(Nz(Processo_Save(dto), ""))
    If Len(newId) = 0 Then Exit Sub

    MsgBox "Processo salvo com sucesso.", vbInformation, "RRConsultoria"

    SetCurrentId newId
    LoadResults newId

    Exit Sub
EH:
    MsgBox "Não foi possível salvar o processo: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Function ValidateRequiredFields() As Boolean
    On Error GoTo EH

    Dim descricao As String
    Dim seqTexto As String
    Dim normalized As String

    descricao = Trim$(Nz(txtDescricao.Text, ""))
    If Len(descricao) = 0 Then
        MsgBox "Informe a descrição do processo.", vbExclamation, "RRConsultoria"
        txtDescricao.SetFocus
        Exit Function
    End If

    seqTexto = Trim$(Nz(txtSeqPadrao.Text, ""))
    If Len(seqTexto) > 0 Then
        normalized = Replace(seqTexto, " ", vbNullString)
        normalized = Replace(normalized, ".", vbNullString)
        normalized = Replace(normalized, ",", ".")
        If Not IsNumeric(normalized) Then
            MsgBox "Informe um valor numérico válido para a sequência padrão.", vbExclamation, "RRConsultoria"
            txtSeqPadrao.SetFocus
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

    dto("ID_Processo") = Nz(mCurrentId, "")
    dto("Descricao") = Trim$(Nz(txtDescricao.Text, ""))
    dto("SeqPadrao") = ParseDouble(Nz(txtSeqPadrao.Text, "0"))
    dto("Obs") = Trim$(Nz(txtObs.Text, ""))

    Set BuildDtoFromForm = dto
    Exit Function
EH:
    MsgBox "Não foi possível montar os dados do processo: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Private Sub LoadProcessoById(ByVal processoId As String)
    On Error GoTo EH

    Dim dto As Object

    If Len(Trim$(processoId)) = 0 Then Exit Sub

    Set dto = Processo_Get(processoId)
    If dto Is Nothing Then Exit Sub

    mIsLoading = True

    txtDescricao.Text = CStr(Nz(dto("Descricao"), ""))
    txtSeqPadrao.Text = CStr(Nz(dto("SeqPadrao"), ""))
    txtObs.Text = CStr(Nz(dto("Obs"), ""))

    SetCurrentId processoId

    mIsLoading = False

    Exit Sub
EH:
    mIsLoading = False
    MsgBox "Não foi possível carregar os dados do processo: " & Err.Description, vbExclamation, "RRConsultoria"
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
    If Not txtSeqPadrao Is Nothing Then txtSeqPadrao.Text = ""
    If Not txtObs Is Nothing Then txtObs.Text = ""

    mIsLoading = False

    Exit Sub
EH:
    mIsLoading = False
    MsgBox "Não foi possível limpar os campos do formulário: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub SetCurrentId(ByVal processoId As String)
    On Error GoTo EH

    mCurrentId = Nz(processoId, "")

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

    Set results = Processo_List(Nz(txtSearch.Text, ""))

    If Not results Is Nothing Then
        If results.Count > 0 Then
            ReDim arr(0 To results.Count - 1, 0 To 2)
            For i = 1 To results.Count
                Set rowDict = results(i)
                arr(i - 1, 0) = CStr(Nz(rowDict("ID_Processo"), ""))
                arr(i - 1, 1) = CStr(Nz(rowDict("Descricao"), ""))
                arr(i - 1, 2) = CStr(Nz(rowDict("SeqPadrao"), ""))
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
            LoadProcessoById candidateId
            Exit Sub
        End If
    End If

    If lstResultados.ListCount > 0 Then
        If SelectListIndex(0) Then
            LoadProcessoById CStr(Nz(lstResultados.List(0, 0), ""))
        End If
    Else
        PrepareNewRecord
    End If

    Exit Sub
EH:
    mIsLoading = False
    MsgBox "Não foi possível carregar a lista de processos: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Function SelectListItemById(ByVal processoId As String) As Boolean
    Dim i As Long

    If Len(processoId) = 0 Then Exit Function
    If lstResultados Is Nothing Then Exit Function

    For i = 0 To lstResultados.ListCount - 1
        If StrComp(CStr(Nz(lstResultados.List(i, 0), "")), processoId, vbTextCompare) = 0 Then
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

