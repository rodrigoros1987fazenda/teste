VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmPagar
   Caption         =   "frmPagar"
   ClientHeight    =   5200
   ClientLeft      =   45
   ClientTop       =   360
   ClientWidth     =   8000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmPagar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MARGIN As Long = 12
Private Const CTRL_HEIGHT As Long = 20
Private Const LABEL_HEIGHT As Long = 14

Private cmbFiltroCategoria As MSForms.ComboBox
Private cmbFiltroStatus As MSForms.ComboBox
Private txtFiltroIni As MSForms.TextBox
Private txtFiltroFim As MSForms.TextBox
Private WithEvents btnFiltrar As MSForms.CommandButton
Private lstTitulos As MSForms.ListBox

Private txtFornecedor As MSForms.TextBox
Private txtEmissao As MSForms.TextBox
Private txtVencimento As MSForms.TextBox
Private txtValor As MSForms.TextBox
Private txtCategoria As MSForms.TextBox
Private txtCentroCusto As MSForms.TextBox
Private txtForma As MSForms.TextBox
Private txtCompetencia As MSForms.TextBox
Private cmbStatus As MSForms.ComboBox

Private WithEvents btnNovo As MSForms.CommandButton
Private WithEvents btnSalvar As MSForms.CommandButton
Private WithEvents btnBaixar As MSForms.CommandButton
Private WithEvents btnCancelar As MSForms.CommandButton
Private WithEvents btnFechar As MSForms.CommandButton

Private mCurrentId As String

Private Sub UserForm_Initialize()
    On Error GoTo EH

    Dim lbl As MSForms.Label
    Dim rightX As Single
    Dim y As Single
    Dim paneWidth As Single

    paneWidth = 360

    Set lbl = AddLabel("lblFiltroCat", "Categoria", MARGIN, MARGIN)
    Set cmbFiltroCategoria = Me.Controls.Add("Forms.ComboBox.1", "cmbFiltroCategoria")
    With cmbFiltroCategoria
        .Left = lbl.Left
        .Top = lbl.Top + LABEL_HEIGHT
        .Width = paneWidth - (2 * MARGIN)
        .AddItem "Todas"
        .AddItem "FIXA"
        .AddItem "VARIAVEL"
        .ListIndex = 0
    End With

    Set lbl = AddLabel("lblFiltroStatus", "Status", MARGIN, cmbFiltroCategoria.Top + CTRL_HEIGHT + MARGIN)
    Set cmbFiltroStatus = Me.Controls.Add("Forms.ComboBox.1", "cmbFiltroStatus")
    With cmbFiltroStatus
        .Left = lbl.Left
        .Top = lbl.Top + LABEL_HEIGHT
        .Width = paneWidth - (2 * MARGIN)
        .AddItem "Todos"
        .AddItem "A_VENCER"
        .AddItem "VENCIDO"
        .AddItem "PAGO"
        .AddItem "CANCELADO"
        .ListIndex = 0
    End With

    Set lbl = AddLabel("lblFiltroIni", "Data inicial", MARGIN, cmbFiltroStatus.Top + CTRL_HEIGHT + MARGIN)
    Set txtFiltroIni = AddTextbox("txtFiltroIni", lbl.Left, lbl.Top + LABEL_HEIGHT, paneWidth - (2 * MARGIN))

    Set lbl = AddLabel("lblFiltroFim", "Data final", MARGIN, txtFiltroIni.Top + CTRL_HEIGHT + MARGIN)
    Set txtFiltroFim = AddTextbox("txtFiltroFim", lbl.Left, lbl.Top + LABEL_HEIGHT, paneWidth - (2 * MARGIN))

    Set btnFiltrar = AddButton("btnFiltrar", "Aplicar Filtro", MARGIN, txtFiltroFim.Top + CTRL_HEIGHT + (MARGIN / 2))

    Set lstTitulos = Me.Controls.Add("Forms.ListBox.1", "lstTitulos")
    With lstTitulos
        .Left = MARGIN
        .Top = btnFiltrar.Top + CTRL_HEIGHT + MARGIN
        .Width = paneWidth - (2 * MARGIN)
        .Height = Me.InsideHeight - .Top - MARGIN
        .ColumnCount = 5
        .ColumnWidths = "70 pt;140 pt;80 pt;80 pt;70 pt"
    End With

    rightX = paneWidth + (2 * MARGIN)
    y = MARGIN

    Set lbl = AddLabel("lblFornecedor", "Fornecedor", rightX, y)
    y = y + LABEL_HEIGHT
    Set txtFornecedor = AddTextbox("txtFornecedor", rightX, y, 280)
    y = y + CTRL_HEIGHT + MARGIN

    Set lbl = AddLabel("lblEmissao", "Emissão", rightX, y)
    y = y + LABEL_HEIGHT
    Set txtEmissao = AddTextbox("txtEmissao", rightX, y, 120)
    y = y + CTRL_HEIGHT + MARGIN

    Set lbl = AddLabel("lblVenc", "Vencimento", rightX, y)
    y = y + LABEL_HEIGHT
    Set txtVencimento = AddTextbox("txtVencimento", rightX, y, 120)
    y = y + CTRL_HEIGHT + MARGIN

    Set lbl = AddLabel("lblValor", "Valor", rightX, y)
    y = y + LABEL_HEIGHT
    Set txtValor = AddTextbox("txtValor", rightX, y, 120)
    y = y + CTRL_HEIGHT + MARGIN

    Set lbl = AddLabel("lblCategoria", "Categoria", rightX, y)
    y = y + LABEL_HEIGHT
    Set txtCategoria = AddTextbox("txtCategoria", rightX, y, 160)
    y = y + CTRL_HEIGHT + MARGIN

    Set lbl = AddLabel("lblCentroCusto", "Centro de Custo", rightX, y)
    y = y + LABEL_HEIGHT
    Set txtCentroCusto = AddTextbox("txtCentroCusto", rightX, y, 160)
    y = y + CTRL_HEIGHT + MARGIN

    Set lbl = AddLabel("lblForma", "Forma", rightX, y)
    y = y + LABEL_HEIGHT
    Set txtForma = AddTextbox("txtForma", rightX, y, 160)
    y = y + CTRL_HEIGHT + MARGIN

    Set lbl = AddLabel("lblCompet", "Competência", rightX, y)
    y = y + LABEL_HEIGHT
    Set txtCompetencia = AddTextbox("txtCompetencia", rightX, y, 160)
    y = y + CTRL_HEIGHT + MARGIN

    Set lbl = AddLabel("lblStatusEdit", "Status", rightX, y)
    y = y + LABEL_HEIGHT
    Set cmbStatus = Me.Controls.Add("Forms.ComboBox.1", "cmbStatus")
    With cmbStatus
        .Left = rightX
        .Top = y
        .Width = 160
        .AddItem "A_VENCER"
        .AddItem "VENCIDO"
        .AddItem "PAGO"
        .AddItem "CANCELADO"
        .ListIndex = 0
    End With

    Set btnNovo = AddButton("btnNovo", "Novo", rightX, Me.InsideHeight - 60)
    Set btnSalvar = AddButton("btnSalvar", "Salvar", rightX + 90, Me.InsideHeight - 60)
    Set btnBaixar = AddButton("btnBaixar", "Baixar", rightX + 180, Me.InsideHeight - 60)
    Set btnCancelar = AddButton("btnCancelar", "Cancelar", rightX + 270, Me.InsideHeight - 60)
    Set btnFechar = AddButton("btnFechar", "Fechar", rightX + 390, Me.InsideHeight - 60)

    CarregarTitulos
    LimparCampos True

    Exit Sub
EH:
    MsgBox "Erro ao iniciar o formulário Pagar: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Function AddLabel(ByVal name As String, ByVal caption As String, ByVal leftPos As Single, ByVal topPos As Single) As MSForms.Label
    Dim lbl As MSForms.Label
    Set lbl = Me.Controls.Add("Forms.Label.1", name)
    With lbl
        .Caption = caption
        .Left = leftPos
        .Top = topPos
        .Width = 220
        .Height = LABEL_HEIGHT
    End With
    Set AddLabel = lbl
End Function

Private Function AddTextbox(ByVal name As String, ByVal leftPos As Single, ByVal topPos As Single, ByVal widthVal As Single) As MSForms.TextBox
    Dim txt As MSForms.TextBox
    Set txt = Me.Controls.Add("Forms.TextBox.1", name)
    With txt
        .Left = leftPos
        .Top = topPos
        .Width = widthVal
        .Height = CTRL_HEIGHT
    End With
    Set AddTextbox = txt
End Function

Private Function AddButton(ByVal name As String, ByVal caption As String, ByVal leftPos As Single, ByVal topPos As Single) As MSForms.CommandButton
    Dim btn As MSForms.CommandButton
    Set btn = Me.Controls.Add("Forms.CommandButton.1", name)
    With btn
        .Caption = caption
        .Left = leftPos
        .Top = topPos
        .Width = 90
        .Height = 26
    End With
    Set AddButton = btn
End Function

Private Sub btnFiltrar_Click()
    CarregarTitulos
End Sub

Private Sub CarregarTitulos()
    On Error GoTo EH

    Dim categoriaFilter As String
    Dim statusFilter As String
    Dim dtIni As Date
    Dim dtFim As Date
    Dim hasIni As Boolean
    Dim hasFim As Boolean
    Dim itens As Collection
    Dim item As Object
    Dim idx As Long
    Dim venc As Variant
    Dim categoria As String

    categoriaFilter = UCase$(Nz(cmbFiltroCategoria.Value, ""))
    statusFilter = UCase$(Nz(cmbFiltroStatus.Value, ""))
    dtIni = ParseDate(txtFiltroIni.Text)
    dtFim = ParseDate(txtFiltroFim.Text)
    hasIni = (dtIni > 0)
    hasFim = (dtFim > 0)

    Set itens = Pag_ListByStatus(statusFilter)

    lstTitulos.Clear

    For idx = 1 To itens.Count
        Set item = itens(idx)
        categoria = UCase$(Nz(item("Categoria"), vbNullString))
        If (categoriaFilter = "TODAS" Or categoriaFilter = "" Or categoriaFilter = categoria) Then
            venc = Nz(item("Vencimento"), vbNullString)
            If (Not hasIni Or (IsDate(venc) And CDate(venc) >= dtIni)) And _
               (Not hasFim Or (IsDate(venc) And CDate(venc) <= dtFim)) Then
                lstTitulos.AddItem Nz(item("ID_Pag"), "")
                lstTitulos.List(lstTitulos.ListCount - 1, 1) = Nz(item("Fornecedor"), "")
                lstTitulos.List(lstTitulos.ListCount - 1, 2) = FormatDateForList(Nz(item("Vencimento"), vbNullString))
                lstTitulos.List(lstTitulos.ListCount - 1, 3) = FormatNumberForList(Nz(item("Valor"), 0#))
                lstTitulos.List(lstTitulos.ListCount - 1, 4) = Nz(item("Status"), "")
            End If
        End If
    Next idx

    Exit Sub
EH:
    MsgBox "Não foi possível carregar os títulos a pagar: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Function FormatDateForList(ByVal v As Variant) As String
    If IsDate(v) Then
        FormatDateForList = Format$(CDate(v), "dd/mm")
    Else
        FormatDateForList = ""
    End If
End Function

Private Function FormatDateForEdit(ByVal v As Variant) As String
    If IsDate(v) Then
        FormatDateForEdit = Format$(CDate(v), "dd/mm/yyyy")
    Else
        FormatDateForEdit = ""
    End If
End Function

Private Function FormatNumberForList(ByVal v As Variant) As String
    FormatNumberForList = Format$(ParseDouble(Nz(v, 0#)), "#,##0.00")
End Function

Private Function FormatNumberForEdit(ByVal v As Variant) As String
    FormatNumberForEdit = Format$(ParseDouble(Nz(v, 0#)), "#,##0.00")
End Function

Private Sub lstTitulos_Click()
    On Error GoTo EH

    Dim idx As Long
    Dim id As String
    Dim dto As Object

    idx = lstTitulos.ListIndex
    If idx < 0 Then Exit Sub

    id = Nz(lstTitulos.List(idx, 0), "")
    If Len(id) = 0 Then Exit Sub

    Set dto = Pag_Get(id)
    If dto Is Nothing Then Exit Sub

    mCurrentId = id
    txtFornecedor.Text = Nz(dto("Fornecedor"), "")
    txtEmissao.Text = FormatDateForEdit(Nz(dto("Emissao"), vbNullString))
    txtVencimento.Text = FormatDateForEdit(Nz(dto("Vencimento"), vbNullString))
    txtValor.Text = FormatNumberForEdit(Nz(dto("Valor"), 0#))
    txtCategoria.Text = Nz(dto("Categoria"), "")
    txtCentroCusto.Text = Nz(dto("CentroCusto"), "")
    txtForma.Text = Nz(dto("Forma"), "")
    txtCompetencia.Text = Nz(dto("Competencia"), "")
    cmbStatus.Value = Nz(dto("Status"), "A_VENCER")

    Exit Sub
EH:
    MsgBox "Não foi possível carregar o título selecionado: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnNovo_Click()
    LimparCampos True
End Sub

Private Sub LimparCampos(Optional ByVal resetStatus As Boolean = False)
    mCurrentId = vbNullString
    txtFornecedor.Text = vbNullString
    txtEmissao.Text = vbNullString
    txtVencimento.Text = vbNullString
    txtValor.Text = vbNullString
    txtCategoria.Text = vbNullString
    txtCentroCusto.Text = vbNullString
    txtForma.Text = vbNullString
    txtCompetencia.Text = vbNullString
    If Not cmbStatus Is Nothing Then
        If cmbStatus.ListCount > 0 Then cmbStatus.Value = "A_VENCER"
    End If
End Sub

Private Sub btnSalvar_Click()
    On Error GoTo EH

    Dim dto As Object
    Dim emissao As Date
    Dim venc As Date
    Dim valor As Double
    Dim id As String

    If Len(Trim$(txtFornecedor.Text)) = 0 Then
        MsgBox "Informe o fornecedor.", vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    venc = ParseDate(txtVencimento.Text)
    If venc = 0 Then
        MsgBox "Informe uma data de vencimento válida.", vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    valor = ParseDouble(txtValor.Text)
    If valor <= 0 Then
        MsgBox "Informe um valor maior que zero.", vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    emissao = ParseDate(txtEmissao.Text)

    Set dto = CreateObject("Scripting.Dictionary")
    dto("ID_Pag") = mCurrentId
    dto("Fornecedor") = txtFornecedor.Text
    If emissao > 0 Then
        dto("Emissao") = emissao
    Else
        dto("Emissao") = vbNullString
    End If
    dto("Vencimento") = venc
    dto("Valor") = valor
    dto("Categoria") = txtCategoria.Text
    dto("CentroCusto") = txtCentroCusto.Text
    dto("Forma") = txtForma.Text
    dto("Competencia") = txtCompetencia.Text
    dto("Status") = Nz(cmbStatus.Value, "A_VENCER")

    id = Pag_Save(dto)
    mCurrentId = id

    MsgBox "Título salvo com sucesso (" & id & ").", vbInformation, "RRConsultoria"
    CarregarTitulos
    Exit Sub
EH:
    MsgBox "Não foi possível salvar o título: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnBaixar_Click()
    On Error GoTo EH

    Dim dataStr As String
    Dim valorStr As String
    Dim formaStr As String
    Dim dtPgto As Date
    Dim valorPgto As Double

    If Len(mCurrentId) = 0 Then
        MsgBox "Selecione um título primeiro.", vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    dataStr = InputBox("Informe a data de pagamento (dd/mm/aaaa):", "Baixar título", Format$(Date, "dd/mm/yyyy"))
    dtPgto = ParseDate(dataStr)
    If dtPgto = 0 Then
        MsgBox "Data inválida.", vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    valorStr = InputBox("Valor pago (deixe em branco para usar o valor integral):", "Baixar título", txtValor.Text)
    If Len(Trim$(valorStr)) > 0 Then
        valorPgto = ParseDouble(valorStr)
        If valorPgto <= 0 Then
            MsgBox "Valor inválido.", vbExclamation, "RRConsultoria"
            Exit Sub
        End If
    Else
        valorPgto = -1
    End If

    formaStr = InputBox("Forma de pagamento:", "Baixar título", Nz(txtForma.Text, "DINHEIRO"))
    If Len(Trim$(formaStr)) = 0 Then formaStr = "DINHEIRO"

    Pag_Baixar mCurrentId, dtPgto, valorPgto, formaStr
    CarregarTitulos
    LimparCampos

    Exit Sub
EH:
    MsgBox "Não foi possível baixar o título: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnCancelar_Click()
    On Error GoTo EH

    Dim motivo As String

    If Len(mCurrentId) = 0 Then
        MsgBox "Selecione um título primeiro.", vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    If MsgBox("Deseja realmente cancelar este título?", vbQuestion + vbYesNo, "RRConsultoria") <> vbYes Then Exit Sub

    motivo = InputBox("Informe um motivo (opcional):", "Cancelar título")
    Pag_Cancelar mCurrentId, motivo
    CarregarTitulos
    LimparCampos

    Exit Sub
EH:
    MsgBox "Não foi possível cancelar o título: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnFechar_Click()
    Unload Me
End Sub
