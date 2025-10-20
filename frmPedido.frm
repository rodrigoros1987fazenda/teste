VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmPedido 
   Caption         =   "frmPedido"
   ClientHeight    =   5100
   ClientLeft      =   45
   ClientTop       =   360
   ClientWidth     =   7800
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmPedido"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MARGIN As Long = 12
Private Const CTRL_HEIGHT As Long = 20
Private Const LABEL_HEIGHT As Long = 14

Private txtCliente As MSForms.TextBox
Private txtDescricao As MSForms.TextBox
Private cmbTipo As MSForms.ComboBox
Private txtPreco As MSForms.TextBox
Private txtPrazo As MSForms.TextBox
Private txtObs As MSForms.TextBox
Private lstPedidos As MSForms.ListBox
Private WithEvents btnSalvar As MSForms.CommandButton
Private WithEvents btnConverter As MSForms.CommandButton
Private WithEvents btnFechar As MSForms.CommandButton
Private WithEvents btnNovo As MSForms.CommandButton

Private mCurrentId As String

Private Sub UserForm_Initialize()
    Dim leftPaneWidth As Single
    Dim x As Single
    Dim y As Single
    Dim lbl As MSForms.Label

    leftPaneWidth = 320

    Set lstPedidos = Me.Controls.Add("Forms.ListBox.1", "lstPedidos")
    With lstPedidos
        .Left = MARGIN
        .Top = MARGIN
        .Width = leftPaneWidth - (2 * MARGIN)
        .Height = Me.Height - 2 * MARGIN - 60
        .ColumnCount = 3
        .ColumnWidths = "80 pt;140 pt;80 pt"
    End With

    x = leftPaneWidth + (2 * MARGIN)
    y = MARGIN

    Set lbl = AddLabel("lblCliente", "Cliente (ID ou Nome)", x, y)
    y = y + LABEL_HEIGHT
    Set txtCliente = AddTextbox("txtCliente", x, y, 260)
    y = y + CTRL_HEIGHT + MARGIN

    Set lbl = AddLabel("lblDescricao", "Descrição", x, y)
    y = y + LABEL_HEIGHT
    Set txtDescricao = AddTextbox("txtDescricao", x, y, 300)
    y = y + CTRL_HEIGHT + MARGIN

    Set lbl = AddLabel("lblTipo", "Tipo", x, y)
    y = y + LABEL_HEIGHT
    Set cmbTipo = Me.Controls.Add("Forms.ComboBox.1", "cmbTipo")
    With cmbTipo
        .Left = x
        .Top = y
        .Width = 150
        .AddItem "Produto"
        .AddItem "Servico"
        .ListIndex = 0
    End With
    y = y + CTRL_HEIGHT + MARGIN

    Set lbl = AddLabel("lblPreco", "Preço Pedido", x, y)
    y = y + LABEL_HEIGHT
    Set txtPreco = AddTextbox("txtPreco", x, y, 120)
    y = y + CTRL_HEIGHT + MARGIN

    Set lbl = AddLabel("lblPrazo", "Prazo", x, y)
    y = y + LABEL_HEIGHT
    Set txtPrazo = AddTextbox("txtPrazo", x, y, 180)
    y = y + CTRL_HEIGHT + MARGIN

    Set lbl = AddLabel("lblObs", "Observações", x, y)
    y = y + LABEL_HEIGHT
    Set txtObs = Me.Controls.Add("Forms.TextBox.1", "txtObs")
    With txtObs
        .Left = x
        .Top = y
        .Width = 360
        .Height = 120
        .MultiLine = True
    End With

    Set btnNovo = AddButton("btnNovo", "Novo", x, Me.InsideHeight - 60)
    Set btnSalvar = AddButton("btnSalvar", "Salvar", x + 90, Me.InsideHeight - 60)
    Set btnConverter = AddButton("btnConverter", "Converter p/ OS", x + 180, Me.InsideHeight - 60)
    Set btnFechar = AddButton("btnFechar", "Fechar", x + 330, Me.InsideHeight - 60)

    AtualizarTipo
    CarregarPedidos
End Sub

Private Function AddLabel(ByVal name As String, ByVal caption As String, ByVal leftPos As Single, ByVal topPos As Single) As MSForms.Label
    Dim lbl As MSForms.Label
    Set lbl = Me.Controls.Add("Forms.Label.1", name)
    With lbl
        .Caption = caption
        .Left = leftPos
        .Top = topPos
        .Height = LABEL_HEIGHT
        .Width = 200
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
        .Width = 120
        .Height = 26
    End With
    Set AddButton = btn
End Function

Private Sub cmbTipo_Change()
    AtualizarTipo
End Sub

Private Sub AtualizarTipo()
    Dim tipo As String
    tipo = UCase$(Nz(cmbTipo.Value, ""))
    txtPreco.Enabled = (tipo = "PRODUTO")
End Sub

Private Sub lstPedidos_Click()
    Dim idx As Long
    idx = lstPedidos.ListIndex
    If idx < 0 Then Exit Sub
    mCurrentId = Nz(lstPedidos.List(idx, 0), "")
    ExibirPedido mCurrentId
End Sub

Private Sub ExibirPedido(ByVal idPedido As String)
    On Error GoTo EH
    Dim dto As Object

    If Len(idPedido) = 0 Then Exit Sub

    Set dto = Pedido_Get(idPedido)
    txtCliente.Text = Nz(dto("ID_Cliente"), "")
    txtDescricao.Text = Nz(dto("Descricao"), "")
    cmbTipo.Value = Nz(dto("Tipo"), "Produto")
    txtPreco.Text = Nz(dto("PrecoPedido"), "")
    txtPrazo.Text = Nz(dto("Prazo"), "")
    txtObs.Text = Nz(dto("Obs"), "")
    AtualizarTipo
    Exit Sub
EH:
    MsgBox "Erro ao exibir pedido: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnNovo_Click()
    LimparCampos
End Sub

Private Sub LimparCampos()
    mCurrentId = ""
    txtCliente.Text = ""
    txtDescricao.Text = ""
    cmbTipo.ListIndex = 0
    txtPreco.Text = ""
    txtPrazo.Text = ""
    txtObs.Text = ""
    AtualizarTipo
End Sub

Private Sub btnSalvar_Click()
    On Error GoTo EH

    Dim dto As Object
    Dim tipo As String

    If Trim$(txtCliente.Text) = "" Then Err.Raise vbObjectError + 1200, , "Informe o cliente."
    If Trim$(txtDescricao.Text) = "" Then Err.Raise vbObjectError + 1201, , "Informe a descrição."

    tipo = UCase$(Nz(cmbTipo.Value, ""))
    If tipo = "PRODUTO" And Trim$(txtPreco.Text) = "" Then
        Err.Raise vbObjectError + 1202, , "Informe o preço do pedido para produtos."
    End If

    Set dto = CreateObject("Scripting.Dictionary")
    dto("ID_Pedido") = mCurrentId
    dto("ID_Cliente") = Trim$(txtCliente.Text)
    dto("Descricao") = Trim$(txtDescricao.Text)
    dto("Tipo") = IIf(tipo = "SERVICO", "Servico", "Produto")
    dto("PrecoPedido") = ParseDouble(txtPreco.Text)
    dto("Prazo") = Trim$(txtPrazo.Text)
    dto("Obs") = Trim$(txtObs.Text)
    dto("Data") = Date

    mCurrentId = Pedido_Save(dto)
    MsgBox "Pedido salvo com sucesso.", vbInformation, "RRConsultoria"
    CarregarPedidos
    Exit Sub
EH:
    MsgBox "Erro ao salvar pedido: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnConverter_Click()
    On Error GoTo EH

    Dim idOS As String

    If Len(mCurrentId) = 0 Then Err.Raise vbObjectError + 1203, , "Selecione um pedido para converter."

    idOS = OS_Abrir_FromPedido(mCurrentId)
    MsgBox "OS gerada: " & idOS, vbInformation, "RRConsultoria"
    CarregarPedidos
    Exit Sub
EH:
    MsgBox "Erro ao converter pedido: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnFechar_Click()
    Unload Me
End Sub

Private Sub CarregarPedidos()
    On Error GoTo EH

    Dim pedidos As Collection
    Dim item As Object
    Dim idx As Long

    lstPedidos.Clear
    Set pedidos = Pedido_List("")
    For Each item In pedidos
        lstPedidos.AddItem Nz(item("ID_Pedido"), "")
        idx = lstPedidos.ListCount - 1
        lstPedidos.List(idx, 1) = Nz(item("Descricao"), "")
        lstPedidos.List(idx, 2) = Nz(item("Status"), "")
    Next item
    Exit Sub
EH:
    MsgBox "Erro ao carregar pedidos: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

