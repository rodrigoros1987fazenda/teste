VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmOS_Abrir
   Caption         =   "frmOS_Abrir"
   ClientHeight    =   4800
   ClientLeft      =   45
   ClientTop       =   360
   ClientWidth     =   7200
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmOS_Abrir"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MARGIN As Long = 12
Private Const CTRL_HEIGHT As Long = 22

Private txtID As MSForms.TextBox
Private cmbCliente As MSForms.ComboBox
Private txtDescricao As MSForms.TextBox
Private txtPrazo As MSForms.TextBox
Private cmbModo As MSForms.ComboBox
Private txtPrecoAlvo As MSForms.TextBox
Private cmbPrioridade As MSForms.ComboBox
Private txtResp As MSForms.TextBox
Private lblStatus As MSForms.Label

Private WithEvents btnSalvar As MSForms.CommandButton
Private WithEvents btnItens As MSForms.CommandButton
Private WithEvents btnImprimir As MSForms.CommandButton
Private WithEvents btnLiberar As MSForms.CommandButton
Private WithEvents btnFechar As MSForms.CommandButton

Private mCurrentId As String

Private Sub UserForm_Initialize()
    On Error GoTo EH

    Me.Caption = "Cabeçalho da Ordem de Serviço"
    Me.Width = 720
    Me.Height = 520

    BuildLayout
    LoadClientes
    PrepareNew

    Exit Sub
EH:
    UI_Err "frmOS_Abrir.Initialize", Err
End Sub

Private Sub BuildLayout()
    Dim y As Single
    y = MARGIN

    AddLabel "lblID", "ID da OS", MARGIN, y
    Set txtID = AddTextBox("txtID", MARGIN, y + CTRL_HEIGHT, 140)
    txtID.Enabled = False

    AddLabel "lblCliente", "Cliente", MARGIN + 150, y
    Set cmbCliente = AddCombo("cmbCliente", MARGIN + 150, y + CTRL_HEIGHT, 300)

    AddLabel "lblResp", "Responsável", MARGIN + 460, y
    Set txtResp = AddTextBox("txtResp", MARGIN + 460, y + CTRL_HEIGHT, 180)

    y = y + CTRL_HEIGHT + 30
    AddLabel "lblDescricao", "Descrição / Projeto", MARGIN, y
    Set txtDescricao = AddTextBox("txtDescricao", MARGIN, y + CTRL_HEIGHT, Me.InsideWidth - (2 * MARGIN))
    txtDescricao.Height = CTRL_HEIGHT * 2

    y = txtDescricao.Top + txtDescricao.Height + 12
    AddLabel "lblPrazo", "Prazo", MARGIN, y
    Set txtPrazo = AddTextBox("txtPrazo", MARGIN, y + CTRL_HEIGHT, 100)

    AddLabel "lblModo", "Modo de operação", MARGIN + 110, y
    Set cmbModo = AddCombo("cmbModo", MARGIN + 110, y + CTRL_HEIGHT, 140)
    cmbModo.AddItem "FERRAMENTARIA"
    cmbModo.AddItem "SERRALHERIA"

    AddLabel "lblPrecoAlvo", "Preço alvo", MARGIN + 260, y
    Set txtPrecoAlvo = AddTextBox("txtPrecoAlvo", MARGIN + 260, y + CTRL_HEIGHT, 120)
    txtPrecoAlvo.TextAlign = fmTextAlignRight

    AddLabel "lblPrioridade", "Prioridade", MARGIN + 390, y
    Set cmbPrioridade = AddCombo("cmbPrioridade", MARGIN + 390, y + CTRL_HEIGHT, 120)
    cmbPrioridade.AddItem "Baixa"
    cmbPrioridade.AddItem "Normal"
    cmbPrioridade.AddItem "Alta"
    cmbPrioridade.Value = "Normal"

    y = y + CTRL_HEIGHT + 60
    Set lblStatus = AddLabelControl("lblStatus", "Status: Novo", MARGIN, y)
    lblStatus.Width = Me.InsideWidth - (2 * MARGIN)

    y = Me.InsideHeight - 60
    Set btnSalvar = AddButton("btnSalvar", "Salvar", MARGIN, y)
    Set btnItens = AddButton("btnItens", "Itens / Roteiro...", btnSalvar.Left + btnSalvar.Width + 10, y)
    Set btnImprimir = AddButton("btnImprimir", "Imprimir", btnItens.Left + btnItens.Width + 10, y)
    Set btnLiberar = AddButton("btnLiberar", "Liberar produção", btnImprimir.Left + btnImprimir.Width + 10, y)
    Set btnFechar = AddButton("btnFechar", "Fechar", Me.InsideWidth - 100 - MARGIN, y)
End Sub

Private Function AddLabel(ByVal name As String, ByVal caption As String, ByVal leftPos As Single, ByVal topPos As Single) As MSForms.Label
    Set AddLabel = AddLabelControl(name, caption, leftPos, topPos)
End Function

Private Function AddLabelControl(ByVal name As String, ByVal caption As String, ByVal leftPos As Single, ByVal topPos As Single) As MSForms.Label
    Dim lbl As MSForms.Label
    Set lbl = Me.Controls.Add("Forms.Label.1", name, True)
    With lbl
        .Caption = caption
        .Left = leftPos
        .Top = topPos
        .Width = 140
        .Height = CTRL_HEIGHT
    End With
    Set AddLabelControl = lbl
End Function

Private Function AddTextBox(ByVal name As String, ByVal leftPos As Single, ByVal topPos As Single, Optional ByVal widthVal As Single = 200) As MSForms.TextBox
    Dim txt As MSForms.TextBox
    Set txt = Me.Controls.Add("Forms.TextBox.1", name, True)
    With txt
        .Left = leftPos
        .Top = topPos
        .Width = widthVal
        .Height = CTRL_HEIGHT
    End With
    Set AddTextBox = txt
End Function

Private Function AddCombo(ByVal name As String, ByVal leftPos As Single, ByVal topPos As Single, Optional ByVal widthVal As Single = 200) As MSForms.ComboBox
    Dim cmb As MSForms.ComboBox
    Set cmb = Me.Controls.Add("Forms.ComboBox.1", name, True)
    With cmb
        .Left = leftPos
        .Top = topPos
        .Width = widthVal
        .Height = CTRL_HEIGHT
        .Style = fmStyleDropDownList
    End With
    Set AddCombo = cmb
End Function

Private Function AddButton(ByVal name As String, ByVal caption As String, ByVal leftPos As Single, ByVal topPos As Single) As MSForms.CommandButton
    Dim btn As MSForms.CommandButton
    Set btn = Me.Controls.Add("Forms.CommandButton.1", name, True)
    With btn
        .Caption = caption
        .Left = leftPos
        .Top = topPos
        .Width = 110
        .Height = 28
    End With
    Set AddButton = btn
End Function

Private Sub LoadClientes()
    On Error GoTo EH

    cmbCliente.Clear
    cmbCliente.ColumnCount = 2
    cmbCliente.ColumnWidths = "0 pt;280 pt"
    cmbCliente.BoundColumn = 1

    Dim lista As Collection
    Set lista = Cliente_List("")
    Dim i As Long
    If Not lista Is Nothing Then
        For i = 1 To lista.Count
            cmbCliente.AddItem Nz(lista(i)("ID_Cliente"), vbNullString)
            cmbCliente.List(cmbCliente.ListCount - 1, 1) = Nz(lista(i)("Razao"), vbNullString)
        Next i
    End If

    Exit Sub
EH:
    UI_Err "frmOS_Abrir.LoadClientes", Err
End Sub

Private Sub PrepareNew()
    mCurrentId = vbNullString
    txtID.Text = ""
    If cmbCliente.ListCount > 0 Then cmbCliente.ListIndex = -1
    txtDescricao.Text = ""
    txtPrazo.Text = Format(Date + 7, "dd/mm/yyyy")
    cmbModo.Value = Cfg_Get("ModoOperacao", "FERRAMENTARIA")
    txtPrecoAlvo.Text = "0,00"
    cmbPrioridade.Value = "Normal"
    txtResp.Text = Nz(Cfg_Get("RespPadrao_OS", Environ$("Username")), Environ$("Username"))
    lblStatus.Caption = "Status: ABERTA"
End Sub

Public Sub LoadOS(ByVal idOS As String)
    On Error GoTo EH

    Dim hdr As Object
    Set hdr = OS_Get(idOS)
    If hdr Is Nothing Then
        UI_Warn "OS não encontrada."
        Exit Sub
    End If

    mCurrentId = idOS
    txtID.Text = idOS
    Dim clienteId As String
    clienteId = Nz(hdr("ID_Cliente"), vbNullString)
    If Len(clienteId) > 0 Then
        If Not ComboContainsValue(cmbCliente, clienteId) Then
            cmbCliente.AddItem clienteId
            cmbCliente.List(cmbCliente.ListCount - 1, 1) = clienteId
        End If
        cmbCliente.Value = clienteId
    End If
    txtDescricao.Text = Nz(hdr("Descricao"), vbNullString)
    txtPrazo.Text = Nz(hdr("Prazo"), vbNullString)
    cmbModo.Value = Nz(hdr("ModoOperacao"), Cfg_Get("ModoOperacao", "FERRAMENTARIA"))
    txtPrecoAlvo.Text = Format(Nz(hdr("PrecoAlvo"), 0), "#,##0.00")
    cmbPrioridade.Value = Nz(hdr("Prioridade"), "Normal")
    txtResp.Text = Nz(hdr("Resp"), vbNullString)
    lblStatus.Caption = "Status: " & Nz(hdr("Status"), "")

    Exit Sub
EH:
    UI_Err "frmOS_Abrir.LoadOS", Err
End Sub

Private Sub btnSalvar_Click()
    On Error GoTo EH

    If Len(Trim$(txtDescricao.Text)) = 0 Then Err.Raise vbObjectError + 400, , "Informe a descrição."
    If Len(Trim$(cmbCliente.Value)) = 0 Then Err.Raise vbObjectError + 401, , "Selecione o cliente."

    Dim hdr As Object
    Set hdr = CreateObject("Scripting.Dictionary")
    hdr("ID_OS") = mCurrentId
    hdr("ID_Cliente") = Trim$(cmbCliente.Value)
    hdr("Descricao") = Trim$(txtDescricao.Text)
    hdr("Prazo") = Trim$(txtPrazo.Text)
    hdr("ModoOperacao") = Nz(cmbModo.Value, Cfg_Get("ModoOperacao", "FERRAMENTARIA"))
    hdr("PrecoAlvo") = ParseDouble(txtPrecoAlvo.Text)
    hdr("Prioridade") = Nz(cmbPrioridade.Value, "Normal")
    hdr("Resp") = Trim$(txtResp.Text)

    OS_SaveHeader hdr
    If Len(mCurrentId) = 0 Then
        mCurrentId = Nz(hdr("ID_OS"), vbNullString)
        txtID.Text = mCurrentId
    End If

    lblStatus.Caption = "Status: " & Nz(hdr("Status"), "ABERTA")
    UI_Info "OS salva com sucesso."

    Exit Sub
EH:
    UI_Err "frmOS_Abrir.Salvar", Err
End Sub

Private Sub btnItens_Click()
    If Len(mCurrentId) = 0 Then
        UI_Warn "Salve a OS antes de abrir os itens."
        Exit Sub
    End If
    Show_frmOS_Itens mCurrentId
End Sub

Private Sub btnImprimir_Click()
    On Error GoTo EH
    If Len(mCurrentId) = 0 Then Err.Raise vbObjectError + 402, , "Salve a OS antes de imprimir."
    Dim caminho As String
    caminho = Print_OS_AsPDF(mCurrentId)
    UI_Info "PDF gerado em: " & caminho
    Exit Sub
EH:
    UI_Err "frmOS_Abrir.Imprimir", Err
End Sub

Private Sub btnLiberar_Click()
    On Error GoTo EH
    If Len(mCurrentId) = 0 Then Err.Raise vbObjectError + 403, , "Salve a OS antes de liberar."
    OS_Liberar mCurrentId
    Dim hdr As Object
    Set hdr = OS_Get(mCurrentId)
    If Not hdr Is Nothing Then
        lblStatus.Caption = "Status: " & Nz(hdr("Status"), "EMPRODUCAO")
    End If
    UI_Info "OS liberada para produção."
    Exit Sub
EH:
    UI_Err "frmOS_Abrir.Liberar", Err
End Sub

Private Sub btnFechar_Click()
    Unload Me
End Sub

Private Function ComboContainsValue(ByVal cmb As MSForms.ComboBox, ByVal value As String) As Boolean
    Dim i As Long
    For i = 0 To cmb.ListCount - 1
        If StrComp(CStr(cmb.List(i, 0)), value, vbTextCompare) = 0 Then
            ComboContainsValue = True
            Exit For
        End If
    Next i
End Function
