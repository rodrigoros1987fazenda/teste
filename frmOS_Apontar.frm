VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmOS_Apontar
   Caption         =   "frmOS_Apontar"
   ClientHeight    =   4800
   ClientLeft      =   45
   ClientTop       =   360
   ClientWidth     =   7000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmOS_Apontar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MARGIN As Long = 12
Private Const CTRL_HEIGHT As Long = 22

Private cmbOS As MSForms.ComboBox
Private cmbItem As MSForms.ComboBox
Private cmbOperador As MSForms.ComboBox
Private cmbMaquina As MSForms.ComboBox
Private cmbProcesso As MSForms.ComboBox
Private txtData As MSForms.TextBox
Private txtInicio As MSForms.TextBox
Private txtFim As MSForms.TextBox
Private txtQtdeBoa As MSForms.TextBox
Private txtQtdeRefugo As MSForms.TextBox
Private txtObs As MSForms.TextBox
Private lstMateriais As MSForms.ListBox
Private WithEvents btnAddMat As MSForms.CommandButton
Private WithEvents btnRemMat As MSForms.CommandButton
Private WithEvents btnGravar As MSForms.CommandButton
Private WithEvents btnImprimir As MSForms.CommandButton
Private WithEvents btnFechar As MSForms.CommandButton

Private mMateriais As Collection

Public Sub LoadOS(ByVal idOS As String)
    On Error Resume Next
    LoadOSList
    cmbOS.Value = idOS
    On Error GoTo 0
End Sub

Private Sub UserForm_Initialize()
    On Error GoTo EH

    Me.Caption = "Apontamento de Produção"
    Me.Width = 720
    Me.Height = 520

    Set mMateriais = New Collection

    BuildLayout
    LoadOSList
    LoadOperadores
    LoadMaquinas
    LoadProcessos

    txtData.Text = Format(Date, "dd/mm/yyyy")

    Exit Sub
EH:
    UI_Err "frmOS_Apontar.Initialize", Err
End Sub

Private Sub BuildLayout()
    Dim y As Single
    y = MARGIN

    AddLabel "lblOS", "OS", MARGIN, y
    Set cmbOS = AddCombo("cmbOS", MARGIN, y + CTRL_HEIGHT, 160)

    AddLabel "lblItem", "Item", MARGIN + 170, y
    Set cmbItem = AddCombo("cmbItem", MARGIN + 170, y + CTRL_HEIGHT, 120)

    AddLabel "lblOperador", "Operador", MARGIN + 300, y
    Set cmbOperador = AddCombo("cmbOperador", MARGIN + 300, y + CTRL_HEIGHT, 160)

    y = y + CTRL_HEIGHT + 34
    AddLabel "lblMaquina", "Máquina", MARGIN, y
    Set cmbMaquina = AddCombo("cmbMaquina", MARGIN, y + CTRL_HEIGHT, 160)

    AddLabel "lblProcesso", "Processo", MARGIN + 170, y
    Set cmbProcesso = AddCombo("cmbProcesso", MARGIN + 170, y + CTRL_HEIGHT, 180)

    AddLabel "lblData", "Data", MARGIN + 360, y
    Set txtData = AddTextBox("txtData", MARGIN + 360, y + CTRL_HEIGHT, 90)

    AddLabel "lblInicio", "Início", MARGIN + 460, y
    Set txtInicio = AddTextBox("txtInicio", MARGIN + 460, y + CTRL_HEIGHT, 60)

    AddLabel "lblFim", "Fim", MARGIN + 530, y
    Set txtFim = AddTextBox("txtFim", MARGIN + 530, y + CTRL_HEIGHT, 60)

    y = y + CTRL_HEIGHT + 36
    AddLabel "lblBoa", "Quantidade boa", MARGIN, y
    Set txtQtdeBoa = AddTextBox("txtQtdeBoa", MARGIN, y + CTRL_HEIGHT, 90)

    AddLabel "lblRefugo", "Refugo", MARGIN + 110, y
    Set txtQtdeRefugo = AddTextBox("txtQtdeRefugo", MARGIN + 110, y + CTRL_HEIGHT, 90)

    AddLabel "lblObs", "Observações", MARGIN + 220, y
    Set txtObs = AddTextBox("txtObs", MARGIN + 220, y + CTRL_HEIGHT, Me.InsideWidth - (MARGIN * 2) - 220)
    txtObs.Height = CTRL_HEIGHT * 2

    y = txtObs.Top + txtObs.Height + 10
    Set lstMateriais = Me.Controls.Add("Forms.ListBox.1", "lstMateriais", True)
    With lstMateriais
        .Left = MARGIN
        .Top = y
        .Width = Me.InsideWidth - (2 * MARGIN)
        .Height = 140
        .ColumnCount = 3
        .ColumnWidths = "160 pt;80 pt;60 pt"
    End With

    y = lstMateriais.Top + lstMateriais.Height + 6
    Set btnAddMat = AddButton("btnAddMat", "Adicionar material", MARGIN, y)
    Set btnRemMat = AddButton("btnRemMat", "Remover material", btnAddMat.Left + btnAddMat.Width + 6, y)

    Set btnGravar = AddButton("btnGravar", "Gravar apontamento", MARGIN, Me.InsideHeight - 40)
    Set btnImprimir = AddButton("btnImprimir", "Imprimir OS", btnGravar.Left + btnGravar.Width + 6, Me.InsideHeight - 40)
    Set btnFechar = AddButton("btnFechar", "Fechar", Me.InsideWidth - 100 - MARGIN, Me.InsideHeight - 40)
End Sub

Private Function AddLabel(ByVal name As String, ByVal caption As String, ByVal leftPos As Single, ByVal topPos As Single) As MSForms.Label
    Dim lbl As MSForms.Label
    Set lbl = Me.Controls.Add("Forms.Label.1", name, True)
    With lbl
        .Caption = caption
        .Left = leftPos
        .Top = topPos
        .Width = 140
        .Height = CTRL_HEIGHT
    End With
    Set AddLabel = lbl
End Function

Private Function AddCombo(ByVal name As String, ByVal leftPos As Single, ByVal topPos As Single, ByVal widthVal As Single) As MSForms.ComboBox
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

Private Function AddTextBox(ByVal name As String, ByVal leftPos As Single, ByVal topPos As Single, ByVal widthVal As Single) As MSForms.TextBox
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

Private Function AddButton(ByVal name As String, ByVal caption As String, ByVal leftPos As Single, ByVal topPos As Single) As MSForms.CommandButton
    Dim btn As MSForms.CommandButton
    Set btn = Me.Controls.Add("Forms.CommandButton.1", name, True)
    With btn
        .Caption = caption
        .Left = leftPos
        .Top = topPos
        .Width = 130
        .Height = 26
    End With
    Set AddButton = btn
End Function

Private Sub LoadOSList()
    On Error GoTo EH

    cmbOS.Clear
    cmbOS.ColumnCount = 2
    cmbOS.ColumnWidths = "0 pt;140 pt"
    cmbOS.BoundColumn = 1

    Dim lo As ListObject
    Set lo = Repo_GetTable("_OS_HDR", "T_OS_HDR")
    If lo Is Nothing Then Exit Sub
    If lo.DataBodyRange Is Nothing Then Exit Sub

    Dim row As ListRow
    For Each row In lo.ListRows
        If StrComp(Repo_GetValue(row, "Status"), "EMPRODUCAO", vbTextCompare) = 0 Then
            cmbOS.AddItem Repo_GetValue(row, "ID_OS")
            cmbOS.List(cmbOS.ListCount - 1, 1) = Nz(Repo_GetValue(row, "Descricao"), "")
        End If
    Next row

    Exit Sub
EH:
    UI_Err "frmOS_Apontar.LoadOS", Err
End Sub

Private Sub LoadItens(ByVal idOS As String)
    On Error GoTo EH

    cmbItem.Clear
    cmbItem.ColumnCount = 2
    cmbItem.ColumnWidths = "0 pt;140 pt"
    cmbItem.BoundColumn = 1

    Dim lo As ListObject
    Set lo = Repo_GetTable("_OS_ITENS", "T_OS_ITENS")
    If lo Is Nothing Then Exit Sub
    If lo.DataBodyRange Is Nothing Then Exit Sub

    Dim row As ListRow
    For Each row In lo.ListRows
        If StrComp(Repo_GetValue(row, "ID_OS"), idOS, vbTextCompare) = 0 Then
            cmbItem.AddItem Nz(Repo_GetValue(row, "SeqItem"), "")
            cmbItem.List(cmbItem.ListCount - 1, 1) = Nz(Repo_GetValue(row, "Descricao"), "")
        End If
    Next row

    Exit Sub
EH:
    UI_Err "frmOS_Apontar.LoadItens", Err
End Sub

Private Sub LoadOperadores()
    On Error GoTo EH

    cmbOperador.Clear
    cmbOperador.ColumnCount = 2
    cmbOperador.ColumnWidths = "0 pt;160 pt"
    cmbOperador.BoundColumn = 1

    Dim lo As ListObject
    Set lo = Repo_GetTable("_D_Func", "T_Funcionarios")
    If lo Is Nothing Then Exit Sub
    If lo.DataBodyRange Is Nothing Then Exit Sub

    Dim row As ListRow
    For Each row In lo.ListRows
        cmbOperador.AddItem Nz(Repo_GetValue(row, "ID_Func"), "")
        cmbOperador.List(cmbOperador.ListCount - 1, 1) = Nz(Repo_GetValue(row, "Nome"), "")
    Next row

    Exit Sub
EH:
    UI_Err "frmOS_Apontar.LoadOperadores", Err
End Sub

Private Sub LoadMaquinas()
    On Error GoTo EH

    cmbMaquina.Clear
    cmbMaquina.ColumnCount = 2
    cmbMaquina.ColumnWidths = "0 pt;160 pt"
    cmbMaquina.BoundColumn = 1

    Dim lo As ListObject
    Set lo = Repo_GetTable("_D_Maquina", "T_Maquinas")
    If lo Is Nothing Then Exit Sub
    If lo.DataBodyRange Is Nothing Then Exit Sub

    Dim row As ListRow
    For Each row In lo.ListRows
        cmbMaquina.AddItem Nz(Repo_GetValue(row, "ID_Maq"), "")
        cmbMaquina.List(cmbMaquina.ListCount - 1, 1) = Nz(Repo_GetValue(row, "Descricao"), "")
    Next row

    Exit Sub
EH:
    UI_Err "frmOS_Apontar.LoadMaquinas", Err
End Sub

Private Sub LoadProcessos()
    On Error GoTo EH

    cmbProcesso.Clear
    cmbProcesso.ColumnCount = 2
    cmbProcesso.ColumnWidths = "0 pt;160 pt"
    cmbProcesso.BoundColumn = 1

    Dim lo As ListObject
    Set lo = Repo_GetTable("_D_Processo", "T_Processos")
    If lo Is Nothing Then Exit Sub
    If lo.DataBodyRange Is Nothing Then Exit Sub

    Dim row As ListRow
    For Each row In lo.ListRows
        cmbProcesso.AddItem Nz(Repo_GetValue(row, "ID_Processo"), "")
        cmbProcesso.List(cmbProcesso.ListCount - 1, 1) = Nz(Repo_GetValue(row, "Descricao"), "")
    Next row

    Exit Sub
EH:
    UI_Err "frmOS_Apontar.LoadProcessos", Err
End Sub

Private Sub cmbOS_Change()
    LoadItens Nz(cmbOS.Value, vbNullString)
End Sub

Private Sub btnAddMat_Click()
    On Error GoTo EH

    Dim matId As String
    matId = InputBox("ID do material", "Materiais")
    If Len(Trim$(matId)) = 0 Then Exit Sub

    Dim qtde As Double
    qtde = ParseDouble(InputBox("Quantidade consumida", "Materiais", "1"))
    Dim um As String
    um = InputBox("Unidade", "Materiais", "UN")

    Dim dto As Object
    Set dto = CreateObject("Scripting.Dictionary")
    dto("ID") = matId
    dto("Qtde") = qtde
    dto("UM") = um
    mMateriais.Add dto

    lstMateriais.AddItem matId
    lstMateriais.List(lstMateriais.ListCount - 1, 1) = qtde
    lstMateriais.List(lstMateriais.ListCount - 1, 2) = um

    Exit Sub
EH:
    UI_Err "frmOS_Apontar.AddMat", Err
End Sub

Private Sub btnRemMat_Click()
    On Error GoTo EH

    If lstMateriais.ListIndex < 0 Then Exit Sub
    mMateriais.Remove lstMateriais.ListIndex + 1
    lstMateriais.RemoveItem lstMateriais.ListIndex

    Exit Sub
EH:
    UI_Err "frmOS_Apontar.RemMat", Err
End Sub

Private Sub btnGravar_Click()
    On Error GoTo EH

    If Len(Trim$(cmbOS.Value)) = 0 Then Err.Raise vbObjectError + 510, , "Selecione a OS."
    If Len(Trim$(cmbItem.Value)) = 0 Then Err.Raise vbObjectError + 511, , "Selecione o item."
    If Len(Trim$(cmbOperador.Value)) = 0 Then Err.Raise vbObjectError + 512, , "Selecione o operador."

    Dim inicioDt As Date
    Dim fimDt As Date
    inicioDt = CombineDateTime(txtData.Text, txtInicio.Text)
    fimDt = CombineDateTime(txtData.Text, txtFim.Text)
    If fimDt <= inicioDt Then Err.Raise vbObjectError + 513, , "Horário final deve ser maior que o inicial."

    Dim dto As Object
    Set dto = CreateObject("Scripting.Dictionary")
    dto("ID_OS") = Trim$(cmbOS.Value)
    dto("SeqItem") = CLng(Trim$(cmbItem.Value))
    dto("DataIni") = inicioDt
    dto("DataFim") = fimDt
    dto("ID_Func") = Trim$(cmbOperador.Value)
    dto("ID_Maq") = Trim$(cmbMaquina.Value)
    dto("ID_Processo") = Trim$(cmbProcesso.Value)
    dto("QtdeBoa") = ParseDouble(txtQtdeBoa.Text)
    dto("QtdeRefugo") = ParseDouble(txtQtdeRefugo.Text)
    dto("Obs") = Trim$(txtObs.Text)

    Dim mats As New Collection
    Dim i As Long
    For i = 1 To mMateriais.Count
        mats.Add mMateriais(i)
    Next i
    dto("Materiais") = mats

    Apont_Save dto
    UI_Info "Apontamento gravado."
    Set mMateriais = New Collection
    lstMateriais.Clear

    Exit Sub
EH:
    UI_Err "frmOS_Apontar.Gravar", Err
End Sub

Private Sub btnImprimir_Click()
    If Len(Trim$(cmbOS.Value)) = 0 Then
        UI_Warn "Informe a OS antes de imprimir."
        Exit Sub
    End If
    Show_frmOS_Imprimir cmbOS.Value
End Sub

Private Sub btnFechar_Click()
    Unload Me
End Sub

Private Function CombineDateTime(ByVal dataTexto As String, ByVal horaTexto As String) As Date
    Dim d As Date
    Dim t As Date
    d = ParseDate(dataTexto)
    If d = 0 Then d = Date
    If IsDate(horaTexto) Then
        t = CDate(horaTexto)
    Else
        t = TimeValue("00:00")
    End If
    CombineDateTime = CDate(Format(d, "dd/mm/yyyy") & " " & Format(t, "hh:nn"))
End Function
