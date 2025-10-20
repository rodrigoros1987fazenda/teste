VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmOS_Hub
   Caption         =   "frmOS_Hub"
   ClientHeight    =   4800
   ClientLeft      =   45
   ClientTop       =   360
   ClientWidth     =   7200
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmOS_Hub"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MARGIN As Long = 12
Private Const CTRL_HEIGHT As Long = 20

Private mpMain As MSForms.MultiPage

' Page 1 controls
Private txtFiltroIni As MSForms.TextBox
Private txtFiltroFim As MSForms.TextBox
Private txtFiltroCliente As MSForms.TextBox
Private cmbFiltroStatus As MSForms.ComboBox
Private lstOS As MSForms.ListBox
Private WithEvents btnNovaOSPedido As MSForms.CommandButton
Private WithEvents btnAbrirOS As MSForms.CommandButton
Private WithEvents btnItens As MSForms.CommandButton
Private WithEvents btnImprimir As MSForms.CommandButton
Private WithEvents btnLiberar As MSForms.CommandButton

' Page 2 controls
Private WithEvents btnApontar As MSForms.CommandButton
Private lblResumoApont As MSForms.Label

' Page 3 controls
Private lstFechamento As MSForms.ListBox
Private WithEvents btnFecharOS As MSForms.CommandButton
Private WithEvents btnAtualizarFechamento As MSForms.CommandButton

Private lblStatusBar As MSForms.Label

Private Sub UserForm_Initialize()
    On Error GoTo EH

    Me.Caption = "Hub de Produção"
    Me.Width = 760
    Me.Height = 520

    BuildLayout
    LoadStatusOptions
    RefreshOsList
    RefreshFechamento
    UpdateStatusBar

    Exit Sub
EH:
    UI_Err "frmOS_Hub.Initialize", Err
End Sub

Private Sub BuildLayout()
    On Error GoTo EH

    Set mpMain = Me.Controls.Add("Forms.MultiPage.1", "mpMain", True)
    With mpMain
        .Left = MARGIN
        .Top = MARGIN
        .Width = Me.InsideWidth - (2 * MARGIN)
        .Height = Me.InsideHeight - 60
    End With

    ConfigurePageOS mpMain.Pages(0)
    ConfigurePageApontamento mpMain.Pages(1)
    If mpMain.Pages.Count < 3 Then mpMain.Pages.Add
    ConfigurePageFechamento mpMain.Pages(2)

    Set lblStatusBar = Me.Controls.Add("Forms.Label.1", "lblStatusBar", True)
    With lblStatusBar
        .Left = MARGIN
        .Width = Me.InsideWidth - (2 * MARGIN)
        .Height = 24
        .Top = Me.InsideHeight - .Height - 6
        .Caption = "Resumo de status"
    End With

    Exit Sub
EH:
    UI_Err "frmOS_Hub.BuildLayout", Err
End Sub

Private Sub ConfigurePageOS(ByVal pg As MSForms.Page)
    Dim y As Single
    pg.Caption = "Ordens de Serviço"
    y = MARGIN

    AddLabel pg, "lblIni", "Data inicial", MARGIN, y
    Set txtFiltroIni = AddTextBox(pg, "txtFiltroIni", MARGIN, y + CTRL_HEIGHT, 90)

    AddLabel pg, "lblFim", "Data final", MARGIN + 100, y
    Set txtFiltroFim = AddTextBox(pg, "txtFiltroFim", MARGIN + 100, y + CTRL_HEIGHT, 90)

    AddLabel pg, "lblCliente", "Cliente/Projeto", MARGIN + 200, y
    Set txtFiltroCliente = AddTextBox(pg, "txtFiltroCliente", MARGIN + 200, y + CTRL_HEIGHT, 180)

    AddLabel pg, "lblStatus", "Status", MARGIN + 390, y
    Set cmbFiltroStatus = pg.Controls.Add("Forms.ComboBox.1", "cmbFiltroStatus")
    With cmbFiltroStatus
        .Left = MARGIN + 390
        .Top = y + CTRL_HEIGHT
        .Width = 120
        .Style = fmStyleDropDownList
    End With

    y = y + CTRL_HEIGHT + 36

    Set lstOS = pg.Controls.Add("Forms.ListBox.1", "lstOS")
    With lstOS
        .Left = MARGIN
        .Top = y
        .Width = pg.InsideWidth - (2 * MARGIN)
        .Height = pg.InsideHeight - 140
        .ColumnCount = 4
        .ColumnWidths = "120 pt;180 pt;90 pt;90 pt"
    End With

    y = lstOS.Top + lstOS.Height + 6

    Set btnNovaOSPedido = AddButton(pg, "btnNovaOSPedido", "Nova OS (Pedido)", MARGIN, y)
    Set btnAbrirOS = AddButton(pg, "btnAbrirOS", "Abrir/Editar", btnNovaOSPedido.Left + btnNovaOSPedido.Width + 6, y)
    Set btnItens = AddButton(pg, "btnItens", "Itens/Roteiro...", btnAbrirOS.Left + btnAbrirOS.Width + 6, y)
    Set btnImprimir = AddButton(pg, "btnImprimir", "Imprimir", btnItens.Left + btnItens.Width + 6, y)
    Set btnLiberar = AddButton(pg, "btnLiberar", "Liberar", btnImprimir.Left + btnImprimir.Width + 6, y)
End Sub

Private Sub ConfigurePageApontamento(ByVal pg As MSForms.Page)
    Dim y As Single
    pg.Caption = "Apontamento"
    y = MARGIN

    Set lblResumoApont = AddLabel(pg, "lblResumoApont", "Utilize este atalho para registrar produção ou paradas.", MARGIN, y)
    lblResumoApont.Width = pg.InsideWidth - (2 * MARGIN)
    lblResumoApont.Height = 40
    y = y + 48

    Set btnApontar = AddButton(pg, "btnApontar", "Abrir Apontamento", MARGIN, y)
End Sub

Private Sub ConfigurePageFechamento(ByVal pg As MSForms.Page)
    Dim y As Single
    pg.Caption = "Fechamento"
    y = MARGIN

    AddLabel(pg, "lblFechar", "OS aguardando fechamento", MARGIN, y)
    y = y + CTRL_HEIGHT + 6

    Set lstFechamento = pg.Controls.Add("Forms.ListBox.1", "lstFechamento")
    With lstFechamento
        .Left = MARGIN
        .Top = y
        .Width = pg.InsideWidth - (2 * MARGIN)
        .Height = pg.InsideHeight - 120
        .ColumnCount = 3
        .ColumnWidths = "120 pt;220 pt;90 pt"
    End With

    y = lstFechamento.Top + lstFechamento.Height + 6
    Set btnAtualizarFechamento = AddButton(pg, "btnAtualizarFechamento", "Atualizar", MARGIN, y)
    Set btnFecharOS = AddButton(pg, "btnFecharOS", "Fechar OS", btnAtualizarFechamento.Left + btnAtualizarFechamento.Width + 6, y)
End Sub

Private Function AddLabel(ByVal pg As MSForms.Page, ByVal name As String, ByVal caption As String, ByVal leftPos As Single, ByVal topPos As Single) As MSForms.Label
    Dim lbl As MSForms.Label
    Set lbl = pg.Controls.Add("Forms.Label.1", name)
    With lbl
        .Caption = caption
        .Left = leftPos
        .Top = topPos
        .Width = 180
        .Height = CTRL_HEIGHT
    End With
    Set AddLabel = lbl
End Function

Private Function AddTextBox(ByVal pg As MSForms.Page, ByVal name As String, ByVal leftPos As Single, ByVal topPos As Single, ByVal widthVal As Single) As MSForms.TextBox
    Dim txt As MSForms.TextBox
    Set txt = pg.Controls.Add("Forms.TextBox.1", name)
    With txt
        .Left = leftPos
        .Top = topPos
        .Width = widthVal
        .Height = CTRL_HEIGHT
    End With
    Set AddTextBox = txt
End Function

Private Function AddButton(ByVal pg As MSForms.Page, ByVal name As String, ByVal caption As String, ByVal leftPos As Single, ByVal topPos As Single) As MSForms.CommandButton
    Dim btn As MSForms.CommandButton
    Set btn = pg.Controls.Add("Forms.CommandButton.1", name)
    With btn
        .Caption = caption
        .Left = leftPos
        .Top = topPos
        .Width = 110
        .Height = 26
    End With
    Set AddButton = btn
End Function

Private Sub LoadStatusOptions()
    cmbFiltroStatus.Clear
    cmbFiltroStatus.AddItem ""
    cmbFiltroStatus.AddItem "ABERTA"
    cmbFiltroStatus.AddItem "EMPRODUCAO"
    cmbFiltroStatus.AddItem "PAUSADA"
    cmbFiltroStatus.AddItem "AGUARDANDO_FECHAMENTO"
    cmbFiltroStatus.AddItem "FECHADA"
End Sub

Private Sub RefreshOsList()
    On Error GoTo EH

    lstOS.Clear
    Dim lo As ListObject
    Set lo = Repo_GetTable("_OS_HDR", "T_OS_HDR")
    If lo Is Nothing Then Exit Sub
    If lo.DataBodyRange Is Nothing Then Exit Sub

    Dim arr As Variant
    arr = lo.DataBodyRange.Value

    Dim idxStatus As Long
    Dim idxCliente As Long
    Dim idxPrazo As Long
    Dim idxDescricao As Long
    Dim idxId As Long
    idxId = 1
    idxCliente = GetColumnIndex(lo, "ID_Cliente")
    idxPrazo = GetColumnIndex(lo, "Prazo")
    idxStatus = GetColumnIndex(lo, "Status")
    idxDescricao = GetColumnIndex(lo, "Descricao")

    Dim i As Long
    Dim idVal As String
    Dim clienteVal As String
    Dim prazoVal As String
    Dim statusVal As String
    Dim filtroStatus As String
    Dim filtroCliente As String
    Dim filtroIni As Date
    Dim filtroFim As Date

    filtroStatus = UCase$(Trim$(Nz(cmbFiltroStatus.Value, vbNullString)))
    filtroCliente = UCase$(Trim$(Nz(txtFiltroCliente.Text, vbNullString)))
    filtroIni = ParseDate(Nz(txtFiltroIni.Text, vbNullString))
    filtroFim = ParseDate(Nz(txtFiltroFim.Text, vbNullString))

    For i = 1 To UBound(arr, 1)
        idVal = CStr(Nz(arr(i, idxId), vbNullString))
        clienteVal = IIf(idxCliente > 0, CStr(Nz(arr(i, idxCliente), vbNullString)), vbNullString)
        statusVal = IIf(idxStatus > 0, CStr(Nz(arr(i, idxStatus), vbNullString)), vbNullString)
        prazoVal = IIf(idxPrazo > 0, CStr(Nz(arr(i, idxPrazo), vbNullString)), vbNullString)

        If Len(filtroStatus) > 0 And StrComp(UCase$(statusVal), filtroStatus, vbTextCompare) <> 0 Then GoTo NextRow
        If Len(filtroCliente) > 0 Then
            Dim textoBusca As String
            textoBusca = clienteVal
            If idxDescricao > 0 Then
                textoBusca = textoBusca & " " & CStr(Nz(arr(i, idxDescricao), vbNullString))
            End If
            If InStr(1, UCase$(textoBusca), filtroCliente, vbTextCompare) = 0 Then GoTo NextRow
        End If

        If filtroIni <> 0 Or filtroFim <> 0 Then
            Dim prazoDate As Date
            If IsDate(prazoVal) Then
                prazoDate = CDate(prazoVal)
                If filtroIni <> 0 And prazoDate < filtroIni Then GoTo NextRow
                If filtroFim <> 0 And prazoDate > filtroFim Then GoTo NextRow
            End If
        End If

        lstOS.AddItem idVal
        lstOS.List(lstOS.ListCount - 1, 1) = clienteVal
        lstOS.List(lstOS.ListCount - 1, 2) = prazoVal
        lstOS.List(lstOS.ListCount - 1, 3) = statusVal
NextRow:
    Next i

    Exit Sub
EH:
    UI_Err "frmOS_Hub.RefreshOsList", Err
End Sub

Private Sub RefreshFechamento()
    On Error GoTo EH

    lstFechamento.Clear
    Dim lo As ListObject
    Set lo = Repo_GetTable("_OS_HDR", "T_OS_HDR")
    If lo Is Nothing Then Exit Sub
    If lo.DataBodyRange Is Nothing Then Exit Sub

    Dim arr As Variant
    arr = lo.DataBodyRange.Value
    Dim idxStatus As Long
    Dim idxCliente As Long
    Dim idxPrazo As Long
    idxStatus = GetColumnIndex(lo, "Status")
    idxCliente = GetColumnIndex(lo, "ID_Cliente")
    idxPrazo = GetColumnIndex(lo, "Prazo")

    Dim i As Long
    For i = 1 To UBound(arr, 1)
        If StrComp(UCase$(Nz(arr(i, idxStatus), vbNullString)), "AGUARDANDO_FECHAMENTO", vbTextCompare) = 0 Then
            lstFechamento.AddItem CStr(Nz(arr(i, 1), vbNullString))
            lstFechamento.List(lstFechamento.ListCount - 1, 1) = CStr(Nz(arr(i, idxCliente), vbNullString))
            lstFechamento.List(lstFechamento.ListCount - 1, 2) = CStr(Nz(arr(i, idxPrazo), vbNullString))
        End If
    Next i

    Exit Sub
EH:
    UI_Err "frmOS_Hub.RefreshFechamento", Err
End Sub

Private Sub UpdateStatusBar()
    lblStatusBar.Caption = "Abertas: " & CStr(Dash_OS_Abertas()) & _
                           " | Em Produção: " & CStr(Dash_OS_EmProducao()) & _
                           " | Aguardando fechamento: " & CStr(lstFechamento.ListCount)
    If Not lblResumoApont Is Nothing Then
        lblResumoApont.Caption = "OS em produção: " & CStr(Dash_OS_EmProducao()) & _
                                 " | Paradas registradas? Utilize o formulário dedicado."
    End If
End Sub

Private Function SelectedOS() As String
    If lstOS.ListIndex >= 0 Then
        SelectedOS = CStr(Nz(lstOS.List(lstOS.ListIndex, 0), vbNullString))
    End If
End Function

Private Function SelectedFechamento() As String
    If lstFechamento.ListIndex >= 0 Then
        SelectedFechamento = CStr(Nz(lstFechamento.List(lstFechamento.ListIndex, 0), vbNullString))
    End If
End Function

Private Sub lstOS_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Dim idOS As String
    idOS = SelectedOS
    If Len(idOS) = 0 Then Exit Sub
    Show_frmOS_Abrir idOS
    RefreshOsList
    RefreshFechamento
    UpdateStatusBar
End Sub

Private Sub btnNovaOSPedido_Click()
    Show_frmPedido
    RefreshOsList
    RefreshFechamento
    UpdateStatusBar
End Sub

Private Sub btnAbrirOS_Click()
    Dim idOS As String
    idOS = SelectedOS
    If Len(idOS) = 0 Then
        UI_Warn "Selecione uma OS."
        Exit Sub
    End If
    Show_frmOS_Abrir idOS
    RefreshOsList
    RefreshFechamento
    UpdateStatusBar
End Sub

Private Sub btnItens_Click()
    Dim idOS As String
    idOS = SelectedOS
    If Len(idOS) = 0 Then
        UI_Warn "Selecione uma OS."
        Exit Sub
    End If
    Show_frmOS_Itens idOS
End Sub

Private Sub btnImprimir_Click()
    Dim idOS As String
    idOS = SelectedOS
    If Len(idOS) = 0 Then
        UI_Warn "Selecione uma OS."
        Exit Sub
    End If
    Show_frmOS_Imprimir idOS
End Sub

Private Sub btnLiberar_Click()
    On Error GoTo EH
    Dim idOS As String
    idOS = SelectedOS
    If Len(idOS) = 0 Then
        UI_Warn "Selecione uma OS."
        Exit Sub
    End If
    OS_Liberar idOS
    RefreshOsList
    RefreshFechamento
    UpdateStatusBar
    UI_Info "OS liberada para produção."
    Exit Sub
EH:
    UI_Err "frmOS_Hub.btnLiberar", Err
End Sub

Private Sub btnApontar_Click()
    Show_frmOS_Apontar
End Sub

Private Sub btnAtualizarFechamento_Click()
    RefreshFechamento
    UpdateStatusBar
End Sub

Private Sub btnFecharOS_Click()
    Dim idOS As String
    idOS = SelectedFechamento
    If Len(idOS) = 0 Then
        UI_Warn "Selecione uma OS aguardando fechamento."
        Exit Sub
    End If
    Show_frmOS_Fechar idOS
    RefreshFechamento
    RefreshOsList
    UpdateStatusBar
End Sub

Private Sub cmbFiltroStatus_Change()
    RefreshOsList
    UpdateStatusBar
End Sub

Private Sub txtFiltroCliente_Change()
    RefreshOsList
    UpdateStatusBar
End Sub

Private Sub txtFiltroIni_Change()
    RefreshOsList
    UpdateStatusBar
End Sub

Private Sub txtFiltroFim_Change()
    RefreshOsList
    UpdateStatusBar
End Sub

Private Function GetColumnIndex(ByVal lo As ListObject, ByVal columnName As String) As Long
    Dim col As ListColumn
    For Each col In lo.ListColumns
        If StrComp(col.Name, columnName, vbTextCompare) = 0 Then
            GetColumnIndex = col.Index
            Exit For
        End If
    Next col
End Function
