VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmOS_Itens
   Caption         =   "frmOS_Itens"
   ClientHeight    =   4800
   ClientLeft      =   45
   ClientTop       =   360
   ClientWidth     =   7000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmOS_Itens"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MARGIN As Long = 12

Private mIdOS As String
Private lstItens As MSForms.ListBox
Private lstRoteiro As MSForms.ListBox
Private WithEvents btnAddItem As MSForms.CommandButton
Private WithEvents btnEditItem As MSForms.CommandButton
Private WithEvents btnRemoveItem As MSForms.CommandButton
Private WithEvents btnAddRoteiro As MSForms.CommandButton
Private WithEvents btnEditRoteiro As MSForms.CommandButton
Private WithEvents btnFechar As MSForms.CommandButton
Private lblTitulo As MSForms.Label

Public Sub LoadOS(ByVal idOS As String)
    mIdOS = idOS
    If lstItens Is Nothing Then Exit Sub
    RefreshItens
End Sub

Private Sub UserForm_Initialize()
    On Error GoTo EH

    Me.Caption = "Itens da Ordem de Serviço"
    Me.Width = 720
    Me.Height = 520

    BuildLayout
    RefreshItens

    Exit Sub
EH:
    UI_Err "frmOS_Itens.Initialize", Err
End Sub

Private Sub BuildLayout()
    Dim y As Single
    y = MARGIN

    Set lblTitulo = Me.Controls.Add("Forms.Label.1", "lblTitulo", True)
    lblTitulo.Left = MARGIN
    lblTitulo.Top = y
    lblTitulo.Width = Me.InsideWidth - (2 * MARGIN)
    lblTitulo.Height = 18
    lblTitulo.Caption = "OS: " & Nz(mIdOS, "")

    y = y + 20
    Set lstItens = Me.Controls.Add("Forms.ListBox.1", "lstItens", True)
    With lstItens
        .Left = MARGIN
        .Top = y
        .Width = Me.InsideWidth - (2 * MARGIN)
        .Height = 200
        .ColumnCount = 5
        .ColumnWidths = "40 pt;140 pt;180 pt;60 pt;80 pt"
    End With

    y = lstItens.Top + lstItens.Height + 6
    Set btnAddItem = AddButton("btnAddItem", "Adicionar Item", MARGIN, y)
    Set btnEditItem = AddButton("btnEditItem", "Editar", btnAddItem.Left + btnAddItem.Width + 6, y)
    Set btnRemoveItem = AddButton("btnRemoveItem", "Excluir", btnEditItem.Left + btnEditItem.Width + 6, y)

    y = y + 36
    Set lstRoteiro = Me.Controls.Add("Forms.ListBox.1", "lstRoteiro", True)
    With lstRoteiro
        .Left = MARGIN
        .Top = y
        .Width = Me.InsideWidth - (2 * MARGIN)
        .Height = 140
        .ColumnCount = 5
        .ColumnWidths = "60 pt;160 pt;160 pt;80 pt;80 pt"
    End With

    y = lstRoteiro.Top + lstRoteiro.Height + 6
    Set btnAddRoteiro = AddButton("btnAddRoteiro", "Adicionar Processo", MARGIN, y)
    Set btnEditRoteiro = AddButton("btnEditRoteiro", "Editar Processo", btnAddRoteiro.Left + btnAddRoteiro.Width + 6, y)

    Set btnFechar = AddButton("btnFechar", "Fechar", Me.InsideWidth - 100 - MARGIN, Me.InsideHeight - 40)
End Sub

Private Function AddButton(ByVal name As String, ByVal caption As String, ByVal leftPos As Single, ByVal topPos As Single) As MSForms.CommandButton
    Dim btn As MSForms.CommandButton
    Set btn = Me.Controls.Add("Forms.CommandButton.1", name, True)
    With btn
        .Caption = caption
        .Left = leftPos
        .Top = topPos
        .Width = 120
        .Height = 26
    End With
    Set AddButton = btn
End Function

Private Sub RefreshItens()
    On Error GoTo EH

    lblTitulo.Caption = "OS: " & Nz(mIdOS, vbNullString)
    lstItens.Clear
    lstRoteiro.Clear
    If Len(mIdOS) = 0 Then Exit Sub

    Dim lo As ListObject
    Set lo = Repo_GetTable("_OS_ITENS", "T_OS_ITENS")
    If lo Is Nothing Then Exit Sub
    If lo.DataBodyRange Is Nothing Then Exit Sub

    Dim row As ListRow
    For Each row In lo.ListRows
        If StrComp(Repo_GetValue(row, "ID_OS"), mIdOS, vbTextCompare) = 0 Then
            Dim seq As String
            seq = CStr(Nz(Repo_GetValue(row, "SeqItem"), ""))
            lstItens.AddItem seq
            lstItens.List(lstItens.ListCount - 1, 1) = Nz(Repo_GetValue(row, "ID_ProdServ"), "")
            lstItens.List(lstItens.ListCount - 1, 2) = Nz(Repo_GetValue(row, "Descricao"), "")
            lstItens.List(lstItens.ListCount - 1, 3) = Nz(Repo_GetValue(row, "Qtde"), "")
            lstItens.List(lstItens.ListCount - 1, 4) = Nz(Repo_GetValue(row, "UM"), "")
        End If
    Next row

    Exit Sub
EH:
    UI_Err "frmOS_Itens.RefreshItens", Err
End Sub

Private Sub LoadRoteiro(ByVal seq As Long)
    On Error GoTo EH

    lstRoteiro.Clear
    Dim row As ListRow
    Set row = FindItemRow(seq)
    If row Is Nothing Then Exit Sub

    lstRoteiro.AddItem Nz(Repo_GetValue(row, "Roteiro_Seq"), 0)
    lstRoteiro.List(0, 1) = Nz(Repo_GetValue(row, "Roteiro_Processo"), "")
    lstRoteiro.List(0, 2) = Nz(Repo_GetValue(row, "Roteiro_Maq"), "")
    lstRoteiro.List(0, 3) = Nz(Repo_GetValue(row, "Roteiro_SetupPrev"), 0)
    lstRoteiro.List(0, 4) = Nz(Repo_GetValue(row, "Roteiro_TempoUnitPrev"), 0)

    Exit Sub
EH:
    UI_Err "frmOS_Itens.LoadRoteiro", Err
End Sub

Private Function FindItemRow(ByVal seq As Long) As ListRow
    Dim lo As ListObject
    Set lo = Repo_GetTable("_OS_ITENS", "T_OS_ITENS")
    If lo Is Nothing Then Exit Function
    If lo.DataBodyRange Is Nothing Then Exit Function

    Dim row As ListRow
    For Each row In lo.ListRows
        If StrComp(Repo_GetValue(row, "ID_OS"), mIdOS, vbTextCompare) = 0 Then
            If CLng(Nz(Repo_GetValue(row, "SeqItem"), 0)) = seq Then
                Set FindItemRow = row
                Exit For
            End If
        End If
    Next row
End Function

Private Function SelectedSeq() As Long
    If lstItens.ListIndex >= 0 Then
        SelectedSeq = CLng(Nz(lstItens.List(lstItens.ListIndex, 0), 0))
    End If
End Function

Private Sub lstItens_Click()
    Dim seq As Long
    seq = SelectedSeq
    If seq > 0 Then LoadRoteiro seq
End Sub

Private Sub btnAddItem_Click()
    On Error GoTo EH

    If Len(mIdOS) = 0 Then
        UI_Warn "Informe a OS antes de adicionar itens."
        Exit Sub
    End If

    Dim dto As Object
    Set dto = CreateObject("Scripting.Dictionary")
    dto("ID_ProdServ") = InputBox("Código do produto/serviço", "Novo item")
    dto("Descricao") = InputBox("Descrição", "Novo item")
    dto("Qtde") = Val(InputBox("Quantidade", "Novo item", "1"))
    dto("UM") = InputBox("Unidade", "Novo item", "UN")
    dto("PrecoUnitPrev") = ParseDouble(InputBox("Preço unitário previsto", "Novo item", "0"))

    OS_AddItem mIdOS, dto
    RefreshItens

    Exit Sub
EH:
    UI_Err "frmOS_Itens.AddItem", Err
End Sub

Private Sub btnEditItem_Click()
    On Error GoTo EH

    Dim seq As Long
    seq = SelectedSeq
    If seq = 0 Then
        UI_Warn "Selecione um item para editar."
        Exit Sub
    End If

    Dim row As ListRow
    Set row = FindItemRow(seq)
    If row Is Nothing Then Exit Sub

    Repo_SetValue row, "Descricao", InputBox("Descrição", "Editar item", Nz(Repo_GetValue(row, "Descricao"), ""))
    Repo_SetValue row, "Qtde", ParseDouble(InputBox("Quantidade", "Editar item", Nz(Repo_GetValue(row, "Qtde"), 1)))
    Repo_SetValue row, "UM", InputBox("Unidade", "Editar item", Nz(Repo_GetValue(row, "UM"), "UN"))
    Repo_SetValue row, "PrecoUnitPrev", ParseDouble(InputBox("Preço unitário previsto", "Editar item", Nz(Repo_GetValue(row, "PrecoUnitPrev"), 0)))

    RefreshItens
    LoadRoteiro seq

    Exit Sub
EH:
    UI_Err "frmOS_Itens.EditItem", Err
End Sub

Private Sub btnRemoveItem_Click()
    On Error GoTo EH

    Dim seq As Long
    seq = SelectedSeq
    If seq = 0 Then
        UI_Warn "Selecione um item para excluir."
        Exit Sub
    End If

    Dim row As ListRow
    Set row = FindItemRow(seq)
    If row Is Nothing Then Exit Sub

    If MsgBox("Confirma remover o item " & seq & "?", vbYesNo + vbQuestion, "Itens") = vbYes Then
        row.Delete
        RefreshItens
        lstRoteiro.Clear
    End If

    Exit Sub
EH:
    UI_Err "frmOS_Itens.RemoveItem", Err
End Sub

Private Sub btnAddRoteiro_Click()
    On Error GoTo EH

    Dim seq As Long
    seq = SelectedSeq
    If seq = 0 Then
        UI_Warn "Selecione um item antes de registrar o processo."
        Exit Sub
    End If

    Dim row As ListRow
    Set row = FindItemRow(seq)
    If row Is Nothing Then Exit Sub

    Repo_SetValue row, "Roteiro_Seq", Val(InputBox("Seq. do processo", "Roteiro", Nz(Repo_GetValue(row, "Roteiro_Seq"), 1)))
    Repo_SetValue row, "Roteiro_Processo", InputBox("Processo", "Roteiro", Nz(Repo_GetValue(row, "Roteiro_Processo"), ""))
    Repo_SetValue row, "Roteiro_Maq", InputBox("Máquina", "Roteiro", Nz(Repo_GetValue(row, "Roteiro_Maq"), ""))
    Repo_SetValue row, "Roteiro_SetupPrev", ParseDouble(InputBox("Setup previsto (min)", "Roteiro", Nz(Repo_GetValue(row, "Roteiro_SetupPrev"), 0)))
    Repo_SetValue row, "Roteiro_TempoUnitPrev", ParseDouble(InputBox("Tempo unitário previsto (min)", "Roteiro", Nz(Repo_GetValue(row, "Roteiro_TempoUnitPrev"), 0)))

    LoadRoteiro seq

    Exit Sub
EH:
    UI_Err "frmOS_Itens.AddRoteiro", Err
End Sub

Private Sub btnEditRoteiro_Click()
    btnAddRoteiro_Click
End Sub

Private Sub btnFechar_Click()
    Unload Me
End Sub
