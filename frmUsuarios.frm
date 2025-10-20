VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmUsuarios
   Caption         =   "frmUsuarios"
   ClientHeight    =   4300
   ClientLeft      =   45
   ClientTop       =   360
   ClientWidth     =   6200
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmUsuarios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MARGIN As Long = 12
Private Const CTRL_HEIGHT As Long = 20
Private Const LABEL_HEIGHT As Long = 14

Private lstUsuarios As MSForms.ListBox
Private txtUserName As MSForms.TextBox
Private txtNome As MSForms.TextBox
Private txtEmail As MSForms.TextBox
Private cboRole As MSForms.ComboBox
Private chkAtivo As MSForms.CheckBox
Private WithEvents btnNovo As MSForms.CommandButton
Private WithEvents btnSalvar As MSForms.CommandButton
Private WithEvents btnInativar As MSForms.CommandButton
Private WithEvents btnFechar As MSForms.CommandButton
Private lblStatus As MSForms.Label

Private mCurrentUser As String
Private mLoading As Boolean

Private Sub UserForm_Initialize()
    On Error GoTo EH

    Dim x As Single
    Dim y As Single

    Security_Ensure

    Me.Caption = "Gestão de Usuários"

    x = MARGIN
    y = MARGIN

    Set lstUsuarios = Me.Controls.Add("Forms.ListBox.1", "lstUsuarios")
    With lstUsuarios
        .Left = x
        .Top = y
        .Width = 280
        .Height = Me.InsideHeight - (3 * MARGIN) - CTRL_HEIGHT
        .ColumnCount = 4
        .ColumnHeads = False
        .BoundColumn = 1
        .ColumnWidths = "80 pt;120 pt;80 pt;50 pt"
    End With

    x = lstUsuarios.Left + lstUsuarios.Width + MARGIN
    y = MARGIN

    AddLabel "lblUser", "Usuário", x, y
    y = y + LABEL_HEIGHT
    Set txtUserName = AddTextbox("txtUser", x, y, 180)
    y = y + CTRL_HEIGHT + MARGIN

    AddLabel "lblNome", "Nome", x, y
    y = y + LABEL_HEIGHT
    Set txtNome = AddTextbox("txtNome", x, y, 220)
    y = y + CTRL_HEIGHT + MARGIN

    AddLabel "lblEmail", "Email", x, y
    y = y + LABEL_HEIGHT
    Set txtEmail = AddTextbox("txtEmail", x, y, 220)
    y = y + CTRL_HEIGHT + MARGIN

    AddLabel "lblRole", "Perfil", x, y
    y = y + LABEL_HEIGHT
    Set cboRole = Me.Controls.Add("Forms.ComboBox.1", "cboRole")
    With cboRole
        .Left = x
        .Top = y
        .Width = 150
        .Height = CTRL_HEIGHT
        .Style = fmStyleDropDownList
    End With
    y = y + CTRL_HEIGHT + MARGIN

    Set chkAtivo = Me.Controls.Add("Forms.CheckBox.1", "chkAtivo")
    With chkAtivo
        .Left = x
        .Top = y
        .Caption = "Ativo"
        .Value = True
    End With
    y = y + CTRL_HEIGHT + (MARGIN * 2)

    Set btnNovo = AddButton("btnNovo", "Novo", x, y)
    Set btnSalvar = AddButton("btnSalvar", "Salvar", btnNovo.Left + 90, y)
    Set btnInativar = AddButton("btnInativar", "Inativar", btnSalvar.Left + 90, y)
    Set btnFechar = AddButton("btnFechar", "Fechar", btnInativar.Left + 90, y)

    Set lblStatus = Me.Controls.Add("Forms.Label.1", "lblStatus")
    With lblStatus
        .Left = x
        .Top = btnFechar.Top + CTRL_HEIGHT + MARGIN
        .Width = Me.InsideWidth - x - MARGIN
        .Height = 40
        .WordWrap = True
        .Caption = "Selecione um usuário para editar ou clique em Novo."
    End With

    LoadRoles
    LoadUsuarios
    ClearForm

    Exit Sub
EH:
    MsgBox "Erro ao carregar usuários: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub LoadRoles()
    Dim loRoles As ListObject
    Dim lr As ListRow

    cboRole.Clear
    Set loRoles = Repo_GetTable("_SEC", "T_ROLES")
    If loRoles Is Nothing Then Exit Sub
    If loRoles.DataBodyRange Is Nothing Then Exit Sub

    For Each lr In loRoles.ListRows
        cboRole.AddItem CStr(Nz(lr.Range.Cells(1, 1).Value, ""))
    Next lr
End Sub

Private Sub LoadUsuarios()
    Dim loUsers As ListObject
    Dim lr As ListRow
    Dim data() As Variant
    Dim rowIndex As Long

    mLoading = True
    lstUsuarios.Clear

    Set loUsers = Repo_GetTable("_SEC", "T_USERS")
    If loUsers Is Nothing Then GoTo ExitPoint
    If loUsers.DataBodyRange Is Nothing Then GoTo ExitPoint

    For Each lr In loUsers.ListRows
        lstUsuarios.AddItem CStr(Nz(lr.Range.Cells(1, 1).Value, ""))
        rowIndex = lstUsuarios.ListCount - 1
        lstUsuarios.List(rowIndex, 1) = Nz(lr.Range.Cells(1, 2).Value, "")
        lstUsuarios.List(rowIndex, 2) = Nz(lr.Range.Cells(1, 4).Value, "")
        lstUsuarios.List(rowIndex, 3) = IIf(Nz(lr.Range.Cells(1, 5).Value, False), "Sim", "Não")
    Next lr

ExitPoint:
    mLoading = False
End Sub

Private Sub lstUsuarios_Click()
    On Error GoTo EH

    Dim loUsers As ListObject
    Dim lr As ListRow
    Dim userName As String

    If mLoading Then Exit Sub
    If lstUsuarios.ListIndex < 0 Then Exit Sub

    userName = CStr(lstUsuarios.List(lstUsuarios.ListIndex, 0))
    mCurrentUser = userName

    Set loUsers = Repo_GetTable("_SEC", "T_USERS")
    If loUsers Is Nothing Then Exit Sub
    If loUsers.DataBodyRange Is Nothing Then Exit Sub

    For Each lr In loUsers.ListRows
        If StrComp(CStr(Nz(lr.Range.Cells(1, 1).Value, "")), userName, vbTextCompare) = 0 Then
            txtUserName.Text = CStr(Nz(lr.Range.Cells(1, 1).Value, ""))
            txtNome.Text = CStr(Nz(lr.Range.Cells(1, 2).Value, ""))
            txtEmail.Text = CStr(Nz(lr.Range.Cells(1, 3).Value, ""))
            cboRole.Value = CStr(Nz(lr.Range.Cells(1, 4).Value, ""))
            chkAtivo.Value = CBool(Nz(lr.Range.Cells(1, 5).Value, True))
            lblStatus.Caption = "Editando usuário " & userName
            Exit For
        End If
    Next lr

    Exit Sub
EH:
    MsgBox "Erro ao carregar usuário selecionado: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnNovo_Click()
    ClearForm
End Sub

Private Sub btnSalvar_Click()
    On Error GoTo EH

    Dim loUsers As ListObject
    Dim lr As ListRow
    Dim userName As String
    Dim found As Boolean

    Security_Require "CONFIG"

    userName = Trim$(txtUserName.Text)
    If LenB(userName) = 0 Then
        MsgBox "Informe o login do usuário.", vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    Set loUsers = Repo_GetTable("_SEC", "T_USERS")
    If loUsers Is Nothing Then
        MsgBox "Tabela de usuários não encontrada.", vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    If loUsers.DataBodyRange Is Nothing Then
        Set lr = loUsers.ListRows.Add
    Else
        For Each lr In loUsers.ListRows
            If StrComp(CStr(Nz(lr.Range.Cells(1, 1).Value, "")), userName, vbTextCompare) = 0 Then
                found = True
                Exit For
            End If
        Next lr
        If Not found Then
            Set lr = loUsers.ListRows.Add
        End If
    End If

    With lr.Range
        .Cells(1, 1).Value = userName
        .Cells(1, 2).Value = txtNome.Text
        .Cells(1, 3).Value = txtEmail.Text
        .Cells(1, 4).Value = Nz(cboRole.Value, "OPERADOR")
        .Cells(1, 5).Value = chkAtivo.Value
    End With

    Audit_Log "T_USERS", IIf(found, "UPDATE", "CREATE"), userName, "", "", "", "frmUsuarios"
    Log_Add "SECURITY", userName, IIf(found, "USER_UPDATE", "USER_CREATE")

    LoadUsuarios
    lblStatus.Caption = "Usuário " & userName & " salvo com sucesso."
    mCurrentUser = userName

    Exit Sub
EH:
    MsgBox "Erro ao salvar usuário: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnInativar_Click()
    On Error GoTo EH

    Dim loUsers As ListObject
    Dim lr As ListRow
    Dim userName As String

    Security_Require "CONFIG"

    userName = Trim$(txtUserName.Text)
    If LenB(userName) = 0 Then
        MsgBox "Selecione um usuário para inativar.", vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    If MsgBox("Confirma inativação de " & userName & "?", vbQuestion + vbYesNo, "RRConsultoria") <> vbYes Then Exit Sub

    Set loUsers = Repo_GetTable("_SEC", "T_USERS")
    If loUsers Is Nothing Then Exit Sub
    If loUsers.DataBodyRange Is Nothing Then Exit Sub

    For Each lr In loUsers.ListRows
        If StrComp(CStr(Nz(lr.Range.Cells(1, 1).Value, "")), userName, vbTextCompare) = 0 Then
            lr.Range.Cells(1, 5).Value = False
            Audit_Log "T_USERS", "INACTIVATE", userName, "Ativo", True, False, "frmUsuarios"
            Log_Add "SECURITY", userName, "USER_INACTIVE"
            Exit For
        End If
    Next lr

    LoadUsuarios
    ClearForm

    Exit Sub
EH:
    MsgBox "Erro ao inativar usuário: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnFechar_Click()
    Unload Me
End Sub

Private Sub ClearForm()
    mLoading = True
    txtUserName.Text = ""
    txtNome.Text = ""
    txtEmail.Text = ""
    If cboRole.ListCount > 0 Then
        cboRole.ListIndex = 0
    End If
    chkAtivo.Value = True
    lblStatus.Caption = "Pronto para novo cadastro."
    mCurrentUser = ""
    lstUsuarios.ListIndex = -1
    mLoading = False
End Sub

Private Function AddLabel(ByVal name As String, ByVal caption As String, ByVal leftPos As Single, ByVal topPos As Single) As MSForms.Label
    Dim lbl As MSForms.Label
    Set lbl = Me.Controls.Add("Forms.Label.1", name)
    With lbl
        .Caption = caption
        .Left = leftPos
        .Top = topPos
        .Width = 160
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
        .Width = 80
        .Height = 24
    End With
    Set AddButton = btn
End Function
