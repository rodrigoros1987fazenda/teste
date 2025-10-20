VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmHome
   Caption         =   "frmHome"
   ClientHeight    =   4200
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   7200
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmHome"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MARGIN As Long = 16
Private Const BTN_WIDTH As Single = 150
Private Const BTN_HEIGHT As Single = 64
Private Const BTN_GAP As Single = 18
Private Const BTN_COLUMNS As Long = 3

Private mButtonHandlers As Collection
Private lblResumoTop As MSForms.Label
Private txtBuscaGlobal As MSForms.TextBox
Private WithEvents btnBuscarGlobal As MSForms.CommandButton

Private Sub UserForm_Initialize()
    On Error GoTo EH

    Me.Caption = "RRConsultoria — Mini ERP"
    Me.Width = 760
    Me.Height = 460

    Set mButtonHandlers = New Collection

    BuildSummaryPanel
    BuildSearchPanel
    CreateActionButtons
    RefreshSummary

    Exit Sub
EH:
    UI_Err "frmHome.Initialize", Err
End Sub

Private Sub UserForm_Activate()
    RefreshSummary
End Sub

Private Sub UserForm_Terminate()
    On Error Resume Next
    Set lblResumoTop = Nothing
    Set txtBuscaGlobal = Nothing
    Set btnBuscarGlobal = Nothing
    Set mButtonHandlers = Nothing
End Sub

Friend Sub HandleAction(ByVal actionKey As String)
    On Error GoTo EH
    If Len(Trim$(Nz(actionKey, vbNullString))) = 0 Then Exit Sub
    Home_Handle actionKey
    RefreshSummary
    Exit Sub
EH:
    UI_Err "frmHome.HandleAction", Err
End Sub

Private Sub btnBuscarGlobal_Click()
    On Error GoTo EH
    Home_SearchDispatch Nz(txtBuscaGlobal.Text, vbNullString)
    RefreshSummary
    Exit Sub
EH:
    UI_Err "frmHome.Buscar", Err
End Sub

Private Sub txtBuscaGlobal_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        btnBuscarGlobal_Click
    End If
End Sub

Private Sub BuildSummaryPanel()
    On Error GoTo EH

    Set lblResumoTop = Me.Controls.Add("Forms.Label.1", "lblResumoTop", True)
    With lblResumoTop
        .Left = MARGIN
        .Top = MARGIN
        .Width = Me.InsideWidth - (2 * MARGIN)
        .Height = 48
        .Caption = "Preparando resumo..."
        .WordWrap = True
        .Font.Size = 12
    End With

    Exit Sub
EH:
    UI_Err "frmHome.BuildSummaryPanel", Err
End Sub

Private Sub BuildSearchPanel()
    On Error GoTo EH

    Dim topPos As Single
    topPos = lblResumoTop.Top + lblResumoTop.Height + 6

    Set txtBuscaGlobal = Me.Controls.Add("Forms.TextBox.1", "txtBuscaGlobal", True)
    With txtBuscaGlobal
        .Left = MARGIN
        .Top = topPos
        .Width = Me.InsideWidth - (2 * MARGIN) - 120
        .Height = 24
    End With

    Set btnBuscarGlobal = Me.Controls.Add("Forms.CommandButton.1", "btnBuscarGlobal", True)
    With btnBuscarGlobal
        .Caption = "Buscar"
        .Accelerator = "B"
        .Left = txtBuscaGlobal.Left + txtBuscaGlobal.Width + 8
        .Top = topPos - 1
        .Width = 100
        .Height = 26
    End With

    Exit Sub
EH:
    UI_Err "frmHome.BuildSearchPanel", Err
End Sub

Private Sub CreateActionButtons()
    On Error GoTo EH

    Dim specs As Variant
    specs = Array( _
        Array("Cadastros (&C)", "C", "CADASTROS"), _
        Array("Produção (&P)", "P", "PRODUCAO"), _
        Array("Financeiro (&F)", "F", "FINANCEIRO"), _
        Array("Relatórios (&R)", "R", "RELATORIOS"), _
        Array("Configurações (&G)", "G", "CONFIGURACOES"), _
        Array("Ajuda (&A)", "A", "AJUDA") _
    )

    Dim topPos As Single
    topPos = txtBuscaGlobal.Top + txtBuscaGlobal.Height + 20

    Dim totalWidth As Single
    totalWidth = BTN_COLUMNS * BTN_WIDTH + (BTN_COLUMNS - 1) * BTN_GAP

    Dim leftStart As Single
    leftStart = (Me.InsideWidth - totalWidth) / 2
    If leftStart < MARGIN Then leftStart = MARGIN

    Dim idx As Long
    Dim col As Long
    Dim row As Long
    Dim btn As MSForms.CommandButton
    Dim handler As clsActionButton

    For idx = LBound(specs) To UBound(specs)
        row = Int((idx - LBound(specs)) / BTN_COLUMNS)
        col = (idx - LBound(specs)) Mod BTN_COLUMNS

        Set btn = Me.Controls.Add("Forms.CommandButton.1", "btnAction" & CStr(idx), True)
        With btn
            .Caption = specs(idx)(0)
            .Accelerator = specs(idx)(1)
            .Tag = specs(idx)(2)
            .Width = BTN_WIDTH
            .Height = BTN_HEIGHT
            .Left = leftStart + col * (BTN_WIDTH + BTN_GAP)
            .Top = topPos + row * (BTN_HEIGHT + BTN_GAP)
            .TakeFocusOnClick = False
        End With

        Set handler = New clsActionButton
        handler.Initialize btn, Me
        mButtonHandlers.Add handler
    Next idx

    Exit Sub
EH:
    UI_Err "frmHome.CreateActionButtons", Err
End Sub

Private Sub RefreshSummary()
    On Error GoTo EH
    If lblResumoTop Is Nothing Then Exit Sub
    lblResumoTop.Caption = BuildSummaryText()
    Exit Sub
EH:
    UI_Err "frmHome.RefreshSummary", Err
End Sub

Private Function BuildSummaryText() As String
    On Error GoTo EH
    Dim empresa As String
    empresa = Nz(Cfg_Get("Empresa_Nome", "RRConsultoria"), "RRConsultoria")

    BuildSummaryText = "Empresa: " & empresa & _
                       " | OS Abertas: " & CStr(Dash_OS_Abertas()) & _
                       " | Em Produção: " & CStr(Dash_OS_EmProducao()) & _
                       " | A Receber (30d): R$ " & Format(Dash_Receber_30d(), "#,##0.00") & _
                       " | Estoque Crítico: " & CStr(Dash_EstoqueCritico())
    Exit Function
EH:
    BuildSummaryText = "Resumo indisponível no momento."
End Function
