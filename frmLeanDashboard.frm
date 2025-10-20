VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmLeanDashboard 
   Caption         =   "frmLeanDashboard"
   ClientHeight    =   5400
   ClientLeft      =   45
   ClientTop       =   360
   ClientWidth     =   7800
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmLeanDashboard"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const GAP As Long = 12

Private mpMain As MSForms.MultiPage

' Página OEE
Private txtOeeIni As MSForms.TextBox
Private txtOeeFim As MSForms.TextBox
Private txtOeeMaq As MSForms.TextBox
Private btnOeeGerar As MSForms.CommandButton
Private lstOee As MSForms.ListBox

' Página Lead Time
Private txtLeadOS As MSForms.TextBox
Private lblLeadInfo As MSForms.Label
Private btnLeadCalcular As MSForms.CommandButton

' Página Indicadores
Private txtDemanda As MSForms.TextBox
Private txtHorasDisp As MSForms.TextBox
Private txtThIni As MSForms.TextBox
Private txtThFim As MSForms.TextBox
Private lblTakt As MSForms.Label
Private lblThrough As MSForms.Label
Private btnIndicadores As MSForms.CommandButton

Private btnExportar As MSForms.CommandButton

Private Sub UserForm_Initialize()
    Me.Caption = "Painel Lean"
    Me.Width = 560
    Me.Height = 420

    Set mpMain = Me.Controls.Add("Forms.MultiPage.1", "mpMain")
    With mpMain
        .Left = GAP
        .Top = GAP
        .Width = Me.Width - (2 * GAP)
        .Height = Me.Height - 80
        .TabOrientation = fmTabOrientationTop
        .Style = fmTabStyleButtons
        If .Pages.Count > 0 Then
            Dim idx As Long
            For idx = .Pages.Count - 1 To 0 Step -1
                .Pages.Remove idx
            Next idx
        End If
        .Pages.Add.Caption = "OEE Diário"
        .Pages.Add.Caption = "Lead Time"
        .Pages.Add.Caption = "Indicadores"
    End With

    SetupOeePage
    SetupLeadPage
    SetupIndicatorsPage

    Set btnExportar = Me.Controls.Add("Forms.CommandButton.1", "btnExportar")
    With btnExportar
        .Caption = "Exportar PDF"
        .Width = 110
        .Height = 24
        .Left = Me.Width - .Width - GAP
        .Top = Me.Height - .Height - GAP
    End With

    txtOeeIni.Text = Format$(Date - 6, "dd/mm/yyyy")
    txtOeeFim.Text = Format$(Date, "dd/mm/yyyy")
    txtThIni.Text = txtOeeIni.Text
    txtThFim.Text = txtOeeFim.Text
    txtHorasDisp.Text = CStr(Cfg_GetNum("Lean_HorasPlanejadasDia", 8#))
    txtDemanda.Text = "0"

    RefreshOeeList
    UpdateLeadInfo
    UpdateIndicators
End Sub

Private Sub SetupOeePage()
    Dim page As MSForms.Page
    Dim lbl As MSForms.Label

    Set page = mpMain.Pages(0)

    Set lbl = page.Controls.Add("Forms.Label.1")
    lbl.Caption = "Data Inicial"
    lbl.Left = GAP
    lbl.Top = GAP
    Set txtOeeIni = page.Controls.Add("Forms.TextBox.1")
    txtOeeIni.Left = lbl.Left
    txtOeeIni.Top = lbl.Top + 16
    txtOeeIni.Width = 90

    Set lbl = page.Controls.Add("Forms.Label.1")
    lbl.Caption = "Data Final"
    lbl.Left = txtOeeIni.Left + txtOeeIni.Width + GAP
    lbl.Top = GAP
    Set txtOeeFim = page.Controls.Add("Forms.TextBox.1")
    txtOeeFim.Left = lbl.Left
    txtOeeFim.Top = lbl.Top + 16
    txtOeeFim.Width = 90

    Set lbl = page.Controls.Add("Forms.Label.1")
    lbl.Caption = "Máquina (opcional)"
    lbl.Left = txtOeeFim.Left + txtOeeFim.Width + GAP
    lbl.Top = GAP
    Set txtOeeMaq = page.Controls.Add("Forms.TextBox.1")
    txtOeeMaq.Left = lbl.Left
    txtOeeMaq.Top = lbl.Top + 16
    txtOeeMaq.Width = 120

    Set btnOeeGerar = page.Controls.Add("Forms.CommandButton.1")
    With btnOeeGerar
        .Caption = "Calcular"
        .Left = txtOeeMaq.Left + txtOeeMaq.Width + GAP
        .Top = txtOeeMaq.Top
        .Width = 80
        .Height = 22
    End With

    Set lstOee = page.Controls.Add("Forms.ListBox.1")
    With lstOee
        .Left = GAP
        .Top = txtOeeMaq.Top + txtOeeMaq.Height + GAP
        .Width = page.Width - (2 * GAP)
        .Height = page.Height - .Top - GAP
        .ColumnCount = 9
        .ColumnHeads = False
        .IntegralHeight = False
        .ColumnWidths = "70;80;60;90;90;90;70;60;70"
    End With
End Sub

Private Sub SetupLeadPage()
    Dim page As MSForms.Page
    Dim lbl As MSForms.Label

    Set page = mpMain.Pages(1)

    Set lbl = page.Controls.Add("Forms.Label.1")
    lbl.Caption = "ID da OS"
    lbl.Left = GAP
    lbl.Top = GAP
    Set txtLeadOS = page.Controls.Add("Forms.TextBox.1")
    txtLeadOS.Left = lbl.Left
    txtLeadOS.Top = lbl.Top + 16
    txtLeadOS.Width = 120

    Set btnLeadCalcular = page.Controls.Add("Forms.CommandButton.1")
    With btnLeadCalcular
        .Caption = "Calcular"
        .Left = txtLeadOS.Left + txtLeadOS.Width + GAP
        .Top = txtLeadOS.Top
        .Width = 80
        .Height = 22
    End With

    Set lblLeadInfo = page.Controls.Add("Forms.Label.1")
    With lblLeadInfo
        .Caption = "Informe a OS para calcular o Lead Time."
        .Left = GAP
        .Top = btnLeadCalcular.Top + btnLeadCalcular.Height + GAP
        .Width = page.Width - (2 * GAP)
        .Height = 60
        .WordWrap = True
    End With
End Sub

Private Sub SetupIndicatorsPage()
    Dim page As MSForms.Page
    Dim lbl As MSForms.Label
    Dim topPos As Long

    Set page = mpMain.Pages(2)
    topPos = GAP

    Set lbl = page.Controls.Add("Forms.Label.1")
    lbl.Caption = "Demanda/dia"
    lbl.Left = GAP
    lbl.Top = topPos
    Set txtDemanda = page.Controls.Add("Forms.TextBox.1")
    txtDemanda.Left = lbl.Left
    txtDemanda.Top = lbl.Top + 16
    txtDemanda.Width = 80

    Set lbl = page.Controls.Add("Forms.Label.1")
    lbl.Caption = "Horas disponíveis"
    lbl.Left = txtDemanda.Left + txtDemanda.Width + GAP
    lbl.Top = topPos
    Set txtHorasDisp = page.Controls.Add("Forms.TextBox.1")
    txtHorasDisp.Left = lbl.Left
    txtHorasDisp.Top = lbl.Top + 16
    txtHorasDisp.Width = 80

    Set lbl = page.Controls.Add("Forms.Label.1")
    lbl.Caption = "Período Throughput (ini)"
    lbl.Left = txtHorasDisp.Left + txtHorasDisp.Width + GAP
    lbl.Top = topPos
    Set txtThIni = page.Controls.Add("Forms.TextBox.1")
    txtThIni.Left = lbl.Left
    txtThIni.Top = lbl.Top + 16
    txtThIni.Width = 90

    Set lbl = page.Controls.Add("Forms.Label.1")
    lbl.Caption = "Período Throughput (fim)"
    lbl.Left = txtThIni.Left + txtThIni.Width + GAP
    lbl.Top = topPos
    Set txtThFim = page.Controls.Add("Forms.TextBox.1")
    txtThFim.Left = lbl.Left
    txtThFim.Top = lbl.Top + 16
    txtThFim.Width = 90

    Set btnIndicadores = page.Controls.Add("Forms.CommandButton.1")
    With btnIndicadores
        .Caption = "Atualizar"
        .Left = txtThFim.Left + txtThFim.Width + GAP
        .Top = txtThFim.Top
        .Width = 80
        .Height = 22
    End With

    topPos = txtThFim.Top + txtThFim.Height + (2 * GAP)

    Set lbl = page.Controls.Add("Forms.Label.1")
    lbl.Caption = "Takt Time (segundos/peça):"
    lbl.Left = GAP
    lbl.Top = topPos
    lbl.Width = 200
    Set lblTakt = page.Controls.Add("Forms.Label.1")
    lblTakt.Left = lbl.Left + lbl.Width + GAP
    lblTakt.Top = topPos
    lblTakt.Width = 120

    topPos = topPos + 24
    Set lbl = page.Controls.Add("Forms.Label.1")
    lbl.Caption = "Throughput médio (OS/dia):"
    lbl.Left = GAP
    lbl.Top = topPos
    lbl.Width = 200
    Set lblThrough = page.Controls.Add("Forms.Label.1")
    lblThrough.Left = lbl.Left + lbl.Width + GAP
    lblThrough.Top = topPos
    lblThrough.Width = 120
End Sub

Private Sub btnOeeGerar_Click()
    On Error GoTo EH

    Dim dtIni As Date
    Dim dtFim As Date

    dtIni = ParseDate(Trim$(txtOeeIni.Text))
    dtFim = ParseDate(Trim$(txtOeeFim.Text))

    If dtIni = 0 Or dtFim = 0 Then
        MsgBox "Informe datas válidas para o cálculo.", vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    If dtFim < dtIni Then
        MsgBox "A data final deve ser posterior à inicial.", vbExclamation, "RRConsultoria"
        Exit Sub
    End If

    Lean_PreencherTabelaDia dtIni, dtFim, Trim$(txtOeeMaq.Text)
    RefreshOeeList
    Exit Sub
EH:
    MsgBox "Erro ao calcular OEE: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub RefreshOeeList()
    Dim lo As ListObject
    Dim row As ListRow
    Dim arr()
    Dim idx As Long

    lstOee.Clear

    Set lo = Repo_GetTable("_LEAN_DASH", "T_KPI_DIA")
    If lo Is Nothing Or lo.DataBodyRange Is Nothing Then Exit Sub

    If lo.ListRows.Count = 0 Then Exit Sub

    ReDim arr(0 To lo.ListRows.Count - 1, 0 To 8)

    idx = 0
    For Each row In lo.ListRows
        arr(idx, 0) = Nz(Repo_GetValue(row, "Data"), "")
        arr(idx, 1) = Nz(Repo_GetValue(row, "Maq"), "")
        arr(idx, 2) = FormatNumberSafe(Repo_GetValue(row, "OEE"))
        arr(idx, 3) = FormatNumberSafe(Repo_GetValue(row, "Disponibilidade"))
        arr(idx, 4) = FormatNumberSafe(Repo_GetValue(row, "Performance"))
        arr(idx, 5) = FormatNumberSafe(Repo_GetValue(row, "Qualidade"))
        arr(idx, 6) = Nz(Repo_GetValue(row, "Takt"), 0)
        arr(idx, 7) = Nz(Repo_GetValue(row, "WIP"), 0)
        arr(idx, 8) = Nz(Repo_GetValue(row, "Throughput"), 0)
        idx = idx + 1
    Next row

    lstOee.List = arr
End Sub

Private Function FormatNumberSafe(ByVal value As Variant) As String
    If IsNumeric(value) Then
        FormatNumberSafe = Format$(CDbl(value), "0.0%")
    Else
        FormatNumberSafe = "0%"
    End If
End Function

Private Sub btnLeadCalcular_Click()
    UpdateLeadInfo
End Sub

Private Sub UpdateLeadInfo()
    On Error GoTo EH

    Dim idOS As String
    Dim leadDias As Double
    Dim hdr As Object

    idOS = Trim$(Nz(txtLeadOS.Text, ""))
    If Len(idOS) = 0 Then
        lblLeadInfo.Caption = "Informe a OS para calcular o Lead Time."
        Exit Sub
    End If

    Set hdr = OS_Get(idOS)
    If hdr Is Nothing Then
        lblLeadInfo.Caption = "OS não encontrada."
        Exit Sub
    End If

    leadDias = Lean_LeadTime_OS(idOS)

    lblLeadInfo.Caption = "Abertura: " & Nz(hdr("DataAbertura"), "-") & vbCrLf & _
                          "Fechamento: " & Nz(hdr("DataFechamento"), "-") & vbCrLf & _
                          "Status: " & Nz(hdr("Status"), "-") & vbCrLf & _
                          "Lead Time (dias): " & Format$(leadDias, "0.00")
    Exit Sub
EH:
    lblLeadInfo.Caption = "Erro ao calcular Lead Time: " & Err.Description
End Sub

Private Sub btnIndicadores_Click()
    UpdateIndicators
End Sub

Private Sub UpdateIndicators()
    On Error GoTo EH

    Dim demanda As Double
    Dim horasDisp As Double
    Dim takt As Double
    Dim throughput As Double
    Dim dtIni As Date
    Dim dtFim As Date

    demanda = CDbl(ParseDouble(Nz(txtDemanda.Text, 0)))
    horasDisp = CDbl(ParseDouble(Nz(txtHorasDisp.Text, 0)))
    dtIni = ParseDate(Trim$(txtThIni.Text))
    dtFim = ParseDate(Trim$(txtThFim.Text))

    takt = Lean_TaktTime(demanda, horasDisp)

    If dtIni <> 0 And dtFim <> 0 Then
        throughput = Lean_Throughput(dtIni, dtFim)
    Else
        throughput = 0
    End If

    lblTakt.Caption = Format$(takt, "0.00")
    lblThrough.Caption = Format$(throughput, "0.00")
    Exit Sub
EH:
    lblTakt.Caption = "Erro"
    lblThrough.Caption = "Erro"
    MsgBox "Erro ao atualizar indicadores: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Private Sub btnExportar_Click()
    On Error GoTo EH

    Dim msg As String
    Dim path As String

    Select Case mpMain.Value
        Case 0
            path = Print_Lean_OEE_AsPDF(ParseDate(Trim$(txtOeeIni.Text)), _
                                        ParseDate(Trim$(txtOeeFim.Text)), Trim$(txtOeeMaq.Text))
            msg = "PDF gerado em: " & path
        Case 1
            path = Print_Lean_LeadTime_OS(Trim$(txtLeadOS.Text))
            msg = "PDF gerado em: " & path
        Case Else
            msg = "Use as abas específicas para exportar os relatórios OEE ou Lead Time."
    End Select

    MsgBox msg, vbInformation, "RRConsultoria"
    Exit Sub
EH:
    MsgBox "Erro ao exportar PDF: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub
