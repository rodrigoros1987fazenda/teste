Attribute VB_Name = "modPrint"
Option Explicit

' ============================================================================
' Module: modPrint
' Description: Rotinas de impressão/exportação para OS.
' ============================================================================

Public Function Print_OS_AsPDF(ByVal idOS As String) As String
    On Error GoTo EH

    Dim ws As Worksheet
    Dim hdr As Object
    Dim itens As Collection
    Dim reservas As Collection
    Dim aponts As Collection
    Dim rowPtr As Long
    Dim dto As Object
    Dim pdfFolder As String
    Dim pdfFile As String
    Dim fso As Object
    Dim loItens As ListObject
    Dim itemRow As ListRow
    Dim reservaRow As Object
    Dim colItens As Collection

    If Len(idOS) = 0 Then Err.Raise vbObjectError + 1010, , "Informe o ID da OS."

    Set ws = EnsureSheet("_PRN_OS", True)
    ws.Cells.Clear

    Set hdr = OS_Get(idOS)
    Set itens = New Collection
    Set loItens = Repo_GetTable("_OS_ITENS", "T_OS_ITENS")
    If Not loItens Is Nothing And Not loItens.DataBodyRange Is Nothing Then
        For Each itemRow In loItens.ListRows
            If StrComp(Repo_GetValue(itemRow, "ID_OS"), idOS, vbTextCompare) = 0 Then
                Set dto = CreateObject("Scripting.Dictionary")
                dto("ID_ProdServ") = Repo_GetValue(itemRow, "ID_ProdServ")
                dto("Descricao") = Repo_GetValue(itemRow, "Descricao")
                dto("Qtde") = Repo_GetValue(itemRow, "Qtde")
                dto("UM") = Repo_GetValue(itemRow, "UM")
                dto("PrecoUnitPrev") = Repo_GetValue(itemRow, "PrecoUnitPrev")
                dto("Seq") = Repo_GetValue(itemRow, "Roteiro_Seq")
                dto("Processo") = Repo_GetValue(itemRow, "Roteiro_Processo")
                dto("Maq") = Repo_GetValue(itemRow, "Roteiro_Maq")
                dto("Setup") = Repo_GetValue(itemRow, "Roteiro_SetupPrev")
                dto("Tempo") = Repo_GetValue(itemRow, "Roteiro_TempoUnitPrev")
                itens.Add dto
            End If
        Next itemRow
    End If

    Set reservas = Reserva_List(idOS)
    Set aponts = Apont_ListByOS(idOS)

    rowPtr = 1
    With ws
        .Range("A" & rowPtr).Value = "Ordem de Serviço"
        .Range("A" & rowPtr).Font.Bold = True
        rowPtr = rowPtr + 2

        .Range("A" & rowPtr).Value = "ID_OS:" : .Range("B" & rowPtr).Value = Nz(hdr("ID_OS"), idOS)
        .Range("D" & rowPtr).Value = "Cliente:" : .Range("E" & rowPtr).Value = Nz(hdr("ID_Cliente"), "")
        rowPtr = rowPtr + 1
        .Range("A" & rowPtr).Value = "Abertura:" : .Range("B" & rowPtr).Value = Nz(hdr("DataAbertura"), "")
        .Range("D" & rowPtr).Value = "Prazo:" : .Range("E" & rowPtr).Value = Nz(hdr("Prazo"), "")
        rowPtr = rowPtr + 1
        .Range("A" & rowPtr).Value = "Modo Operação:" : .Range("B" & rowPtr).Value = Nz(hdr("ModoOperacao"), "")
        .Range("D" & rowPtr).Value = "Status:" : .Range("E" & rowPtr).Value = Nz(hdr("Status"), "")
        rowPtr = rowPtr + 2

        .Range("A" & rowPtr).Value = "Itens"
        .Range("A" & rowPtr).Font.Bold = True
        rowPtr = rowPtr + 1
        .Range("A" & rowPtr).Value = "Código"
        .Range("B" & rowPtr).Value = "Descrição"
        .Range("C" & rowPtr).Value = "Qtde"
        .Range("D" & rowPtr).Value = "UM"
        .Range("E" & rowPtr).Value = "Preço Prev."
        .Range("A" & rowPtr & ":E" & rowPtr).Font.Bold = True
        rowPtr = rowPtr + 1

        For Each dto In itens
            .Range("A" & rowPtr).Value = Nz(dto("ID_ProdServ"), "")
            .Range("B" & rowPtr).Value = Nz(dto("Descricao"), "")
            .Range("C" & rowPtr).Value = Nz(dto("Qtde"), "")
            .Range("D" & rowPtr).Value = Nz(dto("UM"), "")
            .Range("E" & rowPtr).Value = Nz(dto("PrecoUnitPrev"), "")
            rowPtr = rowPtr + 1
        Next dto

        rowPtr = rowPtr + 1
        .Range("A" & rowPtr).Value = "Roteiro"
        .Range("A" & rowPtr).Font.Bold = True
        rowPtr = rowPtr + 1
        .Range("A" & rowPtr).Value = "Item"
        .Range("B" & rowPtr).Value = "Seq"
        .Range("C" & rowPtr).Value = "Processo"
        .Range("D" & rowPtr).Value = "Máquina"
        .Range("E" & rowPtr).Value = "Setup Prev."
        .Range("F" & rowPtr).Value = "Tempo Unit."
        .Range("A" & rowPtr & ":F" & rowPtr).Font.Bold = True
        rowPtr = rowPtr + 1

        For Each dto In itens
            .Range("A" & rowPtr).Value = Nz(dto("ID_ProdServ"), "")
            .Range("B" & rowPtr).Value = Nz(dto("Seq"), "")
            .Range("C" & rowPtr).Value = Nz(dto("Processo"), "")
            .Range("D" & rowPtr).Value = Nz(dto("Maq"), "")
            .Range("E" & rowPtr).Value = Nz(dto("Setup"), "")
            .Range("F" & rowPtr).Value = Nz(dto("Tempo"), "")
            rowPtr = rowPtr + 1
        Next dto

        rowPtr = rowPtr + 1
        .Range("A" & rowPtr).Value = "Materiais Previstos"
        .Range("A" & rowPtr).Font.Bold = True
        rowPtr = rowPtr + 1
        .Range("A" & rowPtr).Value = "Material"
        .Range("B" & rowPtr).Value = "Qtde"
        .Range("C" & rowPtr).Value = "UM"
        .Range("D" & rowPtr).Value = "Observação"
        .Range("A" & rowPtr & ":D" & rowPtr).Font.Bold = True
        rowPtr = rowPtr + 1

        For Each reservaRow In reservas
            .Range("A" & rowPtr).Value = Nz(reservaRow("ID_Material"), "")
            .Range("B" & rowPtr).Value = Nz(reservaRow("QtdePrev"), "")
            .Range("C" & rowPtr).Value = Nz(reservaRow("UM"), "")
            rowPtr = rowPtr + 1
        Next reservaRow

        rowPtr = rowPtr + 1
        .Range("A" & rowPtr).Value = "Apontamentos"
        .Range("A" & rowPtr).Font.Bold = True
        rowPtr = rowPtr + 1
        .Range("A" & rowPtr).Value = "Data"
        .Range("B" & rowPtr).Value = "Operador"
        .Range("C" & rowPtr).Value = "Máquina"
        .Range("D" & rowPtr).Value = "Início"
        .Range("E" & rowPtr).Value = "Fim"
        .Range("F" & rowPtr).Value = "Boa"
        .Range("G" & rowPtr).Value = "Refugo"
        .Range("H" & rowPtr).Value = "Obs/Ass."
        .Range("A" & rowPtr & ":H" & rowPtr).Font.Bold = True
        rowPtr = rowPtr + 1

        For Each dto In aponts
            .Range("A" & rowPtr).Value = Nz(dto("DataIni"), "")
            .Range("B" & rowPtr).Value = Nz(dto("ID_Func"), "")
            .Range("C" & rowPtr).Value = Nz(dto("ID_Maq"), "")
            .Range("D" & rowPtr).Value = Nz(dto("DataIni"), "")
            .Range("E" & rowPtr).Value = Nz(dto("DataFim"), "")
            .Range("F" & rowPtr).Value = Nz(dto("QtdeBoa"), "")
            .Range("G" & rowPtr).Value = Nz(dto("QtdeRefugo"), "")
            .Range("H" & rowPtr).Value = Nz(dto("Obs"), "")
            rowPtr = rowPtr + 1
        Next dto

        rowPtr = rowPtr + 10
        .Range("A" & rowPtr).Value = "Assinatura Responsável:" : .Range("D" & rowPtr).Value = String$(40, "_")
    End With

    With ws.Range("A1:H" & rowPtr)
        .Borders.LineStyle = xlContinuous
    End With

    pdfFolder = Cfg_Get("PDF_Path", DefaultFolder)
    If Len(pdfFolder) = 0 Then pdfFolder = DefaultFolder
    If Right$(pdfFolder, 1) <> "\" And Right$(pdfFolder, 1) <> "/" Then
        pdfFolder = pdfFolder & Application.PathSeparator
    End If

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(pdfFolder) Then
        On Error Resume Next
        fso.CreateFolder pdfFolder
        On Error GoTo EH
    End If

    pdfFile = pdfFolder & "OS_" & Replace(idOS, ":", "-") & ".pdf"
    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=pdfFile, Quality:=xlQualityStandard, IncludeDocProperties:=True, IgnorePrintAreas:=False, OpenAfterPublish:=False

    Print_OS_AsPDF = pdfFile
    Exit Function
EH:
    MsgBox "Erro ao gerar PDF da OS: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

