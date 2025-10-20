Attribute VB_Name = "modUtils"
Option Explicit

' ============================================================================
' Module: modUtils
' Description: Utilitários gerais para o Mini-ERP RRConsultoria.
' ============================================================================

Public Sub SafeApp(Optional ByVal isOn As Boolean = False)
    On Error GoTo EH

    ' Empilha estados originais para permitir chamadas aninhadas seguras.
    Static sLevel As Long
    Static sScreenUpdating As Boolean
    Static sEnableEvents As Boolean
    Static sCalculation As XlCalculation

    If isOn Then
        ' Restaura apenas quando todas as chamadas de proteção já saíram.
        If sLevel > 0 Then
            sLevel = sLevel - 1
        End If

        If sLevel = 0 Then
            Application.ScreenUpdating = sScreenUpdating
            Application.EnableEvents = sEnableEvents
            Application.Calculation = sCalculation
        End If
    Else
        If sLevel = 0 Then
            sScreenUpdating = Application.ScreenUpdating
            sEnableEvents = Application.EnableEvents
            sCalculation = Application.Calculation
        End If

        sLevel = sLevel + 1

        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.Calculation = xlCalculationManual
    End If

    Exit Sub
EH:
    MsgBox "Ocorreu um erro em SafeApp: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Public Function EnsureSheet(ByVal shName As String, Optional ByVal makeVisible As Boolean = False) As Worksheet
    On Error GoTo EH

    Dim wb As Workbook
    Dim ws As Worksheet

    Set wb = ThisWorkbook

    For Each ws In wb.Worksheets
        If StrComp(ws.Name, shName, vbTextCompare) = 0 Then
            Set EnsureSheet = ws
            Exit For
        End If
    Next ws

    If EnsureSheet Is Nothing Then
        Set EnsureSheet = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        EnsureSheet.Name = shName
    End If

    If makeVisible Then
        EnsureSheet.Visible = xlSheetVisible
    Else
        EnsureSheet.Visible = xlSheetVeryHidden
    End If

    Exit Function
EH:
    MsgBox "Ocorreu um erro em EnsureSheet: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function EnsureTable(ByVal sh As Worksheet, ByVal tblName As String, ByVal headers As Variant, Optional ByVal startCell As String = "A1") As ListObject
    On Error GoTo EH

    Dim lo As ListObject
    Dim headerCount As Long
    Dim firstCell As Range
    Dim totalRows As Long
    Dim idx As Long
    Dim headerArr() As Variant

    If IsArray(headers) Then
        headerCount = UBound(headers) - LBound(headers) + 1
        headerArr = headers
    Else
        headerCount = 1
        ReDim headerArr(1 To 1)
        headerArr(1) = headers
    End If

    Set firstCell = sh.Range(startCell)

    On Error Resume Next
    Set lo = sh.ListObjects(tblName)
    On Error GoTo EH

    If lo Is Nothing Then
        Set lo = sh.ListObjects.Add(xlSrcRange, firstCell.Resize(1, headerCount), , xlYes)
        lo.Name = tblName
    Else
        If lo.HeaderRowRange.Cells(1, 1).Address(False, False) <> firstCell.Address(False, False) Then
            totalRows = 1
            If Not lo.DataBodyRange Is Nothing Then
                totalRows = lo.DataBodyRange.Rows.Count + 1
            End If
            lo.Resize firstCell.Resize(totalRows, headerCount)
        ElseIf lo.Range.Columns.Count <> headerCount Then
            totalRows = 1
            If Not lo.DataBodyRange Is Nothing Then
                totalRows = lo.DataBodyRange.Rows.Count + 1
            End If
            lo.Resize firstCell.Resize(totalRows, headerCount)
        End If

        If StrComp(lo.Name, tblName, vbTextCompare) <> 0 Then
            lo.Name = tblName
        End If
    End If

    lo.ShowHeaders = True

    If Not lo.HeaderRowRange Is Nothing Then
        For idx = 1 To headerCount
            lo.HeaderRowRange.Cells(1, idx).Value = headerArr(LBound(headerArr) + idx - 1)
        Next idx
    End If

    Set EnsureTable = lo

    Exit Function
EH:
    MsgBox "Ocorreu um erro em EnsureTable: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function Nz(ByVal v As Variant, Optional ByVal alt As Variant) As Variant
    On Error GoTo EH

    If IsMissing(alt) Then
        alt = ""
    End If

    If IsError(v) Then
        Nz = alt
    ElseIf IsObject(v) Then
        If v Is Nothing Then
            Nz = alt
        Else
            Nz = v
        End If
    ElseIf IsNull(v) Then
        Nz = alt
    ElseIf IsEmpty(v) Then
        Nz = alt
    ElseIf VarType(v) = vbString Then
        If LenB(v) = 0 Then
            Nz = alt
        Else
            Nz = v
        End If
    Else
        Nz = v
    End If

    Exit Function
EH:
    MsgBox "Ocorreu um erro em Nz: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function FxTodayStr() As String
    On Error GoTo EH

    FxTodayStr = Format$(Date, "yyyy-mm-dd")
    Exit Function
EH:
    MsgBox "Ocorreu um erro em FxTodayStr: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function FxNowStr() As String
    On Error GoTo EH

    FxNowStr = Format$(Now, "yyyy-mm-dd hh:nn:ss")
    Exit Function
EH:
    MsgBox "Ocorreu um erro em FxNowStr: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function FxNextSeq(ByVal keyName As String, ByVal pad As Long, Optional ByVal yearScoped As Boolean = False) As String
    On Error GoTo EH

    Dim seqKey As String
    Dim findKey As Range
    Dim nextValue As Long
    Dim storageKey As String
    Dim cfgSheet As Worksheet
    Dim lastRow As Long

    Set cfgSheet = EnsureSheet("_CFG")

    storageKey = keyName
    If yearScoped Then
        storageKey = storageKey & "_" & Format$(Date, "yyyy")
    End If

    With cfgSheet
        Set findKey = .Columns(1).Find(What:=storageKey, LookIn:=xlValues, LookAt:=xlWhole, SearchOrder:=xlByRows, SearchDirection:=xlNext, MatchCase:=False)
        If findKey Is Nothing Then
            If Application.WorksheetFunction.CountA(.Cells) = 0 Then
                lastRow = 1
            Else
                lastRow = .Cells(.Rows.Count, 1).End(xlUp).Row + 1
            End If
            .Cells(lastRow, 1).Value = storageKey
            nextValue = 1
        Else
            If IsNumeric(findKey.Offset(0, 1).Value) Then
                nextValue = CLng(findKey.Offset(0, 1).Value) + 1
            Else
                nextValue = 1
            End If
            findKey.Offset(0, 1).Value = nextValue
        End If

        If findKey Is Nothing Then
            .Cells(lastRow, 2).Value = nextValue
        End If
    End With

    If pad <= 0 Then
        pad = 1
    End If

    seqKey = Format$(nextValue, String$(pad, "0"))
    If yearScoped Then
        seqKey = seqKey & "_" & Format$(Date, "yyyy")
    End If

    FxNextSeq = seqKey

    Exit Function
EH:
    MsgBox "Ocorreu um erro em FxNextSeq: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function FxYesNo(ByVal b As Boolean) As String
    On Error GoTo EH

    If b Then
        FxYesNo = "Sim"
    Else
        FxYesNo = "Não"
    End If

    Exit Function
EH:
    MsgBox "Ocorreu um erro em FxYesNo: " & Err.Description, vbExclamation, "RRConsultoria"
End Function

Public Function DefaultFolder() As String
    On Error GoTo EH

    Dim candidate As String
    Dim userProfile As String
    Dim documentsPath As String

    candidate = vbNullString

    On Error Resume Next
    candidate = CurDir$
    On Error GoTo EH

    If LenB(candidate) = 0 Then
        candidate = vbNullString
    ElseIf LenB(Dir$(candidate, vbDirectory)) = 0 Then
        candidate = vbNullString
    End If

    If LenB(candidate) = 0 Then
        userProfile = Environ$("USERPROFILE")
        If LenB(userProfile) = 0 Then
            userProfile = Environ$("HOMEDRIVE") & Environ$("HOMEPATH")
        End If

        If LenB(userProfile) <> 0 Then
            documentsPath = userProfile & "\Documents"
            If LenB(Dir$(documentsPath, vbDirectory)) <> 0 Then
                candidate = documentsPath
            Else
                candidate = userProfile
            End If
        End If
    End If

    If LenB(candidate) = 0 Then
        candidate = "C:\"
    End If

    DefaultFolder = candidate

    Exit Function
EH:
    MsgBox "Ocorreu um erro em DefaultFolder: " & Err.Description, vbExclamation, "RRConsultoria"
End Function
