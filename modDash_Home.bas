Attribute VB_Name = "modDash_Home"
Option Explicit

'------------------------------------------------------------------------------
' Dashboard helpers consumed by frmHome to keep the summary resilient.
'------------------------------------------------------------------------------
Public Function Dash_OS_Abertas() As Long
    On Error GoTo CleanFail
    Dash_OS_Abertas = CountOsByStatus("ABERTA")
    Exit Function
CleanFail:
    Dash_OS_Abertas = 0
End Function

Public Function Dash_OS_EmProducao() As Long
    On Error GoTo CleanFail
    Dash_OS_EmProducao = CountOsByStatus("EMPRODUCAO")
    Exit Function
CleanFail:
    Dash_OS_EmProducao = 0
End Function

Public Function Dash_Receber_30d() As Double
    On Error GoTo CleanFail

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim vencCol As ListColumn
    Dim valorCol As ListColumn
    Dim statusCol As ListColumn
    Dim dataLimite As Date
    Dim statusVal As String
    Dim vencimento As Variant
    Dim valor As Double
    Dim arrVenc As Variant
    Dim arrValor As Variant
    Dim arrStatus As Variant
    Dim i As Long

    Set wb = Excel.ThisWorkbook
    On Error Resume Next
    Set ws = wb.Worksheets("_FIN_RECEBER")
    If ws Is Nothing Then GoTo CleanFail
    Set lo = ws.ListObjects("T_RECEBER")
    If lo Is Nothing Then GoTo CleanFail
    If lo.DataBodyRange Is Nothing Then GoTo CleanFail
    On Error GoTo CleanFail

    Set vencCol = lo.ListColumns("Vencimento")
    Set valorCol = lo.ListColumns("Valor")
    Set statusCol = lo.ListColumns("Status")
    If vencCol Is Nothing Or valorCol Is Nothing Or statusCol Is Nothing Then GoTo CleanFail

    dataLimite = Date + 30
    arrVenc = vencCol.DataBodyRange.Value
    arrValor = valorCol.DataBodyRange.Value
    arrStatus = statusCol.DataBodyRange.Value

    For i = 1 To UBound(arrVenc, 1)
        vencimento = arrVenc(i, 1)
        statusVal = Nz(arrStatus(i, 1), vbNullString)
        If StrComp(statusVal, "A_VENCER", vbTextCompare) = 0 Or _
           StrComp(statusVal, "VENCIDO", vbTextCompare) = 0 Then
            If IsDate(vencimento) Then
                If CDate(vencimento) <= dataLimite Then
                    valor = Nz(arrValor(i, 1), 0#)
                    Dash_Receber_30d = Dash_Receber_30d + CDbl(valor)
                End If
            End If
        End If
    Next i

    Exit Function
CleanFail:
    Dash_Receber_30d = 0
End Function

Public Function Dash_EstoqueCritico() As Long
    On Error GoTo CleanFail

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim colAtual As ListColumn
    Dim colMin As ListColumn
    Dim arrAtual As Variant
    Dim arrMin As Variant
    Dim i As Long
    Dim atual As Double
    Dim minimo As Double

    Set wb = Excel.ThisWorkbook
    On Error Resume Next
    Set ws = wb.Worksheets("_D_Material")
    If ws Is Nothing Then GoTo CleanFail
    Set lo = ws.ListObjects("T_Material")
    If lo Is Nothing Then GoTo CleanFail
    If lo.DataBodyRange Is Nothing Then GoTo CleanFail
    On Error GoTo CleanFail

    Set colAtual = Nothing
    On Error Resume Next
    Set colAtual = lo.ListColumns("EstoqueAtual")
    On Error GoTo CleanFail
    If colAtual Is Nothing Then GoTo CleanFail

    Set colMin = lo.ListColumns("EstoqueMin")
    If colMin Is Nothing Then GoTo CleanFail

    arrAtual = colAtual.DataBodyRange.Value
    arrMin = colMin.DataBodyRange.Value

    If Not IsArray(arrAtual) Or Not IsArray(arrMin) Then GoTo CleanFail

    For i = 1 To UBound(arrAtual, 1)
        atual = Nz(arrAtual(i, 1), 0#)
        minimo = Nz(arrMin(i, 1), 0#)
        If minimo > 0 And atual < minimo Then
            Dash_EstoqueCritico = Dash_EstoqueCritico + 1
        End If
    Next i

    Exit Function
CleanFail:
    Dash_EstoqueCritico = 0
End Function

Private Function CountOsByStatus(ByVal statusName As String) As Long
    On Error GoTo CleanFail

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim statusCol As ListColumn
    Dim cell As Range

    Set wb = Excel.ThisWorkbook
    On Error Resume Next
    Set ws = wb.Worksheets("_OS_HDR")
    If ws Is Nothing Then Exit Function
    Set lo = ws.ListObjects("T_OS_HDR")
    If lo Is Nothing Then Exit Function
    If lo.DataBodyRange Is Nothing Then Exit Function
    Set statusCol = lo.ListColumns("Status")
    If statusCol Is Nothing Then Exit Function
    On Error GoTo CleanFail

    For Each cell In statusCol.DataBodyRange.Cells
        If StrComp(Nz(cell.Value, vbNullString), statusName, vbTextCompare) = 0 Then
            CountOsByStatus = CountOsByStatus + 1
        End If
    Next cell

    Exit Function
CleanFail:
    CountOsByStatus = 0
End Function
