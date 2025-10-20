Attribute VB_Name = "modRefIntegrity"
Option Explicit

' =============================================================================
' Module: modRefIntegrity
' Description: Validação de integridade referencial básica.
' =============================================================================

Private mLastError As String

Public Function Ref_CheckDeleteCliente(ByVal idCliente As String) As Boolean
    mLastError = ""

    If LenB(Trim$(idCliente)) = 0 Then
        Ref_CheckDeleteCliente = True
        Exit Function
    End If

    If ExistsInTable("_OS_HDR", "T_OS_HDR", "ID_Cliente", idCliente) Then
        mLastError = "Cliente vinculado a ordens de serviço."
        Exit Function
    End If

    If ExistsInTable("_FIN_RECEBER", "T_RECEBER", "ID_Cliente", idCliente) Then
        mLastError = "Cliente possui títulos a receber vinculados."
        Exit Function
    End If

    Ref_CheckDeleteCliente = True
End Function

Public Function Ref_CheckDeleteFornecedor(ByVal idFornecedor As String) As Boolean
    mLastError = ""

    If LenB(Trim$(idFornecedor)) = 0 Then
        Ref_CheckDeleteFornecedor = True
        Exit Function
    End If

    If ExistsInTable("_FIN_PAGAR", "T_PAGAR", "Fornecedor", idFornecedor) Then
        mLastError = "Fornecedor possui títulos a pagar vinculados."
        Exit Function
    End If

    If ExistsInTable("_D_Material", "T_Material", "FornPadrao", idFornecedor) Then
        mLastError = "Fornecedor associado como padrão em materiais."
        Exit Function
    End If

    Ref_CheckDeleteFornecedor = True
End Function

Public Function Ref_LastError() As String
    Ref_LastError = mLastError
End Function

Public Sub Ref_BlockIfFalse(ByVal ok As Boolean)
    If Not ok Then
        If LenB(mLastError) = 0 Then
            mLastError = "Operação bloqueada por integridade referencial."
        End If
        Err.Raise vbObjectError + 604, "modRefIntegrity", mLastError
    End If
End Sub

Private Function ExistsInTable(ByVal shName As String, ByVal tblName As String, ByVal colName As String, ByVal valueToFind As String) As Boolean
    Dim lo As ListObject
    Dim lr As ListRow
    Dim colIndex As Long

    Set lo = Repo_GetTable(shName, tblName)
    If lo Is Nothing Then Exit Function
    If lo.DataBodyRange Is Nothing Then Exit Function

    On Error Resume Next
    colIndex = lo.ListColumns(colName).Index
    On Error GoTo 0
    If colIndex = 0 Then Exit Function

    For Each lr In lo.ListRows
        If StrComp(CStr(Nz(lr.Range.Cells(1, colIndex).Value, "")), valueToFind, vbTextCompare) = 0 Then
            ExistsInTable = True
            Exit For
        End If
    Next lr
End Function
