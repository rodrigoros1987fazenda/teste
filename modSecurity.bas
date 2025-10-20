Attribute VB_Name = "modSecurity"
Option Explicit

' =============================================================================
' Module: modSecurity
' Description: Rotinas de segurança e permissões.
' =============================================================================

Public Sub Security_Ensure()
    On Error GoTo EH

    Dim ws As Worksheet
    Dim loUsers As ListObject
    Dim loRoles As ListObject
    Dim headersUsers As Variant
    Dim headersRoles As Variant

    headersUsers = Array("UserName", "Nome", "Email", "Role", "Ativo")
    headersRoles = Array("Role", "PermissoesJSON")

    Set ws = EnsureSheet("_SEC")
    Set loUsers = EnsureTable(ws, "T_USERS", headersUsers)
    Set loRoles = EnsureTable(ws, "T_ROLES", headersRoles)

    If Not loRoles Is Nothing Then
        EnsureRole loRoles, "ADMIN", "ABRIR_OS;LIBERAR_OS;APONTAR;FECHAR_OS;VER_FIN;EDITAR_FIN;CONFIG;CADASTROS"
        EnsureRole loRoles, "GERENCIA", "ABRIR_OS;LIBERAR_OS;FECHAR_OS;VER_FIN;CADASTROS"
        EnsureRole loRoles, "PCP", "ABRIR_OS;LIBERAR_OS;APONTAR"
        EnsureRole loRoles, "FINANCEIRO", "VER_FIN;EDITAR_FIN"
        EnsureRole loRoles, "OPERADOR", "APONTAR"
    End If

    If Not loUsers Is Nothing Then
        EnsureDefaultAdmin loUsers
    End If

    Exit Sub
EH:
    MsgBox "Erro ao garantir segurança: " & Err.Description, vbExclamation, "RRConsultoria"
End Sub

Public Function Security_CurrentUser() As String
    Security_CurrentUser = Nz(Environ$("Username"), "USUARIO")
End Function

Public Function Security_UserRole(ByVal userName As String) As String
    On Error GoTo EH

    Dim loUsers As ListObject
    Dim lr As ListRow
    Dim role As String

    Security_UserRole = "OPERADOR"

    Set loUsers = Repo_GetTable("_SEC", "T_USERS")
    If loUsers Is Nothing Then Exit Function
    If loUsers.DataBodyRange Is Nothing Then Exit Function

    For Each lr In loUsers.ListRows
        If StrComp(CStr(Nz(lr.Range.Cells(1, 1).Value, "")), userName, vbTextCompare) = 0 Then
            role = CStr(Nz(lr.Range.Cells(1, 4).Value, "OPERADOR"))
            If LenB(role) = 0 Then role = "OPERADOR"
            Security_UserRole = role
            Exit For
        End If
    Next lr

    Exit Function
EH:
    Security_UserRole = "OPERADOR"
End Function

Public Function Security_Can(ByVal roleOrPerm As String) As Boolean
    On Error GoTo EH

    Dim userRole As String
    Dim perms As String
    Dim tokens As Variant
    Dim token As Variant

    userRole = Security_UserRole(Security_CurrentUser)

    If StrComp(userRole, "ADMIN", vbTextCompare) = 0 Then
        Security_Can = True
        Exit Function
    End If

    If StrComp(userRole, roleOrPerm, vbTextCompare) = 0 Then
        Security_Can = True
        Exit Function
    End If

    perms = GetRolePermissions(userRole)
    If LenB(perms) = 0 Then GoTo ExitPoint

    tokens = Split(perms, ";")
    For Each token In tokens
        If StrComp(Trim$(token), roleOrPerm, vbTextCompare) = 0 Then
            Security_Can = True
            Exit Function
        End If
    Next token

ExitPoint:
    Exit Function
EH:
    Security_Can = False
End Function

Public Sub Security_Require(ByVal roleOrPerm As String)
    If Not Security_Can(roleOrPerm) Then
        Err.Raise vbObjectError + 503, "modSecurity", "Permissão negada: " & roleOrPerm
    End If
End Sub

Private Sub EnsureRole(ByVal lo As ListObject, ByVal roleName As String, ByVal permissions As String)
    Dim findCell As Range
    Dim targetRow As ListRow

    If lo.DataBodyRange Is Nothing Then
        Set targetRow = lo.ListRows.Add
    Else
        Set findCell = lo.ListColumns(1).DataBodyRange.Find(What:=roleName, LookIn:=xlValues, LookAt:=xlWhole)
        If findCell Is Nothing Then
            Set targetRow = lo.ListRows.Add
        Else
            Set targetRow = lo.ListRows(findCell.Row - lo.HeaderRowRange.Row)
        End If
    End If

    With targetRow.Range
        .Cells(1, 1).Value = roleName
        .Cells(1, 2).Value = permissions
    End With
End Sub

Private Sub EnsureDefaultAdmin(ByVal lo As ListObject)
    Dim currentUser As String
    Dim hasAdmin As Boolean
    Dim lr As ListRow

    currentUser = Security_CurrentUser()

    If lo.DataBodyRange Is Nothing Then
        Set lr = lo.ListRows.Add
        With lr.Range
            .Cells(1, 1).Value = currentUser
            .Cells(1, 2).Value = currentUser
            .Cells(1, 4).Value = "ADMIN"
            .Cells(1, 5).Value = True
        End With
        Exit Sub
    End If

    For Each lr In lo.ListRows
        If StrComp(CStr(Nz(lr.Range.Cells(1, 1).Value, "")), currentUser, vbTextCompare) = 0 Then
            hasAdmin = True
            If LenB(CStr(Nz(lr.Range.Cells(1, 4).Value, ""))) = 0 Then
                lr.Range.Cells(1, 4).Value = "ADMIN"
            End If
            If Nz(lr.Range.Cells(1, 5).Value, True) = False Then
                lr.Range.Cells(1, 5).Value = True
            End If
            Exit For
        End If
    Next lr

    If Not hasAdmin Then
        Set lr = lo.ListRows.Add
        With lr.Range
            .Cells(1, 1).Value = currentUser
            .Cells(1, 2).Value = currentUser
            .Cells(1, 4).Value = "ADMIN"
            .Cells(1, 5).Value = True
        End With
    End If
End Sub

Private Function GetRolePermissions(ByVal roleName As String) As String
    Dim loRoles As ListObject
    Dim lr As ListRow

    Set loRoles = Repo_GetTable("_SEC", "T_ROLES")
    If loRoles Is Nothing Then Exit Function
    If loRoles.DataBodyRange Is Nothing Then Exit Function

    For Each lr In loRoles.ListRows
        If StrComp(CStr(Nz(lr.Range.Cells(1, 1).Value, "")), roleName, vbTextCompare) = 0 Then
            GetRolePermissions = CStr(Nz(lr.Range.Cells(1, 2).Value, ""))
            Exit For
        End If
    Next lr
End Function
