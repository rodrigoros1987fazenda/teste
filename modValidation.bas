Attribute VB_Name = "modValidation"
Option Explicit

' =============================================================================
' Module: modValidation
' Description: Funções de validação e parsing para o Mini-ERP RRConsultoria.
' =============================================================================

Public Function IsEmptyOrNull(ByVal v As Variant) As Boolean
    ' Retorna True quando o valor é Null, Empty ou string vazia após Trim.
    If IsError(v) Then
        IsEmptyOrNull = False
    ElseIf IsObject(v) Then
        IsEmptyOrNull = (v Is Nothing)
    ElseIf IsNull(v) Then
        IsEmptyOrNull = True
    ElseIf IsEmpty(v) Then
        IsEmptyOrNull = True
    ElseIf VarType(v) = vbString Then
        IsEmptyOrNull = (Trim$(CStr(v)) = vbNullString)
    Else
        IsEmptyOrNull = False
    End If
End Function

Public Function OnlyDigits(ByVal s As String) As String
    ' Remove qualquer caractere não numérico da string informada.
    Dim i As Long
    Dim ch As String
    Dim result As String

    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then
            result = result & ch
        End If
    Next i

    OnlyDigits = result
End Function

Public Function ValidarCNPJCPF(ByVal doc As String) As Boolean
    ' Validação leniente: aceita documentos com 11 ou 14 dígitos (CPF/CNPJ).
    ' TODO: Implementar algoritmos completos de validação em fase futura.
    Dim digits As String

    digits = OnlyDigits(doc)
    ValidarCNPJCPF = (Len(digits) = 11 Or Len(digits) = 14)
End Function

Public Function ParseDate(ByVal s As String) As Date
    ' Tenta converter uma string em data. Retorna 0 (30/12/1899) se falhar.
    On Error GoTo EH

    Dim trimmed As String
    trimmed = Trim$(s)

    If trimmed = vbNullString Then
        ParseDate = 0
        Exit Function
    End If

    ParseDate = CDate(trimmed)
    Exit Function

EH:
    ParseDate = 0
End Function

Public Function ParseDouble(ByVal s As String) As Double
    ' Tenta converter uma string para Double, aceitando ponto ou vírgula.
    On Error GoTo EH

    Dim trimmed As String
    Dim normalized As String
    Dim hasComma As Boolean
    Dim hasDot As Boolean

    trimmed = Trim$(s)

    If trimmed = vbNullString Then
        ParseDouble = 0
        Exit Function
    End If

    trimmed = Replace(trimmed, " ", vbNullString)
    hasComma = (InStr(1, trimmed, ",") > 0)
    hasDot = (InStr(1, trimmed, ".") > 0)

    If hasComma And hasDot Then
        If InStrRev(trimmed, ",") > InStrRev(trimmed, ".") Then
            ' Considera vírgula como separador decimal.
            normalized = Replace(trimmed, ".", vbNullString)
            normalized = Replace(normalized, ",", ".")
        Else
            ' Considera ponto como separador decimal.
            normalized = Replace(trimmed, ",", vbNullString)
        End If
    ElseIf hasComma Then
        normalized = Replace(trimmed, ".", vbNullString)
        normalized = Replace(normalized, ",", ".")
    Else
        normalized = Replace(trimmed, ",", vbNullString)
    End If

    ParseDouble = CDbl(normalized)
    Exit Function

EH:
    ParseDouble = 0
End Function

Public Function HorasUteisMes() As Double
    ' Recupera configuração de horas úteis por mês (_CFG!T_CFG). Default 176.
    Dim cfgValor As String

    cfgValor = Nz(Cfg_Get("HorasUteisMesPadrao", "176"), "176")

    If Len(Trim$(cfgValor)) = 0 Then
        HorasUteisMes = 176
    Else
        HorasUteisMes = ParseDouble(cfgValor)
        If HorasUteisMes <= 0 Then
            HorasUteisMes = 176
        End If
    End If
End Function

Public Function CalcCustoHora(ByVal salarioMensal As Double) As Double
    ' Calcula o custo hora com base no salário mensal e horas úteis mensais.
    Dim horasMes As Double

    horasMes = HorasUteisMes()
    If horasMes <= 0 Then
        CalcCustoHora = 0
    Else
        CalcCustoHora = salarioMensal / horasMes
    End If
End Function

