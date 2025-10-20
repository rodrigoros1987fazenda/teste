Attribute VB_Name = "modUI_Messages"
Option Explicit

Private Const APP_NAME As String = "RRConsultoria"

'----------------------------------------------------------------------------- 
' UI helpers to centralize message dialogs across the project. 
'----------------------------------------------------------------------------- 
Public Sub UI_Info(ByVal message As String)
    MsgBox Nz(message, vbNullString), vbInformation, APP_NAME
End Sub

Public Sub UI_Warn(ByVal message As String)
    MsgBox Nz(message, vbNullString), vbExclamation, APP_NAME
End Sub

Public Sub UI_Err(ByVal context As String, ByVal ex As ErrObject)
    Dim friendly As String
    friendly = "Ocorreu um problema" & IIf(Len(Trim$(context)) > 0, " em " & context, vbNullString)
    friendly = friendly & ": " & Nz(ex.Description, vbNullString)
    MsgBox friendly, vbCritical, APP_NAME
End Sub
