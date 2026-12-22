Attribute VB_Name = "modGetPassword"
Option Explicit
'*****************************************************************************************
' クイック操作
'*****************************************************************************************

'--- パスワード取得
' 固定値からパスワードを取得して、クリップボードに貼付
Public Sub subGetPassword()
Attribute subGetPassword.VB_ProcData.VB_Invoke_Func = "w\n14"
    Dim clsFixVal       As New clsFixedValue
    Dim strPassKey      As String
    
    strPassKey = clsFixVal.GetFixVal("Password", "Key")
    Call SetClipboard(clsFixVal.GetFixVal("Password", strPassKey))
    
End Sub
