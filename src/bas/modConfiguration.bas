Attribute VB_Name = "modConfiguration"
Option Explicit

Public Sub subConfiguration()
    Dim clsFixVal           As New clsFixedValue
    Dim strPath, strName    As String
    
    '固定値からパス・名称取得
    strPath = clsFixVal.GetFixVal("Folder", "Config")
    strName = clsFixVal.GetFixVal("File", "Config")
    
    'ファイルオープン
    Workbooks.Open fileName:=strPath & strName

End Sub
