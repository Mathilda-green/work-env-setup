Attribute VB_Name = "modOnkey"
Option Explicit

'****************************************************************************************
'【ホットキー割当】
'****************************************************************************************
Public Sub subSetOnKey()
    Dim clsFixVal       As New clsFixedValue
    Dim ShtName         As String
    Dim EndRow          As Long
    Dim arrOnKey        As Variant
    Dim HotKey          As String
    Dim OnAction        As String
    Dim i               As Long
    
    '*--- 設定値取得
    ShtName = clsFixVal.GetFixVal("Config", "Sheet", "OnKey")
    EndRow = GetEndRow(ThisWorkbook.Worksheets(ShtName), ChgAlphaToNum("E"))
    arrOnKey = ThisWorkbook.Worksheets(ShtName).Range("A3:E" & EndRow)

    For i = 1 To EndRow - 2
        HotKey = ""

        'Ctrl
        If arrOnKey(i, 1) Then HotKey = HotKey & "^"
        'Shift
        If arrOnKey(i, 2) Then HotKey = HotKey & "+"
        'Alt
        If arrOnKey(i, 3) Then HotKey = HotKey & "%"
        'キー
        If arrOnKey(i, 4) Like "F#" Or arrOnKey(i, 4) Like "F##" Then
            HotKey = HotKey & "{" & arrOnKey(i, 4) & "}"
        Else
            HotKey = HotKey & LCase(arrOnKey(i, 4))
        End If
        'アクション
        OnAction = arrOnKey(i, 5)

        '*--- 割当
        Application.OnKey HotKey, OnAction
    Next i

End Sub
