Attribute VB_Name = "modCurser"
Option Explicit

Type coordinate
    X As Long
    Y As Long
End Type
Dim next_time   As String
Dim cnt         As Range
Dim clsFixVal   As New clsFixedValue
Dim X, Y, count As Variant
Dim Time        As String
Dim strBkName   As String
Dim strShName   As String
'【SetCursorPos関数】
Declare PtrSafe Function SetCursorPos Lib "user32" (ByVal X As Long, ByVal Y As Long) As Long
'【GetCursorPos関数】
Declare PtrSafe Function GetCursorPos Lib "user32" (lpPoint As coordinate) As Long
'【mouse_event関数】
Declare PtrSafe Sub mouse_event Lib "user32" (ByVal dwFlags As Long, Optional ByVal dx As Long = 0, Optional ByVal dy As Long = 0, Optional ByVal dwData As Long = 0, Optional ByVal dwExtractInfo As Long = 0)
Const C_ReCell  As String = "A1"
 
Public Sub subLaunchCP()
    Dim clsFixVal   As New clsFixedValue
    
    '固定値取得
    X = clsFixVal.GetFixRng("CurOpe", "X")
    Y = clsFixVal.GetFixRng("CurOpe", "Y")
    Time = clsFixVal.GetFixVal("CurOpe", "Time")
    count = clsFixVal.GetFixRng("CurOpe", "Count")
    
    'カウント数取得
    Set cnt = ThisWorkbook.Worksheets(count(2)).Cells(CLng(count(3)), CLng(count(4)))

    If cnt = 0 Then
        Call subCursorOpe
    Else
        Call subStopCursorOpe
    End If
End Sub

'カーソル操作処理
Private Sub subCursorOpe()
    Dim Cur         As coordinate
        
    'カーソル位置取得
    GetCursorPos Cur
    
    'カーソル位置セット
    If Cur.X <> X(1) Then
        SetCursorPos X(1), Y(1)
    Else
        SetCursorPos X(2), Y(2)
    End If
    
    'マウス操作
    mouse_event 2  '左クリック_押す
    mouse_event 4  '左クリック_放す
        
    '繰り返し回数判断
    next_time = ""
    If cnt < CLng(count(1)) Then
        cnt = cnt + 1
        next_time = Now() + TimeValue(Time)
        Application.StatusBar = "カーソル移動中... ( " & cnt & " / " & count(1) & " )"
        '再帰呼び出し予約
        Application.OnTime EarliestTime:=next_time, Procedure:="subCursorOpe"
    
    Else
        Call subStopCursorOpe
    End If
    
End Sub
    
'上処理を停止させる処理
Sub subStopCursorOpe()
    cnt = 0
    Application.StatusBar = False
    If next_time <> "" Then
        Application.OnTime next_time, Procedure:="subCursorOpe", Schedule:=False
        MsgBox "Cursor操作を終了しました"
    End If
End Sub

'*--- カーソルの形状を「矢印」に固定(再度実行で元に戻す)
Sub subChangeCursorShape()
    If Application.Cursor = xlDefault Then
        '「矢印」
        Application.Cursor = xlNorthwestArrow
    Else
        '標準に戻す
        Application.Cursor = xlDefault
    End If

End Sub
