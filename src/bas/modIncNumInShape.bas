Attribute VB_Name = "modIncNumInShape"
Option Explicit
'*--- モジュール定数
Private Const MIN_ADD_VALUE  As Long = -100   '加算可能範囲(最小)
Private Const MAX_ADD_VALUE  As Long = 100    '加算可能範囲(最大)
Private Const MIN_COPY_VALUE As Long = 0      '複製可能範囲(最小)
Private Const MAX_COPY_VALUE As Long = 30    '複製可能範囲(最大)
Private Const OFFSET_X       As Double = 20   '複製図形オフセット位置(水平)
Private Const OFFSET_Y       As Double = 20   '複製図形オフセット位置(垂直)

'*--- 図形内数値一括加算
Public Sub subAddNumToShapes()
    Dim InputValue      As String
    Dim AddValue        As Long
    Dim shp             As Shape
    Dim OriginalText    As String
    Dim UpdatedValue    As Long
    Dim UpdatedCount    As Long
    Dim SkippedCount    As Long

    '====================
    ' 図形選択チェック
    '====================
    If TypeName(Selection) <> "DrawingObjects" Then
        MsgBox "2つ以上の図形を選択してください。", vbExclamation
        Exit Sub
    End If

    If Selection.ShapeRange.count = 0 Then
        MsgBox "図形を選択してください。", vbExclamation
        Exit Sub
    End If

    '====================
    ' 加算値入力
    '====================
lbl_Input:
    InputValue = InputBox( _
        "加算値を入力してください。" & vbCrLf & "入力可能範囲：" & MIN_ADD_VALUE & "～" & MAX_ADD_VALUE & "（整数）", _
        "加算値入力")
    'キャンセル
    If StrPtr(InputValue) = 0 Then
        MsgBox "処理を中止しました。", vbInformation
        Exit Sub
    End If

    '====================
    ' 入力値チェック
    '====================
    If Not IsValidAddValue(MIN_ADD_VALUE, MAX_ADD_VALUE, InputValue) Then
        MsgBox MIN_ADD_VALUE & "～" & MAX_ADD_VALUE & "の整数を入力してください。" & vbCrLf & _
               "全角数字、小数、文字列、記号は入力できません。", vbCritical
        GoTo lbl_Input
    End If

    AddValue = CLng(InputValue)

    '====================
    ' 図形処理
    '====================
    For Each shp In Selection.ShapeRange

        '-----------------
        ' グループ図形
        '-----------------
        If shp.Type = msoGroup Then
            SkippedCount = SkippedCount + 1
            GoTo ContinueLoop
        End If

        '-----------------
        ' テキスト取得
        '-----------------
        On Error Resume Next
        OriginalText = shp.TextFrame.Characters.text

        If Err.Number <> 0 Then
            Err.Clear
            On Error GoTo 0
            SkippedCount = SkippedCount + 1
            GoTo ContinueLoop
        End If
        On Error GoTo 0

        OriginalText = Trim$(OriginalText)

        '空文字
        If Len(OriginalText) = 0 Then
            SkippedCount = SkippedCount + 1
            GoTo ContinueLoop
        End If

        '-----------------
        ' 数字のみ判定
        '-----------------
        If Not IsDigitsOnly(OriginalText) Then
            SkippedCount = SkippedCount + 1
            GoTo ContinueLoop
        End If

        '-----------------
        ' 加算
        '-----------------
        UpdatedValue = CLng(OriginalText) + AddValue
        shp.TextFrame.Characters.text = CStr(UpdatedValue)
        UpdatedCount = UpdatedCount + 1

ContinueLoop:
    Next shp

    '====================
    ' 結果表示
    '====================
    MsgBox _
        "処理が完了しました。" & vbCrLf & vbCrLf & _
        "更新件数：" & UpdatedCount & "件" & vbCrLf & _
        "スキップ件数：" & SkippedCount & "件", _
        vbInformation

End Sub

'*--- 図形複製数値加算
Sub subCopyShapeWithIncNum()
    Dim shp         As Shape
    Dim newShp      As Shape
    Dim InputValue  As String
    Dim CopyCount   As Long
    Dim BaseNumber  As Long
    Dim NewNumber   As Long
    Dim ShapeText   As String
    Dim i           As Long

    '====================
    ' 選択チェック
    '====================
    If TypeName(Selection) = "DrawingObjects" _
     Or TypeName(Selection) = "Picture" _
     Or TypeName(Selection) = "Range" Then
        MsgBox "図形を1つ選択してください。", vbExclamation
        Exit Sub
    End If

    If Selection.ShapeRange.count <> 1 Then
        MsgBox "図形は1つだけ選択してください。", vbExclamation
        Exit Sub
    End If

    '====================
    ' グループ図形チェック
    '====================
    Set shp = Selection.ShapeRange(1)
    If shp.Type = msoGroup Then
        MsgBox "グループ化された図形は対象外です。", vbExclamation
        Exit Sub
    End If

    '====================
    ' テキスト取得
    '====================
    On Error Resume Next
    ShapeText = Trim$(shp.TextFrame.Characters.text)
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        MsgBox "図形内に半角数字が設定されていません。", vbExclamation
        Exit Sub
    End If
    On Error GoTo 0

    '====================
    ' 数字判定
    '====================
    If Not IsDigitsOnly(ShapeText) Then
        MsgBox "図形内の値は半角数字のみである必要があります。", vbExclamation
        Exit Sub
    End If

    BaseNumber = CLng(ShapeText)

    '====================
    ' 入力
    '====================
lbl_Input:
    InputValue = InputBox( _
        "複製数を入力してください。" & vbCrLf & "入力可能範囲：" & MIN_COPY_VALUE & "～" & MAX_COPY_VALUE, _
        "複製数入力")

    If StrPtr(InputValue) = 0 Then
        Exit Sub
    End If
    
    If Not IsValidAddValue(MIN_COPY_VALUE, MAX_COPY_VALUE, InputValue) Then
        MsgBox MIN_COPY_VALUE & "～" & MAX_COPY_VALUE & "の整数を入力してください。", vbCritical
        GoTo lbl_Input
    End If

    CopyCount = CLng(InputValue)

    '====================
    ' 複製処理
    '====================
    For i = 1 To CopyCount
        shp.Copy
        ActiveSheet.Paste
        Set newShp = Selection.ShapeRange(1)
        NewNumber = BaseNumber + i
        newShp.TextFrame.Characters.text = CStr(NewNumber)
        newShp.Left = shp.Left + (OFFSET_X * i)
        newShp.Top = shp.Top + (OFFSET_Y * i)
    Next i

    MsgBox CopyCount & "個の図形を作成しました。", vbInformation

End Sub

'*--- 関数
Private Function IsValidAddValue(ByVal impMin As Long, _
                                 ByVal impMax As Long, _
                                 ByVal impVal As String) As Boolean
    Dim RegEx As Object: Set RegEx = CreateObject("VBScript.RegExp")

    '整数形式チェック
    With RegEx
        .Pattern = "^-?[0-9]+$"
        .Global = False
    End With

    If Not RegEx.Test(impVal) Then Exit Function

    '範囲チェック
    If CLng(impVal) < impMin Or impMax < CLng(impVal) Then
        Exit Function
    End If
    
    IsValidAddValue = True

End Function

Private Function IsDigitsOnly(ByVal Value As String) As Boolean
    Dim RegEx As Object: Set RegEx = CreateObject("VBScript.RegExp")

    With RegEx
        .Pattern = "^-?[0-9]+$"
        .Global = False
        .IgnoreCase = True
    End With

    IsDigitsOnly = RegEx.Test(Value)

End Function
