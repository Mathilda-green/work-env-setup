Attribute VB_Name = "modColorCode"
Option Explicit

'============================================================
' 選択セルに入力されたカラーコードを背景色へ反映する
'
' 有効なカラーコード：
'   #RRGGBB形式
'   例：#111111、#FFFFFF、#ff0000
'
' 処理内容：
'   ・選択された各セルを個別に処理する
'   ・有効なカラーコードの場合、セルの背景色を変更する
'   ・背景色の輝度が128未満の場合、文字色を白にする
'   ・背景色の輝度が128以上の場合、文字色を黒にする
'   ・未入力、不正なカラーコードはメッセージなしでスキップする
'   ・すべてのセルがスキップされた場合のみメッセージを表示する
'============================================================
Public Sub SetCellColorFromColorCode()
    Dim targetRange     As Range
    Dim targetCell      As Range
    Dim colorCode       As String
    Dim redValue        As Long
    Dim greenValue      As Long
    Dim blueValue       As Long
    Dim brightness      As Double
    Dim processedCount  As Long

    '--------------------------------------------------------
    ' セル範囲が選択されているか確認する
    '--------------------------------------------------------
    If Not TypeOf Selection Is Range Then
        MsgBox "カラーコードが正しくありません", _
               vbInformation
        Exit Sub
    End If

    Set targetRange = Selection

    '正常に処理できたセル数を初期化する
    processedCount = 0

    '--------------------------------------------------------
    ' 選択されたセルを1セルずつ処理する
    '--------------------------------------------------------
    For Each targetCell In targetRange.Cells

        'エラー値が入力されているセルはスキップする
        If Not IsError(targetCell.Value) Then

            'セルの値を文字列として取得する
            '前後に空白がある場合は取り除く
            colorCode = Trim$(CStr(targetCell.Value2))

            'カラーコードが有効な場合のみ処理する
            If IsValidColorCode(colorCode) Then

                '小文字が含まれている場合を考慮し、大文字に変換する
                colorCode = UCase$(colorCode)

                '------------------------------------------------
                ' #RRGGBBからRGB値を取得する
                '------------------------------------------------
                redValue = CLng("&H" & Mid$(colorCode, 2, 2))
                greenValue = CLng("&H" & Mid$(colorCode, 4, 2))
                blueValue = CLng("&H" & Mid$(colorCode, 6, 2))

                '------------------------------------------------
                ' セルの背景色を変更する
                '------------------------------------------------
                targetCell.Interior.Color = RGB(redValue, greenValue, blueValue)

                '------------------------------------------------
                ' 背景色の輝度を計算する
                ' ( 輝度 = 0.299 × 赤 + 0.587 × 緑 + 0.114 × 青 )
                ' 輝度に応じて文字色を変更する
                '------------------------------------------------
                brightness = (0.299 * redValue) + (0.587 * greenValue) + (0.114 * blueValue)
                If brightness < 128 Then
                    '暗い背景色の場合は文字色を白にする
                    targetCell.Font.Color = RGB(255, 255, 255)
                Else
                    '明るい背景色の場合は文字色を黒にする
                    targetCell.Font.Color = RGB(0, 0, 0)
                End If

                '正常に処理できたセル数を加算する
                processedCount = processedCount + 1
            End If
        End If
    Next targetCell

    '--------------------------------------------------------
    ' すべてのセルが処理対象外だった場合のみ通知する
    '--------------------------------------------------------
    If processedCount = 0 Then
        MsgBox "カラーコードが正しくありません", vbInformation
    End If

End Sub

'============================================================
' カラーコードが有効か判定する
'
' 有効：
'   #RRGGBB
'
' 無効例：
'   FFFFFF
'   #FFF
'   #GGGGGG
'   #1234567
'============================================================
Private Function IsValidColorCode( _
    ByVal colorCode As String) As Boolean
    Dim characterIndex      As Long
    Dim currentCharacter    As String

    '初期値は無効とする
    IsValidColorCode = False

    '「#」を含めて7文字でない、又は1文字目が「#」でなければ無効
    If Len(colorCode) <> 7 Or Left$(colorCode, 1) <> "#" Then
        Exit Function
    End If

    '英字を大文字に統一する
    colorCode = UCase$(colorCode)

    '2文字目から7文字目までを1文字ずつ確認する
    For characterIndex = 2 To 7
        currentCharacter = Mid$(colorCode, characterIndex, 1)
        '0～9またはA～F以外が含まれている場合は無効
        If InStr(1, "0123456789ABCDEF", currentCharacter, vbBinaryCompare) = 0 Then
            Exit Function
        End If
    Next characterIndex

    'すべての条件を満たした場合は有効
    IsValidColorCode = True

End Function
