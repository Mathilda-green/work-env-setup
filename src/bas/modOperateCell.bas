Attribute VB_Name = "modOperateCell"
Option Explicit
'*****************************************************************************************
' 【A1揃え】
'*****************************************************************************************
Public Sub subSetA1()
    Dim ws As Worksheet
  
    '各シート、A1セル、表示倍率100%、スクロール位置を左上に変更
    For Each ws In ActiveWorkbook.Worksheets
        If ws.Visible = xlSheetVisible Then
            ws.Activate
            ws.Cells(1, 1).Select
            ActiveWindow.Zoom = 100
            ActiveWindow.ScrollColumn = 1
            ActiveWindow.ScrollRow = 1
        End If
    Next
    
    '先頭シートを選択
    ActiveWorkbook.Worksheets(1).Activate
    
End Sub

'*****************************************************************************************
' 【セル範囲テキストコピー】
'*****************************************************************************************
Private Sub subCopyInSelection()
    Dim i            As Integer
    Dim j            As Integer
    Dim tmpRange     As Range
    Dim tmpCell      As Range
    Dim tmpStr       As String
    Dim tmpStrRow    As String
    Dim place        As Long
       
    Set tmpRange = Selection
    
    For i = 1 To tmpRange.Rows.count
        '非表示セル(行)は対象外
        If Not (tmpRange(i, 1).EntireRow.Hidden) Then
            For j = 1 To tmpRange.Columns.count
                '非表示セル(列)は対象外
                If Not (tmpRange(1, j).EntireColumn.Hidden) Then
                    '1列目は空白無しで結合
                    If j = 1 Then
                        tmpStrRow = tmpRange(i, j).text
                    '2列目移行は空白ありで結合
                    Else
                        tmpStrRow = tmpStrRow & " " & tmpRange(i, j).text
                    End If
                End If
            Next j
            
            '末尾の余計な空白を削除
            tmpStrRow = RTrim(tmpStrRow)
            
            '1行目は改行無しで連結
            If i = 1 Then
                tmpStr = tmpStrRow
            Else
                tmpStr = tmpStr & vbLf & tmpStrRow
            End If
        End If
        tmpStrRow = ""
    Next i
   
    'クリップボードにコピー
    With CreateObject("Forms.textbox.1")
        .MultiLine = True           '複数行：許可
        .text = tmpStr              'テキスト
        .SelStart = 0               '選択開始位置
        .SelLength = .TextLength    '選択長
        .Copy                       'コピー
    End With
   
End Sub

'*****************************************************************************************
' 【表作成(見出し列＆枠線)】
'*****************************************************************************************
Public Sub subChangeMatrix()
    Dim tmpBorder       As Border
    Dim tmpCol          As Range
    
    '外枠
    Selection.BorderAround LineStyle:=xlContinuous, Weight:=xlThin, ThemeColor:=xlThemeColorDark1
    Selection.Borders(xlEdgeTop).TintAndShade = -0.25
    Selection.Borders(xlEdgeBottom).TintAndShade = -0.25
    Selection.Borders(xlEdgeRight).TintAndShade = -0.25
    Selection.Borders(xlEdgeLeft).TintAndShade = -0.25
    
    '水平線
    With Selection.Borders(xlInsideHorizontal)
        .LineStyle = xlContinuous
        .Weight = xlThin
        .ThemeColor = xlThemeColorDark1
        .TintAndShade = -0.25
    End With

    '見出し行
    With Selection.Rows(1)
        .Interior.ThemeColor = msoThemeAccent1
        .Interior.TintAndShade = -0.5
        .Font.Color = vbWhite
    End With
    
    '内部の縦線
    For Each tmpCol In Selection.Columns
        If tmpCol.Cells(1, 1) <> "" Then
            With tmpCol.Borders(xlEdgeLeft)
                .LineStyle = xlContinuous
                .Weight = xlThin
                .ThemeColor = xlThemeColorDark1
                .TintAndShade = -0.25
            End With
        End If
    Next

End Sub

'*****************************************************************************************
' 【行挿入】
'*****************************************************************************************
Public Sub subRowInsert()
    'Ctrl + Shift + "+"
    SendKeys "^+{+}", True
    SendKeys "R", True
    SendKeys "{Enter}", True
End Sub

'*****************************************************************************************
' 【行削除】
'*****************************************************************************************
Public Sub subRowDelete()
    'Ctrl + "-"
    SendKeys "^{-}", True
    SendKeys "R", True
    SendKeys "{Enter}", True
End Sub

'*****************************************************************************************
' 【セルの列幅自動調整】
'*****************************************************************************************
Public Sub subColumnAutoFit()
    SendKeys "%", True
    SendKeys "{H}", True
    SendKeys "{O}", True
    SendKeys "{I}", True
End Sub

'*****************************************************************************************
' 【方眼紙】
'*****************************************************************************************
Public Sub subMakeHoganshi()
    Dim tmp As Range:
    
    Set tmp = ActiveCell
    Cells.Select
    
    '方眼紙でない場合
    If tmp.ColumnWidth <> 2 Then
        Selection.ColumnWidth = 2
        ActiveWindow.DisplayGridlines = False   '目盛線：OFF
    'すでに方眼紙の場合は元に戻す
    Else
        Selection.ColumnWidth = 8.09
        ActiveWindow.DisplayGridlines = True    '目盛線：ON
    End If
   
    tmp.Select

End Sub

'*****************************************************************************************
' 【数値→文字列変換】
'*****************************************************************************************
Public Sub subChangeString()
    Dim tmpRng  As Range
    For Each tmpRng In Selection
        If IsNumeric(tmpRng.Value) And tmpRng.Value <> "" Then
            tmpRng.Value = "'" & tmpRng.Value
        End If
    Next
End Sub

'*****************************************************************************************
' 【方眼紙範囲→通常範囲コピー】
'*****************************************************************************************
Public Sub subCopyNormalSelect()
    Dim i, j, s, t                          As Long
    Dim cntSelectRow, cntSelectColumn       As Long
    Dim arrOld(), arrCompBound(), arrNew()  As Variant
    Dim strNew, strDelim                    As String
    
    'Selectionの行数・列数取得
    cntSelectRow = Selection.Rows.count
    cntSelectColumn = Selection.Columns.count
    
    'Selectionの行数・列数から、退避配列・新旧比較配列を作成
    ReDim arrOld(cntSelectRow, cntSelectColumn)
    ReDim arrCompBound(cntSelectColumn)
    
    'SelectionをLoopして、退避配列、新旧比較配列(退避配列の列数)に要素追加
    '値がある列にフラグを立てる(例：3列目に値があれば、新旧比較(3) = 'X')
    For i = 1 To cntSelectRow
        For j = 1 To cntSelectColumn
            '退避配列に要素追加
            arrOld(i, j) = Selection(i, j)
            '値がある場合、新旧比較配列にフラグON
            If arrOld(i, j) <> "" Then
                arrCompBound(j) = "X"
            End If
        Next j
    Next i
        
    '新旧比較配列をLoopして'X'をt(カウントアップ)に置き換える
    For j = 1 To UBound(arrCompBound)
        If arrCompBound(j) = "X" Then
            '新配列の列数カウント
            t = t + 1
            arrCompBound(j) = t
        End If
    Next j
    
    '行数は新旧で一致(s=i)、前段のtを列数とし、新配列(s,t)を作成
    s = cntSelectRow
    ReDim arrNew(s, t)
    
    '退避配列をLoopして、新旧比較配列を基に新配列に値を格納する
    '(新旧比較(j)がブランクでない場合、取得した列数に値を格納)
    For i = 1 To cntSelectRow
        For j = 1 To cntSelectColumn
            '値がある場合、新旧比較配列にフラグON
            If arrCompBound(j) <> "" Then
                arrNew(i, arrCompBound(j)) = arrOld(i, j)
            End If
        Next j
    Next i
        
    '新配列をTAB区切りで文字列に変換
    For s = 1 To UBound(arrNew, 1)
        For t = 1 To UBound(arrNew, 2)
            If s = 1 And t = 1 Then
                strDelim = ""
            ElseIf t = 1 Then
                strDelim = vbCrLf
            Else
                strDelim = vbTab
            End If
            strNew = strNew & strDelim & arrNew(s, t)
        Next t
    Next s
    
    '変換した文字列をクリップボードにコピー
    Call SetClipboard(strNew)
    
End Sub

'*****************************************************************************************
' 【空白セルを含む行削除】
'*****************************************************************************************
Public Sub subDelRowWithBlank()
    '空白セルのみ選択(Ctrl+G > セル選択 > 空白セル と同等)
    Selection.SpecialCells(xlCellTypeBlanks).Select
    '行削除
    Call subRowDelete
End Sub

'*****************************************************************************************
' 【灰色外罫線】
'*****************************************************************************************
Public Sub subDrawOuterBorder()
    Dim rngArea     As Range

    '--------------------------
    ' セル範囲選択チェック
    '--------------------------
    If TypeName(Selection) <> "Range" Then
        Exit Sub
    End If

    Application.ScreenUpdating = False
    On Error GoTo ExitProc

    '--------------------------
    ' 選択された各領域を処理
    '--------------------------
    For Each rngArea In Selection.Areas
        '=========================
        ' 外枠のみ設定(既存罫線は全削除)
        '=========================
        With rngArea
            .Borders.LineStyle = xlNone
            .BorderAround LineStyle:=xlContinuous, Weight:=xlThin, ThemeColor:=xlThemeColorDark1
            .Borders(xlEdgeTop).TintAndShade = -0.25
            .Borders(xlEdgeBottom).TintAndShade = -0.25
            .Borders(xlEdgeRight).TintAndShade = -0.25
            .Borders(xlEdgeLeft).TintAndShade = -0.25
        End With
    Next rngArea

ExitProc:
    Application.ScreenUpdating = True
End Sub
