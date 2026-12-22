Attribute VB_Name = "modOptionalPaste"
Option Explicit
'*****************************************************************************************
' オプション貼付
'*****************************************************************************************

'縮小50%貼り付け
Public Sub subPasteSize50per()
    On Error GoTo ErrHandl
    ActiveCell.PasteSpecial Paste:=xlPasteAll
    Selection.ShapeRange.LockAspectRatio = msoTrue
    Selection.ShapeRange.Height = Selection.ShapeRange.Height * 0.5
    Exit Sub
ErrHandl:
    Selection.Clear
End Sub

'縮小75%貼り付け
Public Sub subPasteSize75per()
    On Error GoTo ErrHandl
    ActiveCell.PasteSpecial Paste:=xlPasteAll
    Selection.ShapeRange.LockAspectRatio = msoTrue
    Selection.ShapeRange.Height = Selection.ShapeRange.Height * 0.75
    Exit Sub
ErrHandl:
    Selection.Clear
End Sub

'縮小50%貼り付け + 枠線
Public Sub subPasteSize50perWithOutline()
    On Error GoTo ErrHandl
    Call subPasteSize50per
    Call subSetOutlineLast
ErrHandl:
End Sub

'縮小75%貼り付け + 枠線
Public Sub subPasteSize75perWithOutline()
    On Error GoTo ErrHandl
    Call subPasteSize75per
    Call subSetOutlineLast
ErrHandl:
End Sub

'最後に挿入した図形に枠線を付与する
Private Sub subSetOutlineLast()
    On Error Resume Next
    '最後に挿入した図形（最前面）に対して実行
    With ActiveSheet.Shapes.Item(ActiveSheet.Shapes.count)
        .line.Style = msoLineSingle         '枠線 種類
        .line.Weight = 0.75                 '枠線 太さ
    End With
End Sub

'選択中の図形に枠線を付与する
Public Sub subSetOutline()
    Dim shp As Shape
    On Error Resume Next
    '選択中の図形に対して実行
    For Each shp In Selection.ShapeRange
        shp.line.Style = msoLineSingle      '枠線 種類
        shp.line.Weight = 0.75              '枠線 太さ
        shp.line.ForeColor.RGB = vbBlack    '枠線 色
    Next
End Sub
