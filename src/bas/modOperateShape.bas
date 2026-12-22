Attribute VB_Name = "modOperateShape"
Option Explicit
'*****************************************************************************************
' 図形挿入
'*****************************************************************************************

'四角オブジェクト挿入(赤)
Public Sub subAddObjSquRed()
    Call subAddObjSquare("shpSquRed", vbRed)
End Sub

'四角オブジェクト挿入(黄緑)
Public Sub subAddObjSquGreen()
    Call subAddObjSquare("shpSquGreen", RGB(146, 208, 80))
End Sub

'吹き出しオブジェクト挿入(青)
Public Sub subAddObjBalBlue()
    Call subAddObjBalBalloon("shpBalBlue", msoThemeAccent5)     'テーマカラー：左から9番目
End Sub

'吹き出しオブジェクト挿入(緑)
Public Sub subAddObjBalGreen()
    Call subAddObjBalBalloon("shpBalGreen", msoThemeAccent6)     'テーマカラー：左から10番目
End Sub

'吹き出しオブジェクト挿入(赤)
Public Sub subAddObjBalRed()
    Call subAddObjBalBalloon("shpBalRed", msoThemeAccent2)     'テーマカラー：左から6番目
End Sub

'メモオブジェクト挿入
Public Sub subAddObjMemo()
    With ActiveSheet.Shapes.AddShape(msoShapeRectangle, ActiveCell.Top, 0, 210, 180)
'    With ActiveSheet.Shapes.AddShape(msoShapeFoldedCorner, ActiveCell.Top, 0, 210, 180)
        .Name = fncGetUniqueName("shpMemo")
        .Fill.ForeColor.RGB = RGB(255, 240, 190)
        .line.ForeColor.RGB = vbBlack
        .line.Weight = 1
        .Top = ActiveCell.Top
        .Left = ActiveCell.Left
        .TextFrame2.TextRange.Font.NameFarEast = "Meiryo UI"
        .TextFrame.Characters.Font.Color = vbBlack
        .TextFrame.VerticalOverflow = xlOartVerticalOverflowOverflow        'テキストを図形からはみ出して表示する(垂直)
        .TextFrame.HorizontalOverflow = xlOartHorizontalOverflowOverflow    'テキストを図形からはみ出して表示する(水平)
        .TextFrame.HorizontalAlignment = xlLeft                             '水平方向：左揃え
        .TextFrame.VerticalAlignment = xlTop                                '垂直方向：上揃え
        .TextFrame.Characters.Font.Size = 11                                '文字サイズ
        .TextFrame.Characters.Font.Bold = False
        .Select
    End With
End Sub

'矢印(カギ線)挿入
Public Sub subAddObjectArrow1()
    With ActiveSheet.Shapes.AddConnector(msoConnectorElbow, 0, 0, 200, 100)
        .Name = fncGetUniqueName("shpArrow")
        .Fill.Visible = msoFalse
        .line.ForeColor.RGB = vbRed
        .line.Weight = 1.25
        .Top = ActiveCell.Top
        .Left = ActiveCell.Left
        .line.EndArrowheadStyle = msoArrowheadOpen '終点を矢印
        .Select
    End With
End Sub

'矢印(直線)挿入
Public Sub subAddObjectArrow2()
    With ActiveSheet.Shapes.AddConnector(msoConnectorStraight, 0, 0, 100, 0)
        .Name = fncGetUniqueName("shpArrow")
        .Fill.Visible = msoFalse
        .line.ForeColor.RGB = vbRed
        .line.Weight = 1.25
        .Top = ActiveCell.Top + 9
        .Left = ActiveCell.Left + 12
        .line.EndArrowheadStyle = msoArrowheadOpen '終点を矢印
        .Select
    End With
End Sub

'吹き出し色変え
Public Sub subChangeBalColor()
    Dim shp As Shape
    On Error Resume Next
    '選択中の吹き出しに対して実行
    For Each shp In Selection.ShapeRange
        With shp
            '青⇒赤
            If .Name Like "shpBalBlue*" Then
                .Fill.ForeColor.ObjectThemeColor = msoThemeAccent2
                .Fill.ForeColor.brightness = 0.6                '明るさ：上から2番目
                .line.ForeColor.ObjectThemeColor = msoThemeAccent2
                .Name = fncGetUniqueName("shpBalRed")
                GoTo lbl_next
            End If
            '赤⇒緑
            If .Name Like "shpBalRed*" Then
                .Fill.ForeColor.ObjectThemeColor = msoThemeAccent6
                .Fill.ForeColor.brightness = 0.6                '明るさ：上から2番目
                .line.ForeColor.ObjectThemeColor = msoThemeAccent6
                .Name = fncGetUniqueName("shpBalGreen")
                GoTo lbl_next
            End If
            '緑⇒青
            If .Name Like "shpBalGreen*" Then
                .Fill.ForeColor.ObjectThemeColor = msoThemeAccent5
                .Fill.ForeColor.brightness = 0.6                '明るさ：上から2番目
                .line.ForeColor.ObjectThemeColor = msoThemeAccent5
                .Name = fncGetUniqueName("shpBalBlue")
                GoTo lbl_next
            End If
        End With
lbl_next:
    Next
End Sub

'四角オブジェクト挿入
Public Sub subAddObjSquare(impName As String, impColor As Variant)
    With ActiveSheet.Shapes.AddShape(msoShapeRectangle, 0, 0, 100, 50)
        .Name = fncGetUniqueName(impName)
        .Fill.Visible = msoFalse
        .line.ForeColor.RGB = impColor
        .line.Weight = 1.5
        .Top = ActiveCell.Top
        .Left = ActiveCell.Left
        .TextFrame.Characters.Font.Color = vbBlack
        .TextFrame.VerticalOverflow = xlOartVerticalOverflowOverflow        'テキストを図形からはみ出して表示する(垂直)
        .TextFrame.HorizontalOverflow = xlOartHorizontalOverflowOverflow    'テキストを図形からはみ出して表示する(水平)
        .TextFrame.HorizontalAlignment = xlLeft                             '水平方向：左揃え
        .TextFrame.VerticalAlignment = xlTop                                '垂直方向：上揃え
        .TextFrame.Characters.Font.Size = 11                                '文字サイズ
        .TextFrame.Characters.Font.Bold = False
        .TextFrame2.TextRange.Font.NameFarEast = "Meiryo UI"
        .Select
    End With
End Sub

'吹き出しオブジェクト挿入
Public Sub subAddObjBalBalloon(impName As String, impColor As Variant)
    With ActiveSheet.Shapes.AddShape(msoShapeLineCallout2, ActiveCell.Top, 0, 200, 100)
        .Name = fncGetUniqueName(impName)
        .Fill.ForeColor.ObjectThemeColor = impColor
        .Fill.ForeColor.brightness = 0.6                '明るさ：上から2番目
        .line.ForeColor.ObjectThemeColor = impColor
        .line.Weight = 1.5
        .Top = ActiveCell.Top
        .Left = ActiveCell.Left
        .TextFrame.Characters.Font.Color = vbBlack
        .TextFrame.VerticalOverflow = xlOartVerticalOverflowOverflow        'テキストを図形からはみ出して表示する(垂直)
        .TextFrame.HorizontalOverflow = xlOartHorizontalOverflowOverflow    'テキストを図形からはみ出して表示する(水平)
        .TextFrame.HorizontalAlignment = xlLeft                             '水平方向：左揃え
        .TextFrame.VerticalAlignment = xlTop                                '垂直方向：上揃え
        .TextFrame.Characters.Font.Size = 11                                '文字サイズ
        .TextFrame.Characters.Font.Bold = False
        .TextFrame2.TextRange.Font.NameFarEast = "Meiryo UI"
        .Adjustments.Item(1) = 0.01
        .Adjustments.Item(2) = -0.04
        .Adjustments.Item(3) = 1
        .Adjustments.Item(4) = -0.55
        .Select
    End With
End Sub

'指定した名前が存在する場合、連番を付与して返す
Private Function fncGetUniqueName(ByVal impName As String, Optional ByVal impNo As Long) As String
    Dim i       As Long
    Dim tmpName As String
    Dim shp     As Shape
    On Error GoTo lblError
    
    If impNo <> 0 Then
        tmpName = impName & " " & impNo
        i = impNo
    Else
        tmpName = impName
        i = impNo + 1
    End If
    
    For Each shp In ActiveSheet.Shapes
        If shp.Name = tmpName Then
            fncGetUniqueName = fncGetUniqueName(impName, i + 1)
            Exit Function
        End If
    Next shp

    fncGetUniqueName = tmpName
    Exit Function
    
lblError:
End Function

'*--- 自由矢印
Public Sub subAddFreeArrow()
    Dim ws              As Worksheet: Set ws = ActiveSheet
    Dim shpStart        As Shape
    Dim shpEnd          As Shape
    Dim shpConnector    As Shape

    '=========================
    ' 始点の四角を生成
    '=========================
    Set shpStart = ws.Shapes.AddShape(Type:=msoShapeRectangle, _
                                      Left:=ActiveCell.Left, Top:=ActiveCell.Top, _
                                      Width:=10, Height:=10)

    With shpStart
        .TextFrame2.TextRange.text = ""
        .Fill.Visible = msoFalse
        .line.Visible = msoTrue
        .line.ForeColor.RGB = vbBlack
        .line.Weight = 1
    End With

    '=========================
    ' 終点の四角を生成
    '=========================
    Set shpEnd = ws.Shapes.AddShape(Type:=msoShapeRectangle, _
                                    Left:=shpStart.Left + 100, Top:=shpStart.Top + 50, _
                                    Width:=10, Height:=10)

    With shpEnd
        .TextFrame2.TextRange.text = ""
        .Fill.Visible = msoFalse
        .line.Visible = msoTrue
        .line.ForeColor.RGB = vbBlack
        .line.Weight = 1
    End With

    '=========================
    ' 肘型コネクタを生成
    '=========================
    Set shpConnector = ws.Shapes.AddConnector(Type:=msoConnectorElbow, _
                                              BeginX:=0, BeginY:=0, _
                                              EndX:=100, EndY:=100)

    With shpConnector
        ' 接続
        With .ConnectorFormat
            .BeginConnect shpStart, 4 ' 4:右
            .EndConnect shpEnd, 2     ' 2:左
        End With

        ' 線設定
        With .line
            .Visible = msoTrue
            .ForeColor.RGB = vbRed
            .BeginArrowheadStyle = msoArrowheadNone
            .EndArrowheadStyle = msoArrowheadOpen
        End With
        ' コネクタ経路を再計算
        .RerouteConnections
    End With
    
    '=========================
    ' 生成した3オブジェクトを選択
    '=========================
    ws.Shapes.Range(Array(shpStart.Name, shpEnd.Name, shpConnector.Name)).Select

End Sub

'*--- カギ線コネクト
Public Sub subConectArrowBtShps()
    Dim shp1                As Shape
    Dim shp2                As Shape
    Dim shpStart            As Shape
    Dim shpEnd              As Shape
    Dim shpConnector        As Shape
    Dim BeginConnectionSite As Long
    Dim EndConnectionSite   As Long

    '--------------------------
    ' 選択チェック
    '--------------------------
    If TypeName(Selection) <> "DrawingObjects" Then
        MsgBox "図形を2つ選択してください。", vbExclamation
        Exit Sub
    End If

    If Selection.ShapeRange.count <> 2 Then
        MsgBox "図形を2つ選択してください。", vbExclamation
        Exit Sub
    End If

    Set shp1 = Selection.ShapeRange(1)
    Set shp2 = Selection.ShapeRange(2)

    '--------------------------
    ' 始点・終点判定
    '--------------------------
    If shp1.Left <> shp2.Left Then
        ' 左右判定
        If shp1.Left < shp2.Left Then
            Set shpStart = shp1
            Set shpEnd = shp2
        Else
            Set shpStart = shp2
            Set shpEnd = shp1
        End If
            ' 右辺 → 左辺
            BeginConnectionSite = 4
            EndConnectionSite = 2
    Else
        ' 上下判定
        If shp1.Top < shp2.Top Then
            Set shpStart = shp1
            Set shpEnd = shp2
        Else
            Set shpStart = shp2
            Set shpEnd = shp1
        End If
            ' 下辺 → 上辺
            BeginConnectionSite = 3
            EndConnectionSite = 1
    End If

    '--------------------------
    ' 肘型コネクタ生成
    '--------------------------
    Set shpConnector = ActiveSheet.Shapes.AddConnector(Type:=msoConnectorElbow, _
                                                       BeginX:=0, BeginY:=0, _
                                                       EndX:=100, EndY:=100)

    '--------------------------
    ' 接続 & 書式設定
    '--------------------------
    With shpConnector
        With .ConnectorFormat
            .BeginConnect shpStart, BeginConnectionSite
            .EndConnect shpEnd, EndConnectionSite
        End With
        With .line
            .Visible = msoTrue
            .ForeColor.RGB = vbRed
            .Weight = 1
            .BeginArrowheadStyle = msoArrowheadNone
            .EndArrowheadStyle = msoArrowheadOpen
        End With
    End With

    '--------------------------
    ' コネクタ経路再計算 & 選択
    '--------------------------
    shpConnector.RerouteConnections
    shpConnector.Select

End Sub

'図形内検索
Public Sub subSearchInObject()
    Dim strWord     As String
    
    strWord = InputBox(vbLf & "検索語句を入力してください", "図形内文字列検索", ActiveCell.text)
    
    If strWord <> "" Then
        If fncSearchtext(ActiveSheet.Shapes, strWord) Then
            Exit Sub
        End If
    End If
            
    'Hitしない場合、メッセージ出力
    MsgBox "見つかりませんでした", Title:="図形内文字列検索"
    
End Sub

'【呼出関数】図形内テキストから文字列検索
Function fncSearchtext(impArea As Object, impWord As String) As Boolean
    Dim tmpshp  As Shape
    Dim Obj     As Object
    fncSearchtext = False
    
    'アクティブシート内の図形全てで検索を掛ける
    For Each tmpshp In impArea
    
        'グループ化されている図形の場合
        If tmpshp.Type = msoGroup Then
            '再帰呼び出し
            If fncSearchtext(tmpshp.GroupItemsm, impWord) Then
                fncSearchtext = True
                Exit Function
            End If
            GoTo lblNextShp
        
        'コメントの場合
        ElseIf tmpshp.Type = msoComment Then
            GoTo lblNextShp
            
        'その他(通常図形)の場合
        Else
            '図形にテキストが存在しない場合、
            If tmpshp.TextFrame2.HasText = msoFalse Then
                GoTo lblNextShp
            End If
        
            '図形に検索対象テキストが存在する場合、その図形の場所はスクロール
            If InStr(tmpshp.TextFrame.Characters.text, impWord) <> 0 Then
                ActiveWindow.ScrollRow = tmpshp.TopLeftCell.Row - 2
                ActiveWindow.ScrollColumn = tmpshp.TopLeftCell.Column - 2
                tmpshp.Select
            
                '続けて検索するか確認
                Set Obj = CreateObject("WScript.shell")
                If Obj.popup("続けて検索？", 0, "図形内検索", vbYesNo) = vbNo Then
                    fncSearchtext = True
                    Set Obj = Nothing
                    Exit Function
                End If
                Set Obj = Nothing
            End If
        End If
lblNextShp:
    Next tmpshp
    
End Function
