Attribute VB_Name = "modCustomMenu"
Option Explicit
'*****************************************************************************************
' 【カスタムメニュー設定 (セル、シート) - CustomMenuシート連動版】
'*****************************************************************************************

Private Const SHEET_NAME As String = "CustomMenu"
Private Const START_ROW As Long = 2
Private Const CUSTOM_TAG As String = "CUSTOM_MENU"

' 列定義
Private Const COL_TYPE As Long = 1         ' A: Type (Cell / Ply)
Private Const COL_GROUP As Long = 2        ' B: Group
Private Const COL_CATEGORY As Long = 3     ' C: Category (button / popup)
Private Const COL_CAPTION As Long = 4      ' D: Caption
Private Const COL_CODE As Long = 5         ' E: Code
Private Const COL_FACEID As Long = 6       ' F: FaceId
Private Const COL_ONACTION As Long = 7     ' G: OnAction
Private Const COL_BEGINGROUP As Long = 8   ' H: BeginGroup

'*--- メニュー切替(標準-カスタム)
Public Sub subSetCustomMenu()
    Dim cmdBarCtrl As CommandBarControl

    '■メニュー切り替え判定 (Tagでカスタム適用済みかを判定)
    For Each cmdBarCtrl In Application.CommandBars("Cell").Controls
        If cmdBarCtrl.Tag = CUSTOM_TAG Then
            '標準にリセットし、処理終了
            Call subResetCustomMenu
            Exit Sub
        End If
    Next cmdBarCtrl

    '■カスタムメニュー反映
    Call subBuildCustomMenu
End Sub

'*--- カスタムメニュー強制再読込 (シート編集後の即時反映用)
Public Sub subReloadCustomMenu()
    Call subResetCustomMenu
    Call subBuildCustomMenu
End Sub

'*--- カスタムメニューリセット
Public Sub subResetCustomMenu()
    Application.CommandBars("Cell").Reset
    Application.CommandBars("Ply").Reset
End Sub

'*--- CustomMenuシートから動的生成
Private Sub subBuildCustomMenu()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim r As Long
    Dim dictPopups As Object
    
    Dim barType As String
    Dim groupName As String
    Dim category As String
    Dim captionText As String
    Dim codeText As String
    Dim dispCaption As String
    Dim faceIdVal As Long
    Dim onActionText As String
    Dim isBeginGroup As Boolean
    Dim popupKey As String
    Dim popupCtrl As CommandBarControl

    Set ws = ThisWorkbook.Worksheets(SHEET_NAME)
    lastRow = ws.Cells(ws.Rows.count, COL_TYPE).End(xlUp).Row
    If lastRow < START_ROW Then Exit Sub

    '■標準メニューの初期化
    ' Cell: 標準メニューをすべて非表示(非表示不可の項目は削除)
    Call subHideStandardCellMenu
    ' Ply: 標準メニューを残すためリセットのみ実施
    Application.CommandBars("Ply").Reset

    '■シート定義順にカスタムメニューを構築
    Set dictPopups = CreateObject("Scripting.Dictionary")
    dictPopups.CompareMode = vbTextCompare

    For r = START_ROW To lastRow
        barType = Trim$(CStr(ws.Cells(r, COL_TYPE).Value))
        groupName = Trim$(CStr(ws.Cells(r, COL_GROUP).Value))
        category = LCase$(Trim$(CStr(ws.Cells(r, COL_CATEGORY).Value)))
        captionText = Trim$(CStr(ws.Cells(r, COL_CAPTION).Value))
        codeText = Trim$(CStr(ws.Cells(r, COL_CODE).Value))
        onActionText = Trim$(CStr(ws.Cells(r, COL_ONACTION).Value))
        isBeginGroup = CBool(ws.Cells(r, COL_BEGINGROUP).Value)

        If IsNumeric(ws.Cells(r, COL_FACEID).Value) And Trim$(CStr(ws.Cells(r, COL_FACEID).Value)) <> "" Then
            faceIdVal = CLng(ws.Cells(r, COL_FACEID).Value)
        Else
            faceIdVal = 0
        End If

        If barType = "" Or category = "" Or captionText = "" Then GoTo nextRow

        ' 表示名 + アクセスキー組み立て
        If codeText <> "" Then
            dispCaption = captionText & "(&" & codeText & ")"
        Else
            dispCaption = captionText
        End If

        Select Case category
            Case "popup"
                Set popupCtrl = fncAddCtrlPopup(barType, dispCaption, isBeginGroup)
                If groupName <> "" Then
                    popupKey = barType & "|" & groupName
                    Set dictPopups(popupKey) = popupCtrl
                End If

            Case "button"
                If groupName <> "" Then
                    popupKey = barType & "|" & groupName
                    If dictPopups.exists(popupKey) Then
                        Call fncAddCtrl(dictPopups(popupKey), dispCaption, faceIdVal, onActionText, isBeginGroup)
                    End If
                Else
                    Call fncAddCtrl(barType, dispCaption, faceIdVal, onActionText, isBeginGroup)
                End If
        End Select

nextRow:
    Next r
End Sub

'*--- Cellの標準メニューをすべて非表示/削除 (貼り付けのオプション含む)
Private Sub subHideStandardCellMenu()
    Dim cb As CommandBar
    Dim cmdBarCtrl As CommandBarControl
    Dim i As Long

    Set cb = Application.CommandBars("Cell")
    cb.Reset

    ' 削除によるインデックスずれを防ぐため末尾から処理
    For i = cb.Controls.count To 1 Step -1
        Set cmdBarCtrl = cb.Controls(i)
        On Error Resume Next
        cmdBarCtrl.Visible = False
        ' 「貼り付けのオプション(ID:21882)」「リンク」「メモ」「コメント」など
        ' Visible=False が効かないコントロールは削除する
        If cmdBarCtrl.Visible = True Or _
           cmdBarCtrl.ID = 21882 Or _
           cmdBarCtrl.Caption Like "*貼り付け*" Or _
           cmdBarCtrl.Caption Like "*リンク*" Or _
           cmdBarCtrl.Caption Like "*メモ*" Or _
           cmdBarCtrl.Caption Like "*コメント*" Then
            cmdBarCtrl.Delete
        End If
        On Error GoTo 0
    Next i
End Sub

'【関数】カスタムメニュー追加(OnAction)
Private Function fncAddCtrl(ByVal impType As Variant, _
                            ByVal impCaption As String, _
                            ByVal impFaceID As Long, _
                            ByVal impAction As String, _
                            ByVal impFlgGroup As Boolean) As CommandBarControl
    Dim cmdBarCtrl As CommandBarControl
    If IsObject(impType) Then
        Set cmdBarCtrl = impType.Controls.Add(Type:=msoControlButton, Temporary:=True)
    Else
        Set cmdBarCtrl = Application.CommandBars(impType).Controls.Add(Type:=msoControlButton, Temporary:=True)
    End If
    With cmdBarCtrl
        .Tag = CUSTOM_TAG
        .BeginGroup = impFlgGroup
        .Caption = impCaption
        If impFaceID > 0 Then .FaceId = impFaceID
        If impAction <> "" Then
            If InStr(impAction, "!") > 0 Then
                .OnAction = impAction
            Else
                .OnAction = ThisWorkbook.Name & "!" & impAction
            End If
        End If
    End With
    Set fncAddCtrl = cmdBarCtrl
End Function

'【関数】カスタムメニュー追加(Popup)
Private Function fncAddCtrlPopup(ByVal impType As Variant, _
                                 ByVal impCaption As String, _
                                 ByVal impFlgGroup As Boolean) As CommandBarControl
    Dim cmdBarCtrl As CommandBarControl
    If IsObject(impType) Then
        Set cmdBarCtrl = impType.Controls.Add(Type:=msoControlPopup, Temporary:=True)
    Else
        Set cmdBarCtrl = Application.CommandBars(impType).Controls.Add(Type:=msoControlPopup, Temporary:=True)
    End If
    With cmdBarCtrl
        .Tag = CUSTOM_TAG
        .BeginGroup = impFlgGroup
        .Caption = impCaption
    End With
    Set fncAddCtrlPopup = cmdBarCtrl
End Function

'***************************************************************************************
'* アイコン出力
'***************************************************************************************
Private Sub ShowcmdButtonIcon()
    Dim i As Integer
    Dim j As Integer
    Dim IconMnu As CommandBarControl
    Dim SubMenu As CommandBarControl
    
    'エラーを無視する
    On Error Resume Next
    'アイコンコマンドバーがあれば削除する
    CommandBars("アイコン").Delete
    
    CommandBars.Add Name:="アイコン", Position:=msoBarTop, Temporary:=True
    CommandBars("アイコン").Visible = True
    
    For i = 51 To 80
        Set IconMnu = CommandBars("アイコン").Controls.Add(Type:=msoControlPopup)

        IconMnu.Caption = "アイコン" & i

        For j = 1 To 30
            Set SubMenu = IconMnu.Controls.Add(Type:=msoControlButton)
            With SubMenu
                .Caption = "：" & (i - 1) * 30 + j
                .FaceId = (i - 1) * 30 + j
            End With
        Next j

    Next i

End Sub
