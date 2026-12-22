Attribute VB_Name = "modOperateOtherFile"
Option Explicit
'*****************************************************************************************
' ツール
'*****************************************************************************************

'「オブジェクトの選択」
Public Sub subModeObjSelect()
    Application.CommandBars.FindControl(ID:=182).Execute
End Sub

'「CSVファイル作成」押下処理
Public Sub subBtnCreateCSV()
    Dim myCB        As CommandBar
    Dim cmdBarCtrl  As CommandBarControl
    
    On Error Resume Next
    Application.CommandBars("CVS").Delete
    On Error GoTo 0
    
    Set myCB = Application.CommandBars.Add(Name:="CVS", Position:=msoBarPopup, Temporary:=True)

    Set cmdBarCtrl = myCB.Controls.Add(Type:=msoControlButton)
    With cmdBarCtrl
        .BeginGroup = False
        .Caption = "作成用シート生成"
        .FaceId = 123
        .OnAction = "test0000001"
    End With
    Set cmdBarCtrl = myCB.Controls.Add(Type:=msoControlButton)
    With cmdBarCtrl
        .BeginGroup = False
        .Caption = "CSVファイル作成"
        .FaceId = 173
        .OnAction = "subCreateCSV"
    End With
    
    myCB.ShowPopup
End Sub

'CVSファイル作成
Public Sub subCreateCSV()
    Dim wb          As Workbook:    Set wb = ActiveWorkbook
    Dim ws          As Worksheet:   Set ws = wb.ActiveSheet
    Dim fso         As New Scripting.FileSystemObject
    Dim ts          As TextStream
    Dim stsOpe      As Integer
    Dim cntColumn, cntRow, lenTmp, lenStr, i, j         As Integer
    Dim strTmp, strRow, fileCSV, strSplt, strCsvName    As String
    Dim varFile                                         As Variant
    On Error GoTo lbl_End

    '初期処理
    If ws.Cells(1, 3) <> "" And ws.Cells(2, 1) <> "" Then
        stsOpe = 9                                          '処理ステータス：初期値
        cntRow = ws.Cells(1, 1).End(xlDown).Row             'データサイズ取得（行）
        cntColumn = ws.Cells(1, 1).End(xlToRight).Column    'データサイズ取得（列）
        fileCSV = "211"                                     'ファイル形式：初期値
    Else
        'A3、B1に値が無い場合は処理終了
        stsOpe = 2
        GoTo lbl_End
    End If
    
lbl_first:
    'ファイル形式選択
    fileCSV = InputBox(Prompt:="データ長   [固定長…1, 可変長…2]" & vbLf & _
                               "区切り文字[カンマ…1, TAB…2,無し…3]" & vbLf & _
                               "保存種別  [上書き…1, 追加保存…2]", _
                       Title:="ファイル形式", _
                       Default:=fileCSV)
                       
    'データ長判定
    Select Case Mid(fileCSV, 1, 1)
        '固定長
        Case 1
        '可変長
        Case 2
        Case ""
            '処理中止
            stsOpe = 1
            GoTo lbl_End
        '上記以外
        Case Else
            '警告
            If MsgBox("データ長を正しく選択してください", vbCritical + vbRetryCancel) = vbOK Then
                GoTo lbl_first
            Else
                '処理中止
                stsOpe = 1
                GoTo lbl_End
            End If
    End Select
    
    '区切り文字判定
    Select Case Mid(fileCSV, 2, 1)
        'カンマ区切り
        Case 1
            strSplt = ","
        'TAB区切り
        Case 2
            strSplt = vbTab
        '区切り文字無し
        Case 3
            strSplt = ""
        '上記以外
        Case Else
            '警告
            If MsgBox("区切り文字を正しく選択してください", vbCritical + vbRetryCancel) = vbOK Then
                GoTo lbl_first
            Else
                '処理中止
                stsOpe = 1
                GoTo lbl_End
            End If
    End Select
            
    '保存種別判定
    Select Case Mid(fileCSV, 3, 1)
        '上書き
        Case 1
            strCsvName = ws.Name & ".csv"
        '追加保存
        Case 2
            strCsvName = EditUniqueName(wb.Path, ws.Name & ".csv")
        '上記以外
        Case Else
            '警告
            If MsgBox("保存種別を正しく選択してください", vbCritical + vbRetryCancel) = vbOK Then
                GoTo lbl_first
            Else
                '処理中止
                stsOpe = 1
                GoTo lbl_End
            End If
    End Select
            
    'データ書き込み
    Set ts = fso.CreateTextFile(fileName:=wb.Path & "\" & strCsvName, Overwrite:=True)
    For i = 3 To cntRow
        strRow = ""
        
        For j = 1 To cntColumn
            'データ長別処理
            Select Case Left(fileCSV, 1)
                '固定長
                Case 1
                    '項目長判定
                    lenTmp = Mid(ws.Cells(2, j), 2, Len(ws.Cells(2, j)))
                    lenStr = Len(ws.Cells(i, j))
                    If lenStr >= lenTmp Then
                        strTmp = Left(ws.Cells(i, j), lenTmp)
                    Else
                        If Left(ws.Cells(2, j), 1) = "N" Then
                            strTmp = Application.WorksheetFunction.Rept("0", lenTmp - lenStr) & ws.Cells(i, j)
                        Else
                            strTmp = ws.Cells(i, j) & Application.WorksheetFunction.Rept(" ", lenTmp - lenStr)
                        End If
                    End If
                '可変長
                Case 2
                    '「"」が含まれている場合、エスケープ文字付与
                    If InStr(ws.Cells(i, j), """") Then
                        strTmp = """" & Replace(ws.Cells(i, j), """", """""") & """"
                    Else
                        strTmp = """" & ws.Cells(i, j) & """"
                    End If
                    
            End Select
            '区切り文字を付与して結合
            If strRow = "" Then
                strRow = strTmp
            Else
                strRow = strRow & strSplt & strTmp
            End If
        
        Next j
        '行単位で書き込み
        ts.WriteLine strRow
    Next i
    ts.Close
    stsOpe = 0
    
lbl_End:
    '終了処理
    Set ts = Nothing
    Set fso = Nothing
    Select Case stsOpe
        Case 0
            MsgBox strCsvName & " を作成しました。", vbInformation
        Case 1
            MsgBox "CSV出力せず終了しました。"
        Case 2
            MsgBox "CSV出力用シートでない為、終了しました。", vbCritical
        Case Else
            MsgBox "エラー終了しました。", vbExclamation
    End Select
End Sub

'メモファイル作成
Public Sub subMemoOpen()
Attribute subMemoOpen.VB_ProcData.VB_Invoke_Func = " \n14"
    Dim clsFixVal       As New clsFixedValue
    Dim strOrgnPath     As String       'メモファイル(原紙)のフルパス
    Dim strMemoName     As String       'コピー後ファイル名
    
    strOrgnPath = clsFixVal.GetFixVal("Folder", "Memo") & "\" & clsFixVal.GetFixVal("File", "Memo")
    
    'コピーファイル名設定(タイムスタンプ付与)
    strMemoName = Replace(strOrgnPath, "yyyyMMdd_HHmmss", Format(Now(), "yyyyMMdd_HHmmss"))

    'ファイルをコピーして開く
    FileCopy strOrgnPath, strMemoName
    Workbooks.Open (strMemoName)
    
End Sub

'ファイルリネーム（元ファイルold退避）
Public Sub subFileRename()
    Dim strNameFrom As String       '元ファイルのフルパス
    Dim strPathFrom As String       '元ファイルの格納先
    Dim strOldFile  As String       'old退避した元ファイル
    On Error GoTo lblEnd

    '初期処理
    Call StartSection("File Rename...")
    
    strNameFrom = ActiveWorkbook.FullName
    strPathFrom = ActiveWorkbook.Path

    '保存先選択
    With Application.FileDialog(msoFileDialogSaveAs)
        .InitialFileName = strNameFrom          '初期値：元ファイル
        .AllowMultiSelect = False               '複数選択不可
        If .Show = True Then
            'リネーム＆移動
            .Execute
        End If
    End With
    
    '元ファイルをoldファイルに移動(重複する場合、連番付与)
    strOldFile = MoveFile(strNameFrom, strPathFrom & "\old", 3)

lblEnd:
    Call EndSection

End Sub

'「ブックマーク」押下処理
Private Sub subBtnBookmark()
    Dim myCB        As CommandBar
    Dim cmdBarCtrl  As CommandBarControl
    Dim clsFixVal   As New clsFixedValue
    Dim tmpDic      As Variant
    Dim tmpArr()    As Variant
    Dim tmpKey      As String
    Dim i           As Integer
    
    '*--- 固定値取得
    Set tmpDic = clsFixVal.GetFixTbl("Bookmark")
    For i = 1 To 10
        tmpKey = "Bookmark/" & i & "//"
        If tmpDic.exists(tmpKey) Then
            ReDim Preserve tmpArr(1 To i)
            tmpArr(i) = tmpDic.Item(tmpKey)
        End If
    Next i
    
    '*--- 一次ポップアップメニュー編集
    On Error Resume Next
    Application.CommandBars("Bookmark").Delete
    On Error GoTo 0
    
    Set myCB = Application.CommandBars.Add(Name:="Bookmark", Position:=msoBarPopup, Temporary:=True)
    
    For i = 1 To UBound(tmpArr)
        If tmpArr(i)(2) <> "" Then
            Set cmdBarCtrl = myCB.Controls.Add(Type:=msoControlButton)
            With cmdBarCtrl
                .Caption = tmpArr(i)(2)
                If tmpArr(i)(3) = "Folder" Then
                    .FaceId = 32
                Else
                    .FaceId = 142
                End If
                .OnAction = "subOpenBookmark" & Format(i, "00")
                If i <> 1 Then
                    If tmpArr(i - 1)(3) <> tmpArr(i)(3) Then
                        .BeginGroup = True
                    End If
                End If
            End With
        End If
    Next i
    
    myCB.ShowPopup
End Sub

'ブックマークオープン
Private Sub subOpenBookmark(ByVal impNo As Integer)
    Dim clsFixVal   As New clsFixedValue
    Dim bm          As Variant
    
    bm = clsFixVal.GetFixRng("Bookmark", impNo)
    
    '存在チェック（存在しないときに別の場所が開くのを防ぐ）
    If Dir(bm(1), vbDirectory) = "" Then
        MsgBox "フォルダが見つかりません。" & vbCrLf & "パス：" & bm(1), vbExclamation
        Exit Sub
    End If
    
    Shell "explorer.exe """ & bm(1) & """", vbNormalFocus
    
End Sub
Private Sub subOpenBookmark01()
   Call subOpenBookmark("1")
End Sub
Private Sub subOpenBookmark02()
   Call subOpenBookmark("2")
End Sub
Private Sub subOpenBookmark03()
   Call subOpenBookmark("3")
End Sub
Private Sub subOpenBookmark04()
   Call subOpenBookmark("4")
End Sub
Private Sub subOpenBookmark05()
   Call subOpenBookmark("5")
End Sub
Private Sub subOpenBookmark06()
   Call subOpenBookmark("6")
End Sub
Private Sub subOpenBookmark07()
   Call subOpenBookmark("7")
End Sub
Private Sub subOpenBookmark08()
   Call subOpenBookmark("8")
End Sub
Private Sub subOpenBookmark09()
   Call subOpenBookmark("9")
End Sub
Private Sub subOpenBookmark10()
   Call subOpenBookmark("10")
End Sub
