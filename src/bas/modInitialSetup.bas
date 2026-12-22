Attribute VB_Name = "modInitialSetup"
Option Explicit

'****************************************************************************************
' 【初期セットアップ】
'****************************************************************************************
Public Sub subInitialSetup()
    'On Error GoTo lbl_End
    
    Application.DisplayAlerts = False
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    '*--- Excelオプション設定
    Call subApplyExcelSettings
    Call AddReferences(ThisWorkbook)
    
    '*--- Thisworkbookモジュール作成 (modThisworkbookをコピー)
    Call subPersonalSetting
    
    '*--- Configファイル作成（レイアウト設定、.bas 取込、初期値.tsv 取込）
    Call subGenerateConfigFile
    
    '*--- work.xlsm 作成（レイアウト設定、.bas 取込）
    Call modWrkSetup.subGenerateWorkFile
        
    '*--- memo.xlsx 作成
    Call subGenerateMemoFile
    
lbl_End:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    
End Sub

'****************************************************************************************
' 【Excelオプション設定】
'****************************************************************************************
Private Sub subApplyExcelSettings()

    '1. ユーザー設定リストの登録（「①～?」「A～Z」）
    RegisterCustomList BuildCircledNumbers()
    RegisterCustomList BuildAlphabetList()

    '2. 「オートコンプリートを使用する」をOFF
    Application.EnableAutoComplete = False

    '3. 「オートコレクトのオプション」の設定変更
    With Application.AutoCorrect
        .TwoInitialCapitals = False    ' 2文字目を小文字にする
        .CorrectSentenceCap = False    ' 文の先頭文字を大文字にする
    End With

    '4. 「選択時にクイック分析オプションを表示する」をOFF
    Application.ShowQuickAnalysis = False

    '5. デフォルトのフォントを「Meiryo UI」に変更
    Application.StandardFont = "Meiryo UI"

End Sub

'【ユーザー設定リスト追加】
' （未登録の場合のみ追加）
Private Sub RegisterCustomList(ByVal listArr As Variant)
    Dim listNum As Long
    On Error Resume Next
    listNum = Application.GetCustomListNum(listArr)
    On Error GoTo 0

    If listNum = 0 Then
        Application.AddCustomList ListArray:=listArr
    End If
End Sub

'【「①～?」の配列を生成】
'（VBEの文字化け回避のためChrWを使用）
Private Function BuildCircledNumbers() As Variant
    Dim arr(0 To 49) As Variant
    Dim i As Long

    ' ①～⑳ (U+2460 ～ U+2473)
    For i = 0 To 19
        arr(i) = ChrW(&H2460 + i)
    Next i

    ' ?～? (U+3251 ～ U+325F)
    For i = 0 To 14
        arr(20 + i) = ChrW(&H3251 + i)
    Next i

    ' ?～? (U+32B1 ～ U+32BF)
    For i = 0 To 14
        arr(35 + i) = ChrW(&H32B1 + i)
    Next i

    BuildCircledNumbers = arr
End Function

'【「A～Z」配列を生成】
Private Function BuildAlphabetList() As Variant
    Dim arr(0 To 25) As Variant
    Dim i As Long

    For i = 0 To 25
        arr(i) = Chr(65 + i)
    Next i

    BuildAlphabetList = arr
End Function

'****************************************************************************************
'【PERSONAL.xlsb 設定】
'****************************************************************************************
Private Sub subPersonalSetting()
    Dim cnttsv  As Long
    Dim tmpSht  As Worksheet
    
    '*--- Thisworkbookモジュール作成 (modThisworkbookをコピー)
    Call subCopyProcedure(ThisWorkbook, "Workbook_Open", "modThisWorkbook", "ThisWorkbook")
    Call subCopyProcedure(ThisWorkbook, "Workbook_Beforeclose", "modThisWorkbook", "ThisWorkbook")
    
    '*--- tsv取込
    Set tmpSht = ThisWorkbook.Worksheets(1)
    With tmpSht
        .Name = "FixedValue"
        .Range("A2") = "キー1"
        .Range("B2") = "キー2"
        .Range("C2") = "キー3"
        .Range("D2") = "キー4"
        .Range("E2") = "値1"
        .Range("F2") = "値2"
        .Range("G2") = "値3"
        .Range("H2") = "値4"
        .Range("I2") = "内容説明/備考"
        cnttsv = ImportTsvToSheet(tmpSht, "C:\work\_config\excel\tsv\" & .Name & ".tsv", False, 3)
    End With
    
    Set tmpSht = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.count))
    With tmpSht
        .Name = "OnKey"
        .Range("A2") = "Ctrl ^"
        .Range("B2") = "Shift +"
        .Range("C2") = "Alt %;"
        .Range("D2") = "Key"
        .Range("E2") = "OnAction"
        .Range("F2") = "備考"
        cnttsv = ImportTsvToSheet(tmpSht, "C:\work\_config\excel\tsv\" & .Name & ".tsv", False, 3)
    End With
    
    Set tmpSht = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.count))
    With tmpSht
        .Name = "CustomMenu"
        .Range("A2") = "Type"
        .Range("B2") = "Group"
        .Range("C2") = "Category"
        .Range("D2") = "Caption"
        .Range("E2") = "Code"
        .Range("F2") = "FaceId"
        .Range("G2") = "OnAction"
        .Range("H2") = "BeginGroup"
        cnttsv = ImportTsvToSheet(tmpSht, "C:\work\_config\excel\tsv\" & .Name & ".tsv", False, 3)
    End With

End Sub

'****************************************************************************************
'【configuration.xlsm】
'****************************************************************************************
Private Sub subGenerateConfigFile()
    Dim clsFixVal   As New clsFixedValue
    Dim Path        As String
    Dim Name        As String
    Dim dicSheet    As Variant
    Dim dicHeader   As Variant
    Dim dicChkbox   As Variant
    Dim arrSheet    As Variant
    Dim arrHeader   As Variant
    Dim arrChkbox   As Variant
    Dim cntCol      As Long
    Dim cntKey      As String
    Dim cntBas      As Long
    Dim cnttsv      As Long
    Dim wb          As Workbook
    Dim tmpSheet    As Worksheet
    Dim tmpbtn      As Button
    Dim i           As Long
        
    '*--- 固定値取得
    Path = clsFixVal.GetFixVal("Folder", "Config")
    Name = clsFixVal.GetFixVal("File", "Config")
    Set dicSheet = clsFixVal.GetFixTbl("Config", "Sheet")
    Set dicHeader = clsFixVal.GetFixTbl("Config", "Header")
    Set dicChkbox = clsFixVal.GetFixTbl("Config", "Checkbox")
    
    '*--- 新規ファイル作成
    Set wb = Workbooks.Add
    wb.SaveAs fileName:=(JoinPath(Path, Name)), FileFormat:=xlOpenXMLWorkbookMacroEnabled
    
    '*--- 配色設定＆参照設定
    Call ColorScheme
    Call AddReferences(wb)
    
    '*--- シート作成
    '4シート用意
    For i = 0 To dicSheet.count - 1
        arrChkbox = Empty
        
        Set tmpSheet = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.count))
        arrSheet = dicSheet.items()(i)
        With tmpSheet
            '*--- ファイル名
            .Name = arrSheet(1)
            
            '*--- レイアウト
            '目盛線：OFF
            ActiveWindow.DisplayGridlines = False
            'ヘッダ
            arrHeader = Split(dicHeader.Item("Config/Header/" & .Name & "/")(1), ";")
            cntCol = UBound(arrHeader) - LBound(arrHeader) + 1
            cntKey = dicHeader.Item("Config/Header/" & .Name & "/")(2)
            .Range("A2").Resize(, cntCol) = arrHeader
            .Range(.Cells(2, 1), .Cells(52, cntCol)).Select
            Call subChangeMatrix
            .Range(.Cells(2, 1), .Cells(2, CLng(cntKey))).Interior.Color = RGB(192, 0, 0)
            '拡大縮小:85%
            ActiveWindow.Zoom = 85
            'ウィンドウ枠の固定
            Application.GoTo .Range("A3"), True
            .Cells(3, CLng(cntKey) + 1).Select
            ActiveWindow.FreezePanes = True
        
            '*--- 初期値.tsv取込
            'チェックボックス位置判定
            If Len(dicChkbox.Item("Config/Checkbox/" & .Name & "/")(1)) > 0 Then
                arrChkbox = Split(dicChkbox.Item("Config/Checkbox/" & .Name & "/")(1), ";")
            End If
            'tsv取込
            cnttsv = ImportTsvToSheet(tmpSheet, JoinPath(Path, "tsv\") & .Name & ".tsv", False, 3, arrChkbox)
            '列幅最適化
            .Range(.Cells(2, 1), .Cells(cnttsv + 2, cntCol)).Columns.AutoFit

            '*--- バックアップボタン配置
            .Rows(1).RowHeight = 30
             Set tmpbtn = .Buttons.Add(.Range("A1").Left + 5, .Range("A1").Top + 5, 80, 20)
            With tmpbtn
                .Name = "btnBackupTsv"
                .Caption = "Backup"
                .OnAction = "'" & wb.Name & "'!subBackupTsv"
                .Placement = xlMove
            End With
            
            'exportedUIの場合、「取込」「ファイル出力」ボタン追加
            If .Name = "exportedUI" Then
                '取込
                 Set tmpbtn = .Buttons.Add(.Range("B1").Left + 55, .Range("B1").Top + 5, 80, 20)
                With tmpbtn
                    .Name = "btnImportExpui"
                    .Caption = "取込"
                    .OnAction = "'" & wb.Name & "'!subImportExportedUI"
                    .Placement = xlMove
                End With
                'ファイル出力
                 Set tmpbtn = .Buttons.Add(.Range("C1").Left + 10, .Range("C1").Top + 5, 80, 20)
                With tmpbtn
                    .Name = "btnImportExpui"
                    .Caption = "ファイル出力"
                    .OnAction = "'" & wb.Name & "'!subCreateExportedUI"
                    .Placement = xlMove
                End With
            End If
            
            .Range("A3").Select
        End With
    Next i
    '"Sheet1"は削除
    wb.Worksheets("Sheet1").Delete
    
    '*--- bas/cls取込
    cntBas = ImportBas(wb, JoinPath(Path, "bas"), "modCfg*")
    cntBas = ImportBas(wb, JoinPath(Path, "bas"), "*.cls")
    cntBas = ImportBas(wb, JoinPath(Path, "bas"), "汎用関数*")
    'ブックモジュールをコピー
    Call subCopyProcedure(wb, "Workbook_BeforeSave", "modCfgThisWorkbook", "ThisWorkbook")
    
    '*--- exportedUIファイル出力 (※設定はps1側で実施)
    Application.Run wb.Name & "!subCreateExportedUI"
    
    '*--- 保存して閉じる
    wb.Worksheets(1).Select
    wb.Close SaveChanges:=True
    
End Sub

'****************************************************************************************
'【memo.xlsx 作成】
'****************************************************************************************
Private Sub subGenerateMemoFile()
    Dim clsFixVal   As New clsFixedValue
    Dim Path        As String
    Dim Name        As String
    Dim wb          As Workbook
    Dim tmpSheet    As Worksheet
        
    '*--- 固定値からパス・ファイル名取得
    Path = clsFixVal.GetFixVal("Folder", "Memo")
    Name = clsFixVal.GetFixVal("File", "Memo")
    
    '*--- 新規ファイル作成
    Set wb = Workbooks.Add
    wb.SaveAs fileName:=(JoinPath(Path, Name)), FileFormat:=xlOpenXMLWorkbook
     
    '*--- 配色設定＆参照設定
    Call ColorScheme
    
    '*--- シート作成
    ' 3シート用意
    wb.Worksheets.Add After:=wb.Worksheets(wb.Worksheets.count)
    wb.Worksheets.Add After:=wb.Worksheets(wb.Worksheets.count)
    
    '*--- レイアウト設定
    For Each tmpSheet In wb.Worksheets
        tmpSheet.Select
        '列幅：2.0pt
        Selection.ColumnWidth = 2
        '目盛線：OFF
        ActiveWindow.DisplayGridlines = False
    Next tmpSheet
    
    '*--- 保存して閉じる
    wb.Worksheets(1).Select
    wb.Close SaveChanges:=True
    
End Sub
