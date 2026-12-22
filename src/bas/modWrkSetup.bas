Attribute VB_Name = "modWrkSetup"
Option Explicit

' ==============================================================================
' work.xlsm 自動構築セットアップ用モジュール（subInitialSetup から無人実行）
' ==============================================================================

Private Const WORK_FILE_PATH   As String = "C:\work\tools\work.xlsm"
Private Const WORK_BAS_DIR     As String = "C:\work\_config\excel\bas\"
Private Const PJ_BASE_DIR      As String = "C:\work\pj\"
Private Const DEFAULT_FONT     As String = "Meiryo UI"

' カラー定数（RGB）
Private Const CLR_HEADER_BG    As Long = &HF0F3EE    ' RGB(238, 243, 240)
Private Const CLR_INPUT_YELLOW As Long = &HDBF9FF    ' RGB(255, 249, 219)
Private Const CLR_KPI_WAIT_BG  As Long = &HE0F3FF    ' RGB(255, 243, 224)
Private Const CLR_KPI_OVER_BG  As Long = &HE2E2FE    ' RGB(254, 226, 226)
Private Const CLR_DONE_BG      As Long = &HF6F4F3    ' RGB(243, 244, 246)
Private Const CLR_DONE_FONT    As Long = &HAF9C9C    ' RGB(156, 156, 175)
Private Const CLR_ME_BG        As Long = &HECF4E6    ' RGB(230, 244, 236)
Private Const CLR_ME_FONT      As Long = &H315E0C    ' RGB(12, 94, 49)
Private Const CLR_OTHER_BG     As Long = &HE0F3FF    ' RGB(255, 243, 224)
Private Const CLR_OTHER_FONT   As Long = &H953B4     ' RGB(180, 83, 9)
Private Const CLR_OVER_FONT    As Long = &H1C1CB9    ' RGB(185, 28, 28)
Private Const CLR_TODAY_BG     As Long = &HC7F3FE    ' RGB(254, 243, 199)

' ==============================================================================
' subInitialSetup から呼び出すメイン処理（ポップアップなし）
' ==============================================================================
Public Sub subGenerateWorkFile(Optional ByVal closeAfterSave As Boolean = True)
    Dim wb            As Workbook
    Dim importedCount As Long
    Dim prevScreen    As Boolean
    Dim prevAlerts    As Boolean
    Dim prevEvents    As Boolean
    Dim prevCalc      As XlCalculation
    Dim errNum        As Long
    Dim errDesc       As String

    prevScreen = Application.ScreenUpdating
    prevAlerts = Application.DisplayAlerts
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation

'    On Error GoTo ErrHandler

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    EnsureFolderPath GetParentFolder(WORK_FILE_PATH)

    Set wb = Workbooks.Add(xlWBATWorksheet)

    ' 1. 全シート作成・順序整理
    PrepareWorksheets wb

    ' 2. 各シート構築
    BuildMasterSheet wb.Worksheets("Master")
    BuildFuncSheet wb.Worksheets("Func")
    BuildTaskSheet wb.Worksheets("Task")
    BuildMemoSheet wb.Worksheets("Memo")
    BuildScratchSheet wb.Worksheets("Scratch")
    BuildGlossarySheet wb.Worksheets("Glossary")
    BuildArchiveSheet wb.Worksheets("_Archive")

    ' 3. workファイルに必要な .bas を既存関数 ImportBas で一括インポート
    importedCount = ImportBas(wb, WORK_BAS_DIR, "*Wrk*.bas", "WrkSetup")

    ' 4. ThisWorkbook / 各シートへ軽量イベントコードを注入（Worksheet_Change不使用）
    InjectWorkbookAndSheetEvents wb
    
    ' 5. 初期表示シートを Task にして保存（ここでブック名を work.xlsm に確定）
    wb.Worksheets("Task").Activate
    wb.Worksheets("Task").Range("B1").Select

    Application.Calculation = xlCalculationAutomatic
    wb.SaveAs fileName:=WORK_FILE_PATH, FileFormat:=xlOpenXMLWorkbookMacroEnabled

    ' 6. ブック名確定後に自ブック(work.xlsm)のマクロを明示的にボタンへ紐づけて再保存
    BindWorkButtonMacros wb
    wb.Save

    If closeAfterSave Then
        wb.Close SaveChanges:=False
    End If
    
    Application.ScreenUpdating = prevScreen
    Application.DisplayAlerts = prevAlerts
    Application.EnableEvents = prevEvents
    Application.Calculation = prevCalc
    Exit Sub

ErrHandler:
    errNum = Err.Number
    errDesc = Err.Description

    Application.ScreenUpdating = prevScreen
    Application.DisplayAlerts = prevAlerts
    Application.EnableEvents = prevEvents
    Application.Calculation = prevCalc

    Err.Raise errNum, "modWrkSetup.subGenerateWorkFile", errDesc
End Sub

' ==============================================================================
' シート構成の初期化（左から使用頻度順に配置）
' ==============================================================================
Private Sub PrepareWorksheets(ByVal wb As Workbook)
    Dim sheetNames As Variant
    Dim i          As Long
    Dim ws         As Worksheet

    sheetNames = Array("Task", "Memo", "Scratch", "Glossary", "Func", "Master", "_Archive")

    wb.Worksheets(1).Name = sheetNames(0)
    For i = 1 To UBound(sheetNames)
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.count))
        ws.Name = sheetNames(i)
    Next i

    For Each ws In wb.Worksheets
        ws.Cells.Font.Name = DEFAULT_FONT
        ws.Cells.Font.Size = 10
    Next ws
End Sub

' ==============================================================================
' Master シート構築（1列空けて配置しテーブル重複エラー1004を防止）
' ==============================================================================
Private Sub BuildMasterSheet(ByVal ws As Worksheet)
    Dim colIdx As Long

    ws.Range("A1").Value = "各シートの入力規則（プルダウン）参照用マスタテーブル"
    ws.Range("A1").Font.Color = RGB(75, 85, 99)
    ws.Rows(1).RowHeight = 22

    CreateMasterListTable ws, 1, "tblStatus", "ステータス", Array("未着手", "進行中", "確認待ち", "保留", "完了")
    CreateMasterListTable ws, 3, "tblBall", "ボール持ち", Array("自分", "顧客", "PM・PL", "他チーム")
    CreateMasterListTable ws, 5, "tblTaskType", "タスク区分", Array("設計書作成", "レビュー対応", "調査", "Q&A", "会議・調整", "事務")
    CreateMasterListTable ws, 7, "tblPriority", "優先度", Array("高", "中", "低")
    CreateMasterListTable ws, 9, "tblMemoTag", "メモタグ", Array("MTG", "仕様", "調査", "SAP操作", "TODO候補", "雑記")
    CreateMasterListTable ws, 11, "tblGlossaryCat", "用語区分", Array("業務", "SAP標準", "T-Code", "テーブル", "項目", "PJ固有", "システム")
    CreateMasterListTable ws, 13, "tblModule", "モジュール", Array("FI", "CO", "MM", "SD", "PP", "BASIS", "ABAP", "共通")
    CreateMasterListTable ws, 15, "tblWricef", "WRICEF", Array("Report", "Interface", "Conversion", "Enhancement", "Form", "Workflow", "標準設定")

    For colIdx = 1 To 15
        If colIdx Mod 2 = 1 Then
            ws.Columns(colIdx).ColumnWidth = 15
        Else
            ws.Columns(colIdx).ColumnWidth = 2
        End If
    Next colIdx

    ApplyFreezePanes ws, "A3"
End Sub

Private Sub CreateMasterListTable( _
    ByVal ws As Worksheet, _
    ByVal colIdx As Long, _
    ByVal tblName As String, _
    ByVal headerText As String, _
    ByVal items As Variant)

    Dim i       As Long
    Dim lastRow As Long
    Dim lo      As ListObject

    ws.Cells(2, colIdx).Value = headerText
    For i = LBound(items) To UBound(items)
        ws.Cells(3 + i - LBound(items), colIdx).Value = items(i)
    Next i
    lastRow = 2 + (UBound(items) - LBound(items) + 1)

    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range(ws.Cells(2, colIdx), ws.Cells(lastRow, colIdx)), , xlYes)
    lo.Name = tblName
    lo.TableStyle = "TableStyleMedium14"
End Sub

'==============================================================================
' Func シート構築
' ==============================================================================
Private Sub BuildFuncSheet(ByVal ws As Worksheet)
    Dim headers As Variant
    Dim lo      As ListObject
    Dim i       As Long

    ws.Rows(1).RowHeight = 24
    ws.Range("A1").Value = "機能検索"
    StyleLabelCell ws.Range("A1")
    StyleInputCell ws.Range("B1")
    ws.Range("C1").Value = "機能IDダブルクリックでフォルダ起動 / 未作成時はVBAで単一作成"
    ws.Range("C1").Font.Color = RGB(75, 85, 99)

    AddFormButton ws, ws.Range("E1"), "btnFuncSearch", "検索実行", "modWrkActions.RunActiveSheetSearch"
    AddFormButton ws, ws.Range("G1"), "btnFuncAdd", "+ 機能追加", "modWrkActions.AddNewFunc"

    headers = Array("機能ID", "機能名", "WRICEF", "フェーズ", "設計書URL", "ローカルパス", "関係者", "_SearchKey")
    For i = LBound(headers) To UBound(headers)
        ws.Cells(2, i + 1).Value = headers(i)
    Next i

    ws.Cells(3, 1).Value = "COMMON"
    ws.Cells(3, 2).Value = "案件共通・規約・定例管理"
    ws.Cells(3, 3).Value = "標準設定"
    ws.Cells(3, 4).Value = "運用中"
    ws.Cells(3, 5).Value = ""
    ws.Cells(3, 7).Value = "チーム共通"

    ' 先にテーブルを作成・命名してから構造化参照の数式を設定する
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A2:H3"), , xlYes)
    lo.Name = "tblFunc"
    lo.TableStyle = "TableStyleMedium14"

    lo.ListColumns("ローカルパス").DataBodyRange.Formula = "=""" & PJ_BASE_DIR & """&[@機能ID]"
    lo.ListColumns("_SearchKey").DataBodyRange.Formula = "=[@機能ID]&"" ""&[@機能名]&"" ""&[@WRICEF]&"" ""&[@フェーズ]&"" ""&[@関係者]"
    ws.Range("F1").Formula = "=""表示: ""&SUBTOTAL(3,tblFunc[機能ID])&""件"""

    ApplyListValidation lo.ListColumns("WRICEF").DataBodyRange, "=INDIRECT(""tblWricef[WRICEF]"")"

    SetColumnWidths ws, Array(14, 30, 14, 14, 32, 26, 22, 10)
    ws.Columns(8).Hidden = True
    ApplyFreezePanes ws, "A3"
End Sub

' ==============================================================================
' Task シート構築
' ==============================================================================
Private Sub BuildTaskSheet(ByVal ws As Worksheet)
    Dim headers As Variant
    Dim lo      As ListObject
    Dim i       As Long

    ws.Rows(1).RowHeight = 24
    ws.Rows(2).RowHeight = 24

    ws.Range("A1").Value = "検索"
    StyleLabelCell ws.Range("A1")
    StyleInputCell ws.Range("B1:C1")
    ws.Range("B1:C1").Merge
    StyleInputCell ws.Range("D1")
    ApplyListValidation ws.Range("D1"), "=INDIRECT(""tblFunc[機能ID]"")"

    ws.Range("E1").Value = "未完了"
    StyleLabelCell ws.Range("E1")
    StyleKpiCell ws.Range("F1"), CLR_ME_BG, CLR_ME_FONT

    ws.Range("G1").Value = "自分"
    StyleLabelCell ws.Range("G1")
    StyleKpiCell ws.Range("H1"), CLR_ME_BG, CLR_ME_FONT

    ws.Range("A2").Value = "※検索セル/集計セル/機能ID/ID列のダブルクリック対応（Worksheet_Change不使用）"
    ws.Range("A2").Font.Size = 9
    ws.Range("A2").Font.Color = RGB(107, 114, 128)

    ws.Range("E2").Value = "相手待ち"
    StyleLabelCell ws.Range("E2")
    StyleKpiCell ws.Range("F2"), CLR_KPI_WAIT_BG, CLR_OTHER_FONT

    ws.Range("G2").Value = "要対応"
    StyleLabelCell ws.Range("G2")
    StyleKpiCell ws.Range("H2"), CLR_KPI_OVER_BG, CLR_OVER_FONT

    ws.Range("I2").Font.Color = RGB(75, 85, 99)

    AddFormButton ws, ws.Range("I1"), "btnTaskAdd", "+ タスク追加", "modWrkActions.AddNewTask"
    AddFormButton ws, ws.Range("J1"), "btnTaskSearch", "検索実行", "modWrkActions.RunActiveSheetSearch"
    AddFormButton ws, ws.Range("K1"), "btnTaskDone", "完了トグル", "modWrkActions.ToggleTaskDone"
    AddFormButton ws, ws.Range("J2"), "btnTaskHideDone", "完了表示切替", "modWrkActions.ToggleHideDoneTasks"
    AddFormButton ws, ws.Range("K2"), "btnTaskReset", "フィルタ解除", "modWrkActions.ResetTaskFilters"

    headers = Array("ID", "ステータス", "ボール", "機能ID", "区分", "タスク内容", "期限", "優先", "次アクション / メモ", "登録日", "完了日", "_SearchKey")
    For i = LBound(headers) To UBound(headers)
        ws.Cells(3, i + 1).Value = headers(i)
    Next i

    ws.Cells(4, 1).Value = "T-001"
    ws.Cells(4, 2).Value = "未着手"
    ws.Cells(4, 3).Value = "自分"
    ws.Cells(4, 4).Value = "COMMON"
    ws.Cells(4, 5).Value = "事務"
    ws.Cells(4, 6).Value = "Funcシートに担当機能IDを登録する"
    ws.Cells(4, 7).Value = Date
    ws.Cells(4, 8).Value = "中"
    ws.Cells(4, 9).Value = "初期セットアップ確認用タスク"
    ws.Cells(4, 10).Value = Date
    ws.Cells(4, 11).Value = ""

    ' 先にテーブルを作成・命名してから構造化参照の数式を設定する
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A3:L4"), , xlYes)
    lo.Name = "tblTask"
    lo.TableStyle = "TableStyleMedium14"

    lo.ListColumns("_SearchKey").DataBodyRange.Formula = "=[@ID]&"" ""&[@ステータス]&"" ""&[@ボール]&"" ""&[@機能ID]&"" ""&[@区分]&"" ""&[@タスク内容]&"" ""&[@[次アクション / メモ]]"
    ws.Range("F1").Formula = "=COUNTIF(tblTask[ステータス],""<>完了"")"
    ws.Range("H1").Formula = "=COUNTIFS(tblTask[ステータス],""<>完了"",tblTask[ボール],""自分"")"
    ws.Range("F2").Formula = "=COUNTIFS(tblTask[ステータス],""<>完了"",tblTask[ボール],""<>自分"")"
    ws.Range("H2").Formula = "=COUNTIFS(tblTask[ステータス],""<>完了"",tblTask[期限],""<=""&TODAY(),tblTask[期限],""<>"")"
    ws.Range("I2").Formula = "=""表示: ""&SUBTOTAL(3,tblTask[ID])&""件"""

    lo.ListColumns("期限").DataBodyRange.NumberFormat = "yyyy-mm-dd"
    lo.ListColumns("登録日").DataBodyRange.NumberFormat = "yyyy-mm-dd"
    lo.ListColumns("完了日").DataBodyRange.NumberFormat = "yyyy-mm-dd"
    lo.ListColumns("タスク内容").DataBodyRange.WrapText = True
    lo.ListColumns("次アクション / メモ").DataBodyRange.WrapText = True

    ApplyListValidation lo.ListColumns("ステータス").DataBodyRange, "=INDIRECT(""tblStatus[ステータス]"")"
    ApplyListValidation lo.ListColumns("ボール").DataBodyRange, "=INDIRECT(""tblBall[ボール持ち]"")"
    ApplyListValidation lo.ListColumns("機能ID").DataBodyRange, "=INDIRECT(""tblFunc[機能ID]"")"
    ApplyListValidation lo.ListColumns("区分").DataBodyRange, "=INDIRECT(""tblTaskType[タスク区分]"")"
    ApplyListValidation lo.ListColumns("優先").DataBodyRange, "=INDIRECT(""tblPriority[優先度]"")"

    ApplyTaskConditionalFormatting ws

    SetColumnWidths ws, Array(9, 12, 11, 13, 13, 38, 12, 7, 32, 12, 12, 10)
    ws.Columns(12).Hidden = True
    ApplyFreezePanes ws, "A4"
End Sub

Private Sub ApplyTaskConditionalFormatting(ByVal ws As Worksheet)
    Dim rngRow  As Range
    Dim rngDue  As Range
    Dim rngBall As Range
    Dim fc      As FormatCondition

    Set rngRow = ws.Range("A4:K500")
    Set rngDue = ws.Range("G4:G500")
    Set rngBall = ws.Range("C4:C500")

    Set fc = rngRow.FormatConditions.Add(Type:=xlExpression, Formula1:="=$B4=""完了""")
    fc.Interior.Color = CLR_DONE_BG
    fc.Font.Color = CLR_DONE_FONT
    fc.Font.Strikethrough = True
    fc.StopIfTrue = True

    Set fc = rngDue.FormatConditions.Add(Type:=xlExpression, Formula1:="=AND($B4<>""完了"",$G4<>"""",$G4<TODAY())")
    fc.Interior.Color = CLR_KPI_OVER_BG
    fc.Font.Color = CLR_OVER_FONT
    fc.Font.Bold = True

    Set fc = rngDue.FormatConditions.Add(Type:=xlExpression, Formula1:="=AND($B4<>""完了"",$G4=TODAY())")
    fc.Interior.Color = CLR_TODAY_BG
    fc.Font.Color = CLR_OTHER_FONT
    fc.Font.Bold = True

    Set fc = rngBall.FormatConditions.Add(Type:=xlExpression, Formula1:="=AND($B4<>""完了"",$C4=""自分"")")
    fc.Interior.Color = CLR_ME_BG
    fc.Font.Color = CLR_ME_FONT
    fc.Font.Bold = True

    Set fc = rngBall.FormatConditions.Add(Type:=xlExpression, Formula1:="=AND($B4<>""完了"",$C4<>"""",$C4<>""自分"")")
    fc.Interior.Color = CLR_OTHER_BG
    fc.Font.Color = CLR_OTHER_FONT
    fc.Font.Bold = True
End Sub

' ==============================================================================
' Memo シート構築
' ==============================================================================
Private Sub BuildMemoSheet(ByVal ws As Worksheet)
    Dim headers As Variant
    Dim lo      As ListObject
    Dim i       As Long

    ws.Rows(1).RowHeight = 24
    ws.Range("A1").Value = "メモ検索"
    StyleLabelCell ws.Range("A1")
    StyleInputCell ws.Range("B1:C1")
    ws.Range("B1:C1").Merge
    StyleInputCell ws.Range("D1")
    ApplyListValidation ws.Range("D1"), "=INDIRECT(""tblMemoTag[メモタグ]"")"

    ws.Range("E1").Font.Color = RGB(75, 85, 99)

    AddFormButton ws, ws.Range("F1"), "btnMemoAdd", "+ メモ追加", "modWrkActions.AddNewMemo"
    AddFormButton ws, ws.Range("G1"), "btnMemoSearch", "検索実行", "modWrkActions.RunActiveSheetSearch"

    headers = Array("日時", "機能ID", "タグ", "タイトル", "内容", "整理済", "_SearchKey")
    For i = LBound(headers) To UBound(headers)
        ws.Cells(2, i + 1).Value = headers(i)
    Next i

    ws.Cells(3, 1).Value = Now
    ws.Cells(3, 2).Value = "COMMON"
    ws.Cells(3, 3).Value = "雑記"
    ws.Cells(3, 4).Value = "運用メモ：ショートカットキー"
    ws.Cells(3, 5).Value = "Ctrl+Shift+M: メモ追加 / Ctrl+Shift+T: タスク追加 / Ctrl+Shift+D: 完了トグル / Ctrl+Shift+F: 検索実行"
    ws.Cells(3, 6).Value = ""

    ' 先にテーブルを作成・命名してから構造化参照の数式を設定する
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A2:G3"), , xlYes)
    lo.Name = "tblMemo"
    lo.TableStyle = "TableStyleMedium14"

    lo.ListColumns("_SearchKey").DataBodyRange.Formula = "=[@機能ID]&"" ""&[@タグ]&"" ""&[@タイトル]&"" ""&[@内容]"
    ws.Range("E1").Formula = "=""表示: ""&SUBTOTAL(3,tblMemo[タイトル])&""件（時系列ログ）"""

    lo.ListColumns("日時").DataBodyRange.NumberFormat = "yyyy/mm/dd hh:mm"
    lo.ListColumns("タイトル").DataBodyRange.WrapText = True
    lo.ListColumns("内容").DataBodyRange.WrapText = True

    ApplyListValidation lo.ListColumns("機能ID").DataBodyRange, "=INDIRECT(""tblFunc[機能ID]"")"
    ApplyListValidation lo.ListColumns("タグ").DataBodyRange, "=INDIRECT(""tblMemoTag[メモタグ]"")"

    SetColumnWidths ws, Array(17, 13, 12, 28, 52, 9, 10)
    ws.Columns(7).Hidden = True
    ApplyFreezePanes ws, "A3"
End Sub

' ==============================================================================
' Scratch シート構築（方眼紙）
' ==============================================================================
Private Sub BuildScratchSheet(ByVal ws As Worksheet)
    ws.Cells.ColumnWidth = 2.5
    ws.Cells.RowHeight = 18
    ws.Range("B1").Value = "■ Scratch（方眼紙：セル直接入力＋スクショ・図形貼り付け用ホワイトボード）"
    ws.Range("B1").Font.Bold = True
    ws.Range("B1").Font.Color = CLR_ME_FONT

    AddFormButton ws, ws.Range("AA1:AF1"), "btnClearScratch", "シート初期化", "modWrkActions.ClearScratchSheet"
    ApplyFreezePanes ws, "A2"
End Sub

' ==============================================================================
' Glossary シート構築
' ==============================================================================
Private Sub BuildGlossarySheet(ByVal ws As Worksheet)
    Dim headers As Variant
    Dim lo      As ListObject
    Dim i       As Long

    ws.Rows(1).RowHeight = 24
    ws.Range("A1").Value = "用語検索"
    StyleLabelCell ws.Range("A1")
    StyleInputCell ws.Range("B1")
    StyleInputCell ws.Range("C1")
    ApplyListValidation ws.Range("C1"), "=INDIRECT(""tblGlossaryCat[用語区分]"")"
    ws.Range("D1").Font.Color = RGB(75, 85, 99)

    AddFormButton ws, ws.Range("E1"), "btnGlSearch", "検索実行", "modWrkActions.RunActiveSheetSearch"
    AddFormButton ws, ws.Range("F1"), "btnGlAdd", "+ 用語追加", "modWrkActions.AddNewGlossary"

    headers = Array("用語", "読み / 英語・技術名", "区分", "モジュール", "説明", "補足 / 参照元", "_SearchKey")
    For i = LBound(headers) To UBound(headers)
        ws.Cells(2, i + 1).Value = headers(i)
    Next i

    ws.Cells(3, 1).Value = "BKPF"
    ws.Cells(3, 2).Value = "Accounting Document Header"
    ws.Cells(3, 3).Value = "テーブル"
    ws.Cells(3, 4).Value = "FI"
    ws.Cells(3, 5).Value = "会計伝票ヘッダテーブル。会社コード(BUKRS)・伝票番号(BELNR)・会計年度(GJAHR)が主キー。"
    ws.Cells(3, 6).Value = "SAP標準"

    ' 先にテーブルを作成・命名してから構造化参照の数式を設定する
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A2:G3"), , xlYes)
    lo.Name = "tblGlossary"
    lo.TableStyle = "TableStyleMedium14"

    lo.ListColumns("_SearchKey").DataBodyRange.Formula = "=[@用語]&"" ""&[@[読み / 英語・技術名]]&"" ""&[@区分]&"" ""&[@モジュール]&"" ""&[@説明]&"" ""&[@[補足 / 参照元]]"
    ws.Range("D1").Formula = "=""一致: ""&SUBTOTAL(3,tblGlossary[用語])&""件"""

    lo.ListColumns("説明").DataBodyRange.WrapText = True

    ApplyListValidation lo.ListColumns("区分").DataBodyRange, "=INDIRECT(""tblGlossaryCat[用語区分]"")"
    ApplyListValidation lo.ListColumns("モジュール").DataBodyRange, "=INDIRECT(""tblModule[モジュール]"")"

    SetColumnWidths ws, Array(16, 26, 12, 11, 48, 20, 10)
    ws.Columns(7).Hidden = True
    ApplyFreezePanes ws, "A3"
End Sub

' ==============================================================================
' _Archive シート構築
' ==============================================================================
Private Sub BuildArchiveSheet(ByVal ws As Worksheet)
    Dim headers As Variant
    Dim i       As Long

    headers = Array("退避日", "ID", "ステータス", "ボール", "機能ID", "区分", "タスク内容", "期限", "優先", "次アクション / メモ", "登録日", "完了日")
    For i = LBound(headers) To UBound(headers)
        ws.Cells(1, i + 1).Value = headers(i)
    Next i
    ws.Rows(1).Font.Bold = True
    ws.Rows(1).Interior.Color = CLR_HEADER_BG
    SetColumnWidths ws, Array(12, 9, 11, 10, 13, 13, 38, 12, 7, 32, 12, 12)
    ApplyFreezePanes ws, "A2"
End Sub

' ==============================================================================
' ThisWorkbook / 各シートへの軽量イベントコード注入（Worksheet_Change不使用）
' ==============================================================================
Private Sub InjectWorkbookAndSheetEvents(ByVal wb As Workbook)
    Dim codeWb       As String
    Dim codeTask     As String
    Dim codeMemo     As String
    Dim codeGlossary As String
    Dim codeFunc     As String

    codeWb = "Option Explicit" & vbCrLf & vbCrLf & _
             "Private Sub Workbook_Open()" & vbCrLf & _
             "    modWrkActions.RegisterShortcuts" & vbCrLf & _
             "End Sub" & vbCrLf & vbCrLf & _
             "Private Sub Workbook_BeforeClose(Cancel As Boolean)" & vbCrLf & _
             "    modWrkActions.UnregisterShortcuts" & vbCrLf & _
             "End Sub"

    codeTask = "Option Explicit" & vbCrLf & vbCrLf & _
               "Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)" & vbCrLf & _
               "    modWrkCore.HandleTaskDoubleClick Me, Target, Cancel" & vbCrLf & _
               "End Sub"

    codeMemo = "Option Explicit" & vbCrLf & vbCrLf & _
               "Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)" & vbCrLf & _
               "    modWrkCore.HandleMemoDoubleClick Me, Target, Cancel" & vbCrLf & _
               "End Sub"

    codeGlossary = "Option Explicit" & vbCrLf & vbCrLf & _
                   "Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)" & vbCrLf & _
                   "    modWrkCore.HandleSimpleSearchDoubleClick Me, Target, Cancel" & vbCrLf & _
                   "End Sub"

    codeFunc = "Option Explicit" & vbCrLf & vbCrLf & _
               "Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)" & vbCrLf & _
               "    modWrkCore.HandleFuncDoubleClick Me, Target, Cancel" & vbCrLf & _
               "End Sub"

    ReplaceCodeModule wb.VBProject.VBComponents(wb.CodeName).CodeModule, codeWb
    ReplaceCodeModule wb.VBProject.VBComponents(wb.Worksheets("Task").CodeName).CodeModule, codeTask
    ReplaceCodeModule wb.VBProject.VBComponents(wb.Worksheets("Memo").CodeName).CodeModule, codeMemo
    ReplaceCodeModule wb.VBProject.VBComponents(wb.Worksheets("Glossary").CodeName).CodeModule, codeGlossary
    ReplaceCodeModule wb.VBProject.VBComponents(wb.Worksheets("Func").CodeName).CodeModule, codeFunc
End Sub

Private Sub ReplaceCodeModule(ByVal cm As Object, ByVal codeText As String)
    If cm.CountOfLines > 0 Then
        cm.DeleteLines 1, cm.CountOfLines
    End If
    cm.AddFromString codeText
End Sub

' ==============================================================================
' 書式・UI・ファイルシステム共通ヘルパー
' ==============================================================================
Private Sub StyleLabelCell(ByVal rng As Range)
    rng.Interior.Color = CLR_HEADER_BG
    rng.Font.Bold = True
    rng.HorizontalAlignment = xlCenter
    rng.VerticalAlignment = xlCenter
    rng.Borders.LineStyle = xlContinuous
    rng.Borders.Color = RGB(198, 198, 198)
End Sub

Private Sub StyleInputCell(ByVal rng As Range)
    rng.Interior.Color = CLR_INPUT_YELLOW
    rng.VerticalAlignment = xlCenter
    rng.Borders.LineStyle = xlContinuous
    rng.Borders.Color = RGB(180, 180, 180)
End Sub

Private Sub StyleKpiCell(ByVal rng As Range, ByVal bgColor As Long, ByVal fontColor As Long)
    rng.Interior.Color = bgColor
    rng.Font.Color = fontColor
    rng.Font.Bold = True
    rng.HorizontalAlignment = xlCenter
    rng.VerticalAlignment = xlCenter
    rng.Borders.LineStyle = xlContinuous
    rng.Borders.Color = RGB(198, 198, 198)
End Sub

Private Sub ApplyListValidation(ByVal rng As Range, ByVal formulaStr As String)
    With rng.Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:=formulaStr
        .IgnoreBlank = True
        .InCellDropdown = True
    End With
End Sub

Private Sub AddFormButton( _
    ByVal ws As Worksheet, _
    ByVal anchorRng As Range, _
    ByVal btnName As String, _
    ByVal captionText As String, _
    ByVal macroName As String)

    Dim btn As Button

    Set btn = ws.Buttons.Add(anchorRng.Left + 2, anchorRng.Top + 2, anchorRng.Width - 4, anchorRng.Height - 4)
    btn.Name = btnName
    btn.Caption = captionText
    btn.OnAction = macroName
    btn.Font.Name = DEFAULT_FONT
    btn.Font.Size = 9
End Sub

Private Sub SetColumnWidths(ByVal ws As Worksheet, ByVal widths As Variant)
    Dim i As Long

    For i = LBound(widths) To UBound(widths)
        ws.Columns(i + 1).ColumnWidth = widths(i)
    Next i
End Sub

Private Sub ApplyFreezePanes(ByVal ws As Worksheet, ByVal cellAddr As String)
    ws.Activate
    ws.Range(cellAddr).Select
    ActiveWindow.FreezePanes = True
End Sub

Private Function GetParentFolder(ByVal filePath As String) As String
    Dim pos As Long

    pos = InStrRev(filePath, "\")
    If pos > 0 Then GetParentFolder = Left$(filePath, pos - 1)
End Function

Private Sub EnsureFolderPath(ByVal folderPath As String)
    Dim parts() As String
    Dim curPath As String
    Dim i       As Long

    If folderPath = "" Then Exit Sub
    If Dir(folderPath, vbDirectory) <> "" Then Exit Sub

    parts = Split(folderPath, "\")
    curPath = parts(0)
    For i = 1 To UBound(parts)
        If parts(i) <> "" Then
            curPath = curPath & "\" & parts(i)
            If Dir(curPath, vbDirectory) = "" Then
                MkDir curPath
            End If
        End If
    Next i
End Sub
