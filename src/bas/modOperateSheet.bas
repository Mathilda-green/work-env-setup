Attribute VB_Name = "modOperateSheet"
Option Explicit
' --- クリップボード用 Win32 API (Unicode対応・32/64bit両対応) ---
#If VBA7 Then
    Private Declare PtrSafe Function OpenClipboard Lib "user32" (ByVal hwnd As LongPtr) As Long
    Private Declare PtrSafe Function EmptyClipboard Lib "user32" () As Long
    Private Declare PtrSafe Function SetClipboardData Lib "user32" (ByVal wFormat As Long, ByVal hMem As LongPtr) As LongPtr
    Private Declare PtrSafe Function CloseClipboard Lib "user32" () As Long
    Private Declare PtrSafe Function GlobalAlloc Lib "kernel32" (ByVal wFlags As Long, ByVal dwBytes As LongPtr) As LongPtr
    Private Declare PtrSafe Function GlobalLock Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
    Private Declare PtrSafe Function GlobalUnlock Lib "kernel32" (ByVal hMem As LongPtr) As Long
    Private Declare PtrSafe Function lstrcpyW Lib "kernel32" (ByVal lpString1 As LongPtr, ByVal lpString2 As LongPtr) As LongPtr
#Else
    Private Declare Function OpenClipboard Lib "user32" (ByVal hwnd As Long) As Long
    Private Declare Function EmptyClipboard Lib "user32" () As Long
    Private Declare Function SetClipboardData Lib "user32" (ByVal wFormat As Long, ByVal hMem As Long) As Long
    Private Declare Function CloseClipboard Lib "user32" () As Long
    Private Declare Function GlobalAlloc Lib "kernel32" (ByVal wFlags As Long, ByVal dwBytes As Long) As Long
    Private Declare Function GlobalLock Lib "kernel32" (ByVal hMem As Long) As Long
    Private Declare Function GlobalUnlock Lib "kernel32" (ByVal hMem As Long) As Long
    Private Declare Function lstrcpyW Lib "kernel32" (ByVal lpString1 As Long, ByVal lpString2 As Long) As Long
#End If

Private Const GMEM_MOVEABLE     As Long = &H2
Private Const CF_UNICODETEXT    As Long = 13

'*****************************************************************************************
' シートメニュー
'*****************************************************************************************

'*--- シートバックアップ
' バックアップとしてタイムスタンプを付与したシートをコピーする
Public Sub subSheetCopyBackup()
    Dim wsSrc               As Worksheet
    Dim wsNew               As Worksheet
    Dim baseName            As String
    Dim suffix              As String
    Dim newName             As String
    On Error GoTo lblError
    
    '初期処理
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    
    'ブック構造保護中はシートの挿入/コピーが不可
    If ActiveWorkbook.ProtectStructure Then
        MsgBox "ブックの構造が保護されています。" & vbLf & "保護を解除してから実行してください。", vbExclamation, "シート複製"
        GoTo lblEnd
    End If
    
    'ワークシート以外、対象外
    If Not TypeOf ActiveWorkbook.ActiveSheet Is Worksheet Then
        MsgBox "ワークシート以外(グラフシート等)は対象外です。", vbExclamation, "シート複製"
        GoTo lblEnd
    End If
    
    Set wsSrc = ActiveWorkbook.ActiveSheet
    baseName = wsSrc.Name                           '対象のシート名
    suffix = "_bk" & Format(Date, "yyyymmdd")       'タイムスタンプ 例)"XXXXX_bk20260331"
        
    'シートコピー（右に挿入）
    wsSrc.Copy After:=wsSrc
    Set wsNew = ActiveSheet
    
    'コピーしたシート名にタイムスタンプ付与（重複する場合は連番も付与）
    wsNew.Name = EditUniqueName(ActiveWorkbook, baseName, suffix)   '例: 「XXXXX_bk20260331 (2)」
    
    'シート見出しの色をグレーに変更
    wsNew.Tab.Color = RGB(217, 217, 217)
    
    '元シートをアクティブ
    wsSrc.Activate
    
    GoTo lblEnd
    
lblError:
    MsgBox "シートバックアップ中にエラーが起きました。", vbExclamation, "シート複製"

lblEnd:
    Set wsSrc = Nothing
    Set wsSrc = Nothing
    Application.ScreenUpdating = True
    Application.EnableEvents = True
End Sub

'=========================================================================================
' 1. シート名の一括置換 (空欄OKで接頭辞付与 / 文字列指定で一括置換)
'=========================================================================================
Public Sub subSheetRenameBatch()
    Dim findText As String
    Dim replaceText As String
    Dim sheetsCol As Collection
    Dim sh As Object
    Dim newName As String
    Dim failList As String

    findText = InputBox("置換対象の文字列を入力してください。" & vbCrLf & _
                        "※空欄のままOKすると「接頭辞付与」モードになります。", "シート名一括置換")
    If StrPtr(findText) = 0 Then Exit Sub

    If findText = "" Then
        replaceText = InputBox("先頭に付与する接頭辞を入力してください。", "接頭辞付与")
        If StrPtr(replaceText) = 0 Or replaceText = "" Then Exit Sub
    Else
        replaceText = InputBox("置換後の文字列を入力してください。（空欄で削除）", "シート名一括置換")
        If StrPtr(replaceText) = 0 Then Exit Sub
    End If

    Set sheetsCol = GetSelectedSheetsSnapshot()
    For Each sh In sheetsCol
        If findText = "" Then
            newName = replaceText & sh.Name
        Else
            newName = Replace(sh.Name, findText, replaceText)
        End If

        If newName <> sh.Name Then
            On Error Resume Next
            sh.Name = newName
            If Err.Number <> 0 Then
                failList = failList & vbCrLf & "・" & sh.Name & " -> " & newName & " (" & Err.Description & ")"
                Err.Clear
            End If
            On Error GoTo 0
        End If
    Next sh

    If failList <> "" Then
        MsgBox "一部のシート名を変更できませんでした（文字数超過・禁止文字・重複など）:" & failList, vbExclamation
    End If
End Sub

'=========================================================================================
' 2. 非表示シートの一括再表示 (VeryHidden含む)
'=========================================================================================
Public Sub subSheetUnhideAll()
    Dim sh As Object
    Dim cnt As Long

    For Each sh In ActiveWorkbook.Sheets
        If sh.Visible <> xlSheetVisible Then
            sh.Visible = xlSheetVisible
            cnt = cnt + 1
        End If
    Next sh

    MsgBox cnt & " 件の非表示シートを再表示しました。", vbInformation
End Sub

'=========================================================================================
' 3. 選択シートを VeryHidden に変更
'=========================================================================================
Public Sub subSheetSetVeryHidden()
    Dim sh As Object
    Dim sheetsCol As Collection
    Dim visibleCount As Long
    Dim targetVisibleCount As Long

    For Each sh In ActiveWorkbook.Sheets
        If sh.Visible = xlSheetVisible Then visibleCount = visibleCount + 1
    Next sh

    Set sheetsCol = GetSelectedSheetsSnapshot()
    For Each sh In sheetsCol
        If sh.Visible = xlSheetVisible Then targetVisibleCount = targetVisibleCount + 1
    Next sh

    If visibleCount <= targetVisibleCount Then
        MsgBox "少なくとも1枚は表示状態のシートを残す必要があります。", vbExclamation
        Exit Sub
    End If

    For Each sh In sheetsCol
        sh.Visible = xlSheetVeryHidden
    Next sh
End Sub

'=========================================================================================
' 4. 選択シート以外を一括非表示
'=========================================================================================
Public Sub subSheetHideOthers()
    Dim dictSelected As Object
    Dim sh As Object

    Set dictSelected = CreateObject("Scripting.Dictionary")
    dictSelected.CompareMode = vbTextCompare

    For Each sh In ActiveWindow.SelectedSheets
        dictSelected(sh.Name) = True
    Next sh

    For Each sh In ActiveWorkbook.Sheets
        If Not dictSelected.exists(sh.Name) Then
            If sh.Visible = xlSheetVisible Then
                sh.Visible = xlSheetHidden
            End If
        End If
    Next sh
End Sub

'=========================================================================================
' 5. 選択シートのタブ色クリア
'=========================================================================================
Public Sub subSheetClearTabColor()
    Dim sh As Object
    For Each sh In ActiveWindow.SelectedSheets
        sh.Tab.ColorIndex = xlColorIndexNone
    Next sh
End Sub

'=========================================================================================
' 6. シート名のクリップボードコピー (複数選択時は改行区切り)
'=========================================================================================
Public Sub subSheetCopyName()
    Dim names() As String
    Dim sh As Object
    Dim i As Long

    ReDim names(0 To ActiveWindow.SelectedSheets.count - 1)
    i = 0
    For Each sh In ActiveWindow.SelectedSheets
        names(i) = sh.Name
        i = i + 1
    Next sh

    Call SetClipboardText(Join(names, vbCrLf))
End Sub

'=========================================================================================
' 7. シート内数式の値貼り付け化 (確定版シートを作成)
'=========================================================================================
Public Sub subSheetCopyAsValues()
    Dim srcWs As Worksheet
    Dim dstWs As Worksheet
    Dim prevUpdating As Boolean

    If TypeName(ActiveSheet) <> "Worksheet" Then
        MsgBox "ワークシートを選択してから実行してください。", vbExclamation
        Exit Sub
    End If

    prevUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    On Error GoTo ErrHandler

    Set srcWs = ActiveSheet
    srcWs.Copy After:=srcWs
    Set dstWs = ActiveSheet
    dstWs.Name = MakeUniqueSheetName(ActiveWorkbook, srcWs.Name & "_値")

    dstWs.Cells.Copy
    dstWs.Cells.PasteSpecial Paste:=xlPasteValues
    Application.CutCopyMode = False
    dstWs.Range("A1").Select

Finally:
    Application.ScreenUpdating = prevUpdating
    Exit Sub

ErrHandler:
    Application.CutCopyMode = False
    MsgBox "値貼り付けシートの作成中にエラーが発生しました: " & Err.Description, vbExclamation
    Resume Finally
End Sub

'=========================================================================================
' 8. 選択2シートの差分比較 (差分箇所を色付けしたシートを作成)
'=========================================================================================
Public Sub subSheetDiffSelected()
    Dim ws1 As Worksheet
    Dim ws2 As Worksheet
    Dim wsDiff As Worksheet
    Dim maxRow As Long
    Dim maxCol As Long
    Dim arr1 As Variant
    Dim arr2 As Variant
    Dim r As Long
    Dim c As Long
    Dim diffCount As Long
    Dim prevUpdating As Boolean

    If ActiveWindow.SelectedSheets.count <> 2 Then
        MsgBox "比較する2つのシートを選択してから実行してください。", vbExclamation
        Exit Sub
    End If
    If TypeName(ActiveWindow.SelectedSheets(1)) <> "Worksheet" Or _
       TypeName(ActiveWindow.SelectedSheets(2)) <> "Worksheet" Then
        MsgBox "ワークシートを2つ選択してください。", vbExclamation
        Exit Sub
    End If

    Set ws1 = ActiveWindow.SelectedSheets(1)
    Set ws2 = ActiveWindow.SelectedSheets(2)

    prevUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    On Error GoTo ErrHandler

    ' 比較先(2枚目)を複製して差分ハイライト用シートを作成
    ws2.Copy After:=ws2
    Set wsDiff = ActiveSheet
    wsDiff.Select Replace:=True
    wsDiff.Name = MakeUniqueSheetName(ActiveWorkbook, "Diff_" & ws2.Name)

    maxRow = WorksheetFunction.Max(GetLastUsedRow(ws1), GetLastUsedRow(ws2))
    maxCol = WorksheetFunction.Max(GetLastUsedCol(ws1), GetLastUsedCol(ws2))

    If maxRow = 1 And maxCol = 1 Then
        If CellValueToText(ws1.Cells(1, 1).Value) <> CellValueToText(ws2.Cells(1, 1).Value) Then
            wsDiff.Cells(1, 1).Interior.Color = RGB(255, 235, 156)
            diffCount = 1
        End If
    Else
        arr1 = ws1.Range(ws1.Cells(1, 1), ws1.Cells(maxRow, maxCol)).Value
        arr2 = ws2.Range(ws2.Cells(1, 1), ws2.Cells(maxRow, maxCol)).Value

        For r = 1 To maxRow
            For c = 1 To maxCol
                If CellValueToText(arr1(r, c)) <> CellValueToText(arr2(r, c)) Then
                    wsDiff.Cells(r, c).Interior.Color = RGB(255, 235, 156)
                    diffCount = diffCount + 1
                End If
            Next c
        Next r
    End If

    Application.ScreenUpdating = prevUpdating
    MsgBox "差分比較が完了しました。" & vbCrLf & _
           "比較元: " & ws1.Name & vbCrLf & _
           "比較先: " & ws2.Name & vbCrLf & _
           "差分セル数: " & diffCount & " 件", vbInformation
    Exit Sub

ErrHandler:
    Application.ScreenUpdating = prevUpdating
    MsgBox "差分比較中にエラーが発生しました: " & Err.Description, vbExclamation
End Sub

'=========================================================================================
' 9. 選択シートのみ新規ブックへ切り出して即保存
'=========================================================================================
Public Sub subSheetExportToNewBook()
    Dim srcWb As Workbook
    Dim newWb As Workbook
    Dim selCount As Long
    Dim firstSheetName As String
    Dim saveDir As String
    Dim baseName As String
    Dim savePath As String

    Set srcWb = ActiveWorkbook
    selCount = ActiveWindow.SelectedSheets.count
    firstSheetName = ActiveWindow.SelectedSheets(1).Name

    saveDir = GetDefaultSaveFolder(srcWb)
    If selCount = 1 Then
        baseName = SanitizeFileName(firstSheetName) & "_" & Format$(Now, "yyyymmdd")
    Else
        baseName = SanitizeFileName(firstSheetName) & "_他" & (selCount - 1) & "枚_" & Format$(Now, "yyyymmdd")
    End If
    savePath = MakeUniqueFilePath(saveDir, baseName, "xlsx")

    Application.ScreenUpdating = False
    On Error GoTo ErrHandler

    ActiveWindow.SelectedSheets.Copy
    Set newWb = ActiveWorkbook
    newWb.SaveAs fileName:=savePath, FileFormat:=xlOpenXMLWorkbook

    Application.ScreenUpdating = True
    MsgBox "新規ブックとして保存しました:" & vbCrLf & savePath, vbInformation
    Exit Sub

ErrHandler:
    Application.ScreenUpdating = True
    MsgBox "切り出し保存中にエラーが発生しました: " & Err.Description, vbExclamation
End Sub

'=========================================================================================
' 10. CSV / TSV エクスポート (UTF-8 / UTF-8(BOMあり) / SJIS)
'=========================================================================================
Public Sub subExportCsvUtf8()
    Call subExportDelimited(",", "csv", "UTF8")
End Sub

Public Sub subExportCsvUtf8Bom()
    Call subExportDelimited(",", "csv", "UTF8_BOM")
End Sub

Public Sub subExportCsvSjis()
    Call subExportDelimited(",", "csv", "SJIS")
End Sub

Public Sub subExportTsvUtf8()
    Call subExportDelimited(vbTab, "tsv", "UTF8")
End Sub

Public Sub subExportTsvUtf8Bom()
    Call subExportDelimited(vbTab, "tsv", "UTF8_BOM")
End Sub

Public Sub subExportTsvSjis()
    Call subExportDelimited(vbTab, "tsv", "SJIS")
End Sub

Private Sub subExportDelimited(ByVal delimiter As String, ByVal ext As String, ByVal encodingMode As String)
    Dim ws As Worksheet
    Dim rng As Range
    Dim arr As Variant
    Dim rowsText() As String
    Dim colsText() As String
    Dim r As Long
    Dim c As Long
    Dim rowCount As Long
    Dim colCount As Long
    Dim outputText As String
    Dim saveDir As String
    Dim savePath As String

    If TypeName(ActiveSheet) <> "Worksheet" Then
        MsgBox "ワークシートを選択してから実行してください。", vbExclamation
        Exit Sub
    End If

    Set ws = ActiveSheet
    Set rng = ws.UsedRange
    If rng.Cells.count = 1 And IsEmpty(rng.Value) Then
        MsgBox "出力対象のデータがありません。", vbExclamation
        Exit Sub
    End If

    If rng.Cells.count = 1 Then
        outputText = EscapeDelimitedField(CellValueToText(rng.Value), delimiter)
    Else
        arr = rng.Value
        rowCount = UBound(arr, 1)
        colCount = UBound(arr, 2)
        ReDim rowsText(1 To rowCount)
        ReDim colsText(1 To colCount)

        For r = 1 To rowCount
            For c = 1 To colCount
                colsText(c) = EscapeDelimitedField(CellValueToText(arr(r, c)), delimiter)
            Next c
            rowsText(r) = Join(colsText, delimiter)
        Next r
        outputText = Join(rowsText, vbCrLf)
    End If

    saveDir = GetDefaultSaveFolder(ActiveWorkbook)
    savePath = MakeUniqueFilePath(saveDir, SanitizeFileName(ws.Name) & "_" & Format$(Now, "yyyymmdd"), ext)

    On Error GoTo ErrHandler
    Call WriteTextFile(savePath, outputText, encodingMode)
    MsgBox UCase$(ext) & " (" & encodingMode & ") を出力しました:" & vbCrLf & savePath, vbInformation
    Exit Sub

ErrHandler:
    MsgBox "ファイル出力中にエラーが発生しました: " & Err.Description, vbExclamation
End Sub

'=========================================================================================
' 共通ヘルパー関数
'=========================================================================================
Private Function GetSelectedSheetsSnapshot() As Collection
    Dim col As New Collection
    Dim sh As Object
    For Each sh In ActiveWindow.SelectedSheets
        col.Add sh
    Next sh
    Set GetSelectedSheetsSnapshot = col
End Function

Private Function GetDefaultSaveFolder(ByVal wb As Workbook) As String
    If wb.Path <> "" Then
        GetDefaultSaveFolder = wb.Path
    Else
        GetDefaultSaveFolder = CreateObject("WScript.Shell").SpecialFolders("Desktop")
    End If
End Function

Private Function MakeUniqueFilePath(ByVal folderPath As String, ByVal baseName As String, ByVal ext As String) As String
    Dim candidate As String
    Dim idx As Long

    If Right$(folderPath, 1) <> "\" Then folderPath = folderPath & "\"
    candidate = folderPath & baseName & "." & ext
    idx = 2
    Do While Dir(candidate) <> ""
        candidate = folderPath & baseName & "_" & idx & "." & ext
        idx = idx + 1
    Loop
    MakeUniqueFilePath = candidate
End Function

Private Function MakeUniqueSheetName(ByVal wb As Workbook, ByVal rawName As String) As String
    Dim cleanName As String
    Dim candidate As String
    Dim suffix As String
    Dim idx As Long

    cleanName = rawName
    cleanName = Replace(cleanName, "\", "_")
    cleanName = Replace(cleanName, "/", "_")
    cleanName = Replace(cleanName, "?", "_")
    cleanName = Replace(cleanName, "*", "_")
    cleanName = Replace(cleanName, "[", "_")
    cleanName = Replace(cleanName, "]", "_")
    cleanName = Replace(cleanName, ":", "_")

    candidate = Left$(cleanName, 31)
    idx = 2
    Do While SheetExists(wb, candidate)
        suffix = "_" & idx
        candidate = Left$(cleanName, 31 - Len(suffix)) & suffix
        idx = idx + 1
    Loop
    MakeUniqueSheetName = candidate
End Function

Private Function SheetExists(ByVal wb As Workbook, ByVal sheetName As String) As Boolean
    Dim sh As Object
    On Error Resume Next
    Set sh = wb.Sheets(sheetName)
    SheetExists = (Not sh Is Nothing)
    On Error GoTo 0
End Function

Private Function SanitizeFileName(ByVal text As String) As String
    Dim ngChars As Variant
    Dim ch As Variant
    Dim res As String

    res = text
    ngChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    For Each ch In ngChars
        res = Replace(res, CStr(ch), "_")
    Next ch
    SanitizeFileName = res
End Function

Private Function GetLastUsedRow(ByVal ws As Worksheet) As Long
    With ws.UsedRange
        GetLastUsedRow = .Row + .Rows.count - 1
    End With
End Function

Private Function GetLastUsedCol(ByVal ws As Worksheet) As Long
    With ws.UsedRange
        GetLastUsedCol = .Column + .Columns.count - 1
    End With
End Function

Private Function CellValueToText(ByVal val As Variant) As String
    If IsError(val) Then
        CellValueToText = CStr(val)
    ElseIf IsEmpty(val) Then
        CellValueToText = ""
    Else
        CellValueToText = CStr(val)
    End If
End Function

Private Function EscapeDelimitedField(ByVal text As String, ByVal delimiter As String) As String
    If InStr(text, delimiter) > 0 Or InStr(text, """") > 0 Or _
       InStr(text, vbCr) > 0 Or InStr(text, vbLf) > 0 Then
        EscapeDelimitedField = """" & Replace(text, """", """""") & """"
    Else
        EscapeDelimitedField = text
    End If
End Function

Private Sub WriteTextFile(ByVal filePath As String, ByVal content As String, ByVal encodingMode As String)
    Dim stmText As Object
    Dim stmBin As Object

    Set stmText = CreateObject("ADODB.Stream")
    stmText.Type = 2 ' adTypeText

    Select Case encodingMode
        Case "UTF8_BOM"
            stmText.Charset = "UTF-8"
            stmText.Open
            stmText.WriteText content
            stmText.SaveToFile filePath, 2 ' adSaveCreateOverWrite
            stmText.Close

        Case "UTF8"
            stmText.Charset = "UTF-8"
            stmText.Open
            stmText.WriteText content
            stmText.Position = 0
            stmText.Type = 1 ' adTypeBinary
            stmText.Position = 3 ' UTF-8 BOM(3byte)をスキップ
            Set stmBin = CreateObject("ADODB.Stream")
            stmBin.Type = 1
            stmBin.Open
            stmText.CopyTo stmBin
            stmBin.SaveToFile filePath, 2
            stmBin.Close
            stmText.Close

        Case "SJIS"
            stmText.Charset = "Shift_JIS"
            stmText.Open
            stmText.WriteText content
            stmText.SaveToFile filePath, 2
            stmText.Close
    End Select
End Sub

Private Sub SetClipboardText(ByVal text As String)
#If VBA7 Then
    Dim hMem As LongPtr
    Dim lpMem As LongPtr
#Else
    Dim hMem As Long
    Dim lpMem As Long
#End If

    If OpenClipboard(0) = 0 Then Exit Sub
    EmptyClipboard
    hMem = GlobalAlloc(GMEM_MOVEABLE, (Len(text) + 1) * 2)
    If hMem <> 0 Then
        lpMem = GlobalLock(hMem)
        If lpMem <> 0 Then
            lstrcpyW lpMem, StrPtr(text)
            GlobalUnlock hMem
            SetClipboardData CF_UNICODETEXT, hMem
        End If
    End If
    CloseClipboard
End Sub
