Attribute VB_Name = "modCfgExportedUI"
Option Explicit
'**********************************************************
'exportedUIファイル作成
'管理シート作成(個人ファイルからシートコピー)
'管理シート作成(初期値設定)
'Moduleを作成し、コード挿入
'
'**********************************************************

'exportedUIファイル作成（UTF-8 BOMなし出力版）
Public Sub subCreateExportedUI()
    Dim clsFixVal       As New clsFixedValue
    Dim strShtName      As String
    Dim strToPath       As String
    Dim strFilePrefix   As String
    Dim ws              As Worksheet
    Dim strFileName     As String
    Dim Lines           As Collection
    Dim arrLines()      As String
    Dim strContent      As String
    Dim i               As Long
    Dim cntRows         As Long

    Application.DisplayAlerts = False
    Application.ScreenUpdating = False
    
    '*--- 固定値取得
    strShtName = clsFixVal.GetFixVal("Config", "Sheet", "exportedUI")
    strToPath = clsFixVal.GetFixVal("exportedUI", "ToPath")
    strFilePrefix = clsFixVal.GetFixVal("exportedUI", "Name")
    
    '*--- 変数セット
    '設定シート
    Set ws = ThisWorkbook.Worksheets(strShtName)
    '対象行数
    cntRows = ws.Cells(2, 1).End(xlDown).Row
    'ファイル名
    strFileName = strToPath & strFilePrefix & Format(Now, "yyyymmdd") & ".exportedUI"

    '*--- 編集
    '出力行を収集
    Set Lines = New Collection
    Lines.Add "<mso:cmd app=""Excel"" dt=""1"" /><mso:customUI xmlns:x2=""PDFMaker.OfficeAddin"" xmlns:x1=""http://schemas.microsoft.com/office/2009/07/customui/macro"" xmlns:msox=""http://schemas.microsoft.com/office/2006/01/customui/special"" xmlns:mso=""http://schemas.microsoft.com/office/2009/07/customui"">"
    Lines.Add "<mso:ribbon><mso:qat><mso:sharedControls><mso:separator idQ=""msox:sep1"" visible=""true""/>"
    '塗りつぶし/文字色/フォント/フォントサイズ/フォントサイズ大小
    Lines.Add "<mso:control idQ=""mso:CellFillColorPicker"" visible=""true""/><mso:control idQ=""mso:FontColorPicker"" visible=""true""/><mso:control idQ=""mso:Font"" visible=""true""/><mso:control idQ=""mso:FontSize"" visible=""true""/><mso:control idQ=""mso:FontSizeIncrease"" visible=""true""/><mso:control idQ=""mso:FontSizeDecrease"" visible=""true""/>"
    '条件付き書式/入力規則
    Lines.Add "<mso:control idQ=""mso:ConditionalFormattingMenu"" visible=""true""/><mso:control idQ=""mso:DataValidationMenu"" visible=""true""/><mso:separator idQ=""msox:sep2"" visible=""true""/>"
    '図形挿入/配置/選択ウィンドウ表示/オブジェクト選択
    Lines.Add "<mso:control idQ=""mso:ShapesInsertGallery"" visible=""true""/><mso:control idQ=""mso:ObjectAlignMenu"" visible=""true""/><mso:control idQ=""mso:SelectionPane"" visible=""true""/><mso:control idQ=""mso:ObjectsSelect"" visible=""true""/><mso:separator idQ=""msox:sep3"" visible=""true""/>"
    '重複削除/フィルター解除/ウィンドウ枠の固定/Tool
    Lines.Add "<mso:control idQ=""mso:RemoveDuplicates"" visible=""true""/><mso:control idQ=""mso:SortClear"" visible=""true""/><mso:control idQ=""mso:ViewFreezePanesGallery"" visible=""true""/><mso:separator idQ=""msox:sep4"" visible=""true""/>"
    'クイックアクセスツールバー
    For i = 3 To cntRows
        If ws.Cells(i, 1).Value = "qat" Then
            Lines.Add EditConfigVal(ws.Range("A" & i & ":L" & i + 1))
        End If
    Next i
    Lines.Add "</mso:sharedControls></mso:qat><mso:tabs><mso:tab idQ=""mso:TabAutomate"" visible=""false""/><mso:tab idQ=""mso:HelpTab"" visible=""false""/><mso:tab idQ=""x1:ACROBAT_RIBBON"" visible=""false""/><mso:tab id=""tabTool"" label=""Tool"" insertBeforeQ=""mso:TabAddIns"">"
    'タブ
    For i = 3 To cntRows
        If ws.Cells(i, 1).Value = "tab" Then
            Lines.Add EditConfigVal(ws.Range("A" & i & ":L" & i + 1))
        End If
    Next i
    Lines.Add "</mso:tab><mso:tab idQ=""x2:ACROBAT_RIBBON"" visible=""false""/></mso:tabs></mso:ribbon></mso:customUI>"

    '全行を改行コードで結合
    ReDim arrLines(1 To Lines.count)
    For i = 1 To Lines.count
        arrLines(i) = Lines(i)
    Next i
    strContent = Join(arrLines, vbCrLf) & vbCrLf

    '*--- UTF-8 (BOMなし) で保存
    Call WriteTextUTF8NoBOM(strFileName, strContent)

    '*--- 終了処理
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True

End Sub

'----------------------------------------------------------
' Configファイルの値をexportedUIファイル用に編集
'----------------------------------------------------------
Public Function EditConfigVal(ByVal rng As Range) As String
    Dim arr             As Variant
    Dim result          As String
    Dim str             As String
    Dim personalPath    As String
    Dim i               As Long

    ' 引数チェック
    If rng.Rows.count <> 2 Or rng.Columns.count <> 12 Then
        Err.Raise 5, , "引数にはA～L列の2行分を指定してください。"
    End If

    If rng.Column <> 1 Then
        Err.Raise 5, , "範囲はA列から指定してください。"
    End If

    ' Rangeを配列に格納
    arr = rng.Value2

    ' PERSONAL.XLSBのフルパスを取得
    personalPath = Workbooks("PERSONAL.XLSB").FullName

    ' 開始タグ
    If arr(1, 5) = "" Then
        result = "<mso:group"
    Else
        result = "<mso:button"
    End If

    ' B～L列の値から属性文字列を生成
    For i = 2 To 12
        If arr(1, i) <> "" Then
            If i = 5 Then
                str = Cells(2, i) & "=""" & personalPath & "!" & arr(1, i) & """"
            Else
                str = Cells(2, i) & "=""" & arr(1, i) & """"
            End If
            result = result & " " & str
        End If
    Next i

    ' タグ終端
    If arr(1, 5) = "" Then
        result = result & " >"
    Else
        result = result & " />"
    End If

    ' グループ終了タグ
    If arr(2, 5) = "" And arr(1, 1) = "tab" Then
        result = result & " </mso:group>"
    End If

    EditConfigVal = result

End Function

'----------------------------------------------------------
' UTF-8（BOMなし）でテキストファイルを保存する
'----------------------------------------------------------
Private Sub WriteTextUTF8NoBOM(ByVal strPath As String, ByVal strText As String)
    Dim stText As Object
    Dim stBin  As Object

    '1. テキストストリームに UTF-8 で書き込む（先頭に3バイトのBOMが付く）
    Set stText = CreateObject("ADODB.Stream")
    With stText
        .Type = 2          'adTypeText
        .charset = "UTF-8"
        .Open
        .WriteText strText
        '2. バイナリモードに切り替えてBOM（先頭3バイト）をスキップ
        .Position = 0
        .Type = 1          'adTypeBinary
        .Position = 3
    End With

    '3. BOMを除いたデータを別ストリームにコピーして保存
    Set stBin = CreateObject("ADODB.Stream")
    With stBin
        .Type = 1          'adTypeBinary
        .Open
        stText.CopyTo stBin
        .SaveToFile strPath, 2   '2 = adSaveCreateOverWrite
        .Close
    End With

    stText.Close
End Sub

'==========================================================
' exportedUIファイルの内容を管理シートへ取り込む
'==========================================================
Public Sub subImportExportedUI()
    Dim clsFixVal       As New clsFixedValue
    Dim wb              As Workbook
    Dim ws              As Worksheet
    Dim strFilePath     As String
    Dim fd              As Object
    Dim strRawText      As String
    Dim strXml          As String
    Dim posStart        As Long
    Dim posEnd          As Long
    Dim xmlDoc          As Object
    Dim rowList         As Collection
    Dim arrOut()        As Variant
    Dim LastRow         As Long
    Dim RowCount        As Long
    Dim r               As Long
    Dim c               As Long
    On Error GoTo ErrHandler

    Set wb = ThisWorkbook
    Set ws = ThisWorkbook.ActiveSheet
    
    '固定値からexportedUIファイルの格納先を取得
    strFilePath = clsFixVal.GetFixVal("Folder", "exportedUI")
    
    '取り込む .exportedUI ファイルを選択 (3 = msoFileDialogFilePicker)
    Set fd = Application.FileDialog(3)
    With fd
        .Title = "取り込む exportedUI ファイルを選択してください"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Excel カスタマイズファイル (*.exportedUI)", "*.exportedUI"
        .Filters.Add "すべてのファイル (*.*)", "*.*"
        If Right$(strFilePath, 1) <> "\" Then strFilePath = strFilePath & "\"
        .InitialFileName = strFilePath
        If .Show <> -1 Then Exit Sub
        strFilePath = .SelectedItems(1)
    End With

    'UTF-8 でファイル読み込み
    strRawText = ReadTextUTF8(strFilePath)

    '先頭の <mso:cmd ... /> を除外し <mso:customUI> ～ </mso:customUI> を抽出
    posStart = InStr(1, strRawText, "<mso:customUI", vbTextCompare)
    posEnd = InStrRev(strRawText, "</mso:customUI>", -1, vbTextCompare)
    If posStart = 0 Or posEnd = 0 Then
        MsgBox "有効な <mso:customUI> 要素が見つかりませんでした。", vbExclamation
        Exit Sub
    End If
    strXml = Mid$(strRawText, posStart, posEnd - posStart + Len("</mso:customUI>"))

    'XML パース
    Set xmlDoc = CreateObject("MSXML2.DOMDocument.6.0")
    xmlDoc.async = False
    xmlDoc.validateOnParse = False
    If Not xmlDoc.LoadXML(strXml) Then
        MsgBox "XML の解析に失敗しました。" & vbCrLf & xmlDoc.parseError.reason, vbCritical
        Exit Sub
    End If

    'XPathを使わず DOM ツリーを直接走査して qat / tab を収集
    Set rowList = New Collection
    Call CollectNodesFromXml(xmlDoc.DocumentElement, rowList)

    If rowList.count = 0 Then
        MsgBox "取り込み対象の qat / tab 要素が見つかりませんでした。", vbInformation
        Exit Sub
    End If

    Application.DisplayAlerts = False
    Application.ScreenUpdating = False

    '2次元配列へ展開
    RowCount = rowList.count
    ReDim arrOut(1 To RowCount, 1 To 12)
    For r = 1 To RowCount
        For c = 1 To 12
            arrOut(r, c) = rowList(r)(c)
        Next c
    Next r

    '既存データをクリア（M3:X3 の数式テンプレートは温存）
    LastRow = ws.Cells(ws.Rows.count, 1).End(xlUp).Row
    If LastRow >= 3 Then
        ws.Range("A3:L" & LastRow).ClearContents
        If LastRow >= 4 Then
            ws.Range("M3:X" & LastRow).ClearContents
        End If
    End If

    '取り込みデータを A3:L へ一括書き込み
    ws.Range("A3").Resize(RowCount, 12).Value = arrOut

    Application.DisplayAlerts = True
    Application.ScreenUpdating = True

    MsgBox RowCount & " 件の設定を管理シートに取り込みました。", vbOKOnly + vbInformation
    Exit Sub

ErrHandler:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox "取り込み中にエラーが発生しました。" & vbCrLf & _
           "Error " & Err.Number & ": " & Err.Description, vbCritical
End Sub

'----------------------------------------------------------
' DOM ツリーをローカル名で直接走査して qat / tab 行を収集
'----------------------------------------------------------
Private Sub CollectNodesFromXml(ByVal rootNode As Object, ByRef rowList As Collection)
    Dim nodeRibbon  As Object
    Dim nodeSec     As Object
    Dim nodeSub     As Object
    Dim nodeItem    As Object
    Dim nodeGrp     As Object
    Dim nodeBtn     As Object

    If rootNode Is Nothing Then Exit Sub

    For Each nodeRibbon In rootNode.ChildNodes
        If GetLocalName(nodeRibbon) = "ribbon" Then
            For Each nodeSec In nodeRibbon.ChildNodes
                Select Case GetLocalName(nodeSec)
                    '1. クイックアクセスツールバー (qat)
                    Case "qat"
                        For Each nodeSub In nodeSec.ChildNodes
                            If GetLocalName(nodeSub) = "sharedcontrols" Then
                                For Each nodeItem In nodeSub.ChildNodes
                                    If GetLocalName(nodeItem) = "button" Then
                                        rowList.Add BuildRowArray("qat", nodeItem)
                                    End If
                                Next nodeItem
                            End If
                        Next nodeSub

                    '2. カスタムタブ (id 属性を持つ tab 配下の group / button)
                    Case "tabs"
                        For Each nodeSub In nodeSec.ChildNodes
                            If GetLocalName(nodeSub) = "tab" And HasAttr(nodeSub, "id") Then
                                For Each nodeGrp In nodeSub.ChildNodes
                                    If GetLocalName(nodeGrp) = "group" And HasAttr(nodeGrp, "id") Then
                                        rowList.Add BuildRowArray("tab", nodeGrp)
                                        For Each nodeBtn In nodeGrp.ChildNodes
                                            If GetLocalName(nodeBtn) = "button" Then
                                                rowList.Add BuildRowArray("tab", nodeBtn)
                                            End If
                                        Next nodeBtn
                                    End If
                                Next nodeGrp
                            End If
                        Next nodeSub
                End Select
            Next nodeSec
        End If
    Next nodeRibbon
End Sub

'----------------------------------------------------------
' 要素ノードのプレフィックスを除いた小文字ローカル名を取得
'----------------------------------------------------------
Private Function GetLocalName(ByVal objNode As Object) As String
    Dim nm As String

    If objNode.NodeType <> 1 Then Exit Function   '1 = NODE_ELEMENT
    nm = objNode.baseName
    If nm = "" Then
        nm = objNode.nodeName
        If InStr(nm, ":") > 0 Then nm = Mid$(nm, InStrRev(nm, ":") + 1)
    End If
    GetLocalName = LCase$(nm)
End Function

'----------------------------------------------------------
' 指定した属性が存在するか判定
'----------------------------------------------------------
Private Function HasAttr(ByVal objNode As Object, ByVal strAttrName As String) As Boolean
    HasAttr = Not (objNode.Attributes.getNamedItem(strAttrName) Is Nothing)
End Function

'----------------------------------------------------------
' XMLノードから管理シート1行分 (A～L列) の配列を生成
'----------------------------------------------------------
Private Function BuildRowArray(ByVal strType As String, ByVal objNode As Object) As Variant
    Dim arr(1 To 12) As Variant
    Dim strId        As String

    strId = GetAttrVal(objNode, "id")
    If strId = "" Then
        strId = GetAttrVal(objNode, "idQ")
        If InStr(strId, ":") > 0 Then
            strId = Mid$(strId, InStrRev(strId, ":") + 1)
        End If
    End If

    arr(1) = strType
    arr(2) = strId
    arr(3) = GetAttrVal(objNode, "label")
    arr(4) = GetAttrVal(objNode, "imageMso")
    arr(5) = ExtractMacroName(GetAttrVal(objNode, "onAction"))
    arr(6) = GetAttrVal(objNode, "keytip")
    arr(7) = GetAttrVal(objNode, "screentip")
    arr(8) = GetAttrVal(objNode, "supertip")
    arr(9) = GetAttrVal(objNode, "showLabel")
    arr(10) = GetAttrVal(objNode, "showImage")
    arr(11) = GetAttrVal(objNode, "size")
    arr(12) = GetAttrVal(objNode, "autoScale")

    BuildRowArray = arr
End Function

'----------------------------------------------------------
' 属性値を取得（XMLパースで改行化された文字を &#10; に復元）
'----------------------------------------------------------
Private Function GetAttrVal(ByVal objNode As Object, ByVal strAttrName As String) As String
    Dim attr As Object
    Dim val  As String

    Set attr = objNode.Attributes.getNamedItem(strAttrName)
    If attr Is Nothing Then
        GetAttrVal = ""
    Else
        val = attr.text
        val = Replace(val, vbCrLf, "&#10;")
        val = Replace(val, vbLf, "&#10;")
        val = Replace(val, vbCr, "&#10;")
        GetAttrVal = val
    End If
End Function

'----------------------------------------------------------
' onAction からブックパスを除いたマクロ名のみを抽出
'----------------------------------------------------------
Private Function ExtractMacroName(ByVal strOnAction As String) As String
    Dim posBang As Long

    posBang = InStrRev(strOnAction, "!")
    If posBang > 0 Then
        ExtractMacroName = Mid$(strOnAction, posBang + 1)
    Else
        ExtractMacroName = strOnAction
    End If
End Function

'----------------------------------------------------------
' UTF-8 テキストファイルを読み込む
'----------------------------------------------------------
Private Function ReadTextUTF8(ByVal strPath As String) As String
    Dim st As Object

    Set st = CreateObject("ADODB.Stream")
    With st
        .Type = 2          'adTypeText
        .charset = "UTF-8"
        .Open
        .LoadFromFile strPath
        ReadTextUTF8 = .ReadText(-1)   'adReadAll
        .Close
    End With
End Function

'----------------------------------------------------------
' M2:X2 の数式が空だった場合のフォールバック設定
'----------------------------------------------------------
Private Sub SetFormulaTemplate(ByVal ws As Worksheet)
    ws.Range("M2").Formula = "=IF(B2<>"""",$B$1&""=""""""&B2&"""""""","""")"
    ws.Range("N2").Formula = "=IF(C2<>"""",$C$1&""=""""""&C2&"""""""","""")"
    ws.Range("O2").Formula = "=IF(D2<>"""",$D$1&""=""""""&D2&"""""""","""")"
    ws.Range("P2").Formula = "=IF(E2<>"""",$E$1&""=""""" & ThisWorkbook.FullName & "!""&E2&"""""""","""")"
    ws.Range("Q2").Formula = "=IF(F2<>"""",$F$1&""=""""""&F2&"""""""","""")"
    ws.Range("R2").Formula = "=IF(G2<>"""",$G$1&""=""""""&G2&"""""""","""")"
    ws.Range("S2").Formula = "=IF(H2<>"""",$H$1&""=""""""&H2&"""""""","""")"
    ws.Range("T2").Formula = "=IF(I2<>"""",$I$1&""=""""""&I2&"""""""","""")"
    ws.Range("U2").Formula = "=IF(J2<>"""",$J$1&""=""""""&J2&"""""""","""")"
    ws.Range("V2").Formula = "=IF(K2<>"""",$K$1&""=""""""&K2&"""""""","""")"
    ws.Range("W2").Formula = "=IF(L2<>"""",$L$1&""=""""""&L2&"""""""","""")"
    ws.Range("X2").Formula = "=_xlfn.TEXTJOIN("" "",TRUE,IF(P2="""",""<mso:group"",""<mso:button""),M2:W2,IF(P2="""","">"",""/>""),IF(AND(P3="""",A2=""tab""),""</mso:group>"",""""))"
End Sub
