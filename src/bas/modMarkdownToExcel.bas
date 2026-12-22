Attribute VB_Name = "modMarkdownToExcel"
Option Explicit

' === 方眼紙レイアウト設定（必要に応じて調整） ===
Private Const GRID_COL_WIDTH As Double = 2.6     ' 1マスの列幅
Private Const GRID_ROW_HEIGHT As Double = 18     ' 1マスの基本行高(pt)
Private Const DOC_START_COL As Long = 2          ' 本文開始列 (B列)
Private Const DOC_END_COL As Long = 42           ' 本文終了列 (AP列: 横41マス)
Private Const MAX_GRID_COL As Long = 50          ' 方眼紙として整える最大列数
Private Const FONT_MAIN As String = "Meiryo UI"
Private Const FONT_CODE As String = "Consolas"
Private Const CHARS_PER_CELL As Double = 2.2     ' 1マスあたりの半角文字数目安（折り返し計算用）

' ==============================================================================
' メイン処理: Markdownファイルを選択して方眼紙シートへ変換
' ==============================================================================
Public Sub subConvMdToHogan()
    Dim filePath As Variant
    filePath = Application.GetOpenFilename( _
        FileFilter:="Markdownファイル (*.md;*.txt),*.md;*.txt", _
        Title:="変換するMarkdownファイルを選択してください")
    If VarType(filePath) = vbBoolean Then Exit Sub

    Dim prevScreen As Boolean
    Dim prevCalc As XlCalculation
    prevScreen = Application.ScreenUpdating
    prevCalc = Application.Calculation

    On Error GoTo Cleanup
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    Dim mdText As String
    mdText = ReadUtf8File(CStr(filePath))
    mdText = Replace(Replace(mdText, vbCrLf, vbLf), vbCr, vbLf)

    Dim Lines() As String
    Lines = Split(mdText, vbLf)

    Dim ws As Worksheet
    Set ws = ActiveWorkbook.Worksheets.Add(After:=ActiveWorkbook.Worksheets(ActiveWorkbook.Worksheets.count))
    ws.Name = BuildSafeSheetName(ActiveWorkbook, GetBaseFileName(CStr(filePath)))
    SetupHoganSheet ws

    RenderMarkdown ws, Lines
    SetupPrintLayout ws

    ws.Range("A1").Select
    MsgBox "方眼紙シート「" & ws.Name & "」を作成しました。", vbInformation, "変換完了"

Cleanup:
    Application.ScreenUpdating = prevScreen
    Application.Calculation = prevCalc
    If Err.Number <> 0 Then
        MsgBox "変換中にエラーが発生しました: " & Err.Description, vbCritical, "エラー"
    End If
End Sub

' ==============================================================================
' 方眼紙シートの初期設定
' ==============================================================================
Private Sub SetupHoganSheet(ByVal ws As Worksheet)
    With ws.Cells
        .Font.Name = FONT_MAIN
        .Font.Size = 10
        .VerticalAlignment = xlVAlignCenter
        .RowHeight = GRID_ROW_HEIGHT
    End With
    ws.Range(ws.Columns(1), ws.Columns(MAX_GRID_COL)).ColumnWidth = GRID_COL_WIDTH
    ws.Activate
    ActiveWindow.DisplayGridlines = True
End Sub

' ==============================================================================
' 印刷設定（A4縦・横1ページに収める）
' ==============================================================================
Private Sub SetupPrintLayout(ByVal ws As Worksheet)
    On Error Resume Next
    With ws.PageSetup
        .PaperSize = xlPaperA4
        .Orientation = xlPortrait
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .LeftMargin = Application.InchesToPoints(0.4)
        .RightMargin = Application.InchesToPoints(0.4)
        .TopMargin = Application.InchesToPoints(0.5)
        .BottomMargin = Application.InchesToPoints(0.5)
    End With
    On Error GoTo 0
End Sub

' ==============================================================================
' Markdown本体を1行ずつ解析して描画
' ==============================================================================
Private Sub RenderMarkdown(ByVal ws As Worksheet, ByRef Lines() As String)
    Dim curRow As Long
    curRow = 2

    Dim i As Long
    Dim lineText As String
    Dim trimmed As String
    Dim inCodeBlock As Boolean
    Dim codeFence As String
    Dim tableBuf As Collection

    i = LBound(Lines)
    Do While i <= UBound(Lines)
        lineText = Lines(i)
        trimmed = Trim$(lineText)

        ' --- コードブロックの開始/終了 (``` または ~~~) ---
        If Left$(trimmed, 3) = "```" Or Left$(trimmed, 3) = "~~~" Then
            If Not inCodeBlock Then
                inCodeBlock = True
                codeFence = Left$(trimmed, 3)
            ElseIf Left$(trimmed, 3) = codeFence Then
                inCodeBlock = False
                curRow = curRow + 1
            End If
            i = i + 1
            GoTo ContinueLoop
        End If

        If inCodeBlock Then
            RenderCodeLine ws, curRow, lineText
            curRow = curRow + 1
            i = i + 1
            GoTo ContinueLoop
        End If

        ' --- 空行 ---
        If Len(trimmed) = 0 Then
            curRow = curRow + 1
            i = i + 1
            GoTo ContinueLoop
        End If

        ' --- テーブルブロック ---
        If IsTableLine(trimmed) Then
            Set tableBuf = New Collection
            Do While i <= UBound(Lines)
                If IsTableLine(Trim$(Lines(i))) Then
                    tableBuf.Add Trim$(Lines(i))
                    i = i + 1
                Else
                    Exit Do
                End If
            Loop
            curRow = RenderTable(ws, curRow, tableBuf)
            curRow = curRow + 1
            GoTo ContinueLoop
        End If

        ' --- 水平線 (---, ***, ___) ---
        If IsHorizontalRule(trimmed) Then
            With ws.Range(ws.Cells(curRow, DOC_START_COL), ws.Cells(curRow, DOC_END_COL))
                .Borders(xlEdgeBottom).LineStyle = xlContinuous
                .Borders(xlEdgeBottom).Color = RGB(166, 166, 166)
                .Borders(xlEdgeBottom).Weight = xlThin
            End With
            curRow = curRow + 2
            i = i + 1
            GoTo ContinueLoop
        End If

        ' --- 見出し (# ～ ####) ---
        Dim headingLevel As Long
        headingLevel = GetHeadingLevel(trimmed)
        If headingLevel > 0 Then
            Dim headingText As String
            headingText = Trim$(Mid$(trimmed, headingLevel + 1))
            RenderHeading ws, curRow, headingLevel, headingText
            curRow = curRow + 2
            i = i + 1
            GoTo ContinueLoop
        End If

        ' --- 引用 (>) ---
        If Left$(trimmed, 1) = ">" Then
            Dim quoteText As String
            quoteText = Trim$(Mid$(trimmed, 2))
            RenderQuote ws, curRow, quoteText
            curRow = curRow + 1
            i = i + 1
            GoTo ContinueLoop
        End If

        ' --- 箇条書き / チェックリスト / 番号付きリスト ---
        Dim indentLevel As Long
        Dim marker As String
        Dim itemBody As String
        If TryParseListItem(lineText, indentLevel, marker, itemBody) Then
            RenderListItem ws, curRow, indentLevel, marker, itemBody
            curRow = curRow + 1
            i = i + 1
            GoTo ContinueLoop
        End If

        ' --- 通常段落 ---
        RenderParagraph ws, curRow, trimmed
        curRow = curRow + 1
        i = i + 1

ContinueLoop:
    Loop
End Sub

' ==============================================================================
' 各要素の描画ヘルパー
' ==============================================================================
Private Sub RenderHeading(ByVal ws As Worksheet, ByVal rowIdx As Long, ByVal level As Long, ByVal text As String)
    Dim startCol As Long
    startCol = IIf(level <= 2, DOC_START_COL, DOC_START_COL + 1)

    Dim rng As Range
    Set rng = ws.Range(ws.Cells(rowIdx, startCol), ws.Cells(rowIdx, DOC_END_COL))
    rng.Merge
    WriteFormattedText rng, text

    With rng
        .Font.Bold = True
        .WrapText = True
        Select Case level
            Case 1
                .Font.Size = 14
                .Font.Color = RGB(255, 255, 255)
                .Interior.Color = RGB(31, 78, 120)
                ws.Rows(rowIdx).RowHeight = 28
            Case 2
                .Font.Size = 12
                .Font.Color = RGB(31, 78, 120)
                .Interior.Color = RGB(217, 225, 242)
                .Borders(xlEdgeLeft).LineStyle = xlContinuous
                .Borders(xlEdgeLeft).Weight = xlThick
                .Borders(xlEdgeLeft).Color = RGB(31, 78, 120)
                ws.Rows(rowIdx).RowHeight = 24
            Case 3
                .Font.Size = 11
                .Font.Color = RGB(47, 85, 151)
                .Borders(xlEdgeBottom).LineStyle = xlContinuous
                .Borders(xlEdgeBottom).Weight = xlThin
                .Borders(xlEdgeBottom).Color = RGB(142, 169, 219)
                ws.Rows(rowIdx).RowHeight = 22
            Case Else
                .Font.Size = 10
                .Font.Color = RGB(64, 64, 64)
                ws.Rows(rowIdx).RowHeight = 20
        End Select
    End With
End Sub

Private Sub RenderListItem(ByVal ws As Worksheet, ByVal rowIdx As Long, _
                           ByVal indentLevel As Long, ByVal marker As String, ByVal body As String)
    Dim markerCol As Long
    markerCol = DOC_START_COL + 1 + indentLevel
    If markerCol > DOC_END_COL - 4 Then markerCol = DOC_END_COL - 4

    With ws.Cells(rowIdx, markerCol)
        .NumberFormat = "@"
        .Value = marker
        .HorizontalAlignment = xlHAlignCenter
    End With

    Dim bodyStart As Long
    bodyStart = markerCol + 1
    Dim rng As Range
    Set rng = ws.Range(ws.Cells(rowIdx, bodyStart), ws.Cells(rowIdx, DOC_END_COL))
    rng.Merge
    WriteFormattedText rng, body
    rng.WrapText = True
    AdjustRowHeight ws, rowIdx, CStr(rng.Cells(1, 1).Value), DOC_END_COL - bodyStart + 1, 10
End Sub

Private Sub RenderQuote(ByVal ws As Worksheet, ByVal rowIdx As Long, ByVal text As String)
    Dim startCol As Long
    startCol = DOC_START_COL + 1
    Dim rng As Range
    Set rng = ws.Range(ws.Cells(rowIdx, startCol), ws.Cells(rowIdx, DOC_END_COL))
    rng.Merge
    WriteFormattedText rng, text
    With rng
        .WrapText = True
        .Font.Color = RGB(89, 89, 89)
        .Interior.Color = RGB(245, 245, 245)
        .Borders(xlEdgeLeft).LineStyle = xlContinuous
        .Borders(xlEdgeLeft).Weight = xlThick
        .Borders(xlEdgeLeft).Color = RGB(166, 166, 166)
    End With
    AdjustRowHeight ws, rowIdx, CStr(rng.Cells(1, 1).Value), DOC_END_COL - startCol + 1, 10
End Sub

Private Sub RenderCodeLine(ByVal ws As Worksheet, ByVal rowIdx As Long, ByVal codeLine As String)
    Dim startCol As Long
    startCol = DOC_START_COL + 1
    Dim rng As Range
    Set rng = ws.Range(ws.Cells(rowIdx, startCol), ws.Cells(rowIdx, DOC_END_COL))
    rng.Merge
    With rng
        .NumberFormat = "@"
        .Value = codeLine
        .Font.Name = FONT_CODE
        .Font.Size = 9
        .Interior.Color = RGB(242, 242, 242)
        .WrapText = True
    End With
    AdjustRowHeight ws, rowIdx, codeLine, DOC_END_COL - startCol + 1, 9
End Sub

Private Sub RenderParagraph(ByVal ws As Worksheet, ByVal rowIdx As Long, ByVal text As String)
    Dim startCol As Long
    startCol = DOC_START_COL + 1
    Dim rng As Range
    Set rng = ws.Range(ws.Cells(rowIdx, startCol), ws.Cells(rowIdx, DOC_END_COL))
    rng.Merge
    WriteFormattedText rng, text
    rng.WrapText = True
    AdjustRowHeight ws, rowIdx, CStr(rng.Cells(1, 1).Value), DOC_END_COL - startCol + 1, 10
End Sub

Private Function RenderTable(ByVal ws As Worksheet, ByVal startRow As Long, ByVal rowsCol As Collection) As Long
    Dim curRow As Long
    curRow = startRow

    Dim totalWidth As Long
    totalWidth = DOC_END_COL - DOC_START_COL + 1

    Dim isFirstDataRow As Boolean
    isFirstDataRow = True

    Dim r As Long
    For r = 1 To rowsCol.count
        Dim rawLine As String
        rawLine = CStr(rowsCol(r))
        If IsTableSeparator(rawLine) Then GoTo NextTableRow

        Dim cellsArr() As String
        cellsArr = SplitTableRow(rawLine)
        Dim colCount As Long
        colCount = UBound(cellsArr) - LBound(cellsArr) + 1
        If colCount <= 0 Then GoTo NextTableRow

        Dim baseSpan As Long
        baseSpan = totalWidth \ colCount
        If baseSpan < 1 Then baseSpan = 1

        Dim curCol As Long
        curCol = DOC_START_COL
        Dim maxHeight As Double
        maxHeight = GRID_ROW_HEIGHT

        Dim c As Long
        For c = LBound(cellsArr) To UBound(cellsArr)
            Dim span As Long
            If c = UBound(cellsArr) Then
                span = DOC_END_COL - curCol + 1
            Else
                span = baseSpan
            End If
            If span < 1 Then Exit For

            Dim cellRng As Range
            Set cellRng = ws.Range(ws.Cells(curRow, curCol), ws.Cells(curRow, curCol + span - 1))
            cellRng.Merge
            WriteFormattedText cellRng, Trim$(cellsArr(c))

            With cellRng
                .WrapText = True
                .Borders.LineStyle = xlContinuous
                .Borders.Weight = xlThin
                .Borders.Color = RGB(191, 191, 191)
                If isFirstDataRow Then
                    .Font.Bold = True
                    .Interior.Color = RGB(217, 225, 242)
                    .HorizontalAlignment = xlHAlignCenter
                Else
                    .HorizontalAlignment = xlHAlignLeft
                End If
            End With

            Dim h As Double
            h = CalcRowHeight(CStr(cellRng.Cells(1, 1).Value), span, 10)
            If h > maxHeight Then maxHeight = h

            curCol = curCol + span
        Next c

        ws.Rows(curRow).RowHeight = maxHeight
        isFirstDataRow = False
        curRow = curRow + 1
NextTableRow:
    Next r

    RenderTable = curRow
End Function

' ==============================================================================
' インライン記法の整形（**太字**, `コード`, [リンク](URL)）
' ==============================================================================
Private Sub WriteFormattedText(ByVal rng As Range, ByVal RawText As String)
    Dim cleaned As String
    cleaned = ConvertInlineLinks(RawText)
    cleaned = Replace(cleaned, "`", "")

    ' **太字** の位置を記録しながら記号を除去
    Dim boldStarts As Collection
    Dim boldLens As Collection
    Set boldStarts = New Collection
    Set boldLens = New Collection

    Dim OutText As String
    Dim pos As Long
    pos = 1
    Do While pos <= Len(cleaned)
        Dim openIdx As Long
        openIdx = InStr(pos, cleaned, "**")
        If openIdx = 0 Then
            OutText = OutText & Mid$(cleaned, pos)
            Exit Do
        End If
        Dim closeIdx As Long
        closeIdx = InStr(openIdx + 2, cleaned, "**")
        If closeIdx = 0 Then
            OutText = OutText & Mid$(cleaned, pos)
            Exit Do
        End If

        OutText = OutText & Mid$(cleaned, pos, openIdx - pos)
        Dim seg As String
        seg = Mid$(cleaned, openIdx + 2, closeIdx - openIdx - 2)
        If Len(seg) > 0 Then
            boldStarts.Add Len(OutText) + 1
            boldLens.Add Len(seg)
            OutText = OutText & seg
        End If
        pos = closeIdx + 2
    Loop

    Dim topCell As Range
    Set topCell = rng.Cells(1, 1)
    topCell.NumberFormat = "@"
    topCell.Value = OutText

    On Error Resume Next
    Dim k As Long
    For k = 1 To boldStarts.count
        topCell.Characters(CLng(boldStarts(k)), CLng(boldLens(k))).Font.Bold = True
    Next k
    On Error GoTo 0
End Sub

Private Function ConvertInlineLinks(ByVal s As String) As String
    Dim res As String
    Dim pos As Long
    pos = 1
    Do While pos <= Len(s)
        Dim bOpen As Long, bClose As Long, pClose As Long
        bOpen = InStr(pos, s, "[")
        If bOpen = 0 Then
            res = res & Mid$(s, pos)
            Exit Do
        End If
        bClose = InStr(bOpen + 1, s, "](")
        If bClose = 0 Then
            res = res & Mid$(s, pos)
            Exit Do
        End If
        pClose = InStr(bClose + 2, s, ")")
        If pClose = 0 Then
            res = res & Mid$(s, pos)
            Exit Do
        End If

        Dim labelText As String, urlText As String
        labelText = Mid$(s, bOpen + 1, bClose - bOpen - 1)
        urlText = Mid$(s, bClose + 2, pClose - bClose - 2)
        res = res & Mid$(s, pos, bOpen - pos) & labelText & " (" & urlText & ")"
        pos = pClose + 1
    Loop
    ConvertInlineLinks = res
End Function

' ==============================================================================
' 構文判定ユーティリティ
' ==============================================================================
Private Function GetHeadingLevel(ByVal trimmed As String) As Long
    Dim n As Long
    Do While n < Len(trimmed) And Mid$(trimmed, n + 1, 1) = "#"
        n = n + 1
    Loop
    If n >= 1 And n <= 6 And Mid$(trimmed, n + 1, 1) = " " Then
        GetHeadingLevel = n
    Else
        GetHeadingLevel = 0
    End If
End Function

Private Function IsHorizontalRule(ByVal trimmed As String) As Boolean
    Dim s As String
    s = Replace(trimmed, " ", "")
    If Len(s) < 3 Then Exit Function
    If s = String(Len(s), "-") Or s = String(Len(s), "*") Or s = String(Len(s), "_") Then
        IsHorizontalRule = True
    End If
End Function

Private Function TryParseListItem(ByVal rawLine As String, ByRef indentLevel As Long, _
                                  ByRef marker As String, ByRef body As String) As Boolean
    Dim spaces As Long
    Dim idx As Long
    idx = 1
    Do While idx <= Len(rawLine)
        Dim ch As String
        ch = Mid$(rawLine, idx, 1)
        If ch = " " Then
            spaces = spaces + 1
        ElseIf ch = vbTab Then
            spaces = spaces + 2
        Else
            Exit Do
        End If
        idx = idx + 1
    Loop

    Dim rest As String
    rest = Mid$(rawLine, idx)
    indentLevel = spaces \ 2

    ' チェックボックス (- [ ] / - [x])
    If Left$(rest, 6) = "- [ ] " Or Left$(rest, 6) = "* [ ] " Then
        marker = "□"
        body = Mid$(rest, 7)
        TryParseListItem = True
        Exit Function
    ElseIf LCase$(Left$(rest, 6)) = "- [x] " Or LCase$(Left$(rest, 6)) = "* [x] " Then
        marker = "?"
        body = Mid$(rest, 7)
        TryParseListItem = True
        Exit Function
    End If

    ' 箇条書き (- / * / +)
    If Left$(rest, 2) = "- " Or Left$(rest, 2) = "* " Or Left$(rest, 2) = "+ " Then
        marker = "・"
        body = Mid$(rest, 3)
        TryParseListItem = True
        Exit Function
    End If

    ' 番号付きリスト (1. など)
    Dim DotPos As Long
    DotPos = InStr(rest, ". ")
    If DotPos >= 2 And DotPos <= 4 Then
        Dim numPart As String
        numPart = Left$(rest, DotPos - 1)
        If IsNumeric(numPart) Then
            marker = numPart & "."
            body = Mid$(rest, DotPos + 2)
            TryParseListItem = True
            Exit Function
        End If
    End If
End Function

Private Function IsTableLine(ByVal trimmed As String) As Boolean
    IsTableLine = (Left$(trimmed, 1) = "|" And Right$(trimmed, 1) = "|" And Len(trimmed) >= 3)
End Function

Private Function IsTableSeparator(ByVal trimmed As String) As Boolean
    Dim s As String
    s = Replace(Replace(Replace(Replace(trimmed, "|", ""), "-", ""), ":", ""), " ", "")
    IsTableSeparator = (Len(s) = 0 And InStr(trimmed, "-") > 0)
End Function

Private Function SplitTableRow(ByVal trimmed As String) As String()
    Dim inner As String
    inner = Mid$(trimmed, 2, Len(trimmed) - 2)
    SplitTableRow = Split(inner, "|")
End Function

' ==============================================================================
' 結合セル用の行高計算 & ファイル読み込みユーティリティ
' ==============================================================================
Private Sub AdjustRowHeight(ByVal ws As Worksheet, ByVal rowIdx As Long, ByVal text As String, _
                            ByVal spanCols As Long, ByVal fontSize As Double)
    ws.Rows(rowIdx).RowHeight = CalcRowHeight(text, spanCols, fontSize)
End Sub

Private Function CalcRowHeight(ByVal text As String, ByVal spanCols As Long, ByVal fontSize As Double) As Double
    Dim maxHalfWidth As Double
    maxHalfWidth = spanCols * CHARS_PER_CELL * (10# / fontSize)
    If maxHalfWidth < 4 Then maxHalfWidth = 4

    Dim subLines() As String
    subLines = Split(text, vbLf)

    Dim TotalLines As Long
    Dim i As Long
    For i = LBound(subLines) To UBound(subLines)
        Dim w As Double
        w = EstimateHalfWidth(subLines(i))
        If w <= 0 Then
            TotalLines = TotalLines + 1
        Else
            TotalLines = TotalLines + CLng(Int((w - 0.001) / maxHalfWidth)) + 1
        End If
    Next i

    Dim h As Double
    h = TotalLines * (fontSize * 1.55) + 4
    If h < GRID_ROW_HEIGHT Then h = GRID_ROW_HEIGHT
    If h > 409 Then h = 409
    CalcRowHeight = h
End Function

Private Function EstimateHalfWidth(ByVal s As String) As Double
    Dim i As Long
    Dim total As Double
    For i = 1 To Len(s)
        If AscW(Mid$(s, i, 1)) > 255 Then
            total = total + 2#
        Else
            total = total + 1#
        End If
    Next i
    EstimateHalfWidth = total
End Function

Private Function ReadUtf8File(ByVal filePath As String) As String
    Dim stm As Object
    Set stm = CreateObject("ADODB.Stream")
    With stm
        .Type = 2 ' adTypeText
        .Charset = "UTF-8"
        .Open
        .LoadFromFile filePath
        ReadUtf8File = .ReadText(-1) ' adReadAll
        .Close
    End With
End Function

Private Function GetBaseFileName(ByVal fullPath As String) As String
    Dim p As Long
    p = InStrRev(fullPath, "\")
    Dim fName As String
    fName = IIf(p > 0, Mid$(fullPath, p + 1), fullPath)
    Dim d As Long
    d = InStrRev(fName, ".")
    GetBaseFileName = IIf(d > 1, Left$(fName, d - 1), fName)
End Function

Private Function BuildSafeSheetName(ByVal wb As Workbook, ByVal baseName As String) As String
    Dim ngChars As Variant
    ngChars = Array(":", "\", "/", "?", "*", "[", "]")
    Dim ch As Variant
    For Each ch In ngChars
        baseName = Replace(baseName, CStr(ch), "_")
    Next ch
    If Len(baseName) = 0 Then baseName = "Markdown"
    baseName = Left$(baseName, 28)

    Dim candidate As String
    candidate = baseName
    Dim seq As Long
    seq = 1
    Do While SheetExists(wb, candidate)
        seq = seq + 1
        candidate = Left$(baseName, 27 - Len(CStr(seq))) & "_" & CStr(seq)
    Loop
    BuildSafeSheetName = candidate
End Function

Private Function SheetExists(ByVal wb As Workbook, ByVal sheetName As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(sheetName)
    SheetExists = Not (ws Is Nothing)
    On Error GoTo 0
End Function
