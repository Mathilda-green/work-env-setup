Attribute VB_Name = "modCfgOperateTsv"
Option Explicit

'****************************************************************************************
'【tsv取込】
'****************************************************************************************
Public Function ImportTsvToSheet(ByVal impToSheet As Worksheet, _
                                 ByVal impTsv As String, _
                                 Optional ByVal impHasHeader As Boolean = True, _
                                 Optional ByVal impToRow As Long = 1, _
                                 Optional ByVal impPosChkbox As Variant, _
                                 Optional ByVal impCharset As String = "UTF-8" _
                                 ) As Long
    Dim SheetName   As String
    Dim stm         As Object
    Dim RawText     As String
    Dim Lines       As Variant
    Dim StartIdx    As Long
    Dim i, j        As Long
    Dim MaxCols     As Long
    Dim Cols        As Variant
    Dim RowCount    As Long
    Dim arrOut()    As Variant
    Dim LastRow     As Long
    Dim tmpCol      As String
    Dim posChkbox   As String
    On Error GoTo ErrHandler

    ' ADODB.Streamで文字コード指定読み込み
    Set stm = CreateObject("ADODB.Stream")
    With stm
        .Type = 2 ' adTypeText
        .charset = impCharset
        .Open
        .LoadFromFile impTsv
        RawText = .ReadText(-1) ' adReadAll
        .Close
    End With
    Set stm = Nothing

    ' 改行コードをLFに統一し、末尾の空改行を除去
    RawText = Replace(RawText, vbCrLf, vbLf)
    RawText = Replace(RawText, vbCr, vbLf)
    Do While Len(RawText) > 0 And Right$(RawText, 1) = vbLf
        RawText = Left$(RawText, Len(RawText) - 1)
    Loop

    ' 3行目以降の既存データをクリア（書式・2行目ヘッダーは維持）
    LastRow = GetEndRow(impToSheet, 1)
    If LastRow >= 3 Then
        impToSheet.Rows("3:" & LastRow).ClearContents
    End If

    ' 空ファイルまたはヘッダー行のみの場合は正常終了(0件)
    Lines = Split(RawText, vbLf)
    StartIdx = IIf(impHasHeader, 1, 0)
    If StartIdx > UBound(Lines) Then
        ImportTsvToSheet = 0
        GoTo Cleanup
    End If

    ' 2次元配列へ格納
    MaxCols = GetEndCol(impToSheet, 2)
    RowCount = UBound(Lines) - StartIdx + 1
    ReDim arrOut(1 To RowCount, 1 To MaxCols)

    For i = StartIdx To UBound(Lines)
        Cols = Split(Lines(i), vbTab)
        For j = 0 To UBound(Cols)
            arrOut(i - StartIdx + 1, j + 1) = Cols(j)
        Next j
    Next i

    ' 表示形式：文字列
    With impToSheet.Range("A" & impToRow).Resize(RowCount, MaxCols)
        .NumberFormat = "@"
    End With
    
    ' チェックボックス配置
    If IsArray(impPosChkbox) Then
        For i = 0 To UBound(impPosChkbox)
            tmpCol = ChgNumToAlpha(impPosChkbox(i))
            posChkbox = posChkbox & tmpCol & "3:" & tmpCol & RowCount + 2 & ","
        Next i
        posChkbox = RemSuffix(posChkbox, ",")
        impToSheet.Range(posChkbox).Select
        impToSheet.Range(posChkbox).NumberFormatLocal = "G/標準"
        Application.CommandBars.ExecuteMso "InsertInCellCheckbox"
    End If
    
    ' 一括転記（&#10; もそのまま維持）
    With impToSheet.Range("A" & impToRow).Resize(RowCount, MaxCols)
        .Value = arrOut
    End With

    
    ImportTsvToSheet = RowCount

Cleanup:
    If Not stm Is Nothing Then
        On Error Resume Next
        If stm.State <> 0 Then stm.Close
        Set stm = Nothing
    End If
    Exit Function

ErrHandler:
    MsgBox "TSV取込中にエラーが発生しました（" & impTsv & "）" & vbCrLf & _
           Err.Description, vbCritical
    ImportTsvToSheet = -1
    Resume Cleanup
End Function


'****************************************************************************************
'【tsv出力】
'****************************************************************************************
Public Function ExportSheetToTsv(ByVal expFromSheet As Worksheet, _
                                 ByVal expTsv As String, _
                                 Optional ByVal expHasHeader As Boolean = True, _
                                 Optional ByVal expFromRow As Long = 3, _
                                 Optional ByVal expCharset As String = "UTF-8" _
                                 ) As Long
    Dim stm         As Object
    Dim stmBin      As Object
    Dim MaxCols     As Long
    Dim LastRow     As Long
    Dim RowCount    As Long
    Dim TotalLines  As Long
    Dim arrIn       As Variant
    Dim arrHeader   As Variant
    Dim Lines()     As String
    Dim Cols()      As String
    Dim LineIdx     As Long
    Dim OutText     As String
    Dim i           As Long
    Dim j           As Long
    Dim cellVal     As Variant
    On Error GoTo ErrHandler

    MaxCols = GetEndCol(expFromSheet, expFromRow - 1)

    LastRow = GetEndRow(expFromSheet, 1)
    If LastRow >= expFromRow Then
        RowCount = LastRow - expFromRow + 1
    Else
        RowCount = 0
    End If

    TotalLines = RowCount + IIf(expHasHeader, 1, 0)
    If TotalLines > 0 Then
        ReDim Lines(0 To TotalLines - 1)
        ReDim Cols(0 To MaxCols - 1)
        LineIdx = 0

        ' ヘッダー行の組み立て
        If expHasHeader Then
            arrHeader = expFromSheet.Range("A" & expFromRow - 1).Resize(1, MaxCols).Value
            For j = 1 To MaxCols
                If IsArray(arrHeader) Then
                    cellVal = arrHeader(1, j)
                Else
                    cellVal = arrHeader
                End If
                Cols(j - 1) = IIf(IsError(cellVal), "", CStr(cellVal))
            Next j
            Lines(LineIdx) = Join(Cols, vbTab)
            LineIdx = LineIdx + 1
        End If

        ' データ行の組み立て
        If RowCount > 0 Then
            arrIn = expFromSheet.Range("A" & expFromRow).Resize(RowCount, MaxCols).Value
            For i = 1 To RowCount
                For j = 1 To MaxCols
                    If IsArray(arrIn) Then
                        cellVal = arrIn(i, j)
                    Else
                        cellVal = arrIn
                    End If
                    Cols(j - 1) = IIf(IsError(cellVal), "", CStr(cellVal))
                Next j
                Lines(LineIdx) = Join(Cols, vbTab)
                LineIdx = LineIdx + 1
            Next i
        End If

        OutText = Join(Lines, vbCrLf)
    Else
        OutText = ""
    End If

    ' ADODB.Streamで文字コード指定出力
    Set stm = CreateObject("ADODB.Stream")
    With stm
        .Type = 2 ' adTypeText
        .charset = expCharset
        .Open
        .WriteText OutText, 0 ' adWriteChar

        If UCase$(expCharset) = "UTF-8" Then
            ' UTF-8のBOM（先頭3バイト）を除去して保存
            .Position = 0
            .Type = 1 ' adTypeBinary
            Set stmBin = CreateObject("ADODB.Stream")
            stmBin.Type = 1 ' adTypeBinary
            stmBin.Open
            If .Size > 3 Then
                .Position = 3
                stmBin.Write .Read
            End If
            stmBin.SaveToFile expTsv, 2 ' adSaveCreateOverWrite
            stmBin.Close
            Set stmBin = Nothing
        Else
            .SaveToFile expTsv, 2 ' adSaveCreateOverWrite
        End If

        .Close
    End With
    Set stm = Nothing

    ExportSheetToTsv = RowCount

Cleanup:
    On Error Resume Next
    If Not stmBin Is Nothing Then
        If stmBin.State <> 0 Then stmBin.Close
        Set stmBin = Nothing
    End If
    If Not stm Is Nothing Then
        If stm.State <> 0 Then stm.Close
        Set stm = Nothing
    End If
    Exit Function

ErrHandler:
    MsgBox "TSV出力中にエラーが発生しました（" & expTsv & "）" & vbCrLf & _
           Err.Description, vbCritical
    ExportSheetToTsv = -1
    Resume Cleanup
End Function
