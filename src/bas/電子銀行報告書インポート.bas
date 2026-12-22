Attribute VB_Name = "電子銀行報告書インポート"
Option Explicit

'電子銀行報告書インポートファイル作成用シート生成
Public Sub subMakeShtFF5()
    Dim clsFixVal   As New clsFixedValue
    Dim wb          As Workbook
    Dim ws          As Worksheet
    Dim arrFF5Txt   As Variant
    Dim arrFF5Fnc   As Variant
    
    '--- シート生成
    Set wb = Workbooks(clsFixVal.MainFile)
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.count))
    ws.Name = "電子銀行報告書インポート"
        
    '--- 設定値セット
    '-- テキスト
    ws.Range("A1", "P328").Value = fncGetArrTxt()
    '-- 関数
    Call fncSetFnc(ws)
    '-- 値(日付/件数/合計/レコード長)
    
    '--- 書式設定
    '-- 枠線
    
    '-- 塗りつぶし(項目属性、入力値、データ値(関数))
    
    '-- 非表示
    
End Sub

'【呼出関数】設定値セット
Private Function fncGetArrTxt() As Variant
    Dim arrFF5(1 To 328, 1 To 16)      As String
    
    '-- 見出し
    arrFF5(1, 1) = "プレビュー"
    arrFF5(5, 1) = "ヘッダ"
    arrFF5(12, 1) = "トレーラー"
    arrFF5(19, 1) = "エンド"
    arrFF5(26, 1) = "データ"
    
    '-- 項目名称
    ' ヘッダ
    arrFF5(6, 1) = "データ区分"
    arrFF5(6, 2) = "種別コード"
    arrFF5(6, 3) = "コード区分"
    arrFF5(6, 4) = "作成日"
    arrFF5(6, 5) = "勘定日(自)"
    arrFF5(6, 6) = "勘定日(至)"
    arrFF5(6, 7) = "銀行コード"
    arrFF5(6, 8) = "銀行名"
    arrFF5(6, 9) = "支店コード"
    arrFF5(6, 10) = "支店名"
    arrFF5(6, 11) = "預金種目"
    arrFF5(6, 12) = "口座番号"
    arrFF5(6, 13) = "口座名"
    arrFF5(6, 14) = "ダミー"
    ' トレーラー
    arrFF5(13, 1) = "データ区分"
    arrFF5(13, 2) = "振込合計件数"
    arrFF5(13, 3) = "振込合計金額"
    arrFF5(13, 4) = "※取消合計件数"
    arrFF5(13, 5) = "※取消合計金額"
    arrFF5(13, 6) = "ダミー"
    ' エンド
    arrFF5(20, 1) = "データ区分"
    arrFF5(20, 2) = "ダミー"
    ' データ
    arrFF5(27, 1) = "データ区分"
    arrFF5(27, 2) = "※照会番号"
    arrFF5(27, 3) = "勘定日"
    arrFF5(27, 4) = "起算日"
    arrFF5(27, 5) = "金額"
    arrFF5(27, 6) = "うち他店券金額"
    arrFF5(27, 7) = "※振込依頼人コード"
    arrFF5(27, 8) = "振込依頼人名"
    arrFF5(27, 9) = "※仕向銀行名"
    arrFF5(27, 10) = "※仕向店名"
    arrFF5(27, 11) = "※取消区分"
    arrFF5(27, 12) = "※EDI情報"
    arrFF5(27, 13) = "ダミー"
    
    '-- 項目属性
    ' ヘッダ
    arrFF5(7, 1) = "N1"
    arrFF5(7, 2) = "N2"
    arrFF5(7, 3) = "N1"
    arrFF5(7, 4) = "N6"
    arrFF5(7, 5) = "N6"
    arrFF5(7, 6) = "N6"
    arrFF5(7, 7) = "N4"
    arrFF5(7, 8) = "C15"
    arrFF5(7, 9) = "N3"
    arrFF5(7, 10) = "C15"
    arrFF5(7, 11) = "N1"
    arrFF5(7, 12) = "N7"
    arrFF5(7, 13) = "C40"
    arrFF5(7, 14) = "C93"
    ' トレーラー
    arrFF5(14, 1) = "N1"
    arrFF5(14, 2) = "N6"
    arrFF5(14, 3) = "N12"
    arrFF5(14, 4) = "N6"
    arrFF5(14, 5) = "N12"
    arrFF5(14, 6) = "C163"
    ' エンド
    arrFF5(21, 1) = "N1"
    arrFF5(21, 2) = "C199"
    ' データ
    arrFF5(28, 1) = "N1"
    arrFF5(28, 2) = "N6"
    arrFF5(28, 3) = "N6"
    arrFF5(28, 4) = "N6"
    arrFF5(28, 5) = "N10"
    arrFF5(28, 6) = "N10"
    arrFF5(28, 7) = "N10"
    arrFF5(28, 8) = "C48"
    arrFF5(28, 9) = "C15"
    arrFF5(28, 10) = "C15"
    arrFF5(28, 11) = "N1"
    arrFF5(28, 12) = "C20"
    arrFF5(28, 13) = "C52"
    
'    '-- レコード(関数)
'    ' ヘッダ
'    arrFF5(10, 1) = "=TEXTJOIN("""",FALSE,A9:N9)"
'    ' トレーラー
'    arrFF5(17, 1) = "=TEXTJOIN("",FALSE,A16:N16)"
'    ' エンド
'    arrFF5(24, 1) = "=TEXTJOIN("",FALSE,A23:N23)"
'    ' データ
'    arrFF5(229, 1) = "=IF(E129<>""0000000000"",TEXTJOIN("""",FALSE,A129:N129),"""")"
    
    '-- 返り値セット
    fncGetArrTxt = arrFF5()
End Function

'【呼出関数】関数セット
Private Function fncSetFnc(ByVal ws As Worksheet)
    Dim i   As Long
    
    '-- 項目値(関数)
    ' プレビュー
    ws.Cells(2, 1).Formula = "=TEXTJOIN(CHAR(10),TRUE,A10,A229:A328,A17,A24)"
    ' ヘッダ/トレーラー/エンド
    ws.Range("A9:N9,A16:F16,A23:B23").FormulaR1C1 = _
           "=IF(LEFT(R[-2]C,1)=""N"",REPT(""0"",MID(R[-2]C,2,LEN(R[-2]C))-LEN(R[-1]C))&R[-1]C,R[-1]C&REPT("" "",MID(R[-2]C,2,LEN(R[-2]C))-LEN(R[-1]C)))"
    ws.Range("A10,A17,A24").FormulaR1C1 = "=TEXTJOIN("""",FALSE,R[-1]C1:R[-1]C14)"
    ' データ
    ws.Range("A129:M228").FormulaR1C1 = "=IF(LEFT(R28C,1)=""N"",REPT(""0"",MID(R28C,2,LEN(R28C))-LEN(R[-100]C))&R[-100]C,R[-100]C&REPT("" "",MID(R28C,2,LEN(R28C))-LEN(R[-100]C)))"
    ws.Range("A229:A328").FormulaR1C1 = "=IF(R[-100]C5<>""0000000000"",TEXTJOIN("""",FALSE,R[-100]C1:R[-100]C14),"""")"
    
'    arrFF5(229, 1) = "=IF(E129<>""0000000000"",TEXTJOIN("""",FALSE,A129:N129),"""")"

End Function

Private Sub subTest001()
    Dim i       As Long
    Dim stime   As Variant
    Dim etime   As Variant
    
    stime = Time()
'    For i = 2 To 10000
'        Cells(i, 1).FormulaR1C1 = "=R1C[1]+R1C[2]"
'    Next i
    
    Range("A2:A10,C4,D6:D20").FormulaR1C1 = "=R1C[1]+R1C[2]"
    Debug.Print Time() - stime
    
End Sub
