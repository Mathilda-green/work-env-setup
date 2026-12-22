Attribute VB_Name = "modCfgBackupTsv"
Option Explicit

'【Config設定値バックアップ】
' アクティブシートの設定値をtsvバックアップ(既存tsvはold退避)
Public Sub subBackupTsv()
    Dim clsFixVal   As New clsFixedValue
    Dim ws          As Worksheet
    Dim ToPath      As String
    Dim TsvFile     As String
    Dim cntTsv      As Long
    
    Set ws = ThisWorkbook.ActiveSheet
    
    '*--- tsvファイル
    ToPath = JoinPath(clsFixVal.GetFixVal("Folder", "Config"), "tsv")
    TsvFile = JoinPath(ToPath, ws.Name & ".tsv")
    
    '*--- 既存チェック
    ' 既存ファイルはタイムスタンプ付与のうえ、old退避
    If IsExist(ToPath, ws.Name & ".tsv") Then
        Call MoveToOld(JoinPath(ToPath, ws.Name & ".tsv"))
    End If
    
    '*--- tsv出力
    cntTsv = ExportSheetToTsv(ws, TsvFile, False, 3)

    MsgBox "設定値をバックアップしました。( " & cntTsv & " 件)" & vbCrLf & _
           "パス：" & "C:\work\_config\excel\tsv\" & ws.Name & ".tsv", _
           vbOKOnly + vbInformation

End Sub
