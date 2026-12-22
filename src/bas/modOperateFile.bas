Attribute VB_Name = "modOperateFile"
Option Explicit

'【ファイル格納先オープン】
Public Sub subOpenLink()
    Call subGetLink
    Shell "C:\Windows\Explorer.exe " & ActiveWorkbook.Path, vbNormalFocus
End Sub

'【ファイル格納先取得】
' アクティブブックの格納先パスをクリップボードにコピー
Public Sub subGetLink()
    Call SetClipboard(ActiveWorkbook.Path)
End Sub

'【ファイル名称取得】
' アクティブブックの名称クリップボードにコピー
Public Sub subGetFileName()
    Call SetClipboard(ActiveWorkbook.Name)
End Sub

'【ファイルバックアップ】
' タイムスタンプを付与したコピーファイルを、oldファイルに退避させる
Public Sub subFileBackup()
    Dim clsFixVal       As clsFixedValue
    Dim strOldPath      As String
    Dim strNewFilename  As String
    Dim wb              As Workbook
    
    '*--- 初期処理
    Call StartSection("File Backup...")
    
    Set wb = ActiveWorkbook
    
    'ローカルファイル以外(Cドライブに格納されていない)、操作禁止
    If Left(wb.Path, 2) <> "C:" Then
        MsgBox "ローカルファイルのみ操作できます"
        Exit Sub
    End If
    
    'bkファイル作成
    strOldPath = CreateFolder(wb.Path, "_old", True)
    
    'タイムスタンプ付与(_bkyyyymmdd)
    strNewFilename = EditUniqueName(strOldPath, wb.Name, "_old" & Format(Now, "yyyymmdd"))
    
    'ファイルコピーしてoldファイルに退避
    wb.SaveCopyAs strOldPath & "\" & strNewFilename
        
    '終了処理
    MsgBox "バックアップを作成しました" & vbCrLf & vbCrLf & _
           "格納先　：" & strOldPath & vbCrLf & _
           "ファイル名：" & strNewFilename, _
           vbInformation + vbOKOnly
    Call EndSection
    
End Sub
