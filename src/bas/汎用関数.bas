Attribute VB_Name = "汎用関数"
Option Explicit
'***************************************************
Public Enum typProcess
    CopyNew = 1           '元ファイル残して､新規保存
    CopyOverWrite = 2     '元ファイル残して､上書き保存
    MoveNew = 3           '元ファイル残さず､新規保存
    MoveOverWrite = 4     '元ファイル残さず､上書き保存
End Enum
'***************************************************

Private Sub subTest001()
    Dim wb      As Workbook
    
    Set wb = Workbooks("作業.xlsx")
    Debug.Print EditUniqueName(wb, "exportedUI")

End Sub

'【初期処理】
Sub StartSection(Optional ByVal impStsMsg As String, _
                 Optional ByVal impCursor As Long)
    Application.DisplayAlerts = False
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.StatusBar = impStsMsg
    Application.Cursor = impCursor
    Application.Calculation = xlCalculationManual
End Sub

'【終了処理】
Sub EndSection()
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.StatusBar = False
    Application.Cursor = xlDefault
    Application.Calculation = xlCalculationAutomatic
End Sub

'【存在チェック】
' 対象：ファイル/フォルダ/ワークシート
' True/Falseを返す
Function IsExist(ByVal impScope As Variant, ByVal impTarget As String) As Boolean
    Dim tmpSht  As Worksheet
    
    IsExist = False
    
    'Scope：ワークブックの場合
    If TypeOf impScope Is Workbook Then
        'Target：各ワークシートと名称比較
        For Each tmpSht In impScope.Worksheets
            If StrComp(tmpSht.Name, impTarget, vbTextCompare) = 0 Then
                IsExist = True
                Exit Function
            End If
        Next tmpSht
    
    'Scope：ファイル/フォルダーの場合
    Else
        'ScopeとTargetを連結したフルパスの存在チェック
        If Dir(impScope & "\" & impTarget, vbDirectory) <> "" Then
            IsExist = True
            Exit Function
        End If
    End If
    
End Function

'*--- ファイル作成
' 作成したファイルのフルパスを返す
' SaveAs: True→上書き、False→新規保存
Function CreateFile(ByVal Path As String, _
                    Optional ByVal fileName As String, _
                    Optional ByVal SaveAs As Boolean = False) As String
    Dim fso         As New FileSystemObject

End Function

'*--- ファイル移動
' 移動後のファイルのフルパスを返す
' 元ファイルのフルパスと移動先フォルダパスを渡す
' 移動先フォルダが無ければ作成（あればそこに移動）
' 元ファイルの削除要否、及び上書き保存/新規作成は、impTypeProcessで制御
Function MoveFile(ByVal impFromFullPath As String, _
                  ByVal impToPath As String, _
                  Optional ByVal impTypeProcess As typProcess = CopyNew) As String
    Dim fso             As New FileSystemObject
    Dim wb              As Workbook
    Dim flgIsOpen       As Boolean
    Dim strToPath       As String
    Dim strToFileName   As String
    Dim strToFullPath   As String
        
    '移動後のフォルダパスが存在しない場合、作成
    strToPath = CreateFolder(impTargetPath:=impToPath, impOverWrite:=True)
    '元ファイルのフルパスからファイル名を取得
    strToFileName = GetFileName(impFromFullPath)
    
    '移動したいファイルが開いているか確認
    flgIsOpen = IsFileOpen(impFromFullPath)
    
    '処理種別：1,3(新規保存)の場合
    If impTypeProcess = 1 Or impTypeProcess = 3 Then
        'ファイル名に連番付与
        strToFullPath = strToPath & "\" & EditUniqueName(strToPath, strToFileName)
    
    '処理種別：2,4(上書き保存)の場合
    ElseIf impTypeProcess = 2 Or impTypeProcess = 4 Then
        '同名ファイルがある場合は上書き
        strToFullPath = strToPath & "\" & strToFileName
    End If

    '開いている場合、Workbooksオブジェクトで処理する
    If flgIsOpen Then
        Set wb = Workbooks(strToFileName)
        wb.SaveAs fileName:=strToFullPath
        wb.Close
        Set wb = Nothing
        
        '処理種別：3,4(元ファイルを残さない)の場合
        If impTypeProcess = 3 Or impTypeProcess = 4 Then
            '元ファイル削除
            Kill impFromFullPath
        End If
    
    '開かれていない場合、FileSystemObjectで処理する
    Else
        '処理種別：1,2(元ファイルを残す)の場合
        If impTypeProcess = 1 Or impTypeProcess = 2 Then
            'コピー
            fso.CopyFile impFromFullPath, strToFullPath, True
        '処理種別：3(元ファイルを残さず、新規作成)の場合
        ElseIf impTypeProcess = 3 Then
            '移動
            fso.MoveFile impFromFullPath, strToFullPath
        '処理種別：4(元ファイルを残さず､上書き保存)の場合
        ElseIf impTypeProcess = 4 Then
            'コピー
            fso.CopyFile impFromFullPath, strToFullPath, True
            '元ファイル削除
            fso.DeleteFile impFromFullPath
        End If
    End If
    
    '返り値セット(移動後フルパス)
    MoveFile = strToFullPath
     
End Function

'*--- フォルダ作成
' 作成したフォルダのフルパスを返す
' Overwrite: True→上書き(既存フォルダ使用)、False→新規保存
Function CreateFolder(ByVal impTargetPath As String, _
                      Optional ByVal impFolderName As String = "", _
                      Optional ByVal impOverWrite As Boolean = False) As String
    Dim fso             As New FileSystemObject
    Dim strFullPath     As String
    Dim strTargetPath   As String
    Dim strFolderName   As String
        
    'FolderNameがブランクの場合、TargetPathの最下フォルダを対象とする
    If impFolderName = "" Then
        strTargetPath = GetDirectory(impTargetPath)
        strFolderName = GetFolderName(impTargetPath)
    Else
        strTargetPath = impTargetPath
        strFolderName = impFolderName
    End If
    
    '*--- フォルダ存在チェック
    '既に存在する場合
    If IsExist(strTargetPath, strFolderName) Then
        '上書きの場合
        If impOverWrite Then
            'フォルダ作成は行わずにフルパスを返す
            strFullPath = strTargetPath & "\" & strFolderName
        '新規保存の場合
        Else
            'ユニークなフォルダ名になるよう連番付与して作成
            strFullPath = strTargetPath & "\" & EditUniqueName(strTargetPath, strFolderName)
            fso.CreateFolder strFullPath
        End If
    
    '存在しない場合
    Else
        '指定したパスにフォルダを作成
        strFullPath = strTargetPath & "\" & strFolderName
        fso.CreateFolder strFullPath
    End If
     
     CreateFolder = strFullPath
    
End Function

'*--- ユニークなファイル/フォルダ/ワークシート名を生成
' 作成したユニークな名称を返す
' シート名は31文字、ファイル/フォルダ名は100文字を最大文字数とする
Function EditUniqueName(ByVal Scope As Variant, _
                        ByVal targetName As String, _
                        Optional ByVal suffix As String = "", _
                        Optional ByVal No As Long = 1) As String
    Dim strTimeStamp    As String
    Dim tmpName         As String
    
    '重複している場合、連番付与
    If No > 1 Then
        strTimeStamp = suffix & " (" & CStr(No) & ")"
    Else
        strTimeStamp = suffix
    End If
        
    'スコープ：ワークブックの場合
    If TypeOf Scope Is Workbook Then
        '最大31文字までのため、タイムスタンプ・連番を除いた最大文字数の名前を抽出
        tmpName = Left$(targetName, 31 - Len(strTimeStamp)) & strTimeStamp
        'シート名の存在チェック
    
    'スコープ：フォルダーの場合
    Else
        '最大文字数は100文字までとし、タイムスタンプ・連番を除いた最大文字数の名前を抽出
        tmpName = Left$(RemoveExtension(targetName), 100 - Len(strTimeStamp)) _
                  & strTimeStamp & GetExtension(targetName, True)
    End If
    
    '既に存在する名称の場合、再帰呼び出し
    If IsExist(Scope, tmpName) Then
        tmpName = EditUniqueName(Scope, targetName, suffix, No + 1)
    End If
    
    '返り値セット
    EditUniqueName = tmpName

End Function

'*--- 拡張子取得
' 拡張子を返す
Function GetExtension(ByVal fileName As String, _
                      Optional ByVal flgConma As Boolean = False) As String
    Dim intPosConma As Long
    intPosConma = InStrRev(fileName, ".")
    If intPosConma <> 0 Then
        If flgConma Then
            GetExtension = Right$(fileName, Len(fileName) - intPosConma + 1)
        Else
            GetExtension = Right$(fileName, Len(fileName) - intPosConma)
        End If
    Else
        '拡張子が無い場合は、ブランクを返す
        GetExtension = ""
    End If
End Function

'*--- 拡張子除去
' 拡張子を除いたファイル名を返す
Function RemoveExtension(ByVal fileName As String) As String
    Dim intPosConma As Long
    intPosConma = InStrRev(fileName, ".")
    If intPosConma <> 0 Then
        RemoveExtension = Left$(fileName, intPosConma - 1)
    Else
        '拡張子が無い場合は、そのまま返す
        RemoveExtension = fileName
    End If
End Function

'*--- フルパスからファイル名取得
' ファイル名を返す
Function GetFileName(ByVal impFullPath As String) As String
    Dim intPosSeparator As Long
    intPosSeparator = InStrRev(impFullPath, Application.PathSeparator)
    If intPosSeparator <> 0 Then
        GetFileName = Right$(impFullPath, Len(impFullPath) - intPosSeparator)
    Else
        GetFileName = impFullPath
    End If
End Function

'*--- フルパスからフォルダ取得
' フォルダ名を返す
Function GetFolderName(ByVal impFullPath As String) As String
    Dim intPosSeparator As Long
    Dim strDirectory    As String
    strDirectory = GetDirectory(impFullPath)
    intPosSeparator = InStrRev(strDirectory, Application.PathSeparator)
    If intPosSeparator <> 0 Then
        GetFolderName = Right$(strDirectory, Len(strDirectory) - intPosSeparator)
    Else
        GetFolderName = strDirectory
    End If
End Function

'*--- フルパスから格納先取得
' 格納先のフルパスを返す(ファイル、または最下層のフォルダを除去)
Function GetDirectory(ByVal impFullPath As String) As String
    Dim intPosSeparator As Long
    intPosSeparator = InStrRev(impFullPath, Application.PathSeparator)
    If intPosSeparator <> 0 Then
        GetDirectory = Left$(impFullPath, intPosSeparator - 1)
    Else
        GetDirectory = impFullPath
    End If
End Function

'*--- ファイルが開かれているか確認
' xxxxxxxxxx
' xxxxxxxxxx
Function IsFileOpen(ByVal impFileName As String) As Boolean
    Dim wb As Workbook
    IsFileOpen = False
    '引数のファイル名を、現在開いているファイル名と比較
    For Each wb In Workbooks
        If wb.Name = GetFileName(impFileName) Then
            IsFileOpen = True
            Exit Function
        End If
    Next wb
End Function

'*--- old退避
' 指定ブックを同パスのoldフォルダにタイムスタンプを付与して移動する
Function MoveToOld(ByVal impTargetFile As String)
    Dim FromPath    As String
    Dim OldPath     As String
    Dim OldFile     As String
    
    FromPath = GetDirectory(impTargetFile)
    
    OldPath = CreateFolder(FromPath, "_old", True)
    OldFile = EditUniqueName(OldPath, GetFileName(impTargetFile), "_" & Format(Now, "yyyyMMdd_HHmmss"))
    
    Name impTargetFile As JoinPath(OldPath, OldFile)
    
End Function

'*--- クリップボードにコピー
'クリップボードへ文字列を送信
Sub SetClipboard(ByVal aText As String)
  With CreateObject("Forms.TextBox.1")
    .MultiLine = True
    .text = aText
    .SelStart = 0
    .SelLength = .TextLength
    .Copy
  End With
End Sub

'クリップボードの文字列を取得
Function GetClipboard() As String
  With CreateObject("Forms.TextBox.1")
    .MultiLine = True
    If .CanPaste = True Then .Paste
    GetClipboard = .text
  End With
End Function

'*--- ユーザーローカルパス取得
' 引数PathTypeに応じたユーザーローカルパスを返す
Function GetUserLocalPath(ByVal PathType As String) As String
    
    Select Case PathType
        '0:ユーザーローカル
        Case 1
            GetUserLocalPath = Environ("UserProfile")
        '1:デスクトップ
        Case 1
            GetUserLocalPath = Environ("UserProfile") & Application.PathSeparator & "Desktop"
        '2:ダウンロード
        Case 2
            GetUserLocalPath = Environ("UserProfile") & Application.PathSeparator & "Downloads"
        '3:ドキュメント
        Case 3
            GetUserLocalPath = Environ("UserProfile") & Application.PathSeparator & "Documents"
        '4:ピクチャ
        Case 4
            GetUserLocalPath = Environ("UserProfile") & Application.PathSeparator & "Pictures"
    End If
        
End Function

'*--- 最下行取得
' 指定列の最下行の行数を取得
Function GetEndRow(impWs As Worksheet, impCol As Long) As Long
    GetEndRow = impWs.Cells(impWs.Rows.count, impCol).End(xlUp).Row
End Function

'*--- 最終列取得
' 指定行の最終列の列数を取得
Function GetEndCol(impWs As Worksheet, impRow As Long) As Long
    GetEndCol = impWs.Cells(impRow, impWs.Columns.count).End(xlToLeft).Column
End Function

'*--- パス結合
' Join-Pathのように区切り文字の有無に関わらず、パスを結合
Function JoinPath(ByVal impParent As String, _
                  ByVal impChild As String _
                  ) As String
    If Right(impParent, 1) = Application.PathSeparator Then
        JoinPath = impParent & impChild
    Else
        JoinPath = impParent & Application.PathSeparator & impChild
    End If
End Function

'*--- 先頭の指定文字列を除去
Public Function RemPrefix(ByVal impText As String, _
                          ByVal impPrefix As String _
                          ) As String
    RemPrefix = impText
    If Len(impPrefix) = 0 Then Exit Function
    If Left$(impText, Len(impPrefix)) = impPrefix Then
        RemPrefix = Mid$(impText, Len(impPrefix) + 1)
    End If
End Function

'*--- 末尾の指定文字列を除去
Public Function RemSuffix(ByVal impText As String, _
                          ByVal impSuffix As String _
                          ) As String
    RemSuffix = impText
    If Len(impSuffix) = 0 Then Exit Function
    If Right$(impText, Len(impSuffix)) = impSuffix Then
        RemSuffix = Left$(impText, Len(impText) - Len(impSuffix))
    End If
End Function

'*--- アルファベット→数字変換
Public Function ChgAlphaToNum(ByVal ImpAlpha As String) As Long
    Dim i           As Long
    Dim result      As Long
    Dim charCode        As Long

    ImpAlpha = UCase$(ImpAlpha)

    For i = 1 To Len(ImpAlpha)
    
        charCode = Asc(Mid$(ImpAlpha, i, 1)) - Asc("A") + 1
        
        If charCode < 1 Or charCode > 26 Then
            Err.Raise 5, , "列名が不正です。"
        End If

        result = result * 26 + charCode
        
        If result > 16384 Then
            Err.Raise 5, , "Excelの最大列数を超えています。"
        End If

    Next i

    If result = 0 Then
        Err.Raise 5, , "列名が空です。"
    End If

    ChgAlphaToNum = result

End Function

'*--- 数字 → アルファベット
Public Function ChgNumToAlpha(ByVal impNum As Long) As String
    Dim result  As String
    Dim num     As Long

    If impNum < 1 Or impNum > 16384 Then
        Err.Raise 5, , "列番号が不正です。"
    End If

    num = impNum

    Do While num > 0

        num = num - 1

        result = Chr$(65 + (num Mod 26)) & result

        num = num \ 26

    Loop

    ChgNumToAlpha = result

End Function

'*--- 年度取得
' xxxxxxxxxx
' xxxxxxxxxx
Function GetJpYYYY(ByVal imp01 As String, _
                    ByVal imp02 As Long, _
                    Optional ByRef exp02) As Boolean

End Function

'*--- ステータスバーにメッセージ設定
' xxxxxxxxxx
' xxxxxxxxxx
Function SetStsBarMsg(ByVal impMsg As String, _
                      Optional ByVal impSec As Double)
    Dim StartTime, IntervalTime As Double
    
    '間隔時間セット
    If impSec = 0 Then
        IntervalTime = 3
    Else
        IntervalTime = impSec
    End If
    
    'ステータスバーにメッセージセット
    Application.StatusBar = impMsg
    
    '指定時間だけメッセージ表示
    StartTime = Timer
    Do While Timer < StartTime + IntervalTime
        '他のExcel操作を許可
        DoEvents
    Loop
    
    'ステータスバーをデフォルトに戻す
    Application.StatusBar = False
    
End Function
    
'【参照設定の自動追加】
Public Function AddReferences(ByVal impWb As Workbook)
    Dim refs    As Object
    Dim ref     As Object
    Dim guid    As String
    Dim exists  As Boolean

    Set refs = impWb.VBProject.References

    '*--- Microsoft Forms 2.0 Object Library
    guid = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}"
    exists = False
    For Each ref In refs
        If StrComp(ref.guid, guid, vbTextCompare) = 0 Then
            exists = True
            Exit For
        End If
    Next ref

    If Not exists Then
        refs.AddFromGuid guid, 2, 0
    End If

    '*--- Microsoft Scripting Runtime
    guid = "{420B2830-E718-11CF-893D-00A0C9054228}"
    exists = False
    For Each ref In refs
        If StrComp(ref.guid, guid, vbTextCompare) = 0 Then
            exists = True
            Exit For
        End If
    Next ref

    If Not exists Then
        refs.AddFromGuid guid, 1, 0
    End If
    
End Function

'【配色設定】
' レイアウト ＞ 配色設定
Public Function ColorScheme()
    ' Office 2013 - 2022
    ActiveWorkbook.Theme.ThemeColorScheme.Load _
       "C:\Program Files\Microsoft Office\root\Document Themes 16\Theme Colors\Office 2013 - 2022.xml"
End Function

'【XXXXXXX】
' xxxxxxxxxx
' xxxxxxxxxx
Public Function fncTestXXX(ByVal imp01 As String, _
                          ByVal imp02 As Long, _
                         Optional ByRef exp02 _
                         ) As Boolean

End Function
