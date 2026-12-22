Attribute VB_Name = "modOperateBas"
Option Explicit

'****************************************************************************************
'【basエクスポート】
'****************************************************************************************
Function ExportBas(ByVal expTargetWb As Workbook, _
                   ByVal expPath As String, _
                   ByVal expModName As String, _
                   Optional ByVal excludeWords As String = "" _
                   ) As Long

    Dim vbComp      As Object
    Dim fileName    As String
    Dim targetName  As String
    Dim tmpFullPath As String
    Dim exportCount As Long

    For Each vbComp In expTargetWb.VBProject.VBComponents

        '*--- モジュールの種類によって拡張子を設定
        Select Case vbComp.Type
            Case 1  '標準モジュール
                fileName = vbComp.Name & ".bas"
                targetName = LCase$(expModName) & ".bas"
            Case 2  'クラスモジュール
                fileName = vbComp.Name & ".cls"
                targetName = LCase$(expModName) & ".cls"
            Case Else
                fileName = ""
                targetName = LCase$(expModName)
        End Select

        '*--- 除外文言を含むモジュールは対象外にする
        If Len(fileName) > 0 Then
            If IsExcludedName(vbComp.Name, excludeWords) Then
                fileName = ""
            End If
        End If

        '*--- 一致するモジュールをエクスポート
        If Len(fileName) > 0 Then
            If LCase$(fileName) Like targetName Then
                tmpFullPath = JoinPath(expPath, fileName)
                
                '*--- 同名ファイルはold退避
                If Len(Dir$(tmpFullPath)) > 0 Then
                    MoveToOld (tmpFullPath)
                End If

                '*--- エクスポート
                vbComp.Export tmpFullPath
                exportCount = exportCount + 1
            End If
        End If

    Next vbComp

    '*--- エクスポートしたファイル数を返す
    ExportBas = exportCount

End Function

'****************************************************************************************
'【basインポート】
'****************************************************************************************
Function ImportBas(ByVal impTargetWb As Workbook, _
                   ByVal impPath As String, _
                   ByVal impFileName As String, _
                   Optional ByVal excludeWords As String = "" _
                   ) As Long
    Dim basFile     As String
    Dim modName     As String
    Dim searchPath  As String
    Dim importCount As Long

    '*--- 一致するBASファイルを順番にインポート
    ' 最初のbas
    basFile = Dir$(JoinPath(impPath, impFileName), vbNormal)
    Do While Len(basFile) > 0
        If Right(basFile, "4") = ".bas" Or Right(basFile, "4") = ".cls" Then
            '*--- 除外文言を含むファイルは対象外にする
            modName = Left$(basFile, Len(basFile) - 4)
            If Not IsExcludedName(modName, excludeWords) Then
                impTargetWb.VBProject.VBComponents.Import JoinPath(impPath, basFile)
                importCount = importCount + 1
            End If
        End If
        ' 次のbasを検索
        basFile = Dir$()
    Loop

    '*--- インポートしたファイル数を返す
    ImportBas = importCount

End Function

'*--- 【除外対象判定】カンマ区切りの除外文言のいずれかに該当すればTrue
Private Function IsExcludedName(ByVal targetName As String, _
                                ByVal excludeWords As String _
                                ) As Boolean
    Dim words As Variant
    Dim w     As Variant
    Dim kw    As String

    If Len(excludeWords) = 0 Then Exit Function

    words = Split(excludeWords, ",")
    For Each w In words
        kw = Trim$(CStr(w))
        If Len(kw) > 0 Then
            If InStr(1, LCase$(targetName), LCase$(kw)) > 0 Then
                IsExcludedName = True
                Exit Function
            End If
        End If
    Next w

End Function

'****************************************************************************************
'【Bas一括エクスポート】
'****************************************************************************************
Private Sub subExportAllBas()
    Dim clsFixVal               As New clsFixedValue
    Dim CfgPath, CfgName        As String
    Dim WrkPath, WrkName        As String
    Dim ToPath                  As String
    Dim CfgBook, WrkBook        As Workbook
    Dim flgOpenCfg, flgOpenWrk  As Boolean
    Dim cntPsn, cntCfg, cntWrk  As Long
    
    '*--- 固定値取得
    CfgPath = clsFixVal.GetFixVal("Folder", "Config")   'C:\work\_config\excel
    CfgName = clsFixVal.GetFixVal("File", "Config")     'configuration.xlsm
    WrkPath = clsFixVal.GetFixVal("Folder", "Main")     'C:\work\tools
    WrkName = clsFixVal.GetFixVal("File", "Main")       'work.xlsm
    
    '*--- basファイル格納先
    ToPath = JoinPath(CfgPath, "bas")
     
    '*--- PERSONAL.xlsb
    cntPsn = ExportBas(ThisWorkbook, ToPath, "*")
    
    '*--- configuration.xlsm
    On Error Resume Next
    Set CfgBook = Workbooks(CfgName)
    If CfgBook Is Nothing Then
       Set CfgBook = Workbooks.Open(JoinPath(CfgPath, CfgName))
       flgOpenCfg = True
    End If
    On Error GoTo 0
    cntCfg = ExportBas(CfgBook, ToPath, "*Cfg*")
    If flgOpenCfg Then CfgBook.Close
    
    '*--- work.xlsm
    On Error Resume Next
    Set WrkBook = Workbooks(WrkName)
    If WrkBook Is Nothing Then
       Set WrkBook = Workbooks.Open(JoinPath(WrkPath, WrkName))
       flgOpenWrk = True
    End If
    On Error GoTo 0
    cntWrk = ExportBas(WrkBook, ToPath, "*Wrk*")
    If flgOpenWrk Then WrkBook.Close SaveChanges:=False
    
    MsgBox "主要ブックのモジュールをエクスポートしました。" & vbCrLf & _
    ThisWorkbook.Name & ": " & cntPsn & " 件" & vbCrLf & _
    CfgName & ": " & cntCfg & " 件" & vbCrLf & _
    WrkName & ": " & cntWrk & " 件", vbOKOnly + vbInformation
    
End Sub
