Attribute VB_Name = "modCfgOperateBas"
Option Explicit

'****************************************************************************************
'【basインポート】
'****************************************************************************************
Function ImportBas(ByVal impTargetWb As Workbook, _
                   ByVal impPath As String, _
                   ByVal impFileName As String _
                   ) As Long
    Dim basFile     As String
    Dim searchPath  As String
    Dim importCount As Long

    '*--- 一致するBASファイルを順番にインポート
    ' 最初のbas
    basFile = Dir$(JoinPath(impPath, impFileName), vbNormal)
    Do While Len(basFile) > 0
        If Right(basFile, "4") = ".bas" Or Right(basFile, "4") = ".cls" Then
            impTargetWb.VBProject.VBComponents.Import JoinPath(impPath, basFile)
            importCount = importCount + 1
        End If
        ' 次のbasを検索
        basFile = Dir$()
    Loop

    '*--- インポートしたファイル数を返す
    ImportBas = importCount
    
End Function

'****************************************************************************************
'【basエクスポート】
'****************************************************************************************
Function ExportBas(ByVal expTargetWb As Workbook, _
                   ByVal expPath As String, _
                   ByVal expFileName As String _
                   ) As Long

    Dim vbComp      As Object
    Dim fileName    As String
    Dim tmpFullPath As String
    Dim exportCount As Long

    For Each vbComp In expTargetWb.VBProject.VBComponents

        '*--- モジュールの種類によって拡張子を設定
        Select Case vbComp.Type
            Case 1  '標準モジュール
                fileName = vbComp.Name & ".bas"
            Case 2  'クラスモジュール
                fileName = vbComp.Name & ".cls"
            Case Else
                fileName = ""
        End Select

        '*--- 一致するモジュールをエクスポート
        If Len(fileName) > 0 Then
            If LCase$(fileName) Like LCase$(expFileName) Then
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
