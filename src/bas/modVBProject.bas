Attribute VB_Name = "modVBProject"
Option Explicit

'モジュール作成
Private Sub subVBProject001()
    Dim objVBC As Object
    Set objVBC = ThisWorkbook.VBProject.VBComponents.Add(1)
    objVBC.Name = "test001"
End Sub

'モジュール削除
'モジュールの解放はマクロ終了まで反映されない場合があるため、
'同名モジュールの再作成に影響が出ないよう、モジュール名を変更してから削除する必要あり
Private Sub subVBProject002()
    Dim objVBC As Object
    On Error Resume Next
    
    Set objVBC = ThisWorkbook.VBProject.VBComponents("test001")
    Call ThisWorkbook.VBProject.VBComponents.Remove(objVBC)
End Sub

'ソースコードの挿入
Private Sub subVBProject003()
    Dim objVBC As Object
    
    Set objVBC = ThisWorkbook.VBProject.VBComponents("test001")
    objVBC.CodeModule.InsertLines objVBC.CodeModule.CountOfLines + 1, "Dim strTmp      as String"
    
    With ThisWorkbook.VBProject.VBComponents("test001").CodeModule
        .InsertLines .CountOfLines + 1, "Dim strTmp      as String"
    End With
    
End Sub

'Moduleを作成し、コード挿入
Private Sub subCreateModule()
    Dim objVBC As Object
    
    '既存Module削除
    On Error Resume Next
    Set objVBC = ThisWorkbook.VBProject.VBComponents("mdlSetInitialUI")
    objVBC.Name = objVBC.Name & "_dlt"
    Call ThisWorkbook.VBProject.VBComponents.Remove(objVBC)
    On Error GoTo 0
    
    'VBComponentオブジェクト生成
    Set objVBC = ThisWorkbook.VBProject.VBComponents.Add(1)
    'Module作成
    objVBC.Name = "mdlSetInitialUI"
    'コード挿入
    With objVBC.CodeModule
        .InsertLines .CountOfLines + 1, "'【呼出関数】管理シートへ初期値セット"
        .InsertLines .CountOfLines + 1, "Private Function fncSetInitialUI() As Variant"
        .InsertLines .CountOfLines + 1, "    Dim clsFixVal                   As New clsFixedValue"
        .InsertLines .CountOfLines + 1, "    Dim wb                          As Workbook"
        .InsertLines .CountOfLines + 1, ""
        .InsertLines .CountOfLines + 1, ""
        .InsertLines .CountOfLines + 1, ""
        .InsertLines .CountOfLines + 1, ""
        .InsertLines .CountOfLines + 1, ""
        .InsertLines .CountOfLines + 1, "End Function"
    End With

End Sub

'【プロシージャコピー】
' 指定ブックのプロシージャをコピーする
Public Sub subCopyProcedure(ByVal wb As Workbook, _
                            ByVal procName As String, _
                            ByVal srcModuleName As String, _
                            ByVal dstModuleName As String)
    Dim srcMod      As Object
    Dim dstMod      As Object
    Dim startLine   As Long
    Dim lineCount   As Long
    Dim code        As String

    'コピー元
    Set srcMod = wb.VBProject.VBComponents(srcModuleName).CodeModule
    'コピー先
    Set dstMod = wb.VBProject.VBComponents(dstModuleName).CodeModule

    'コピー元プロシージャの位置を取得
    startLine = srcMod.ProcStartLine(procName, 0)
    lineCount = srcMod.ProcCountLines(procName, 0)

    'プロシージャ全体を取得
    code = srcMod.Lines(startLine, lineCount)

    'コピー先に同名プロシージャがあれば削除
    On Error Resume Next
    startLine = dstMod.ProcStartLine(procName, 0)
    lineCount = dstMod.ProcCountLines(procName, 0)

    If Err.Number = 0 Then
        dstMod.DeleteLines startLine, lineCount
    End If

    Err.Clear
    On Error GoTo 0

    'プロシージャを追加
    dstMod.InsertLines dstMod.CountOfLines + 1, vbCrLf & code

End Sub
