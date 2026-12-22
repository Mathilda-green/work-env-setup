Attribute VB_Name = "modWrkActions"
Option Explicit

Public Sub RegisterShortcuts()
    Application.OnKey "^+m", "modWrkActions.AddNewMemo"
    Application.OnKey "^+t", "modWrkActions.AddNewTask"
    Application.OnKey "^+d", "modWrkActions.ToggleTaskDone"
    Application.OnKey "^+f", "modWrkActions.RunActiveSheetSearch"
End Sub

Public Sub UnregisterShortcuts()
    Application.OnKey "^+m"
    Application.OnKey "^+t"
    Application.OnKey "^+d"
    Application.OnKey "^+f"
End Sub

Public Sub AddNewTask()
    Dim ws     As Worksheet
    Dim lo     As ListObject
    Dim lr     As ListRow
    Dim nextNo As Long

    Set ws = ThisWorkbook.Worksheets("Task")
    Set lo = modWrkCore.GetTable(ws, "tblTask")
    If lo Is Nothing Then Exit Sub

    ws.Activate
    If Not lo.AutoFilter Is Nothing Then
        If lo.AutoFilter.FilterMode Then lo.AutoFilter.ShowAllData
    End If

    nextNo = GetNextTaskNumber(lo)
    Set lr = AddOrReuseEmptyRow(lo, modWrkCore.GetColIndex(lo, "タスク内容"))

    lr.Range(1, modWrkCore.GetColIndex(lo, "ID")).Value = "T-" & Format$(nextNo, "000")
    lr.Range(1, modWrkCore.GetColIndex(lo, "ステータス")).Value = "未着手"
    lr.Range(1, modWrkCore.GetColIndex(lo, "ボール")).Value = "自分"
    lr.Range(1, modWrkCore.GetColIndex(lo, "優先")).Value = "中"
    lr.Range(1, modWrkCore.GetColIndex(lo, "登録日")).Value = Date
    lr.Range(1, modWrkCore.GetColIndex(lo, "タスク内容")).Select
End Sub

Public Sub AddNewMemo()
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim lr As ListRow

    Set ws = ThisWorkbook.Worksheets("Memo")
    Set lo = modWrkCore.GetTable(ws, "tblMemo")
    If lo Is Nothing Then Exit Sub

    ws.Activate
    If Not lo.AutoFilter Is Nothing Then
        If lo.AutoFilter.FilterMode Then lo.AutoFilter.ShowAllData
    End If

    Set lr = AddOrReuseEmptyRow(lo, modWrkCore.GetColIndex(lo, "タイトル"))
    lr.Range(1, modWrkCore.GetColIndex(lo, "日時")).Value = Now
    lr.Range(1, modWrkCore.GetColIndex(lo, "タグ")).Value = "MTG"
    lr.Range(1, modWrkCore.GetColIndex(lo, "タイトル")).Select
End Sub

Public Sub AddNewGlossary()
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim lr As ListRow

    Set ws = ThisWorkbook.Worksheets("Glossary")
    Set lo = modWrkCore.GetTable(ws, "tblGlossary")
    If lo Is Nothing Then Exit Sub

    ws.Activate
    If Not lo.AutoFilter Is Nothing Then
        If lo.AutoFilter.FilterMode Then lo.AutoFilter.ShowAllData
    End If

    Set lr = AddOrReuseEmptyRow(lo, modWrkCore.GetColIndex(lo, "用語"))
    lr.Range(1, modWrkCore.GetColIndex(lo, "区分")).Value = "PJ固有"
    lr.Range(1, modWrkCore.GetColIndex(lo, "モジュール")).Value = "共通"
    lr.Range(1, modWrkCore.GetColIndex(lo, "用語")).Select
End Sub

Public Sub AddNewFunc()
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim lr As ListRow

    Set ws = ThisWorkbook.Worksheets("Func")
    Set lo = modWrkCore.GetTable(ws, "tblFunc")
    If lo Is Nothing Then Exit Sub

    ws.Activate
    If Not lo.AutoFilter Is Nothing Then
        If lo.AutoFilter.FilterMode Then lo.AutoFilter.ShowAllData
    End If

    Set lr = AddOrReuseEmptyRow(lo, modWrkCore.GetColIndex(lo, "機能ID"))
    lr.Range(1, modWrkCore.GetColIndex(lo, "フェーズ")).Value = "要件確認"
    lr.Range(1, modWrkCore.GetColIndex(lo, "機能ID")).Select
End Sub

Public Sub ToggleTaskDone()
    Dim ws        As Worksheet
    Dim lo        As ListObject
    Dim rowOffset As Long
    Dim stCell    As Range
    Dim doneCell  As Range

    Set ws = ThisWorkbook.Worksheets("Task")
    If ActiveSheet.Name <> ws.Name Then
        MsgBox "Taskシートで対象行を選択してから実行してください。", vbInformation
        Exit Sub
    End If

    Set lo = modWrkCore.GetTable(ws, "tblTask")
    If lo Is Nothing Or lo.DataBodyRange Is Nothing Then Exit Sub
    If Intersect(ActiveCell, lo.DataBodyRange) Is Nothing Then
        MsgBox "タスク行内のセルを選択してください。", vbInformation
        Exit Sub
    End If

    rowOffset = ActiveCell.Row - lo.DataBodyRange.Row + 1
    Set stCell = lo.DataBodyRange.Cells(rowOffset, modWrkCore.GetColIndex(lo, "ステータス"))
    Set doneCell = lo.DataBodyRange.Cells(rowOffset, modWrkCore.GetColIndex(lo, "完了日"))

    If CStr(stCell.Value) = "完了" Then
        stCell.Value = "進行中"
        doneCell.ClearContents
    Else
        stCell.Value = "完了"
        doneCell.Value = Date
    End If
End Sub

Public Sub RunActiveSheetSearch()
    Dim ws As Worksheet

    Set ws = ActiveSheet

    Select Case ws.Name
        Case "Task"
            modWrkCore.ApplySearchFilter ws, "tblTask", CStr(ws.Range("B1").Value), "機能ID", CStr(ws.Range("D1").Value)
        Case "Memo"
            modWrkCore.ApplySearchFilter ws, "tblMemo", CStr(ws.Range("B1").Value), "タグ", CStr(ws.Range("D1").Value)
        Case "Glossary"
            modWrkCore.ApplySearchFilter ws, "tblGlossary", CStr(ws.Range("B1").Value), "区分", CStr(ws.Range("C1").Value)
        Case "Func"
            modWrkCore.ApplySearchFilter ws, "tblFunc", CStr(ws.Range("B1").Value)
    End Select
End Sub

Public Sub ToggleHideDoneTasks()
    Dim ws    As Worksheet
    Dim lo    As ListObject
    Dim colSt As Long

    Set ws = ThisWorkbook.Worksheets("Task")
    Set lo = modWrkCore.GetTable(ws, "tblTask")
    If lo Is Nothing Then Exit Sub

    colSt = modWrkCore.GetColIndex(lo, "ステータス")
    If lo.AutoFilter Is Nothing Then lo.Range.AutoFilter

    If lo.AutoFilter.Filters(colSt).On Then
        lo.Range.AutoFilter Field:=colSt
    Else
        lo.Range.AutoFilter Field:=colSt, Criteria1:="<>完了"
    End If
End Sub

Public Sub ResetTaskFilters()
    Dim ws As Worksheet
    Dim lo As ListObject

    Set ws = ThisWorkbook.Worksheets("Task")
    ws.Range("B1:C1").ClearContents
    ws.Range("D1").ClearContents

    Set lo = modWrkCore.GetTable(ws, "tblTask")
    If lo Is Nothing Then Exit Sub
    If Not lo.AutoFilter Is Nothing Then
        If lo.AutoFilter.FilterMode Then lo.AutoFilter.ShowAllData
    End If
End Sub

Public Sub ClearScratchSheet()
    Dim ws  As Worksheet
    Dim shp As Shape

    Set ws = ThisWorkbook.Worksheets("Scratch")
    If MsgBox("Scratchシートの入力内容・罫線・画像・図形をすべてクリアしますか？", _
              vbQuestion + vbYesNo + vbDefaultButton2, "Scratch初期化") <> vbYes Then
        Exit Sub
    End If

    ws.Rows("2:" & ws.Rows.count).Clear

    For Each shp In ws.Shapes
        If shp.Name <> "btnClearScratch" Then
            shp.Delete
        End If
    Next shp
End Sub

Public Sub ArchiveCompletedTasks()
    Dim wsTask  As Worksheet
    Dim wsArc   As Worksheet
    Dim lo      As ListObject
    Dim i       As Long
    Dim nextRow As Long
    Dim moved   As Long
    Dim colSt   As Long

    Set wsTask = ThisWorkbook.Worksheets("Task")
    Set wsArc = ThisWorkbook.Worksheets("_Archive")
    Set lo = modWrkCore.GetTable(wsTask, "tblTask")
    If lo Is Nothing Or lo.DataBodyRange Is Nothing Then Exit Sub

    If Not lo.AutoFilter Is Nothing Then
        If lo.AutoFilter.FilterMode Then lo.AutoFilter.ShowAllData
    End If

    colSt = modWrkCore.GetColIndex(lo, "ステータス")
    nextRow = wsArc.Cells(wsArc.Rows.count, 1).End(xlUp).Row + 1

    For i = lo.ListRows.count To 1 Step -1
        If CStr(lo.ListRows(i).Range(1, colSt).Value) = "完了" Then
            wsArc.Cells(nextRow, 1).Value = Date
            wsArc.Range(wsArc.Cells(nextRow, 2), wsArc.Cells(nextRow, 12)).Value = _
                lo.ListRows(i).Range.Resize(1, 11).Value
            lo.ListRows(i).Delete
            nextRow = nextRow + 1
            moved = moved + 1
        End If
    Next i

    MsgBox moved & " 件の完了タスクを _Archive シートへ退避しました。", vbInformation
End Sub

Public Sub BackupWorkFile()
    Dim dstPath As String

    modWrkCore.EnsureFolderExists modWrkCore.BACKUP_DIR
    dstPath = modWrkCore.BACKUP_DIR & Format$(Now, "yyyymmdd_hhnn") & "_work.xlsm"
    ThisWorkbook.SaveCopyAs dstPath

    MsgBox "バックアップを保存しました。" & vbCrLf & dstPath, vbInformation
End Sub

Private Function AddOrReuseEmptyRow(ByVal lo As ListObject, ByVal checkColIdx As Long) As ListRow
    If lo.ListRows.count = 1 Then
        If Trim$(CStr(lo.ListRows(1).Range(1, checkColIdx).Value)) = "" Then
            Set AddOrReuseEmptyRow = lo.ListRows(1)
            Exit Function
        End If
    End If
    Set AddOrReuseEmptyRow = lo.ListRows.Add
End Function

Private Function GetNextTaskNumber(ByVal lo As ListObject) As Long
    Dim i     As Long
    Dim colId As Long
    Dim v     As String
    Dim n     As Long
    Dim maxNo As Long

    colId = modWrkCore.GetColIndex(lo, "ID")
    If lo.DataBodyRange Is Nothing Or colId = 0 Then
        GetNextTaskNumber = 1
        Exit Function
    End If

    For i = 1 To lo.ListRows.count
        v = CStr(lo.ListRows(i).Range(1, colId).Value)
        If Left$(v, 2) = "T-" And IsNumeric(Mid$(v, 3)) Then
            n = CLng(Mid$(v, 3))
            If n > maxNo Then maxNo = n
        End If
    Next i
    GetNextTaskNumber = maxNo + 1
End Function
