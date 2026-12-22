Attribute VB_Name = "modWrkCore"
Option Explicit

Public Const PJ_BASE_DIR As String = "C:\work\pj\"
Public Const BACKUP_DIR  As String = "C:\work\_backup\"

Public Function GetTable(ByVal ws As Worksheet, ByVal tblName As String) As ListObject
    On Error Resume Next
    Set GetTable = ws.ListObjects(tblName)
    On Error GoTo 0
End Function

Public Function GetColIndex(ByVal lo As ListObject, ByVal colName As String) As Long
    On Error Resume Next
    GetColIndex = lo.ListColumns(colName).Index
    On Error GoTo 0
End Function

Public Sub ApplySearchFilter( _
    ByVal ws As Worksheet, _
    ByVal tblName As String, _
    ByVal keyword As String, _
    Optional ByVal extraColName As String = "", _
    Optional ByVal extraColValue As String = "")

    Dim lo       As ListObject
    Dim keyIdx   As Long
    Dim extraIdx As Long
    Dim kw       As String

    Set lo = GetTable(ws, tblName)
    If lo Is Nothing Then Exit Sub

    If lo.AutoFilter Is Nothing Then
        lo.Range.AutoFilter
    Else
        lo.AutoFilter.ShowAllData
    End If

    kw = Trim$(keyword)
    If kw <> "" Then
        keyIdx = GetColIndex(lo, "_SearchKey")
        If keyIdx > 0 Then
            lo.Range.AutoFilter Field:=keyIdx, Criteria1:="*" & kw & "*"
        End If
    End If

    If extraColName <> "" And Trim$(extraColValue) <> "" Then
        extraIdx = GetColIndex(lo, extraColName)
        If extraIdx > 0 Then
            lo.Range.AutoFilter Field:=extraIdx, Criteria1:=Trim$(extraColValue)
        End If
    End If
End Sub

Public Sub OpenOrCreateFuncFolder(ByVal funcId As String)
    Dim fid       As String
    Dim targetDir As String

    fid = Trim$(funcId)
    If fid = "" Then Exit Sub

    If StrComp(fid, "COMMON", vbTextCompare) = 0 Then
        targetDir = PJ_BASE_DIR & "_common"
    Else
        targetDir = PJ_BASE_DIR & fid
    End If

    If Dir(targetDir, vbDirectory) = "" Then
        If MsgBox("フォルダが存在しません。作成して開きますか？" & vbCrLf & targetDir, _
                  vbQuestion + vbYesNo, "フォルダ作成確認") <> vbYes Then
            Exit Sub
        End If
        EnsureFolderExists targetDir
    End If

    Shell "explorer.exe """ & targetDir & """", vbNormalFocus
End Sub

Public Sub EnsureFolderExists(ByVal folderPath As String)
    Dim parts() As String
    Dim curPath As String
    Dim i       As Long

    If folderPath = "" Then Exit Sub
    If Dir(folderPath, vbDirectory) <> "" Then Exit Sub

    parts = Split(folderPath, "\")
    curPath = parts(0)
    For i = 1 To UBound(parts)
        If parts(i) <> "" Then
            curPath = curPath & "\" & parts(i)
            If Dir(curPath, vbDirectory) = "" Then
                MkDir curPath
            End If
        End If
    Next i
End Sub

Public Sub HandleTaskDoubleClick(ByVal ws As Worksheet, ByVal Target As Range, ByRef Cancel As Boolean)
    Dim lo      As ListObject
    Dim colId   As Long
    Dim colFunc As Long

    If Target.CountLarge > 1 Then Exit Sub

    If Not Intersect(Target, ws.Range("B1:D1")) Is Nothing Then
        Cancel = True
        modWrkActions.RunActiveSheetSearch
        Exit Sub
    End If

    Select Case Target.Address(False, False)
        Case "F1": Cancel = True: FilterTaskByKpi ws, "open": Exit Sub
        Case "H1": Cancel = True: FilterTaskByKpi ws, "mine": Exit Sub
        Case "F2": Cancel = True: FilterTaskByKpi ws, "wait": Exit Sub
        Case "H2": Cancel = True: FilterTaskByKpi ws, "overdue": Exit Sub
    End Select

    Set lo = GetTable(ws, "tblTask")
    If lo Is Nothing Or lo.DataBodyRange Is Nothing Then Exit Sub
    If Intersect(Target, lo.DataBodyRange) Is Nothing Then Exit Sub

    colId = GetColIndex(lo, "ID")
    colFunc = GetColIndex(lo, "機能ID")

    If Target.Column = lo.Range.Columns(colId).Column Then
        Cancel = True
        modWrkActions.ToggleTaskDone
    ElseIf Target.Column = lo.Range.Columns(colFunc).Column Then
        Cancel = True
        OpenOrCreateFuncFolder CStr(Target.Value)
    End If
End Sub

Public Sub HandleMemoDoubleClick(ByVal ws As Worksheet, ByVal Target As Range, ByRef Cancel As Boolean)
    Dim lo      As ListObject
    Dim colFunc As Long

    If Target.CountLarge > 1 Then Exit Sub

    If Not Intersect(Target, ws.Range("B1:D1")) Is Nothing Then
        Cancel = True
        modWrkActions.RunActiveSheetSearch
        Exit Sub
    End If

    Set lo = GetTable(ws, "tblMemo")
    If lo Is Nothing Or lo.DataBodyRange Is Nothing Then Exit Sub
    If Intersect(Target, lo.DataBodyRange) Is Nothing Then Exit Sub

    colFunc = GetColIndex(lo, "機能ID")
    If Target.Column = lo.Range.Columns(colFunc).Column Then
        Cancel = True
        OpenOrCreateFuncFolder CStr(Target.Value)
    End If
End Sub

Public Sub HandleFuncDoubleClick(ByVal ws As Worksheet, ByVal Target As Range, ByRef Cancel As Boolean)
    Dim lo      As ListObject
    Dim colFunc As Long

    If Target.CountLarge > 1 Then Exit Sub

    If Target.Address(False, False) = "B1" Then
        Cancel = True
        modWrkActions.RunActiveSheetSearch
        Exit Sub
    End If

    Set lo = GetTable(ws, "tblFunc")
    If lo Is Nothing Or lo.DataBodyRange Is Nothing Then Exit Sub
    If Intersect(Target, lo.DataBodyRange) Is Nothing Then Exit Sub

    colFunc = GetColIndex(lo, "機能ID")
    If Target.Column = lo.Range.Columns(colFunc).Column Then
        Cancel = True
        OpenOrCreateFuncFolder CStr(Target.Value)
    End If
End Sub

Public Sub HandleSimpleSearchDoubleClick(ByVal ws As Worksheet, ByVal Target As Range, ByRef Cancel As Boolean)
    If Target.CountLarge > 1 Then Exit Sub
    If Not Intersect(Target, ws.Range("B1:C1")) Is Nothing Then
        Cancel = True
        modWrkActions.RunActiveSheetSearch
    End If
End Sub

Private Sub FilterTaskByKpi(ByVal ws As Worksheet, ByVal mode As String)
    Dim lo      As ListObject
    Dim colSt   As Long
    Dim colBall As Long
    Dim colDue  As Long

    Set lo = GetTable(ws, "tblTask")
    If lo Is Nothing Then Exit Sub

    If lo.AutoFilter Is Nothing Then
        lo.Range.AutoFilter
    Else
        lo.AutoFilter.ShowAllData
    End If

    colSt = GetColIndex(lo, "ステータス")
    colBall = GetColIndex(lo, "ボール")
    colDue = GetColIndex(lo, "期限")

    Select Case mode
        Case "open"
            lo.Range.AutoFilter Field:=colSt, Criteria1:="<>完了"
        Case "mine"
            lo.Range.AutoFilter Field:=colSt, Criteria1:="<>完了"
            lo.Range.AutoFilter Field:=colBall, Criteria1:="自分"
        Case "wait"
            lo.Range.AutoFilter Field:=colSt, Criteria1:="<>完了"
            lo.Range.AutoFilter Field:=colBall, Criteria1:="<>自分"
        Case "overdue"
            lo.Range.AutoFilter Field:=colSt, Criteria1:="<>完了"
            lo.Range.AutoFilter Field:=colDue, Criteria1:="<=" & CLng(Date), Operator:=xlAnd, Criteria2:="<>"
    End Select
End Sub
