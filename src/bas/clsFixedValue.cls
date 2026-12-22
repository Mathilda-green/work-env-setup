VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsFixedValue"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'【プロパティ】
Private mdicFixVal          As New Scripting.Dictionary
Private marrHeader(1 To 9)  As Variant
Private mstrMainFile        As String
Private mmb                 As Workbook
Private mstrFixValSh        As String
'Private mstrErrMsg         As String

'【Set/Getメソッド】
'*--- メインファイル取得
Public Property Get MainFile() As Workbook
    Set MainFile = mmb
End Property

'*--- コンストラクタ
Private Sub Class_Initialize()
    Dim i                   As Long
    Dim strKeys             As String
    Dim arrFixVal           As Variant
    Dim arrItems(1 To 4)    As String
        
    'PERSPNAL.xlsbから固定値を取得する（配列に退避）
    arrFixVal = Workbooks("PERSONAL.xlsb").Worksheets("FixedValue").Range("A1").CurrentRegion.Value
    
    '配列に対比した固定値を辞書型に格納する（キーは4つ結合）
    For i = 1 To UBound(arrFixVal, 2)
        marrHeader(i) = arrFixVal(1, i)
    Next i
    
    For i = 2 To UBound(arrFixVal, 1)
        'キー1～4を結合して一つの一意のキーにする
        strKeys = arrFixVal(i, 1) & "/" & _
                  arrFixVal(i, 2) & "/" & _
                  arrFixVal(i, 3) & "/" & _
                  arrFixVal(i, 4)
        '値1～4を配列として格納する
        arrItems(1) = arrFixVal(i, 5)
        arrItems(2) = arrFixVal(i, 6)
        arrItems(3) = arrFixVal(i, 7)
        arrItems(4) = arrFixVal(i, 8)
        mdicFixVal.Add strKeys, arrItems
    Next i
    
    'メインファイル、管理シートの名称を取得
    mstrMainFile = GetFixVal("File", "Main")
    mstrFixValSh = GetFixVal("Sheet", "FixedValue")

End Sub

'*--- メソッド
' 固定値(単一値)
Public Function GetFixVal(ByVal impKey1 As String, _
                          Optional ByVal impKey2 As String = "", _
                          Optional ByVal impKey3 As String = "", _
                          Optional ByVal impKey4 As String = "" _
                          ) As Variant
    Dim strKeys     As String
    Dim arrFixVal   As Variant
    On Error GoTo Err_GetFixVal
    
    strKeys = impKey1 & "/" & impKey2 & "/" & impKey3 & "/" & impKey4
    arrFixVal = mdicFixVal.Item(strKeys)
    GetFixVal = arrFixVal(1)
    Exit Function
    
Err_GetFixVal:
'    mstrErrMsg = "固定値(単一値)取得エラー" & vbCrLf & Err.Description
End Function

' 固定値(複数値)
Public Function GetFixRng(ByVal impKey1 As String, _
                          Optional ByVal impKey2 As String = "", _
                          Optional ByVal impKey3 As String = "", _
                          Optional ByVal impKey4 As String = "" _
                          ) As Variant
    Dim strKeys   As String
    Dim arrFixVal As Variant
    On Error GoTo Err_GetFixVal
    
    strKeys = impKey1 & "/" & impKey2 & "/" & impKey3 & "/" & impKey4
    arrFixVal = mdicFixVal.Item(strKeys)
    GetFixRng = arrFixVal
    Exit Function
    
Err_GetFixVal:
'    mstrErrMsg = "固定値(複数値)取得エラー" & vbCrLf & Err.Description
End Function

' 固定値(複数行)
Public Function GetFixTbl(ByVal impKey1 As String, _
                          Optional ByVal impKey2 As String = "", _
                          Optional ByVal impKey3 As String = "", _
                          Optional ByVal impKey4 As String = "" _
                          ) As Object
    Dim strKeys     As String
    Dim arrFixVal   As Variant
    Dim tmpKey      As Variant
    Dim NewKey      As Variant
    Dim result      As Object
    On Error GoTo Err_GetFixVal
        
    '一時格納用の配列
    Set result = CreateObject("Scripting.Dictionary")

    '指定していないキーは「*」を設定
    strKeys = impKey1
    If impKey2 <> "" Then
        strKeys = strKeys & "/" & impKey2
    Else
        strKeys = strKeys & "/" & "*"
    End If
    If impKey3 <> "" Then
        strKeys = strKeys & "/" & impKey3
    Else
        strKeys = strKeys & "/" & "*"
    End If
    If impKey4 <> "" Then
        strKeys = strKeys & "/" & impKey4
    Else
        strKeys = strKeys & "/" & "*"
    End If
    
    'キー部分一致検索
    For Each tmpKey In mdicFixVal.Keys
        If CStr(tmpKey) Like strKeys Then
            result.Add tmpKey, mdicFixVal.Item(tmpKey)
        End If
    Next tmpKey
    
    Set GetFixTbl = result
    Exit Function
    
Err_GetFixVal:
'    mstrErrMsg = "固定値(複数行)取得エラー" & vbCrLf & Err.Description
End Function
