Attribute VB_Name = "modCfgThisWorkbook"
Option Explicit
'*--- 保存前処理
' A1揃え＆拡大縮小85%
Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
    Dim tmpws   As Worksheet
    Dim actSht  As String
    Dim rngFrom As Range
  
    actSht = ThisWorkbook.ActiveSheet.Name
    
    For Each tmpws In ThisWorkbook.Worksheets
        If tmpws.Visible = xlSheetVisible Then
            'A3揃え・85%
            tmpws.Activate
            tmpws.Cells(3, 1).Select
            ActiveWindow.Zoom = 85
            ActiveWindow.ScrollColumn = 1
            ActiveWindow.ScrollRow = 1
        
            'PERSONAL.xlsb同期
            If tmpws.Name <> "exportedUI" Then
                Set rngFrom = tmpws.Range("A2").CurrentRegion
                With Workbooks("PERSONAL.XLSB").Worksheets(tmpws.Name)
                  .Cells.Clear
                  .Range("A1").Resize(rngFrom.Rows.count, rngFrom.Columns.count).Value = rngFrom.Value
                End With
                End If
        End If
    Next
    
    '先頭シートを選択
    ThisWorkbook.Worksheets(actSht).Activate
    
End Sub
