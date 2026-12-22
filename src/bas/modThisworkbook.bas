Attribute VB_Name = "modThisworkbook"
Option Explicit
'【Workbook_Open】
Private Sub Workbook_Open()

    '*--- ホットキー割当(Application.OnKey)
    Call subSetOnKey

    '*--- カスタムメニュー設定(Cell,Ply)
    Call subSetCustomMenu

End Sub

'【Workbook_BeforeClose】
Private Sub Workbook_BeforeClose(Cancel As Boolean)

    '*--- カスタムメニューリセット
    Call subResetCustomMenu

End Sub
