Attribute VB_Name = "UserForm"
Option Explicit

Private Sub subCreateUserFrom()
    
    frmFileOpen2.Show vbModeless


End Sub

Public Sub CreateFileFormatForm()

    Dim vbComp As Object
    Dim frm As MSForms.UserForm

    '=================================================
    ' 1. UserForm を新規作成
    '=================================================
    Set vbComp = ActiveWorkbook.VBProject.VBComponents.Add(3) ' vbext_ct_MSForm　　'ComponentType:=
    vbComp.Name = "frmFileFormatSelect2"

    Set frm = vbComp.Designer

    '=================================================
    ' 2. UserForm 基本設定                                              ★ここの直接設定できる命令を探す
    '=================================================
    With frm
        .Properties("Height") = 300
        .Properties("Width") = 520
        .Properties("Caption") = "ファイル形式を選択"
    End With

    '=================================================
    ' 3. 固定長 OptionButton
    '=================================================
    Dim optFixed As Object
    Set optFixed = frm.Controls.Add("Forms.OptionButton.1", "optFixed")
    With optFixed
        .Caption = "固定長"
        .Left = 20
        .Top = 20
        .Value = True
        .Tag = "LengthType"
    End With

    ' 各桁数 Label
    Dim lblLength As Object
    Set lblLength = frm.Controls.Add("Forms.Label.1", "lblLength")
    With lblLength
        .Caption = "各桁数"
        .Left = 40
        .Top = 50
    End With

    ' 各桁数 TextBox
    Dim txtLength As Object
    Set txtLength = frm.Controls.Add("Forms.TextBox.1", "txtLength")
    With txtLength
        .Left = 100
        .Top = 46
        .Width = 360
        .Tag = "FixedLengthValue"
    End With

    '=================================================
    ' 4. 可変長 OptionButton
    '=================================================
    Dim optVariable As Object
    Set optVariable = frm.Controls.Add("Forms.OptionButton.1", "optVariable")
    With optVariable
        .Caption = "可変長"
        .Left = 20
        .Top = 80
        .Tag = "LengthType"
    End With

    '=================================================
    ' 5. 区切り文字 Frame
    '=================================================
    Dim frmDelimiter As Object
    Set frmDelimiter = frm.Controls.Add("Forms.Frame.1", "frmDelimiter")
    With frmDelimiter
        .Caption = "区切り文字"
        .Left = 40
        .Top = 110
        .Width = 420
        .Height = 80
    End With

    ' カンマ
    Dim optComma As Object
    Set optComma = frmDelimiter.Controls.Add("Forms.OptionButton.1", "optComma")
    With optComma
        .Caption = "カンマ"
        .Left = 10
        .Top = 20
        .Value = True
        .Tag = "Delimiter"
    End With

    ' TAB
    Dim optTab As Object
    Set optTab = frmDelimiter.Controls.Add("Forms.OptionButton.1", "optTab")
    With optTab
        .Caption = "TAB"
        .Left = 120
        .Top = 20
        .Tag = "Delimiter"
    End With

    ' その他
    Dim optOther As Object
    Set optOther = frmDelimiter.Controls.Add("Forms.OptionButton.1", "optOther")
    With optOther
        .Caption = "その他"
        .Left = 220
        .Top = 20
        .Tag = "Delimiter"
    End With

    ' その他 TextBox
    Dim txtOther As Object
    Set txtOther = frmDelimiter.Controls.Add("Forms.TextBox.1", "txtOther")
    With txtOther
        .Left = 290
        .Top = 18
        .Width = 60
        .Tag = "OtherDelimiter"
    End With

    '=================================================
    ' 6. OK ボタン
    '=================================================
    Dim btnOK As Object
    Set btnOK = frm.Controls.Add("Forms.CommandButton.1", "btnOK")
    With btnOK
        .Caption = "OK"
        .Left = 300
        .Top = 210
        .Width = 80
        .Tag = "OK"
    End With

    '=================================================
    ' 7. 閉じる ボタン
    '=================================================
    Dim btnClose As Object
    Set btnClose = frm.Controls.Add("Forms.CommandButton.1", "btnClose")
    With btnClose
        .Caption = "閉じる"
        .Left = 390
        .Top = 210
        .Width = 80
        .Tag = "Close"
    End With

    MsgBox "ユーザーフォームを作成しました：" & vbComp.Name, vbInformation

End Sub
