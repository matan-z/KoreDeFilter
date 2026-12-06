VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} f_FilterTool 
   Caption         =   "FilteringTool"
   ClientHeight    =   7500
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   3030
   OleObjectBlob   =   "f_FilterTool.frx":0000
   StartUpPosition =   1  'オーナー フォームの中央
End
Attribute VB_Name = "f_FilterTool"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' フォーム全体に控えめな透過を適用する。対応しない環境では通常表示のまま使える。
#If VBA7 Then
Private Declare PtrSafe Function FindWindowA Lib "user32" (ByVal className As String, ByVal windowName As String) As LongPtr
#If Win64 Then
Private Declare PtrSafe Function GetWindowLongPtrA Lib "user32" (ByVal hwnd As LongPtr, ByVal index As Long) As LongPtr
Private Declare PtrSafe Function SetWindowLongPtrA Lib "user32" (ByVal hwnd As LongPtr, ByVal index As Long, ByVal value As LongPtr) As LongPtr
#Else
Private Declare PtrSafe Function GetWindowLongPtrA Lib "user32" Alias "GetWindowLongA" (ByVal hwnd As LongPtr, ByVal index As Long) As LongPtr
Private Declare PtrSafe Function SetWindowLongPtrA Lib "user32" Alias "SetWindowLongA" (ByVal hwnd As LongPtr, ByVal index As Long, ByVal value As LongPtr) As LongPtr
#End If
Private Declare PtrSafe Function SetLayeredWindowAttributes Lib "user32" (ByVal hwnd As LongPtr, ByVal colorKey As Long, ByVal alpha As Byte, ByVal flags As Long) As Long
#End If

Private Sub cbn_DeleteDuplicateAndBlank_Click()
    Dim filterService As c_FilteringByArray
    Set filterService = New c_FilteringByArray
    Dim values As Variant
    values = filterService.NormalizeValues(TextBox1.Value)
    TextBox1.Value = Join(values, vbCrLf)
End Sub

Private Sub cbn_FilterByTextBox_Click()
    DisplayResult "結果はまだありません。"
    m_FilteringByArray.KoreDeFilter TextBox1.Value
End Sub

' 実行結果を入力欄の下に表示する。メモ帳は利用者が選んだ場合だけ開く。
Public Sub DisplayResult(ByVal resultText As String)
    Me.Controls("txtFilterResult").Value = resultText
End Sub

Public Function OpenResultInNotepad() As Boolean
    OpenResultInNotepad = CBool(Me.Controls("chkOpenNotepad").Value)
End Function

Private Sub CloseButton_Click()
    Unload Me
End Sub

Private Sub cbn_RemoveFilter_Click()
    On Error Resume Next
    ActiveSheet.ShowAllData
    On Error GoTo 0
End Sub

Private Sub TextBox1_Change()
    ThisWorkbook.Worksheets("Sheet1").Range("A1").Value = TextBox1.Value
End Sub

Private Sub UserForm_Initialize()
    Me.Caption = "KoreDeFilter"
    Me.lbl_ThisName.Caption = ThisWorkbook.Name
    Me.Height = 495
    Me.Width = 218
    Me.BackColor = RGB(242, 247, 244)
    With SelectedFile
        .Move 14, 39, 184, 16
        .BackStyle = 0
        .ForeColor = RGB(91, 111, 100)
        .Font.Name = "Meiryo UI"
        .Font.Size = 8
        .Caption = "実行時に選択中のブックが対象"
    End With
    AddSectionLabel "lblHeading", "リストで絞り込み", 14, 12, 184, 15, 11, True
    AddSectionLabel "lblInputHeading", "絞り込みたい値", 14, 62, 184, 14, 9, True
    AddSectionLabel "lblInputHelp", "1行に1つずつ入力、または貼り付け", 14, 78, 184, 13, 8, False
    With TextBox1
        .Move 14, 94, 184, 144
        .MultiLine = True
        .EnterKeyBehavior = True
        .ScrollBars = 2
        .SpecialEffect = 0
        .BorderStyle = 1
        .BackColor = RGB(255, 255, 255)
        .ForeColor = RGB(37, 56, 46)
        .Font.Name = "Meiryo UI"
        .Font.Size = 9
        .Value = Sheet1.Range("A1")
    End With

    StyleButton cbn_DeleteDuplicateAndBlank, "重複・空行を整理", 14, 244, 184, 22, False
    StyleButton cbn_FilterByTextBox, "選択中の列を絞り込む", 14, 272, 184, 29, True
    StyleButton cbn_RemoveFilter, "フィルターを解除", 14, 307, 184, 22, False
    AddSectionLabel "lblFilterResult", "絞り込み結果", 14, 338, 184, 14, 9, True
    Dim resultBox As Object
    Set resultBox = Me.Controls.Add("Forms.TextBox.1", "txtFilterResult", True)
    With resultBox
        .Move 14, 354, 184, 70
        .MultiLine = True
        .ScrollBars = 2
        .SpecialEffect = 0
        .BorderStyle = 1
        .BackColor = RGB(255, 255, 255)
        .ForeColor = RGB(37, 56, 46)
        .Font.Name = "Meiryo UI"
        .Font.Size = 9
        .Locked = True
        .Value = "結果はまだありません。"
    End With
    Dim notepadOption As Object
    Set notepadOption = Me.Controls.Add("Forms.CheckBox.1", "chkOpenNotepad", True)
    With notepadOption
        .Caption = "結果をメモ帳でも開く"
        .Move 14, 429, 184, 18
        .BackStyle = 0
        .ForeColor = RGB(62, 86, 72)
        .Font.Name = "Meiryo UI"
        .Font.Size = 8
        .Value = False
    End With
    StyleButton CloseButton, "閉じる", 14, 450, 184, 22, False
    lbl_ThisName.Visible = False
End Sub

Private Sub AddSectionLabel(ByVal controlName As String, ByVal labelText As String, ByVal x As Single, ByVal y As Single, ByVal labelWidth As Single, ByVal labelHeight As Single, ByVal fontSize As Single, ByVal bold As Boolean)
    Dim label As Object
    Set label = Me.Controls.Add("Forms.Label.1", controlName, True)
    With label
        .Move x, y, labelWidth, labelHeight
        .Caption = labelText
        .BackStyle = 0
        .ForeColor = RGB(48, 76, 60)
        .Font.Name = "Meiryo UI"
        .Font.Size = fontSize
        .Font.Bold = bold
    End With
End Sub

Private Sub StyleButton(ByVal button As Object, ByVal buttonText As String, ByVal x As Single, ByVal y As Single, ByVal buttonWidth As Single, ByVal buttonHeight As Single, ByVal primary As Boolean)
    With button
        .Move x, y, buttonWidth, buttonHeight
        .Caption = buttonText
        .Font.Name = "Meiryo UI"
        .Font.Size = 9
        .Font.Bold = primary
        If primary Then
            .BackColor = RGB(28, 116, 76)
            .ForeColor = RGB(255, 255, 255)
        Else
            .BackColor = RGB(230, 239, 233)
            .ForeColor = RGB(46, 87, 62)
        End If
    End With
End Sub

Private Sub UserForm_Activate()
    ApplySubtleTransparency
End Sub

Private Sub ApplySubtleTransparency()
    On Error Resume Next
    Const GWL_EXSTYLE As Long = -20
    Const WS_EX_LAYERED As Long = &H80000
    Const LWA_ALPHA As Long = &H2
    Dim hwnd As LongPtr
    Dim windowStyle As LongPtr
    hwnd = FindWindowA("ThunderDFrame", Me.Caption)
    If hwnd = 0 Then Exit Sub
    windowStyle = GetWindowLongPtrA(hwnd, GWL_EXSTYLE)
    SetWindowLongPtrA hwnd, GWL_EXSTYLE, windowStyle Or WS_EX_LAYERED
    SetLayeredWindowAttributes hwnd, 0, 248, LWA_ALPHA
    On Error GoTo 0
End Sub

Private Sub UserForm_Terminate()
    Sheet1.Range("A1") = f_FilterTool.TextBox1.Value
End Sub
