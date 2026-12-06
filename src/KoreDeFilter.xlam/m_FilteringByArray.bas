Attribute VB_Name = "m_FilteringByArray"
Option Explicit

' リボンとマクロ一覧からの入口。名前は既存のリボン定義との互換性のために維持する。
Public Sub KoreDeFilter_()
    f_FilterTool.Show vbModeless
End Sub

Public Sub KoreDeFilter_R(ByVal control As IRibbonControl)
    f_FilterTool.Show vbModeless
End Sub

' 対象は実行時に選択されているセルから決める。
Public Sub KoreDeFilter(ByVal inputText As String)
    Dim targetCell As Range
    Set targetCell = ActiveCell

    f_FilterTool.SelectedFile.Caption = targetCell.Worksheet.Parent.Name
    If Len(inputText) = 0 Then
        f_FilterTool.DisplayResult "絞り込みたい値を入力してください。"
        MsgBox "テキストボックスに何も入っていません"
        Exit Sub
    End If

    Dim filterRange As Range
    Set filterRange = GetFilterRange(targetCell)
    If filterRange Is Nothing Then
        f_FilterTool.DisplayResult "オートフィルタが設定されていません。"
        MsgBox "オートフィルタが設定されていません"
        Exit Sub
    End If

    Dim filterService As c_FilteringByArray
    Set filterService = New c_FilteringByArray
    filterService.FilteringByRange filterRange, inputText, targetCell
End Sub

Private Function GetFilterRange(ByVal targetCell As Range) As Range
    Dim targetTable As ListObject
    Set targetTable = targetCell.ListObject
    If Not targetTable Is Nothing Then
        If targetTable.ShowAutoFilter Then Set GetFilterRange = targetTable.AutoFilter.Range
    ElseIf targetCell.Worksheet.AutoFilterMode Then
        Set GetFilterRange = targetCell.Worksheet.AutoFilter.Range
    End If
End Function
