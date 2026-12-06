VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "c_FilteringByArray"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' 入力の整形・フィルター適用・結果判定を順番に実行する。
Public Sub FilteringByRange(ByVal filterRange As Range, ByVal inputText As String, ByVal targetCell As Range)
    Dim fieldIndex As Long
    fieldIndex = targetCell.Column - filterRange.Column + 1
    If fieldIndex < 1 Or fieldIndex > filterRange.Columns.Count Then
        f_FilterTool.DisplayResult "選択中のセルがフィルタ範囲の外にあります。"
        MsgBox "選択中のセルがフィルタ範囲の外にあります。" & vbLf & _
            "フィルタしたい列のセルを選んでから実行してください。"
        Exit Sub
    End If

    Dim values As Variant
    values = NormalizeValues(inputText)
    If UBound(values) < 0 Then
        f_FilterTool.DisplayResult "絞り込みたい値を入力してください。"
        MsgBox "テキストボックスに何も入っていません"
        Exit Sub
    End If

    ' 従来どおり、実行時にも整理後の条件を入力欄に反映する。
    f_FilterTool.TextBox1.Value = Join(values, vbLf)
    ApplyFilter filterRange, fieldIndex, values
End Sub

' 順序を保って重複と空行を除く。画面には書き込まない。
Public Function NormalizeValues(ByVal inputText As String) As Variant
    Dim lines As Variant
    lines = Split(Replace(inputText, vbCr, ""), vbLf)
    Dim uniqueValues As Object
    Set uniqueValues = CreateObject("Scripting.Dictionary")
    Dim line As Variant
    Dim value As String
    For Each line In lines
        value = TrimSpaces(CStr(line))
        If Len(value) > 0 Then uniqueValues(value) = True
    Next line
    NormalizeValues = uniqueValues.Keys
End Function

Private Function TrimSpaces(ByVal value As String) As String
    Do While Len(value) > 0
        Select Case Left$(value, 1)
            Case " ", "　", vbTab: value = Mid$(value, 2)
            Case Else: Exit Do
        End Select
    Loop
    Do While Len(value) > 0
        Select Case Right$(value, 1)
            Case " ", "　", vbTab: value = Left$(value, Len(value) - 1)
            Case Else: Exit Do
        End Select
    Loop
    TrimSpaces = value
End Function

Private Sub ApplyFilter(ByVal filterRange As Range, ByVal fieldIndex As Long, ByVal values As Variant)
    filterRange.AutoFilter Field:=fieldIndex, Criteria1:=Array(values), Operator:=xlFilterValues
    If VisibleDataRows(filterRange) = 0 Then
        f_FilterTool.DisplayResult "該当する表示行がありません。実行した列のフィルターを解除しました。"
        MsgBox "該当データがないのでフィルターを戻します"
        filterRange.AutoFilter Field:=fieldIndex
        Exit Sub
    End If
    ReportMatches filterRange, fieldIndex, values
End Sub

' 見出しを除く表示行数。1セルの場合は SpecialCells の対象拡大を避ける。
Private Function VisibleDataRows(ByVal filterRange As Range) As Long
    If filterRange.Rows.Count <= 1 Then Exit Function
    Dim dataCells As Range
    Set dataCells = filterRange.Columns(1).Offset(1, 0).Resize(filterRange.Rows.Count - 1)
    If dataCells.Cells.Count = 1 Then
        If Not dataCells.EntireRow.Hidden Then VisibleDataRows = 1
        Exit Function
    End If
    On Error Resume Next
    VisibleDataRows = dataCells.SpecialCells(xlCellTypeVisible).Count
    On Error GoTo 0
End Function

' 存在判定は、他のフィルターで非表示になった行も対象に含める。
Private Sub ReportMatches(ByVal filterRange As Range, ByVal fieldIndex As Long, ByVal values As Variant)
    Dim existingValues As Object
    Set existingValues = CreateObject("Scripting.Dictionary")
    existingValues.CompareMode = vbTextCompare
    Dim cell As Range
    If filterRange.Rows.Count > 1 Then
        For Each cell In filterRange.Columns(fieldIndex).Offset(1, 0).Resize(filterRange.Rows.Count - 1).Cells
            existingValues(cell.Text) = True
            If Not IsError(cell.Value) Then existingValues(CStr(cell.Value)) = True
        Next cell
    End If

    Dim foundText As String
    Dim missingText As String
    Dim details As String
    Dim foundCount As Long
    Dim index As Long
    For index = LBound(values) To UBound(values)
        If existingValues.Exists(CStr(values(index))) Then
            foundText = foundText & values(index) & vbCrLf
            details = details & index + 1 & vbTab & "〇" & vbTab & values(index) & vbCrLf
            foundCount = foundCount + 1
        Else
            missingText = missingText & values(index) & vbCrLf
            details = details & index + 1 & vbTab & "×" & vbTab & values(index) & vbCrLf
        End If
    Next index

    Dim resultText As String
    If Len(missingText) = 0 Then
        resultText = foundCount & "個、ぜんぷありました"
    Else
        resultText = "ない" & vbCrLf & missingText & vbCrLf & _
            "=====================" & vbCrLf & "ある" & vbCrLf & foundText & vbCrLf & _
            "=====================" & vbCrLf & details
    End If
    f_FilterTool.DisplayResult resultText
    If f_FilterTool.OpenResultInNotepad Then ShowResultInNotepad resultText
End Sub

Private Sub ShowResultInNotepad(ByVal resultText As String)
    Dim filePath As String
    filePath = WriteResultFile(resultText)
    Shell "notepad.exe """ & filePath & """", vbNormalFocus
End Sub

' メモ帳で日本語を読めるよう UTF-8 BOM 付きで出力する。
Public Function WriteResultFile(ByVal resultText As String) As String
    Dim filePath As String
    filePath = Environ$("TEMP") & "\KoreDeFilter_結果_" & Format$(Now, "yyyymmdd_hhnnss") & ".txt"
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText resultText
    stream.SaveToFile filePath, 2
    stream.Close
    WriteResultFile = filePath
End Function
