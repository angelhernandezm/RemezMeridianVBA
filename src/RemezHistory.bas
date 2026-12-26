Option Explicit
' Every question and lookup is written to the History sheet, where it can be read, copied, filtered and reopened.

Private Const FIRST_ROW As Long = 5
Private Const CELL_LIMIT As Long = 32000

Public Sub Remember(ByVal tool As String, ByVal asked As String, ByVal answer As String, ByVal lookups As String, _
                    ByVal seconds As Double, ByVal chat As String, ByVal reopen As String)
    Dim page As Object, row As Long
    Set page = Sheet("History")
    row = NextRow(page)
    page.Cells(row, 1).Value = Now
    page.Cells(row, 1).NumberFormat = "yyyy-mm-dd hh:mm"
    page.Cells(row, 2).Value = tool
    page.Cells(row, 3).Value = Safe(asked)
    page.Cells(row, 4).Value = Safe(answer)
    page.Cells(row, 5).Value = Safe(lookups)
    page.Cells(row, 6).Value = Round(seconds, 1)
    page.Cells(row, 7).Value = chat
    page.Cells(row, 8).Value = Safe(reopen)
    page.Rows(row).VerticalAlignment = xlTop
    page.Rows(row).RowHeight = 60
    page.Range(page.Cells(row, 3), page.Cells(row, 5)).WrapText = True
End Sub

Private Function NextRow(ByVal page As Object) As Long
    NextRow = page.Cells(page.Rows.Count, 1).End(xlUp).Row + 1
    If NextRow < FIRST_ROW Then NextRow = FIRST_ROW
End Function

Private Function Safe(ByVal text As String) As String
    ' Text that starts like a formula stays text, and nothing is longer than a cell can hold.
    If Len(text) > CELL_LIMIT Then text = Left$(text, CELL_LIMIT) & " (shortened)"
    If text <> "" Then
        If InStr("=+-@'", Left$(text, 1)) > 0 Then text = "'" & text
    End If
    Safe = text
End Function

Public Function HistoryRows(ByVal most As Long) As Collection
    ' The rows of the newest entries, newest first.
    Dim page As Object, row As Long, out As Collection
    Set out = New Collection
    Set page = Sheet("History")
    For row = NextRow(page) - 1 To FIRST_ROW Step -1
        If CStr(page.Cells(row, 2).Value) <> "" Then out.Add row
        If out.Count >= most Then Exit For
    Next row
    Set HistoryRows = out
End Function

Public Function HistoryCell(ByVal row As Long, ByVal column As Long) As String
    HistoryCell = CStr(Sheet("History").Cells(row, column).Value)
End Function
