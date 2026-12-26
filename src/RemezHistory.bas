' ============================================================================
' Remez for Excel
' File: RemezHistory.bas
' Author: Angel Hernandez (me@angelhernandezm.com)
' Description:
' Every question and lookup is written to the History sheet, where it can be
' read, copied, filtered and reopened.
'
' License: MIT
' ============================================================================
'
' MIT License
'
' Copyright (c) 2026 Angel Hernandez
'
' Permission is hereby granted, free of charge, to any person obtaining a copy
' of this software and associated documentation files (the "Software"), to deal
' in the Software without restriction, including without limitation the rights
' to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
' copies of the Software, and to permit persons to whom the Software is
' furnished to do so, subject to the following conditions:
'
' The above copyright notice and this permission notice shall be included in all
' copies or substantial portions of the Software.
'
' THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
' IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
' FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
' AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
' LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
' OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
' SOFTWARE.
' ============================================================================

Option Explicit

Private Const FIRST_ROW As Long = 5
Private Const CELL_LIMIT As Long = 32000

''' <summary>
''' Writes a question or lookup below the last one on the History sheet.
''' </summary>
''' <param name="tool">What was used, such as Ask or Compare.</param>
''' <param name="asked">What the person asked for.</param>
''' <param name="answer">The answer, or a summary of what was found.</param>
''' <param name="lookups">The lookups the AI asked for, one on each line.</param>
''' <param name="seconds">How long it took.</param>
''' <param name="chat">The name of the chat, for questions to the AI.</param>
''' <param name="reopen">What the dialog needs to show it again.</param>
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

''' <summary>
''' Finds the first free row.
''' </summary>
''' <param name="page">The History sheet.</param>
''' <returns>The row's number.</returns>
Private Function NextRow(ByVal page As Object) As Long
    NextRow = page.Cells(page.Rows.Count, 1).End(xlUp).Row + 1
    If NextRow < FIRST_ROW Then NextRow = FIRST_ROW
End Function

''' <summary>
''' Prepares a text for a cell. Text that starts like a formula stays text, and nothing is longer than a cell can
''' hold.
''' </summary>
''' <param name="text">The text.</param>
''' <returns>The text to put in the cell.</returns>
Private Function Safe(ByVal text As String) As String
    If Len(text) > CELL_LIMIT Then text = Left$(text, CELL_LIMIT) & " (shortened)"
    If text <> "" Then
        If InStr("=+-@'", Left$(text, 1)) > 0 Then text = "'" & text
    End If
    Safe = text
End Function

''' <summary>
''' Finds the newest entries.
''' </summary>
''' <param name="most">How many to find at most.</param>
''' <returns>Their row numbers, the newest first.</returns>
Public Function HistoryRows(ByVal most As Long) As Collection
    Dim page As Object, row As Long, out As Collection
    Set out = New Collection
    Set page = Sheet("History")
    For row = NextRow(page) - 1 To FIRST_ROW Step -1
        If CStr(page.Cells(row, 2).Value) <> "" Then out.Add row
        If out.Count >= most Then Exit For
    Next row
    Set HistoryRows = out
End Function

''' <summary>
''' Reads one cell of the History sheet.
''' </summary>
''' <param name="row">The entry's row.</param>
''' <param name="column">The column, from 1.</param>
''' <returns>The cell's text.</returns>
Public Function HistoryCell(ByVal row As Long, ByVal column As Long) As String
    HistoryCell = CStr(Sheet("History").Cells(row, column).Value)
End Function
