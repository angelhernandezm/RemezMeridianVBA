' ============================================================================
' Remez for Excel
' File: shHistory.cls
' Author: Angel Hernandez (me@angelhernandezm.com)
' Description:
' Opens a line of the History sheet in the dialog again when it is double-
' clicked.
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

''' <summary>
''' Shows the entry that was double-clicked in the dialog. Rows without an entry behave as usual.
''' </summary>
''' <param name="Target">The cell that was double-clicked.</param>
''' <param name="Cancel">Set to True, so that Excel doesn't start editing the cell.</param>
Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
    If Target.Row < 5 Then Exit Sub
    If CStr(Me.Cells(Target.Row, 2).Value) = "" Then Exit Sub
    Cancel = True
    ReopenFromHistory Target.Row
End Sub
