' ============================================================================
' Remez for Excel
' File: CLink.cls
' Author: Angel Hernandez (me@angelhernandezm.com)
' Description:
' Makes a label clickable. The dialog is told which action the label stands
' for.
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

Private WithEvents mLabel As MSForms.Label
Private mAction As String
Private mValue As String

''' <summary>
''' Ties a label to an action of the dialog.
''' </summary>
''' <param name="label">The label to make clickable.</param>
''' <param name="action">The action's name, as the dialog's Act procedure knows it.</param>
''' <param name="value">What the action needs, such as a tab's name or a history row.</param>
Public Sub Attach(ByVal label As Object, ByVal action As String, ByVal value As String)
    Set mLabel = label
    mAction = action
    mValue = value
End Sub

''' <summary>
''' Passes the click on to the dialog.
''' </summary>
Private Sub mLabel_Click()
    frmRemez.Act mAction, mValue
End Sub
