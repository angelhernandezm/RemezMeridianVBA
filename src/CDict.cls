' ============================================================================
' Remez for Excel
' File: CDict.cls
' Author: Angel Hernandez (me@angelhernandezm.com)
' Description:
' A small word list with a number beside each word. Lookups are fast and need
' nothing installed.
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

Private mKeys() As String
Private mValues() As Double
Private mNext() As Long
Private mHeads() As Long
Private mCount As Long

Private Sub Class_Initialize()
    ReDim mKeys(1 To 1024)
    ReDim mValues(1 To 1024)
    ReDim mNext(1 To 1024)
    ReDim mHeads(0 To 16383)
End Sub

Public Property Get Count() As Long
    Count = mCount
End Property

Public Function Find(ByVal key As String) As Long
    ' The word's position, or 0.
    Dim i As Long
    i = mHeads(Slot(key))
    Do While i > 0
        If mKeys(i) = key Then
            Find = i
            Exit Function
        End If
        i = mNext(i)
    Loop
End Function

Public Function Add(ByVal key As String, ByVal amount As Double) As Long
    ' Add an amount to a word, listing the word if it is new.
    Dim i As Long, s As Long
    i = Find(key)
    If i = 0 Then
        mCount = mCount + 1
        i = mCount
        If i > UBound(mKeys) Then
            ReDim Preserve mKeys(1 To i * 2)
            ReDim Preserve mValues(1 To i * 2)
            ReDim Preserve mNext(1 To i * 2)
        End If
        s = Slot(key)
        mKeys(i) = key
        mValues(i) = 0
        mNext(i) = mHeads(s)
        mHeads(s) = i
    End If
    mValues(i) = mValues(i) + amount
    Add = i
End Function

Public Function KeyAt(ByVal i As Long) As String
    KeyAt = mKeys(i)
End Function

Public Function ValueAt(ByVal i As Long) As Double
    ValueAt = mValues(i)
End Function

Public Sub SetValue(ByVal i As Long, ByVal amount As Double)
    mValues(i) = amount
End Sub

Private Function Slot(ByVal key As String) As Long
    Dim i As Long, h As Long
    For i = 1 To Len(key)
        h = ((h And &H3FFFFF) * 31 + (AscW(Mid$(key, i, 1)) And &HFFFF&)) And &HFFFFFF
    Next i
    Slot = h Mod 16384
End Function
