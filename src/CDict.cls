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

''' <summary>
''' Makes room for the first 1,024 words. The list grows when it is full.
''' </summary>
Private Sub Class_Initialize()
    ReDim mKeys(1 To 1024)
    ReDim mValues(1 To 1024)
    ReDim mNext(1 To 1024)
    ReDim mHeads(0 To 16383)
End Sub

''' <summary>
''' How many different words are in the list.
''' </summary>
''' <returns>The number of words.</returns>
Public Property Get Count() As Long
    Count = mCount
End Property

''' <summary>
''' Finds a word in the list.
''' </summary>
''' <param name="key">The word, exactly as it was added.</param>
''' <returns>The word's position, or 0 if it isn't there.</returns>
Public Function Find(ByVal key As String) As Long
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

''' <summary>
''' Adds an amount to a word, listing the word if it is new.
''' </summary>
''' <param name="key">The word.</param>
''' <param name="amount">What to add to the word's number.</param>
''' <returns>The word's position.</returns>
Public Function Add(ByVal key As String, ByVal amount As Double) As Long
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

''' <summary>
''' The word at a position.
''' </summary>
''' <param name="i">The position, from 1 to Count.</param>
''' <returns>The word.</returns>
Public Function KeyAt(ByVal i As Long) As String
    KeyAt = mKeys(i)
End Function

''' <summary>
''' The number that belongs to the word at a position.
''' </summary>
''' <param name="i">The position, from 1 to Count.</param>
''' <returns>The number.</returns>
Public Function ValueAt(ByVal i As Long) As Double
    ValueAt = mValues(i)
End Function

''' <summary>
''' Replaces the number that belongs to a word.
''' </summary>
''' <param name="i">The word's position, from 1 to Count.</param>
''' <param name="amount">The new number.</param>
Public Sub SetValue(ByVal i As Long, ByVal amount As Double)
    mValues(i) = amount
End Sub

''' <summary>
''' Works out which of the 16,384 chains a word belongs to, so that a search only reads one short chain.
''' </summary>
''' <param name="key">The word.</param>
''' <returns>The chain's number, from 0.</returns>
Private Function Slot(ByVal key As String) As Long
    Dim i As Long, h As Long
    For i = 1 To Len(key)
        h = ((h And &H3FFFFF) * 31 + (AscW(Mid$(key, i, 1)) And &HFFFF&)) And &HFFFFFF
    Next i
    Slot = h Mod 16384
End Function
