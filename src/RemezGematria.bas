' ============================================================================
' Remez for Excel
' File: RemezGematria.bas
' Author: Angel Hernandez (me@angelhernandezm.com)
' Description:
' Letter values: Hebrew gematria and Greek isopsephy. Pure arithmetic, no
' interpretation.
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

Public Type TGematria
    Hebrew As Boolean
    WordCount As Long
    Words() As String
    Sums() As String
    Values() As Long
    Standard As Long
    LargeFinals As Long
    Ordinal As Long
    Small As Long
    SameCount As Long
    Same() As String
    SameUses() As Long
    SameFirst() As Long
End Type

' From alef (U+05D0) to tav (U+05EA). The five final letters sit just before their usual forms.
Private Const HEBREW_VALUES As String = "1 2 3 4 5 6 7 8 9 10 20 20 30 40 40 50 50 60 70 80 80 90 90 100 200 300 400"
Private Const HEBREW_LARGE As String = "1 2 3 4 5 6 7 8 9 10 500 20 30 600 40 700 50 60 70 800 80 900 90 100 200 300 400"
Private Const HEBREW_PLACES As String = "1 2 3 4 5 6 7 8 9 10 11 11 12 13 13 14 14 15 16 17 17 18 18 19 20 21 22"
' From alpha (U+03B1) to omega (U+03C9)
Private Const GREEK_VALUES As String = "1 2 3 4 5 7 8 9 10 20 30 40 50 60 70 80 100 200 200 300 400 500 600 700 800"

Public Function HebrewLetters(ByVal text As String) As String
    ' The consonants only.
    Dim i As Long, code As Long, out As String
    For i = 1 To Len(text)
        code = AscW(Mid$(text, i, 1)) And &HFFFF&
        If code >= &H5D0& And code <= &H5EA& Then out = out & Mid$(text, i, 1)
    Next i
    HebrewLetters = out
End Function

Private Function GreekLetters(ByVal text As String) As String
    Dim i As Long, out As String
    For i = 1 To Len(text)
        If GreekValue(Mid$(text, i, 1)) > 0 Then out = out & Mid$(text, i, 1)
    Next i
    GreekLetters = out
End Function

Private Function GreekValue(ByVal letter As String) As Long
    Dim code As Long
    code = AscW(letter) And &HFFFF&
    If code >= &H3B1& And code <= &H3C9& Then
        GreekValue = CLng(Split(GREEK_VALUES, " ")(code - &H3B1&))
    ElseIf code = &H3DB& Then
        GreekValue = 6
    ElseIf code = &H3DF& Then
        GreekValue = 90
    End If
End Function

Public Function Gematria(ByVal text As String) As TGematria
    Dim out As TGematria, parts() As String, i As Long, letters As String, folded As String
    Dim words() As String, sums() As String, values() As Long
    LoadData
    text = Replace(Left$(text, 500), ChrW(&H5BE), " ")
    text = Trim$(Replace(Replace(text, vbTab, " "), vbLf, " "))
    folded = Fold(text)
    out.Hebrew = (HebrewLetters(folded) <> "")
    If Not out.Hebrew And GreekLetters(folded) = "" Then
        Fail "Type the word in Hebrew or Greek letters, such as " & ChrW(&H5D7) & ChrW(&H5D9) & " or " & _
             ChrW(955) & ChrW(972) & ChrW(947) & ChrW(959) & ChrW(962) & "."
    End If
    parts = Split(text, " ")
    ReDim words(1 To UBound(parts) + 1)
    ReDim sums(1 To UBound(parts) + 1)
    ReDim values(1 To UBound(parts) + 1)
    out.Words = words
    out.Sums = sums
    out.Values = values
    For i = 0 To UBound(parts)
        folded = Fold(parts(i))
        If out.Hebrew Then letters = HebrewLetters(folded) Else letters = GreekLetters(folded)
        If letters <> "" Then AddWord out, parts(i), letters
    Next i
    If out.Hebrew Then FindSameValue out
    Gematria = out
End Function

Private Sub AddWord(ByRef out As TGematria, ByVal word As String, ByVal letters As String)
    Dim i As Long, at As Long, value As Long, total As Long, sum As String
    For i = 1 To Len(letters)
        If out.Hebrew Then
            at = (AscW(Mid$(letters, i, 1)) And &HFFFF&) - &H5D0&
            value = CLng(Split(HEBREW_VALUES, " ")(at))
            out.LargeFinals = out.LargeFinals + CLng(Split(HEBREW_LARGE, " ")(at))
            out.Ordinal = out.Ordinal + CLng(Split(HEBREW_PLACES, " ")(at))
            out.Small = out.Small + CLng(Left$(CStr(value), 1))
        Else
            value = GreekValue(Mid$(letters, i, 1))
        End If
        sum = sum & IIf(i > 1, " + ", "") & value
        total = total + value
    Next i
    out.WordCount = out.WordCount + 1
    out.Words(out.WordCount) = word
    out.Sums(out.WordCount) = sum
    out.Values(out.WordCount) = total
    out.Standard = out.Standard + total
End Sub

Private Sub FindSameValue(ByRef out As TGematria)
    ' Hebrew Bible words with the same total, the most used first. The sheet is already in that order.
    Dim cells As Variant, i As Long, own As String, same() As String, uses() As Long, places() As Long
    own = "|"
    For i = 1 To out.WordCount
        own = own & HebrewLetters(Fold(out.Words(i))) & "|"
    Next i
    ReDim same(1 To 20)
    ReDim uses(1 To 20)
    ReDim places(1 To 20)
    out.Same = same
    out.SameUses = uses
    out.SameFirst = places
    cells = Table("data_Hebrew", 4)
    For i = 1 To UBound(cells, 1)
        If CLng(cells(i, 2)) = out.Standard Then
            If InStr(own, "|" & CStr(cells(i, 1)) & "|") = 0 Then
                out.SameCount = out.SameCount + 1
                out.Same(out.SameCount) = CStr(cells(i, 1))
                out.SameUses(out.SameCount) = CLng(cells(i, 3))
                out.SameFirst(out.SameCount) = CLng(cells(i, 4))
                If out.SameCount = 20 Then Exit For
            End If
        End If
    Next i
End Sub
