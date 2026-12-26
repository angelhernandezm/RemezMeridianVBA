' ============================================================================
' Remez for Excel
' File: RemezRefs.bas
' Author: Angel Hernandez (me@angelhernandezm.com)
' Description:
' Reads references such as John 3:16-18, 1 Enoch 10, Genesis 1:1-2:3 and Jude
' 5, with English or Spanish names.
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

Public Type TRef
    Book As Long
    FirstKey As Long
    LastKey As Long
End Type

Private Const ONE_CHAPTER As String = "|Obadiah|Philemon|2 John|3 John|Jude|Prayer of Manasses|Psalm 151" & _
    "|Letter of Jeremiah|Song of the Three|Susanna|Bel and the Dragon|"
Private Const LONG_NAME As String = "testament of our lord, book 2"

''' <summary>
''' Reads a reference. Stops with a message if it can't be read or the book is unknown.
''' </summary>
''' <param name="text">The reference, such as John 3:16-18, Genesis 1:1-2:3 or Jude 5.</param>
''' <returns>The book, and the verse keys where the passage starts and ends.</returns>
Public Function ParseRef(ByVal text As String) As TRef
    Dim clean As String, shown As String, name As String, rest As String, at As Long
    Dim book As Long, n(1 To 4) As Long
    LoadData
    shown = Quoted(Left$(text, 80))
    clean = Replace(Left$(text, 80), "Prologue", "0", 1, -1, vbTextCompare)
    clean = Replace(Replace(Replace(clean, ChrW(182), ":"), ChrW(8211), "-"), ChrW(8212), "-")
    clean = Trim$(Replace(Replace(clean, vbTab, " "), ChrW(160), " "))

    at = NameLength(clean)
    name = TrimName(Left$(clean, at))
    rest = CloseUp(Trim$(Mid$(clean, at + 1)))
    If name = "" Then Fail "I can't read " & shown & " as a reference. Try something like John 3:16-18."
    If Not ReadNumbers(rest, n) Then Fail "I can't read " & shown & " as a reference. Try something like John 3:16-18."
    book = FindBook(name)
    If book < 0 Then Fail "I don't know a book called " & Quoted(name) & "."
    ParseRef = Resolve(book, n, shown)
End Function

''' <summary>
''' Works out which verses the typed numbers mean.
''' </summary>
''' <param name="book">The book's number.</param>
''' <param name="n">The chapter, verse, end chapter and end verse as they were typed, or -1 for each one left
''' out.</param>
''' <param name="shown">The reference as it was typed, for messages.</param>
''' <returns>The book, and the verse keys where the passage starts and ends.</returns>
Private Function Resolve(ByVal book As Long, ByRef n() As Long, ByVal shown As String) As TRef
    Dim out As TRef, chapter As Long, verse As Long, lastChapter As Long, lastVerse As Long
    chapter = n(1): verse = n(2): lastChapter = n(3): lastVerse = n(4)
    If InStr(ONE_CHAPTER, "|" & BookNames(book) & "|") > 0 And verse < 0 And lastChapter < 0 Then
        If chapter < 0 Or (chapter = 1 And lastVerse < 0) Then
            chapter = 1: verse = 0: lastChapter = 1: lastVerse = 999
        Else                                                ' "Jude 5" is verse 5
            verse = chapter: chapter = 1: lastChapter = 1
            If lastVerse < 0 Then lastVerse = verse
        End If
    ElseIf chapter < 0 Then
        Fail "Add a chapter, such as " & BookNames(book) & " 1."
    ElseIf verse < 0 Then
        verse = 0
        If lastChapter < 0 Then                             ' "Genesis 1" or "Genesis 1-2"
            lastChapter = IIf(lastVerse > 0, lastVerse, chapter)
            lastVerse = 999
        End If
    ElseIf lastVerse < 0 Then
        lastChapter = chapter: lastVerse = verse
    ElseIf lastChapter < 0 Then
        lastChapter = chapter
    End If
    out.Book = book
    out.FirstKey = VerseKey(book, chapter, verse)
    out.LastKey = VerseKey(book, lastChapter, lastVerse)
    If out.LastKey < out.FirstKey Then Fail shown & " ends before it starts."
    Resolve = out
End Function

''' <summary>
''' Finds where the book's name ends. Of its digits, only a leading 1 to 4 belongs to it, apart from a few names
''' such as Psalm 151.
''' </summary>
''' <param name="text">The reference.</param>
''' <returns>How many characters the name has.</returns>
Private Function NameLength(ByVal text As String) As Long
    Dim at As Long, low As String, letter As String
    low = LCase$(text)
    If Left$(low, 9) = "psalm 151" Then NameLength = 9: Exit Function
    If Left$(low, 10) = "psalms 151" Then NameLength = 10: Exit Function
    If Left$(low, Len(LONG_NAME)) = LONG_NAME Then NameLength = Len(LONG_NAME): Exit Function
    at = 1
    If Left$(text, 1) Like "[1-4]" Then at = 2
    Do While at <= Len(text)
        letter = Mid$(text, at, 1)
        If letter Like "#" Or letter = ":" Then Exit Do
        at = at + 1
    Loop
    NameLength = at - 1
End Function

''' <summary>
''' Drops spaces and commas from the end of a book's name.
''' </summary>
''' <param name="name">The name as it was typed.</param>
''' <returns>The name, or nothing if only a digit is left.</returns>
Private Function TrimName(ByVal name As String) As String
    Do While Len(name) > 0
        If InStr(" ,", Right$(name, 1)) = 0 Then Exit Do
        name = Left$(name, Len(name) - 1)
    Loop
    If name Like "#" Then name = ""
    TrimName = name
End Function

''' <summary>
''' Drops the spaces around punctuation, so that "3 : 16 - 18" reads as "3:16-18".
''' </summary>
''' <param name="text">The numbers of a reference.</param>
''' <returns>The numbers without those spaces.</returns>
Private Function CloseUp(ByVal text As String) As String
    Dim mark As Variant, before As String
    Do
        before = text
        For Each mark In Array(":", ".", "-")
            text = Replace(Replace(text, " " & mark, mark), mark & " ", mark)
        Next mark
    Loop Until text = before
    CloseUp = text
End Function

''' <summary>
''' Reads the numbers after a book's name: nothing, "3", "3:16", "3:16-18", "1:1-2:3", "1-2" or "1-2:3".
''' </summary>
''' <param name="text">The numbers, without spaces.</param>
''' <param name="n">Receives the chapter, verse, end chapter and end verse, or -1 for each one left out.</param>
''' <returns>False if they can't be read.</returns>
Private Function ReadNumbers(ByVal text As String, ByRef n() As Long) As Boolean
    Dim halves() As String, first() As String, last() As String, i As Long
    For i = 1 To 4
        n(i) = -1
    Next i
    If text = "" Then ReadNumbers = True: Exit Function
    text = Replace(text, ".", ":")
    halves = Split(text, "-")
    If UBound(halves) > 1 Then Exit Function
    first = Split(halves(0), ":")
    If UBound(first) < 0 Or UBound(first) > 1 Then Exit Function
    For i = 0 To UBound(first)
        If Not IsShortNumber(first(i)) Then Exit Function
        n(i + 1) = CLng(first(i))
    Next i
    If UBound(halves) = 1 Then
        last = Split(halves(1), ":")
        If UBound(last) < 0 Or UBound(last) > 1 Then Exit Function
        For i = 0 To UBound(last)
            If Not IsShortNumber(last(i)) Then Exit Function
            n(i + 4 - UBound(last)) = CLng(last(i))
        Next i
    End If
    ReadNumbers = True
End Function

''' <summary>
''' Tells whether a text is a number of one to three digits.
''' </summary>
''' <param name="text">The text.</param>
''' <returns>True if it is.</returns>
Private Function IsShortNumber(ByVal text As String) As Boolean
    IsShortNumber = (text Like "#") Or (text Like "##") Or (text Like "###")
End Function

''' <summary>
''' Reduces a book's name to plain letters and digits, so that "First Samuel", "1st Samuel" and "I Samuel" are the
''' same.
''' </summary>
''' <param name="name">The name as it was typed.</param>
''' <returns>The key that the stored names are compared with.</returns>
Public Function BookKey(ByVal name As String) As String
    Dim i As Long, letter As String, out As String
    name = LCase$(Fold(name))
    name = Ordinal(name, "first ,1st ,i ", "1")
    name = Ordinal(name, "second ,2nd ,ii ", "2")
    name = Ordinal(name, "third ,3rd ,iii ", "3")
    For i = 1 To Len(name)
        letter = Mid$(name, i, 1)
        If (letter >= "a" And letter <= "z") Or (letter >= "0" And letter <= "9") Then out = out & letter
    Next i
    BookKey = out
End Function

''' <summary>
''' Replaces a word such as "first" at the start of a name with its digit.
''' </summary>
''' <param name="name">The name, in lower case.</param>
''' <param name="words">The words to replace, with commas between them.</param>
''' <param name="digit">The digit to put there.</param>
''' <returns>The name with the digit, or as it was.</returns>
Private Function Ordinal(ByVal name As String, ByVal words As String, ByVal digit As String) As String
    Dim word As Variant
    For Each word In Split(words, ",")
        If Left$(name, Len(word)) = word Then
            Ordinal = digit & Trim$(Mid$(name, Len(word) + 1))
            Exit Function
        End If
    Next word
    Ordinal = name
End Function

''' <summary>
''' Finds a book by its name, in English or Spanish. A longer beginning such as "Reve" works if only one book fits.
''' </summary>
''' <param name="name">The name or its beginning.</param>
''' <returns>The book's number, or -1 if none or several fit.</returns>
Public Function FindBook(ByVal name As String) As Long
    Dim key As String, i As Long, hit As Long
    LoadData
    FindBook = -1
    key = BookKey(name)
    If key = "" Then Exit Function
    For i = 0 To BookCount - 1
        If InStr(BookAliases(i), "|" & key & "|") > 0 Then
            FindBook = i
            Exit Function
        End If
    Next i
    If Len(key) < 4 Then Exit Function
    hit = -1
    For i = 0 To BookCount - 1
        If InStr(BookAliases(i), "|" & key) > 0 Then
            If hit >= 0 Then Exit Function
            hit = i
        End If
    Next i
    FindBook = hit
End Function

''' <summary>
''' Puts a text in curly quotes.
''' </summary>
''' <param name="text">The text.</param>
''' <returns>The text in quotes.</returns>
Public Function Quoted(ByVal text As String) As String
    Quoted = ChrW(8220) & text & ChrW(8221)
End Function
