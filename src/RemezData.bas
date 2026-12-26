' ============================================================================
' Remez for Excel
' File: RemezData.bas
' Author: Angel Hernandez (me@angelhernandezm.com)
' Description:
' The stored texts and tables. They live in very hidden sheets and are read
' into memory once.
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

Public Const KJV As Long = 1
Public Const ETH As Long = 2
Public Const WLC As Long = 3
Public Const VERSION_COUNT As Long = 3

Private Const REMEZ_ERROR As Long = -2147220991   ' vbObjectError + 513
Private Const BOOK_KEY As Long = 1000000     ' a verse key is book * 1,000,000 + chapter * 1,000 + verse

Public Type TText
    Code As String
    Title As String
    Note As String
    Count As Long
    Keys() As Long
    Words() As String
    Lower() As String
    Unnumbered() As Boolean
End Type

Public Texts(1 To 3) As TText
Public BookNames() As String
Public BookAliases() As String
Public BookSources() As String
Public BookCount As Long
Public WordIndex As CDict
Public WordStems() As String
Public WordSpread() As Long
Public Folds() As String

Private mReady As Boolean

''' <summary>
''' Stops with a message for the person. For mistakes that a person can fix: the message is shown as it is.
''' </summary>
''' <param name="message">What went wrong and what to do about it.</param>
Public Sub Fail(ByVal message As String)
    Err.Raise REMEZ_ERROR, "Remez", message
End Sub

''' <summary>
''' One of this workbook's sheets.
''' </summary>
''' <param name="title">The sheet's name.</param>
''' <returns>The sheet.</returns>
Public Function Sheet(ByVal title As String) As Object
    Set Sheet = ThisWorkbook.Worksheets(title)
End Function

''' <summary>
''' Reads a whole data sheet at once. The data starts in A1.
''' </summary>
''' <param name="title">The sheet's name.</param>
''' <param name="columnCount">How many columns to read.</param>
''' <returns>A two-dimensional array of rows and columns, both from 1.</returns>
Public Function Table(ByVal title As String, ByVal columnCount As Long) As Variant
    Dim source As Object
    Set source = Sheet(title)
    Table = source.Range(source.Cells(1, 1), source.Cells(source.UsedRange.Rows.Count, columnCount)).Value
End Function

''' <summary>
''' Reads the books, the versions and their verses into memory. Only the first call does anything.
''' </summary>
Public Sub LoadData()
    Dim cells As Variant, i As Long
    If mReady Then Exit Sub

    cells = Table("data_Fold", 2)
    ReDim Folds(0 To 65535)
    For i = 1 To UBound(cells, 1)
        Folds(CLng(cells(i, 1))) = CStr(cells(i, 2))
    Next i

    cells = Table("data_Books", 4)
    BookCount = UBound(cells, 1)
    ReDim BookNames(0 To BookCount - 1)
    ReDim BookAliases(0 To BookCount - 1)
    ReDim BookSources(0 To BookCount - 1)
    For i = 1 To BookCount
        BookNames(i - 1) = CStr(cells(i, 2))
        BookAliases(i - 1) = CStr(cells(i, 3))
        BookSources(i - 1) = CStr(cells(i, 4))
    Next i

    cells = Table("data_Versions", 3)
    For i = 1 To VERSION_COUNT
        Texts(i).Code = CStr(cells(i, 1))
        Texts(i).Title = CStr(cells(i, 2))
        Texts(i).Note = CStr(cells(i, 3))
        LoadText i
    Next i
    mReady = True
End Sub

''' <summary>
''' Reads the verses of one version into memory.
''' </summary>
''' <param name="version">The version's number.</param>
Private Sub LoadText(ByVal version As Long)
    Dim cells As Variant, i As Long, n As Long, keys() As Long, words() As String, unnumbered() As Boolean
    cells = Table("data_" & Texts(version).Code, 3)
    n = UBound(cells, 1)
    ReDim keys(1 To n)
    ReDim words(1 To n)
    ReDim unnumbered(1 To n)
    For i = 1 To n
        keys(i) = CLng(cells(i, 1))
        words(i) = CStr(cells(i, 2))
        unnumbered(i) = (CStr(cells(i, 3)) = "p")
    Next i
    Texts(version).Count = n
    Texts(version).Keys = keys
    Texts(version).Words = words
    Texts(version).Unnumbered = unnumbered
End Sub

''' <summary>
''' Reads the vocabulary and prepares the lower-case text, which only the word searches need. Only the first call
''' does anything.
''' </summary>
Public Sub LoadWords()
    Dim cells As Variant, i As Long, version As Long, n As Long, index As CDict
    LoadData
    If Not WordIndex Is Nothing Then Exit Sub
    For version = KJV To ETH
        LoadLower version
    Next version
    cells = Table("data_Words", 4)
    n = UBound(cells, 1)
    ReDim WordStems(1 To n)
    ReDim WordSpread(1 To n, 1 To 2)
    Set index = New CDict
    For i = 1 To n
        index.Add CStr(cells(i, 1)), 0
        WordStems(i) = CStr(cells(i, 2))
        WordSpread(i, KJV) = CLng(cells(i, 3))
        WordSpread(i, ETH) = CLng(cells(i, 4))
    Next i
    Set WordIndex = index
End Sub

''' <summary>
''' Prepares the lower-case text of one version.
''' </summary>
''' <param name="version">The version's number.</param>
Private Sub LoadLower(ByVal version As Long)
    Dim i As Long, lower() As String
    ReDim lower(1 To Texts(version).Count)
    For i = 1 To Texts(version).Count
        lower(i) = Plain(Texts(version).Words(i))
    Next i
    Texts(version).Lower = lower
End Sub

''' <summary>
''' Lower case, with straight apostrophes.
''' </summary>
''' <param name="text">The text.</param>
''' <returns>The same text in the form that searches use.</returns>
Public Function Plain(ByVal text As String) As String
    Plain = Replace(LCase$(text), ChrW(8217), "'")
End Function

''' <summary>
''' Takes the accents off letters, so that Spanish book names and Greek words can be compared.
''' </summary>
''' <param name="text">The text.</param>
''' <returns>The text with plain letters.</returns>
Public Function Fold(ByVal text As String) As String
    Dim i As Long, code As Long, out As String
    For i = 1 To Len(text)
        code = AscW(Mid$(text, i, 1)) And &HFFFF&
        If Folds(code) = "" Then
            out = out & Mid$(text, i, 1)
        Else
            out = out & Folds(code)
        End If
    Next i
    Fold = out
End Function

''' <summary>
''' Finds a version by its code. Stops with a message if there is no such version.
''' </summary>
''' <param name="code">KJV, ETH or WLC, in upper or lower case. Empty means KJV.</param>
''' <returns>The version's number.</returns>
Public Function VersionOf(ByVal code As String) As Long
    Dim i As Long
    LoadData
    code = UCase$(Trim$(code))
    If code = "" Then code = "KJV"
    For i = 1 To VERSION_COUNT
        If Texts(i).Code = code Then
            VersionOf = i
            Exit Function
        End If
    Next i
    Fail "Remez doesn't have a version called " & Left$(code, 20) & ". It has KJV, ETH, WLC."
End Function

''' <summary>
''' Finds a version that words can be searched in. Stops with a message for the Hebrew Bible.
''' </summary>
''' <param name="code">KJV or ETH. Empty means KJV.</param>
''' <returns>The version's number.</returns>
Public Function EnglishVersion(ByVal code As String) As Long
    Dim version As Long
    version = VersionOf(code)
    If version = WLC Then Fail "Word search works on the English versions, KJV and ETH."
    EnglishVersion = version
End Function

''' <summary>
''' Packs a verse's place into one number: book * 1,000,000 + chapter * 1,000 + verse.
''' </summary>
''' <param name="book">The book's number, from 0.</param>
''' <param name="chapter">The chapter.</param>
''' <param name="verse">The verse.</param>
''' <returns>The verse key.</returns>
Public Function VerseKey(ByVal book As Long, ByVal chapter As Long, ByVal verse As Long) As Long
    VerseKey = book * BOOK_KEY + chapter * 1000 + verse
End Function

''' <summary>
''' The book in a verse key.
''' </summary>
''' <param name="key">The verse key.</param>
''' <returns>The book's number, from 0.</returns>
Public Function KeyBook(ByVal key As Long) As Long
    KeyBook = key \ BOOK_KEY
End Function

''' <summary>
''' The chapter in a verse key.
''' </summary>
''' <param name="key">The verse key.</param>
''' <returns>The chapter.</returns>
Public Function KeyChapter(ByVal key As Long) As Long
    KeyChapter = (key Mod BOOK_KEY) \ 1000
End Function

''' <summary>
''' The verse in a verse key.
''' </summary>
''' <param name="key">The verse key.</param>
''' <returns>The verse.</returns>
Public Function KeyVerse(ByVal key As Long) As Long
    KeyVerse = key Mod 1000
End Function

''' <summary>
''' Finds the first verse at or after a place, by halving the range again and again.
''' </summary>
''' <param name="version">The version's number.</param>
''' <param name="key">The verse key to look for.</param>
''' <returns>The verse's row, or one past the last row if there is none.</returns>
Public Function RowFrom(ByVal version As Long, ByVal key As Long) As Long
    Dim low As Long, high As Long, middle As Long
    low = 1
    high = Texts(version).Count + 1
    Do While low < high
        middle = (low + high) \ 2
        If Texts(version).Keys(middle) < key Then
            low = middle + 1
        Else
            high = middle
        End If
    Loop
    RowFrom = low
End Function

''' <summary>
''' The reference of a stored verse.
''' </summary>
''' <param name="version">The version's number.</param>
''' <param name="row">The verse's row.</param>
''' <returns>The reference, such as John 3:16.</returns>
Public Function RowLabel(ByVal version As Long, ByVal row As Long) As String
    RowLabel = KeyLabel(Texts(version).Keys(row), Texts(version).Unnumbered(row))
End Function

''' <summary>
''' Writes a verse key as a reference. Texts printed without verse numbers are cited by paragraph.
''' </summary>
''' <param name="key">The verse key.</param>
''' <param name="unnumbered">True if the text has no verse numbers.</param>
''' <returns>The reference, such as John 3:16.</returns>
Public Function KeyLabel(ByVal key As Long, ByVal unnumbered As Boolean) As String
    Dim chapter As String
    chapter = CStr(KeyChapter(key))
    If chapter = "0" Then chapter = "Prologue"
    KeyLabel = BookNames(KeyBook(key)) & " " & chapter & IIf(unnumbered, " " & ChrW(182), ":") & KeyVerse(key)
End Function
