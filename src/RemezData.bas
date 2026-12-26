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

Public Sub Fail(ByVal message As String)
    ' For mistakes a person can fix. The message is shown as it is.
    Err.Raise REMEZ_ERROR, "Remez", message
End Sub

Public Function Sheet(ByVal title As String) As Object
    Set Sheet = ThisWorkbook.Worksheets(title)
End Function

Public Function Table(ByVal title As String, ByVal columnCount As Long) As Variant
    ' A whole data sheet as a two-dimensional array. The data starts in A1.
    Dim source As Object
    Set source = Sheet(title)
    Table = source.Range(source.Cells(1, 1), source.Cells(source.UsedRange.Rows.Count, columnCount)).Value
End Function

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

Public Sub LoadWords()
    ' The vocabulary and the lower-case text are only needed for word searches.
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

Private Sub LoadLower(ByVal version As Long)
    Dim i As Long, lower() As String
    ReDim lower(1 To Texts(version).Count)
    For i = 1 To Texts(version).Count
        lower(i) = Plain(Texts(version).Words(i))
    Next i
    Texts(version).Lower = lower
End Sub

Public Function Plain(ByVal text As String) As String
    ' Lower case, with straight apostrophes.
    Plain = Replace(LCase$(text), ChrW(8217), "'")
End Function

Public Function Fold(ByVal text As String) As String
    ' Letters without their accents: Genesis for its Spanish spelling, and plain Greek letters.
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

Public Function EnglishVersion(ByVal code As String) As Long
    Dim version As Long
    version = VersionOf(code)
    If version = WLC Then Fail "Word search works on the English versions, KJV and ETH."
    EnglishVersion = version
End Function

Public Function VerseKey(ByVal book As Long, ByVal chapter As Long, ByVal verse As Long) As Long
    VerseKey = book * BOOK_KEY + chapter * 1000 + verse
End Function

Public Function KeyBook(ByVal key As Long) As Long
    KeyBook = key \ BOOK_KEY
End Function

Public Function KeyChapter(ByVal key As Long) As Long
    KeyChapter = (key Mod BOOK_KEY) \ 1000
End Function

Public Function KeyVerse(ByVal key As Long) As Long
    KeyVerse = key Mod 1000
End Function

Public Function RowFrom(ByVal version As Long, ByVal key As Long) As Long
    ' The first verse at or after a key. One past the end if there is none.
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

Public Function RowLabel(ByVal version As Long, ByVal row As Long) As String
    RowLabel = KeyLabel(Texts(version).Keys(row), Texts(version).Unnumbered(row))
End Function

Public Function KeyLabel(ByVal key As Long, ByVal unnumbered As Boolean) As String
    ' Texts printed without verse numbers are cited by paragraph.
    Dim chapter As String
    chapter = CStr(KeyChapter(key))
    If chapter = "0" Then chapter = "Prologue"
    KeyLabel = BookNames(KeyBook(key)) & " " & chapter & IIf(unnumbered, " " & ChrW(182), ":") & KeyVerse(key)
End Function
