' ============================================================================
' Remez for Excel
' File: RemezLibrary.bas
' Author: Angel Hernandez (me@angelhernandezm.com)
' Description:
' Everything Remez can look up. No AI here: each answer is worked out from the
' stored texts.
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

Public Const MAX_VERSES As Long = 200

Private Const STOPWORDS As String = "|a|about|after|against|all|also|am|an|and|any|are|art|as|at|away|be|because|been" & _
    "|before|behold|being|but|by|came|can|cannot|come|cometh|could|day|days|did|do|doest|dost|doth|down|even|every|for" & _
    "|forth|from|gave|go|goes|had|hast|hath|have|having|he|her|hers|him|himself|his|how|i|if|in|into|is|it|its|let|made" & _
    "|make|man|may|me|men|mine|more|much|my|neither|no|nor|not|now|o|of|off|on|one|only|or|other|our|out|over|own|put|said" & _
    "|saith|saw|say|saying|says|see|shall|she|should|so|some|such|take|than|that|the|thee|their|them|themselves|then|thence" & _
    "|there|therefore|these|they|thine|thing|things|this|those|thou|though|thus|thy|till|to|too|took|unto|up|upon|us|very" & _
    "|was|we|went|were|what|when|where|wherefore|which|while|who|whom|whose|why|will|with|within|without|would|ye|yea|yes" & _
    "|yet|you|your|yours|"

Public Type TPassage
    Version As Long
    Book As Long
    Count As Long
    FirstRow As Long
    Shortened As Boolean
End Type

Public Type TSearch
    Version As Long
    Matched As String           ' all, any or none
    Total As Long
    Count As Long
    Rows() As Long
End Type

Public Type TPattern
    Version As Long
    Verses As Long
    Uses As Long
    Forms As String
    FirstRow As Long
    LastRow As Long
    PerBook() As Long
    CompanyCount As Long
    Company() As String
    CompanyVerses() As Long
    CompanyLift() As Double
End Type

Public Type TShared
    Count As Long
    Words() As String
    Spread() As Long
End Type

Public Type TNumber
    Value As String
    Version As Long
    HasMeaning As Boolean
    Theme As String
    InText As String
    Tradition As String
    KeyVerses As String         ' references with a bar between them
    Total As Long
    PerBook() As Long
    Rows() As Long
    Phrases() As String
End Type

Public Type TLinks
    Version As Long
    Count As Long
    Refs() As String
    Votes() As Long
    Passages() As String
    Note As String
End Type

Private Type TTerm              ' a searched word, or several words that must stay together
    Length As Long
    Forms() As String           ' each word's forms with bars around them: |water|waters|
    First() As String           ' the first word's forms
End Type

' Passages -----------------------------------------------------------------------

''' <summary>
''' Finds a passage. Stops with a message if the version doesn't have it.
''' </summary>
''' <param name="reference">The passage, such as John 3:16-18.</param>
''' <param name="version">The version's number.</param>
''' <returns>Where its verses are. A passage of more than MAX_VERSES is shortened.</returns>
Public Function Passage(ByVal reference As String, ByVal version As Long) As TPassage
    Dim r As TRef, out As TPassage, last As Long
    r = ParseRef(reference)
    out.Version = version
    out.Book = r.Book
    out.FirstRow = RowFrom(version, r.FirstKey)
    last = RowFrom(version, r.LastKey + 1) - 1
    out.Count = last - out.FirstRow + 1
    If out.Count < 1 Then Fail Left$(reference, 80) & " is not in " & Texts(version).Title & "."
    If out.Count > MAX_VERSES Then
        out.Count = MAX_VERSES
        out.Shortened = True
    End If
    Passage = out
End Function

''' <summary>
''' Tells whether a version has any verse of a passage.
''' </summary>
''' <param name="reference">The passage, such as 1 Enoch 10.</param>
''' <param name="version">The version's number.</param>
''' <returns>True if it has at least one.</returns>
Public Function HasPassage(ByVal reference As String, ByVal version As Long) As Boolean
    Dim r As TRef
    r = ParseRef(reference)
    HasPassage = RowFrom(version, r.LastKey + 1) > RowFrom(version, r.FirstKey)
End Function

''' <summary>
''' Writes the reference of a run of verses.
''' </summary>
''' <param name="version">The version's number.</param>
''' <param name="firstRow">The row of the first verse.</param>
''' <param name="count">How many verses there are.</param>
''' <returns>The reference, such as Genesis 1:31-2:3.</returns>
Public Function PassageLabel(ByVal version As Long, ByVal firstRow As Long, ByVal count As Long) As String
    Dim first As Long, last As Long, out As String
    first = Texts(version).Keys(firstRow)
    last = Texts(version).Keys(firstRow + count - 1)
    out = RowLabel(version, firstRow)
    If last <> first Then
        out = out & "-" & IIf(KeyChapter(last) = KeyChapter(first), "", KeyChapter(last) & ":") & KeyVerse(last)
    End If
    PassageLabel = out
End Function

''' <summary>
''' Tells where a book's text comes from.
''' </summary>
''' <param name="version">The version's number.</param>
''' <param name="book">The book's number.</param>
''' <returns>The note for this book, or else the one for the whole version.</returns>
Public Function SourceNote(ByVal version As Long, ByVal book As Long) As String
    If version = ETH And BookSources(book) <> "" Then
        SourceNote = BookSources(book)
    Else
        SourceNote = Texts(version).Note
    End If
End Function

' Comparing ----------------------------------------------------------------------

''' <summary>
''' Finds the runs of words that differ between two texts. Case and punctuation don't count.
''' </summary>
''' <param name="first">One text.</param>
''' <param name="second">The other text.</param>
''' <param name="onlyFirst">Receives the words that only the first has, with slashes between the runs.</param>
''' <param name="onlySecond">Receives the words that only the second has.</param>
Public Sub WordDifferences(ByVal first As String, ByVal second As String, ByRef onlyFirst As String, ByRef onlySecond As String)
    Dim a() As String, b() As String, plainA() As String, plainB() As String
    Dim inA() As Boolean, inB() As Boolean, i As Long
    a = Split(Application.WorksheetFunction.Trim(first), " ")
    b = Split(Application.WorksheetFunction.Trim(second), " ")
    ReDim plainA(0 To UBound(a)): ReDim inA(0 To UBound(a))
    ReDim plainB(0 To UBound(b)): ReDim inB(0 To UBound(b))
    For i = 0 To UBound(a)
        plainA(i) = BareWord(a(i))
    Next i
    For i = 0 To UBound(b)
        plainB(i) = BareWord(b(i))
    Next i
    MatchRuns plainA, plainB, 0, UBound(a), 0, UBound(b), inA, inB
    onlyFirst = Unmatched(a, inA)
    onlySecond = Unmatched(b, inB)
End Sub

''' <summary>
''' Reduces a word to its lower-case letters, digits and apostrophes, so it can be compared.
''' </summary>
''' <param name="word">The word as it is printed.</param>
''' <returns>The bare word.</returns>
Private Function BareWord(ByVal word As String) As String
    Dim i As Long, out As String
    word = Plain(word)
    For i = 1 To Len(word)
        If IsWordChar(Mid$(word, i, 1)) Or Mid$(word, i, 1) = "'" Then out = out & Mid$(word, i, 1)
    Next i
    BareWord = out
End Function

''' <summary>
''' Marks the longest run of words that two texts share, then does the same on each side of it.
''' </summary>
''' <param name="a">The words of one text.</param>
''' <param name="b">The words of the other text.</param>
''' <param name="a1">The first word of a to look at.</param>
''' <param name="a2">The last word of a to look at.</param>
''' <param name="b1">The first word of b to look at.</param>
''' <param name="b2">The last word of b to look at.</param>
''' <param name="inA">Receives True for each word of a that is shared.</param>
''' <param name="inB">Receives True for each word of b that is shared.</param>
Private Sub MatchRuns(ByRef a() As String, ByRef b() As String, ByVal a1 As Long, ByVal a2 As Long, _
                      ByVal b1 As Long, ByVal b2 As Long, ByRef inA() As Boolean, ByRef inB() As Boolean)
    Dim i As Long, j As Long, k As Long, best As Long, bestA As Long, bestB As Long
    If a1 > a2 Or b1 > b2 Then Exit Sub
    For i = a1 To a2
        If a2 - i + 1 <= best Then Exit For
        For j = b1 To b2
            If a(i) = b(j) Then
                k = 1
                Do While i + k <= a2 And j + k <= b2
                    If a(i + k) <> b(j + k) Then Exit Do
                    k = k + 1
                Loop
                If k > best Then best = k: bestA = i: bestB = j
            End If
        Next j
    Next i
    If best = 0 Then Exit Sub
    For k = 0 To best - 1
        inA(bestA + k) = True
        inB(bestB + k) = True
    Next k
    MatchRuns a, b, a1, bestA - 1, b1, bestB - 1, inA, inB
    MatchRuns a, b, bestA + best, a2, bestB + best, b2, inA, inB
End Sub

''' <summary>
''' Joins the words that weren't marked as shared.
''' </summary>
''' <param name="words">The words of a text.</param>
''' <param name="matched">Which of them are shared.</param>
''' <returns>The other words, with slashes between the runs.</returns>
Private Function Unmatched(ByRef words() As String, ByRef matched() As Boolean) As String
    Dim i As Long, out As String, joined As Boolean
    For i = 0 To UBound(words)
        If matched(i) Then
            joined = False
        Else
            out = out & IIf(out = "", "", IIf(joined, " ", " / ")) & words(i)
            joined = True
        End If
    Next i
    Unmatched = out
End Function

''' <summary>
''' Finds the less common words that two passages share, the rarest first.
''' </summary>
''' <param name="first">One passage.</param>
''' <param name="second">The other passage.</param>
''' <returns>Up to 40 words, each with the number of verses in the whole text that use it.</returns>
Public Function SharedWords(ByRef first As TPassage, ByRef second As TPassage) As TShared
    Dim a As CDict, b As CDict, out As TShared, i As Long, at As Long, word As String
    Dim scores() As Double, order() As Long, n As Long, names() As String
    Dim words() As String, spread() As Long
    LoadWords
    Set a = CountWords(first)
    Set b = CountWords(second)
    ReDim names(1 To a.Count + 1)
    For i = 1 To a.Count
        word = a.KeyAt(i)
        If Len(word) > 2 And b.Find(word) > 0 And Not IsCommon(word) Then
            n = n + 1
            names(n) = word
            at = WordIndex.Find(word)
        End If
    Next i
    out.Count = n
    If n > 0 Then
        SortNames names, n
        ReDim scores(1 To n)
        For i = 1 To n
            at = WordIndex.Find(names(i))
            If at > 0 Then scores(i) = -WordSpread(at, first.Version)
        Next i
        SortDown scores, n, order
        If n > 40 Then out.Count = 40
        ReDim words(1 To out.Count)
        ReDim spread(1 To out.Count)
        For i = 1 To out.Count
            words(i) = names(order(i))
            spread(i) = -scores(order(i))
        Next i
        out.Words = words
        out.Spread = spread
    End If
    SharedWords = out
End Function

''' <summary>
''' Counts the words of a passage.
''' </summary>
''' <param name="p">The passage.</param>
''' <returns>Each word with the number of times it appears.</returns>
Private Function CountWords(ByRef p As TPassage) As CDict
    Dim out As CDict, i As Long, word As Variant
    Set out = New CDict
    For i = p.FirstRow To p.FirstRow + p.Count - 1
        For Each word In Split(WordsOf(Texts(p.Version).Lower(i)), " ")
            If word <> "" Then out.Add CStr(word), 1
        Next word
    Next i
    Set CountWords = out
End Function

''' <summary>
''' Tells whether a word is too common to say anything, such as "the" or "unto".
''' </summary>
''' <param name="word">The word, in lower case.</param>
''' <returns>True if it is on the list of common words.</returns>
Private Function IsCommon(ByVal word As String) As Boolean
    IsCommon = InStr(STOPWORDS, "|" & word & "|") > 0
End Function

''' <summary>
''' Turns everything but words into spaces. An apostrophe inside a word stays.
''' </summary>
''' <param name="text">The text, in lower case.</param>
''' <returns>The text, just as long, with only its words left.</returns>
Public Function WordsOf(ByVal text As String) As String
    Dim i As Long, code As Long, inWord As Boolean, hadMark As Boolean
    For i = 1 To Len(text)
        code = AscW(Mid$(text, i, 1))
        If code >= 97 And code <= 122 Then
            inWord = True
        ElseIf code = 39 And inWord And Not hadMark And Mid$(text, i + 1, 1) Like "[a-z]" Then
            hadMark = True
        Else
            Mid$(text, i, 1) = " "
            inWord = False
            hadMark = False
        End If
    Next i
    WordsOf = text
End Function

' Searching ------------------------------------------------------------------------

''' <summary>
''' Tells whether a character can be part of a word.
''' </summary>
''' <param name="letter">One character, or nothing.</param>
''' <returns>True for letters and digits.</returns>
Private Function IsWordChar(ByVal letter As String) As Boolean
    Dim code As Long
    If letter = "" Then Exit Function
    code = AscW(letter) And &HFFFF&
    If code < 128 Then
        IsWordChar = (code >= 97 And code <= 122) Or (code >= 48 And code <= 57) Or (code >= 65 And code <= 90)
    Else
        IsWordChar = code >= 192 And code <> 215 And code <> 247 And (code < &H2000& Or code > &H303F&)
    End If
End Function

''' <summary>
''' Splits what was typed into the words to search for. Words in double quotes stay together. Stops with a message
''' if there are none.
''' </summary>
''' <param name="query">What was typed.</param>
''' <param name="terms">Receives the words and phrases, 20 at most.</param>
''' <returns>How many there are.</returns>
Private Function ReadTerms(ByVal query As String, ByRef terms() As TTerm) As Long
    Dim parts() As String, i As Long, word As Variant, n As Long
    query = Replace(Replace(Left$(query, 300), ChrW(8220), """"), ChrW(8221), """")
    ReDim terms(1 To 20)
    parts = Split(query, """")
    For i = 0 To UBound(parts)
        If i Mod 2 = 1 And i < UBound(parts) Then
            AddTerm terms, n, parts(i)
        Else
            For Each word In Split(Replace(parts(i), vbLf, " "), " ")
                AddTerm terms, n, CStr(word)
            Next word
        End If
    Next i
    If n = 0 Then Fail "Type a word or phrase to search for."
    ReadTerms = n
End Function

''' <summary>
''' Adds one word or phrase to the search.
''' </summary>
''' <param name="terms">The words and phrases so far.</param>
''' <param name="n">How many there are. Goes up by one, unless the list is full or the text has no word in
''' it.</param>
''' <param name="text">The word or phrase.</param>
Private Sub AddTerm(ByRef terms() As TTerm, ByRef n As Long, ByVal text As String)
    Dim i As Long, clean As String, tokens() As String, token As Variant, at As Long, count As Long, forms() As String
    If n = 20 Then Exit Sub
    text = Fold(Plain(text))
    For i = 1 To Len(text)
        If IsWordChar(Mid$(text, i, 1)) Then clean = clean & Mid$(text, i, 1) Else clean = clean & " "
    Next i
    tokens = Split(clean, " ")
    For i = 0 To UBound(tokens)
        If tokens(i) <> "" Then at = at + 1
    Next i
    If at = 0 Then Exit Sub
    ReDim forms(1 To at)
    For Each token In tokens
        If token <> "" Then
            count = count + 1
            forms(count) = FormsOf(CStr(token))
        End If
    Next token
    n = n + 1
    terms(n).Length = count
    terms(n).Forms = forms
    terms(n).First = Split(Mid$(forms(1), 2, Len(forms(1)) - 2), "|")
End Sub

''' <summary>
''' Finds every word in the texts with the same stem as a word.
''' </summary>
''' <param name="word">The word, in lower case.</param>
''' <returns>The forms with bars around each one, such as |water|waters|watered|, or the word itself if the texts
''' don't have it.</returns>
Private Function FormsOf(ByVal word As String) As String
    Dim stem As String, i As Long, ending As Variant, out As String, at As Long
    at = WordIndex.Find(word)
    If at > 0 Then stem = WordStems(at)
    If stem = "" Then
        For Each ending In Array("s", "es", "ed", "ing", "eth", "est", "ly")
            If Len(word) > Len(ending) + 2 And Right$(word, Len(ending)) = ending Then
                at = WordIndex.Find(Left$(word, Len(word) - Len(ending)))
                If at > 0 Then stem = WordStems(at)
                If stem <> "" Then Exit For
            End If
        Next ending
    End If
    If stem = "" Then stem = word
    For i = 1 To WordIndex.Count
        If WordStems(i) = stem Then out = out & "|" & WordIndex.KeyAt(i)
    Next i
    If out = "" Then out = "|" & word
    FormsOf = out & "|"
End Function

''' <summary>
''' Finds a word or phrase in a verse.
''' </summary>
''' <param name="text">The verse, in lower case.</param>
''' <param name="term">What to look for.</param>
''' <param name="starts">Receives where each one starts.</param>
''' <param name="ends">Receives where each one ends.</param>
''' <returns>How many times it appears.</returns>
Private Function Hits(ByRef text As String, ByRef term As TTerm, ByRef starts() As Long, ByRef ends() As Long) As Long
    Dim f As Long, form As String, at As Long, last As Long, n As Long
    For f = 0 To UBound(term.First)
        form = term.First(f)
        at = InStr(1, text, form, vbBinaryCompare)
        Do While at > 0
            last = 0
            If Not IsWordChar(Mid$(text, at + Len(form), 1)) Then
                If at = 1 Then
                    last = RestOfTerm(text, term, at + Len(form))
                ElseIf Not IsWordChar(Mid$(text, at - 1, 1)) Then
                    last = RestOfTerm(text, term, at + Len(form))
                End If
            End If
            If last > 0 Then
                n = n + 1
                If n > UBound(starts) Then
                    ReDim Preserve starts(1 To n * 2)
                    ReDim Preserve ends(1 To n * 2)
                End If
                starts(n) = at
                ends(n) = last
            End If
            at = InStr(at + Len(form), text, form, vbBinaryCompare)
        Loop
    Next f
    Hits = n
End Function

''' <summary>
''' Checks whether the other words of a phrase follow its first one.
''' </summary>
''' <param name="text">The verse, in lower case.</param>
''' <param name="term">The phrase.</param>
''' <param name="at">The place after its first word.</param>
''' <returns>Where the phrase ends, or 0 if it doesn't follow.</returns>
Private Function RestOfTerm(ByRef text As String, ByRef term As TTerm, ByVal at As Long) As Long
    Dim k As Long, start As Long
    For k = 2 To term.Length
        Do While at <= Len(text)
            If IsWordChar(Mid$(text, at, 1)) Then Exit Do
            at = at + 1
        Loop
        start = at
        Do While IsWordChar(Mid$(text, at, 1))
            at = at + 1
        Loop
        If at = start Then Exit Function
        If InStr(term.Forms(k), "|" & Mid$(text, start, at - start) & "|") = 0 Then Exit Function
    Next k
    RestOfTerm = at - 1
End Function

''' <summary>
''' Finds the verses that have all the words or, if there are none, any of them. The best matches come first.
''' </summary>
''' <param name="query">The words. Double quotes keep a phrase together.</param>
''' <param name="version">The version's number: KJV or ETH.</param>
''' <param name="bookName">A book to stay within. Empty means all of them.</param>
''' <param name="limit">How many verses to return at most.</param>
''' <returns>The verses' rows, how many there are in all, and whether they have all the words or any.</returns>
Public Function Search(ByVal query As String, ByVal version As Long, ByVal bookName As String, ByVal limit As Long) As TSearch
    Dim out As TSearch, terms() As TTerm, n As Long, t As Long, row As Long, firstRow As Long, lastRow As Long
    Dim counts() As Long, spread() As Long, starts() As Long, ends() As Long, found As Long, allFound As Long, anyFound As Long
    Dim scores() As Double, rows() As Long, order() As Long, total As Long, average As Double, book As Long, need As Long, best() As Long
    LoadWords
    out.Version = version
    out.Matched = "none"
    n = ReadTerms(query, terms)
    firstRow = 1
    lastRow = Texts(version).Count
    If Trim$(bookName) <> "" Then
        book = FindBook(bookName)
        If book < 0 Then Fail "I don't know a book called " & Quoted(Left$(bookName, 40)) & "."
        firstRow = RowFrom(version, VerseKey(book, 0, 0))
        lastRow = RowFrom(version, VerseKey(book + 1, 0, 0)) - 1
    End If
    ReDim starts(1 To 16): ReDim ends(1 To 16)
    ReDim spread(1 To n)
    If lastRow >= firstRow Then
        ReDim counts(firstRow To lastRow, 0 To n)
        For row = firstRow To lastRow
            found = 0
            For t = 1 To n
                counts(row, t) = Hits(Texts(version).Lower(row), terms(t), starts, ends)
                If counts(row, t) > 0 Then found = found + 1: spread(t) = spread(t) + 1
            Next t
            counts(row, 0) = found
            If found = n Then allFound = allFound + 1
            If found > 0 Then anyFound = anyFound + 1
            average = average + Len(Texts(version).Lower(row))
        Next row
        average = average / (lastRow - firstRow + 1)
    End If
    If allFound > 0 Then
        out.Matched = "all": out.Total = allFound: need = n
    ElseIf anyFound > 0 Then
        out.Matched = "any": out.Total = anyFound: need = 1
    Else
        Search = out
        Exit Function
    End If
    total = out.Total
    ReDim scores(1 To total): ReDim rows(1 To total)
    found = 0
    For row = firstRow To lastRow
        If counts(row, 0) >= need Then
            found = found + 1
            rows(found) = row
            For t = 1 To n
                If counts(row, t) > 0 Then scores(found) = scores(found) + Relevance(counts(row, t), spread(t), _
                    lastRow - firstRow + 1, Len(Texts(version).Lower(row)) / average)
            Next t
        End If
    Next row
    SortDown scores, total, order
    out.Count = total
    If out.Count > limit Then out.Count = limit
    ReDim best(1 To out.Count)
    For t = 1 To out.Count
        best(t) = rows(order(t))
    Next t
    out.Rows = best
    Search = out
End Function

''' <summary>
''' Rates how well a verse matches one word, with the usual BM25 formula: rare words count for more, and long verses
''' for less.
''' </summary>
''' <param name="uses">How many times the verse has the word.</param>
''' <param name="spread">How many verses have the word.</param>
''' <param name="verses">How many verses were searched.</param>
''' <param name="length">The verse's length, compared with the average.</param>
''' <returns>The rating. Higher is better.</returns>
Private Function Relevance(ByVal uses As Long, ByVal spread As Long, ByVal verses As Long, ByVal length As Double) As Double
    Dim rarity As Double
    rarity = Log((verses - spread + 0.5) / (spread + 0.5))
    If rarity < 0.000001 Then rarity = 0.000001
    Relevance = rarity * uses * 2.2 / (uses + 1.2 * (0.25 + 0.75 * length))
End Function

''' <summary>
''' Finds where a word or phrase appears across the books, and which words keep it company. Stops with a message if
''' it doesn't appear.
''' </summary>
''' <param name="query">The word or phrase. Double quotes keep a phrase together.</param>
''' <param name="version">The version's number: KJV or ETH.</param>
''' <returns>The counts, the forms, the first and last verse, the verses for each book, and up to 15
''' companions.</returns>
Public Function WordPattern(ByVal query As String, ByVal version As Long) As TPattern
    Dim out As TPattern, terms() As TTerm, n As Long, t As Long, row As Long, k As Long, h As Long, uses As Long
    Dim starts() As Long, ends() As Long, text As String, rest As String, forms As CDict, company As CDict, hit As Boolean
    Dim word As Variant, seen() As Long, at As Long, scores() As Double, order() As Long, lift As Double, enough As Double
    Dim perBook() As Long, names() As String, verses() As Long, lifts() As Double
    LoadWords
    n = ReadTerms(query, terms)
    out.Version = version
    ReDim perBook(0 To BookCount - 1)
    ReDim starts(1 To 16): ReDim ends(1 To 16)
    ReDim seen(1 To WordIndex.Count + 1000)
    Set forms = New CDict
    Set company = New CDict
    For row = 1 To Texts(version).Count
        text = Texts(version).Lower(row)
        hit = True
        For t = 1 To n
            If Hits(text, terms(t), starts, ends) = 0 Then hit = False: Exit For
        Next t
        If hit Then
            out.Verses = out.Verses + 1
            If out.FirstRow = 0 Then out.FirstRow = row
            out.LastRow = row
            k = KeyBook(Texts(version).Keys(row))
            perBook(k) = perBook(k) + 1
            rest = text
            For t = 1 To n
                uses = Hits(text, terms(t), starts, ends)
                For h = 1 To uses
                    out.Uses = out.Uses + 1
                    forms.Add Mid$(text, starts(h), ends(h) - starts(h) + 1), 1
                    Mid$(rest, starts(h), ends(h) - starts(h) + 1) = Space$(ends(h) - starts(h) + 1)
                Next h
            Next t
            For Each word In Split(WordsOf(rest), " ")
                If Len(word) > 2 Then
                    at = company.Add(CStr(word), 0)
                    If at > UBound(seen) Then
                        ReDim Preserve seen(1 To at * 2)
                    End If
                    If seen(at) <> row Then seen(at) = row: company.Add CStr(word), 1
                End If
            Next word
        End If
    Next row
    If out.Verses = 0 Then Fail Quoted(Left$(query, 80)) & " does not appear in " & Texts(version).Title & "."

    ReDim scores(1 To forms.Count)
    For k = 1 To forms.Count
        scores(k) = forms.ValueAt(k)
    Next k
    SortDown scores, forms.Count, order
    For k = 1 To forms.Count
        If k > 12 Then Exit For
        out.Forms = out.Forms & IIf(k > 1, ", ", "") & forms.KeyAt(order(k)) & " (" & forms.ValueAt(order(k)) & ")"
    Next k

    ' Favours words that are both frequent here and unusual elsewhere.
    ReDim scores(1 To company.Count + 1)
    enough = out.Verses * 0.02
    If enough < 3 Then enough = 3
    For k = 1 To company.Count
        If company.ValueAt(k) >= enough Then
            lift = LiftOf(company, k, out)
            If lift > 1.5 And Not IsCommon(company.KeyAt(k)) Then scores(k) = company.ValueAt(k) * Log(lift)
        End If
    Next k
    SortDown scores, company.Count + 1, order
    ReDim names(1 To 15)
    ReDim verses(1 To 15)
    ReDim lifts(1 To 15)
    For k = 1 To company.Count
        If k > 15 Then Exit For
        If scores(order(k)) <= 0 Then Exit For
        out.CompanyCount = k
        names(k) = company.KeyAt(order(k))
        verses(k) = company.ValueAt(order(k))
        lifts(k) = LiftOf(company, order(k), out)
    Next k
    out.PerBook = perBook
    out.Company = names
    out.CompanyVerses = verses
    out.CompanyLift = lifts
    WordPattern = out
End Function

''' <summary>
''' Works out how many times more often than usual a word appears in the matching verses.
''' </summary>
''' <param name="company">The words in those verses, with how many of the verses have each.</param>
''' <param name="k">The word's position in that list.</param>
''' <param name="p">The pattern the verses belong to.</param>
''' <returns>The factor, or 0 if the word isn't in the vocabulary.</returns>
Private Function LiftOf(ByVal company As CDict, ByVal k As Long, ByRef p As TPattern) As Double
    Dim at As Long
    at = WordIndex.Find(company.KeyAt(k))
    If at = 0 Then Exit Function
    If WordSpread(at, p.Version) = 0 Then Exit Function
    LiftOf = (company.ValueAt(k) / p.Verses) / (WordSpread(at, p.Version) / Texts(p.Version).Count)
End Function

' Numbers ----------------------------------------------------------------------------

''' <summary>
''' Finds a number's traditional meaning and the verses that state it. Stops with a message if it isn't a whole
''' number of 1 or more.
''' </summary>
''' <param name="typed">The number as it was typed. Commas and spaces are fine.</param>
''' <param name="version">The version's number: KJV or ETH.</param>
''' <returns>The meaning, if there is one, and the verses.</returns>
Public Function LookUpNumber(ByVal typed As String, ByVal version As Long) As TNumber
    Dim out As TNumber, cells As Variant, i As Long, parts() As String, pair() As String, value As String, book As Long
    Dim rows() As Long, phrases() As String, perBook() As Long
    LoadData
    value = Replace(Replace(Trim$(typed), ",", ""), " ", "")
    If value = "" Or Len(value) > 15 Or value Like "*[!0-9]*" Then Fail "Choose a whole number of 1 or more."
    value = Format$(CDbl(value), "0")
    If value = "0" Then Fail "Choose a whole number of 1 or more."
    out.Value = value
    out.Version = version
    ReDim perBook(0 To BookCount - 1)
    out.PerBook = perBook
    cells = Table("data_Meanings", 5)
    For i = 1 To UBound(cells, 1)
        If CStr(cells(i, 1)) = value Then
            out.HasMeaning = True
            out.Theme = CStr(cells(i, 2))
            out.InText = CStr(cells(i, 3))
            out.Tradition = CStr(cells(i, 4))
            out.KeyVerses = CStr(cells(i, 5))
        End If
    Next i
    cells = Table("data_Numbers", 3)
    For i = 1 To UBound(cells, 1)
        If CStr(cells(i, 1)) = value And CStr(cells(i, 2)) = Texts(version).Code Then
            parts = Split(CStr(cells(i, 3)), "|")
            Exit For
        End If
        If i = UBound(cells, 1) Then
            LookUpNumber = out
            Exit Function
        End If
    Next i
    out.Total = UBound(parts) + 1
    ReDim rows(1 To out.Total)
    ReDim phrases(1 To out.Total)
    For i = 1 To out.Total
        pair = Split(parts(i - 1), ":")
        rows(i) = CLng(pair(0))
        phrases(i) = pair(1)
        book = KeyBook(Texts(version).Keys(rows(i)))
        perBook(book) = perBook(book) + 1
    Next i
    out.Rows = rows
    out.Phrases = phrases
    out.PerBook = perBook
    LookUpNumber = out
End Function

' Cross-references ---------------------------------------------------------------------

''' <summary>
''' Finds the passages that readers link to this one in the OpenBible.info dataset, the ones voted most useful
''' first.
''' </summary>
''' <param name="reference">The passage, such as Genesis 22:8.</param>
''' <param name="version">The version to quote the linked passages from.</param>
''' <param name="limit">How many links to read at most.</param>
''' <returns>The linked passages with their votes, or a note if there are none.</returns>
Public Function CrossReferences(ByVal reference As String, ByVal version As Long, ByVal limit As Long) As TLinks
    Dim r As TRef, cells As Variant, out As TLinks, i As Long, link As Variant, pair() As String, found As CDict, at As Long
    Dim names() As String, scores() As Double, order() As Long, ends() As String, first As Long, last As Long, row As Long, n As Long
    Dim refs() As String, votes() As Long, passages() As String
    r = ParseRef(reference)
    out.Version = version
    Set found = New CDict
    cells = Table("data_Links", 2)
    For i = 1 To UBound(cells, 1)
        If CLng(cells(i, 1)) > r.LastKey Then Exit For
        If CLng(cells(i, 1)) >= r.FirstKey Then
            For Each link In Split(CStr(cells(i, 2)), "|")
                pair = Split(link, ":")
                at = found.Add(pair(0), 0)
                If CDbl(pair(1)) > found.ValueAt(at) Then found.SetValue at, CDbl(pair(1))
            Next link
        End If
    Next i
    If found.Count > 0 Then
        ReDim names(1 To found.Count): ReDim scores(1 To found.Count)
        For i = 1 To found.Count
            names(i) = found.KeyAt(i)
        Next i
        SortNames names, found.Count
        For i = 1 To found.Count
            scores(i) = found.ValueAt(found.Find(names(i)))
        Next i
        SortDown scores, found.Count, order
        ReDim refs(1 To limit)
        ReDim votes(1 To limit)
        ReDim passages(1 To limit)
        For i = 1 To found.Count
            If i > limit Then Exit For
            ends = Split(names(order(i)), "-")
            first = CLng(ends(0))
            last = first
            If UBound(ends) = 1 Then last = CLng(ends(1))
            row = RowFrom(version, first)
            n = last
            If KeyBook(last) <> KeyBook(first) Then n = VerseKey(KeyBook(first), KeyChapter(first), 999)
            n = RowFrom(version, n + 1) - row
            If n > 12 Then n = 12
            If n > 0 Then
                out.Count = out.Count + 1
                refs(out.Count) = LinkLabel(first, last)
                votes(out.Count) = scores(order(i))
                passages(out.Count) = JoinRows(version, row, n)
            End If
        Next i
        out.Refs = refs
        out.Votes = votes
        out.Passages = passages
    End If
    If out.Count = 0 Then
        If r.Book >= 66 Then
            out.Note = "The cross-reference dataset covers the 66 shared books only."
        Else
            out.Note = "The dataset has no links for this passage."
        End If
    End If
    CrossReferences = out
End Function

''' <summary>
''' Writes the reference of a linked passage.
''' </summary>
''' <param name="first">The verse key of its first verse.</param>
''' <param name="last">The verse key of its last verse.</param>
''' <returns>The reference. Only the first verse if the passage runs into another book.</returns>
Private Function LinkLabel(ByVal first As Long, ByVal last As Long) As String
    LinkLabel = KeyLabel(first, False)
    If last <> first And KeyBook(last) = KeyBook(first) Then
        LinkLabel = KeyLabel(first, False) & "-" & _
            IIf(KeyChapter(last) = KeyChapter(first), "", KeyChapter(last) & ":") & KeyVerse(last)
    End If
End Function

''' <summary>
''' Joins the text of some verses.
''' </summary>
''' <param name="version">The version's number.</param>
''' <param name="firstRow">The row of the first verse.</param>
''' <param name="n">How many verses to join.</param>
''' <returns>The text, with a space between the verses.</returns>
Public Function JoinRows(ByVal version As Long, ByVal firstRow As Long, ByVal n As Long) As String
    Dim i As Long, out As String
    For i = firstRow To firstRow + n - 1
        out = out & IIf(i > firstRow, " ", "") & Texts(version).Words(i)
    Next i
    JoinRows = out
End Function

' Sorting ---------------------------------------------------------------------------------

''' <summary>
''' Sorts scores from high to low without moving them. Equal scores keep their order.
''' </summary>
''' <param name="scores">The scores, from 1.</param>
''' <param name="n">How many there are.</param>
''' <param name="order">Receives the positions of the scores, the highest first.</param>
Public Sub SortDown(ByRef scores() As Double, ByVal n As Long, ByRef order() As Long)
    Dim a() As Long, b() As Long, width As Long, low As Long, middle As Long, high As Long, i As Long, j As Long, k As Long
    ReDim a(1 To n): ReDim b(1 To n)
    For i = 1 To n
        a(i) = i
    Next i
    width = 1
    Do While width < n
        For low = 1 To n Step 2 * width
            middle = low + width: If middle > n + 1 Then middle = n + 1
            high = low + 2 * width: If high > n + 1 Then high = n + 1
            i = low: j = middle
            For k = low To high - 1
                If i >= middle Then
                    b(k) = a(j): j = j + 1
                ElseIf j >= high Then
                    b(k) = a(i): i = i + 1
                ElseIf scores(a(j)) > scores(a(i)) Then
                    b(k) = a(j): j = j + 1
                Else
                    b(k) = a(i): i = i + 1
                End If
            Next k
        Next low
        For k = 1 To n
            a(k) = b(k)
        Next k
        width = width * 2
    Loop
    order = a
End Sub

''' <summary>
''' Sorts texts by their character codes, in place.
''' </summary>
''' <param name="names">The texts, from 1.</param>
''' <param name="n">How many there are.</param>
Private Sub SortNames(ByRef names() As String, ByVal n As Long)
    Dim i As Long, j As Long, gap As Long, held As String
    gap = n \ 2
    Do While gap > 0
        For i = gap + 1 To n
            held = names(i)
            j = i
            Do While j > gap
                If StrComp(names(j - gap), held, vbBinaryCompare) <= 0 Then Exit Do
                names(j) = names(j - gap)
                j = j - gap
            Loop
            names(j) = held
        Next i
        gap = gap \ 2
    Loop
End Sub
