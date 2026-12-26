' ============================================================================
' Remez for Excel
' File: RemezTools.bas
' Author: Angel Hernandez (me@angelhernandezm.com)
' Description:
' The lookups the AI may ask for. src/tools.json describes them to it. It gives
' the arguments as JSON and gets plain text back.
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

Private Const MOST_SHOWN As Long = 60

''' <summary>
''' Runs a lookup for the AI. A mistake in the request is an answer too: the AI reads it and tries again.
''' </summary>
''' <param name="name">The lookup's name, as in src/tools.json.</param>
''' <param name="given">Its arguments, as a JSON object.</param>
''' <returns>What was found, as plain text.</returns>
Public Function RunTool(ByVal name As String, ByVal given As String) As String
    On Error GoTo Wrong
    LoadData
    Select Case name
        Case "get_passage": RunTool = PassageText(JsonText(given, "reference"), VersionOf(JsonText(given, "version")))
        Case "search_scripture": RunTool = SearchText(JsonText(given, "query"), English(given), JsonText(given, "book"))
        Case "word_pattern": RunTool = PatternText(JsonText(given, "words"), English(given))
        Case "compare_versions": RunTool = VersionsText(JsonText(given, "reference"))
        Case "compare_passages": RunTool = PassagesText(JsonText(given, "first"), JsonText(given, "second"), English(given))
        Case "look_up_number": RunTool = NumberText(JsonText(given, "number"), English(given))
        Case "gematria": RunTool = GematriaText(JsonText(given, "text"))
        Case "cross_references": RunTool = LinksText(JsonText(given, "reference"), English(given))
        Case Else: RunTool = "There is no lookup called " & name & "."
    End Select
    Exit Function
Wrong:
    RunTool = "That didn't work: " & Err.Description
End Function

''' <summary>
''' Reads which English version a lookup is about.
''' </summary>
''' <param name="given">The lookup's arguments, as a JSON object.</param>
''' <returns>The version's number. KJV if none is given.</returns>
Private Function English(ByVal given As String) As Long
    English = EnglishVersion(JsonText(given, "version"))
End Function

''' <summary>
''' Describes a lookup while it runs.
''' </summary>
''' <param name="name">The lookup's name.</param>
''' <returns>What to show in the dialog.</returns>
Public Function ToolStatus(ByVal name As String) As String
    Select Case name
        Case "get_passage": ToolStatus = "Reading the passage"
        Case "search_scripture": ToolStatus = "Searching scripture"
        Case "word_pattern": ToolStatus = "Counting words"
        Case "compare_versions": ToolStatus = "Comparing versions"
        Case "compare_passages": ToolStatus = "Comparing passages"
        Case "look_up_number": ToolStatus = "Looking up the number"
        Case "gematria": ToolStatus = "Adding up letter values"
        Case "cross_references": ToolStatus = "Following cross-references"
        Case Else: ToolStatus = "Looking that up"
    End Select
End Function

''' <summary>
''' Writes a lookup as one line for the History sheet, such as: get_passage: John 3:16, KJV
''' </summary>
''' <param name="name">The lookup's name.</param>
''' <param name="given">Its arguments, as a JSON object.</param>
''' <returns>The line.</returns>
Public Function ToolNote(ByVal name As String, ByVal given As String) As String
    Dim field As Variant, text As String
    For Each field In Array("reference", "query", "words", "first", "second", "number", "text", "book", "version")
        text = JsonText(given, field)
        If text <> "" Then ToolNote = ToolNote & IIf(ToolNote = "", "", ", ") & Replace(text, vbLf, " ")
    Next field
    ToolNote = name & ": " & ToolNote
End Function

''' <summary>
''' Reads one value of a flat JSON object.
''' </summary>
''' <param name="json">The object.</param>
''' <param name="field">The value's name.</param>
''' <returns>The value as text. Empty if it is missing or null.</returns>
Public Function JsonText(ByVal json As String, ByVal field As String) As String
    Dim i As Long, key As String, value As String
    i = InStr(json, "{") + 1
    Do While i > 1 And i <= Len(json)
        Select Case Mid$(json, i, 1)
            Case """"
                key = JsonString(json, i)
                Do While i <= Len(json) And InStr(" :" & vbTab & vbCr & vbLf, Mid$(json, i, 1)) > 0
                    i = i + 1
                Loop
                value = ""
                If Mid$(json, i, 1) = """" Then
                    value = JsonString(json, i)
                Else
                    Do While i <= Len(json) And InStr(",} " & vbTab & vbCr & vbLf, Mid$(json, i, 1)) = 0
                        value = value & Mid$(json, i, 1)
                        i = i + 1
                    Loop
                    If value = "null" Then value = ""
                End If
                If key = field Then
                    JsonText = value
                    Exit Function
                End If
            Case "}"
                Exit Function
            Case Else
                i = i + 1
        End Select
    Loop
End Function

''' <summary>
''' Reads one JSON string, with its escapes.
''' </summary>
''' <param name="json">The JSON text.</param>
''' <param name="i">Where the string's opening quote is. Afterwards, the place after its closing quote.</param>
''' <returns>The string.</returns>
Private Function JsonString(ByVal json As String, ByRef i As Long) As String
    Dim c As String, out As String
    i = i + 1
    Do While i <= Len(json)
        c = Mid$(json, i, 1)
        i = i + 1
        If c = """" Then Exit Do
        If c = "\" Then
            c = Mid$(json, i, 1)
            i = i + 1
            Select Case c
                Case "n": c = vbLf
                Case "r": c = vbCr
                Case "t": c = vbTab
                Case "b", "f": c = " "
                Case "u"
                    c = ChrW(CLng("&H" & Mid$(json, i, 4) & "&"))
                    i = i + 4
            End Select
        End If
        out = out & c
    Loop
    JsonString = out
End Function

''' <summary>
''' Writes a verse as one line.
''' </summary>
''' <param name="version">The version's number.</param>
''' <param name="row">The verse's row.</param>
''' <returns>The reference and the text.</returns>
Private Function VerseLine(ByVal version As Long, ByVal row As Long) As String
    VerseLine = RowLabel(version, row) & ": " & Texts(version).Words(row) & vbLf
End Function

''' <summary>
''' Answers get_passage: the verses of a passage.
''' </summary>
''' <param name="reference">The passage.</param>
''' <param name="version">The version's number.</param>
''' <returns>The text for the AI.</returns>
Private Function PassageText(ByVal reference As String, ByVal version As Long) As String
    Dim p As TPassage
    p = Passage(reference, version)
    PassageText = Texts(version).Code & vbLf & PassageLines(p)
End Function

''' <summary>
''' Writes the verses of a passage, 60 at most.
''' </summary>
''' <param name="p">The passage.</param>
''' <returns>One line for each verse, and a note if there are more.</returns>
Private Function PassageLines(ByRef p As TPassage) As String
    Dim i As Long, n As Long, out As String
    n = p.Count
    If n > MOST_SHOWN Then n = MOST_SHOWN
    For i = p.FirstRow To p.FirstRow + n - 1
        out = out & VerseLine(p.Version, i)
    Next i
    If p.Count > n Then out = out & "Only the first " & n & " verses are shown. Ask for a shorter range to see the rest." & vbLf
    PassageLines = out
End Function

''' <summary>
''' Answers search_scripture: the verses with some words.
''' </summary>
''' <param name="query">The words.</param>
''' <param name="version">The version's number.</param>
''' <param name="book">A book to stay within. Empty means all of them.</param>
''' <returns>The text for the AI, with the 20 best matches.</returns>
Private Function SearchText(ByVal query As String, ByVal version As Long, ByVal book As String) As String
    Dim s As TSearch, i As Long, out As String
    s = Search(query, version, book, 20)
    Select Case s.Matched
        Case "none": out = "No verse in " & Texts(version).Code & " has any of these words." & vbLf
        Case "any": out = "No verse has all the words. " & s.Total & " verses have at least one. Best matches:" & vbLf
        Case Else: out = s.Total & " verses in " & Texts(version).Code & " have all the words. Best matches:" & vbLf
    End Select
    For i = 1 To s.Count
        out = out & VerseLine(version, s.Rows(i))
    Next i
    SearchText = out
End Function

''' <summary>
''' Writes how many verses each book has. Books without any are left out.
''' </summary>
''' <param name="counts">The number of verses for each book, in the order of BookNames.</param>
''' <returns>The books and their numbers, with commas between them.</returns>
Public Function BookCounts(ByRef counts() As Long) As String
    Dim i As Long, out As String
    For i = 0 To BookCount - 1
        If counts(i) > 0 Then out = out & IIf(out = "", "", ", ") & BookNames(i) & " " & counts(i)
    Next i
    BookCounts = out
End Function

''' <summary>
''' Answers word_pattern: where a word appears and which words keep it company.
''' </summary>
''' <param name="query">The word or phrase.</param>
''' <param name="version">The version's number.</param>
''' <returns>The text for the AI.</returns>
Private Function PatternText(ByVal query As String, ByVal version As Long) As String
    Dim p As TPattern, i As Long, out As String
    p = WordPattern(query, version)
    out = p.Uses & " uses in " & p.Verses & " verses of " & Texts(version).Code & "." & vbLf & "Forms: " & p.Forms & vbLf & _
          "Verses per book: " & BookCounts(p.PerBook) & vbLf & "First: " & VerseLine(version, p.FirstRow) & _
          "Last: " & VerseLine(version, p.LastRow) & "Words that appear with it unusually often: "
    For i = 1 To p.CompanyCount
        out = out & IIf(i > 1, ", ", "") & p.Company(i) & " (" & p.CompanyVerses(i) & " verses, " & _
              Format$(p.CompanyLift(i), "0.0") & " times more than usual)"
    Next i
    PatternText = out & vbLf
End Function

''' <summary>
''' Answers compare_versions: a passage in every version that has it, up to 40 verses each.
''' </summary>
''' <param name="reference">The passage.</param>
''' <returns>The text for the AI.</returns>
Private Function VersionsText(ByVal reference As String) As String
    Dim version As Long, out As String, r As TRef, p As TPassage
    r = ParseRef(reference)
    For version = 1 To VERSION_COUNT
        If HasPassage(reference, version) Then
            p = Passage(reference, version)
            If p.Count > 40 Then p.Count = 40
            out = out & Texts(version).Code & " (" & SourceNote(version, r.Book) & ")" & vbLf & PassageLines(p)
        End If
    Next version
    If out = "" Then Fail Left$(reference, 80) & " is not in any of these versions."
    VersionsText = out
End Function

''' <summary>
''' Answers compare_passages: two passages and the less common words they share.
''' </summary>
''' <param name="first">One passage.</param>
''' <param name="second">The other passage.</param>
''' <param name="version">The version's number.</param>
''' <returns>The text for the AI.</returns>
Private Function PassagesText(ByVal first As String, ByVal second As String, ByVal version As Long) As String
    Dim a As TPassage, b As TPassage, s As TShared, i As Long, out As String
    a = Passage(first, version)
    b = Passage(second, version)
    s = SharedWords(a, b)
    out = "Less common words they share, rarest first (verses in the whole text): "
    For i = 1 To s.Count
        out = out & IIf(i > 1, ", ", "") & s.Words(i) & " (" & s.Spread(i) & ")"
    Next i
    PassagesText = out & vbLf & PassageLines(a) & vbLf & PassageLines(b)
End Function

''' <summary>
''' Answers look_up_number: a number's meaning and the first 20 verses that state it.
''' </summary>
''' <param name="value">The number.</param>
''' <param name="version">The version's number.</param>
''' <returns>The text for the AI.</returns>
Private Function NumberText(ByVal value As String, ByVal version As Long) As String
    Dim n As TNumber, i As Long, out As String
    n = LookUpNumber(value, version)
    If n.HasMeaning Then
        out = "Theme: " & n.Theme & vbLf & "What the text says: " & n.InText & " Key verses: " & Replace(n.KeyVerses, "|", "; ") & _
              vbLf & "How tradition reads it: " & n.Tradition & vbLf
    Else
        out = "Remez has no traditional meaning on file for this number." & vbLf
    End If
    out = out & n.Total & " verses in " & Texts(version).Code & " state it." & vbLf
    If n.Value = "1" Then out = out & "One and first on their own are not counted." & vbLf
    If n.Total > 0 Then out = out & "Verses per book: " & BookCounts(n.PerBook) & vbLf
    For i = 1 To n.Total
        If i > 20 Then Exit For
        out = out & VerseLine(version, n.Rows(i))
    Next i
    NumberText = out
End Function

''' <summary>
''' Answers gematria: the sum of a word's letters.
''' </summary>
''' <param name="word">The Hebrew or Greek word or phrase.</param>
''' <returns>The text for the AI.</returns>
Private Function GematriaText(ByVal word As String) As String
    Dim g As TGematria, i As Long, out As String
    g = Gematria(word)
    For i = 1 To g.WordCount
        out = out & g.Words(i) & " = " & g.Sums(i) & " = " & g.Values(i) & vbLf
    Next i
    out = out & "Total: " & g.Standard & vbLf
    If g.Hebrew Then
        out = out & "With final letters as 500 to 900: " & g.LargeFinals & ". By place in the alphabet: " & g.Ordinal & _
              ". Without zeros: " & g.Small & "." & vbLf & "Hebrew Bible words with the same total: "
        For i = 1 To g.SameCount
            out = out & IIf(i > 1, ", ", "") & g.Same(i) & " (" & g.SameUses(i) & " uses, first in " & KeyLabel(g.SameFirst(i), False) & ")"
        Next i
        out = out & vbLf
    End If
    GematriaText = out
End Function

''' <summary>
''' Answers cross_references: up to 15 passages that readers link to this one.
''' </summary>
''' <param name="reference">The passage.</param>
''' <param name="version">The version's number.</param>
''' <returns>The text for the AI.</returns>
Private Function LinksText(ByVal reference As String, ByVal version As Long) As String
    Dim k As TLinks, i As Long, out As String
    k = CrossReferences(reference, version, 15)
    out = k.Note & vbLf
    For i = 1 To k.Count
        out = out & k.Refs(i) & " (" & k.Votes(i) & " votes): " & k.Passages(i) & vbLf
    Next i
    LinksText = out
End Function
