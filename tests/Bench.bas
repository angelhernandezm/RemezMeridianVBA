' ============================================================================
' Remez for Excel
' File: Bench.bas
' Author: Angel Hernandez (me@angelhernandezm.com)
' Description:
' Only for tests: gives each lookup's result as one line, so it can be compared
' with the Python Remez.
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
''' Runs a lookup and writes its result as one line.
''' </summary>
''' <param name="kind">Which lookup, such as passage or search.</param>
''' <param name="a">Its first input.</param>
''' <param name="b">Its second input, or nothing.</param>
''' <param name="code">The version's code.</param>
''' <returns>The parts of the result with bars between them, or ERROR.</returns>
Public Function Bench(ByVal kind As String, ByVal a As String, ByVal b As String, ByVal code As String) As String
    Dim version As Long, i As Long, out As String, x As String, y As String
    Dim r As TRef, p As TPassage, q As TPassage, s As TSearch, w As TPattern, n As TNumber, g As TGematria, k As TLinks, h As TShared
    On Error GoTo Wrong
    LoadData
    version = VersionOf(code)
    Select Case kind
        Case "ref"
            r = ParseRef(a)
            out = BookNames(r.Book) & "|" & r.FirstKey Mod 1000000 & "|" & r.LastKey Mod 1000000
        Case "passage"
            p = Passage(a, version)
            out = p.Count & "|" & RowLabel(version, p.FirstRow) & "|" & RowLabel(version, p.FirstRow + p.Count - 1) & "|" & JoinRows(version, p.FirstRow, p.Count)
        Case "search"
            s = Search(a, version, b, 20)
            out = s.Matched & "|" & s.Total
            For i = 1 To s.Count
                out = out & "|" & RowLabel(version, s.Rows(i))
            Next i
        Case "pattern"
            w = WordPattern(a, version)
            out = w.Uses & "|" & w.Verses & "|" & w.Forms & "|" & RowLabel(version, w.FirstRow) & "|" & RowLabel(version, w.LastRow) & "|" & BookCounts(w.PerBook)
            For i = 1 To w.CompanyCount
                out = out & "|" & w.Company(i) & " " & w.CompanyVerses(i)
            Next i
        Case "number"
            n = LookUpNumber(a, version)
            out = n.Total & "|" & n.Theme & "|" & BookCounts(n.PerBook)
            For i = 1 To n.Total
                If i <= 20 Then out = out & "|" & RowLabel(version, n.Rows(i)) & " " & n.Phrases(i)
            Next i
        Case "gematria"
            g = Gematria(a)
            out = g.Standard & "|" & g.LargeFinals & "|" & g.Ordinal & "|" & g.Small
            For i = 1 To g.WordCount
                out = out & "|" & g.Sums(i)
            Next i
            For i = 1 To g.SameCount
                out = out & "|" & g.Same(i) & " " & g.SameUses(i) & " " & KeyLabel(g.SameFirst(i), False)
            Next i
        Case "links"
            k = CrossReferences(a, version, 15)
            out = k.Note
            For i = 1 To k.Count
                out = out & "|" & k.Refs(i) & " " & k.Votes(i) & " " & k.Passages(i)
            Next i
        Case "shared"
            p = Passage(a, version)
            q = Passage(b, version)
            h = SharedWords(p, q)
            For i = 1 To h.Count
                out = out & "|" & h.Words(i) & " " & h.Spread(i)
            Next i
        Case "differ"
            p = Passage(a, KJV)
            q = Passage(a, ETH)
            For i = 0 To p.Count - 1
                WordDifferences Texts(KJV).Words(p.FirstRow + i), Texts(ETH).Words(q.FirstRow + i), x, y
                out = out & "|" & x & " // " & y
            Next i
    End Select
    Bench = out
    Exit Function
Wrong:
    Bench = "ERROR"
End Function

''' <summary>
''' Asks a question through a stand-in for the COM object.
''' </summary>
''' <param name="service">The stand-in.</param>
''' <param name="question">The question.</param>
''' <param name="conversation">The chat so far. Empty unless it is being reopened.</param>
''' <returns>The answer and the lookups, or ERROR and the message.</returns>
Public Function AskWith(ByVal service As Object, ByVal question As String, ByVal conversation As String) As String
    Dim lookups As String
    On Error GoTo Wrong
    Set Agents = service
    AskWith = Answer(question, conversation, lookups) & vbLf & "LOOKUPS" & vbLf & lookups
    Exit Function
Wrong:
    AskWith = "ERROR " & Err.Description
End Function

''' <summary>
''' Does what the Stop button does.
''' </summary>
Public Sub PressStop()
    StopRequested = True
End Sub

''' <summary>
''' Does what the link for a new chat does.
''' </summary>
Public Sub StartNewChat()
    EndChat
End Sub
