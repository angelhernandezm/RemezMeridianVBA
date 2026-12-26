Option Explicit
' Only for tests: gives each lookup's result as one line, so it can be compared with the Python Remez.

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

Public Function AskWith(ByVal service As Object, ByVal question As String, ByVal conversation As String) As String
    ' Ask a question through a stand-in for the COM object.
    Dim lookups As String
    On Error GoTo Wrong
    Set Agents = service
    AskWith = Answer(question, conversation, lookups) & vbLf & "LOOKUPS" & vbLf & lookups
    Exit Function
Wrong:
    AskWith = "ERROR " & Err.Description
End Function

Public Sub PressStop()
    StopRequested = True
End Sub

Public Sub StartNewChat()
    EndChat
End Sub
