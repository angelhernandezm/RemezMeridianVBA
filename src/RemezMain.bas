' ============================================================================
' Remez for Excel
' File: RemezMain.bas
' Author: Angel Hernandez (me@angelhernandezm.com)
' Description:
' What the sheets can call: the Open Remez button and three worksheet
' functions.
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
''' Opens the dialog. The sheets stay usable while it is open. The Open Remez button calls this.
''' </summary>
Public Sub OpenRemez()
    frmRemez.Show vbModeless
End Sub

''' <summary>
''' Opens the dialog with an entry of the History sheet.
''' </summary>
''' <param name="row">The entry's row.</param>
Public Sub ReopenFromHistory(ByVal row As Long)
    OpenRemez
    frmRemez.Reopen row
End Sub

''' <summary>
''' For cells: the text of a passage. =VERSE("John 3:16") or =VERSE("Genesis 1:1", "WLC")
''' </summary>
''' <param name="reference">The passage.</param>
''' <param name="version">The version's code: KJV, ETH or WLC. KJV if it is left out.</param>
''' <returns>The text, or a message if the passage can't be found.</returns>
Public Function VERSE(ByVal reference As String, Optional ByVal version As String = "KJV") As String
    Dim p As TPassage
    On Error GoTo Wrong
    p = Passage(reference, VersionOf(version))
    VERSE = JoinRows(p.Version, p.FirstRow, p.Count)
    Exit Function
Wrong:
    VERSE = Err.Description
End Function

''' <summary>
''' For cells: the sum of a word's letters. =GEMATRIAOF(A1), where A1 holds a Hebrew or Greek word.
''' </summary>
''' <param name="word">The word or phrase.</param>
''' <returns>The sum, or a message if there are no Hebrew or Greek letters.</returns>
Public Function GEMATRIAOF(ByVal word As String) As Variant
    Dim g As TGematria
    On Error GoTo Wrong
    g = Gematria(word)
    GEMATRIAOF = g.Standard
    Exit Function
Wrong:
    GEMATRIAOF = Err.Description
End Function

''' <summary>
''' For cells: how many verses have a word, or all the words. =VERSESWITH("covenant")
''' </summary>
''' <param name="words">The words. Double quotes keep a phrase together.</param>
''' <param name="version">The version's code: KJV or ETH. KJV if it is left out.</param>
''' <returns>The number of verses, or a message if the words can't be searched.</returns>
Public Function VERSESWITH(ByVal words As String, Optional ByVal version As String = "KJV") As Variant
    Dim s As TSearch
    On Error GoTo Wrong
    s = Search(words, EnglishVersion(version), "", 1)
    If s.Matched = "all" Then VERSESWITH = s.Total Else VERSESWITH = 0
    Exit Function
Wrong:
    VERSESWITH = Err.Description
End Function

''' <summary>
''' Checks the main lookups, and whether Meridian starts. Run it from the Immediate window with: ? SelfTest()
''' </summary>
''' <returns>One line for each check, starting with OK or FAIL.</returns>
Public Function SelfTest() As String
    Dim out As String, problem As String, g As TGematria, s As TSearch, n As TNumber, k As TLinks
    out = Check("John 3:16 is stored", InStr(VERSE("John 3:16"), "only begotten Son") > 0)
    g = Gematria(ChrW(&H5D7) & ChrW(&H5D9))
    out = out & Check("Hebrew letters add up", g.Standard = 18 And g.SameCount > 0)
    s = Search("""living water""", KJV, "", 20)
    out = out & Check("Search finds phrases", s.Matched = "all" And s.Total > 0)
    n = LookUpNumber("666", KJV)
    out = out & Check("Numbers are indexed", n.Total = 4 And n.HasMeaning)
    k = CrossReferences("Genesis 22:8", KJV, 15)
    out = out & Check("Cross-references are linked", k.Count > 0)
    On Error Resume Next
    Connect
    problem = Err.Description
    On Error GoTo 0
    out = out & Check("Meridian starts", problem = "")
    If problem <> "" Then out = out & "      " & problem & vbCrLf
    SelfTest = out
End Function

''' <summary>
''' Writes the line for one check.
''' </summary>
''' <param name="what">What was checked.</param>
''' <param name="passed">Whether it is as it should be.</param>
''' <returns>The line.</returns>
Private Function Check(ByVal what As String, ByVal passed As Boolean) As String
    Check = IIf(passed, "OK    ", "FAIL  ") & what & vbCrLf
End Function
