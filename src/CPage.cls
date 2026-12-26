' ============================================================================
' Remez for Excel
' File: CPage.cls
' Author: Angel Hernandez (me@angelhernandezm.com)
' Description:
' Draws one tab of the dialog, from top to bottom, inside a scrolling frame.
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

Private Const INK As Long = &H33211B
Private Const SOFT As Long = &H7A635A
Private Const LINE_COLOR As Long = &HEADED9
Private Const BLUE As Long = &H8E4023
Private Const WASH As Long = &HF8EBE6
Private Const MARK As Long = &HB0E9FF
Private Const BAD As Long = &H2A26A3
Private Const WHITE As Long = &HFFFFFF
Private Const UI_FONT As String = "Segoe UI"
Private Const VERSE_FONT As String = "Palatino Linotype"
Private Const HEBREW_FONT As String = "Times New Roman"
Private Const MARGIN As Single = 14

Private mBox As Object
Private mLinks As Collection
Private mY As Single
Private mWidth As Single

Public Sub Attach(ByVal box As Object)
    Set mBox = box
    mWidth = box.Width - 2 * MARGIN - 18
    Clear
End Sub

Public Property Get Bottom() As Single
    Bottom = mY
End Property

Public Sub Clear()
    Set mLinks = New Collection
    Do While mBox.Controls.Count > 0
        mBox.Controls.Remove 0
    Loop
    mY = 10
    mBox.ScrollTop = 0
End Sub

Public Sub ScrollTo(ByVal y As Single)
    ' Make room for everything drawn so far, then show the given place.
    mBox.ScrollHeight = mY + 20
    If y > mY + 20 - mBox.InsideHeight Then y = mY + 20 - mBox.InsideHeight
    If y < 0 Then y = 0
    mBox.ScrollTop = y
End Sub

Public Sub Move(ByVal distance As Single)
    Dim y As Single
    y = mBox.ScrollTop + distance
    ScrollTo y
End Sub

' The parts of a page ---------------------------------------------------------------

Public Sub Heading(ByVal text As String)
    mY = mY + 6
    Place text, MARGIN, mWidth, UI_FONT, 13, INK, True
    mY = mY + 4
End Sub

Public Sub SmallHeading(ByVal text As String)
    mY = mY + 4
    Place text, MARGIN, mWidth, UI_FONT, 10.5, INK, True
    mY = mY + 2
End Sub

Public Sub Para(ByVal text As String)
    Place text, MARGIN, mWidth, UI_FONT, 10.5, INK, False
    mY = mY + 7
End Sub

Public Sub Bullet(ByVal text As String, ByVal sign As String)
    Dim top As Single
    top = mY
    Place sign, MARGIN + 6, 20, UI_FONT, 10.5, INK, False
    mY = top
    Place text, MARGIN + 26, mWidth - 26, UI_FONT, 10.5, INK, False
    mY = mY + 3
End Sub

Public Sub Fine(ByVal text As String)
    Place text, MARGIN, mWidth, UI_FONT, 9, SOFT, False
    mY = mY + 6
End Sub

Public Sub Problem(ByVal text As String)
    Place text, MARGIN, mWidth, UI_FONT, 10.5, BAD, False
    mY = mY + 7
End Sub

Public Sub Bubble(ByVal text As String)
    ' What the person asked: a tinted box on the right.
    Dim back As Object, words As Object, wide As Single, top As Single
    wide = mWidth * 0.8
    Set back = NewLabel("", MARGIN + mWidth - wide, mY, wide, 10)
    back.BackStyle = 1
    back.BackColor = WASH
    top = mY
    mY = mY + 7
    Set words = Place(text, MARGIN + mWidth - wide + 11, wide - 22, UI_FONT, 10.5, INK, False)
    mY = mY + 7
    back.Height = mY - top
    mY = mY + 9
End Sub

Public Sub VerseCard(ByVal text As String, ByVal cite As String, ByVal isHebrew As Boolean)
    mY = Card(text, cite, isHebrew, MARGIN, mWidth, mY) + 8
End Sub

Public Sub VerseColumns(ByRef passages() As String, ByRef cites() As String, ByRef hebrew() As Boolean, ByVal n As Long)
    ' The same verse in several versions, side by side.
    Dim i As Long, wide As Single, top As Single, low As Single, y As Single
    wide = (mWidth - (n - 1) * 8) / n
    top = mY
    For i = 1 To n
        y = Card(passages(i), cites(i), hebrew(i), MARGIN + (i - 1) * (wide + 8), wide, top)
        If y > low Then low = y
    Next i
    mY = low + 8
End Sub

Private Function Card(ByVal text As String, ByVal cite As String, ByVal isHebrew As Boolean, _
                      ByVal x As Single, ByVal wide As Single, ByVal top As Single) As Single
    ' A bordered white box with a verse and its reference. Returns where it ends.
    Dim back As Object
    Set back = NewLabel("", x, top, wide, 10)
    back.BackStyle = 1
    back.BackColor = WHITE
    back.BorderStyle = 1
    back.BorderColor = LINE_COLOR
    mY = top + 8
    If isHebrew Then
        Place text, x + 11, wide - 22, HEBREW_FONT, 16, INK, False
    Else
        Place text, x + 11, wide - 22, VERSE_FONT, 11.5, INK, False
    End If
    mY = mY + 3
    If cite <> "" Then Place cite, x + 11, wide - 22, UI_FONT, 8.5, SOFT, False
    mY = mY + 7
    back.Height = mY - top
    Card = mY
End Function

Public Sub Highlight(ByVal text As String)
    Dim words As Object
    Set words = Place(text, MARGIN, mWidth, UI_FONT, 9.5, INK, False)
    words.BackStyle = 1
    words.BackColor = MARK
    mY = mY + 10
End Sub

Public Sub Bars(ByRef counts() As Long)
    ' Verses in each book, as a bar chart.
    Dim i As Long, most As Long, bar As Object, longest As Single
    For i = LBound(counts) To UBound(counts)
        If counts(i) > most Then most = counts(i)
    Next i
    longest = mWidth - 190
    For i = LBound(counts) To UBound(counts)
        If counts(i) > 0 Then
            Simple BookNames(i), MARGIN, mY, 130, 9, SOFT
            Set bar = NewLabel("", MARGIN + 134, mY + 3, 2 + longest * counts(i) / most, 7)
            bar.BackStyle = 1
            bar.BackColor = BLUE
            Simple Format$(counts(i), "#,##0"), MARGIN + 142 + longest * counts(i) / most, mY, 46, 9, INK
            mY = mY + 14
        End If
    Next i
    mY = mY + 8
End Sub

Public Sub Chips(ByRef words() As String, ByVal n As Long, ByVal action As String, ByVal hints As String)
    ' Small boxes in rows. With an action they can be clicked. hints holds one tooltip for each, with bars between.
    Dim i As Long, chip As Object, x As Single, wide As Single, tips() As String
    tips = Split(hints & String$(n, "|"), "|")
    x = MARGIN
    For i = 1 To n
        wide = TextWidth(words(i)) + 14
        If x + wide > MARGIN + mWidth Then x = MARGIN: mY = mY + 23
        Set chip = NewLabel("", x, mY, wide, 19)
        chip.BackStyle = 1
        chip.BackColor = IIf(action = "", WASH, WHITE)
        If action <> "" Then chip.BorderStyle = 1: chip.BorderColor = LINE_COLOR: Clickable chip, action, words(i)
        Set chip = Simple(words(i), x + 7, mY + 3, wide - 7, 9.5, INK)
        chip.ControlTipText = tips(i - 1)
        If action <> "" Then Clickable chip, action, words(i)
        x = x + wide + 6
    Next i
    mY = mY + 28
End Sub

Public Sub Example(ByVal text As String, ByVal action As String, ByVal value As String)
    ' A wide white button.
    Dim back As Object, words As Object, top As Single
    top = mY
    Set back = NewLabel("", MARGIN, top, mWidth, 10)
    back.BackStyle = 1
    back.BackColor = WHITE
    back.BorderStyle = 1
    back.BorderColor = LINE_COLOR
    mY = mY + 7
    Set words = Place(text, MARGIN + 12, mWidth - 24, UI_FONT, 10.5, INK, False)
    mY = mY + 7
    back.Height = mY - top
    Clickable back, action, value
    Clickable words, action, value
    mY = mY + 7
End Sub

Public Sub TextLink(ByVal text As String, ByVal action As String, ByVal value As String)
    Dim words As Object
    mY = mY + 4
    Set words = Place(text, MARGIN, mWidth, UI_FONT, 10.5, BLUE, False)
    words.Font.Underline = True
    Clickable words, action, value
    mY = mY + 8
End Sub

' An answer from the AI ----------------------------------------------------------------

Public Sub Answer(ByVal text As String)
    ' Headings, lists and paragraphs, with each [[KJV|John 3:16]] replaced by the stored verse.
    Dim at As Long, start As Long, finish As Long, marker As String, parts() As String
    text = Replace(text, vbCr, "")
    at = 1
    Do
        start = InStr(at, text, "[[")
        If start = 0 Then Exit Do
        finish = InStr(start, text, "]]")
        If finish = 0 Then Exit Do
        marker = Mid$(text, start + 2, finish - start - 2)
        parts = Split(marker, "|")
        If UBound(parts) = 1 Then
            Prose Mid$(text, at, start - at)
            StoredVerse Trim$(parts(0)), Trim$(parts(1))
        Else
            Prose Mid$(text, at, finish + 2 - at)
        End If
        at = finish + 2
    Loop
    Prose Mid$(text, at)
End Sub

Public Sub StoredVerse(ByVal version As String, ByVal reference As String)
    ' Scripture is always read from the workbook, never from what the AI wrote.
    Dim p As TPassage
    On Error GoTo Missing
    p = Passage(reference, VersionOf(version))
    PassageCard p.Version, p.FirstRow, p.Count, p.Shortened
    Exit Sub
Missing:
    Problem reference & " could not be found in the stored " & version & " text."
End Sub

Public Sub PassageCard(ByVal version As Long, ByVal firstRow As Long, ByVal count As Long, ByVal shortened As Boolean)
    Dim i As Long, text As String, dot As String
    dot = " " & ChrW(183) & " "
    For i = firstRow To firstRow + count - 1
        If count > 1 Then text = text & IIf(text = "", "", " ") & KeyVerse(Texts(version).Keys(i)) & " "
        text = text & Texts(version).Words(i)
    Next i
    VerseCard text, PassageLabel(version, firstRow, count) & dot & Texts(version).Title & IIf(shortened, dot & "shortened", ""), version = WLC
End Sub

Private Sub Prose(ByVal text As String)
    Dim line As Variant, held As String, clean As String, digits As Long
    For Each line In Split(text & vbLf, vbLf)
        clean = Trim$(line)
        digits = NumberedItem(clean)
        If clean = "" Or clean = "---" Or clean = "***" Then
            FlushProse held
        ElseIf Left$(clean, 1) = "#" Then
            FlushProse held
            Do While Left$(clean, 1) = "#"
                clean = Mid$(clean, 2)
            Loop
            Heading Unmarked(Trim$(clean))
        ElseIf Left$(clean, 2) = "- " Or Left$(clean, 2) = "* " Or Left$(clean, 2) = ChrW(8226) & " " Then
            FlushProse held
            Bullet Unmarked(Trim$(Mid$(clean, 3))), ChrW(8226)
        ElseIf digits > 0 Then
            FlushProse held
            Bullet Unmarked(Trim$(Mid$(clean, digits + 2))), Left$(clean, digits) & "."
        Else
            If Left$(clean, 2) = "> " Then clean = Mid$(clean, 3)
            held = held & IIf(held = "", "", vbLf) & clean
        End If
    Next line
    FlushProse held
End Sub

Private Sub FlushProse(ByRef held As String)
    If held = "" Then Exit Sub
    If Left$(held, 2) = "**" And InStr(3, held, "**") = Len(held) - 1 Then
        SmallHeading Unmarked(held)
    Else
        Para Unmarked(held)
    End If
    held = ""
End Sub

Private Function NumberedItem(ByVal text As String) As Long
    If text Like "#[.)] *" Then NumberedItem = 1
    If text Like "##[.)] *" Then NumberedItem = 2
End Function

Private Function Unmarked(ByVal text As String) As String
    ' A label has one style, so bold and italic marks are dropped.
    Dim i As Long, letter As String, out As String
    text = Replace(text, "**", "")
    For i = 1 To Len(text)
        letter = Mid$(text, i, 1)
        If letter <> "*" Then
            out = out & letter
        ElseIf Mid$(text, i + 1, 1) = " " And (i = 1 Or Mid$(" " & text, i, 1) = " ") Then
            out = out & letter
        End If
    Next i
    Unmarked = out
End Function

' Drawing -------------------------------------------------------------------------------

Private Function NewLabel(ByVal text As String, ByVal x As Single, ByVal y As Single, ByVal wide As Single, ByVal high As Single) As Object
    Dim label As Object
    Set label = mBox.Controls.Add("Forms.Label.1")
    label.Left = x
    label.Top = y
    label.Width = wide
    label.Height = high
    label.Caption = text
    label.BackStyle = 0
    Set NewLabel = label
End Function

Private Function Simple(ByVal text As String, ByVal x As Single, ByVal y As Single, ByVal wide As Single, _
                        ByVal size As Single, ByVal color As Long) As Object
    ' One line of text at a fixed place.
    Dim label As Object
    Set label = NewLabel(text, x, y, wide, size * 1.5)
    label.WordWrap = False
    StyleLabel label, FontFor(text, UI_FONT), size, color, False
    Set Simple = label
End Function

Private Function Place(ByVal text As String, ByVal x As Single, ByVal wide As Single, ByVal fontName As String, _
                       ByVal size As Single, ByVal color As Long, ByVal bold As Boolean) As Object
    ' Wrapped text at the current place, as tall as it needs to be. Moves the current place below it.
    Dim label As Object, high As Single, least As Single
    Set label = NewLabel("", x, mY, wide, 12)
    StyleLabel label, FontFor(text, fontName), size, color, bold
    label.WordWrap = True
    If IsRightToLeft(text) Then
        label.TextAlign = 3
        text = ChrW(&H202B) & Replace(text, vbLf, ChrW(&H202C) & vbLf & ChrW(&H202B)) & ChrW(&H202C)
    End If
    label.Caption = text
    label.AutoSize = True
    high = label.Height
    label.AutoSize = False
    label.Width = wide
    least = size * 1.2
    If high < least Then high = least
    label.Height = high + 2
    mY = mY + high + 2
    Set Place = label
End Function

Private Sub StyleLabel(ByVal label As Object, ByVal fontName As String, ByVal size As Single, ByVal color As Long, ByVal bold As Boolean)
    label.Font.Name = fontName
    label.Font.Size = size
    label.Font.Bold = bold
    label.ForeColor = color
End Sub

Private Function TextWidth(ByVal text As String) As Single
    ' Measured with a label that is thrown away afterwards.
    Dim label As Object
    Set label = Simple(text, 0, 0, 400, 9.5, INK)
    label.AutoSize = True
    TextWidth = label.Width
    If TextWidth > 399 Then TextWidth = Len(text) * 5.5
    mBox.Controls.Remove label.Name
End Function

Private Function FontFor(ByVal text As String, ByVal usual As String) As String
    FontFor = usual
    If IsRightToLeft(text) Then FontFor = HEBREW_FONT
End Function

Private Function IsRightToLeft(ByVal text As String) As Boolean
    ' Decided by the first letter, as a browser does.
    Dim i As Long, code As Long
    For i = 1 To Len(text)
        code = AscW(Mid$(text, i, 1)) And &HFFFF&
        If code >= &H5D0& And code <= &H5EA& Then IsRightToLeft = True: Exit Function
        If (code >= 65 And code <= 90) Or (code >= 97 And code <= 122) Or (code >= 192 And code < &H590&) Then Exit Function
    Next i
End Function

Private Sub Clickable(ByVal label As Object, ByVal action As String, ByVal value As String)
    Dim link As CLink
    Set link = New CLink
    link.Attach label, action, value
    mLinks.Add link
End Sub
