' ============================================================================
' Remez for Excel
' File: frmRemez.frm
' Author: Angel Hernandez (me@angelhernandezm.com)
' Description:
' The Remez dialog. It is laid out like the web page: tabs along the top, a
' form, and the results below.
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

Private Const PAGE_COLOR As Long = &HFBF8F7
Private Const WHITE As Long = &HFFFFFF
Private Const INK As Long = &H33211B
Private Const SOFT As Long = &H7A635A
Private Const LINE_COLOR As Long = &HEADED9
Private Const BLUE As Long = &H8E4023
Private Const WASH As Long = &HF8EBE6
Private Const UI_FONT As String = "Segoe UI"

Private Const TAB_NAMES As String = "Ask|Compare|Patterns|Numbers|Cross-references|History"
Private Const TAB_KEYS As String = "ask|compare|patterns|numbers|links|history"
Private Const HEADER_HEIGHT As Single = 38
Private Const FORM_BOTTOM As Single = 148
Private Const FOOTER_HEIGHT As Single = 24
Private Const EDGE As Single = 14

Private WithEvents txtQuestion As MSForms.TextBox
Private WithEvents txtFirst As MSForms.TextBox
Private WithEvents txtSecond As MSForms.TextBox

Private mBoxes(0 To 5) As Object
Private mPages(0 To 5) As CPage
Private mTabs(0 To 5) As Object
Private mLinks As Collection
Private mTitle As Object
Private mLead As Object
Private mFirstCaption As Object
Private mSecondCaption As Object
Private mVersionCaption As Object
Private mVersion As Object
Private mGo(1 To 2) As Object           ' each button is a blue box with a caption on it
Private mGoText(1 To 2) As Object
Private mAsk As Object
Private mAskText As Object
Private mStatus As Object
Private mNewChat As Object
Private mCurrent As Long
Private mTyped(0 To 5, 1 To 2) As String
Private mConversation As String
Private mChatName As String
Private mBusy As Boolean
Private mReopening As Boolean            ' a lookup from the history is not written to it again

' Building the window ------------------------------------------------------------------

''' <summary>
''' Builds the window when it opens for the first time, and shows the Ask tab.
''' </summary>
Private Sub UserForm_Initialize()
    Dim i As Long
    LoadData
    Set mLinks = New Collection
    Me.BackColor = PAGE_COLOR
    Me.Width = Between(Application.Width * 0.72, 640, 860)
    Me.Height = Between(Application.Height * 0.88, 430, 680)
    BuildHeader
    BuildForm
    For i = 0 To 5
        BuildPage i
    Next i
    BuildAskBox
    NewChat
    ShowTab 0
End Sub

''' <summary>
''' Keeps a number within limits.
''' </summary>
''' <param name="value">The number.</param>
''' <param name="least">The lowest it may be.</param>
''' <param name="most">The highest it may be.</param>
''' <returns>The number, or the limit it went past.</returns>
Private Function Between(ByVal value As Double, ByVal least As Double, ByVal most As Double) As Double
    Between = value
    If value < least Then Between = least
    If value > most Then Between = most
End Function

''' <summary>
''' Draws the name and the tabs along the top.
''' </summary>
Private Sub BuildHeader()
    Dim back As Object, i As Long, x As Single, names() As String, keys() As String, wide As Variant
    names = Split(TAB_NAMES, "|")
    keys = Split(TAB_KEYS, "|")
    wide = Array(40, 66, 64, 66, 112, 56)
    Set back = AddLabel("", 0, 0, Me.InsideWidth, HEADER_HEIGHT, 10, INK)
    back.BackStyle = 1
    back.BackColor = WHITE
    Set back = AddLabel("", 0, HEADER_HEIGHT, Me.InsideWidth, 0.75, 10, INK)
    back.BackStyle = 1
    back.BackColor = LINE_COLOR
    Set back = AddLabel(ChrW(&H5E8) & ChrW(&H5DE) & ChrW(&H5D6), EDGE, 7, 38, 24, 17, BLUE)
    back.Font.Name = "Times New Roman"
    Set back = AddLabel("Remez", EDGE + 38, 10, 60, 20, 12, INK)
    back.Font.Bold = True
    x = EDGE + 104
    For i = 0 To 5
        Set back = AddLabel("", x, 8, wide(i), 22, 10, INK)
        back.BackStyle = 1
        back.BackColor = WHITE
        MakeLink back, "tab", keys(i)
        Set mTabs(i) = AddLabel(names(i), x, 11, wide(i), 16, 10, SOFT)
        mTabs(i).TextAlign = 2
        mTabs(i).Tag = back.Name
        MakeLink mTabs(i), "tab", keys(i)
        x = x + wide(i) + 4
    Next i
End Sub

''' <summary>
''' Draws the title, boxes, version list and buttons that the four study tabs share.
''' </summary>
Private Sub BuildForm()
    Set mTitle = AddLabel("", EDGE, 48, Me.InsideWidth - 2 * EDGE, 24, 16, INK)
    mTitle.Font.Bold = True
    Set mLead = AddLabel("", EDGE, 74, Me.InsideWidth - 2 * EDGE, 16, 10, SOFT)
    Set mFirstCaption = AddLabel("", EDGE, 98, 200, 13, 9, SOFT)
    Set mSecondCaption = AddLabel("", EDGE, 98, 200, 13, 9, SOFT)
    Set mVersionCaption = AddLabel("Version", EDGE, 98, 80, 13, 9, SOFT)
    Set txtFirst = AddBox("boxFirst")
    Set txtSecond = AddBox("boxSecond")
    Set mVersion = Me.Controls.Add("Forms.ComboBox.1", "cboVersion")
    mVersion.Top = 113
    mVersion.Height = 24
    mVersion.Width = 100
    mVersion.Style = 2
    mVersion.SpecialEffect = 0
    mVersion.BorderStyle = 1
    mVersion.BorderColor = LINE_COLOR
    mVersion.Font.Name = UI_FONT
    mVersion.Font.Size = 11
    mVersion.AddItem "King James"
    mVersion.AddItem "Ethiopian"
    mVersion.ListIndex = 0
    AddButton 1, "go"
    AddButton 2, "gematria"
End Sub

''' <summary>
''' Adds a blue button, made of a box and a caption.
''' </summary>
''' <param name="i">The button's number: 1 for the main one, 2 for Calculate.</param>
''' <param name="action">What a click does.</param>
Private Sub AddButton(ByVal i As Long, ByVal action As String)
    Set mGo(i) = AddLabel("", 0, 113, 76, 24, 10, WHITE)
    mGo(i).BackStyle = 1
    mGo(i).BackColor = BLUE
    Set mGoText(i) = AddLabel("", 0, 117, 76, 16, 10, WHITE)
    mGoText(i).TextAlign = 2
    mGoText(i).Font.Bold = True
    MakeLink mGo(i), action, ""
    MakeLink mGoText(i), action, ""
End Sub

''' <summary>
''' Adds a text box in the dialog's style.
''' </summary>
''' <param name="title">The box's name.</param>
''' <returns>The box.</returns>
Private Function AddBox(ByVal title As String) As Object
    Dim box As Object
    Set box = Me.Controls.Add("Forms.TextBox.1", title)
    box.Top = 113
    box.Height = 24
    box.SpecialEffect = 0
    box.BorderStyle = 1
    box.BorderColor = LINE_COLOR
    box.Font.Name = UI_FONT
    box.Font.Size = 11
    box.ForeColor = INK
    Set AddBox = box
End Function

''' <summary>
''' Adds the scrolling page below a tab.
''' </summary>
''' <param name="i">The tab's number, from 0.</param>
Private Sub BuildPage(ByVal i As Long)
    Dim box As Object
    Set box = Me.Controls.Add("Forms.Frame.1", "fraPage" & i)
    box.Caption = ""
    box.SpecialEffect = 0
    box.BorderStyle = 0
    box.BackColor = PAGE_COLOR
    box.Left = 0
    box.Top = IIf(i = 0 Or i = 5, HEADER_HEIGHT + 2, FORM_BOTTOM)
    box.Width = Me.InsideWidth
    box.Height = Me.InsideHeight - FOOTER_HEIGHT - box.Top - IIf(i = 0, 58, 0)
    box.ScrollBars = 2
    box.KeepScrollBarsVisible = 0
    Set mBoxes(i) = box
    Set mPages(i) = New CPage
    mPages(i).Attach box
End Sub

''' <summary>
''' Draws the question box, the Ask button, the status line and the link for a new chat.
''' </summary>
Private Sub BuildAskBox()
    Dim y As Single
    y = Me.InsideHeight - FOOTER_HEIGHT - 50
    Set txtQuestion = AddBox("boxQuestion")
    txtQuestion.MultiLine = True
    txtQuestion.WordWrap = True
    txtQuestion.MaxLength = 4000
    txtQuestion.Left = EDGE
    txtQuestion.Top = y
    txtQuestion.Width = Me.InsideWidth - 2 * EDGE - 84
    txtQuestion.Height = 44
    Set mAsk = AddLabel("", Me.InsideWidth - EDGE - 76, y, 76, 44, 11, WHITE)
    mAsk.BackStyle = 1
    mAsk.BackColor = BLUE
    Set mAskText = AddLabel("Ask", Me.InsideWidth - EDGE - 76, y + 13, 76, 18, 11, WHITE)
    mAskText.TextAlign = 2
    mAskText.Font.Bold = True
    MakeLink mAsk, "ask", ""
    MakeLink mAskText, "ask", ""
    Set mStatus = AddLabel("", EDGE, Me.InsideHeight - 19, Me.InsideWidth - 150, 14, 9, SOFT)
    Set mNewChat = AddLabel("Start a new chat", Me.InsideWidth - EDGE - 100, Me.InsideHeight - 19, 100, 14, 9, BLUE)
    mNewChat.TextAlign = 3
    mNewChat.Font.Underline = True
    MakeLink mNewChat, "new", ""
End Sub

''' <summary>
''' Adds a transparent label to the window.
''' </summary>
''' <param name="text">The label's text.</param>
''' <param name="x">The left edge, in points.</param>
''' <param name="y">The top edge, in points.</param>
''' <param name="wide">The width, in points.</param>
''' <param name="high">The height, in points.</param>
''' <param name="size">The size of the letters, in points.</param>
''' <param name="color">The color of the letters.</param>
''' <returns>The label.</returns>
Private Function AddLabel(ByVal text As String, ByVal x As Single, ByVal y As Single, ByVal wide As Single, ByVal high As Single, _
                          ByVal size As Single, ByVal color As Long) As Object
    Dim label As Object
    Set label = Me.Controls.Add("Forms.Label.1")
    label.Left = x
    label.Top = y
    label.Width = wide
    label.Height = high
    label.BackStyle = 0
    label.Font.Name = UI_FONT
    label.Font.Size = size
    label.ForeColor = color
    label.Caption = text
    Set AddLabel = label
End Function

''' <summary>
''' Makes a label clickable, for as long as the window exists.
''' </summary>
''' <param name="label">The label.</param>
''' <param name="action">What a click does.</param>
''' <param name="value">What the action needs.</param>
Private Sub MakeLink(ByVal label As Object, ByVal action As String, ByVal value As String)
    Dim link As CLink
    Set link = New CLink
    link.Attach label, action, value
    mLinks.Add link
End Sub

' Tabs ---------------------------------------------------------------------------------------

''' <summary>
''' Shows a tab with what was last typed in it, and hides the others.
''' </summary>
''' <param name="i">The tab's number, from 0.</param>
Private Sub ShowTab(ByVal i As Long)
    Dim k As Long, tool As Boolean
    mTyped(mCurrent, 1) = txtFirst.Text
    mTyped(mCurrent, 2) = txtSecond.Text
    mCurrent = i
    For k = 0 To 5
        mBoxes(k).Visible = (k = i)
        mTabs(k).ForeColor = IIf(k = i, BLUE, SOFT)
        mTabs(k).Font.Bold = (k = i)
        Me.Controls(mTabs(k).Tag).BackColor = IIf(k = i, WASH, WHITE)
    Next k
    tool = (i >= 1 And i <= 4)
    mTitle.Visible = tool: mLead.Visible = tool
    mFirstCaption.Visible = tool: txtFirst.Visible = tool
    mGo(1).Visible = tool: mGoText(1).Visible = tool
    mVersion.Visible = (i >= 2 And i <= 4): mVersionCaption.Visible = mVersion.Visible
    txtSecond.Visible = (i = 1 Or i = 3): mSecondCaption.Visible = txtSecond.Visible
    mGo(2).Visible = (i = 3): mGoText(2).Visible = (i = 3)
    txtQuestion.Visible = (i = 0): mAsk.Visible = (i = 0): mAskText.Visible = (i = 0)
    mNewChat.Visible = (i = 0)
    txtFirst.Text = mTyped(i, 1)
    txtSecond.Text = mTyped(i, 2)
    Select Case i
        Case 1: Arrange "Compare texts", "See one passage in every version, or add a second passage to compare two events.", _
                        "Passage, such as Genesis 6:1-4", "Second passage (optional), such as 1 Enoch 6", "Compare"
        Case 2: Arrange "Find patterns", "See where a word appears and which words keep it company. Put a phrase in double quotes.", _
                        "Word or phrase, such as covenant", "", "Find"
        Case 3: Arrange "Biblical numbers", "See every verse that states a number, or add up the letters of a Hebrew or Greek word (gematria).", _
                        "Number", "Hebrew or Greek word", "Look up"
        Case 4: Arrange "Cross-references", "Passages that readers link to this one, the most useful first.", _
                        "Passage, such as Genesis 22:8", "", "Find links"
        Case 5: DrawHistory
    End Select
    If i = 3 And mPages(3).Bottom < 20 Then DrawNumberChips
    If Not mBusy Then mStatus.Caption = "Explanations are written by AI and can be wrong. Boxed verses come straight from the stored text."
    On Error Resume Next                    ' focus fails while the window is still opening
    If i = 0 Then txtQuestion.SetFocus
    If tool Then txtFirst.SetFocus
End Sub

''' <summary>
''' Names the current tab's boxes and buttons, and places them from left to right.
''' </summary>
''' <param name="title">The tab's title.</param>
''' <param name="lead">The line below the title.</param>
''' <param name="first">The caption of the first box.</param>
''' <param name="second">The caption of the second box. Empty if there is none.</param>
''' <param name="button">The caption of the main button.</param>
Private Sub Arrange(ByVal title As String, ByVal lead As String, ByVal first As String, ByVal second As String, ByVal button As String)
    Dim x As Single, wide As Single
    mTitle.Caption = title
    mLead.Caption = lead
    mFirstCaption.Caption = first
    mSecondCaption.Caption = second
    mGoText(1).Caption = button
    mGoText(2).Caption = "Calculate"
    wide = (Me.InsideWidth - 2 * EDGE - 84 - 8) / 2
    If mCurrent = 3 Then wide = 100
    x = EDGE
    x = PlaceBox(txtFirst, mFirstCaption, x, wide)
    If mCurrent = 1 Then x = PlaceBox(txtSecond, mSecondCaption, x, wide)
    If mCurrent <> 1 Then x = PlaceBox(mVersion, mVersionCaption, x, 104)
    mGo(1).Left = x: mGoText(1).Left = x
    x = x + 76 + 26
    If mCurrent = 3 Then
        x = PlaceBox(txtSecond, mSecondCaption, x, Me.InsideWidth - x - 84 - EDGE)
        mGo(2).Left = x: mGoText(2).Left = x
    End If
End Sub

''' <summary>
''' Places a box and its caption.
''' </summary>
''' <param name="box">The text box or list.</param>
''' <param name="caption">The label above it.</param>
''' <param name="x">The left edge, in points.</param>
''' <param name="wide">The width, in points.</param>
''' <returns>Where the next box can start, in points.</returns>
Private Function PlaceBox(ByVal box As Object, ByVal caption As Object, ByVal x As Single, ByVal wide As Single) As Single
    box.Left = x
    box.Width = wide
    caption.Left = x
    caption.Width = wide
    PlaceBox = x + wide + 8
End Function

' What the buttons and links do ----------------------------------------------------------------

''' <summary>
''' Does what a button or link stands for. While the AI is answering, only the Ask button works, and it stops the
''' question.
''' </summary>
''' <param name="action">The action's name, such as tab, ask or go.</param>
''' <param name="value">What the action needs, such as a tab's name or a history row.</param>
Public Sub Act(ByVal action As String, ByVal value As String)
    If mBusy Then
        If action = "ask" Then
            StopRequested = True
            ShowStatus "Stopping" & ChrW(8230)
        End If
        Exit Sub
    End If
    Select Case action
        Case "tab": ShowTab TabNumber(value)
        Case "ask": AskQuestion txtQuestion.Text
        Case "example": AskQuestion value
        Case "about": ShowTab 0: txtQuestion.Text = value
        Case "new": NewChat
        Case "go": RunLookup mCurrent, txtFirst.Text, txtSecond.Text
        Case "number": txtFirst.Text = Replace(value, ",", ""): RunLookup 3, txtFirst.Text, ""
        Case "gematria": RunLookup 6, "", txtSecond.Text
        Case "reopen": Reopen CLng(value)
    End Select
End Sub

''' <summary>
''' Finds a tab by its name in links.
''' </summary>
''' <param name="key">The name, such as compare or links.</param>
''' <returns>The tab's number. 0, the Ask tab, if there is no such name.</returns>
Private Function TabNumber(ByVal key As String) As Long
    Dim i As Long, keys() As String
    keys = Split(TAB_KEYS, "|")
    For i = 0 To UBound(keys)
        If keys(i) = key Then TabNumber = i
    Next i
End Function

''' <summary>
''' Shows a message in the line at the bottom.
''' </summary>
''' <param name="message">The message.</param>
Public Sub ShowStatus(ByVal message As String)
    mStatus.Caption = message
    Me.Repaint
End Sub

''' <summary>
''' Turns the Ask button into Stop while the AI is answering, and back.
''' </summary>
''' <param name="busy">True while the AI is answering.</param>
Private Sub SetBusy(ByVal busy As Boolean)
    mBusy = busy
    mAskText.Caption = IIf(busy, "Stop", "Ask")
    mAsk.BackColor = IIf(busy, SOFT, BLUE)
End Sub

' Asking -------------------------------------------------------------------------------------------

''' <summary>
''' Forgets the current chat, and shows some questions to start with.
''' </summary>
Private Sub NewChat()
    EndChat
    mConversation = ""
    mChatName = "Chat " & Format$(Now, "yyyy-mm-dd hh:mm:ss")
    With mPages(0)
        .Clear
        .Heading "What would you like to study?"
        .Fine "Ask in English, Spanish or Hebrew. Boxed verses come straight from the stored Bible text."
        .Example "What does the number 40 mean in the Bible?", "example", "What does the number 40 mean in the Bible?"
        .Example "Compare Noah's flood with the crossing of the Red Sea", "example", "Compare Noah's flood with the crossing of the Red Sea"
        .Example "Traduce Juan 1:1-5 al espa" & ChrW(241) & "ol y al hebreo", "example", "Traduce Juan 1:1-5 al espa" & ChrW(241) & "ol y al hebreo"
        .Example "What does 1 Enoch add to the story in Genesis 6?", "example", "What does 1 Enoch add to the story in Genesis 6?"
        .ScrollTo 0
    End With
End Sub

''' <summary>
''' Sends a question to the AI, shows the answer and writes both to the history.
''' </summary>
''' <param name="question">The question. Nothing happens if it is empty.</param>
Private Sub AskQuestion(ByVal question As String)
    Dim reply As String, lookups As String, began As Double, problem As String, top As Single
    question = Trim$(question)
    If question = "" Then Exit Sub
    If mConversation = "" Or mPages(0).Bottom > 20000 Then mPages(0).Clear
    top = mPages(0).Bottom
    mPages(0).Bubble question
    mPages(0).ScrollTo top
    txtQuestion.Text = ""
    SetBusy True
    Set Watcher = Me
    began = Timer
    On Error Resume Next
    reply = RemezMeridian.Answer(question, mConversation, lookups)
    If Err.Number <> 0 Then problem = Err.Description
    On Error GoTo 0
    Set Watcher = Nothing
    SetBusy False
    began = Timer - began
    If began < 0 Then began = began + 86400#        ' it ran past midnight
    If problem = "" Then
        mPages(0).Answer reply
        mConversation = mConversation & Turn("PERSON", question) & Turn("REMEZ", reply)
        Remember "Ask", question, reply, lookups, began, mChatName, "ask"
        ShowStatus LookupCount(lookups) & " in " & Format$(began, "0") & " seconds, answered by " & ModelName() & " through Meridian."
    Else
        mPages(0).Problem problem
        txtQuestion.Text = question                  ' so it can be sent again
        ShowStatus ""
    End If
    mPages(0).ScrollTo top
End Sub

''' <summary>
''' Says how many lookups an answer took.
''' </summary>
''' <param name="lookups">The lookups, one on each line.</param>
''' <returns>The number with the word, such as "2 lookups".</returns>
Private Function LookupCount(ByVal lookups As String) As String
    Dim n As Long
    If lookups <> "" Then n = UBound(Split(lookups, vbLf)) + 1
    LookupCount = n & IIf(n = 1, " lookup", " lookups")
End Function

' The study tools ---------------------------------------------------------------------------------------

''' <summary>
''' Runs one of the study tools, shows what it found and writes it to the history.
''' </summary>
''' <param name="tool">1 to 4 for the tabs, or 6 for the letter values on the Numbers tab.</param>
''' <param name="first">What was typed in the first box.</param>
''' <param name="second">What was typed in the second box.</param>
Private Sub RunLookup(ByVal tool As Long, ByVal first As String, ByVal second As String)
    Dim page As CPage, found As String, began As Double, code As String, title As String
    first = Trim$(first)
    second = Trim$(second)
    Set page = mPages(IIf(tool = 6, 3, tool))
    code = IIf(mVersion.ListIndex = 1, "ETH", "KJV")
    page.Clear
    ShowStatus "Looking" & ChrW(8230)
    began = Timer
    On Error GoTo Wrong
    Select Case tool
        Case 1
            title = "Compare"
            If second = "" Then found = DrawVersions(page, first) Else found = DrawPassages(page, first, second)
        Case 2: title = "Patterns": found = DrawPattern(page, first, EnglishVersion(code))
        Case 3: title = "Numbers": found = DrawNumber(page, first, EnglishVersion(code))
        Case 4: title = "Cross-references": found = DrawLinks(page, first, EnglishVersion(code))
        Case 6: title = "Gematria": found = DrawGematria(page, second)
    End Select
    page.ScrollTo 0
    If Not mReopening Then Remember title, first & IIf(first <> "" And second <> "", " with ", "") & second, found, "", Timer - began, "", _
             tool & "|" & Replace(first, "|", " ") & "|" & Replace(second, "|", " ") & "|" & code
    ShowStatus "Worked out from the stored text in " & Format$(Timer - began, "0.0") & " seconds, without AI."
    Exit Sub
Wrong:
    page.Problem Err.Description
    page.ScrollTo 0
    ShowStatus ""
End Sub

''' <summary>
''' Shows a passage in every version side by side, with the words that differ between the English ones.
''' </summary>
''' <param name="page">The page to draw on.</param>
''' <param name="reference">The passage.</param>
''' <returns>A summary for the history.</returns>
Private Function DrawVersions(ByVal page As CPage, ByVal reference As String) As String
    Dim r As TRef, version As Long, rows(1 To 3) As Long, lasts(1 To 3) As Long, n As Long, key As Long, shown As Long
    Dim passages(1 To 3) As String, cites(1 To 3) As String, hebrew(1 To 3) As Boolean, onlyKjv As String, onlyEth As String
    Dim english(1 To 2) As String, total As Long
    r = ParseRef(reference)
    For version = 1 To 3
        rows(version) = RowFrom(version, r.FirstKey)
        lasts(version) = RowFrom(version, r.LastKey + 1) - 1
        If lasts(version) - rows(version) + 1 > total Then total = lasts(version) - rows(version) + 1
    Next version
    If total = 0 Then Fail reference & " is not in any of these versions."
    Do While shown < 30
        key = r.LastKey + 1
        For version = 1 To 3
            If rows(version) <= lasts(version) Then
                If Texts(version).Keys(rows(version)) < key Then key = Texts(version).Keys(rows(version))
            End If
        Next version
        If key > r.LastKey Then Exit Do
        n = 0
        english(1) = "": english(2) = ""
        For version = 1 To 3
            If rows(version) <= lasts(version) Then
                If Texts(version).Keys(rows(version)) = key Then
                    n = n + 1
                    passages(n) = Texts(version).Words(rows(version))
                    cites(n) = RowLabel(version, rows(version)) & " " & ChrW(183) & " " & Texts(version).Code
                    hebrew(n) = (version = WLC)
                    If version <> WLC Then english(version) = passages(n)
                    rows(version) = rows(version) + 1
                End If
            End If
        Next version
        page.VerseColumns passages, cites, hebrew, n
        If english(1) <> "" And english(2) <> "" Then
            WordDifferences english(1), english(2), onlyKjv, onlyEth
            If onlyKjv & onlyEth <> "" Then page.Highlight "Only in KJV: " & Dash(onlyKjv) & vbLf & "Only in ETH: " & Dash(onlyEth)
        End If
        shown = shown + 1
    Loop
    If total > shown Then page.Fine "The first " & shown & " verses are shown."
    page.Fine "KJV: " & SourceNote(KJV, r.Book)
    page.Fine "ETH: " & SourceNote(ETH, r.Book)
    page.Fine "WLC: " & SourceNote(WLC, r.Book)
    page.TextLink "Ask Remez about this", "about", "Compare the versions of " & reference & ". Which differences matter for the meaning?"
    DrawVersions = shown & " verses side by side"
End Function

''' <summary>
''' Shows a dash where there is nothing.
''' </summary>
''' <param name="text">The text.</param>
''' <returns>The text, or a dash if it is empty.</returns>
Private Function Dash(ByVal text As String) As String
    Dash = IIf(text = "", ChrW(8211), text)
End Function

''' <summary>
''' Shows two passages and the less common words they share. In the King James, unless a passage is only in the
''' Ethiopian Bible.
''' </summary>
''' <param name="page">The page to draw on.</param>
''' <param name="first">One passage.</param>
''' <param name="second">The other passage.</param>
''' <returns>A summary for the history.</returns>
Private Function DrawPassages(ByVal page As CPage, ByVal first As String, ByVal second As String) As String
    Dim a As TPassage, b As TPassage, s As TShared, version As Long, i As Long, hints As String, found As String
    version = ETH                               ' King James, unless a passage is only in the Ethiopian Bible
    If HasPassage(first, KJV) And HasPassage(second, KJV) Then version = KJV
    a = Passage(first, version)
    b = Passage(second, version)
    s = SharedWords(a, b)
    page.Heading "Words they share"
    If s.Count = 0 Then
        page.Para "These passages share no distinctive words."
    Else
        For i = 1 To s.Count
            hints = hints & IIf(i > 1, "|", "") & "In " & Plural(s.Spread(i), "verse") & " of the whole text"
            found = found & IIf(i > 1, ", ", "") & s.Words(i)
        Next i
        page.Chips s.Words, s.Count, "", hints
    End If
    page.Fine "Rarest first. Very common words are left out."
    page.PassageCard a.Version, a.FirstRow, a.Count, a.Shortened
    page.PassageCard b.Version, b.FirstRow, b.Count, b.Shortened
    page.TextLink "Ask Remez about this", "about", "Compare " & first & " with " & second & ". What do they have in common, and how do they differ?"
    DrawPassages = "Words they share: " & Dash(found)
End Function

''' <summary>
''' Shows where a word appears across the books, and which words keep it company.
''' </summary>
''' <param name="page">The page to draw on.</param>
''' <param name="words">The word or phrase.</param>
''' <param name="version">The version's number.</param>
''' <returns>A summary for the history.</returns>
Private Function DrawPattern(ByVal page As CPage, ByVal words As String, ByVal version As Long) As String
    Dim p As TPattern, s As TSearch, i As Long, hints As String
    p = WordPattern(words, version)
    DrawPattern = Plural(p.Uses, "use") & " in " & Plural(p.Verses, "verse") & ", from " & RowLabel(version, p.FirstRow) & " to " & _
                  RowLabel(version, p.LastRow) & ". Forms counted: " & p.Forms & "."
    page.Para DrawPattern
    If p.CompanyCount > 0 Then
        page.Heading "Words that keep it company"
        For i = 1 To p.CompanyCount
            hints = hints & IIf(i > 1, "|", "") & "In " & Plural(p.CompanyVerses(i), "verse") & " here, " & _
                    Format$(p.CompanyLift(i), "0.0") & " times more often than usual"
        Next i
        page.Chips p.Company, p.CompanyCount, "", hints
    End If
    page.Heading "Verses in each book"
    page.Bars p.PerBook
    s = Search(words, version, "", 20)
    page.Heading "Closest matches"
    For i = 1 To s.Count
        page.VerseCard Texts(version).Words(s.Rows(i)), RowLabel(version, s.Rows(i)), False
    Next i
    page.TextLink "Ask Remez about this", "about", "What patterns do you see in how the Bible uses " & words & "?"
End Function

''' <summary>
''' Shows the numbers that have a traditional meaning, to click on.
''' </summary>
Private Sub DrawNumberChips()
    Dim cells As Variant, names() As String, hints As String, i As Long, n As Long
    cells = Table("data_Meanings", 2)
    n = UBound(cells, 1)
    ReDim names(1 To n)
    For i = 1 To n
        names(i) = Format$(CDbl(cells(i, 1)), "#,##0")
        hints = hints & IIf(i > 1, "|", "") & cells(i, 2)
    Next i
    mPages(3).Fine "Numbers with a traditional meaning:"
    mPages(3).Chips names, n, "number", hints
    mPages(3).ScrollTo 0
End Sub

''' <summary>
''' Shows a number's meaning and the verses that state it.
''' </summary>
''' <param name="page">The page to draw on.</param>
''' <param name="typed">The number as it was typed.</param>
''' <param name="version">The version's number.</param>
''' <returns>A summary for the history.</returns>
Private Function DrawNumber(ByVal page As CPage, ByVal typed As String, ByVal version As Long) As String
    Dim n As TNumber, i As Long, shown As String, reference As Variant, p As TPassage, own As Long, name As String
    n = LookUpNumber(typed, version)
    DrawNumberChips
    shown = Format$(CDbl(n.Value), "#,##0")
    page.Heading shown & IIf(n.HasMeaning, ": " & n.Theme, "")
    If n.HasMeaning Then
        page.SmallHeading "What the text says"
        page.Para n.InText
        For Each reference In Split(n.KeyVerses, "|")
            name = reference
            own = version
            If Left$(name, 4) = "ETH " Then own = ETH: name = Mid$(name, 5)
            p = Passage(name, own)
            page.PassageCard p.Version, p.FirstRow, p.Count, p.Shortened
        Next reference
        page.SmallHeading "How tradition reads it"
        page.Para n.Tradition
    Else
        page.Para "Remez has no traditional meaning on file for this number."
    End If
    page.SmallHeading "Verses that state " & shown
    If n.Total = 0 Then
        page.Para "No verse in this version states it."
    Else
        page.Para Plural(n.Total, "verse") & IIf(n.Total > 20, ". The first 20 are below.", ".")
    End If
    If n.Value = "1" Then page.Fine Quoted("One") & " and " & Quoted("first") & " on their own are not counted."
    If n.Total > 0 Then page.Bars n.PerBook
    For i = 1 To n.Total
        If i > 20 Then Exit For
        page.VerseCard Texts(version).Words(n.Rows(i)), RowLabel(version, n.Rows(i)) & " " & ChrW(183) & " " & Quoted(n.Phrases(i)), False
    Next i
    page.TextLink "Ask Remez about this", "about", "What does the number " & shown & " mean in the Bible?"
    DrawNumber = Plural(n.Total, "verse") & " in " & Texts(version).Code & IIf(n.HasMeaning, ". " & n.Theme, "")
End Function

''' <summary>
''' Shows the sum of a word's letters, and Hebrew Bible words with the same sum.
''' </summary>
''' <param name="page">The page to draw on.</param>
''' <param name="word">The Hebrew or Greek word or phrase.</param>
''' <returns>A summary for the history.</returns>
Private Function DrawGematria(ByVal page As CPage, ByVal word As String) As String
    Dim g As TGematria, i As Long, same() As String, hints As String
    g = Gematria(word)
    DrawNumberChips
    For i = 1 To g.WordCount
        page.VerseCard g.Words(i), g.Sums(i) & " = " & g.Values(i), g.Hebrew
    Next i
    page.Heading "Total: " & Format$(g.Standard, "#,##0")
    DrawGematria = "Total " & g.Standard
    If g.Hebrew Then
        page.Bullet "Final letters counted as 500 to 900: " & Format$(g.LargeFinals, "#,##0"), ChrW(8226)
        page.Bullet "Place in the alphabet: " & Format$(g.Ordinal, "#,##0"), ChrW(8226)
        page.Bullet "Without zeros: " & Format$(g.Small, "#,##0"), ChrW(8226)
        If g.SameCount > 0 Then
            page.SmallHeading "Hebrew Bible words that also add up to " & g.Standard
            ReDim same(1 To g.SameCount)
            For i = 1 To g.SameCount
                same(i) = g.Same(i)
                hints = hints & IIf(i > 1, "|", "") & Plural(g.SameUses(i), "use") & ", first in " & KeyLabel(g.SameFirst(i), False)
            Next i
            page.Chips same, g.SameCount, "", hints
        End If
    End If
    page.Fine "Many words share a value, so a match alone doesn't show a connection."
End Function

''' <summary>
''' Shows the passages that readers link to this one.
''' </summary>
''' <param name="page">The page to draw on.</param>
''' <param name="reference">The passage.</param>
''' <param name="version">The version's number.</param>
''' <returns>A summary for the history.</returns>
Private Function DrawLinks(ByVal page As CPage, ByVal reference As String, ByVal version As Long) As String
    Dim k As TLinks, i As Long
    k = CrossReferences(reference, version, 15)
    If k.Note <> "" Then page.Para k.Note
    For i = 1 To k.Count
        page.VerseCard k.Passages(i), k.Refs(i) & " " & ChrW(183) & " " & Plural(k.Votes(i), "vote"), False
        DrawLinks = DrawLinks & IIf(i > 1, "; ", "") & k.Refs(i)
    Next i
    page.TextLink "Ask Remez about this", "about", "What events and passages connect with " & reference & "?"
End Function

''' <summary>
''' Writes a number with its word.
''' </summary>
''' <param name="n">The number.</param>
''' <param name="word">The word for one of them.</param>
''' <returns>Both, with an s on the word unless the number is 1.</returns>
Private Function Plural(ByVal n As Long, ByVal word As String) As String
    Plural = Format$(n, "#,##0") & " " & word & IIf(n = 1, "", "s")
End Function

' History ----------------------------------------------------------------------------------------------------

''' <summary>
''' Shows the newest 30 entries of the History sheet, to click on.
''' </summary>
Private Sub DrawHistory()
    Dim row As Variant, n As Long
    With mPages(5)
        .Clear
        .Heading "History"
        .Fine "The newest 30 questions and lookups. The History sheet has all of them, and is saved when you save the workbook."
        For Each row In HistoryRows(30)
            n = n + 1
            .Example HistoryCell(row, 2) & ": " & Left$(HistoryCell(row, 3), 200), "reopen", CStr(row)
        Next row
        If n = 0 Then .Para "Nothing yet. Ask a question or look something up."
        .ScrollTo 0
    End With
End Sub

''' <summary>
''' Shows a saved answer again, or runs a saved lookup again. Nothing is sent to the AI.
''' </summary>
''' <param name="row">The entry's row on the History sheet.</param>
Public Sub Reopen(ByVal row As Long)
    Dim parts() As String, tool As Long
    If mBusy Then Exit Sub
    parts = Split(HistoryCell(row, 8), "|")
    If UBound(parts) < 0 Then Exit Sub
    If parts(0) = "ask" Then
        ShowTab 0
        EndChat
        mConversation = Turn("PERSON", HistoryCell(row, 3)) & Turn("REMEZ", HistoryCell(row, 4))
        mPages(0).Clear
        mPages(0).Bubble HistoryCell(row, 3)
        mPages(0).Answer HistoryCell(row, 4)
        mPages(0).ScrollTo 0
        ShowStatus "From your history. You can carry on from here."
    ElseIf UBound(parts) = 3 Then
        tool = CLng(parts(0))
        ShowTab IIf(tool = 6, 3, tool)
        txtFirst.Text = parts(1)
        txtSecond.Text = parts(2)
        mVersion.ListIndex = IIf(parts(3) = "ETH", 1, 0)
        mReopening = True
        RunLookup tool, parts(1), parts(2)
        mReopening = False
    End If
End Sub

' Keys and closing ---------------------------------------------------------------------------------------------

''' <summary>
''' Enter sends the question, Shift+Enter starts a new line, and Page Up and Page Down scroll the answers.
''' </summary>
''' <param name="KeyCode">The key. Set to 0 when it was handled here.</param>
''' <param name="Shift">Which of Shift, Ctrl and Alt are down.</param>
Private Sub txtQuestion_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = 13 And (Shift And 1) = 0 Then       ' Shift+Enter starts a new line
        KeyCode = 0
        If Not mBusy Then AskQuestion txtQuestion.Text
    ElseIf KeyCode = 33 Or KeyCode = 34 Then
        TurnPage KeyCode.Value
        KeyCode = 0
    End If
End Sub

''' <summary>
''' Enter runs the lookup, and Page Up and Page Down scroll the results.
''' </summary>
''' <param name="KeyCode">The key. Set to 0 when Enter was handled here.</param>
''' <param name="Shift">Which of Shift, Ctrl and Alt are down.</param>
Private Sub txtFirst_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = 13 Then
        KeyCode = 0
        Act "go", ""
    ElseIf KeyCode = 33 Or KeyCode = 34 Then
        TurnPage KeyCode.Value
    End If
End Sub

''' <summary>
''' Enter runs the lookup, or adds up the letters on the Numbers tab. Page Up and Page Down scroll the results.
''' </summary>
''' <param name="KeyCode">The key. Set to 0 when Enter was handled here.</param>
''' <param name="Shift">Which of Shift, Ctrl and Alt are down.</param>
Private Sub txtSecond_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = 13 Then
        KeyCode = 0
        Act IIf(mCurrent = 3, "gematria", "go"), ""
    ElseIf KeyCode = 33 Or KeyCode = 34 Then
        TurnPage KeyCode.Value
    End If
End Sub

''' <summary>
''' Scrolls the results by most of a page.
''' </summary>
''' <param name="key">The key's code: 34 is Page Down, and anything else goes up.</param>
Private Sub TurnPage(ByVal key As Integer)
    mPages(mCurrent).Move IIf(key = 34, 1, -1) * mBoxes(mCurrent).InsideHeight * 0.85
End Sub

''' <summary>
''' Hides the window when its X is clicked, so that the conversation is still there when it opens again. A question
''' that is still running is stopped.
''' </summary>
''' <param name="Cancel">Set to True, so that the window isn't unloaded.</param>
''' <param name="CloseMode">What is closing the window. 0 is the X.</param>
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = 0 Then
        Cancel = True
        If mBusy Then StopRequested = True
        Me.Hide
    End If
End Sub
