' ============================================================================
' Remez for Excel
' File: RemezMeridian.bas
' Author: Angel Hernandez (me@angelhernandezm.com)
' Description:
' The AI side. Excel talks to Meridian through COM, and Meridian talks to the
' AI model.
'
' The workbook registers its lookups as tools of a Meridian agent. A question
' runs in the background: Excel keeps asking how it is going, runs the lookups
' the AI asks for, and stays responsive, so that a question can be stopped at
' any moment.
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

Private Const AGENT_NAME As String = "remez"
Private Const MOST_LOOKUPS As Long = 30         ' for one question, so that none runs up a large bill
Private Const PATIENCE As Long = 5              ' more requests than this after the last lookup end the question
Private Const LONGEST_CHAT As Long = 400000     ' characters, after which a chat goes on without its old lookups
Private Const LONGEST_RETELLING As Long = 40000

Public StopRequested As Boolean
Public Watcher As Object                    ' the dialog, so it can show what is happening
Public Agents As Object                     ' Meridian.AgentService. The tests put a stand-in here

Private mReady As Boolean
Private mSession As String                  ' Meridian's side of the current chat, which remembers earlier questions and lookups
Private mSize As Long

''' <summary>
''' Asks the AI a question and runs the lookups it asks for until the answer is there. Excel stays responsive. Stops
''' with a message if there is no answer.
''' </summary>
''' <param name="question">The question.</param>
''' <param name="conversation">The chat so far. It is only sent when Meridian doesn't have it: after reopening one
''' from the history.</param>
''' <param name="lookups">Receives the lookups the AI asked for, one on each line.</param>
''' <returns>The answer.</returns>
Public Function Answer(ByVal question As String, ByVal conversation As String, ByRef lookups As String) As String
    Dim message As String, state As String, result As String, name As String, given As String, count As Long, problem As String
    StopRequested = False
    Connect
    If mSize > LONGEST_CHAT Then EndChat
    message = question
    On Error GoTo Wrong
    If mSession = "" Then
        mSession = Agents.CreateSession(AGENT_NAME)
        mSize = 0
        If conversation <> "" Then message = Retelling(conversation) & question
    End If
    mSize = mSize + Len(message)
    Agents.StartRun mSession, message
    Tell "Thinking"
    Do
        state = Agents.WaitForRun(mSession, 100)
        DoEvents
        If StopRequested Then
            Agents.CancelRun mSession
            Exit Do
        End If
        If state = "tool" Then
            name = Agents.GetToolName(mSession)
            given = Agents.GetToolArguments(mSession)
            count = count + 1
            If count > MOST_LOOKUPS + PATIENCE Then
                Agents.CancelRun mSession
                Exit Do
            ElseIf count > MOST_LOOKUPS Then
                result = "No more lookups are available for this question. Answer now with what you have."
            Else
                Tell ToolStatus(name)
                result = RunTool(name, given)
                lookups = lookups & IIf(lookups = "", "", vbLf) & ToolNote(name, given)
            End If
            mSize = mSize + Len(result)
            Agents.SubmitToolResult mSession, result
            Tell "Reading what it found"
        ElseIf state <> "running" Then
            Exit Do
        End If
    Loop
    If Not StopRequested And count <= MOST_LOOKUPS + PATIENCE Then
        Answer = Trim$(Agents.GetReply(mSession))           ' raises the error if the question failed
        mSize = mSize + Len(Answer)
        state = Agents.GetFinishReason(mSession)
    End If
    On Error GoTo 0
    If StopRequested Then Fail "Stopped."
    If count > MOST_LOOKUPS + PATIENCE Then Fail "The AI kept looking things up without answering. Please try a narrower question."
    If state = "content_filter" Then
        EndChat                                              ' the declined question would weigh on the next ones
        Fail "The AI declined to answer this question. Please try asking it another way."
    End If
    If Answer = "" Then Fail "No answer came back. Please try again."
    If state = "length" Then Answer = Answer & vbLf & vbLf & "(The answer was cut off here because it reached the length limit. You can ask Remez to go on.)"
    Exit Function
Wrong:
    problem = Err.Description
    On Error GoTo 0
    EndChat
    Fail Explained(problem)
End Function

''' <summary>
''' Ends the chat, so that the next question starts a new session. Closing a session also stops what is still
''' running in it.
''' </summary>
Public Sub EndChat()
    On Error Resume Next
    If mSession <> "" Then Agents.CloseSession mSession
    mSession = ""
    mSize = 0
End Sub

''' <summary>
''' Writes one side's words the way a chat is kept.
''' </summary>
''' <param name="who">PERSON or REMEZ.</param>
''' <param name="text">What they said.</param>
''' <returns>The words with a heading above them.</returns>
Public Function Turn(ByVal who As String, ByVal text As String) As String
    Turn = "=== " & who & " ===" & vbLf & text & vbLf & vbLf
End Function

''' <summary>
''' Introduces an earlier chat to a new session. A long one loses its beginning.
''' </summary>
''' <param name="conversation">The chat so far.</param>
''' <returns>The text to put before the next question.</returns>
Private Function Retelling(ByVal conversation As String) As String
    If Len(conversation) > LONGEST_RETELLING Then conversation = "(Earlier messages left out.)" & vbLf & Right$(conversation, LONGEST_RETELLING)
    Retelling = "This is our conversation so far, where PERSON is me and REMEZ is you:" & vbLf & vbLf & conversation & _
                "=== My next question ===" & vbLf
End Function

''' <summary>
''' Shows in the dialog what is happening.
''' </summary>
''' <param name="message">What is happening. An ellipsis is added.</param>
Private Sub Tell(ByVal message As String)
    If Not Watcher Is Nothing Then Watcher.ShowStatus message & ChrW(8230)
    DoEvents
End Sub

''' <summary>
''' Turns Meridian's error into something a person can act on.
''' </summary>
''' <param name="problem">The error's text.</param>
''' <returns>The message to show.</returns>
Private Function Explained(ByVal problem As String) As String
    If InStr(problem, "401") > 0 Or InStr(problem, "x-api-key") > 0 Then
        Explained = "The AI service didn't accept the API key. Check MERIDIAN_ANTHROPIC_API_KEY, then close every Excel window and open Remez again."
    ElseIf InStr(problem, "429") > 0 Or InStr(problem, "529") > 0 Then
        Explained = "The AI service is very busy, or your account's limit was reached. Please try again in a minute."
    Else
        Explained = "Meridian reported a problem: " & problem
    End If
End Function

''' <summary>
''' Creates Meridian's agent service once, and gives it Remez and its lookups. If that can't be done, stops with a
''' message that says what is missing.
''' </summary>
Public Sub Connect()
    Dim message As String, missing As String, tools As Variant, i As Long, names As String, code As Long
    If mReady Then Exit Sub
    On Error GoTo Wrong
    If Agents Is Nothing Then Set Agents = CreateObject("Meridian.AgentService")
    tools = Table("data_Tools", 3)
    For i = 1 To UBound(tools, 1)
        Agents.RegisterTool CStr(tools(i, 1)), CStr(tools(i, 2)), CStr(tools(i, 3))
        names = names & IIf(i > 1, ",", "") & tools(i, 1)
    Next i
    Agents.RegisterAgent AGENT_NAME, CStr(Sheet("data_Prompt").Range("A1").Value), names
    mSession = Agents.CreateSession(AGENT_NAME)     ' Meridian reads its settings here
    EndChat
    mReady = True
    Exit Sub
Wrong:
    message = Err.Description
    code = Err.Number
    On Error GoTo 0
    mSession = ""
    If code = 438 Then
        Set Agents = Nothing
        Fail "The Meridian on this computer is older than 1.1.0, which Remez needs. Close Excel and run the setup script in the README again."
    End If
    missing = MissingSettings()
    If missing <> "" Then
        Fail "Meridian could not start, and Excel can't see " & missing & ". Set it as the README shows, then close every Excel window " & _
             "and open Remez again. The other tabs work without it."
    End If
    Fail "Meridian isn't ready on this computer: " & message & " Follow the setup steps in the README. The other tabs work without it."
End Sub

''' <summary>
''' Finds an environment variable that Meridian needs and Excel can't see. Names only: the key itself is never shown
''' or stored.
''' </summary>
''' <returns>The variable's name, or nothing if none is missing.</returns>
Private Function MissingSettings() As String
    Dim provider As String
    provider = Environ$("MERIDIAN_DEFAULT_PROVIDER")
    If provider = "" Then
        MissingSettings = "MERIDIAN_DEFAULT_PROVIDER"
    ElseIf LCase$(provider) = "anthropic" And Environ$("MERIDIAN_ANTHROPIC_API_KEY") = "" Then
        MissingSettings = "MERIDIAN_ANTHROPIC_API_KEY"
    End If
End Function

''' <summary>
''' The AI model that Meridian was set up with.
''' </summary>
''' <returns>The model's name.</returns>
Public Function ModelName() As String
    ModelName = Environ$("MERIDIAN_ANTHROPIC_CHAT_MODEL")
    If ModelName = "" Then ModelName = "Meridian's default model"
End Function
