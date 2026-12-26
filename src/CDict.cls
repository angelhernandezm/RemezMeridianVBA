Option Explicit
' A small word list with a number beside each word. Lookups are fast and need nothing installed.

Private mKeys() As String
Private mValues() As Double
Private mNext() As Long
Private mHeads() As Long
Private mCount As Long

Private Sub Class_Initialize()
    ReDim mKeys(1 To 1024)
    ReDim mValues(1 To 1024)
    ReDim mNext(1 To 1024)
    ReDim mHeads(0 To 16383)
End Sub

Public Property Get Count() As Long
    Count = mCount
End Property

Public Function Find(ByVal key As String) As Long
    ' The word's position, or 0.
    Dim i As Long
    i = mHeads(Slot(key))
    Do While i > 0
        If mKeys(i) = key Then
            Find = i
            Exit Function
        End If
        i = mNext(i)
    Loop
End Function

Public Function Add(ByVal key As String, ByVal amount As Double) As Long
    ' Add an amount to a word, listing the word if it is new.
    Dim i As Long, s As Long
    i = Find(key)
    If i = 0 Then
        mCount = mCount + 1
        i = mCount
        If i > UBound(mKeys) Then
            ReDim Preserve mKeys(1 To i * 2)
            ReDim Preserve mValues(1 To i * 2)
            ReDim Preserve mNext(1 To i * 2)
        End If
        s = Slot(key)
        mKeys(i) = key
        mValues(i) = 0
        mNext(i) = mHeads(s)
        mHeads(s) = i
    End If
    mValues(i) = mValues(i) + amount
    Add = i
End Function

Public Function KeyAt(ByVal i As Long) As String
    KeyAt = mKeys(i)
End Function

Public Function ValueAt(ByVal i As Long) As Double
    ValueAt = mValues(i)
End Function

Public Sub SetValue(ByVal i As Long, ByVal amount As Double)
    mValues(i) = amount
End Sub

Private Function Slot(ByVal key As String) As Long
    Dim i As Long, h As Long
    For i = 1 To Len(key)
        h = ((h And &H3FFFFF) * 31 + (AscW(Mid$(key, i, 1)) And &HFFFF&)) And &HFFFFFF
    Next i
    Slot = h Mod 16384
End Function
