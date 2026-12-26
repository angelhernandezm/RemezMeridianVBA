Option Explicit

Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
    If Target.Row < 5 Then Exit Sub
    If CStr(Me.Cells(Target.Row, 2).Value) = "" Then Exit Sub
    Cancel = True
    ReopenFromHistory Target.Row
End Sub
