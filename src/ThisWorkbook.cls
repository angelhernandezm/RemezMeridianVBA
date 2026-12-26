Option Explicit

Private Sub Workbook_Open()
    Application.OnTime Now, "'" & Me.Name & "'!OpenRemez"
End Sub
