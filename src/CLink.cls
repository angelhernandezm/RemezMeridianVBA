Option Explicit
' Makes a label clickable. The dialog is told which action the label stands for.

Private WithEvents mLabel As MSForms.Label
Private mAction As String
Private mValue As String

Public Sub Attach(ByVal label As Object, ByVal action As String, ByVal value As String)
    Set mLabel = label
    mAction = action
    mValue = value
End Sub

Private Sub mLabel_Click()
    frmRemez.Act mAction, mValue
End Sub
