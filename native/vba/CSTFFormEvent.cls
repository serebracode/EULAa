Option Explicit
Public WithEvents Choice As MSForms.CheckBox
Public WithEvents Editor As MSForms.TextBox
Public WithEvents Button As MSForms.CommandButton
Public Host As Object
Public Key As String

Private Sub Choice_Click()
    Host.TypeChanged Key, CBool(Choice.Value)
End Sub

Private Sub Editor_AfterUpdate()
    Host.FieldChanged Key, CStr(Editor.Value)
End Sub

Private Sub Button_Click()
    Host.Action Key
End Sub

Public Sub Disconnect()
    Set Choice = Nothing
    Set Editor = Nothing
    Set Button = Nothing
    Set Host = Nothing
End Sub
