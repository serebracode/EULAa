Option Explicit
Public WithEvents Choice As MSForms.CheckBox
Public WithEvents Editor As MSForms.TextBox
Public WithEvents Selector As MSForms.ComboBox
Public WithEvents List As MSForms.ListBox
Public WithEvents Button As MSForms.CommandButton
Public Host As Object
Public Key As String

Private Sub Choice_Click()
    Host.TypeChanged Key, CBool(Choice.Value)
End Sub

Private Sub Editor_AfterUpdate()
    Host.FieldChanged Key, CStr(Editor.Value)
End Sub

Private Sub Selector_Change()
    Dim value As String
    If Not IsNull(Selector.Value) Then value = CStr(Selector.Value)
    Host.SelectorChanged Key, Selector.ListIndex, value
End Sub

Private Sub Button_Click()
    Host.Action Key
End Sub

Private Sub List_Click()
    Host.MarkSelected
End Sub

Public Sub Disconnect()
    Set List = Nothing
    Set Choice = Nothing
    Set Editor = Nothing
    Set Selector = Nothing
    Set Button = Nothing
    Set Host = Nothing
End Sub
