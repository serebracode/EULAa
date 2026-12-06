Option Explicit
Private mList As MSForms.ListBox
Private mName As MSForms.TextBox
Private mStatus As MSForms.Label
Private mHandlers As Collection
Private mDocument As String

Private Sub UserForm_Initialize()
    Dim b As MSForms.CommandButton, handler As CSTFFormEvent, names As Variant, actions As Variant, i As Long
    Me.Caption = "Метки шаблона": Me.Width = 500: Me.Height = 360: Me.Font.Name = "Segoe UI": Me.Font.Size = 11
    Set mHandlers = New Collection
    Set mList = Me.Controls.Add("Forms.ListBox.1", "marks", True)
    mList.Left = 16: mList.Top = 16: mList.Width = 460: mList.Height = 150: mList.ColumnCount = 3: mList.ColumnWidths = "0;160;280"
    Set handler = New CSTFFormEvent: Set handler.List = mList: Set handler.Host = Me: mHandlers.Add handler
    Set mName = Me.Controls.Add("Forms.TextBox.1", "title", True)
    mName.Left = 16: mName.Top = 178: mName.Width = 460: mName.Height = 24
    names = Array("Добавить поле", "Связать", "Переименовать", "Показать", "Убрать метку", "Блок прав", "Место вставки", "Обновить")
    actions = Array("field", "link", "rename", "goto", "remove", "block", "zone", "refresh")
    For i = 0 To 7
        Set b = Me.Controls.Add("Forms.CommandButton.1", "action" & CStr(i), True)
        b.Caption = names(i): b.Left = 16 + (i Mod 4) * 116: b.Top = 214 + (i \ 4) * 32: b.Width = 110: b.Height = 26
        Set handler = New CSTFFormEvent: Set handler.Host = Me: Set handler.Button = b: handler.Key = actions(i): mHandlers.Add handler
    Next i
    Set mStatus = Me.Controls.Add("Forms.Label.1", "status", True)
    mStatus.Left = 16: mStatus.Top = 284: mStatus.Width = 460: mStatus.Height = 40
End Sub

Public Sub MarkSelected()
    If mList.ListIndex >= 0 Then mName.Text = mList.List(mList.ListIndex, 1)
End Sub

Public Sub RefreshList()
    Dim id As Variant, target As Range, preview As String
    mList.Clear
    mDocument = ActiveDocument.FullName
    Dim line As Variant, row As Variant
    For Each line In Split(STF_TagSnapshot(), vbLf)
        row = Split(CStr(line), vbTab)
        If UBound(row) = 5 Then
            If row(0) = "R" Then
                mList.AddItem CStr(row(1))
                mList.List(mList.ListCount - 1, 1) = STF_UnhexText(CStr(row(4)))
                mList.List(mList.ListCount - 1, 2) = STF_UnhexText(CStr(row(5)))
            End If
        End If
    Next line
    mStatus.Caption = "Выделите текст в Word. Введите название или выберите существующее поле."
End Sub

Public Sub Action(ByVal key As String)
    Dim id As String
    On Error GoTo Failed
    If key <> "refresh" And ActiveDocument.FullName <> mDocument Then STF_Fail "Другой документ. Нажмите «Обновить»."
    If mList.ListIndex >= 0 Then id = mList.List(mList.ListIndex, 0)
    If Left$(id, 2) = "C_" And (key = "rename" Or key = "goto" Or key = "remove") Then STF_Fail "Откройте исходный документ для изменения этого поля."
    STF_TagAction key, id, mName.Text
    RefreshList
    Exit Sub
Failed:
    mStatus.Caption = Err.Description
End Sub

Private Sub UserForm_Terminate()
    Dim handler As CSTFFormEvent
    For Each handler In mHandlers
        handler.Disconnect
    Next handler
End Sub
