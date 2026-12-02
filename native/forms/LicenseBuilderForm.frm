Option Explicit

Public RequestedAction As String
Public RequestedType As String

Private mBody As MSForms.Frame
Private mStatus As MSForms.Label
Private mBuild As MSForms.CommandButton
Private mTypeList As MSForms.ListBox
Private mButtons As Collection
Private mChoices As Collection
Private mInputs As Collection
Private mBusy As Boolean
Private mDrawing As Boolean
Private mView As String
Private mPages As Collection
Private mPage As Long
Private mPagePicker As MSForms.ComboBox
Private mBack As MSForms.CommandButton
Private mNext As MSForms.CommandButton
Private mPageLabel As MSForms.Label
Private mBodyWidth As Single
Private mBodyHeight As Single
Private mIndex As Long

Private Function Add(ByVal parent As Object, ByVal kind As String, ByVal key As String) As Object
    mIndex = mIndex + 1
    Set Add = parent.Controls.Add("Forms." & kind & ".1", "stf" & CStr(mIndex), True)
    Add.Tag = key
    On Error Resume Next
    Add.Font.Name = Me.Font.Name
    Add.Font.Size = 14
    Add.ForeColor = RGB(30, 37, 48)
    Add.BackColor = vbWhite
    On Error GoTo 0
End Function

Private Function MakeLabel(ByVal parent As Object, ByVal text As String, ByVal x As Single, ByVal y As Single, ByVal width As Single, Optional ByVal size As Single = 13, Optional ByVal bold As Boolean = False) As MSForms.Label
    Dim control As MSForms.Label
    Set control = Add(parent, "Label", "")
    control.Caption = text
    control.Left = x: control.Top = y: control.Width = width: control.Height = 26
    control.Font.Size = size: control.Font.Bold = bold
    control.BackStyle = 0
    Set MakeLabel = control
End Function

Private Function MakeButton(ByVal parent As Object, ByVal text As String, ByVal key As String, ByVal x As Single, ByVal y As Single, ByVal width As Single, Optional ByVal primary As Boolean = False) As MSForms.CommandButton
    Dim control As MSForms.CommandButton, handler As CSTFFormEvent
    Set control = Add(parent, "CommandButton", key)
    control.Caption = text
    control.Left = x: control.Top = y: control.Width = width: control.Height = 34
    control.TakeFocusOnClick = True
    Select Case key
        Case "editor": control.TabIndex = 0
        Case "library": control.TabIndex = 1
        Case "sync": control.TabIndex = 2
        Case "previous": control.TabIndex = 5
        Case "next": control.TabIndex = 6
        Case "close": control.TabIndex = 7
        Case "new": control.TabIndex = 8
        Case "build": control.TabIndex = 9
    End Select
    If key = "close" Then control.Cancel = True
    If primary Then
#If Mac Then
        control.BackColor = RGB(240, 245, 255)
        control.ForeColor = RGB(24, 64, 128)
#Else
        control.BackColor = RGB(35, 91, 190)
        control.ForeColor = vbWhite
#End If
        control.Font.Bold = True
    End If
    Set handler = New CSTFFormEvent
    Set handler.Button = control: Set handler.Host = Me: handler.Key = key
    mButtons.Add handler
    Set MakeButton = control
End Function

Private Sub UserForm_Initialize()
    Dim usable As Single, bottom As Single, handler As CSTFFormEvent
    Me.Caption = "License Builder"
    Me.Width = 520: Me.Height = 600
    ' Word exposes usable screen dimensions in points, as does MSForms.
    On Error Resume Next
    usable = Application.UsableHeight
    If usable > 0 And usable - 32 < Me.Height Then Me.Height = usable - 32
    usable = Application.UsableWidth
    If usable > 0 And usable - 32 < Me.Width Then Me.Width = usable - 32
    On Error GoTo 0
    If Me.Width < 500 Or Me.Height < 500 Then STF_Fail "Для формы недостаточно места на экране. Уменьшите системный масштаб или используйте экран с большей рабочей областью."
    Me.StartUpPosition = 1
    Me.BackColor = vbWhite
#If Mac Then
    Me.Font.Name = "Helvetica Neue"
#Else
    Me.Font.Name = "Segoe UI"
#End If
    Me.Font.Size = 14
    Set mButtons = New Collection
    Set mChoices = New Collection
    Set mInputs = New Collection
    mBodyWidth = Me.InsideWidth - 40
    MakeLabel Me, "Подготовка лицензии", 20, 12, mBodyWidth, 20, True
    MakeButton Me, "Лицензия", "editor", 20, 48, 132
    MakeButton Me, "База типов", "library", 160, 48, 132
    MakeButton Me, "Синхронизация", "sync", 300, 48, mBodyWidth - 280
    Set mPagePicker = Add(Me, "ComboBox", "page")
    mPagePicker.Left = 20: mPagePicker.Top = 94
    mPagePicker.Width = mBodyWidth: mPagePicker.Height = 32
    mPagePicker.TabIndex = 3
    mPagePicker.Style = 2: mPagePicker.ListRows = 10
    Set handler = New CSTFFormEvent
    Set handler.Selector = mPagePicker: Set handler.Host = Me: handler.Key = "page"
    mButtons.Add handler
    bottom = Me.InsideHeight - 48
    Set mBody = Add(Me, "Frame", "body")
    mBody.Left = 20: mBody.Top = 140: mBody.Width = mBodyWidth
    mBodyHeight = bottom - 140 - 100
    mBody.Height = mBodyHeight: mBody.TabIndex = 4
    mBody.Caption = "": mBody.BorderStyle = 0: mBody.SpecialEffect = 0
    mBody.ScrollBars = 0: mBody.KeepScrollBarsVisible = 0
    Set mBack = MakeButton(Me, "Назад", "previous", 20, bottom - 88, 104)
    Set mNext = MakeButton(Me, "Далее", "next", Me.InsideWidth - 124, bottom - 88, 104)
    Set mPageLabel = MakeLabel(Me, "", 132, bottom - 83, mBodyWidth - 224)
    mPageLabel.TextAlign = 2
    Set mStatus = MakeLabel(Me, "Изменения сохраняются на этом устройстве", 20, bottom - 44, mBodyWidth, 12)
    mStatus.Height = 34
    MakeButton Me, "Закрыть", "close", 20, bottom, 100
    MakeButton Me, "Новая", "new", 128, bottom, 100
    Set mBuild = MakeButton(Me, "Собрать", "build", Me.InsideWidth - 180, bottom, 160, True)
    mBuild.Default = False
    mPage = 1: mView = "editor"
End Sub

Private Sub Disconnect(ByVal handlers As Collection)
    Dim item As CSTFFormEvent
    If handlers Is Nothing Then Exit Sub
    For Each item In handlers: item.Disconnect: Next item
End Sub

Private Sub ClearBody()
    Dim i As Long, item As CSTFFormEvent
    Disconnect mChoices: Set mChoices = New Collection
    Disconnect mInputs: Set mInputs = New Collection
    ' Keep header/footer event sinks; release the body-only ones before deleting controls.
    For i = mButtons.Count To 1 Step -1
        Set item = mButtons(i)
        If Left$(item.Key, 5) = "body:" Then item.Disconnect: mButtons.Remove i
    Next i
    Set mTypeList = Nothing
    For i = mBody.Controls.Count - 1 To 0 Step -1
        mBody.Controls.Remove mBody.Controls(i).Name
    Next i
    mBody.ScrollTop = 0
End Sub

Private Function FieldGroup(ByVal key As String) As Long
    If Left$(key, 9) = "LICENSEE_" Or key = "LICENSEE" Then
        FieldGroup = 1
    ElseIf Left$(key, 9) = "LICENSOR_" Or key = "LICENSOR" Then
        FieldGroup = 2
    ElseIf key = "NUMBER" Or key = "DATE" Or key = "CURRENCY" Or key = "AMOUNT" Or Left$(key, 8) = "INVOICE_" Or key = "ACT_DATE" Or Left$(key, 5) = "FONT_" Then
        FieldGroup = 0
    Else
        FieldGroup = 3
    End If
End Function

Private Function FieldLabel(ByVal card As Document, ByVal row As Long) As String
    Dim key As String, title As String
    key = STF_Cell(card.Tables(1).Cell(row, 3))
    title = STF_Cell(card.Tables(1).Cell(row, 1))
    Select Case key
        Case "LICENSEE_BASIS": title = "Основание полномочий (прежний шаблон)"
        Case "LICENSEE_AUTHORITY": title = "Полная фраза об основании полномочий"
        Case "LICENSEE_REPRESENTATIVE": title = "Представитель в преамбуле (в лице кого)"
        Case "LICENSEE_SIGNATORY": title = "ФИО под подписью (без склонения)"
    End Select
    If title = key Or Len(title) = 0 Then title = Replace(key, "_", " ")
    FieldLabel = title
End Function

Private Function IsMultiline(ByVal key As String) As Boolean
    IsMultiline = (InStr(key, "REQUISITES") > 0 Or key = "FONT_FEATURES" Or key = "LICENSEE_AUTHORITY")
End Function

Private Function FieldHeight(ByVal key As String) As Single
    FieldHeight = 78
    If IsMultiline(key) Then FieldHeight = 134
End Function

Private Sub BuildPages()
    Dim card As Document, page As Collection, row As Long, id As String, key As String
    Dim group As Long, used As Single, capacity As Single, count As Long, titles As Variant
    Set card = STF_EditorCard()
    Set mPages = New Collection
    Set page = New Collection: page.Add "Права использования"
    capacity = mBodyHeight - 8
    For row = 2 To card.Tables(2).Rows.Count
        id = STF_Cell(card.Tables(2).Cell(row, 1))
        If STF_Get(card, "type.active." & id, "no") <> "no" Then
            If used + 62 > capacity And page.Count > 1 Then
                mPages.Add page: Set page = New Collection: page.Add "Права использования": used = 0
            End If
            page.Add "type:" & CStr(row): used = used + 62
        End If
    Next row
    mPages.Add page
    titles = Array("Данные документа", "Лицензиат", "Лицензиар", "Дополнительные данные")
    For group = 0 To 3
        Set page = New Collection: page.Add CStr(titles(group)): used = 0
        For row = 2 To card.Tables(1).Rows.Count
            key = STF_Cell(card.Tables(1).Cell(row, 3))
            If STF_FormNeeded(key) Then
                If FieldGroup(key) = group Then
                    If used + FieldHeight(key) > capacity And page.Count > 1 Then
                        mPages.Add page: Set page = New Collection: page.Add CStr(titles(group)): used = 0
                    End If
                    page.Add "field:" & CStr(row): used = used + FieldHeight(key)
                End If
            End If
        Next row
        If page.Count > 1 Then mPages.Add page
    Next group
    If mPage < 1 Then mPage = 1
    If mPage > mPages.Count Then mPage = mPages.Count
    mPagePicker.Clear
    For row = 1 To mPages.Count
        Set page = mPages(row)
        mPagePicker.AddItem CStr(row) & ". " & CStr(page(1))
    Next row
    mPagePicker.ListIndex = mPage - 1
    mBack.Enabled = (mPage > 1): mNext.Enabled = (mPage < mPages.Count)
    mPageLabel.Caption = CStr(mPage) & " из " & CStr(mPages.Count)
End Sub

Public Sub RefreshEditor()
    mDrawing = True
    BuildPages
    DrawPage
    mDrawing = False
End Sub

Private Sub DrawPage()
    Dim card As Document, page As Collection, item As Long, row As Long, y As Single, id As String
    Dim control As MSForms.CheckBox, handler As CSTFFormEvent, title As String
    ClearBody
    mView = "editor": mBuild.Enabled = True
    mPagePicker.Visible = True: mBack.Visible = True: mNext.Visible = True: mPageLabel.Visible = True
    mBack.Enabled = (mPage > 1): mNext.Enabled = (mPage < mPages.Count)
    mPageLabel.Caption = CStr(mPage) & " из " & CStr(mPages.Count)
    mPagePicker.ListIndex = mPage - 1
    Set card = STF_EditorCard(): Set page = mPages(mPage)
    y = 0
    For item = 2 To page.Count
        row = CLng(Mid$(CStr(page(item)), InStr(CStr(page(item)), ":") + 1))
        If Left$(CStr(page(item)), 5) = "type:" Then
            id = STF_Cell(card.Tables(2).Cell(row, 1))
            Set control = Add(mBody, "CheckBox", id)
            title = STF_Cell(card.Tables(2).Cell(row, 2))
            control.Caption = STF_Cell(card.Tables(2).Cell(row, 2))
            If Len(title) > 160 Then control.Caption = Left$(title, 157) & "..."
            control.ControlTipText = title
            control.Left = 0: control.Top = y: control.Width = mBodyWidth - 16: control.Height = 54
            control.WordWrap = True: control.SpecialEffect = 0
            control.Value = (UCase$(STF_Cell(card.Tables(2).Cell(row, 3))) = "ДА")
            Set handler = New CSTFFormEvent
            Set handler.Choice = control: Set handler.Host = Me: handler.Key = id
            mChoices.Add handler: y = y + 62
        Else
            DrawField card, row, y
        End If
    Next item
    If page.Count = 1 Then
        MakeLabel mBody, "В базе пока нет активных типов прав.", 0, 0, mBodyWidth - 12
        MakeLabel mBody, "Добавьте DOCX в разделе «База типов».", 0, 36, mBodyWidth - 12
    End If
End Sub

Private Sub DrawField(ByVal card As Document, ByVal row As Long, ByRef y As Single)
    Dim key As String, title As String, value As String, handler As CSTFFormEvent
    Dim control As MSForms.TextBox, selector As MSForms.ComboBox
    key = STF_Cell(card.Tables(1).Cell(row, 3)): title = FieldLabel(card, row)
    MakeLabel mBody, title, 0, y, mBodyWidth - 16
    value = STF_Cell(card.Tables(1).Cell(row, 2))
    Set handler = New CSTFFormEvent: Set handler.Host = Me: handler.Key = key
    If key = "CURRENCY" Then
        Set selector = Add(mBody, "ComboBox", key)
        selector.Left = 0: selector.Top = y + 28: selector.Width = 160: selector.Height = 34
        selector.Style = 2: selector.AddItem "BYN": selector.AddItem "RUB"
        If value <> "BYN" And value <> "RUB" And Len(value) > 0 Then selector.AddItem value
        selector.Value = value: selector.ControlTipText = title
        Set handler.Selector = selector
    Else
        Set control = Add(mBody, "TextBox", key)
        control.Left = 0: control.Top = y + 28: control.Width = mBodyWidth - 16: control.Height = 34
        control.BorderStyle = 1: control.BorderColor = RGB(160, 168, 180): control.SpecialEffect = 0
        control.ControlTipText = title: control.MultiLine = IsMultiline(key)
        If control.MultiLine Then
            control.Height = 90: control.ScrollBars = 2: control.EnterKeyBehavior = True
        End If
        control.Value = Replace(value, vbCr, vbCrLf)
        Set handler.Editor = control
    End If
    mInputs.Add handler
    y = y + FieldHeight(key)
End Sub

Public Sub SelectorChanged(ByVal key As String, ByVal index As Long, ByVal value As String)
    Dim previous As Long, message As String
    If mDrawing Or mBusy Then Exit Sub
    If key <> "page" Then
        FieldChanged key, value
        Exit Sub
    End If
    If index < 0 Then Exit Sub
    previous = mPage
    On Error GoTo Failed
    FlushFields
    mDrawing = True: mPage = index + 1: DrawPage: mDrawing = False
    Exit Sub
Failed:
    message = Err.Description
    mDrawing = True: mPage = previous: mPagePicker.ListIndex = previous - 1: mDrawing = False
    Status message, True
End Sub

Public Sub FieldChanged(ByVal key As String, ByVal value As String)
    If mDrawing Or mBusy Then Exit Sub
    On Error GoTo Failed
    STF_EditorPut key, Replace(Replace(value, vbCrLf, vbCr), vbLf, vbCr)
    Status "Сохранено на этом устройстве", False
    Exit Sub
Failed:
    Status Err.Description, True
End Sub

Private Sub FlushFields()
    Dim handler As CSTFFormEvent, card As Document, i As Long, old As String, value As String
    Set card = STF_EditorCard()
    For Each handler In mInputs
        If handler.Editor Is Nothing Then
            value = CStr(handler.Selector.Value)
        Else
            value = Replace(Replace(CStr(handler.Editor.Value), vbCrLf, vbCr), vbLf, vbCr)
        End If
        For i = 2 To card.Tables(1).Rows.Count
            If STF_Cell(card.Tables(1).Cell(i, 3)) = handler.Key Then
                old = STF_Cell(card.Tables(1).Cell(i, 2))
                If old <> value Then STF_EditorPut handler.Key, value
                Exit For
            End If
        Next i
    Next handler
End Sub

Public Sub TypeChanged(ByVal id As String, ByVal selected As Boolean)
    Dim handler As CSTFFormEvent, card As Document, row As Long, message As String
    If mDrawing Or mBusy Then Exit Sub
    On Error GoTo Failed
    FlushFields
    STF_FormSetType id, selected
    mDrawing = True
    BuildPages
    mDrawing = False
    Status "Выбор сохранён", False
    Exit Sub
Failed:
    message = Err.Description
    mDrawing = True
    Set card = STF_EditorCard()
    For Each handler In mChoices
        For row = 2 To card.Tables(2).Rows.Count
            If STF_Cell(card.Tables(2).Cell(row, 1)) = handler.Key Then handler.Choice.Value = (UCase$(STF_Cell(card.Tables(2).Cell(row, 3))) = "ДА")
        Next row
    Next handler
    mDrawing = False
    Status message, True
End Sub

Private Sub Status(ByVal message As String, ByVal isError As Boolean)
    If isError Then message = "Ошибка: " & message
    mStatus.Caption = message
    mStatus.ControlTipText = message
    If isError Then mStatus.ForeColor = RGB(175, 42, 42) Else mStatus.ForeColor = RGB(88, 98, 112)
    Me.Repaint
End Sub

Private Sub HideNavigation()
    mPagePicker.Visible = False: mBack.Visible = False: mNext.Visible = False: mPageLabel.Visible = False
End Sub

Private Sub DrawLibrary()
    Dim card As Document, i As Long, id As String, title As String
    mDrawing = True: ClearBody: mView = "library": mBuild.Enabled = False
    HideNavigation
    MakeLabel mBody, "Ваша база типов", 0, 8, 390, 13, True
    MakeLabel mBody, "Тексты редактируются в Word", 0, 34, 390
    Set mTypeList = Add(mBody, "ListBox", "typeList")
    mTypeList.Left = 0: mTypeList.Top = 66: mTypeList.Width = mBodyWidth - 16: mTypeList.Height = mBodyHeight - 158
    mTypeList.ColumnCount = 2: mTypeList.ColumnWidths = "380;0"
    Set card = STF_EditorCard()
    For i = 2 To card.Tables(2).Rows.Count
        id = STF_Cell(card.Tables(2).Cell(i, 1))
        title = STF_Cell(card.Tables(2).Cell(i, 2))
        If STF_Get(card, "type.active." & id, "no") = "no" Then title = title & " (архив)"
        mTypeList.AddItem title
        mTypeList.List(mTypeList.ListCount - 1, 1) = id
    Next i
    MakeButton mBody, "Создать", "body:create", 0, mBodyHeight - 80, 120
    MakeButton mBody, "Добавить DOCX", "body:import", 128, mBodyHeight - 80, 164
    MakeButton mBody, "Открыть", "body:edit", 300, mBodyHeight - 80, 144
    MakeButton mBody, "В архив", "body:archive", 0, mBodyHeight - 40, 120
    MakeButton mBody, "Вернуть", "body:restore", 128, mBodyHeight - 40, 164

    mDrawing = False
    Status "Архивирование сохраняет тип и прежние договоры", False
End Sub

Private Sub DrawSync()
    Dim caption As Variant, context As Object, y As Single
    mDrawing = True: ClearBody: mView = "sync": mBuild.Enabled = False
    HideNavigation
    MakeLabel mBody, "Хранение и синхронизация", 0, 8, 390, 13, True
    STFSync.STF_SyncStateLabel Nothing, caption
    MakeLabel mBody, "GitHub: " & CStr(caption), 0, 38, mBodyWidth - 16
    y = 76
    If y + 118 > mBodyHeight Then y = mBodyHeight - 118
    MakeButton mBody, "Синхронизировать", "body:syncNow", 0, y, 244, True
    MakeButton mBody, "Подключение", "body:syncSettings", 0, y + 42, 220
    MakeButton mBody, "Токен в Keychain", "body:token", 232, y + 42, 220
    MakeButton mBody, "Подробности статуса", "body:syncStatus", 0, y + 84, 220
    MakeButton mBody, "Резервная копия ZIP", "body:backup", 232, y + 84, 220

    mDrawing = False
End Sub

Private Function SelectedType() As String
    If mTypeList Is Nothing Then STF_Fail "Выберите тип в списке."
    If mTypeList.ListIndex < 0 Then STF_Fail "Выберите тип в списке."
    SelectedType = CStr(mTypeList.List(mTypeList.ListIndex, 1))
End Function

Public Sub Action(ByVal key As String)
    Dim id As String
    If mBusy Or mDrawing Then Exit Sub
    On Error GoTo Failed
    FlushFields
    Select Case key
        Case "previous", "next"
            mDrawing = True
            If key = "previous" Then mPage = mPage - 1 Else mPage = mPage + 1
            If mPage < 1 Then mPage = 1
            If mPage > mPages.Count Then mPage = mPages.Count
            DrawPage: mDrawing = False
        Case "editor": STF_RefreshTypes: STF_CollectFields: RefreshEditor
        Case "library": STF_RefreshTypes: DrawLibrary
        Case "sync": DrawSync
        Case "close": RequestedAction = "close": Me.Hide
        Case "new"
            STF_FormNewCard
            mPage = 1
            RefreshEditor
            Status "Новая лицензия. Предыдущие данные сохранены", False
        Case "build": RequestedAction = "build": Me.Hide
        Case "body:create": RequestedAction = "create": Me.Hide
        Case "body:import": RequestedAction = "import": Me.Hide
        Case "body:edit"
            RequestedType = SelectedType()
            RequestedAction = "edit"
            Me.Hide
        Case "body:archive", "body:restore"
            id = SelectedType()
            STF_FormSetActive id, (key = "body:restore")
            DrawLibrary
        Case "body:syncNow"
            mBusy = True: mBuild.Enabled = False
            Status "Синхронизация…", False
            STF_SyncNow True
            mBusy = False: mBuild.Enabled = True
            DrawSync
            Status "Состояние обмена обновлено", False
        Case "body:syncSettings": STF_SyncSettings: DrawSync
        Case "body:token": STF_Token
        Case "body:syncStatus": STF_ShowSyncState
        Case "body:backup": STF_Backup
    End Select
    Exit Sub
Failed:
    mBusy = False: mDrawing = False
    If Not mBuild Is Nothing Then mBuild.Enabled = True
    Status Err.Description, True
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    On Error GoTo Failed
    FlushFields
    If CloseMode = 0 Then
        Cancel = 1
        RequestedAction = "close"
        Me.Hide
        Exit Sub
    End If
    Disconnect mInputs: Disconnect mChoices: Disconnect mButtons
    Exit Sub
Failed:
    Cancel = 1
    Status "Данные не сохранены: " & Err.Description, True
End Sub

Private Sub UserForm_Terminate()
    Disconnect mInputs: Disconnect mChoices: Disconnect mButtons
End Sub

Public Sub ReportError(ByVal message As String)
    Status message, True
End Sub

' Called by the Word self-test: validates actual MSForms geometry, not a mock.
Public Sub VerifyPages()
    Dim page As Long, previous As Long, control As Object
    previous = mPage
    mDrawing = True
    For page = 1 To mPages.Count
        mPage = page: DrawPage
        For Each control In mBody.Controls
            If control.Left < 0 Or control.Top < 0 Then STF_Fail "Элемент формы вышел за начало страницы."
            If control.Left + control.Width > mBody.Width Or control.Top + control.Height > mBody.Height Then STF_Fail "Элемент формы не поместился на странице."
        Next control
    Next page
    If mBuild.Top + mBuild.Height > Me.InsideHeight Then STF_Fail "Кнопка сборки не помещается в окне."
    mPage = previous: DrawPage
    mDrawing = False
End Sub
