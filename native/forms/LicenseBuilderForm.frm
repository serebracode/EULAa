Option Explicit

Public RequestedAction As String
Public RequestedType As String

Private mBody As MSForms.Frame
Private mFields As MSForms.Frame
Private mStatus As MSForms.Label
Private mBuild As MSForms.CommandButton
Private mTypeList As MSForms.ListBox
Private mButtons As Collection
Private mChoices As Collection
Private mInputs As Collection
Private mBusy As Boolean
Private mDrawing As Boolean
Private mView As String
Private mFieldsTop As Single
Private mIndex As Long

Private Function Add(ByVal parent As Object, ByVal kind As String, ByVal key As String) As Object
    mIndex = mIndex + 1
    Set Add = parent.Controls.Add("Forms." & kind & ".1", "stf" & CStr(mIndex), True)
    Add.Tag = key
    On Error Resume Next
    Add.Font.Name = Me.Font.Name
    Add.Font.Size = 11
    Add.ForeColor = RGB(30, 37, 48)
    Add.BackColor = vbWhite
    On Error GoTo 0
End Function

Private Function MakeLabel(ByVal parent As Object, ByVal text As String, ByVal x As Single, ByVal y As Single, ByVal width As Single, Optional ByVal size As Single = 11, Optional ByVal bold As Boolean = False) As MSForms.Label
    Dim control As MSForms.Label
    Set control = Add(parent, "Label", "")
    control.Caption = text
    control.Left = x: control.Top = y: control.Width = width: control.Height = 22
    control.Font.Size = size: control.Font.Bold = bold
    control.BackStyle = 0
    Set MakeLabel = control
End Function

Private Function MakeButton(ByVal parent As Object, ByVal text As String, ByVal key As String, ByVal x As Single, ByVal y As Single, ByVal width As Single, Optional ByVal primary As Boolean = False) As MSForms.CommandButton
    Dim control As MSForms.CommandButton, handler As CSTFFormEvent
    Set control = Add(parent, "CommandButton", key)
    control.Caption = text
    control.Left = x: control.Top = y: control.Width = width: control.Height = 30
    control.TakeFocusOnClick = True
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
    Me.Caption = "License Builder"
    Me.Width = 480: Me.Height = 660
    Me.StartUpPosition = 1
    Me.BackColor = vbWhite
#If Mac Then
    Me.Font.Name = "Helvetica Neue"
#Else
    Me.Font.Name = "Segoe UI"
#End If
    Me.Font.Size = 11
    Set mButtons = New Collection
    Set mChoices = New Collection
    Set mInputs = New Collection
    MakeLabel Me, "License Builder", 24, 18, 320, 20, True
    MakeLabel Me, "Выберите права и заполните данные", 24, 47, 400
    MakeButton Me, "Лицензия", "editor", 24, 76, 120
    MakeButton Me, "База типов", "library", 152, 76, 120
    MakeButton Me, "Синхронизация", "sync", 280, 76, 152
    Set mBody = Add(Me, "Frame", "body")
    mBody.Left = 24: mBody.Top = 118: mBody.Width = 420: mBody.Height = 414
    mBody.Caption = "": mBody.BorderStyle = 0: mBody.SpecialEffect = 0
    mBody.ScrollBars = 2: mBody.KeepScrollBarsVisible = 2
    Set mStatus = MakeLabel(Me, "Изменения сохраняются на этом устройстве", 24, 542, 420)
    mStatus.Height = 32: mStatus.Font.Size = 10
    MakeButton Me, "Закрыть", "close", 24, 584, 92
    MakeButton Me, "Новая", "new", 124, 584, 92
    Set mBuild = MakeButton(Me, "Собрать", "build", 288, 584, 156, True)
    mBuild.Default = False
    mView = "editor"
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
    Set mFields = Nothing: Set mTypeList = Nothing
    For i = mBody.Controls.Count - 1 To 0 Step -1
        mBody.Controls.Remove mBody.Controls(i).Name
    Next i
    mBody.ScrollTop = 0
End Sub

Public Sub RefreshEditor()
    Dim card As Document, row As Long, y As Single, id As String, control As MSForms.CheckBox, handler As CSTFFormEvent
    mDrawing = True
    ClearBody
    mView = "editor"
    mBuild.Enabled = True
    Set card = STF_EditorCard()
    y = 8
    MakeLabel mBody, "Права использования", 0, y, 390, 13, True
    y = y + 32
    For row = 2 To card.Tables(2).Rows.Count
        id = STF_Cell(card.Tables(2).Cell(row, 1))
        If STF_Get(card, "type.active." & id, "no") <> "no" Then
            Set control = Add(mBody, "CheckBox", id)
            control.Caption = STF_Cell(card.Tables(2).Cell(row, 2))
            control.Left = 0: control.Top = y: control.Width = 390: control.Height = 30
            control.WordWrap = True: control.SpecialEffect = 0
            control.Height = 30 + 14 * Int(Len(control.Caption) / 70)
            control.Value = (UCase$(STF_Cell(card.Tables(2).Cell(row, 3))) = "ДА")
            Set handler = New CSTFFormEvent
            Set handler.Choice = control: Set handler.Host = Me: handler.Key = id
            mChoices.Add handler
            y = y + control.Height + 6
        End If
    Next row
    If mChoices.Count = 0 Then
        MakeLabel mBody, "Добавьте свои типы в разделе «База типов»", 0, y, 390
        y = y + 34
    End If
    mFieldsTop = y + 12
    Set mFields = Add(mBody, "Frame", "fields")
    mFields.Left = 0: mFields.Top = mFieldsTop: mFields.Width = 392
    mFields.Caption = "": mFields.BorderStyle = 0: mFields.SpecialEffect = 0
    DrawFields
    mDrawing = False
End Sub

Private Sub DrawFields()
    Dim card As Document, row As Long, key As String, y As Single, control As MSForms.TextBox
    Dim handler As CSTFFormEvent, multiline As Boolean, i As Long
    Disconnect mInputs: Set mInputs = New Collection
    For i = mFields.Controls.Count - 1 To 0 Step -1: mFields.Controls.Remove mFields.Controls(i).Name: Next i
    Set card = STF_EditorCard()
    MakeLabel mFields, "Данные лицензии", 0, 0, 380, 13, True
    y = 32
    For row = 2 To card.Tables(1).Rows.Count
        key = STF_Cell(card.Tables(1).Cell(row, 3))
        If STF_FormNeeded(key) Then
            MakeLabel mFields, STF_Cell(card.Tables(1).Cell(row, 1)), 0, y, 380
            Set control = Add(mFields, "TextBox", key)
            control.Left = 0: control.Top = y + 23: control.Width = 380: control.Height = 27
            control.BorderStyle = 1: control.BorderColor = RGB(130, 142, 159)
            control.SpecialEffect = 0
            control.ControlTipText = STF_Cell(card.Tables(1).Cell(row, 1))
            multiline = (InStr(key, "REQUISITES") > 0 Or key = "FONT_FEATURES")
            control.MultiLine = multiline
            If multiline Then
                control.Height = 80: control.ScrollBars = 2: control.EnterKeyBehavior = True
            End If
            control.Value = Replace(STF_Cell(card.Tables(1).Cell(row, 2)), vbCr, vbCrLf)
            Set handler = New CSTFFormEvent
            Set handler.Editor = control: Set handler.Host = Me: handler.Key = key
            mInputs.Add handler
            y = control.Top + control.Height + 18
        End If
    Next row
    mFields.Height = y + 4
    mBody.ScrollHeight = mFieldsTop + mFields.Height + 12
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
        value = Replace(Replace(CStr(handler.Editor.Value), vbCrLf, vbCr), vbLf, vbCr)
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
    Dim handler As CSTFFormEvent, card As Document, row As Long
    If mDrawing Or mBusy Then Exit Sub
    On Error GoTo Failed
    FlushFields
    STF_FormSetType id, selected
    mDrawing = True
    DrawFields
    mDrawing = False
    Status "Выбор сохранён", False
    Exit Sub
Failed:
    mDrawing = True
    Set card = STF_EditorCard()
    For Each handler In mChoices
        For row = 2 To card.Tables(2).Rows.Count
            If STF_Cell(card.Tables(2).Cell(row, 1)) = handler.Key Then handler.Choice.Value = (UCase$(STF_Cell(card.Tables(2).Cell(row, 3))) = "ДА")
        Next row
    Next handler
    mDrawing = False
    Status Err.Description, True
End Sub

Private Sub Status(ByVal message As String, ByVal isError As Boolean)
    If isError Then message = "Ошибка: " & message
    mStatus.Caption = message
    mStatus.ControlTipText = message
    If isError Then mStatus.ForeColor = RGB(175, 42, 42) Else mStatus.ForeColor = RGB(88, 98, 112)
    Me.Repaint
End Sub

Private Sub DrawLibrary()
    Dim card As Document, i As Long, id As String, title As String
    mDrawing = True: ClearBody: mView = "library": mBuild.Enabled = False
    MakeLabel mBody, "Ваша база типов", 0, 8, 390, 13, True
    MakeLabel mBody, "Тексты редактируются в Word", 0, 34, 390
    Set mTypeList = Add(mBody, "ListBox", "typeList")
    mTypeList.Left = 0: mTypeList.Top = 70: mTypeList.Width = 390: mTypeList.Height = 210
    mTypeList.ColumnCount = 2: mTypeList.ColumnWidths = "380;0"
    Set card = STF_EditorCard()
    For i = 2 To card.Tables(2).Rows.Count
        id = STF_Cell(card.Tables(2).Cell(i, 1))
        title = STF_Cell(card.Tables(2).Cell(i, 2))
        If STF_Get(card, "type.active." & id, "no") = "no" Then title = title & " (архив)"
        mTypeList.AddItem title
        mTypeList.List(mTypeList.ListCount - 1, 1) = id
    Next i
    MakeButton mBody, "Создать", "body:create", 0, 298, 120
    MakeButton mBody, "Добавить DOCX", "body:import", 130, 298, 130
    MakeButton mBody, "Открыть", "body:edit", 270, 298, 120
    MakeButton mBody, "В архив", "body:archive", 0, 340, 120
    MakeButton mBody, "Вернуть", "body:restore", 130, 340, 130
    mBody.ScrollHeight = 390
    mDrawing = False
    Status "Архивирование сохраняет тип и прежние договоры", False
End Sub

Private Sub DrawSync()
    Dim caption As Variant, context As Object
    mDrawing = True: ClearBody: mView = "sync": mBuild.Enabled = False
    MakeLabel mBody, "Хранение и синхронизация", 0, 8, 390, 13, True
    MakeLabel mBody, "Локальная библиотека доступна без сети", 0, 42, 390
    STFSync.STF_SyncStateLabel Nothing, caption
    MakeLabel mBody, "GitHub: " & CStr(caption), 0, 76, 390
    MakeButton mBody, "Синхронизировать", "body:syncNow", 0, 122, 200, True
    MakeButton mBody, "Подключение", "body:syncSettings", 0, 168, 200
    MakeButton mBody, "Токен в Keychain", "body:token", 0, 214, 200
    MakeButton mBody, "Подробности статуса", "body:syncStatus", 0, 260, 200
    MakeButton mBody, "Резервная копия ZIP", "body:backup", 0, 306, 200
    mBody.ScrollHeight = 360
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
        Case "editor": STF_RefreshTypes: STF_CollectFields: RefreshEditor
        Case "library": STF_RefreshTypes: DrawLibrary
        Case "sync": DrawSync
        Case "close": RequestedAction = "close": Me.Hide
        Case "new"
            STF_FormNewCard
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
