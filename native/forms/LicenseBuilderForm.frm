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
Private mSection As Long
Private mClose As MSForms.CommandButton
Private mNew As MSForms.CommandButton
Private mLibrary As MSForms.CommandButton
Private mSync As MSForms.CommandButton
Private mTabs As Collection
Private mCapacity As Single
Private mChrome As Single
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
    Add.Font.Size = 13
    Add.ForeColor = RGB(30, 37, 48)
    Add.BackColor = vbWhite
    On Error GoTo 0
End Function

Private Function MakeLabel(ByVal parent As Object, ByVal text As String, ByVal x As Single, ByVal y As Single, ByVal width As Single, Optional ByVal size As Single = 12, Optional ByVal bold As Boolean = False) As MSForms.Label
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
    control.Left = x: control.Top = y: control.Width = width: control.Height = 28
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
    Dim usable As Single, i As Long, width As Single, titles As Variant, button As MSForms.CommandButton
    Me.Caption = "License Builder"
    Me.Width = 560: Me.Height = 500
    On Error Resume Next
    usable = Application.UsableHeight
    If usable > 0 And usable - 32 < Me.Height Then Me.Height = usable - 32
    usable = Application.UsableWidth
    If usable > 0 And usable - 32 < Me.Width Then Me.Width = usable - 32
    On Error GoTo 0
    If Me.Width < 480 Or Me.Height < 430 Then STF_Fail "Недостаточно рабочей области экрана. Уменьшите системное увеличение."
    Me.StartUpPosition = 1: Me.BackColor = vbWhite
#If Mac Then
    Me.Font.Name = "Helvetica Neue"
#Else
    Me.Font.Name = "Segoe UI"
#End If
    Me.Font.Size = 13
    Set mButtons = New Collection: Set mChoices = New Collection: Set mInputs = New Collection
    Set mTabs = New Collection
    mChrome = Me.Height - Me.InsideHeight
    mBodyWidth = Me.InsideWidth - 40
    mCapacity = Me.InsideHeight - 142
    width = (mBodyWidth - 12) / 4
    titles = Array("Права", "Документ", "Лицензиат", "Лицензиар")
    For i = 0 To 3
        Set button = MakeButton(Me, CStr(titles(i)), "section:" & CStr(i), 20 + i * (width + 4), 12, width)
        mTabs.Add button
    Next i
    Set mBody = Add(Me, "Frame", "body")
    mBody.Left = 20: mBody.Top = 56: mBody.Width = mBodyWidth
    mBodyHeight = mCapacity: mBody.Height = mBodyHeight
    mBody.Caption = "": mBody.BorderStyle = 0: mBody.SpecialEffect = 0
    mBody.ScrollBars = 0: mBody.KeepScrollBarsVisible = 0
    Set mBack = MakeButton(Me, "Назад", "previous", 20, 0, 80)
    Set mNext = MakeButton(Me, "Далее", "next", Me.InsideWidth - 100, 0, 80)
    Set mPageLabel = MakeLabel(Me, "", 110, 0, mBodyWidth - 180, 11)
    mPageLabel.TextAlign = 2
    Set mStatus = MakeLabel(Me, "", 20, 0, mBodyWidth, 11)
    mStatus.Height = 28
    Set mClose = MakeButton(Me, "Закрыть", "close", 20, 0, 68)
    Set mNew = MakeButton(Me, "Новая", "new", 94, 0, 64)
    Set mLibrary = MakeButton(Me, "База", "library", 164, 0, 60)
    Set mSync = MakeButton(Me, "Синхронизация", "sync", 230, 0, 116)
    Set mBuild = MakeButton(Me, "Собрать", "build", Me.InsideWidth - 116, 0, 96, True)
    mBuild.Default = False
    mPage = 1: mSection = 0: mView = "editor"
End Sub

Private Function PageSection(ByVal page As Collection) As Long
    Select Case CStr(page(1))
        Case "Права использования": PageSection = 0
        Case "Лицензиат": PageSection = 2
        Case "Лицензиар": PageSection = 3
        Case Else: PageSection = 1
    End Select
End Function

Private Sub FitBody(ByVal used As Single, Optional ByVal paged As Boolean = False)
    Dim y As Single, button As MSForms.CommandButton, i As Long
    If used < 84 Then used = 84
    If paged Then
        If used > mCapacity - 32 Then used = mCapacity - 32
    Else
        If used > mCapacity Then used = mCapacity
    End If
    mBodyHeight = used + 4: mBody.Height = mBodyHeight
    y = mBody.Top + mBodyHeight + 8
    mBack.Visible = paged: mNext.Visible = paged: mPageLabel.Visible = paged
    If paged Then
        mBack.Top = y: mNext.Top = y: mPageLabel.Top = y + 4
        y = y + 32
    End If
    mStatus.Top = y: y = y + 32
    mClose.Top = y: mNew.Top = y: mLibrary.Top = y: mSync.Top = y: mBuild.Top = y
    Me.Height = y + 38 + mChrome
    For i = 1 To mTabs.Count
        Set button = mTabs(i)
        button.Font.Bold = (mView = "editor" And i - 1 = mSection)
    Next i
End Sub

Private Sub SectionBounds(ByRef first As Long, ByRef last As Long)
    Dim i As Long, page As Collection
    For i = 1 To mPages.Count
        Set page = mPages(i)
        If PageSection(page) = mSection Then
            If first = 0 Then first = i
            last = i
        End If
    Next i
End Sub

Private Sub SelectSection(ByVal section As Long)
    Dim first As Long, last As Long
    mSection = section
    SectionBounds first, last
    If first = 0 Then
        ClearBody: mView = "editor": mDrawing = True
        MakeLabel mBody, "Для этого раздела нет требуемых полей.", 0, 4, mBodyWidth - 16
        FitBody 84
        Status "Поля появляются из подключённых шаблонов и выбранных прав", False
    Else
        mPage = first: DrawPage
    End If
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
    If key = "LICENSEE_BASIS" Then
        FieldGroup = 3
    ElseIf Left$(key, 9) = "LICENSEE_" Or key = "LICENSEE" Then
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
        Case "LICENSEE_REPRESENTATIVE": title = "Представитель (в лице кого)"
        Case "LICENSEE_SIGNATORY": title = "ФИО для подписи"
    End Select
    If title = key Or Len(title) = 0 Then title = Replace(key, "_", " ")
    FieldLabel = title
End Function

Private Function IsMultiline(ByVal key As String) As Boolean
    IsMultiline = (InStr(key, "REQUISITES") > 0 Or key = "FONT_FEATURES" Or key = "LICENSEE_AUTHORITY")
End Function

Private Function FieldHeight(ByVal key As String) As Single
    FieldHeight = 48
    If IsMultiline(key) Then FieldHeight = 86
End Function

Private Function SectionHeight(ByVal card As Document, ByVal group As Long) As Single
    Dim row As Long, key As String, half As Boolean, total As Single
    For row = 2 To card.Tables(1).Rows.Count
        key = STF_Cell(card.Tables(1).Cell(row, 3))
        If STF_FormNeeded(key) And FieldGroup(key) = group Then
            If IsMultiline(key) Then
                If half Then total = total + 48: half = False
                total = total + 86
            ElseIf half Then
                total = total + 48: half = False
            Else
                half = True
            End If
        End If
    Next row
    If half Then total = total + 48
    SectionHeight = total
End Function

Private Sub BuildPages()
    Dim card As Document, page As Collection, row As Long, id As String, key As String
    Dim group As Long, used As Single, capacity As Single, count As Long, titles As Variant, groups As Variant
    Dim half As Boolean
    Set card = STF_EditorCard()
    Set mPages = New Collection
    Set page = New Collection: page.Add "Права использования"
    capacity = mCapacity - 8
    For row = 2 To card.Tables(2).Rows.Count
        id = STF_Cell(card.Tables(2).Cell(row, 1))
        If STF_Get(card, "type.active." & id, "no") <> "no" Then count = count + 1
    Next row
    If count * 40 > capacity Then capacity = capacity - 32
    For row = 2 To card.Tables(2).Rows.Count
        id = STF_Cell(card.Tables(2).Cell(row, 1))
        If STF_Get(card, "type.active." & id, "no") <> "no" Then
            If used + 40 > capacity And page.Count > 1 Then
                mPages.Add page: Set page = New Collection: page.Add "Права использования": used = 0
            End If
            page.Add "type:" & CStr(row): used = used + 40
        End If
    Next row
    mPages.Add page
    titles = Array("Данные документа", "Лицензиат", "Лицензиар", "Дополнительные данные")
    groups = Array(0, 3, 1, 2)
    For count = 0 To 3
        group = CLng(groups(count))
        capacity = mCapacity - 8
        If SectionHeight(card, group) > capacity Then capacity = capacity - 32
        Set page = New Collection: page.Add CStr(titles(group)): used = 0: half = False
        For row = 2 To card.Tables(1).Rows.Count
            key = STF_Cell(card.Tables(1).Cell(row, 3))
            If STF_FormNeeded(key) Then
                If FieldGroup(key) = group Then
                    If IsMultiline(key) And half Then used = used + 48: half = False
                    If Not half Then
                        If used + FieldHeight(key) > capacity And page.Count > 1 Then
                            mPages.Add page: Set page = New Collection: page.Add CStr(titles(group)): used = 0
                        End If
                    End If
                    page.Add "field:" & CStr(row)
                    If IsMultiline(key) Then
                        used = used + FieldHeight(key)
                    ElseIf half Then
                        used = used + 48: half = False
                    Else
                        half = True
                    End If
                End If
            End If
        Next row
        If page.Count > 1 Then mPages.Add page
    Next count
    If mPage < 1 Then mPage = 1
    If mPage > mPages.Count Then mPage = mPages.Count
End Sub

Public Sub RefreshEditor()
    mDrawing = True
    BuildPages
    SelectSection mSection
    mDrawing = False
End Sub

Private Sub DrawPage()
    Dim card As Document, page As Collection, item As Long, row As Long, y As Single, id As String
    Dim control As MSForms.CheckBox, handler As CSTFFormEvent, title As String
    Dim first As Long, last As Long, selected As Long
    Dim half As Boolean, fieldKey As String, nextY As Single, column As Single
    ClearBody
    mView = "editor"
    SectionBounds first, last
    mBack.Enabled = (mPage > first): mNext.Enabled = (mPage < last)
    mPageLabel.Caption = CStr(mPage - first + 1) & " из " & CStr(last - first + 1)
    Set card = STF_EditorCard(): Set page = mPages(mPage)
    y = 0: column = (mBodyWidth - 28) / 2
    For item = 2 To page.Count
        row = CLng(Mid$(CStr(page(item)), InStr(CStr(page(item)), ":") + 1))
        If Left$(CStr(page(item)), 5) = "type:" Then
            id = STF_Cell(card.Tables(2).Cell(row, 1))
            Set control = Add(mBody, "CheckBox", id)
            title = STF_Cell(card.Tables(2).Cell(row, 2))
            control.Caption = STF_Cell(card.Tables(2).Cell(row, 2))
            If Len(title) > 90 Then control.Caption = Left$(title, 87) & "..."
            control.ControlTipText = title
            control.Left = 0: control.Top = y: control.Width = mBodyWidth - 16: control.Height = 34
            control.WordWrap = True: control.SpecialEffect = 0
            control.Value = (UCase$(STF_Cell(card.Tables(2).Cell(row, 3))) = "ДА")
            Set handler = New CSTFFormEvent
            Set handler.Choice = control: Set handler.Host = Me: handler.Key = id
            mChoices.Add handler: y = y + 40
        Else
            fieldKey = STF_Cell(card.Tables(1).Cell(row, 3))
            If IsMultiline(fieldKey) Then
                If half Then y = y + 48: half = False
                DrawField card, row, y
            ElseIf half Then
                DrawField card, row, y, column + 12, column
                half = False
            Else
                nextY = y
                DrawField card, row, nextY, 0, column
                half = True
            End If
        End If
    Next item
    If half Then y = y + 48
    If page.Count = 1 Then
        MakeLabel mBody, "Добавьте первый тип прав", 0, 0, mBodyWidth - 16, 14, True
        MakeLabel mBody, "Текст статьи 3 хранится в вашем DOCX.", 0, 30, mBodyWidth - 16
        MakeButton mBody, "Добавить DOCX", "body:import", 0, 64, 156
        y = 100
    End If
    For row = 2 To card.Tables(2).Rows.Count
        If UCase$(STF_Cell(card.Tables(2).Cell(row, 3))) = "ДА" Then selected = selected + 1
    Next row
    mBuild.Enabled = (STF_VisualActive() Or selected > 0 Or STF_Get(card, "assembly.article3", "no") <> "yes")
    FitBody y, (last > first)
    If Not mBuild.Enabled Then
        Status "Выберите хотя бы один тип прав для сборки", False
    Else
        Status "Сохранено на этом устройстве", False
    End If
End Sub

Private Sub DrawField(ByVal card As Document, ByVal row As Long, ByRef y As Single, Optional ByVal x As Single = 0, Optional ByVal width As Single = 0)
    Dim key As String, title As String, value As String, handler As CSTFFormEvent
    Dim control As MSForms.TextBox, selector As MSForms.ComboBox
    key = STF_Cell(card.Tables(1).Cell(row, 3)): title = FieldLabel(card, row)
    If width = 0 Then width = mBodyWidth - 16
    MakeLabel mBody, title, x, y, width
    value = STF_Cell(card.Tables(1).Cell(row, 2))
    Set handler = New CSTFFormEvent: Set handler.Host = Me: handler.Key = key
    If key = "CURRENCY" Then
        Set selector = Add(mBody, "ComboBox", key)
        selector.Left = x: selector.Top = y + 20: selector.Width = width: selector.Height = 26
        selector.Style = 2: selector.AddItem "BYN": selector.AddItem "RUB"
        If value <> "BYN" And value <> "RUB" And Len(value) > 0 Then selector.AddItem value
        selector.Value = value: selector.ControlTipText = title
        Set handler.Selector = selector
    Else
        Set control = Add(mBody, "TextBox", key)
        control.Left = x: control.Top = y + 20: control.Width = width: control.Height = 26
        control.BorderStyle = 1: control.BorderColor = RGB(160, 168, 180): control.SpecialEffect = 0
        control.ControlTipText = title: control.MultiLine = IsMultiline(key)
        If control.MultiLine Then
            control.Height = 58: control.ScrollBars = 2: control.EnterKeyBehavior = True
        End If
        control.Value = Replace(value, vbCr, vbCrLf)
        Set handler.Editor = control
    End If
    mInputs.Add handler
    y = y + FieldHeight(key)
End Sub

Public Sub SelectorChanged(ByVal key As String, ByVal index As Long, ByVal value As String)
    If mDrawing Or mBusy Then Exit Sub
    If index < 0 Then Exit Sub
    FieldChanged key, value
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
    mBuild.Enabled = False
    Set card = STF_EditorCard()
    For row = 2 To card.Tables(2).Rows.Count
        If UCase$(STF_Cell(card.Tables(2).Cell(row, 3))) = "ДА" Then mBuild.Enabled = True
    Next row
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
    mBack.Visible = False: mNext.Visible = False: mPageLabel.Visible = False
End Sub

Private Sub DrawLibrary()
    Dim card As Document, i As Long, id As String, title As String, width As Single, y As Single
    mDrawing = True: ClearBody: mView = "library": mBuild.Enabled = False
    HideNavigation
    MakeLabel mBody, "База типов прав", 0, 0, mBodyWidth - 16, 14, True
    MakeLabel mBody, "Ваши DOCX с текстами статьи 3", 0, 28, mBodyWidth - 16
    Set mTypeList = Add(mBody, "ListBox", "typeList")
    mTypeList.ColumnCount = 2: mTypeList.ColumnWidths = CStr(mBodyWidth - 32) & ";0"
    mTypeList.IntegralHeight = False: mTypeList.BorderStyle = 1: mTypeList.SpecialEffect = 0
    Set card = STF_EditorCard()
    For i = 2 To card.Tables(2).Rows.Count
        id = STF_Cell(card.Tables(2).Cell(i, 1))
        title = STF_Cell(card.Tables(2).Cell(i, 2))
        If STF_Get(card, "type.active." & id, "no") = "no" Then title = title & " (архив)"
        mTypeList.AddItem title
        mTypeList.List(mTypeList.ListCount - 1, 1) = id
    Next i
    mTypeList.Left = 0: mTypeList.Top = 58: mTypeList.Width = mBodyWidth - 16
    y = mCapacity - 138
    If y > 128 Then y = 128
    mTypeList.Height = y: y = y + 64
    FitBody y + 68
    width = (mBodyWidth - 32) / 3
    MakeButton mBody, "Создать", "body:create", 0, y, width
    MakeButton mBody, "Добавить DOCX", "body:import", width + 8, y, width
    MakeButton mBody, "Открыть", "body:edit", 2 * (width + 8), y, width
    MakeButton mBody, "В архив", "body:archive", 0, y + 36, width
    MakeButton mBody, "Вернуть", "body:restore", width + 8, y + 36, width

    mDrawing = False
    Status "Архивирование сохраняет тип и прежние договоры", False
End Sub

Private Sub DrawSync()
    Dim caption As Variant, context As Object, y As Single, width As Single
    mDrawing = True: ClearBody: mView = "sync": mBuild.Enabled = False
    HideNavigation
    MakeLabel mBody, "Синхронизация", 0, 0, mBodyWidth - 16, 14, True
    STFSync.STF_SyncStateLabel Nothing, caption
    MakeLabel mBody, "GitHub: " & CStr(caption), 0, 38, mBodyWidth - 16
    y = 64
    FitBody 186
    width = (mBodyWidth - 28) / 2
    MakeButton mBody, "Синхронизировать", "body:syncNow", 0, y, width, True
    MakeButton mBody, "Подключение", "body:syncSettings", 0, y + 42, width
    MakeButton mBody, "Токен в Keychain", "body:token", width + 12, y + 42, width
    MakeButton mBody, "Подробности статуса", "body:syncStatus", 0, y + 84, width
    MakeButton mBody, "Резервная копия ZIP", "body:backup", width + 12, y + 84, width

    mDrawing = False
    Status "Локальная библиотека доступна без сети", False
End Sub

Private Function SelectedType() As String
    If mTypeList Is Nothing Then STF_Fail "Выберите тип в списке."
    If mTypeList.ListIndex < 0 Then STF_Fail "Выберите тип в списке."
    SelectedType = CStr(mTypeList.List(mTypeList.ListIndex, 1))
End Function

Public Sub Action(ByVal key As String)
    Dim id As String, first As Long, last As Long
    If mBusy Or mDrawing Then Exit Sub
    On Error GoTo Failed
    FlushFields
    If Left$(key, 8) = "section:" Then
        mDrawing = True: SelectSection CLng(Mid$(key, 9)): mDrawing = False
        Exit Sub
    End If
    Select Case key
        Case "previous", "next"
            mDrawing = True
            If key = "previous" Then mPage = mPage - 1 Else mPage = mPage + 1
            SectionBounds first, last
            If mPage < first Then mPage = first
            If mPage > last Then mPage = last
            DrawPage: mDrawing = False
        Case "editor": STF_RefreshTypes: STF_CollectFields: RefreshEditor
        Case "library": STF_RefreshTypes: DrawLibrary
        Case "sync": DrawSync
        Case "close": RequestedAction = "close": Me.Hide
        Case "new"
            STF_FormNewCard
            mPage = 1: mSection = 0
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
            If STF_VisualActive() Then STF_VisualBlockActive id, (key = "body:restore") Else STF_FormSetActive id, (key = "body:restore")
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
    Dim page As Long, previous As Long, section As Long
    previous = mPage: section = mSection
    mDrawing = True
    For page = 1 To mPages.Count
        mPage = page: mSection = PageSection(mPages(page)): DrawPage
        CheckBodyBounds
    Next page
    If mBuild.Top + mBuild.Height > Me.InsideHeight Then STF_Fail "Кнопка сборки не помещается в окне."
    DrawLibrary: CheckBodyBounds
    If mTypeList.Width < mBodyWidth - 20 Then STF_Fail "Word изменил ширину списка базы. Сообщите версию Word."
    DrawSync: CheckBodyBounds
    mDrawing = True
    mPage = previous: mSection = section: DrawPage
    mDrawing = False
End Sub

Private Sub CheckBodyBounds()
    Dim control As Object
    For Each control In mBody.Controls
        If control.Left < 0 Or control.Top < 0 Then STF_Fail "Элемент формы вышел за начало раздела."
        If control.Left + control.Width > mBody.Width Or control.Top + control.Height > mBody.Height Then STF_Fail "Элемент формы не поместился в разделе."
    Next control
End Sub
