Option Explicit

Private mCard As Document
Private mRoot As String
Private mRequired As String
Private mTemplateRequired As String

Public Function STF_EditorCard() As Document
    Dim root As String, path As String, source As Document, table As Table, opened As Document
    Dim previousSecurity As Long, securityChanged As Boolean
    Dim i As Long, previous As Boolean
    root = STF_Root()
    If Not mCard Is Nothing Then
        On Error Resume Next
        path = mCard.FullName
        If Err.Number <> 0 Then Set mCard = Nothing
        On Error GoTo 0
        If mRoot <> root Then
            If Not mCard Is Nothing Then mCard.Close wdSaveChanges
            Set mCard = Nothing
        End If
    End If
    If mCard Is Nothing Then
        STF_Mkdir STF_Path(root, "cards")
        path = STF_Path(STF_Path(root, "cards"), "current.docx")
        previous = gSTFWriting
        On Error GoTo Failed
        gSTFWriting = True
        If STF_Exists(path) Then
            For Each opened In Documents
                If opened.FullName = path Then
                    If opened.ReadOnly Then STF_Fail "Хранилище карточки уже открыто только для чтения. Закройте его и повторите."
                    Set mCard = opened
                    mRoot = root
                    gSTFWriting = previous
                    Set STF_EditorCard = mCard
                    Exit Function
                End If
            Next opened
            Set source = STF_OpenReadOnly(path)
            If STF_Get(source, "kind") <> "card" Or source.Tables.Count <> 2 Then
                source.Close wdDoNotSaveChanges
                STF_Fail "Встроенная карточка повреждена. Сохраните current.docx и восстановите её из резервной копии."
            End If
            If source.Tables(1).Columns.Count <> 3 Or source.Tables(2).Columns.Count <> 4 Then
                source.Close wdDoNotSaveChanges
                STF_Fail "Неверная структура хранилища карточки. Восстановите резервную копию."
            End If
            source.Close wdDoNotSaveChanges
            FileCopy path, STF_Path(STF_Path(root, "cards"), "previous-" & STF_NewID() & ".docx")
            previousSecurity = Application.AutomationSecurity
            securityChanged = True
            Application.AutomationSecurity = 3
            Set mCard = Documents.Open(FileName:=path, ReadOnly:=False, AddToRecentFiles:=False, Visible:=False)
            Application.AutomationSecurity = previousSecurity
            securityChanged = False
        Else
            Set mCard = Documents.Add(Visible:=False)
            mCard.Content.Text = "Данные встроенной карточки License Builder" & vbCr
            Set table = mCard.Tables.Add(mCard.Range(mCard.Content.End - 1, mCard.Content.End - 1), 20, 3)
            table.Cell(1, 1).Range.Text = "Поле": table.Cell(1, 2).Range.Text = "Значение": table.Cell(1, 3).Range.Text = "Код"

            table.Cell(2, 1).Range.Text = "Номер договора"
            table.Cell(2, 2).Range.Text = ""
            table.Cell(2, 3).Range.Text = "NUMBER"
            table.Cell(3, 1).Range.Text = "Дата договора"
            table.Cell(3, 2).Range.Text = STF_NormalizeDate(Format$(Date, "yyyy-mm-dd"))
            table.Cell(3, 3).Range.Text = "DATE"
            table.Cell(4, 1).Range.Text = "Валюта"
            table.Cell(4, 2).Range.Text = "BYN"
            table.Cell(4, 3).Range.Text = "CURRENCY"
            table.Cell(5, 1).Range.Text = "Общая сумма"
            table.Cell(5, 2).Range.Text = ""
            table.Cell(5, 3).Range.Text = "AMOUNT"
            table.Cell(6, 1).Range.Text = "Лицензиар"
            table.Cell(6, 2).Range.Text = "Индивидуальный предприниматель Серебряков Денис Родионович"
            table.Cell(6, 3).Range.Text = "LICENSOR"
            table.Cell(7, 1).Range.Text = "Лицензиат"
            table.Cell(7, 2).Range.Text = ""
            table.Cell(7, 3).Range.Text = "LICENSEE"
            table.Cell(8, 1).Range.Text = "Реквизиты лицензиара"
            table.Cell(8, 2).Range.Text = "УНП: 290447975" & vbCr & "Юридический адрес: Республика Беларусь, 220000, г. Минск, пр. Независимости, д. 95А, оф. 37" & vbCr & "Текущий (расчетный) счет: BY52ALFA30132176460130270000" & vbCr & "в BYN в ЗАО «Альфа-Банк»" & vbCr & "БИК: ALFABY2X" & vbCr & "Адрес электронной почты: fonts@serebryakov.com"
            table.Cell(8, 3).Range.Text = "LICENSOR_REQUISITES"
            table.Cell(9, 1).Range.Text = "Реквизиты лицензиата"
            table.Cell(9, 2).Range.Text = ""
            table.Cell(9, 3).Range.Text = "LICENSEE_REQUISITES"
            table.Cell(10, 1).Range.Text = "Лицензиат в преамбуле"
            table.Cell(10, 2).Range.Text = ""
            table.Cell(10, 3).Range.Text = "LICENSEE_PREAMBLE"
            table.Cell(11, 1).Range.Text = "В лице (кого): директора …"
            table.Cell(11, 2).Range.Text = ""
            table.Cell(11, 3).Range.Text = "LICENSEE_REPRESENTATIVE"
            table.Cell(12, 1).Range.Text = "Полная фраза: действующего на основании Устава"
            table.Cell(12, 2).Range.Text = ""
            table.Cell(12, 3).Range.Text = "LICENSEE_AUTHORITY"
            table.Cell(13, 1).Range.Text = "Телефон лицензиата"
            table.Cell(13, 2).Range.Text = ""
            table.Cell(13, 3).Range.Text = "LICENSEE_PHONE"
            table.Cell(14, 1).Range.Text = "E-mail лицензиата"
            table.Cell(14, 2).Range.Text = ""
            table.Cell(14, 3).Range.Text = "LICENSEE_EMAIL"
            table.Cell(15, 1).Range.Text = "ФИО под подписью (без склонения)"
            table.Cell(15, 2).Range.Text = ""
            table.Cell(15, 3).Range.Text = "LICENSEE_SIGNATORY"
            table.Cell(16, 1).Range.Text = "Номер счёта"
            table.Cell(16, 2).Range.Text = ""
            table.Cell(16, 3).Range.Text = "INVOICE_NUMBER"
            table.Cell(17, 1).Range.Text = "Дата счёта"
            table.Cell(17, 2).Range.Text = STF_NormalizeDate(Format$(Date, "yyyy-mm-dd"))
            table.Cell(17, 3).Range.Text = "INVOICE_DATE"
            table.Cell(18, 1).Range.Text = "Дата акта"
            table.Cell(18, 2).Range.Text = STF_NormalizeDate(Format$(Date, "yyyy-mm-dd"))
            table.Cell(18, 3).Range.Text = "ACT_DATE"
            table.Cell(19, 1).Range.Text = "Шрифтовой комплекс"
            table.Cell(19, 2).Range.Text = ""
            table.Cell(19, 3).Range.Text = "FONT_NAME"
            table.Cell(20, 1).Range.Text = "Характеристики и объём использования"
            table.Cell(20, 2).Range.Text = ""
            table.Cell(20, 3).Range.Text = "FONT_FEATURES"
            mCard.Range(mCard.Content.End - 1, mCard.Content.End - 1).InsertAfter vbCr
            Set table = mCard.Tables.Add(mCard.Range(mCard.Content.End - 1, mCard.Content.End - 1), 1, 4)
            table.Cell(1, 1).Range.Text = "Код модуля": table.Cell(1, 2).Range.Text = "Название"
            table.Cell(1, 3).Range.Text = "Включить": table.Cell(1, 4).Range.Text = "Порядок"
            STF_Set mCard, "kind", "card": STF_Set mCard, "managed", "no"
            STF_Set mCard, "assembly.article3", "yes"
            mCard.SaveAs2 FileName:=path, FileFormat:=wdFormatXMLDocument, AddToRecentFiles:=False
        End If
        mRoot = root
        gSTFWriting = previous
    End If
    Set STF_EditorCard = mCard
    Exit Function
Failed:
    If securityChanged Then Application.AutomationSecurity = previousSecurity
    gSTFWriting = previous
    Err.Raise Err.Number, "License Builder", Err.Description
End Function

Public Sub STF_EditorOpen()
    STF_OpenForm
End Sub

Private Function STF_EditorRow(ByVal key As String) As Long
    Dim card As Document, i As Long
    Set card = STF_EditorCard()
    For i = 2 To card.Tables(1).Rows.Count
        If STF_Cell(card.Tables(1).Cell(i, 3)) = key Then STF_EditorRow = i: Exit Function
    Next i
    STF_Fail "Во встроенной карточке нет поля " & key
End Function

Public Sub STF_EditorPut(ByVal key As String, ByVal value As String)
    Dim card As Document, row As Long, previous As Boolean, message As String
    row = STF_EditorRow(key)
    Set card = STF_EditorCard()
    previous = gSTFWriting
    On Error GoTo Failed
    gSTFWriting = True
    card.Tables(1).Cell(row, 2).Range.Text = value
    card.Save
    gSTFWriting = previous
    Exit Sub
Failed:
    message = Err.Description
    gSTFWriting = previous
    STF_Fail "Данные не сохранены: " & message
End Sub

Public Sub STF_EditorGetText(ByVal control As Object, ByRef returnedVal As Variant)
    Dim card As Document, row As Long
    On Error GoTo Failed
    row = STF_EditorRow(STF_ControlKey(control))
    Set card = STF_EditorCard()
    returnedVal = Replace(STF_Cell(card.Tables(1).Cell(row, 2)), vbCr, " | ")
    Exit Sub
Failed:
    returnedVal = ""
End Sub

Public Sub STF_EditorChange(ByVal control As Object, ByVal value As String)
    On Error GoTo Failed
    STF_EditorPut STF_ControlKey(control), Replace(value, " | ", vbCr)
    Exit Sub
Failed:
    If Not gSTFRibbon Is Nothing Then gSTFRibbon.InvalidateControl control.ID
    MsgBox Err.Description, vbExclamation, "License Builder"
End Sub

Public Function STF_ProfileContract(ByVal card As Document) As String
    Dim root As String, selected As Collection
    If STF_VisualActive() Then
        STF_ProfileContract = STF_VisualPath("contract")
        Exit Function
    End If
    root = STF_Path(STF_Root(), "templates")
    If STF_Get(card, "assembly.article3", "no") = "yes" Then
        Set selected = STF_Selected(card)
        If selected.Count = 0 Then STF_Fail "Выберите хотя бы один заполненный тип статьи 3. Типы создаются вами в разделе Права лицензии."
        STF_ProfileContract = STF_Path(root, "contract-common.docx")
        If Not STF_Exists(STF_ProfileContract) Then STF_Fail "Подключите общий шаблон через Шаблоны / Подключить комплект 2.2."
    Else
        STF_ProfileContract = STF_Path(root, "contract.docx")
    End If
End Function

Public Sub STF_EditorBuild()
    STF_BuildCard STF_EditorCard()
End Sub

Public Sub STF_EditorCheck()
    Dim card As Document, values As Collection
    Set card = STF_EditorCard()
    Set values = STF_ReadFields(card)
    STF_ValidateModules STF_Selected(card)
    STF_ValidateModuleFields STF_Selected(card), values
    STF_ApplyProfileFields card, values
    STF_ValidateTemplates values, STF_ProfileContract(card)
    MsgBox "Поля выбранных типов и заданные связи проверены. Перед подписанием проверьте весь собранный DOCX.", vbInformation, "License Builder"
End Sub

Public Sub STF_EditorImport()
    Dim file As String, source As Document, i As Long, key As String, value As String, card As Document
    Dim j As Long, found As Boolean
    file = STF_PickDocx("Импорт данных из прежней карточки DOCX")
    If Len(file) = 0 Then Exit Sub
    Set card = STF_EditorCard()
    If file = card.FullName Then Exit Sub
    Set source = STF_OpenReadOnly(file)
    If STF_Get(source, "kind") <> "card" Or source.Tables.Count < 2 Then
        source.Close wdDoNotSaveChanges
        STF_Fail "Выберите карточку License Builder."
    End If
    On Error GoTo Failed
    For i = 2 To source.Tables(1).Rows.Count
        key = UCase$(STF_Cell(source.Tables(1).Cell(i, 3))): value = STF_Cell(source.Tables(1).Cell(i, 2))
        If key = "LICENSEE_BASIS" Then
            key = "LICENSEE_AUTHORITY"
            If Len(value) > 0 And InStr(1, value, "действующ", vbTextCompare) <> 1 Then value = "действующего на основании " & value
        End If
        If key <> "AMOUNT_WORDS" And key <> "LICENSE_SCOPE" Then
            If Not STF_ValidID(key) Or key = "STF_KEYS" Or key = "MODULES" Then STF_Fail "Некорректный код поля: " & key
            found = False
            For j = 2 To card.Tables(1).Rows.Count
                If STF_Cell(card.Tables(1).Cell(j, 3)) = key Then found = True: Exit For
            Next j
            If Not found Then
                card.Tables(1).Rows.Add
                j = card.Tables(1).Rows.Count
                card.Tables(1).Cell(j, 1).Range.Text = STF_Cell(source.Tables(1).Cell(i, 1))
                card.Tables(1).Cell(j, 3).Range.Text = key
            End If
            STF_EditorPut key, value
        End If
    Next i
    If source.Tables(2).Columns.Count <> 4 Then STF_Fail "В таблице модулей должно быть четыре столбца."
    card.Tables(2).Range.FormattedText = source.Tables(2).Range.FormattedText
    STF_Set card, "assembly.article3", "yes"
    card.Save
    source.Close wdDoNotSaveChanges
    STF_RefreshTypes
    STF_CollectFields
    If Not gSTFRibbon Is Nothing Then gSTFRibbon.Invalidate
    Exit Sub
Failed:
    value = Err.Description
    source.Close wdDoNotSaveChanges
    STF_Fail "Импорт остановлен: " & value & ". Уже прочитанные поля сохранены; проверьте данные."
End Sub

Public Sub STF_EditorExport()
    Dim card As Document, file As String
    Set card = STF_EditorCard()
    file = STF_Path(STF_Path(STF_Root(), "cards"), "export-" & STF_NewID() & ".docx")
    FileCopy card.FullName, file
    Documents.Open FileName:=file, AddToRecentFiles:=False
End Sub

Public Sub STF_ConnectPack()
    Dim file As String, folder As String, root As String, item As Variant, paths As Variant
    Dim names As Variant, i As Long, target As String, backup As String, stage As String, doc As Document
    Dim changed(0 To 3) As Boolean, message As String
    file = STF_PickDocx("Выберите card.docx из обновлённого комплекта Working BYN")
    If Len(file) = 0 Then Exit Sub
    i = InStrRev(file, "/")
    If InStrRev(file, "\") > i Then i = InStrRev(file, "\")
    folder = Left$(file, i - 1)
    names = Array("contract.docx", "contract-common.docx", "invoice.docx", "act.docx")
    ReDim paths(0 To 3)
    For i = 0 To 3
        paths(i) = STF_Path(folder, CStr(names(i)))
    Next i
#If Mac Then
    If Not GrantAccessToMultipleFiles(paths) Then Exit Sub
#End If
    For Each item In paths
        If Not STF_Exists(CStr(item)) Then STF_Fail "Неполный комплект: " & CStr(item)
        Set doc = STF_OpenReadOnly(CStr(item))
        If STF_Get(doc, "templatePack") <> "basic-offline-byn-2" Then
            doc.Close wdDoNotSaveChanges
            STF_Fail "Выберите комплект версии 2.2.0 или новее."
        End If
        doc.Close wdDoNotSaveChanges
    Next item
    root = STF_Path(STF_Root(), "templates")
    backup = STF_Path(root, "previous-" & STF_NewID())
    stage = STF_Path(root, "next-" & STF_NewID())
    STF_Mkdir backup: STF_Mkdir stage
    ' Complete staging and every backup before replacing any active template.
    For i = 0 To 3
        FileCopy CStr(paths(i)), STF_Path(stage, CStr(names(i)))
        target = STF_Path(root, CStr(names(i)))
        If STF_Exists(target) Then FileCopy target, STF_Path(backup, CStr(names(i)))
    Next i
    On Error GoTo Failed
    For i = 0 To 3
        target = STF_Path(root, CStr(names(i)))
        changed(i) = True
        If STF_Exists(target) Then Kill target
        FileCopy STF_Path(stage, CStr(names(i))), target
    Next i
    MsgBox "Общая часть договора, счёт и акт подключены. Ваши типы статьи 3 не изменялись. Предыдущие шаблоны сохранены в " & backup, vbInformation, "License Builder"
    Exit Sub
Failed:
    message = Err.Description
    On Error Resume Next
    For i = 0 To 3
        If changed(i) Then
            target = STF_Path(root, CStr(names(i)))
            If STF_Exists(target) Then Kill target
            If STF_Exists(STF_Path(backup, CStr(names(i)))) Then FileCopy STF_Path(backup, CStr(names(i))), target
        End If
    Next i
    On Error GoTo 0
    STF_Fail "Подключение не завершено: " & message & ". Предпринят откат; проверьте прежние файлы. Резервная копия: " & backup
End Sub

Public Sub STF_EditorClose()
    On Error Resume Next
    If Not mCard Is Nothing Then mCard.Close wdSaveChanges
    Set mCard = Nothing
    mRequired = ""
    On Error GoTo 0
End Sub

Public Sub STF_EditorNew()
    Dim card As Document, file As String, backup As String
    Set card = STF_EditorCard()
    file = card.FullName
    STF_EditorClose
    backup = STF_Path(STF_Path(STF_Root(), "cards"), "previous-" & STF_NewID() & ".docx")
    Name file As backup
    STF_EditorOpen
End Sub

Public Sub STF_ApplyProfileFields(ByVal card As Document, ByVal values As Collection)
    Dim chosen As Collection, item As Variant, row As Long, title As String, scope As String, keys As String, features As String
    If STF_Get(card, "assembly.article3", "no") <> "yes" Then Exit Sub
    Set chosen = STF_Selected(card)
    For Each item In chosen
        row = STF_ModuleRow(CStr(item), card)
        title = STF_Cell(card.Tables(2).Cell(row, 2))
        If Len(scope) > 0 Then scope = scope & " + "
        scope = scope & title
    Next item
    On Error Resume Next
    features = CStr(values("FONT_FEATURES"))
    values.Remove "FONT_FEATURES"
    On Error GoTo 0
    title = "Объём прав: " & scope
    If Len(features) > 0 Then title = title & vbCr & features
    values.Add title, "FONT_FEATURES"
    keys = CStr(values("STF_KEYS"))
    If Not STF_Contains(keys, "FONT_FEATURES") Then keys = keys & ",FONT_FEATURES"
    On Error Resume Next
    values.Remove "LICENSE_SCOPE"
    On Error GoTo 0
    values.Add "ЛИЦЕНЗИЯ «" & scope & "»", "LICENSE_SCOPE"
    If Not STF_Contains(keys, "LICENSE_SCOPE") Then
        values.Remove "STF_KEYS": values.Add keys & ",LICENSE_SCOPE", "STF_KEYS"
    End If
End Sub

Private Function STF_ModuleRow(ByVal id As String, ByVal card As Document) As Long
    Dim i As Long
    For i = 2 To card.Tables(2).Rows.Count
        If STF_Cell(card.Tables(2).Cell(i, 1)) = id Then STF_ModuleRow = i: Exit Function
    Next i
    STF_Fail "Тип не найден в карточке: " & id
End Function

Private Function STF_Xml(ByVal value As String) As String
    value = Replace(value, "&", "&amp;")
    value = Replace(value, "<", "&lt;")
    value = Replace(value, ">", "&gt;")
    STF_Xml = Replace(value, """", "&quot;")
End Function

Public Sub STF_RefreshTypes()
    Dim card As Document, files As Collection, item As Variant, source As Document, opened As Document
    Dim id As String, row As Long, i As Long, title As String, file As String, alreadyOpen As Boolean, active As String
    Set card = STF_EditorCard()
    Set files = STF_Files(STF_Path(STF_Root(), "modules"))
    For Each item In files
        id = Left$(CStr(item), Len(CStr(item)) - 5)
        If STF_ValidID(id) Then
            row = 0
            For i = 2 To card.Tables(2).Rows.Count
                If STF_Cell(card.Tables(2).Cell(i, 1)) = id Then row = i: Exit For
            Next i
            If row = 0 Then
                card.Tables(2).Rows.Add
                row = card.Tables(2).Rows.Count
                card.Tables(2).Cell(row, 1).Range.Text = id
                card.Tables(2).Cell(row, 3).Range.Text = "НЕТ"
                card.Tables(2).Cell(row, 4).Range.Text = CStr(row - 1)
            End If
            file = STF_Path(STF_Path(STF_Root(), "modules"), CStr(item))
            alreadyOpen = False
            For Each opened In Documents
                If opened.FullName = file Then Set source = opened: alreadyOpen = True: Exit For
            Next opened
            If Not alreadyOpen Then Set source = STF_OpenReadOnly(file)
            active = Trim$(STF_Get(source, "module.active", "yes"))
            If STF_VisualActive() Then
                If STF_Get(source, "visual.profile") <> STF_VisualProfile() Or Not STF_Contains(STF_Get(card, "visual.blocks"), id) Then active = "no"
            Else
                If Len(Trim$(STF_Get(source, "visual.profile"))) > 0 Then active = "no"
            End If
            If STF_VisualActive() And active <> "no" Then card.Tables(2).Cell(row, 4).Range.Text = STF_Get(source, "visual.order", CStr(row - 1))
            STF_Set card, "type.active." & id, active
            If active = "no" Then card.Tables(2).Cell(row, 3).Range.Text = "НЕТ"
            title = Trim$(STF_Get(source, "module.title", id))
            If Len(title) = 0 Then title = id
            card.Tables(2).Cell(row, 2).Range.Text = title
            If Not alreadyOpen Then source.Close wdDoNotSaveChanges
        End If
    Next item
    For i = 2 To card.Tables(2).Rows.Count
        id = STF_Cell(card.Tables(2).Cell(i, 1))
        If Not STF_Exists(STF_Path(STF_Path(STF_Root(), "modules"), id & ".docx")) Then
            STF_Set card, "type.active." & id, "no"
            card.Tables(2).Cell(i, 3).Range.Text = "НЕТ"
        End If
    Next i
    card.Save
End Sub

Public Sub STF_ModuleMenu(ByVal control As Object, ByRef returnedVal As Variant)
    Dim card As Document, i As Long, id As String, label As String, xml As String, callback As String
    On Error GoTo Failed
    STF_RefreshTypes
    Set card = STF_EditorCard()
    xml = "<menu xmlns=""http://schemas.microsoft.com/office/2009/07/customui"">"
    For i = 2 To card.Tables(2).Rows.Count
        id = STF_Cell(card.Tables(2).Cell(i, 1))
        label = STF_Cell(card.Tables(2).Cell(i, 2)) & " [" & id & "]"
        If STF_ValidID(id) And (CStr(control.Tag) = "edit" Or STF_Get(card, "type.active." & id, "yes") <> "no") Then
            If CStr(control.Tag) = "edit" Then
                xml = xml & "<button id=""stfOpenType" & STF_Xml(id) & """ tag=""" & STF_Xml(id) & """ label=""" & STF_Xml(label) & """ onAction=""STFEditor.STF_OpenType""/>"
            Else
                xml = xml & "<toggleButton id=""stfPickType" & STF_Xml(id) & """ tag=""" & STF_Xml(id) & """ label=""" & STF_Xml(label) & """ getPressed=""STFEditor.STF_TypePressed"" onAction=""STFEditor.STF_TypeToggle""/>"
            End If
        End If
    Next i
    If card.Tables(2).Rows.Count = 1 Then xml = xml & "<button id=""stfNoTypes"" label=""Создайте тип или добавьте свой DOCX"" enabled=""false""/>"
    returnedVal = xml & "</menu>"
    Exit Sub
Failed:
    returnedVal = "<menu xmlns=""http://schemas.microsoft.com/office/2009/07/customui""><button id=""stfTypesError"" enabled=""false"" label=""" & STF_Xml(Err.Description) & """/></menu>"
End Sub

Public Sub STF_TypePressed(ByVal control As Object, ByRef returnedVal As Variant)
    Dim card As Document, row As Long
    On Error GoTo Failed
    Set card = STF_EditorCard(): row = STF_ModuleRow(STF_ControlType(control), card)
    returnedVal = (UCase$(STF_Cell(card.Tables(2).Cell(row, 3))) = "ДА")
    Exit Sub
Failed:
    returnedVal = False
End Sub

Public Sub STF_TypeToggle(ByVal control As Object, ByVal pressed As Boolean)
    On Error GoTo Failed
    STF_SetChosenType STF_ControlType(control), pressed
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation, "License Builder"
End Sub

Public Sub STF_SetChosenType(ByVal id As String, ByVal pressed As Boolean)
    Dim card As Document, row As Long, i As Long, maximum As Long, order As String
    Set card = STF_EditorCard(): row = STF_ModuleRow(id, card)
    If pressed Then
        For i = 2 To card.Tables(2).Rows.Count
            order = STF_Cell(card.Tables(2).Cell(i, 4))
            If IsNumeric(order) Then
                If CDbl(order) > maximum And CDbl(order) < 99999 Then maximum = CLng(order)
            End If
        Next i
        card.Tables(2).Cell(row, 3).Range.Text = "ДА"
        card.Tables(2).Cell(row, 4).Range.Text = CStr(maximum + 1)
    Else
        card.Tables(2).Cell(row, 3).Range.Text = "НЕТ"
    End If
    card.Save
    STF_CollectFields
    If Not gSTFRibbon Is Nothing Then gSTFRibbon.Invalidate
End Sub

Public Sub STF_OpenType(ByVal control As Object)
    Dim file As String
    On Error GoTo Failed
    If Not STF_ValidID(CStr(control.Tag)) Then STF_Fail "Некорректный код типа."
    file = STF_Path(STF_Path(STF_Root(), "modules"), CStr(control.Tag) & ".docx")
    If Not STF_Exists(file) Then STF_Fail "Файл типа отсутствует. Загрузите его из архива или отключите этот тип."
    Documents.Open FileName:=file, AddToRecentFiles:=False
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation, "License Builder"
End Sub

Public Sub STF_NewRight()
    Dim id As String, title As String, file As String, doc As Document
    id = Trim$(InputBox("Код нового типа: латинские буквы, цифры, - и _. Например my-type. Текст прав вы заполните сами.", "Создать тип статьи 3"))
    If Len(id) = 0 Then Exit Sub
    If Not STF_ValidID(id) Then STF_Fail "Некорректный код типа."
    title = Trim$(InputBox("Название типа в списке выбора", "Создать тип статьи 3", id))
    If Len(title) = 0 Then Exit Sub
    file = STF_Path(STF_Path(STF_Root(), "modules"), id & ".docx")
    If STF_Exists(file) Then STF_Fail "Тип с таким кодом уже существует."
    Set doc = Documents.Add
    STF_Set doc, "kind", "module": STF_Set doc, "managed", "no"
    STF_Set doc, "module.id", id: STF_Set doc, "module.title", title
    STF_NumberDocument doc
    doc.Paragraphs(1).Style = "STF Level 2"
    doc.Content.Font.Name = "Times New Roman": doc.Content.Font.Size = 11
    doc.SaveAs2 FileName:=file, FileFormat:=wdFormatXMLDocument, AddToRecentFiles:=False
    STF_RefreshTypes
    If Not gSTFRibbon Is Nothing Then gSTFRibbon.Invalidate
    doc.Activate
End Sub

Public Sub STF_RightsSummary()
    Dim card As Document, chosen As Collection, item As Variant, result As String, row As Long
    STF_RefreshTypes
    Set card = STF_EditorCard(): Set chosen = STF_Selected(card)
    For Each item In chosen
        row = STF_ModuleRow(CStr(item), card)
        result = result & CStr(item) & " - " & STF_Cell(card.Tables(2).Cell(row, 2)) & vbCr
    Next item
    If Len(result) = 0 Then result = "Типы пока не выбраны. Создайте и заполните свои типы, затем отметьте нужные в меню Выбрать типы."
    MsgBox result, vbInformation, "Статья 3: выбранные блоки по порядку"
End Sub

Public Sub STF_RightsOrder()
    Dim card As Document, chosen As Collection, item As Variant, initial As String, entered As String
    Dim parts As Variant, all As String, i As Long, row As Long
    Set card = STF_EditorCard(): Set chosen = STF_Selected(card)
    If chosen.Count = 0 Then STF_Fail "Сначала выберите типы."
    For Each item In chosen
        If Len(initial) > 0 Then initial = initial & ","
        initial = initial & CStr(item)
    Next item
    entered = InputBox("Коды выбранных типов через запятую в нужном порядке. Должны присутствовать все выбранные типы, без повторов.", "Порядок блоков статьи 3", initial)
    If Len(entered) = 0 Then Exit Sub
    parts = Split(entered, ",")
    If UBound(parts) + 1 <> chosen.Count Then STF_Fail "Количество кодов отличается от выбранных типов."
    For i = 0 To UBound(parts)
        entered = Trim$(CStr(parts(i)))
        If Not STF_Contains(initial, entered) Or STF_Contains(all, entered) Then STF_Fail "Неизвестный или повторный код: " & entered
        all = all & "," & entered
    Next i
    For i = 0 To UBound(parts)
        row = STF_ModuleRow(Trim$(CStr(parts(i))), card)
        card.Tables(2).Cell(row, 4).Range.Text = CStr(i + 1)
    Next i
    card.Save
End Sub

Public Sub STF_CommonTemplate()
    Dim file As String
    file = STF_Path(STF_Path(STF_Root(), "templates"), "contract-common.docx")
    If Not STF_Exists(file) Then STF_Fail "Сначала подключите комплект 2.2."
    Documents.Open FileName:=file, AddToRecentFiles:=False
End Sub

Public Sub STF_ExtraField()
    Dim card As Document, key As String, label As String, i As Long
    key = UCase$(Trim$(InputBox("Код дополнительного поля для ваших шаблонов: латинские буквы, цифры, _ и -. Например DOMAIN.", "Добавить поле")))
    If Len(key) = 0 Then Exit Sub
    If Not STF_ValidID(key) Or key = "STF_KEYS" Or key = "MODULES" Or key = "AMOUNT_WORDS" Or key = "LICENSE_SCOPE" Then STF_Fail "Некорректный или зарезервированный код поля."
    Set card = STF_EditorCard()
    For i = 2 To card.Tables(1).Rows.Count
        If STF_Cell(card.Tables(1).Cell(i, 3)) = key Then STF_Fail "Поле уже существует."
    Next i
    label = Trim$(InputBox("Название поля в форме", "Добавить поле", key))
    If Len(label) = 0 Then Exit Sub
    card.Tables(1).Rows.Add
    i = card.Tables(1).Rows.Count
    card.Tables(1).Cell(i, 1).Range.Text = label
    card.Tables(1).Cell(i, 3).Range.Text = key
    card.Save
End Sub

Public Sub STF_ExtraMenu(ByVal control As Object, ByRef returnedVal As Variant)
    Dim card As Document, i As Long, key As String, xml As String
    On Error GoTo Failed
    Set card = STF_EditorCard()
    xml = "<menu xmlns=""http://schemas.microsoft.com/office/2009/07/customui"">"
    For i = 21 To card.Tables(1).Rows.Count
        key = STF_Cell(card.Tables(1).Cell(i, 3))
        If STF_ValidID(key) Then xml = xml & "<button id=""stfExtra" & STF_Xml(key) & """ tag=""" & STF_Xml(key) & """ label=""" & STF_Xml(STF_Cell(card.Tables(1).Cell(i, 1))) & """ onAction=""STFEditor.STF_EditExtra""/>"
    Next i
    If card.Tables(1).Rows.Count < 21 Then xml = xml & "<button id=""stfNoExtra"" enabled=""false"" label=""Добавьте собственное поле""/>"
    returnedVal = xml & "</menu>"
    Exit Sub
Failed:
    returnedVal = "<menu xmlns=""http://schemas.microsoft.com/office/2009/07/customui""/>"
End Sub

Public Sub STF_EditExtra(ByVal control As Object)
    Dim card As Document, row As Long, value As String
    On Error GoTo Failed
    row = STF_EditorRow(STF_ControlKey(control)): Set card = STF_EditorCard()
    value = InputBox(STF_Cell(card.Tables(1).Cell(row, 1)) & ". Строки разделяются сочетанием | с пробелами.", "Дополнительное поле", Replace(STF_Cell(card.Tables(1).Cell(row, 2)), vbCr, " | "))
    If Len(value) = 0 Then Exit Sub
    STF_EditorPut STF_ControlKey(control), Replace(value, " | ", vbCr)
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation, "License Builder"
End Sub

Private Function STF_TypeAtSlot(ByVal slot As Long) As String
    Dim card As Document, i As Long, count As Long, id As String
    Set card = STF_EditorCard()
    For i = 2 To card.Tables(2).Rows.Count
        id = STF_Cell(card.Tables(2).Cell(i, 1))
        If STF_Get(card, "type.active." & id, "no") <> "no" Then
            count = count + 1
            If count = slot Then STF_TypeAtSlot = id: Exit Function
        End If
    Next i
End Function

Private Function STF_ControlType(ByVal control As Object) As String
    If Left$(CStr(control.ID), 11) = "stfTypeSlot" Then
        STF_ControlType = STF_TypeAtSlot(CLng(control.Tag))
    Else
        STF_ControlType = CStr(control.Tag)
    End If
End Function

Public Sub STF_TypeVisible(ByVal control As Object, ByRef returnedVal As Variant)
    On Error GoTo Failed
    returnedVal = (Len(STF_TypeAtSlot(CLng(control.Tag))) > 0)
    Exit Sub
Failed:
    returnedVal = False
End Sub

Public Sub STF_TypeGroupVisible(ByVal control As Object, ByRef returnedVal As Variant)
    STF_TypeVisible control, returnedVal
End Sub

Public Sub STF_TypeLabel(ByVal control As Object, ByRef returnedVal As Variant)
    Dim card As Document, id As String, row As Long
    On Error GoTo Failed
    Set card = STF_EditorCard(): id = STF_TypeAtSlot(CLng(control.Tag))
    row = STF_ModuleRow(id, card)
    returnedVal = STF_Cell(card.Tables(2).Cell(row, 2))
    Exit Sub
Failed:
    returnedVal = ""
End Sub

Private Function STF_ExtraAtSlot(ByVal slot As Long) As String
    Dim card As Document, i As Long, count As Long, key As String
    Set card = STF_EditorCard()
    For i = 21 To card.Tables(1).Rows.Count
        key = STF_Cell(card.Tables(1).Cell(i, 3))
        If STF_Contains(mRequired, key) Then
            count = count + 1
            If count = slot Then STF_ExtraAtSlot = key: Exit Function
        End If
    Next i
End Function

Private Function STF_ControlKey(ByVal control As Object) As String
    If Left$(CStr(control.Tag), 6) = "extra:" Then
        STF_ControlKey = STF_ExtraAtSlot(CLng(Mid$(CStr(control.Tag), 7)))
    Else
        STF_ControlKey = CStr(control.Tag)
    End If
End Function

Public Sub STF_FieldVisible(ByVal control As Object, ByRef returnedVal As Variant)
    returnedVal = (Len(mRequired) = 0 Or STF_Contains(mRequired, CStr(control.Tag)))
End Sub

Public Sub STF_ExtraVisible(ByVal control As Object, ByRef returnedVal As Variant)
    On Error GoTo Failed
    returnedVal = (Len(STF_ControlKey(control)) > 0)
    Exit Sub
Failed:
    returnedVal = False
End Sub

Public Sub STF_ExtraLabel(ByVal control As Object, ByRef returnedVal As Variant)
    Dim card As Document, row As Long
    On Error GoTo Failed
    row = STF_EditorRow(STF_ControlKey(control)): Set card = STF_EditorCard()
    returnedVal = STF_Cell(card.Tables(1).Cell(row, 1))
    Exit Sub
Failed:
    returnedVal = ""
End Sub

Private Sub STF_CollectSource(ByVal source As Document, ByVal card As Document)
    Dim text As String, at As Long, finish As Long, key As String, i As Long, found As Boolean, label As String
    text = source.Content.Text
    at = InStr(text, "{{")
    Do While at > 0
        finish = InStr(at + 2, text, "}}")
        If finish = 0 Then STF_Fail "Незакрытая переменная в " & source.Name
        key = UCase$(Mid$(text, at + 2, finish - at - 2))
        If Not STF_ValidID(key) Then STF_Fail "Некорректная переменная: " & key
        If key = "STF_KEYS" Then STF_Fail "Имя STF_KEYS зарезервировано; измените код переменной в шаблоне."
        If key <> "MODULES" And key <> "LICENSE_SCOPE" And key <> "AMOUNT_WORDS" Then
            If Not STF_Contains(mRequired, key) Then mRequired = mRequired & "," & key
            found = False
            For i = 2 To card.Tables(1).Rows.Count
                If STF_Cell(card.Tables(1).Cell(i, 3)) = key Then found = True: Exit For
            Next i
            label = Trim$(STF_Get(source, "fieldLabel." & key, key))
            If STF_Get(source, "fieldMultiline." & key) = "yes" Then STF_Set card, "visual.multiline." & key, "yes"
            If Not found Then
                card.Tables(1).Rows.Add
                i = card.Tables(1).Rows.Count
                card.Tables(1).Cell(i, 1).Range.Text = label
                card.Tables(1).Cell(i, 2).Range.Text = Trim$(STF_Get(source, "fieldDefault." & key))
                card.Tables(1).Cell(i, 3).Range.Text = key
            ElseIf i > 20 And label <> key Then
                card.Tables(1).Cell(i, 1).Range.Text = label
            End If
        End If
        at = InStr(finish + 2, text, "{{")
    Loop
End Sub

Public Sub STF_CollectFields()
    Dim card As Document, source As Document, chosen As Collection, item As Variant, file As String, message As String
    Set card = STF_EditorCard()
    mRequired = "NUMBER,DATE,CURRENCY,AMOUNT,LICENSOR,LICENSEE,LICENSOR_REQUISITES,LICENSEE_REQUISITES"
    If STF_VisualActive() Then mRequired = ""
    mTemplateRequired = mRequired
    On Error GoTo Failed
    For Each item In Array("contract-common", "invoice", "act")
        file = STF_Path(STF_Path(STF_Root(), "templates"), CStr(item) & ".docx")
        If STF_VisualActive() Then
            If CStr(item) = "contract-common" Then file = STF_VisualPath("contract") Else file = STF_VisualPath(CStr(item))
        End If
        If STF_Exists(file) Then
            Set source = STF_OpenReadOnly(file)
            STF_CollectSource source, card
            source.Close wdDoNotSaveChanges: Set source = Nothing
        End If
    Next item
    mTemplateRequired = mRequired
    Set chosen = STF_Selected(card)
    For Each item In chosen
        file = STF_Path(STF_Path(STF_Root(), "modules"), CStr(item) & ".docx")
        If STF_Exists(file) Then
            Set source = STF_OpenReadOnly(file)
            STF_CollectSource source, card
            source.Close wdDoNotSaveChanges: Set source = Nothing
        End If
    Next item
    card.Save
    Exit Sub
Failed:
    message = Err.Description
    If Not source Is Nothing Then source.Close wdDoNotSaveChanges
    STF_Fail message
End Sub

Public Sub STF_SetTypeActive(ByVal active As Boolean)
    Dim doc As Document
    Set doc = ActiveDocument
    If Not STF_ValidID(Trim$(STF_Get(doc, "module.id"))) Then STF_Fail "Сначала откройте нужный тип через Управление / Редактировать тип."
    If active Then STF_Set doc, "module.active", "yes" Else STF_Set doc, "module.active", "no"
    doc.Save
    If Not doc.Saved Then STF_Fail "Изменение типа не сохранено. Разрешите конфликт открытого документа. Подтверждённые файлы базы не изменены."
    STF_RefreshTypes
    STF_CollectFields
    If Not gSTFRibbon Is Nothing Then gSTFRibbon.Invalidate
End Sub

Public Sub STF_TypeFields()
    Dim doc As Document, text As String, at As Long, finish As Long, key As String, seen As String, label As String
    Set doc = ActiveDocument
    If Not STF_ValidID(Trim$(STF_Get(doc, "module.id"))) Then STF_Fail "Откройте редактируемый тип."
    text = doc.Content.Text: at = InStr(text, "{{")
    Do While at > 0
        finish = InStr(at + 2, text, "}}")
        If finish = 0 Then STF_Fail "Незакрытая переменная."
        key = UCase$(Mid$(text, at + 2, finish - at - 2))
        If Not STF_ValidID(key) Then STF_Fail "Некорректная переменная."
        If Not STF_Contains(seen, key) Then
            label = InputBox("Название поля " & key & " в форме клиента. Пусто — оставить прежнее.", "Поля типа", STF_Get(doc, "fieldLabel." & key, key))
            If Len(label) > 0 Then STF_Set doc, "fieldLabel." & key, label
            seen = seen & "," & key
        End If
        at = InStr(finish + 2, text, "{{")
    Loop
    doc.Save
End Sub

Public Function STF_EditorFieldNeeded(ByVal key As String) As Boolean
    STF_EditorFieldNeeded = (Len(mRequired) = 0 Or STF_Contains(mRequired, key))
End Function

Public Sub STF_FormNewCard()
    Dim card As Document, file As String, backup As String
    Set card = STF_EditorCard(): file = card.FullName
    STF_EditorClose
    backup = STF_Path(STF_Path(STF_Root(), "cards"), "previous-" & STF_NewID() & ".docx")
    Name file As backup
    Set card = STF_EditorCard()
    STF_RefreshTypes
    STF_CollectFields
End Sub

Public Function STF_NativeRequest(ByVal message As String, ByVal view As Long, ByRef nonce As String) As String
    Dim card As Document, source As Document, row As Long, id As String, text As String, records As String
    Dim active As String, selected As String, keys As String, key As String, at As Long, finish As Long
    Dim state As Variant, caption As String, issue As String
    On Error GoTo Failed
    STF_NativeTryCollect message
    Set card = STF_EditorCard()
    For row = 2 To card.Tables(2).Rows.Count
        id = STF_Cell(card.Tables(2).Cell(row, 1)): active = "0": selected = "0": keys = ""
        If STF_Get(card, "type.active." & id, "no") <> "no" Then
            active = "1"
            keys = STF_NativeTypeKeys(id, card, message)
        End If
        If UCase$(STF_Cell(card.Tables(2).Cell(row, 3))) = "ДА" Then selected = "1"
        records = records & "T" & vbTab & id & vbTab & STF_HexText(STF_Cell(card.Tables(2).Cell(row, 2))) & vbTab & active & vbTab & selected & vbTab & STF_HexText(keys) & vbLf
    Next row
    card.Save
    STF_NativeTryCollect message
    nonce = STF_NewID()
    STFSync.STF_SyncStateLabel Nothing, state
    text = "LB1" & vbLf & "N" & vbTab & nonce & vbLf & "M" & vbTab & STF_HexText(message) & vbLf
    text = text & "S" & vbTab & STF_HexText(CStr(state)) & vbLf & "V" & vbTab & CStr(view) & vbLf
    text = text & "B" & vbTab & STF_HexText(mTemplateRequired) & vbLf & records
    If STF_VisualActive() Then text = text & "Q" & vbTab & "1" & vbLf
    For row = 2 To card.Tables(1).Rows.Count
        key = STF_Cell(card.Tables(1).Cell(row, 3))
        caption = STF_Cell(card.Tables(1).Cell(row, 1))
        If key = "LICENSEE_BASIS" Then caption = "Основание полномочий (прежний шаблон)"
        text = text & "F" & vbTab & key & vbTab & STF_HexText(caption) & vbTab & STF_HexText(STF_Cell(card.Tables(1).Cell(row, 2)))
        If STF_Get(card, "visual.multiline." & key) = "yes" Then text = text & vbTab & "1" Else text = text & vbTab & "0"
        text = text & vbLf
    Next row
    STF_NativeRequest = text
    Exit Function
Failed:
    issue = Err.Description
    If Not source Is Nothing Then source.Close wdDoNotSaveChanges
    STF_Fail issue
End Function

Private Sub STF_NativeTryCollect(ByRef issue As String)
    On Error GoTo Failed
    STF_CollectFields
    Exit Sub
Failed:
    If InStr(issue, Err.Description) = 0 Then issue = issue & vbCr & Err.Description
End Sub

Private Function STF_NativeTypeKeys(ByVal id As String, ByVal card As Document, ByRef issue As String) As String
    Dim source As Document, text As String, at As Long, finish As Long, key As String, keys As String, message As String
    On Error GoTo Failed
    Set source = STF_OpenReadOnly(STF_Path(STF_Path(STF_Root(), "modules"), id & ".docx"))
    STF_CollectSource source, card
    text = source.Content.Text: at = InStr(text, "{{")
    Do While at > 0
        finish = InStr(at + 2, text, "}}")
        If finish = 0 Then STF_Fail "Незакрытая переменная в типе " & id
        key = UCase$(Mid$(text, at + 2, finish - at - 2))
        If Not STF_ValidID(key) Then STF_Fail "Некорректная переменная в типе " & id
        If key <> "MODULES" And key <> "LICENSE_SCOPE" And key <> "AMOUNT_WORDS" Then
            If Not STF_Contains(keys, key) Then keys = keys & "," & key
        End If
        at = InStr(finish + 2, text, "{{")
    Loop
    source.Close wdDoNotSaveChanges: Set source = Nothing
    STF_NativeTypeKeys = keys
    Exit Function
Failed:
    message = Err.Description
    On Error Resume Next
    If Not source Is Nothing Then source.Close wdDoNotSaveChanges
    On Error GoTo 0
    If InStr(issue, message) = 0 Then issue = issue & vbCr & "Тип " & id & ": " & message
End Function
