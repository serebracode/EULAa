Option Explicit

Public Function STF_OpenReadOnly(ByVal file As String) As Document
    Dim previous As Long, message As String, opened As Document
    For Each opened In Documents
        If opened.FullName = file And Not opened.Saved Then STF_Fail "Сохраните изменения в открытом DOCX перед сборкой: " & file
    Next opened
    previous = Application.AutomationSecurity
    On Error GoTo Failed
    Application.AutomationSecurity = 3
    Set STF_OpenReadOnly = Documents.Open(FileName:=file, ReadOnly:=True, AddToRecentFiles:=False, Visible:=False)
    Application.AutomationSecurity = previous
    Exit Function
Failed:
    message = Err.Description
    Application.AutomationSecurity = previous
    STF_Fail "Не удалось прочитать DOCX: " & message
End Function

Public Sub STF_NewCard()
    Dim card As Document, table As Table, modules As Collection, item As Variant
    Dim keys As Variant, labels As Variant, defaults As Variant, i As Long, id As String, source As Document
    Dim root As String
    root = STF_Root()
    keys = Split("NUMBER|DATE|CURRENCY|AMOUNT|LICENSOR|LICENSEE|LICENSOR_REQUISITES|LICENSEE_REQUISITES", "|")
    labels = Split("Номер договора|Дата|Валюта|Сумма|Лицензиар|Лицензиат|Реквизиты лицензиара|Реквизиты лицензиата", "|")
    defaults = Array("", STF_NormalizeDate(Format$(Date, "yyyy-mm-dd")), "BYN", "0", "", "", "", "")
    Set modules = STF_Files(STF_Path(root, "modules"))
    Set card = Documents.Add
    card.Content.Text = "Карточка договора STF" & vbCr & "Заполните значения. Включите нужные модули словом ДА и задайте их порядок. Коды полей используются в шаблонах внутри двойных фигурных скобок. Юридические тексты редактируются в DOCX-шаблонах и модулях." & vbCr
    card.Paragraphs(1).Style = wdStyleTitle
    Set table = card.Tables.Add(card.Range(card.Content.End - 1, card.Content.End - 1), 9, 3)
    table.Cell(1, 1).Range.Text = "Поле": table.Cell(1, 2).Range.Text = "Значение": table.Cell(1, 3).Range.Text = "Код для шаблона"
    For i = 0 To 7
        table.Cell(i + 2, 1).Range.Text = labels(i)
        table.Cell(i + 2, 2).Range.Text = defaults(i)
        table.Cell(i + 2, 3).Range.Text = keys(i)
    Next i
    table.Rows(1).HeadingFormat = True
    table.Borders.Enable = True
    card.Range(card.Content.End - 1, card.Content.End - 1).InsertAfter vbCr & "Модули. Строки можно переставлять; приоритет задаёт столбец Порядок." & vbCr
    Set table = card.Tables.Add(card.Range(card.Content.End - 1, card.Content.End - 1), modules.Count + 1, 4)
    table.Cell(1, 1).Range.Text = "Код модуля": table.Cell(1, 2).Range.Text = "Название": table.Cell(1, 3).Range.Text = "Включить": table.Cell(1, 4).Range.Text = "Порядок"
    i = 1
    For Each item In modules
        i = i + 1
        id = Left$(CStr(item), Len(CStr(item)) - 5)
        Set source = STF_OpenReadOnly(STF_Path(STF_Path(root, "modules"), CStr(item)))
        table.Cell(i, 1).Range.Text = id
        table.Cell(i, 2).Range.Text = STF_Get(source, "module.title", id)
        table.Cell(i, 3).Range.Text = "НЕТ": table.Cell(i, 4).Range.Text = CStr(i - 1)
        source.Close wdDoNotSaveChanges
    Next item
    table.Rows(1).HeadingFormat = True
    table.Borders.Enable = True
    STF_Set card, "kind", "card"
    STF_Set card, "managed", "no"
    card.Activate
End Sub

Public Function STF_NormalizeDate(ByVal raw As String, Optional ByVal fieldLabel As String = "Дата") As String
    Dim parts As Variant, months As Variant, digits As String, text As String
    Dim dayText As String, monthText As String, yearText As String, i As Long
    Dim dayValue As Long, monthValue As Long, yearValue As Long, parsed As Date
    months = Split("января февраля марта апреля мая июня июля августа сентября октября ноября декабря", " ")
    text = LCase$(Trim$(Replace(raw, " ", " ")))
    Do While InStr(text, "  ") > 0
        text = Replace(text, "  ", " ")
    Loop
    If Len(text) = 10 And Mid$(text, 3, 1) = "." And Mid$(text, 6, 1) = "." Then
        dayText = Left$(text, 2): monthText = Mid$(text, 4, 2): yearText = Right$(text, 4)
    ElseIf Len(text) = 10 And Mid$(text, 5, 1) = "-" And Mid$(text, 8, 1) = "-" Then
        yearText = Left$(text, 4): monthText = Mid$(text, 6, 2): dayText = Right$(text, 2)
    Else
        parts = Split(text, " ")
        If UBound(parts) <> 3 Then GoTo BadDate
        If parts(3) <> "года" Then GoTo BadDate
        dayText = parts(0): yearText = parts(2)
        For i = 0 To 11
            If parts(1) = months(i) Then monthText = CStr(i + 1): Exit For
        Next i
    End If
    If Len(dayText) < 1 Or Len(dayText) > 2 Or Len(monthText) < 1 Or Len(monthText) > 2 Or Len(yearText) <> 4 Then GoTo BadDate
    digits = dayText & monthText & yearText
    For i = 1 To Len(digits)
        If InStr(1, "0123456789", Mid$(digits, i, 1), vbBinaryCompare) = 0 Then GoTo BadDate
    Next i
    dayValue = CLng(dayText): monthValue = CLng(monthText): yearValue = CLng(yearText)
    If yearValue < 100 Or monthValue < 1 Or monthValue > 12 Or dayValue < 1 Or dayValue > 31 Then GoTo BadDate
    On Error GoTo BadDate
    parsed = DateSerial(yearValue, monthValue, dayValue)
    On Error GoTo 0
    If Year(parsed) <> yearValue Or Month(parsed) <> monthValue Or Day(parsed) <> dayValue Then GoTo BadDate
    STF_NormalizeDate = CStr(dayValue) & " " & months(monthValue - 1) & " " & Format$(yearValue, "0000") & " года"
    Exit Function
BadDate:
    On Error GoTo 0
    STF_Fail fieldLabel & ": введите действительную дату, например 2 декабря 2016 года, 02.12.2016 или 2016-12-02."
End Function

Public Function STF_ReadFields(ByVal card As Document) As Collection
    Dim result As New Collection, keys As String, key As String, value As String, i As Long
    Dim whole As String, cents As String, amount As Currency, code As String, raw As String
    Dim required As Variant, item As Variant, dateText As String
    If STF_Get(card, "kind") <> "card" Or card.Tables.Count < 2 Then STF_Fail "Откройте карточку договора STF."
    If card.Tables(1).Columns.Count <> 3 Then STF_Fail "Карточка повреждена: в таблице реквизитов должно быть три столбца."
    For i = 2 To card.Tables(1).Rows.Count
        key = UCase$(STF_Cell(card.Tables(1).Cell(i, 3)))
        value = STF_Cell(card.Tables(1).Cell(i, 2))
        If key = "STF_KEYS" Or key = "MODULES" Then STF_Fail "Это имя поля зарезервировано надстройкой."
        If Not STF_ValidID(key) Then STF_Fail "Некорректный код поля в строке " & CStr(i)
        If STF_Contains(keys, key) Then STF_Fail "Повтор поля " & key
        result.Add value, key
        keys = keys & "," & key
    Next i
    required = Split("NUMBER|DATE|CURRENCY|AMOUNT|LICENSOR|LICENSEE|LICENSOR_REQUISITES|LICENSEE_REQUISITES", "|")
    For Each item In required
        If Not STF_Contains(keys, CStr(item)) Then STF_Fail "В карточке отсутствует поле " & CStr(item)
        If Len(Trim$(CStr(result(CStr(item))))) = 0 Then STF_Fail "Заполните поле " & CStr(item)
    Next item
    For Each item In Array("DATE", "INVOICE_DATE", "ACT_DATE")
        If STF_Contains(keys, CStr(item)) Then
            dateText = STF_NormalizeDate(CStr(result(CStr(item))), "Поле " & CStr(item))
            result.Remove CStr(item)
            result.Add dateText, CStr(item)
        End If
    Next item
    ' Old DOCX cards supplied only the noun after the fixed authority phrase.
    If Not STF_Contains(keys, "LICENSEE_PREAMBLE") Then
        result.Add CStr(result("LICENSEE")), "LICENSEE_PREAMBLE"
        keys = keys & ",LICENSEE_PREAMBLE"
    ElseIf Len(Trim$(CStr(result("LICENSEE_PREAMBLE")))) = 0 Then
        result.Remove "LICENSEE_PREAMBLE": result.Add CStr(result("LICENSEE")), "LICENSEE_PREAMBLE"
    End If
    If Not STF_Contains(keys, "LICENSEE_AUTHORITY") And STF_Contains(keys, "LICENSEE_BASIS") Then
        raw = CStr(result("LICENSEE_BASIS"))
        If Len(raw) > 0 And InStr(1, raw, "действующ", vbTextCompare) <> 1 Then raw = "действующего на основании " & raw
        result.Add raw, "LICENSEE_AUTHORITY"
        keys = keys & ",LICENSEE_AUTHORITY"
    End If
    code = UCase$(CStr(result("CURRENCY")))
    raw = CStr(result("AMOUNT"))
    amount = STF_ParseMoney(raw, whole, cents)
    If STF_Contains(keys, "AMOUNT_WORDS") Then result.Remove "AMOUNT_WORDS"
    result.Add STF_MoneyWords(raw, code), "AMOUNT_WORDS"
    result.Remove "CURRENCY": result.Add code, "CURRENCY"
    result.Remove "AMOUNT": result.Add whole & "," & cents, "AMOUNT"
    result.Add keys & ",AMOUNT_WORDS", "STF_KEYS"
    Set STF_ReadFields = result
    Exit Function
End Function

Public Function STF_Selected(ByVal card As Document) As Collection
    Dim result As New Collection, ids() As String, orders() As Long, count As Long, i As Long, j As Long
    Dim enabled As String, id As String, order As String, list As String, tempID As String, tempOrder As Long
    If card.Tables(2).Columns.Count <> 4 Then STF_Fail "Карточка повреждена: в таблице модулей должно быть четыре столбца."
    For i = 2 To card.Tables(2).Rows.Count
        enabled = UCase$(STF_Cell(card.Tables(2).Cell(i, 3)))
        If enabled = "ДА" Or enabled = "YES" Or enabled = "1" Then
            id = STF_Cell(card.Tables(2).Cell(i, 1))
            If Not STF_ValidID(id) Then STF_Fail "Некорректный код модуля."
            If STF_Contains(list, id) Then STF_Fail "Повтор выбранного модуля " & id
            order = STF_Cell(card.Tables(2).Cell(i, 4))
            If Len(order) = 0 Or Len(order) > 5 Or Not IsNumeric(order) Then STF_Fail "Порядок модулей: целое число от 1 до 99999."
            If CDbl(order) <> Fix(CDbl(order)) Or CLng(order) < 1 Then STF_Fail "Некорректный порядок модулей."
            count = count + 1: ReDim Preserve ids(1 To count): ReDim Preserve orders(1 To count)
            ids(count) = id: orders(count) = CLng(order): list = list & "," & id
        End If
    Next i
    For i = 1 To count
        For j = i + 1 To count
            If orders(j) = orders(i) Then STF_Fail "У выбранных модулей одинаковый порядок."
            If orders(j) < orders(i) Then
                tempID = ids(i): ids(i) = ids(j): ids(j) = tempID
                tempOrder = orders(i): orders(i) = orders(j): orders(j) = tempOrder
            End If
        Next j
        result.Add ids(i)
    Next i
    Set STF_Selected = result
End Function

Public Sub STF_ValidateModules(ByVal selected As Collection)
    Dim all As String, item As Variant, source As Document, file As String, rule As Variant, required As String, excluded As String, errorText As String
    For Each item In selected: all = all & "," & CStr(item): Next item
    For Each item In selected
        file = STF_Path(STF_Path(STF_Root(), "modules"), CStr(item) & ".docx")
        If Not STF_Exists(file) Then STF_Fail "Не найден модуль " & CStr(item)
        Set source = STF_OpenReadOnly(file)
        If Trim$(STF_Get(source, "module.id")) <> CStr(item) Then errorText = "Код внутри модуля не совпадает с именем файла: " & CStr(item)
        If Trim$(STF_Get(source, "module.active", "yes")) = "no" Then errorText = "Тип убран из активного портфеля: " & CStr(item)
        required = Trim$(STF_Get(source, "module.requires"))
        excluded = Trim$(STF_Get(source, "module.excludes"))
        If Len(Trim$(Replace(source.Content.Text, vbCr, ""))) = 0 Then errorText = "Пустой модуль " & CStr(item)
        source.Close wdDoNotSaveChanges
        For Each rule In Split(required, ",")
            If Len(Trim$(CStr(rule))) > 0 Then
                If Not STF_Contains(all, Trim$(CStr(rule))) Then errorText = CStr(item) & ": требуется модуль " & Trim$(CStr(rule))
            End If
        Next rule
        For Each rule In Split(excluded, ",")
            If Len(Trim$(CStr(rule))) > 0 Then
                If STF_Contains(all, Trim$(CStr(rule))) Then errorText = CStr(item) & ": несовместимость с " & Trim$(CStr(rule))
            End If
        Next rule
        If Len(errorText) > 0 Then STF_Fail errorText
    Next item
End Sub

Public Sub STF_ReplaceField(ByVal doc As Document, ByVal key As String, ByVal value As String)
    Dim story As Range, part As Range, search As Range, endpoint As Long
    For Each story In doc.StoryRanges
        Set part = story.Duplicate
        Do
            Set search = part.Duplicate
            Do While search.Find.Execute(FindText:="{{" & key & "}}", MatchCase:=False, MatchWildcards:=False, Forward:=True, Wrap:=wdFindStop, Format:=False, MatchWholeWord:=False)
                search.Text = Replace(value, vbLf, vbCr)
                endpoint = search.End
                If endpoint >= part.End Then Exit Do
                search.SetRange Start:=endpoint, End:=part.End
            Loop
            Set part = part.NextStoryRange
        Loop Until part Is Nothing
    Next story
End Sub

Public Sub STF_Unfilled(ByVal doc As Document)
    Dim story As Range, part As Range
    For Each story In doc.StoryRanges
        Set part = story.Duplicate
        Do
            If InStr(part.Text, "{{") > 0 Or InStr(part.Text, "}}") > 0 Then STF_Fail "В документе остались незаполненные поля. Найдите двойные фигурные скобки и проверьте имена переменных."
            Set part = part.NextStoryRange
        Loop Until part Is Nothing
    Next story
End Sub

Public Function STF_TemplateIssue(ByVal text As String, ByVal values As Collection, Optional ByVal templateCurrency As String = "", Optional ByVal fixedLicensor As String = "") As String
    Dim at As Long, finish As Long, key As String, value As String, missing As Boolean
    ' Validate every template slot before any draft file is created.
    If Len(templateCurrency) > 0 Then
        If StrComp(CStr(values("CURRENCY")), templateCurrency, vbTextCompare) <> 0 Then
            STF_TemplateIssue = "Шаблон рассчитан на " & templateCurrency & ". Выберите эту валюту или другой согласованный шаблон."
            Exit Function
        End If
    End If
    If Len(fixedLicensor) > 0 Then
        If Trim$(CStr(values("LICENSOR"))) <> fixedLicensor Then
            STF_TemplateIssue = "Лицензиар в карточке не совпадает с неизменяемым текстом шаблона."
            Exit Function
        End If
    End If
    at = InStr(1, text, "{{", vbBinaryCompare)
    Do While at > 0
        finish = InStr(at + 2, text, "}}", vbBinaryCompare)
        If finish = 0 Then
            STF_TemplateIssue = "В шаблоне есть незакрытое поле."
            Exit Function
        End If
        key = UCase$(Mid$(text, at + 2, finish - at - 2))
        If Not STF_ValidID(key) Then
            STF_TemplateIssue = "Некорректное поле: " & key
            Exit Function
        End If
        If key <> "MODULES" Then
            On Error Resume Next
            Err.Clear
            value = CStr(values(key))
            missing = (Err.Number <> 0)
            On Error GoTo 0
            If missing Or Len(Trim$(value)) = 0 Then
                STF_TemplateIssue = "Заполните поле карточки " & key & ". Если строки нет, добавьте её в первую таблицу карточки."
                Exit Function
            End If
        End If
        at = InStr(finish + 2, text, "{{", vbBinaryCompare)
    Loop
End Function

Public Sub STF_ValidateTemplates(ByVal values As Collection, Optional ByVal chosenContract As String = "")
    Dim contract As String, invoice As String, act As String, root As String
    Dim item As Variant, source As Document, errorText As String
    root = STF_Root()
    contract = STF_Path(STF_Path(root, "templates"), "contract.docx")
    invoice = STF_Path(STF_Path(root, "templates"), "invoice.docx")
    act = STF_Path(STF_Path(root, "templates"), "act.docx")
    If Len(chosenContract) > 0 Then contract = chosenContract
    For Each item In Array(contract, invoice, act)
        If Not STF_Exists(CStr(item)) Then STF_Fail "Импортируйте согласованный шаблон " & CStr(item)
        Set source = STF_OpenReadOnly(CStr(item))
        If Len(Trim$(Replace(source.Content.Text, vbCr, ""))) = 0 Then
            source.Close wdDoNotSaveChanges
            STF_Fail "Один из шаблонов пуст."
        End If
        errorText = STF_TemplateIssue(source.Content.Text, values, STF_Get(source, "currency"), STF_Get(source, "fixedLicensor"))
        source.Close wdDoNotSaveChanges
        If Len(errorText) > 0 Then STF_Fail errorText
    Next item
End Sub

Public Sub STF_Build(Optional ByVal silent As Boolean = False)
    STF_BuildCard ActiveDocument, silent
End Sub

Public Sub STF_BuildCard(ByVal card As Document, Optional ByVal silent As Boolean = False)
    Dim output As Document, values As Collection, selected As Collection
    Dim contract As String, invoice As String, act As String, draft As String, marker As Range, at As Long, before As Long
    Dim item As Variant, key As Variant, keys As String, file As String, source As Document, errorText As String
    If STF_VisualActive() Then
        STF_VisualBuild card
        Exit Sub
    End If
    Set values = STF_ReadFields(card)
    Set selected = STF_Selected(card)
    STF_ValidateModules selected
    contract = STF_Path(STF_Path(STF_Root(), "templates"), "contract.docx")
    invoice = STF_Path(STF_Path(STF_Root(), "templates"), "invoice.docx")
    act = STF_Path(STF_Path(STF_Root(), "templates"), "act.docx")
    contract = STF_ProfileContract(card)
    STF_ApplyProfileFields card, values
    STF_ValidateModuleFields selected, values
    STF_ValidateTemplates values, contract
    STF_Mkdir STF_Path(STF_Root(), "drafts")
    draft = STF_Path(STF_Path(STF_Root(), "drafts"), STF_NewID() & ".docx")
    Set output = STF_OpenReadOnly(contract)
    On Error GoTo Failed
    gSTFWriting = True
    output.SaveAs2 FileName:=draft, FileFormat:=wdFormatXMLDocument, AddToRecentFiles:=False
    STF_Set output, "managed", "no"
    STF_Set output, "id", STF_NewID()
    STF_Set output, "revision", ""
    STF_Set output, "kind", "document"
    gSTFWriting = False
    Set marker = output.Content.Duplicate
    If marker.Find.Execute(FindText:="{{MODULES}}", MatchCase:=False, MatchWildcards:=False, Wrap:=wdFindStop) Then
        marker.Text = "": at = marker.Start
        For Each item In selected
            Set marker = output.Range(at, at)
            before = output.Content.End
            marker.InsertFile FileName:=STF_Path(STF_Path(STF_Root(), "modules"), CStr(item) & ".docx")
            If STF_Get(card, "assembly.article3", "no") = "yes" Then
                STF_MarkInsertedRights output.Range(at, at + output.Content.End - before)
            End If
            at = at + output.Content.End - before
        Next item
    ElseIf selected.Count > 0 Then
        STF_Fail "В шаблоне договора нет поля {{MODULES}}. Добавьте его в согласованное место; автоматическая вставка в произвольное место запрещена."
    End If
    STF_NumberDocument output
    Set marker = output.Range(output.Content.End - 1, output.Content.End - 1)
    marker.InsertBreak wdSectionBreakNextPage
    Set marker = output.Range(output.Content.End - 1, output.Content.End - 1)
    marker.InsertFile FileName:=invoice
    Set marker = output.Range(output.Content.End - 1, output.Content.End - 1)
    marker.InsertBreak wdSectionBreakNextPage
    Set marker = output.Range(output.Content.End - 1, output.Content.End - 1)
    marker.InsertFile FileName:=act
    keys = values("STF_KEYS")
    For Each key In Split(keys, ",")
        If Len(CStr(key)) > 0 Then
            STF_ReplaceField output, CStr(key), CStr(values(CStr(key)))
            STF_Set output, "field." & CStr(key), CStr(values(CStr(key)))
        End If
    Next key
    STF_Unfilled output
    STF_FormatOutput output
    output.Save
    output.Windows(1).Visible = True
    output.Activate
    If Not silent Then MsgBox "Договор, счёт и акт собраны в одном DOCX. Проверьте текст и оформление в Word, затем сохраните в библиотеку.", vbInformation, "License Builder"
    Exit Sub
Failed:
    errorText = Err.Description
    gSTFWriting = False
    If Not output Is Nothing Then output.Close wdDoNotSaveChanges
    STF_Fail "Сборка остановлена: " & errorText & ". Исходные шаблоны не изменены."
End Sub

Public Sub STF_CheckActive()
    Dim values As Collection, selected As Collection
    If STF_Get(ActiveDocument, "kind") = "card" Then
        Set values = STF_ReadFields(ActiveDocument)
        Set selected = STF_Selected(ActiveDocument)
        STF_ValidateModules selected
        STF_ValidateModuleFields selected, values
        STF_ApplyProfileFields ActiveDocument, values
        STF_ValidateTemplates values, STF_ProfileContract(ActiveDocument)
    Else
        STF_Unfilled ActiveDocument
    End If
    MsgBox "Проверки заполнения и явно заданных связей пройдены. Юридический смысл условий автоматически не проверяется.", vbInformation, "Проверка STF"
End Sub

Public Sub STF_MarkParagraph(ByVal level As Long)
    Dim name As String, style As Style
    name = "STF Level " & CStr(level)
    On Error Resume Next
    Set style = ActiveDocument.Styles(name)
    On Error GoTo 0
    If style Is Nothing Then Set style = ActiveDocument.Styles.Add(Name:=name, Type:=wdStyleTypeParagraph)
    Selection.Range.Style = style
    STF_NumberDocument ActiveDocument
End Sub

Public Sub STF_NumberDocument(ByVal doc As Document)
    Dim list As ListTemplate, i As Long, p As Paragraph, name As String, started As Boolean, style As Style
    On Error Resume Next
    Set list = doc.ListTemplates("STF Articles")
    On Error GoTo 0
    If list Is Nothing Then Set list = doc.ListTemplates.Add(OutlineNumbered:=True, Name:="STF Articles")
    For i = 1 To 3
        name = "STF Level " & CStr(i)
        Set style = Nothing
        On Error Resume Next
        Set style = doc.Styles(name)
        On Error GoTo 0
        If style Is Nothing Then Set style = doc.Styles.Add(Name:=name, Type:=wdStyleTypeParagraph)
        With list.ListLevels(i)
            .NumberStyle = wdListNumberStyleArabic
            If i = 1 Then .NumberFormat = "%1."
            If i = 2 Then .NumberFormat = "%1.%2."
            If i = 3 Then .NumberFormat = "%1.%2.%3."
            .Font.Name = "Times New Roman"
            .Font.Size = 11
            .StartAt = 1
            .ResetOnHigher = i - 1
            .LinkedStyle = name
            .NumberPosition = CentimetersToPoints((i - 1) * 0.5)
            .TextPosition = CentimetersToPoints(i * 0.5)
        End With
    Next i
    For Each p In doc.Paragraphs
        name = CStr(p.Style)
        For i = 1 To 3
            If name = "STF Level " & CStr(i) Then
                p.Range.ListFormat.ApplyListTemplateWithLevel ListTemplate:=list, ContinuePreviousList:=started, ApplyTo:=wdListApplyToSelection, DefaultListBehavior:=wdWord10ListBehavior, ApplyLevel:=i
                started = True
                Exit For
            End If
        Next i
    Next p
End Sub

Public Sub STF_ValidateModuleFields(ByVal selected As Collection, ByVal values As Collection)
    Dim item As Variant, source As Document, issue As String
    For Each item In selected
        Set source = STF_OpenReadOnly(STF_Path(STF_Path(STF_Root(), "modules"), CStr(item) & ".docx"))
        issue = STF_TemplateIssue(source.Content.Text, values)
        source.Close wdDoNotSaveChanges
        If Len(issue) > 0 Then STF_Fail CStr(item) & ": " & issue
    Next item
End Sub

Public Sub STF_MarkInsertedRights(ByVal target As Range)
    Dim p As Paragraph, style As Style
    On Error Resume Next
    Set style = target.Document.Styles("STF Level 2")
    On Error GoTo 0
    If style Is Nothing Then Set style = target.Document.Styles.Add(Name:="STF Level 2", Type:=wdStyleTypeParagraph)
    For Each p In target.Paragraphs
        If p.Range.Start >= target.Start And p.Range.Start < target.End Then
            If Not p.Range.Information(wdWithInTable) Then
                If Len(Trim$(Replace(p.Range.Text, vbCr, ""))) > 0 And CStr(p.Style) <> "STF Level 3" Then p.Style = "STF Level 2"
            End If
        End If
    Next p
End Sub
