Option Explicit

Private Sub STF_Assert(ByVal condition As Boolean, ByVal message As String)
    If Not condition Then STF_Fail "Самопроверка: " & message
End Sub

Private Sub STF_ExpectMoneyError(ByVal value As String)
    Dim result As String, number As Long
    On Error Resume Next
    result = STF_MoneyWords(value, "BYN")
    number = Err.Number
    On Error GoTo 0
    STF_Assert number <> 0, "ошибочная сумма принята: " & value
End Sub

Private Sub STF_ExpectHeadError(ByVal text As String)
    Dim result As String, errorNumber As Long
    On Error Resume Next
    result = STF_ParseHead(text)
    errorNumber = Err.Number
    On Error GoTo 0
    STF_Assert errorNumber <> 0, "повреждённый указатель принят"
End Sub

Private Sub STF_ExpectDateError(ByVal text As String)
    Dim result As String, errorNumber As Long
    On Error Resume Next
    result = STF_NormalizeDate(text)
    errorNumber = Err.Number
    On Error GoTo 0
    STF_Assert errorNumber <> 0, "некорректная дата принята: " & text
End Sub

Public Sub STF_RunTests()
    Dim originalVisual As String
    Dim doc As Document, originalRoot As String, root As String, testRoot As String
    Dim whole As String, cents As String, amount As Currency, item As Variant, head As String, oldHead As String
    Dim errorNumber As Long, errorText As String, card As Document, selected As Collection, i As Long
    Dim stage As String, failureNumber As Long, fieldValues As Collection
    On Error GoTo Failed
    originalVisual = STF_VisualProfile()
    stage = "Суммы BYN/RUB и проверки кодов"
    STF_Assert STF_MoneyWords("21001,21", "BYN") = "двадцать одна тысяча один белорусский рубль 21 копейка", "BYN, тысячи и копейки"
    STF_Assert STF_MoneyWords("0.05", "RUB") = "ноль российских рублей 05 копеек", "ноль и копейки"
    STF_Assert STF_MoneyWords("12.12", "RUB") = "двенадцать российских рублей 12 копеек", "словоформы 12"
    STF_Assert STF_MoneyWords("2", "BYN") = "два белорусских рубля 00 копеек", "словоформы 2"
    STF_Assert InStr(STF_MoneyWords("999999999999,99", "RUB"), "миллиардов") > 0, "верхняя граница"
    amount = STF_ParseMoney("1.01", whole, cents)
    STF_Assert amount = 1.01@ And whole = "1" And cents = "01", "точность копеек"
    For Each item In Array("-1", "1.234", "NaN", "1e3", "1000000000000", "01", ".5", "1 000")
        STF_ExpectMoneyError CStr(item)
    Next item
    STF_Assert STF_Contains("web, desktop", "desktop"), "список зависимостей"
    STF_Assert Not STF_Contains("webapp", "web"), "точное сопоставление кодов"
    STF_Assert Not STF_ValidID("../escape"), "защита пути"
    STF_Assert STF_ValidID("web-v2_01"), "корректный код"
    STF_Assert Not STF_LibrarySource("unrelated-document.docx"), "посторонние документы не относятся к библиотеке"
    STF_Assert STF_LibrarySource(STF_Path(STF_Path(STF_ConfigRoot(), "modules"), "test.docx")), "модуль относится к библиотеке"
    stage = "Форматы даты и календарные границы"
    STF_Assert STF_NormalizeDate("2 декабря 2016 года") = "2 декабря 2016 года", "полная дата и сохранение года 2016"
    STF_Assert STF_NormalizeDate("02.12.2016") = "2 декабря 2016 года", "ДД.ММ.ГГГГ"
    STF_Assert STF_NormalizeDate("2016-12-02") = "2 декабря 2016 года", "совместимость ISO"
    STF_Assert STF_NormalizeDate("23.12.2026") = "23 декабря 2026 года", "двузначный день"
    STF_Assert STF_NormalizeDate("29.02.2024") = "29 февраля 2024 года", "високосный год"
    STF_ExpectDateError "29.02.2023"
    STF_ExpectDateError "31 апреля 2026 года"
    STF_ExpectDateError "2026-13-01"
    STF_ExpectDateError "02/12/2016"
    STF_ExpectDateError "02.12.16"
    stage = "Проверка полей реальных шаблонов"
    Set fieldValues = New Collection
    fieldValues.Add "BYN", "CURRENCY"
    fieldValues.Add "TEST LICENSOR", "LICENSOR"
    fieldValues.Add "", "EMPTY_FIELD"
    STF_Assert Len(STF_TemplateIssue("{{MISSING_FIELD}}", fieldValues)) > 0, "отсутствующее поле блокирует сборку"
    STF_Assert Len(STF_TemplateIssue("{{EMPTY_FIELD}}", fieldValues)) > 0, "пустое поле блокирует сборку"
    STF_Assert Len(STF_TemplateIssue("{{CURRENCY}}", fieldValues, "RUB")) > 0, "неподходящая валюта блокирует сборку"
    STF_Assert Len(STF_TemplateIssue("{{CURRENCY}}", fieldValues, "BYN", "OTHER")) > 0, "другой лицензиар блокирует сборку"
    STF_Assert Len(STF_TemplateIssue("{{CURRENCY}}", fieldValues, "BYN", "TEST LICENSOR")) = 0, "заполненное поле допускается"
    stage = "Разбор указателя редакции"
    STF_Assert STF_ParseHead("revision-01") = "revision-01", "HEAD без перевода строки"
    STF_Assert STF_ParseHead("revision-01" & vbLf) = "revision-01", "HEAD после Line Input"
    STF_Assert STF_ParseHead("revision-01" & vbCrLf) = "revision-01", "HEAD с CRLF"
    STF_ExpectHeadError ""
    STF_ExpectHeadError "revision-01" & vbLf & "revision-02"
    STF_ExpectHeadError "revision-01" & vbLf & vbLf
    STF_EditorClose
    originalRoot = GetSetting("STF License Builder", "Library", "Root", "")
    SaveSetting "STF License Builder", "Visual", "profile", ""
    stage = "Подготовка библиотеки: " & STF_ConfigRoot()
    root = STF_Root()
    stage = "Создание тестовой папки: " & root
    STF_Mkdir STF_Path(root, "tests")
    testRoot = STF_Path(STF_Path(root, "tests"), STF_NewID())
    STF_Mkdir testRoot
    STF_Mkdir testRoot
    STF_Assert STF_IsFolder(testRoot), "повторное создание существующей папки"
    SaveSetting "STF License Builder", "Library", "Root", testRoot
    stage = "Подпапки изолированной библиотеки: " & testRoot
    root = STF_Root()
    stage = "Создание тестового документа и подстановка полей"
    Set doc = Documents.Add
    doc.Content.Text = "TEST {{NUMBER}}" & vbCr & "TEST {{AMOUNT_WORDS}}"
    STF_ReplaceField doc, "NUMBER", "A^&B"
    STF_Assert InStr(doc.Content.Text, "A^&B") > 0, "буквальная подстановка без интерпретации ^&"
    STF_ReplaceField doc, "AMOUNT_WORDS", STF_MoneyWords("1.01", "BYN")
    STF_Unfilled doc
    stage = "Сохранение первой редакции: " & root
    STF_SaveLibrary doc
    stage = "Чтение HEAD первой редакции: " & root
    oldHead = STF_Head(STF_Get(doc, "id"))
    doc.Range(doc.Content.End - 1, doc.Content.End - 1).InsertAfter vbCr & "TEST SECOND REVISION"
    stage = "Сохранение второй редакции: " & root
    STF_SaveLibrary doc
    stage = "Чтение HEAD второй редакции: " & root
    head = STF_Head(STF_Get(doc, "id"))
    STF_Assert head <> oldHead, "новая редакция"
    STF_Assert STF_Exists(STF_Path(STF_Path(STF_Path(root, "documents"), STF_Get(doc, "id")), oldHead & ".docx")), "предыдущий DOCX сохранён"
    STF_Set doc, "revision", oldHead
    On Error Resume Next
    STF_SaveLibrary doc
    errorNumber = Err.Number
    On Error GoTo Failed
    STF_Assert errorNumber <> 0, "устаревшая редакция должна блокироваться"
    doc.Close wdDoNotSaveChanges
    Set doc = Nothing
    stage = "Создание тестовых шаблонов и модулей: " & root
    STF_TestFixture STF_Path(STF_Path(root, "templates"), "contract.docx"), "TEST CONTRACT {{NUMBER}}" & vbCr & "{{MODULES}}"
    STF_TestFixture STF_Path(STF_Path(root, "templates"), "invoice.docx"), "TEST INVOICE {{AMOUNT}} {{CURRENCY}}"
    STF_TestFixture STF_Path(STF_Path(root, "templates"), "act.docx"), "TEST ACT {{LICENSEE}}"
    STF_TestFixture STF_Path(STF_Path(root, "modules"), "m1.docx"), "TEST MODULE {{LICENSOR}}", "m1", "missing", ""
    Set selected = New Collection: selected.Add "m1"
    errorNumber = 0
    On Error Resume Next
    STF_ValidateModules selected
    errorNumber = Err.Number
    On Error GoTo Failed
    STF_Assert errorNumber <> 0, "нехватающая зависимость должна блокироваться"
    Set doc = Documents.Open(FileName:=STF_Path(STF_Path(root, "modules"), "m1.docx"), AddToRecentFiles:=False)
    STF_Set doc, "module.requires", ""
    doc.Save: doc.Close wdDoNotSaveChanges: Set doc = Nothing
    STF_TestFixture STF_Path(STF_Path(root, "modules"), "m2.docx"), "TEST MODULE TWO", "m2", "", "m1"
    selected.Add "m2"
    errorNumber = 0
    On Error Resume Next
    STF_ValidateModules selected
    errorNumber = Err.Number
    On Error GoTo Failed
    STF_Assert errorNumber <> 0, "несовместимые модули должны блокироваться"
    stage = "Создание карточки договора"
    STF_NewCard
    Set card = ActiveDocument
    card.Tables(1).Cell(2, 2).Range.Text = "TEST-01"
    card.Tables(1).Cell(3, 2).Range.Text = "2026-11-30"
    card.Tables(1).Cell(4, 2).Range.Text = "BYN"
    card.Tables(1).Cell(5, 2).Range.Text = "1.01"
    card.Tables(1).Cell(6, 2).Range.Text = "TEST A"
    card.Tables(1).Cell(7, 2).Range.Text = "TEST B"
    card.Tables(1).Cell(8, 2).Range.Text = "TEST BANK A"
    card.Tables(1).Cell(9, 2).Range.Text = "TEST BANK B"
    For i = 2 To card.Tables(2).Rows.Count
        If STF_Cell(card.Tables(2).Cell(i, 1)) = "m1" Then card.Tables(2).Cell(i, 3).Range.Text = "ДА"
    Next i
    stage = "Сборка договора, счёта и акта"
    STF_Build True
    Set doc = ActiveDocument
    STF_Assert doc.Content.Font.Size = 11, "шрифт собранного документа 11 pt"
    STF_Assert doc.Windows(1).Visible, "окно собранного DOCX должно быть видно"
    STF_Assert doc.Sections.Count = 3, "договор, счёт и акт должны образовать три секции"
    STF_Assert InStr(doc.Content.Text, "TEST CONTRACT TEST-01") > 0, "номер договора"
    STF_Assert InStr(doc.Content.Text, "TEST MODULE TEST A") > 0, "вставка модуля и лицензиара"
    STF_Assert InStr(doc.Content.Text, "TEST INVOICE 1,01 BYN") > 0, "счёт и валюта"
    STF_Assert InStr(doc.Content.Text, "TEST ACT TEST B") > 0, "акт"
    STF_Unfilled doc
    doc.Paragraphs(1).Range.Style = "STF Level 1"
    doc.Paragraphs(2).Range.Style = "STF Level 2"
    stage = "Нумерация документа"
    STF_NumberDocument doc
    STF_Assert doc.Paragraphs(1).Range.ListFormat.ListString = "1.", "номер статьи"
    STF_Assert doc.Paragraphs(2).Range.ListFormat.ListString = "1.1.", "номер пункта"
    doc.Close wdDoNotSaveChanges: Set doc = Nothing
    card.Close wdDoNotSaveChanges: Set card = Nothing
    stage = "Встроенная карточка: сохранение и восстановление"
    Set card = STF_EditorCard()
    STF_EditorPut "NUMBER", "EDITOR-PERSIST"
    STF_EditorPut "LICENSEE", "TEST COMPANY"
    STF_EditorPut "LICENSEE_AUTHORITY", "действующей на основании доверенности"
    STF_EditorClose
    Set card = STF_EditorCard()
    STF_Assert InStr(card.Content.Text, "EDITOR-PERSIST") > 0, "восстановление данных формы"
    STF_Assert InStr(card.Content.Text, "действующей на основании доверенности") > 0, "полная фраза основания сохранена"
    stage = "Пользовательские типы статьи 3 и поля"
    STF_TestFixture STF_Path(STF_Path(root, "modules"), "m3.docx"), "TYPE ONE {{DOMAIN}}", "m3"
    STF_TestFixture STF_Path(STF_Path(root, "modules"), "m4.docx"), "TYPE TWO", "m4"
    STF_TestFixture STF_Path(STF_Path(root, "templates"), "contract-common.docx"), "COMMON {{LICENSE_SCOPE}}" & vbCr & "{{MODULES}}"
    STF_RefreshTypes
    For i = 2 To card.Tables(2).Rows.Count
        head = STF_Cell(card.Tables(2).Cell(i, 1))
        If head = "m3" Or head = "m4" Then card.Tables(2).Cell(i, 3).Range.Text = "ДА"
    Next i
    Set selected = STF_Selected(card)
    STF_Assert selected.Count = 2, "несколько пользовательских типов выбираются вместе"
    STF_CollectFields
    STF_Assert InStr(card.Content.Text, "DOMAIN") > 0, "поле из выбранного типа добавлено автоматически"
    STF_EditorPut "DOMAIN", "example.invalid"
    STF_EditorPut "AMOUNT", "1.01"
    STF_EditorPut "LICENSEE_REQUISITES", "TEST BANK"
    STF_BuildCard card, True
    Set doc = ActiveDocument
    STF_Assert InStr(doc.Content.Text, "TYPE ONE example.invalid") > 0, "первый пользовательский блок и его поле"
    STF_Assert InStr(doc.Content.Text, "TYPE TWO") > 0, "второй пользовательский блок"
    STF_Assert doc.Content.Font.Size = 11, "единый размер шрифта пользовательской сборки"
    doc.Close wdDoNotSaveChanges: Set doc = Nothing
    stage = "Визуальные поля и связанные повторения"
    STF_VisualSelfTest testRoot
    stage = "Загрузка вертикальной формы и динамических полей"
    STF_Assert STF_UnhexText(STF_HexText("Беларусь" & vbCr & "BYN" & vbTab & "RUB")) = "Беларусь" & vbCr & "BYN" & vbTab & "RUB", "обмен нативного окна"
    Load LicenseBuilderForm
    LicenseBuilderForm.RefreshEditor
    LicenseBuilderForm.VerifyPages
    STF_Assert LicenseBuilderForm.Width >= 460, "ширина формы"
    STF_Assert LicenseBuilderForm.Height <= 500, "высота формы"
    Unload LicenseBuilderForm
    STF_EditorClose
    Set card = Nothing
    SaveSetting "STF License Builder", "Library", "Root", originalRoot
    SaveSetting "STF License Builder", "Visual", "profile", originalVisual
    MsgBox "Самопроверка пройдена. Проверены суммы, подстановка полей, коды, сохранение редакций и отказ при конфликте. Проверены также связи модулей, сборка трёх секций и нумерация. Тестовые DOCX оставлены в " & testRoot & vbCr & "Проверьте отдельно реальную сборку договора, счёта и акта, нумерацию и GitHub.", vbInformation, "License Builder"
    Exit Sub
Failed:
    failureNumber = Err.Number
    errorText = Err.Description
    gSTFWriting = False
    On Error Resume Next
    Unload LicenseBuilderForm
    If Not doc Is Nothing Then doc.Close wdDoNotSaveChanges
    If Not card Is Nothing Then card.Close wdDoNotSaveChanges
    STF_EditorClose
    If Len(testRoot) > 0 Then SaveSetting "STF License Builder", "Library", "Root", originalRoot
    SaveSetting "STF License Builder", "Visual", "profile", originalVisual
    On Error GoTo 0
    MsgBox "Самопроверка не пройдена." & vbCr & "Этап: " & stage & vbCr & "Ошибка " & CStr(failureNumber) & ": " & errorText, vbExclamation, "License Builder"
End Sub

Private Sub STF_TestFixture(ByVal file As String, ByVal text As String, Optional ByVal moduleID As String = "", Optional ByVal required As String = "", Optional ByVal excluded As String = "")
    Dim fixture As Document
    Set fixture = Documents.Add
    fixture.Content.Text = text
    STF_Set fixture, "managed", "no"
    If Len(moduleID) > 0 Then
        STF_Set fixture, "module.id", moduleID
        STF_Set fixture, "module.title", moduleID
        STF_Set fixture, "module.requires", required
        STF_Set fixture, "module.excludes", excluded
    End If
    fixture.SaveAs2 FileName:=file, FileFormat:=wdFormatXMLDocument, AddToRecentFiles:=False
    fixture.Close wdDoNotSaveChanges
End Sub
