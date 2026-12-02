Option Explicit

Public Function STF_ConfigRoot() As String
    Dim root As String
    root = GetSetting("STF License Builder", "Library", "Root", "")
    If Len(root) = 0 Then
#If Mac Then
        root = Environ$("HOME") & "/Documents/STFLicenseBuilder"
#Else
        root = Environ$("USERPROFILE") & "\Documents\STFLicenseBuilder"
#End If
    End If
    STF_ConfigRoot = root
End Function

Public Function STF_Root() As String
    Dim root As String
    root = STF_ConfigRoot()
    STF_Mkdir root
    STF_Mkdir STF_Path(root, "templates")
    STF_Mkdir STF_Path(root, "modules")
    STF_Mkdir STF_Path(root, "documents")
    STF_Mkdir STF_Path(root, "incoming")
    STF_Mkdir STF_Path(root, "conflicts")
    STF_Root = root
End Function

Public Function STF_Path(ByVal parent As String, ByVal child As String) As String
#If Mac Then
    STF_Path = parent & "/" & child
#Else
    STF_Path = parent & "\" & child
#End If
End Function

Public Function STF_IsFolder(ByVal path As String) As Boolean
    Dim attributes As Long, errorNumber As Long, errorText As String
    On Error GoTo Failed
    attributes = GetAttr(path)
    STF_IsFolder = ((attributes And vbDirectory) = vbDirectory)
    Exit Function
Failed:
    errorNumber = Err.Number: errorText = Err.Description
    If errorNumber = 53 Or errorNumber = 76 Then Exit Function
    Err.Raise errorNumber, "License Builder", "Проверка папки: " & path & vbCr & errorText
End Function

Public Sub STF_Mkdir(ByVal path As String)
    Dim errorNumber As Long, errorText As String
    If STF_IsFolder(path) Then Exit Sub
    On Error GoTo Failed
    MkDir path
    Exit Sub
Failed:
    errorNumber = Err.Number: errorText = Err.Description
    Err.Raise errorNumber, "License Builder", "Создание папки: " & path & vbCr & errorText
End Sub

Public Function STF_Exists(ByVal path As String) As Boolean
    STF_Exists = (Len(Dir$(path)) > 0)
End Function

Public Function STF_Setting(ByVal key As String, Optional ByVal fallback As String = "") As String
    STF_Setting = GetSetting("STF License Builder", "Sync", key, fallback)
End Function

Public Sub STF_ChooseRoot()
    Dim folder As String, probe As String, created As Boolean, message As String
    On Error GoTo Failed
#If Mac Then
    folder = AppleScriptTask("STFSync.scpt", "pickLibraryFolder", "")
    If Left$(folder, 6) = "ERROR:" Then STF_Fail Mid$(folder, 7)
#Else
    Dim picker As Object
    Set picker = Application.FileDialog(4)
    picker.Title = "Папка локальной библиотеки"
    If picker.Show <> -1 Then Exit Sub
    folder = picker.SelectedItems(1)
#End If
    If Len(folder) = 0 Then Exit Sub
    ' Save the setting only after Word itself has confirmed write access.
    probe = STF_Path(folder, "STF-access-" & STF_NewID() & ".tmp")
    If STF_Exists(probe) Then STF_Fail "Имя проверочного файла занято. Повторите выбор папки."
    STF_WriteText probe, "License Builder access check"
    created = True
    Kill probe
    created = False
    SaveSetting "STF License Builder", "Library", "Root", folder
    MsgBox "Папка выбрана. Существующие документы автоматически не перемещаются.", vbInformation, "License Builder"
    Exit Sub
Failed:
    message = Err.Description
    On Error Resume Next
    If created Then Kill probe
    On Error GoTo 0
    STF_Fail "Папка библиотеки не изменена: " & message
End Sub

Public Function STF_PickDocx(ByVal title As String, Optional ByVal initial As String = "") As String
#If Mac Then
    Dim file As String, candidates As Variant
    file = AppleScriptTask("STFSync.scpt", "pickDocx", title & vbTab & initial)
    If Len(file) = 0 Then Exit Function
    If Left$(file, 6) = "ERROR:" Then STF_Fail Mid$(file, 7)
    If LCase$(Right$(file, 5)) <> ".docx" Then STF_Fail "Выберите документ в формате DOCX."
    candidates = Array(file)
    If Not GrantAccessToMultipleFiles(candidates) Then Exit Function
    STF_PickDocx = file
#Else
    Dim picker As Object
    Set picker = Application.FileDialog(3)
    picker.Title = title
    picker.AllowMultiSelect = False
    picker.Filters.Clear
    picker.Filters.Add "Документ Word", "*.docx"
    If Len(initial) > 0 Then picker.InitialFileName = initial
    If picker.Show = -1 Then STF_PickDocx = picker.SelectedItems(1)
#End If
End Function

Public Function STF_TextFile(ByVal path As String) As String
    Dim handle As Integer, line As String, text As String
    If Not STF_Exists(path) Then Exit Function
    handle = FreeFile
    On Error GoTo Failed
    Open path For Input As #handle
    Do While Not EOF(handle)
        Line Input #handle, line
        text = text & line & vbLf
    Loop
    Close #handle
    STF_TextFile = text
    Exit Function
Failed:
    Close #handle
    Err.Raise Err.Number, Err.Source, Err.Description
End Function

Public Sub STF_WriteText(ByVal path As String, ByVal text As String)
    Dim handle As Integer
    handle = FreeFile
    On Error GoTo Failed
    Open path For Output As #handle
    Print #handle, text;
    Close #handle
    Exit Sub
Failed:
    Close #handle
    Err.Raise Err.Number, Err.Source, Err.Description
End Sub

Public Function STF_ParseHead(ByVal text As String) As String
    ' TextFile appends LF after Line Input, even if the stored file has no newline.
    text = Replace(text, vbCrLf, vbLf)
    If Right$(text, 1) = vbLf Then text = Left$(text, Len(text) - 1)
    text = Trim$(text)
    If Not STF_ValidID(text) Then STF_Fail "Повреждён указатель редакции. Откройте предыдущий DOCX из папки документа."
    STF_ParseHead = text
End Function

Public Function STF_Head(ByVal id As String) As String
    If Not STF_ValidID(id) Then STF_Fail "Некорректный код документа."
    Dim folder As String, target As String
    folder = STF_Path(STF_Path(STF_Root(), "documents"), id)
    If Not STF_IsFolder(folder) Then Exit Function
    target = STF_Path(folder, "HEAD")
    If Not STF_Exists(target) Then
        target = STF_Path(folder, "HEAD.previous")
        If Not STF_Exists(target) Then Exit Function
    End If
    STF_Head = STF_ParseHead(STF_TextFile(target))
End Function

Public Sub STF_PublishHead(ByVal folder As String, ByVal revision As String)
    Dim target As String, temp As String, previous As String
    target = STF_Path(folder, "HEAD")
    temp = STF_Path(folder, "HEAD-" & revision & ".tmp")
    previous = STF_Path(folder, "HEAD.previous")
    STF_WriteText temp, revision
    If STF_Exists(previous) Then Kill previous
    If STF_Exists(target) Then Name target As previous
    On Error GoTo Failed
    Name temp As target
    Exit Sub
Failed:
    If Not STF_Exists(target) And STF_Exists(previous) Then Name previous As target
    STF_Fail "Не удалось зафиксировать редакцию. DOCX и предыдущая редакция сохранены."
End Sub

Public Sub STF_SaveLibrary(ByVal doc As Document)
    Dim id As String, revision As String, expected As String, current As String
    Dim folder As String, target As String, oldManaged As String, errorText As String
    If gSTFWriting Then Exit Sub
    id = STF_Get(doc, "id")
    If Len(Trim$(id)) = 0 Then id = STF_NewID()
    If Not STF_ValidID(id) Then STF_Fail "Некорректный код документа."
    current = STF_Head(id)
    expected = Trim$(STF_Get(doc, "revision"))
    If current <> expected Then STF_Fail "Конфликт редакций: в библиотеке уже есть другая версия. Откройте актуальную из библиотеки или восстановите эту редакцию отдельным действием."
    folder = STF_Path(STF_Path(STF_Root(), "documents"), id)
    STF_Mkdir folder
    revision = STF_NewID()
    target = STF_Path(folder, revision & ".docx")
    If STF_Exists(target) Then STF_Fail "Имя редакции уже занято. Повторите сохранение."
    oldManaged = STF_Get(doc, "managed")
    gSTFWriting = True
    On Error GoTo Failed
    STF_Set doc, "id", id
    STF_Set doc, "managed", "yes"
    STF_Set doc, "revision", revision
    doc.SaveAs2 FileName:=target, FileFormat:=wdFormatXMLDocument, AddToRecentFiles:=False
    STF_PublishHead folder, revision
    gSTFWriting = False
    Application.StatusBar = "STF: сохранена новая редакция DOCX"
    Exit Sub
Failed:
    errorText = Err.Description
    gSTFWriting = False
    STF_Set doc, "managed", oldManaged
    STF_Set doc, "revision", expected
    STF_Fail "Не удалось сохранить: " & errorText & ". Предыдущие редакции не удалены."
End Sub

Public Function STF_Files(ByVal folder As String, Optional ByVal pattern As String = "*.docx") As Collection
    Dim result As New Collection, names() As String, count As Long, file As String, i As Long, j As Long, swap As String
    file = Dir$(STF_Path(folder, pattern))
    Do While Len(file) > 0
        count = count + 1: ReDim Preserve names(1 To count): names(count) = file
        file = Dir$()
    Loop
    For i = 1 To count
        For j = i + 1 To count
            If StrComp(names(i), names(j), vbTextCompare) > 0 Then swap = names(i): names(i) = names(j): names(j) = swap
        Next j
        result.Add names(i)
    Next i
    Set STF_Files = result
End Function

Public Sub STF_Library()
    Dim report As Document, ids As New Collection, id As String, item As Variant, head As String, file As String, r As Range
    Dim root As String, folder As String
    root = STF_Root(): folder = STF_Path(root, "documents")
    id = Dir$(STF_Path(folder, "*"), vbDirectory)
    Do While Len(id) > 0
        If id <> "." And id <> ".." And STF_ValidID(id) Then ids.Add id
        id = Dir$()
    Loop
    Set report = Documents.Add
    report.Content.Text = "Локальная библиотека STF" & vbCr & "Последние сохранённые редакции. Открывайте договоры по ссылкам ниже. Для резервного копирования сохраните всю папку библиотеки." & vbCr & root & vbCr
    report.Paragraphs(1).Style = wdStyleTitle
    For Each item In ids
        head = STF_Head(CStr(item))
        If Len(head) > 0 Then
            file = STF_Path(STF_Path(folder, CStr(item)), head & ".docx")
            Set r = report.Range(report.Content.End - 1, report.Content.End - 1)
            report.Hyperlinks.Add Anchor:=r, Address:=file, TextToDisplay:=CStr(item) & " / " & head
            report.Range(report.Content.End - 1, report.Content.End - 1).InsertAfter vbCr
        End If
    Next item
    report.Range(report.Content.End - 1, report.Content.End - 1).InsertAfter vbCr & "Шаблоны и модули — редактируются в Word" & vbCr
    For Each item In Array("contract", "invoice", "act")
        file = STF_Path(STF_Path(root, "templates"), CStr(item) & ".docx")
        If STF_Exists(file) Then
            Set r = report.Range(report.Content.End - 1, report.Content.End - 1)
            report.Hyperlinks.Add Anchor:=r, Address:=file, TextToDisplay:="Шаблон " & CStr(item)
            report.Range(report.Content.End - 1, report.Content.End - 1).InsertAfter vbCr
        End If
    Next item
    For Each item In STF_Files(STF_Path(root, "modules"))
        file = STF_Path(STF_Path(root, "modules"), CStr(item))
        Set r = report.Range(report.Content.End - 1, report.Content.End - 1)
        report.Hyperlinks.Add Anchor:=r, Address:=file, TextToDisplay:="Модуль " & CStr(item)
        report.Range(report.Content.End - 1, report.Content.End - 1).InsertAfter vbCr
    Next item
    report.Saved = True
End Sub

Public Sub STF_Restore()
    Dim file As String, doc As Document, id As String
    file = STF_PickDocx("Выберите архивную редакцию для восстановления", STF_Path(STF_Root(), "documents"))
    If Len(file) = 0 Then Exit Sub
    If MsgBox("Создать новую актуальную редакцию из выбранного DOCX? Все предыдущие редакции останутся в библиотеке.", vbYesNo + vbQuestion, "Восстановление") <> vbYes Then Exit Sub
    Set doc = Documents.Open(FileName:=file, ReadOnly:=False, AddToRecentFiles:=False)
    id = STF_Get(doc, "id")
    If Not STF_ValidID(id) Then STF_Fail "В этом документе нет корректного кода STF."
    STF_Set doc, "revision", STF_Head(id)
    STF_SaveLibrary doc
End Sub

Public Sub STF_ImportTemplate(ByVal role As String)
    Dim file As String, target As String, old As String
    If role <> "contract" And role <> "invoice" And role <> "act" Then STF_Fail "Неизвестный тип шаблона."
    file = STF_PickDocx("Выберите согласованный DOCX: " & role)
    If Len(file) = 0 Then Exit Sub
    target = STF_Path(STF_Path(STF_Root(), "templates"), role & ".docx")
    If file = target Then Exit Sub
    If STF_Exists(target) Then
        If MsgBox("Заменить шаблон? Предыдущий будет сохранён рядом отдельной копией.", vbYesNo + vbQuestion, "Шаблон") <> vbYes Then Exit Sub
        old = STF_Path(STF_Path(STF_Root(), "templates"), role & "-" & STF_NewID() & ".docx")
        FileCopy target, old
        Kill target
    End If
    FileCopy file, target
    Documents.Open FileName:=target, AddToRecentFiles:=False
End Sub

Public Sub STF_ImportModule()
    Dim file As String, id As String, target As String, doc As Document
    file = STF_PickDocx("Выберите DOCX с согласованным текстом модуля")
    If Len(file) = 0 Then Exit Sub
    id = LCase$(Trim$(InputBox("Код модуля: например web или desktop. Только латинские буквы, цифры, - и _. Код должен быть уникальным.", "Модуль")))
    If Len(id) = 0 Then Exit Sub
    If Not STF_ValidID(id) Then STF_Fail "Некорректный код модуля."
    target = STF_Path(STF_Path(STF_Root(), "modules"), id & ".docx")
    If STF_Exists(target) Then STF_Fail "Такой модуль уже есть. Откройте его в Word для редактирования или выберите другой код."
    FileCopy file, target
    Set doc = Documents.Open(FileName:=target, AddToRecentFiles:=False)
    STF_Set doc, "module.id", id
    STF_Set doc, "module.title", id
    STF_Set doc, "managed", "no"
    STF_ModuleRules
    STF_RefreshTypes
    If Not gSTFRibbon Is Nothing Then gSTFRibbon.Invalidate
End Sub

Public Sub STF_ModuleRules()
    Dim doc As Document, id As String, title As String, required As String, excluded As String
    Set doc = ActiveDocument
    id = Trim$(STF_Get(doc, "module.id"))
    If Not STF_ValidID(id) Then STF_Fail "Сначала импортируйте этот DOCX как модуль."
    title = InputBox("Название модуля", "Модуль " & id, STF_Get(doc, "module.title", id))
    If Len(title) = 0 Then Exit Sub
    required = InputBox("Коды обязательных модулей через запятую. Пусто — нет зависимостей.", "Требования", Trim$(STF_Get(doc, "module.requires")))
    excluded = InputBox("Коды несовместимых модулей через запятую. Пусто — нет ограничений.", "Несовместимость", Trim$(STF_Get(doc, "module.excludes")))
    If Len(Trim$(required)) = 0 And Len(Trim$(STF_Get(doc, "module.requires"))) > 0 Then
        If MsgBox("Очистить существующий список обязательных модулей?", vbYesNo + vbQuestion + vbDefaultButton2, "Связи модуля") <> vbYes Then Exit Sub
    End If
    If Len(Trim$(excluded)) = 0 And Len(Trim$(STF_Get(doc, "module.excludes"))) > 0 Then
        If MsgBox("Очистить существующий список несовместимых модулей?", vbYesNo + vbQuestion + vbDefaultButton2, "Связи модуля") <> vbYes Then Exit Sub
    End If
    STF_Set doc, "module.title", title
    STF_Set doc, "module.requires", Trim$(required)
    STF_Set doc, "module.excludes", Trim$(excluded)
    doc.Save
End Sub

Public Function STF_LibrarySource(ByVal file As String) As Boolean
    Dim prefix As String
    prefix = STF_Path(STF_Path(STF_ConfigRoot(), "templates"), "")
    If StrComp(Left$(file, Len(prefix)), prefix, vbTextCompare) = 0 Then STF_LibrarySource = True: Exit Function
    prefix = STF_Path(STF_Path(STF_ConfigRoot(), "modules"), "")
    STF_LibrarySource = (StrComp(Left$(file, Len(prefix)), prefix, vbTextCompare) = 0)
End Function
