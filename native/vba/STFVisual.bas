Option Explicit

Public Function STF_VisualActive() As Boolean
    STF_VisualActive = (Len(GetSetting("STF License Builder", "Visual", "profile", "")) > 0)
End Function

Public Function STF_VisualProfile() As String
    STF_VisualProfile = GetSetting("STF License Builder", "Visual", "profile", "")
End Function

Public Function STF_VisualPath(ByVal role As String) As String
    STF_VisualPath = STF_Path(STF_Path(STF_Root(), "templates"), "visual-" & role & ".docx")
End Function

Private Function VF_ID() As String
    VF_ID = Replace(STF_NewID(), "-", "_")
End Function

Private Function VF_List(ByVal doc As Document) As Variant
    VF_List = Split(Trim$(STF_Get(doc, "visual.marks")), ",")
End Function

Public Function STF_VisualRange(ByVal doc As Document, ByVal id As String) As Range
    Dim control As Object, name As String
    On Error Resume Next
    For Each control In doc.ContentControls
        If control.Tag = "LBV_" & id Then
            Set STF_VisualRange = control.Range.Duplicate
            Exit Function
        End If
    Next control
    name = STF_Get(doc, "visual.anchor." & id)
    If doc.Bookmarks.Exists(name) Then Set STF_VisualRange = doc.Bookmarks(name).Range.Duplicate
    On Error GoTo 0
End Function

Private Function VF_WorkingRange() As Range
    Dim doc As Document, copy As Document, target As String, first As Long, last As Long
    If Selection.StoryType <> wdMainTextStory Then STF_Fail "Пока разметка поддерживается в основном тексте и таблицах, без колонтитулов."
    Set doc = ActiveDocument
    first = Selection.Start: last = Selection.End
    If LCase$(Right$(doc.Name, 5)) <> ".docx" Or Len(doc.Path) = 0 Or Not doc.Saved Then STF_Fail "Сначала сохраните документ как DOCX, затем повторите команду. Исходник не изменён."
    If STF_Get(doc, "visual.design") <> "yes" Or doc.ReadOnly Then
        target = STF_Path(STF_Path(STF_Root(), "templates"), "design-" & VF_ID() & ".docx")
        FileCopy doc.FullName, target
        Set copy = Documents.Open(FileName:=target, AddToRecentFiles:=False)
        STF_Set copy, "visual.design", "yes": STF_Set copy, "managed", "no"
        Set doc = copy
    End If
    doc.Activate
    Set VF_WorkingRange = doc.Range(first, last)
End Function

Private Sub VF_Name(ByVal title As String)
    If Len(title) > 100 Or InStr(title, vbCr) > 0 Or InStr(title, vbLf) > 0 Or InStr(title, vbTab) > 0 Then STF_Fail "Название: одна строка, до 100 символов."
End Sub

Private Sub VF_Define(ByVal doc As Document, ByVal key As String, ByVal title As String)
    STF_Set doc, "fieldLabel." & key, title
    STF_Set doc, "fieldDefault." & key, ""
End Sub

Private Sub VF_Catalogue(ByVal key As String, ByVal title As String)
    Dim card As Document, i As Long
    Set card = STF_EditorCard()
    For i = 2 To card.Tables(1).Rows.Count
        If STF_Cell(card.Tables(1).Cell(i, 3)) = key Then Exit Sub
    Next i
    card.Tables(1).Rows.Add
    i = card.Tables(1).Rows.Count
    card.Tables(1).Cell(i, 1).Range.Text = title
    card.Tables(1).Cell(i, 3).Range.Text = key
    card.Save
End Sub

Private Sub VF_CheckNew(ByVal doc As Document, ByVal target As Range, ByVal kind As String)
    Dim item As Variant, old As Range, other As String
    For Each item In VF_List(doc)
        If Len(CStr(item)) > 0 Then
            Set old = STF_VisualRange(doc, CStr(item))
            If old Is Nothing Then STF_Fail "В документе потеряна ранее назначенная область. Проверьте разметку перед добавлением."
            other = STF_Get(doc, "visual.kind." & CStr(item))
            If kind = "z" And other = "z" Then STF_Fail "Место вставки уже назначено. Сначала уберите прежнее назначение."
            If target.Start < old.End And target.End > old.Start Then
                If kind = other Or kind = "z" Or other = "z" Then STF_Fail "Области пересекаются. Выберите отдельный фрагмент."
                If kind = "f" And other = "b" Then
                    If target.Start < old.Start Or target.End > old.End Then STF_Fail "Поле должно целиком находиться внутри блока."
                End If
                If kind = "b" And other = "f" Then
                    If old.Start < target.Start Or old.End > target.End Then STF_Fail "Блок не должен разрезать поле."
                End If
            End If
        End If
        Set old = Nothing
    Next item
End Sub

Private Sub VF_Mark(ByVal target As Range, ByVal kind As String, ByVal ref As String, ByVal title As String, Optional ByVal reveal As Boolean = True)
    Dim doc As Document, id As String, name As String, control As Object, marks As String
    Set doc = target.Document
    VF_CheckNew doc, target, kind
    id = VF_ID(): name = "LBV" & Right$(id, 35)
    On Error Resume Next
    Set control = doc.ContentControls.Add(0, target)
    If Not control Is Nothing Then
        control.Tag = "LBV_" & id: control.Title = title
        If kind = "z" Then control.SetPlaceholderText , , "Объём прав"
        Set target = control.Range.Duplicate
    End If
    On Error GoTo 0
    If control Is Nothing And kind = "z" Then target.Text = "Объём прав"
    doc.Bookmarks.Add Name:=name, Range:=target
    STF_Set doc, "visual.kind." & id, kind
    STF_Set doc, "visual.ref." & id, ref
    STF_Set doc, "visual.title." & id, title
    STF_Set doc, "visual.anchor." & id, name
    marks = Trim$(STF_Get(doc, "visual.marks"))
    If Len(marks) > 0 Then marks = marks & ","
    STF_Set doc, "visual.marks", marks & id
    If kind = "b" Then STF_Set doc, "visual.block.active." & ref, "yes"
    doc.Save
    If reveal Then target.Select
    On Error Resume Next
    If reveal Then ActiveWindow.View.ShowBookmarks = True
    On Error GoTo 0
End Sub

Public Sub STF_VisualField()
    STF_OpenTagManager
End Sub

Public Sub STF_VisualLink()
    STF_OpenTagManager
End Sub

Public Sub STF_VisualBlock()
    STF_OpenTagManager
End Sub

Public Sub STF_VisualZone()
    Dim target As Range
    If Selection.Start <> Selection.End Or Len(Trim$(Replace(Selection.Paragraphs(1).Range.Text, vbCr, ""))) > 0 Then STF_Fail "Поставьте курсор в пустой абзац, куда нужно вставлять выбранные блоки."
    Set target = VF_WorkingRange()
    VF_Mark target, "z", "MODULES", "Объём прав"
End Sub

Public Sub STF_VisualRemove()
    Dim doc As Document, item As Variant, target As Range, chosen As String, list As String, control As Object, kind As String
    Set doc = ActiveDocument
    For Each item In VF_List(doc)
        If Len(CStr(item)) > 0 Then
            Set target = STF_VisualRange(doc, CStr(item))
            If Not target Is Nothing Then
                If Selection.Start >= target.Start And Selection.End <= target.End Then
                    chosen = CStr(item)
                    If STF_Get(doc, "visual.kind." & chosen) = "f" Then Exit For
                End If
            End If
        End If
    Next item
    If Len(chosen) = 0 Then
        For Each item In VF_List(doc)
            If Len(CStr(item)) > 0 Then
                Set target = STF_VisualRange(doc, CStr(item))
                If target Is Nothing Then
                    If MsgBox("Область «" & STF_Get(doc, "visual.title." & CStr(item)) & "» удалена. Убрать потерянное назначение? После этого его можно создать заново.", vbYesNo + vbQuestion, "Потерянная область") = vbYes Then chosen = CStr(item): Exit For
                End If
            End If
        Next item
    End If
    If Len(chosen) = 0 Then STF_Fail "Выберите назначенное поле, блок или место вставки."
    On Error Resume Next
    For Each control In doc.ContentControls
        If control.Tag = "LBV_" & chosen Then control.Delete False: Exit For
    Next control
    On Error GoTo 0
    If doc.Bookmarks.Exists(STF_Get(doc, "visual.anchor." & chosen)) Then doc.Bookmarks(STF_Get(doc, "visual.anchor." & chosen)).Delete
    For Each item In VF_List(doc)
        If Len(CStr(item)) > 0 And CStr(item) <> chosen Then
            If Len(list) > 0 Then list = list & ","
            list = list & CStr(item)
        End If
    Next item
    STF_Set doc, "visual.marks", list
    doc.Save
End Sub

Public Sub STF_VisualValidate(ByVal doc As Document)
    Dim item As Variant, target As Range, zones As Long, control As Object, seen As String, emptyBlock As Boolean
    On Error Resume Next
    For Each control In doc.ContentControls
        If Left$(control.Tag, 4) = "LBV_" Then
            If STF_Contains(seen, control.Tag) Then
                On Error GoTo 0
                STF_Fail "Скопирована готовая метка. Отмените копирование и назначьте повтор через «Связать с полем»."
            End If
            seen = seen & "," & control.Tag
        End If
    Next control
    On Error GoTo 0
    For Each item In VF_List(doc)
        If Len(CStr(item)) > 0 Then
            Set target = STF_VisualRange(doc, CStr(item))
            If target Is Nothing Then STF_Fail "Потеряна область «" & STF_Get(doc, "visual.title." & CStr(item)) & "». Назначьте её заново в исходном DOCX."
            If STF_Get(doc, "visual.kind." & CStr(item)) = "z" Then zones = zones + 1
            If STF_Get(doc, "visual.kind." & CStr(item)) = "b" Then
                emptyBlock = (Len(Trim$(Replace(Replace(target.Text, vbCr, ""), Chr$(7), ""))) = 0)
                On Error Resume Next
                For Each control In doc.ContentControls
                    If control.Tag = "LBV_" & CStr(item) Then
                        If control.ShowingPlaceholderText Then emptyBlock = True
                    End If
                Next control
                On Error GoTo 0
                If emptyBlock Then STF_Fail "Блок «" & STF_Get(doc, "visual.title." & CStr(item)) & "» пуст. Заполните или уберите его назначение."
            End If
        End If
    Next item
    If zones > 1 Then STF_Fail "В договоре должно быть одно место вставки прав."
End Sub

Public Sub STF_VisualCheck()
    STF_VisualValidate ActiveDocument
    MsgBox "Назначенные области найдены. Проверьте пробную сборку перед использованием шаблона.", vbInformation, "Разметка"
End Sub

Public Sub STF_VisualLegacy()
    SaveSetting "STF License Builder", "Visual", "profile", ""
    STF_RefreshTypes
    STF_CollectFields
End Sub

Public Sub STF_VisualContextMenus()
    Dim name As Variant, bar As Object, popup As Object, item As Object, titles As Variant, actions As Variant, i As Long
    Dim previous As Object, wasSaved As Boolean
    titles = Array("Сделать полем…", "Связать с полем…", "Сохранить как блок прав…", "Место вставки прав", "Убрать назначение")
    actions = Array("field", "link", "block", "zone", "remove")
    On Error GoTo Unsupported
    wasSaved = ThisDocument.Saved
    Set previous = Application.CustomizationContext
    Application.CustomizationContext = ThisDocument
    On Error Resume Next
    For Each name In Array("Text", "Table Text")
        Set bar = Nothing: Set popup = Nothing
        Set bar = Application.CommandBars(CStr(name))
        If Not bar Is Nothing Then
            For Each item In bar.Controls
                If item.Tag = "LB_VISUAL_SETUP" Then item.Delete
            Next item
            Set popup = bar.Controls.Add(10, , , , True)
            If Not popup Is Nothing Then
                popup.Caption = "License Builder": popup.Tag = "LB_VISUAL_SETUP"
                For i = 0 To UBound(titles)
                    Set item = popup.Controls.Add(1, , , , True)
                    item.Caption = CStr(titles(i))
                    item.Tag = CStr(actions(i))
                    item.OnAction = "STFLicenseBuilder.STFVisual.STF_VisualContextAction"
                Next i
            End If
        End If
    Next name
Unsupported:
    On Error Resume Next
    If Not previous Is Nothing Then Application.CustomizationContext = previous
    ThisDocument.Saved = wasSaved
    On Error GoTo 0
End Sub

Public Sub STF_VisualContextAction()
    On Error GoTo Failed
    Select Case Application.CommandBars.ActionControl.Tag
        Case "field": STF_VisualField
        Case "link": STF_VisualLink
        Case "block": STF_VisualBlock
        Case "zone": STF_VisualZone
        Case "remove": STF_VisualRemove
    End Select
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation, "License Builder"
End Sub


Public Sub STF_VisualSelfTest(ByVal testRoot As String)
    Dim doc As Document, compiled As Document, target As Range, source As String, file As String, message As String
    Dim card As Document, oldProfile As String, i As Long, key As String, output As Document, text As String
    If STF_Root() <> testRoot Or InStr(Replace(testRoot, "\", "/"), "/tests/") = 0 Then STF_Fail "Запустите общую самопроверку Word."
    If STF_Exists(STF_VisualPath("source")) Or STF_Exists(STF_VisualPath("rights")) Then STF_Fail "Тестовый визуальный комплект уже существует; выбран новый каталог тестов."
    oldProfile = STF_VisualProfile()
    On Error GoTo Failed
    source = STF_Path(STF_Path(STF_Root(), "drafts"), "visual-selftest-source.docx")
    file = STF_Path(STF_Path(STF_Root(), "drafts"), "visual-selftest-compiled.docx")
    Set doc = Documents.Add(Visible:=False)
    doc.Content.Text = "Первый: Пример. Второй: Пример." & vbCr & vbCr
    STF_Set doc, "visual.design", "yes": STF_Set doc, "managed", "no"
    STF_Set doc, "visual.profile", "visual-selftest"
    doc.SaveAs2 FileName:=source, FileFormat:=wdFormatXMLDocument, AddToRecentFiles:=False
    Set target = doc.Content.Duplicate
    If Not target.Find.Execute(FindText:="Пример", Wrap:=wdFindStop) Then STF_Fail "Тестовый фрагмент не найден."
    VF_Define doc, "VF_TEST", "Клиент"
    VF_Mark target, "f", "VF_TEST", "Клиент", False
    Set target = doc.Range(target.End, doc.Content.End - 1)
    If Not target.Find.Execute(FindText:="Пример", Wrap:=wdFindStop) Then STF_Fail "Повторный фрагмент не найден."
    VF_Mark target, "f", "VF_TEST", "Клиент", False
    Set target = doc.Range(doc.Content.End - 1, doc.Content.End - 1)
    VF_Mark target, "z", "MODULES", "Объём прав", False
    If InStr(doc.Content.Text, "{{") > 0 Then STF_Fail "Служебная метка попала в исходник."
    doc.Close wdDoNotSaveChanges: Set doc = Nothing
    FileCopy source, STF_VisualPath("source")
    STF_VisualCompile source, file
    Set compiled = STF_OpenReadOnly(file)
    If UBound(Split(compiled.Content.Text, "{{VF_TEST}}")) <> 2 Then STF_Fail "Связанные поля не скомпилированы."
    compiled.Close wdDoNotSaveChanges: Set compiled = Nothing
    Set doc = Documents.Add(Visible:=False)
    doc.Content.Text = "Право на сайт example.by." & vbCr & "Дополнительное разрешение." & vbCr
    STF_Set doc, "visual.design", "yes": STF_Set doc, "visual.profile", "visual-selftest": STF_Set doc, "managed", "no"
    doc.SaveAs2 FileName:=STF_VisualPath("rights"), FileFormat:=wdFormatXMLDocument, AddToRecentFiles:=False
    Set target = doc.Paragraphs(1).Range.Duplicate
    VF_Mark target, "b", "web", "Веб", False
    Set target = doc.Content.Duplicate
    If Not target.Find.Execute(FindText:="example.by", Wrap:=wdFindStop) Then STF_Fail "Поле блока не найдено."
    VF_Define doc, "VF_DOMAIN", "Домен сайта"
    VF_Mark target, "f", "VF_DOMAIN", "Домен сайта", False
    Set target = doc.Paragraphs(2).Range.Duplicate
    VF_Mark target, "b", "extra", "Дополнительно", False
    doc.Close wdDoNotSaveChanges: Set doc = Nothing
    SaveSetting "STF License Builder", "Visual", "profile", "visual-selftest"
    STF_VisualPrepare: STF_RefreshTypes
    Set card = STF_EditorCard()
    For i = 2 To card.Tables(2).Rows.Count
        key = STF_Cell(card.Tables(2).Cell(i, 1))
        If STF_Get(card, "type.active." & key, "no") <> "no" Then card.Tables(2).Cell(i, 3).Range.Text = "ДА"
    Next i
    card.Save: STF_CollectFields
    STF_EditorPut "VF_TEST", "Компания"
    STF_EditorPut "VF_DOMAIN", "example.test"
    STF_VisualBuild card
    Set output = ActiveDocument
    text = output.Content.Text
    If UBound(Split(text, "Компания")) <> 2 Then STF_Fail "Повторения клиента не заполнены."
    If InStr(text, "example.test") = 0 Then STF_Fail "Поле из выбранного блока не заполнено."
    If InStr(text, "Право на сайт") >= InStr(text, "Дополнительное разрешение") Then STF_Fail "Нарушен порядок блоков."
    If InStr(text, "{{") > 0 Or output.Sections.Count <> 1 Then STF_Fail "Ошибка готового визуального договора."
    output.Close wdDoNotSaveChanges: Set output = Nothing
    SaveSetting "STF License Builder", "Visual", "profile", oldProfile
    STF_RefreshTypes: STF_CollectFields
    Exit Sub
Failed:
    message = Err.Description
    On Error Resume Next
    If Not doc Is Nothing Then doc.Close wdDoNotSaveChanges
    If Not compiled Is Nothing Then compiled.Close wdDoNotSaveChanges
    If Not output Is Nothing Then output.Close wdDoNotSaveChanges
    SaveSetting "STF License Builder", "Visual", "profile", oldProfile
    On Error GoTo 0
    STF_Fail "Визуальная разметка: " & message
End Sub

' Shared operations for modeless managers. No dialogs or document switches on failure.
Public Sub STF_VisualAssign(ByVal kind As String, ByVal title As String, Optional ByVal key As String = "")
    Dim target As Range
    title = Trim$(title): VF_Name title
    If Len(title) = 0 Then STF_Fail "Введите название."
    If kind <> "f" And kind <> "b" Then STF_Fail "Неизвестный вид метки."
    If Selection.Start = Selection.End Then STF_Fail "Выделите текст в Word, затем нажмите кнопку здесь."
    If InStr(Selection.Text, Chr$(7)) > 0 Then STF_Fail "Выделите текст без границы ячейки."
    Set target = VF_WorkingRange()
    VF_CheckNew target.Document, target, kind
    If kind = "f" Then
        If Len(key) = 0 Then
            If Len(VF_LocalKey(target.Document, title)) > 0 Then STF_Fail "Такое поле уже есть. Выберите его в списке и нажмите «Связать»."
            key = "VF_" & VF_ID()
        Else
            If Len(VF_LocalKey(target.Document, title)) > 0 And VF_LocalKey(target.Document, title) <> key Then STF_Fail "Название занято другим полем."
        End If
        VF_Define target.Document, key, title
        If InStr(target.Text, vbCr) > 0 Or InStr(target.Text, vbLf) > 0 Then STF_Set target.Document, "fieldMultiline." & key, "yes"
        VF_Mark target, kind, key, title
        VF_Catalogue key, title
        target.Document.Activate
    Else
        VF_Mark target, kind, VF_ID(), title
    End If
End Sub

Private Function VF_LocalKey(ByVal doc As Document, ByVal title As String) As String
    Dim id As Variant
    For Each id In VF_List(doc)
        If STF_Get(doc, "visual.kind." & CStr(id)) = "f" And StrComp(STF_Get(doc, "visual.title." & CStr(id)), title, vbTextCompare) = 0 Then
            VF_LocalKey = STF_Get(doc, "visual.ref." & CStr(id)): Exit Function
        End If
    Next id
End Function

Public Sub STF_VisualRename(ByVal id As String, ByVal title As String)
    Dim doc As Document, item As Variant, key As String, kind As String, other As String, control As Object, card As Document, i As Long
    title = Trim$(title): VF_Name title
    If Len(title) = 0 Then STF_Fail "Введите название."
    Set doc = ActiveDocument
    If doc.ReadOnly Or Not doc.Saved Then STF_Fail "Сначала сохраните документ."
    key = STF_Get(doc, "visual.ref." & id): kind = STF_Get(doc, "visual.kind." & id)
    If Len(key) = 0 Then STF_Fail "Метка удалена. Обновите список."
    If kind = "z" Then STF_Fail "Место вставки переименовывать не нужно."
    other = VF_LocalKey(doc, title)
    If kind = "f" And Len(other) > 0 And other <> key Then STF_Fail "Название занято другим полем."
    For Each item In VF_List(doc)
        If STF_Get(doc, "visual.ref." & CStr(item)) = key Then
            STF_Set doc, "visual.title." & CStr(item), title
            For Each control In doc.ContentControls
                If control.Tag = "LBV_" & CStr(item) Then control.Title = title
            Next control
        End If
    Next item
    If kind = "f" Then STF_Set doc, "fieldLabel." & key, title
    doc.Save
    If kind = "f" Then
        Set card = STF_EditorCard()
        For i = 2 To card.Tables(1).Rows.Count
            If STF_Cell(card.Tables(1).Cell(i, 3)) = key Then card.Tables(1).Cell(i, 1).Range.Text = title
        Next i
        card.Save
        doc.Activate
    End If
End Sub

Public Sub STF_VisualRemoveID(ByVal id As String)
    Dim doc As Document, item As Variant, list As String, control As Object, anchor As String
    Set doc = ActiveDocument
    If doc.ReadOnly Or Not doc.Saved Then STF_Fail "Сначала сохраните документ."
    If Len(STF_Get(doc, "visual.kind." & id)) = 0 Then STF_Fail "Метка уже удалена."
    For Each control In doc.ContentControls
        If control.Tag = "LBV_" & id Then control.Delete False: Exit For
    Next control
    anchor = STF_Get(doc, "visual.anchor." & id)
    If doc.Bookmarks.Exists(anchor) Then doc.Bookmarks(anchor).Delete
    For Each item In VF_List(doc)
        If Len(CStr(item)) > 0 And CStr(item) <> id Then
            If Len(list) > 0 Then list = list & ","
            list = list & CStr(item)
        End If
    Next item
    STF_Set doc, "visual.marks", list: doc.Save
End Sub
