Option Explicit
Private gSyncBusy As Boolean
Private gSyncCaption As String
Private gSyncDetail As String

Private Sub STF_SetSyncState(ByVal caption As String, ByVal detail As String)
    gSyncCaption = caption
    gSyncDetail = detail
    If Left$(caption, 11) <> "Выполняется" Then
        SaveSetting "STF License Builder", "Sync", "lastCaption", caption
        SaveSetting "STF License Builder", "Sync", "lastDetail", detail
        SaveSetting "STF License Builder", "Sync", "lastAt", Format$(Now, "yyyy-mm-dd hh:nn")
    End If
    STF_RefreshSyncState
End Sub

Public Sub STF_SyncStateLabel(ByVal control As Object, ByRef returnedVal As Variant)
    If Len(gSyncCaption) > 0 Then
        returnedVal = gSyncCaption
    ElseIf Len(STF_Setting("branch")) = 0 Then
        returnedVal = "Не настроен"
    ElseIf Len(STF_Setting("lastCaption")) > 0 Then
        returnedVal = "Последняя: " & STF_Setting("lastCaption")
    ElseIf STF_Setting("autoSync") = "yes" Then
        returnedVal = "Авто: ожидает"
    Else
        returnedVal = "Вручную"
    End If
End Sub

Public Sub STF_ShowSyncState()
    Dim detail As String
    detail = gSyncDetail
    If Len(detail) = 0 And Len(STF_Setting("lastDetail")) > 0 Then detail = STF_Setting("lastAt") & vbCr & STF_Setting("lastDetail")
    If Len(detail) = 0 Then detail = "В этом сеансе синхронизация ещё не выполнялась. Настройте подключение через меню GitHub. Статус не проверяет наличие токена или доступность сети заранее."
    MsgBox detail, vbInformation, "Состояние GitHub"
End Sub

Public Sub STF_SyncSettings()
    Dim owner As String, repo As String, branch As String, answer As VbMsgBoxResult
    owner = Trim$(InputBox("Владелец приватного репозитория GitHub", "GitHub", STF_Setting("owner", "serebracode")))
    If Len(owner) = 0 Then Exit Sub
    repo = Trim$(InputBox("Имя приватного репозитория", "GitHub", STF_Setting("repo", "ST-Licenses-Archive")))
    If Len(repo) = 0 Then Exit Sub
    branch = Trim$(InputBox("Отдельная, заранее созданная ветка данных. Основная ветка запрещена.", "GitHub", STF_Setting("branch", "codex/word-library")))
    If Not STF_ValidID(owner) Or Not STF_ValidID(repo) Or Not STF_ValidBranch(branch) Then STF_Fail "Используйте имена из латинских букв, цифр, - и _. Ветка может содержать /."
    If LCase$(branch) = "main" Or LCase$(branch) = "master" Then STF_Fail "Основная ветка запрещена."
    answer = MsgBox("Включить автоматическую синхронизацию раз в минуту, пока Word открыт? В этот приватный репозиторий будут отправляться сохранённые DOCX договоров, шаблонов и модулей.", vbYesNoCancel + vbQuestion, "Автоматическая синхронизация")
    If answer = vbCancel Then Exit Sub
    SaveSetting "STF License Builder", "Sync", "owner", owner
    SaveSetting "STF License Builder", "Sync", "repo", repo
    SaveSetting "STF License Builder", "Sync", "branch", branch
    If answer = vbYes Then
        SaveSetting "STF License Builder", "Sync", "autoSync", "yes"
        STF_ScheduleSync
    Else
        SaveSetting "STF License Builder", "Sync", "autoSync", "no"
    End If
    STF_SetSyncState "Настроен", "Параметры сохранены. Подключение ещё не проверено синхронизацией."
End Sub

Public Sub STF_Token()
#If Mac Then
    Dim result As String
    result = AppleScriptTask("STFSync.scpt", "storeToken", "")
    MsgBox result, vbInformation, "GitHub Keychain"
#Else
    STF_Fail "Эта версия подключения GitHub рассчитана на macOS. Локальные функции Word не зависят от GitHub."
#End If
End Sub

Public Sub STF_DeleteToken()
#If Mac Then
    Dim result As String
    result = AppleScriptTask("STFSync.scpt", "deleteToken", "")
    SaveSetting "STF License Builder", "Sync", "autoSync", "no"
    STF_SetSyncState "Токен удалён", "Автоматическая синхронизация выключена. " & result
    MsgBox result, vbInformation, "GitHub Keychain"
#End If
End Sub

Private Sub STF_Manifest()
    Dim root As String, text As String, item As Variant, ids As New Collection, id As String, head As String, folder As String
    root = STF_Root()
    For Each item In Array("contract", "invoice", "act", "contract-common", "visual-source", "visual-contract", "visual-rights", "visual-invoice-source", "visual-invoice", "visual-act-source", "visual-act")
        If STF_Exists(STF_Path(STF_Path(root, "templates"), CStr(item) & ".docx")) Then text = text & "templates" & vbTab & CStr(item) & vbTab & "templates/" & CStr(item) & ".docx" & vbLf
    Next item
    For Each item In STF_Files(STF_Path(root, "modules"))
        id = Left$(CStr(item), Len(CStr(item)) - 5)
        If STF_ValidID(id) Then text = text & "modules" & vbTab & id & vbTab & "modules/" & CStr(item) & vbLf
    Next item
    folder = STF_Path(root, "documents")
    id = Dir$(STF_Path(folder, "*"), vbDirectory)
    Do While Len(id) > 0
        If id <> "." And id <> ".." And STF_ValidID(id) Then ids.Add id
        id = Dir$()
    Loop
    For Each item In ids
        head = STF_Head(CStr(item))
        If Len(head) > 0 Then text = text & "documents" & vbTab & CStr(item) & vbTab & "documents/" & CStr(item) & "/" & head & ".docx" & vbLf
    Next item
    STF_WriteText STF_Path(root, "sync-manifest.tsv"), text
End Sub

Private Sub STF_ApplyIncoming()
    Dim root As String, rows As Variant, row As Variant, fields As Variant, category As String, id As String
    Dim incoming As String, target As String, folder As String, revision As String, source As Document
    Dim history As String, openDoc As Document, wasSaved As Boolean
    root = STF_Root()
    rows = Split(STF_TextFile(STF_Path(root, "incoming-list.tsv")), vbLf)
    For Each row In rows
        If Len(Trim$(CStr(row))) > 0 Then
            fields = Split(CStr(row), vbTab)
            If UBound(fields) <> 2 Then STF_Fail "Повреждён список входящих файлов."
            category = fields(0): id = fields(1)
            If Not STF_ValidID(id) Or Not STF_ValidID(Replace(fields(2), ".docx", "")) Then STF_Fail "Некорректный входящий файл."
            incoming = STF_Path(STF_Path(root, "incoming"), fields(2))
            Set source = STF_OpenReadOnly(incoming)
            If category = "documents" Then
                If Trim$(STF_Get(source, "id")) <> id Then
                    source.Close wdDoNotSaveChanges
                    STF_Fail "Код входящего документа не совпадает с записью GitHub."
                End If
                source.Close wdDoNotSaveChanges
                folder = STF_Path(STF_Path(root, "documents"), id): STF_Mkdir folder
                revision = STF_NewID()
                FileCopy incoming, STF_Path(folder, revision & ".docx")
                STF_PublishHead folder, revision
            ElseIf category = "templates" Or category = "modules" Then
                source.Close wdDoNotSaveChanges
                folder = STF_Path(root, category)
                target = STF_Path(folder, id & ".docx")
                If STF_Exists(target) Then
                    history = STF_Path(root, "history"): STF_Mkdir history
                    history = STF_Path(history, category): STF_Mkdir history
                    FileCopy target, STF_Path(history, id & "-" & STF_NewID() & ".docx")
                    Kill target
                End If
                FileCopy incoming, target
                For Each openDoc In Documents
                    If openDoc.FullName = target And Not openDoc.ReadOnly Then
                        wasSaved = openDoc.Saved
                        STF_Set openDoc, "externalChanged", "yes"
                        openDoc.Saved = wasSaved
                    End If
                Next openDoc
            Else
                source.Close wdDoNotSaveChanges
                STF_Fail "Неизвестный тип входящего документа."
            End If
        End If
    Next row
#If Mac Then
    Dim result As String
    result = AppleScriptTask("STFSync.scpt", "ackIncoming", root)
#End If
End Sub

Public Sub STF_SyncNow(Optional ByVal silent As Boolean = False)
    Dim owner As String, repo As String, branch As String, result As String, message As String
    Dim openDoc As Document, root As String
    If gSyncBusy Then Exit Sub
    root = STF_Root()
    For Each openDoc In Documents
        If Left$(openDoc.FullName, Len(root)) = root And Not openDoc.Saved And Not openDoc.ReadOnly Then
            STF_SetSyncState "Отложена", "Сохраните или закройте изменённые документы библиотеки."
            If Not silent Then STF_Fail "Сначала сохраните или закройте открытые файлы библиотеки. Несохранённые изменения не должны конфликтовать с загрузкой GitHub."
            Application.StatusBar = "STF: синхронизация отложена до сохранения открытых файлов библиотеки"
            Exit Sub
        End If
    Next openDoc
    owner = STF_Setting("owner", "serebracode"): repo = STF_Setting("repo", "ST-Licenses-Archive"): branch = STF_Setting("branch", "codex/word-library")
    If Not STF_ValidID(owner) Or Not STF_ValidID(repo) Or Not STF_ValidBranch(branch) Then
        If Not silent Then STF_Fail "Сначала настройте GitHub."
        Exit Sub
    End If
    If LCase$(branch) = "main" Or LCase$(branch) = "master" Then STF_Fail "Основная ветка запрещена."
    gSyncBusy = True
    On Error GoTo Failed
    STF_SetSyncState "Выполняется…", "Идёт синхронизация сохранённых документов."
    STF_Manifest
#If Mac Then
    result = AppleScriptTask("STFSync.scpt", "syncLibrary", STF_Root() & vbTab & owner & vbTab & repo & vbTab & branch)
    If Left$(result, 6) = "ERROR:" Then STF_Fail Mid$(result, 7)
    STF_ApplyIncoming
    On Error Resume Next
    STF_RefreshTypes
    STF_CollectFields
    If Err.Number <> 0 Then result = result & vbCr & "Библиотека обновлена; проверьте поля типов и обновите форму: " & Err.Description
    Err.Clear
    On Error GoTo Failed
    If Not gSTFRibbon Is Nothing Then gSTFRibbon.Invalidate
#Else
    result = "GitHub-синхронизация этой версии доступна только на macOS."
#End If
    gSyncBusy = False
    Application.StatusBar = result
    If InStr(1, result, "конфликт", vbTextCompare) > 0 Then
        STF_SetSyncState "Есть конфликт", result
    Else
#If Mac Then
        STF_SetSyncState "Готово " & Format$(Now, "hh:nn"), result
#Else
        STF_SetSyncState "Недоступно Windows", result
#End If
    End If
    If Not silent Then MsgBox result, vbInformation, "Синхронизация STF"
    Exit Sub
Failed:
    message = Err.Description
    gSyncBusy = False
    STF_SetSyncState "Ошибка / offline", message
    Application.StatusBar = "STF GitHub: " & message
    If Not silent Then STF_Fail message
End Sub

Public Sub STF_ScheduleSync()
    If gSTFScheduled Then Exit Sub
    gSTFScheduled = True
    Application.OnTime When:=Now + TimeSerial(0, 1, 0), Name:="STF_AutoSync", Tolerance:=10
End Sub

Public Sub STF_AutoSync()
    On Error GoTo Failed
    gSTFScheduled = False
    If STF_Setting("autoSync") <> "yes" Then Exit Sub
    STF_SyncNow True
    STF_ScheduleSync
    Exit Sub
Failed:
    gSyncBusy = False
    STF_SetSyncState "Отложена", Err.Description
    Application.StatusBar = "STF: автоматическая синхронизация отложена — " & Err.Description
    On Error Resume Next
    If STF_Setting("autoSync") = "yes" Then STF_ScheduleSync
End Sub

Public Sub STF_Backup()
#If Mac Then
    Dim result As String
    result = AppleScriptTask("STFSync.scpt", "backupLibrary", STF_Root())
    MsgBox result, vbInformation, "Резервная копия"
#Else
    MsgBox "Скопируйте всю папку библиотеки: " & STF_Root(), vbInformation, "Резервная копия"
#End If
End Sub

Public Sub STF_ResolveConflict()
    Dim file As String, name As String, parts As Variant, category As String, id As String, sha As String
    Dim answer As VbMsgBoxResult, choice As String, result As String, prompt As String
    file = STF_PickDocx("Выберите удалённую конфликтную копию после сравнения обеих версий", STF_Path(STF_Root(), "conflicts"))
    If Len(file) = 0 Then Exit Sub
    name = Mid$(file, InStrRev(file, "/") + 1)
    If InStr(name, "\") > 0 Then name = Mid$(name, InStrRev(name, "\") + 1)
    parts = Split(Left$(name, Len(name) - 5), "__")
    If UBound(parts) <> 2 Then STF_Fail "Выберите конфликтную копию, созданную синхронизацией."
    category = parts(0): id = parts(1): sha = parts(2)
    If Not STF_ValidID(id) Or Len(sha) <> 40 Then STF_Fail "Некорректное имя конфликтной копии."
    prompt = "ДА — оставить локальную версию и разрешить отправить её в GitHub при следующей синхронизации." & vbCr & _
        "НЕТ — принять редакцию GitHub. Локальная будет сохранена отдельной копией." & vbCr & "ОТМЕНА — ничего не менять."
    answer = MsgBox(prompt, vbYesNoCancel + vbQuestion, "Выбор редакции " & id)
    If answer = vbCancel Then Exit Sub
    If answer = vbYes Then choice = "local" Else choice = "remote"
    STF_Manifest
#If Mac Then
    result = AppleScriptTask("STFSync.scpt", "resolveConflict", STF_Root() & vbTab & STF_Setting("owner", "serebracode") & vbTab & STF_Setting("repo", "ST-Licenses-Archive") & vbTab & STF_Setting("branch", "codex/word-library") & vbTab & category & vbTab & id & vbTab & sha & vbTab & choice)
    If Left$(result, 6) = "ERROR:" Then STF_Fail Mid$(result, 7)
    If choice = "remote" Then STF_ApplyIncoming
    MsgBox result, vbInformation, "Конфликт STF"
#End If
End Sub
