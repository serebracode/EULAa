Option Explicit
Private mNativeBusy As Boolean

Public Function STF_HexText(ByVal value As String) As String
    Dim i As Long, code As Long, result As String
    For i = 1 To Len(value)
        code = AscW(Mid$(value, i, 1))
        If code < 0 Then code = code + 65536
        result = result & Right$("0000" & Hex$(code), 4)
    Next i
    STF_HexText = result
End Function

Public Function STF_UnhexText(ByVal value As String) As String
    Dim i As Long, code As Long, ch As String, result As String
    If Len(value) Mod 4 <> 0 Or Len(value) > 4000000 Then STF_Fail "Повреждено поле ответа окна."
    For i = 1 To Len(value)
        ch = Mid$(value, i, 1)
        If InStr("0123456789ABCDEFabcdef", ch) = 0 Then STF_Fail "Некорректное кодирование ответа."
    Next i
    For i = 1 To Len(value) Step 4
        code = CLng("&H" & Mid$(value, i, 4) & "&")
        If code > 32767 Then code = code - 65536
        result = result & ChrW$(code)
    Next i
    STF_UnhexText = result
End Function

Public Sub STF_OpenNative()
#If Mac Then
    Dim request As String, reply As String, nonce As String, action As String, id As String, message As String, view As Long, stamp As String
    If mNativeBusy Then Exit Sub
    mNativeBusy = True
    On Error GoTo Failed
    Do
        STF_VisualPrepare
        STF_RefreshTypes
        request = STF_NativeRequest(message, view, nonce)
        stamp = STF_NativeStamp()
        reply = AppleScriptTask("STFNativeUI.scpt", "editCard", request)
        If stamp <> STF_NativeStamp() Then STF_Fail "Карточка изменилась, пока было открыто окно. Ответ не применён; повторите открытие."
        STF_NativeApply reply, nonce, action, id, view
        message = ""
        If action = "new" Then view = 0
        If action = "close" Then GoTo Done
        If Not STF_NativeCommand(action, id, message) Then GoTo Done
    Loop
Done:
    mNativeBusy = False
    Exit Sub
Failed:
    mNativeBusy = False
    MsgBox "License Builder: " & Err.Description, vbExclamation, "Нативное окно Word"
#Else
    STF_Fail "Нативное окно AppKit предназначено для macOS. На Windows используйте форму Word."
#End If
End Sub

Private Function STF_NativeCommand(ByVal action As String, ByVal id As String, ByRef message As String) As Boolean
    On Error GoTo Failed
    STF_NativeCommand = True
    Select Case action
        Case "build"
            STF_BuildCard STF_EditorCard(), True
            STF_NativeCommand = False
        Case "new": STF_FormNewCard
        Case "import": STF_ImportModule: STF_NativeCommand = False
        Case "create": STF_NewRight: STF_NativeCommand = False
        Case "edit"
            If STF_VisualActive() Then
                STF_VisualEditBlock id
                STF_NativeCommand = False
                Exit Function
            End If
            Documents.Open FileName:=STF_Path(STF_Path(STF_Root(), "modules"), id & ".docx"), AddToRecentFiles:=False
            STF_NativeCommand = False
        Case "archive"
            If STF_VisualActive() Then STF_VisualBlockActive id, False Else STF_FormSetActive id, False
        Case "restore"
            If STF_VisualActive() Then STF_VisualBlockActive id, True Else STF_FormSetActive id, True
        Case "syncNow": STF_SyncNow True
        Case "syncSettings": STF_SyncSettings
        Case "token": STF_Token
        Case "syncStatus": STF_ShowSyncState
        Case "backup": STF_Backup
        Case "conflict": STF_ResolveConflict
        Case "visualLibrary": STF_VisualOpenRights: STF_NativeCommand = False
        Case "attachLibrary": STF_VisualAttachRights: STF_NativeCommand = False
        Case "refreshLibrary": STF_VisualRefreshRights
        Case "visualSource": STF_VisualOpenSource: STF_NativeCommand = False
    End Select
    Exit Function
Failed:
    message = Err.Description
End Function

Private Sub STF_NativeApply(ByVal reply As String, ByVal nonce As String, ByRef action As String, ByRef id As String, ByRef view As Long)
    Dim rows As Variant, row As Variant, parts As Variant, card As Document, fields As New Collection, types As New Collection
    Dim fieldKeys As String, typeKeys As String, seen As String, session As String, key As String, i As Long, n As Long
    Dim maximum As Long, order As String, prior As Boolean, message As String, backup As String
    Dim oldFields() As String, oldTypes() As String, oldOrders() As String
    If Len(reply) > 12000000 Then STF_Fail "Слишком большой ответ окна."
    rows = Split(Replace(Replace(reply, vbCrLf, vbLf), vbCr, vbLf), vbLf)
    If rows(0) <> "LB1" Then STF_Fail "Несовместимый ответ нативного окна."
    Set card = STF_EditorCard()
    For i = 2 To card.Tables(1).Rows.Count: fieldKeys = fieldKeys & "," & STF_Cell(card.Tables(1).Cell(i, 3)): Next i
    For i = 2 To card.Tables(2).Rows.Count: typeKeys = typeKeys & "," & STF_Cell(card.Tables(2).Cell(i, 1)): Next i
    For n = 1 To UBound(rows)
        If Len(rows(n)) > 0 Then
            parts = Split(rows(n), vbTab)
            Select Case parts(0)
                Case "N", "A", "V", "I"
                    If UBound(parts) <> 1 Or STF_Contains(seen, CStr(parts(0))) Then STF_Fail "Повреждён заголовок ответа."
                    seen = seen & "," & parts(0)
                    Select Case parts(0)
                        Case "N": session = parts(1)
                        Case "A": action = parts(1)
                        Case "I": id = parts(1)
                        Case "V"
                            If Len(parts(1)) <> 1 Or InStr("012345", parts(1)) = 0 Then STF_Fail "Неверный раздел формы."
                            view = CLng(parts(1))
                    End Select
                Case "F"
                    If UBound(parts) <> 2 Then STF_Fail "Неверная запись поля."
                    key = parts(1)
                    If Not STF_Contains(fieldKeys, key) Or STF_Contains(seen, "field-" & key) Then STF_Fail "Неизвестное или повторное поле."
                    fields.Add STF_UnhexText(CStr(parts(2))), key
                    seen = seen & ",field-" & key
                Case "T"
                    If UBound(parts) <> 2 Then STF_Fail "Неверная запись типа прав."
                    key = parts(1)
                    If Not STF_Contains(typeKeys, key) Or STF_Contains(seen, "type-" & key) Then STF_Fail "Неизвестный или повторный тип прав."
                    If parts(2) <> "0" And parts(2) <> "1" Then STF_Fail "Неверное состояние галочки."
                    types.Add CStr(parts(2)), key
                    seen = seen & ",type-" & key
                Case Else: STF_Fail "Неизвестная команда обмена."
            End Select
        End If
    Next n
    If session <> nonce Or Not STF_Contains(seen, "V") Or Not STF_Contains(seen, "I") Then STF_Fail "Ответ относится к другому сеансу."
    If Not STF_Contains("close,build,new,import,create,edit,archive,restore,syncNow,syncSettings,token,syncStatus,backup,conflict,visualLibrary,attachLibrary,refreshLibrary,visualSource", action) Or Len(action) = 0 Then STF_Fail "Неизвестная команда окна."
    If action = "edit" Or action = "archive" Or action = "restore" Then
        If Not STF_Contains(typeKeys, id) Or Not STF_ValidID(id) Then STF_Fail "Выберите известный тип прав."
    End If
    If fields.Count <> card.Tables(1).Rows.Count - 1 Or types.Count <> card.Tables(2).Rows.Count - 1 Then STF_Fail "Окно вернуло неполную карточку."
    If card.ReadOnly Then STF_Fail "Карточка открыта только для чтения."
    backup = STF_Path(STF_Path(STF_Root(), "cards"), "previous-native-" & STF_NewID() & ".docx")
    FileCopy card.FullName, backup
    ReDim oldFields(2 To card.Tables(1).Rows.Count)
    For i = 2 To card.Tables(1).Rows.Count: oldFields(i) = STF_Cell(card.Tables(1).Cell(i, 2)): Next i
    If card.Tables(2).Rows.Count > 1 Then
        ReDim oldTypes(2 To card.Tables(2).Rows.Count): ReDim oldOrders(2 To card.Tables(2).Rows.Count)
        For i = 2 To card.Tables(2).Rows.Count
            oldTypes(i) = STF_Cell(card.Tables(2).Cell(i, 3)): oldOrders(i) = STF_Cell(card.Tables(2).Cell(i, 4))
        Next i
    End If
    prior = gSTFWriting
    On Error GoTo Failed
    gSTFWriting = True
    For i = 2 To card.Tables(2).Rows.Count
        order = STF_Cell(card.Tables(2).Cell(i, 4))
        If IsNumeric(order) Then
            If CDbl(order) > maximum And CDbl(order) < 99999 Then maximum = CLng(order)
        End If
    Next i
    For i = 2 To card.Tables(1).Rows.Count
        key = STF_Cell(card.Tables(1).Cell(i, 3))
        card.Tables(1).Cell(i, 2).Range.Text = CStr(fields(key))
    Next i
    For i = 2 To card.Tables(2).Rows.Count
        key = STF_Cell(card.Tables(2).Cell(i, 1))
        If CStr(types(key)) = "1" Then
            If UCase$(STF_Cell(card.Tables(2).Cell(i, 3))) <> "ДА" Then maximum = maximum + 1: card.Tables(2).Cell(i, 4).Range.Text = CStr(maximum)
            card.Tables(2).Cell(i, 3).Range.Text = "ДА"
        Else
            card.Tables(2).Cell(i, 3).Range.Text = "НЕТ"
        End If
    Next i
    card.Save
    If Not card.Saved Then STF_Fail "Word не подтвердил сохранение. Резервная копия: " & backup
    gSTFWriting = prior
    Exit Sub
Failed:
    message = Err.Description
    On Error Resume Next
    For i = 2 To card.Tables(1).Rows.Count: card.Tables(1).Cell(i, 2).Range.Text = oldFields(i): Next i
    For i = 2 To card.Tables(2).Rows.Count
        card.Tables(2).Cell(i, 3).Range.Text = oldTypes(i): card.Tables(2).Cell(i, 4).Range.Text = oldOrders(i)
    Next i
    card.Save
    gSTFWriting = prior
    On Error GoTo 0
    STF_Fail message & vbCr & "Прежняя карточка: " & backup
End Sub

Private Function STF_NativeStamp() As String
    Dim card As Document
    Set card = STF_EditorCard()
    STF_NativeStamp = card.Tables(1).Range.Text & vbTab & card.Tables(2).Range.Text & vbTab & CStr(FileDateTime(card.FullName)) & vbTab & CStr(FileLen(card.FullName))
End Function
