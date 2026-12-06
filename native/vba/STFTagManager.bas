Option Explicit
Private mFolder As String
Private mNonce As String
Private mBusy As Boolean
Private mDocument As String

Public Function STF_TagSnapshot(Optional ByVal message As String = "") As String
    Dim doc As Document, id As Variant, target As Range, result As String, preview As String
    If Documents.Count = 0 Then STF_Fail "Откройте свой DOCX."
    Set doc = ActiveDocument
    result = "LBT1" & vbLf & "D" & vbTab & STF_HexText(doc.FullName) & vbLf & "E" & vbTab & STF_HexText(message)
    result = result & vbLf & "S" & vbTab & STF_HexText(Left$(Selection.Text, 180))
    For Each id In Split(STF_Get(doc, "visual.marks"), ",")
        If Len(CStr(id)) > 0 Then
            Set target = STF_VisualRange(doc, CStr(id))
            preview = "Граница потеряна"
            If Not target Is Nothing Then preview = Left$(Replace(target.Text, vbCr, " "), 100)
            result = result & vbLf & "R" & vbTab & CStr(id) & vbTab & STF_Get(doc, "visual.kind." & CStr(id)) & vbTab & STF_Get(doc, "visual.ref." & CStr(id)) & vbTab & STF_HexText(STF_Get(doc, "visual.title." & CStr(id))) & vbTab & STF_HexText(preview)
            Set target = Nothing
        End If
    Next id
    result = result & STF_TagCatalogue(doc)
    STF_TagSnapshot = result
End Function

Private Function STF_TagCatalogue(ByVal current As Document) As String
    Dim role As Variant, path As String, source As Document, opened As Document, owned As Boolean
    Dim id As Variant, key As String, seen As String, result As String, title As String, restore As Range
    If Not STF_VisualActive() Then Exit Function
    If Len(STF_Get(current, "visual.profile")) > 0 And STF_Get(current, "visual.profile") <> STF_VisualProfile() Then Exit Function
    Set restore = Selection.Range.Duplicate
    For Each id In Split(STF_Get(current, "visual.marks"), ",")
        key = STF_Get(current, "visual.ref." & CStr(id))
        If Len(key) > 0 Then seen = seen & "," & key
    Next id
    On Error GoTo CleanUp
    For Each role In Array("source", "rights", "invoice-source", "act-source")
        path = STF_VisualPath(CStr(role))
        If path <> current.FullName And STF_Exists(path) Then
            Set source = Nothing: owned = False
            For Each opened In Documents
                If opened.FullName = path Then Set source = opened: Exit For
            Next opened
            If source Is Nothing Then Set source = STF_OpenReadOnly(path): owned = True
            If STF_Get(source, "visual.profile") = STF_VisualProfile() Then
                For Each id In Split(STF_Get(source, "visual.marks"), ",")
                    If STF_Get(source, "visual.kind." & CStr(id)) = "f" Then
                        key = STF_Get(source, "visual.ref." & CStr(id))
                        If Len(key) > 0 And Not STF_Contains(seen, key) Then
                            title = STF_Get(source, "visual.title." & CStr(id))
                            result = result & vbLf & "R" & vbTab & "C_" & key & vbTab & "f" & vbTab & key & vbTab & STF_HexText(title) & vbTab & STF_HexText("Поле подключённого комплекта. Можно связать с выделением.")
                            seen = seen & "," & key
                        End If
                    End If
                Next id
            End If
            If owned Then source.Close wdDoNotSaveChanges
            Set source = Nothing: owned = False
        End If
    Next role
CleanUp:
    On Error Resume Next
    If owned And Not source Is Nothing Then source.Close wdDoNotSaveChanges
    current.Activate: restore.Select
    STF_TagCatalogue = result
End Function

Public Sub STF_OpenTagManager()
    On Error GoTo Failed
#If Mac Then
    Dim request As String
    If Len(mFolder) > 0 Then
        If AppleScriptTask("STFNativeUI.scpt", "managerAlive", mFolder) = "yes" Then
            request = AppleScriptTask("STFNativeUI.scpt", "managerFocus", mFolder)
            Exit Sub
        End If
    End If
    mNonce = STF_NewID()
    mDocument = ActiveDocument.FullName
    request = mNonce & vbLf & STF_TagSnapshot()
    mFolder = AppleScriptTask("STFNativeUI.scpt", "managerStart", request)
#Else
    Load TagManagerForm
    TagManagerForm.RefreshList
    If Not TagManagerForm.Visible Then TagManagerForm.Show vbModeless
#End If
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation, "Менеджер меток"
End Sub

Public Sub STF_TagAction(ByVal action As String, ByVal id As String, ByVal title As String)
    Dim target As Range, doc As Document, key As String, kind As String, line As Variant, row As Variant
    Set doc = ActiveDocument
    Select Case action
        Case "refresh": Exit Sub
        Case "field": STF_VisualAssign "f", title
        Case "block": STF_VisualAssign "b", title
        Case "zone": STF_VisualZone
        Case "link"
            For Each line In Split(STF_TagSnapshot(), vbLf)
                row = Split(CStr(line), vbTab)
                If UBound(row) = 5 Then
                    If row(0) = "R" And row(1) = id And row(2) = "f" Then
                        key = row(3): title = STF_UnhexText(CStr(row(4))): Exit For
                    End If
                End If
            Next line
            If Len(key) = 0 Then STF_Fail "Поле больше не существует. Обновите список."
            STF_VisualAssign "f", title, key
        Case "rename": STF_VisualRename id, title
        Case "remove": STF_VisualRemoveID id
        Case "goto"
            Set target = STF_VisualRange(doc, id)
            If target Is Nothing Then STF_Fail "Граница потеряна. Можно убрать назначение, текст останется."
            doc.Activate: target.Select
        Case Else: STF_Fail "Неизвестная команда менеджера."
    End Select
End Sub

Public Sub STF_TagCallback()
#If Mac Then
    Dim command As String, parts As Variant, message As String, reply As String, action As String, succeeded As Boolean
    If mBusy Or Len(mFolder) = 0 Then Exit Sub
    mBusy = True
    On Error GoTo Failed
    command = AppleScriptTask("STFNativeUI.scpt", "managerRead", mFolder)
    parts = Split(command, vbTab)
    If UBound(parts) <> 4 Then STF_Fail "Некорректный запрос менеджера."
    If Not STF_ValidID(CStr(parts(4))) Then STF_Fail "Неверный номер команды."
    If parts(0) <> mNonce Then STF_Fail "Сеанс устарел. Откройте менеджер заново."
    action = parts(1)
    If action <> "refresh" And ActiveDocument.FullName <> mDocument Then STF_Fail "Выбран другой документ. Нажмите «Обновить», чтобы работать с ним."
    STF_TagAction action, CStr(parts(2)), STF_UnhexText(CStr(parts(3)))
    succeeded = True
    GoTo Publish
Failed:
    message = Err.Description
Publish:
    On Error Resume Next
    If succeeded Then mDocument = ActiveDocument.FullName
    reply = AppleScriptTask("STFNativeUI.scpt", "managerWrite", mFolder & vbTab & STF_TagSnapshot(message) & vbLf & "A" & vbTab & CStr(parts(4)))
    mBusy = False
#End If
End Sub
