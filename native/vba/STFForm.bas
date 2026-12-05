Option Explicit

Public Sub STF_OpenForm()
#If Mac Then
    STF_OpenNative
#Else
    STF_OpenVBAForm
#End If
End Sub

Public Sub STF_OpenVBAForm()
    Dim action As String, id As String, message As String, number As Long
    On Error GoTo Failed
    STF_RefreshTypes
    STF_TryCollect message
    Load LicenseBuilderForm
    LicenseBuilderForm.RefreshEditor
    If Len(message) > 0 Then LicenseBuilderForm.ReportError message
    Do
        LicenseBuilderForm.RequestedAction = ""
        LicenseBuilderForm.Show vbModal
        action = LicenseBuilderForm.RequestedAction
        id = LicenseBuilderForm.RequestedType
        If action = "build" Then
            ' Run Word window activation only AFTER the modal form has returned.
            If STF_TryBuild(message) Then
                Unload LicenseBuilderForm
                Exit Sub
            End If
            LicenseBuilderForm.ReportError message
        Else
            Unload LicenseBuilderForm
            Select Case action
                Case "create"
                    If STF_VisualActive() Then STF_VisualOpenRights Else STF_NewRight
                Case "import"
                    If STF_VisualActive() Then STF_VisualAttachRights Else STF_ImportModule
                Case "edit"
                    If Not STF_ValidID(id) Then STF_Fail "Некорректный тип."
                    If STF_VisualActive() Then
                        STF_VisualEditBlock id
                        Exit Sub
                    End If
                    Documents.Open FileName:=STF_Path(STF_Path(STF_Root(), "modules"), id & ".docx"), AddToRecentFiles:=False
            End Select
            Exit Sub
        End If
    Loop
Failed:
    message = Err.Description
    On Error Resume Next
    Unload LicenseBuilderForm
    On Error GoTo 0
    MsgBox "Не удалось открыть форму: " & message, vbExclamation, "License Builder"
End Sub

Public Function STF_FormNeeded(ByVal key As String) As Boolean
    STF_FormNeeded = STF_EditorFieldNeeded(key)
End Function

Public Sub STF_FormSetType(ByVal id As String, ByVal selected As Boolean)
    STF_SetChosenType id, selected
End Sub

Public Sub STF_FormSetActive(ByVal id As String, ByVal enabled As Boolean)
    Dim file As String, doc As Document, opened As Document, own As Boolean, message As String
    Dim previousSecurity As Long, securityChanged As Boolean
    If Not STF_ValidID(id) Then STF_Fail "Выберите тип."
    file = STF_Path(STF_Path(STF_Root(), "modules"), id & ".docx")
    For Each opened In Documents
        If opened.FullName = file Then Set doc = opened: Exit For
    Next opened
    On Error GoTo Failed
    If doc Is Nothing Then
        previousSecurity = Application.AutomationSecurity
        securityChanged = True
        Application.AutomationSecurity = 3
        Set doc = Documents.Open(FileName:=file, AddToRecentFiles:=False, Visible:=False)
        Application.AutomationSecurity = previousSecurity
        securityChanged = False
        own = True
    ElseIf Not doc.Saved Then
        STF_Fail "Сначала сохраните открытый текст типа."
    End If
    If doc.ReadOnly Then STF_Fail "Тип открыт только для чтения."
    If enabled Then STF_Set doc, "module.active", "yes" Else STF_Set doc, "module.active", "no"
    doc.Save
    If Not doc.Saved Then STF_Fail "Изменение не сохранено. Разрешите конфликт документа."
    If own Then doc.Close wdDoNotSaveChanges
    STF_RefreshTypes
    STF_CollectFields
    Exit Sub
Failed:
    message = Err.Description
    If securityChanged Then Application.AutomationSecurity = previousSecurity
    If own And Not doc Is Nothing Then doc.Close wdDoNotSaveChanges
    STF_Fail message
End Sub

Private Sub STF_TryCollect(ByRef message As String)
    On Error GoTo Failed
    STF_CollectFields
    Exit Sub
Failed:
    message = Err.Description
End Sub

Private Function STF_TryBuild(ByRef message As String) As Boolean
    On Error GoTo Failed
    STF_BuildCard STF_EditorCard(), True
    STF_TryBuild = True
    Exit Function
Failed:
    message = Err.Description
End Function
