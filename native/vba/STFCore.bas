Option Explicit

Public gSTFWriting As Boolean
Public gSTFEvents As CSTFEvents
Public gSTFScheduled As Boolean
Public gSTFRibbon As Object

Public Sub STF_OnRibbonLoad(ByVal ribbon As Object)
    Set gSTFRibbon = ribbon
End Sub

Public Sub STF_RefreshSyncState()
    On Error Resume Next
    If Not gSTFRibbon Is Nothing Then gSTFRibbon.InvalidateControl "stfSyncState"
    On Error GoTo 0
End Sub

Public Sub AutoExec()
    On Error GoTo Done
    STF_VisualContextMenus
    Set gSTFEvents = New CSTFEvents
    Set gSTFEvents.App = Word.Application
    If STF_Setting("autoSync") = "yes" Then STF_ScheduleSync
Done:
End Sub

Public Sub AutoExit()
    gSTFScheduled = False
    STF_EditorClose
    Set gSTFEvents = Nothing
End Sub

Public Sub STF_OnAction(ByVal control As Object)
    On Error GoTo Failed
    If gSTFEvents Is Nothing Then AutoExec
    Select Case control.ID
        Case "stfTagManager": STF_OpenTagManager
        Case "stfVisualField": STF_VisualField
        Case "stfVisualLink": STF_VisualLink
        Case "stfVisualBlock": STF_VisualBlock
        Case "stfVisualZone": STF_VisualZone
        Case "stfVisualRemove": STF_VisualRemove
        Case "stfVisualContract": STF_VisualContract
        Case "stfVisualRights": STF_VisualRights
        Case "stfVisualInvoice": STF_VisualInvoice
        Case "stfVisualAct": STF_VisualAct
        Case "stfVisualCheck": STF_VisualCheck
        Case "stfVisualSource": STF_VisualOpenSource
        Case "stfVisualBook": STF_VisualOpenRights
        Case "stfVisualLegacy": STF_VisualLegacy
        Case "stfNew": STF_EditorOpen
        Case "stfBuild"
            If STF_Get(ActiveDocument, "kind") = "card" Then STF_Build Else STF_EditorBuild
        Case "stfConnectPack": STF_ConnectPack
        Case "stfEditorNew": STF_EditorNew
        Case "stfEditorImport": STF_EditorImport
        Case "stfEditorExport": STF_EditorExport
        Case "stfNewRight": STF_NewRight
        Case "stfImportRight": STF_ImportModule
        Case "stfRightsSummary": STF_RightsSummary
        Case "stfRightsOrder": STF_RightsOrder
        Case "stfCommonTemplate": STF_CommonTemplate
        Case "stfArchiveType": STF_SetTypeActive False
        Case "stfActivateType": STF_SetTypeActive True
        Case "stfTypeFields": STF_TypeFields
        Case "stfRulesRight": STF_ModuleRules
        Case "stfExtraField": STF_ExtraField
        Case "stfSave": STF_SaveLibrary ActiveDocument
        Case "stfLibrary": STF_Library
        Case "stfRoot": STF_ChooseRoot
        Case "stfBackup": STF_Backup
        Case "stfRestore": STF_Restore
        Case "stfModule": STF_ImportModule
        Case "stfRules": STF_ModuleRules
        Case "stfContract": STF_ImportTemplate "contract"
        Case "stfInvoice": STF_ImportTemplate "invoice"
        Case "stfAct": STF_ImportTemplate "act"
        Case "stfField": STF_InsertField
        Case "stfArticle": STF_MarkParagraph 1
        Case "stfClause": STF_MarkParagraph 2
        Case "stfSubclause": STF_MarkParagraph 3
        Case "stfNumber": STF_NumberDocument ActiveDocument
        Case "stfCheck": STF_CheckActive
        Case "stfResolve": STF_ResolveConflict
        Case "stfSync": STF_SyncNow
        Case "stfSyncState": STF_ShowSyncState
        Case "stfSyncSettings": STF_SyncSettings
        Case "stfToken": STF_Token
        Case "stfDeleteToken": STF_DeleteToken
        Case "stfTests": STF_RunTests
        Case "stfHelp": STF_Help
    End Select
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation, "License Builder"
End Sub

Public Function STF_Get(ByVal doc As Document, ByVal key As String, Optional ByVal fallback As String = "") As String
    On Error GoTo Missing
    STF_Get = doc.Variables("STF." & key).Value
    Exit Function
Missing:
    STF_Get = fallback
End Function

Public Sub STF_Set(ByVal doc As Document, ByVal key As String, ByVal value As String)
    Dim item As Variable
    On Error Resume Next
    Set item = doc.Variables("STF." & key)
    On Error GoTo 0
    If Len(value) = 0 Then value = " "
    If item Is Nothing Then
        doc.Variables.Add Name:="STF." & key, Value:=value
    Else
        item.Value = value
    End If
End Sub

Public Sub STF_Fail(ByVal message As String)
    Err.Raise vbObjectError + 701, "License Builder", message
End Sub

Public Function STF_Cell(ByVal item As Cell) As String
    Dim value As String
    value = item.Range.Text
    If Right$(value, 2) = vbCr & Chr$(7) Then value = Left$(value, Len(value) - 2)
    STF_Cell = Trim$(value)
End Function

Public Function STF_ValidID(ByVal value As String) As Boolean
    Dim i As Long, c As String
    If Len(value) = 0 Or Len(value) > 80 Then Exit Function
    For i = 1 To Len(value)
        c = Mid$(value, i, 1)
        If InStr(1, "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789_-", c, vbBinaryCompare) = 0 Then Exit Function
    Next i
    STF_ValidID = True
End Function

Public Function STF_NewID() As String
    Static count As Long
    count = count + 1
    Randomize
    STF_NewID = Format$(Now, "yyyymmdd-hhnnss") & "-" & CStr(CLng(Rnd() * 1000000000#)) & "-" & CStr(count)
End Function

Public Function STF_Contains(ByVal list As String, ByVal value As String) As Boolean
    Dim part As Variant
    For Each part In Split(list, ",")
        If StrComp(Trim$(CStr(part)), value, vbTextCompare) = 0 Then STF_Contains = True: Exit Function
    Next part
End Function

Public Sub STF_InsertField()
    Dim key As String
    key = UCase$(Trim$(InputBox("Имя поля: NUMBER, DATE, CURRENCY, AMOUNT, AMOUNT_WORDS, LICENSOR, LICENSEE, LICENSOR_REQUISITES, LICENSEE_REQUISITES, MODULES или своя переменная из карточки.", "Вставить поле")))
    If Len(key) = 0 Then Exit Sub
    If Not STF_ValidID(key) Then STF_Fail "Имя поля: только латинские буквы, цифры и знак подчёркивания."
    Selection.TypeText "{{" & key & "}}"
End Sub

Public Sub STF_Help()
    MsgBox "1. Импортируйте согласованные шаблоны договора, счёта и акта и модули." & vbCr & _
        "2. В шаблоне договора поставьте {{MODULES}} в место сборки модулей." & vbCr & _
        "3. Создайте карточку, заполните реквизиты и отметьте модули словом ДА." & vbCr & _
        "4. Нажмите Собрать. Результат: договор, счёт и акт в одном DOCX." & vbCr & _
        "5. Редактируйте в Word, сохраняйте в библиотеку. Архивные редакции не удаляются." & vbCr & _
        "GitHub выключен по умолчанию. Проверка связей модулей не заменяет юридическую проверку.", vbInformation, "License Builder"
End Sub

Public Function STF_ValidBranch(ByVal value As String) As Boolean
    Dim part As Variant
    If Len(value) = 0 Or Len(value) > 200 Then Exit Function
    If LCase$(value) = "main" Or LCase$(value) = "master" Then Exit Function
    For Each part In Split(value, "/")
        If Not STF_ValidID(CStr(part)) Then Exit Function
    Next part
    STF_ValidBranch = True
End Function
