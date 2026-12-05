Option Explicit

Private Function VB_Clone(ByVal file As String) As Document
    Dim opened As Document, temp As String, previous As Long, message As String
    For Each opened In Documents
        If opened.FullName = file And Not opened.Saved Then STF_Fail "Сохраните изменения в исходнике: " & opened.Name
    Next opened
    temp = STF_Path(STF_Path(STF_Root(), "drafts"), "compile-" & STF_NewID() & ".docx")
    STF_Mkdir STF_Path(STF_Root(), "drafts")
    FileCopy file, temp
    previous = Application.AutomationSecurity
    On Error GoTo Failed
    Application.AutomationSecurity = 3
    Set VB_Clone = Documents.Open(FileName:=temp, ReadOnly:=False, Visible:=False, AddToRecentFiles:=False)
    Application.AutomationSecurity = previous
    Exit Function
Failed:
    message = Err.Description
    Application.AutomationSecurity = previous
    STF_Fail message
End Function

Private Sub VB_Discard(ByVal doc As Document)
    Dim path As String
    On Error Resume Next
    path = doc.FullName: doc.Close wdDoNotSaveChanges
    If Len(path) > 0 And STF_Exists(path) Then Kill path
    On Error GoTo 0
End Sub

Private Sub VB_Install(ByVal source As String, ByVal target As String)
    Dim stage As String, backup As String, message As String, had As Boolean
    STF_Mkdir STF_Path(STF_Root(), "visual-backups")
    stage = target & ".next-" & STF_NewID() & ".tmp": backup = STF_Path(STF_Path(STF_Root(), "visual-backups"), STF_NewID() & ".docx")
    FileCopy source, stage
    had = STF_Exists(target)
    If had Then FileCopy target, backup
    On Error GoTo Failed
    If had Then Kill target
    Name stage As target
    Exit Sub
Failed:
    message = Err.Description
    On Error Resume Next
    If had And Not STF_Exists(target) Then FileCopy backup, target
    If STF_Exists(stage) Then Kill stage
    On Error GoTo 0
    STF_Fail "Не удалось подключить DOCX: " & message & ". Исходники и резервные копии сохранены."
End Sub

Private Sub VB_Metadata(ByVal doc As Document)
    Dim item As Variant, key As String, title As String
    For Each item In Split(Trim$(STF_Get(doc, "visual.marks")), ",")
        If Len(CStr(item)) > 0 And STF_Get(doc, "visual.kind." & CStr(item)) = "f" Then
            key = STF_Get(doc, "visual.ref." & CStr(item))
            title = STF_Get(doc, "fieldLabel." & key, STF_Get(doc, "visual.title." & CStr(item)))
            STF_Set doc, "fieldLabel." & key, title
            STF_Set doc, "fieldDefault." & key, ""
        End If
    Next item
End Sub

Private Sub VB_CompileMarks(ByVal doc As Document)
    Dim ids() As String, starts() As Long, count As Long, item As Variant, target As Range, kind As String
    Dim i As Long, j As Long, temp As String, at As Long, value As String, control As Object
    STF_VisualValidate doc
    VB_Metadata doc
    For Each item In Split(Trim$(STF_Get(doc, "visual.marks")), ",")
        If Len(CStr(item)) > 0 Then
            kind = STF_Get(doc, "visual.kind." & CStr(item))
            If kind = "f" Or kind = "z" Then
                Set target = STF_VisualRange(doc, CStr(item))
                count = count + 1: ReDim Preserve ids(1 To count): ReDim Preserve starts(1 To count)
                ids(count) = CStr(item): starts(count) = target.Start
            End If
        End If
    Next item
    For i = 1 To count
        For j = i + 1 To count
            If starts(j) > starts(i) Then
                temp = ids(i): ids(i) = ids(j): ids(j) = temp
                at = starts(i): starts(i) = starts(j): starts(j) = at
            End If
        Next j
    Next i
    For i = 1 To count
        Set target = STF_VisualRange(doc, ids(i))
        value = "{{" & STF_Get(doc, "visual.ref." & ids(i)) & "}}"
        target.Text = value
        On Error Resume Next
        For Each control In doc.ContentControls
            If control.Tag = "LBV_" & ids(i) Then control.Delete False: Exit For
        Next control
        On Error GoTo 0
    Next i
End Sub

Public Sub STF_VisualCompile(ByVal source As String, ByVal target As String)
    Dim doc As Document, path As String, message As String
    On Error GoTo Failed
    Set doc = VB_Clone(source)
    VB_CompileMarks doc
    STF_Set doc, "managed", "no"
    path = doc.FullName: doc.Save: doc.Close wdDoNotSaveChanges: Set doc = Nothing
    VB_Install path, target
    Kill path
    Exit Sub
Failed:
    message = Err.Description
    If Not doc Is Nothing Then VB_Discard doc
    STF_Fail message
End Sub

Private Sub VB_Register(ByVal role As String)
    Dim source As Document, path As String, destination As String, profile As String, oldProfile As String
    Dim compiled As String, stage As String, sourceBackup As String, compiledBackup As String, work As Document
    Dim opened As Document, item As Variant, oldPath As String, nextPath As String, message As String, moved As New Collection
    Dim sourceHad As Boolean, compiledHad As Boolean, installed As Boolean, parts As Variant
    Set source = ActiveDocument
    If Not source.Saved Or Len(source.Path) = 0 Then STF_Fail "Сохраните размеченный DOCX перед подключением."
    If STF_Get(source, "visual.design") <> "yes" Then STF_Fail "Сначала назначьте в документе поля, блоки или место вставки."
    STF_VisualValidate source
    oldProfile = STF_VisualProfile()
    If role = "contract" Then
        profile = Trim$(STF_Get(source, "visual.profile"))
        If Len(profile) = 0 Then profile = STF_NewID()
    Else
        profile = oldProfile
        If Len(profile) = 0 Then STF_Fail "Сначала подключите свою рамку договора."
    End If
    STF_Set source, "visual.profile", profile: source.Save
    destination = STF_VisualPath(role & "-source")
    If role = "contract" Then destination = STF_VisualPath("source")
    If role = "rights" Then destination = STF_VisualPath("rights")
    path = source.FullName
    STF_Mkdir STF_Path(STF_Root(), "drafts")
    STF_Mkdir STF_Path(STF_Root(), "visual-backups")
    On Error GoTo Failed
    ' Preflight the complete marked source before changing any active source.
    If role = "rights" Then
        Set work = VB_Clone(path): VB_CompileMarks work
        For Each item In Split(Trim$(STF_Get(work, "visual.marks")), ",")
            If Len(CStr(item)) > 0 And STF_Get(work, "visual.kind." & CStr(item)) = "b" Then
                If STF_VisualRange(work, CStr(item)) Is Nothing Then STF_Fail "Не удалось сохранить границу блока при компиляции."
            End If
        Next item
        VB_Discard work: Set work = Nothing
    Else
        compiled = STF_VisualPath(role)
        stage = STF_Path(STF_Path(STF_Root(), "drafts"), "ready-" & STF_NewID() & ".docx")
        STF_VisualCompile path, stage
    End If
    sourceHad = STF_Exists(destination)
    sourceBackup = STF_Path(STF_Path(STF_Root(), "visual-backups"), "source-" & STF_NewID() & ".docx")
    If sourceHad Then FileCopy destination, sourceBackup
    If Len(compiled) > 0 Then
        compiledHad = STF_Exists(compiled)
        compiledBackup = STF_Path(STF_Path(STF_Root(), "visual-backups"), "compiled-" & STF_NewID() & ".docx")
        If compiledHad Then FileCopy compiled, compiledBackup
    End If
    If StrComp(path, destination, vbTextCompare) <> 0 Then
        For Each opened In Documents
            If opened.FullName = destination Then
                If Not opened.Saved Then STF_Fail "Сохраните прежний исходник перед заменой."
                opened.Close wdDoNotSaveChanges
                Exit For
            End If
        Next opened
    End If
    installed = True
    If StrComp(path, destination, vbTextCompare) <> 0 Then VB_Install path, destination
    If Len(compiled) > 0 Then VB_Install stage, compiled
    If role = "contract" Then
        If oldProfile <> profile Then
            For Each item In Array("rights", "invoice-source", "invoice", "act-source", "act")
                oldPath = STF_VisualPath(CStr(item))
                If STF_Exists(oldPath) Then
                    For Each opened In Documents
                        If opened.FullName = oldPath Then
                            If Not opened.Saved Then STF_Fail "Сохраните прежние исходники перед сменой договора."
                            opened.Close wdDoNotSaveChanges: Exit For
                        End If
                    Next opened
                    nextPath = STF_Path(STF_Path(STF_Root(), "visual-backups"), STF_NewID() & ".docx")
                    Name oldPath As nextPath
                    moved.Add oldPath & vbTab & nextPath
                End If
            Next item
        End If
        If oldProfile <> profile Then STF_Set STF_EditorCard(), "visual.blocks", ""
        SaveSetting "STF License Builder", "Visual", "profile", profile
    End If
    If role = "rights" Then STF_VisualRefreshRights
    If Len(stage) > 0 Then Kill stage
    If StrComp(path, destination, vbTextCompare) <> 0 Then Documents.Open FileName:=destination, AddToRecentFiles:=False
    STF_RefreshTypes: STF_CollectFields
    MsgBox "DOCX подключён. Исходник с визуальной разметкой сохранён; сборочная копия создаётся отдельно.", vbInformation, "Шаблон"
    Exit Sub
Failed:
    message = Err.Description
    On Error Resume Next
    If Not work Is Nothing Then VB_Discard work
    If installed Then
        If StrComp(path, destination, vbTextCompare) <> 0 Then
            If STF_Exists(destination) Then Kill destination
            If sourceHad Then FileCopy sourceBackup, destination
        End If
        If Len(compiled) > 0 Then
            If STF_Exists(compiled) Then Kill compiled
            If compiledHad Then FileCopy compiledBackup, compiled
        End If
        For Each item In moved
            parts = Split(CStr(item), vbTab)
            If Not STF_Exists(CStr(parts(0))) Then Name CStr(parts(1)) As CStr(parts(0))
        Next item
        SaveSetting "STF License Builder", "Visual", "profile", oldProfile
    End If
    If Len(stage) > 0 And STF_Exists(stage) Then Kill stage
    On Error GoTo 0
    STF_Fail "Подключение остановлено: " & message & ". Прежние исходники и резервные копии сохранены."
End Sub

Public Sub STF_VisualContract()
    VB_Register "contract"
End Sub
Public Sub STF_VisualInvoice()
    VB_Register "invoice"
End Sub
Public Sub STF_VisualAct()
    VB_Register "act"
End Sub
Public Sub STF_VisualRights()
    VB_Register "rights"
End Sub

Public Sub STF_VisualOpenSource()
    If Not STF_Exists(STF_VisualPath("source")) Then STF_Fail "Сначала подключите свой договор."
    Documents.Open FileName:=STF_VisualPath("source"), AddToRecentFiles:=False
End Sub

Public Sub STF_VisualOpenRights()
    Dim doc As Document
    If Not STF_VisualActive() Then STF_Fail "Сначала подключите свой договор."
    If STF_Exists(STF_VisualPath("rights")) Then
        Documents.Open FileName:=STF_VisualPath("rights"), AddToRecentFiles:=False
    Else
        Set doc = Documents.Add
        STF_Set doc, "visual.design", "yes": STF_Set doc, "visual.profile", STF_VisualProfile()
        STF_Set doc, "managed", "no"
        doc.Content.Text = "Библиотека прав" & vbCr & "Добавьте свой текст, выделите его и нажмите «Сохранить как блок прав»." & vbCr
        doc.SaveAs2 FileName:=STF_VisualPath("rights"), FileFormat:=wdFormatXMLDocument, AddToRecentFiles:=False
    End If
End Sub

Public Sub STF_VisualAttachRights()
    Dim file As String
    file = STF_PickDocx("Выберите DOCX с отмеченными блоками прав")
    If Len(file) = 0 Then Exit Sub
    Documents.Open FileName:=file, AddToRecentFiles:=False
    STF_VisualRights
End Sub

Public Sub STF_VisualRefreshRights()
    Dim doc As Document, moduleDoc As Document, source As Range, item As Variant, variable As Variable
    Dim id As String, moduleID As String, path As String, temp As String, keep As String, old As Variant, message As String
    Dim blocks As Collection, index As Long
    If Not STF_VisualActive() Then Exit Sub
    If Not STF_Exists(STF_VisualPath("rights")) Then
        If Len(Trim$(STF_Get(STF_EditorCard(), "visual.blocks"))) > 0 Then STF_Fail "Не найден исходный документ библиотеки. Восстановите или подключите его перед сборкой."
        Exit Sub
    End If
    On Error GoTo Failed
    Set doc = VB_Clone(STF_VisualPath("rights"))
    If Trim$(STF_Get(doc, "visual.profile")) <> STF_VisualProfile() Then STF_Fail "Библиотека принадлежит другому шаблону. Подключите её заново."
    VB_CompileMarks doc
    Set blocks = VB_BlockOrder(doc)
    For Each item In blocks
        index = index + 1
        If Len(CStr(item)) > 0 And STF_Get(doc, "visual.kind." & CStr(item)) = "b" Then
            id = STF_Get(doc, "visual.ref." & CStr(item))
            moduleID = "VB_" & Replace(Right$(STF_VisualProfile(), 20), "-", "_") & "_" & Right$(id, 24)
            Set source = STF_VisualRange(doc, CStr(item))
            If source Is Nothing Then STF_Fail "Потерян блок в библиотеке."
            Set moduleDoc = Documents.Add(Visible:=False)
            moduleDoc.Content.FormattedText = source.FormattedText
            On Error Resume Next
            Do While moduleDoc.ContentControls.Count > 0
                moduleDoc.ContentControls(1).Delete False
                If Err.Number <> 0 Then Exit Do
            Loop
            On Error GoTo Failed
            For Each variable In doc.Variables
                If Left$(variable.Name, 15) = "STF.fieldLabel." Or Left$(variable.Name, 17) = "STF.fieldDefault." Or Left$(variable.Name, 19) = "STF.fieldMultiline." Then
                    moduleDoc.Variables.Add Name:=variable.Name, Value:=variable.Value
                End If
            Next variable
            STF_Set moduleDoc, "kind", "module": STF_Set moduleDoc, "managed", "no"
            STF_Set moduleDoc, "module.id", moduleID
            STF_Set moduleDoc, "module.title", STF_Get(doc, "visual.title." & CStr(item))
            STF_Set moduleDoc, "visual.order", CStr(index)
            STF_Set moduleDoc, "module.active", STF_Get(doc, "visual.block.active." & id, "yes")
            STF_Set moduleDoc, "visual.profile", STF_VisualProfile(): STF_Set moduleDoc, "visual.block", id
            temp = STF_Path(STF_Path(STF_Root(), "drafts"), STF_NewID() & ".docx")
            moduleDoc.SaveAs2 FileName:=temp, FileFormat:=wdFormatXMLDocument, AddToRecentFiles:=False
            moduleDoc.Close wdDoNotSaveChanges: Set moduleDoc = Nothing
            path = STF_Path(STF_Path(STF_Root(), "modules"), moduleID & ".docx")
            VB_Install temp, path: Kill temp
            keep = keep & "," & moduleID
        End If
    Next item
    VB_Discard doc: Set doc = Nothing
    ' Stale snapshots are deactivated, never silently deleted from the archive.
    For Each old In STF_Files(STF_Path(STF_Root(), "modules"))
        id = Left$(CStr(old), Len(CStr(old)) - 5)
        If Left$(id, 3) = "VB_" And Not STF_Contains(keep, id) Then
            Set moduleDoc = STF_OpenReadOnly(STF_Path(STF_Path(STF_Root(), "modules"), CStr(old)))
            If STF_Get(moduleDoc, "visual.profile") = STF_VisualProfile() Then STF_Set STF_EditorCard(), "type.active." & id, "no"
            moduleDoc.Close wdDoNotSaveChanges: Set moduleDoc = Nothing
        End If
    Next old
    STF_Set STF_EditorCard(), "visual.blocks", keep
    STF_EditorCard().Save
    Exit Sub
Failed:
    message = Err.Description
    If Not moduleDoc Is Nothing Then VB_Discard moduleDoc
    If Not doc Is Nothing Then VB_Discard doc
    STF_Fail "Библиотека не обновлена: " & message
End Sub

Public Sub STF_VisualPrepare()
    Dim role As Variant
    If Not STF_VisualActive() Then Exit Sub
    STF_VisualCompile STF_VisualPath("source"), STF_VisualPath("contract")
    For Each role In Array("invoice", "act")
        If STF_Exists(STF_VisualPath(CStr(role) & "-source")) Then STF_VisualCompile STF_VisualPath(CStr(role) & "-source"), STF_VisualPath(CStr(role))
    Next role
    STF_VisualRefreshRights
End Sub

Public Sub STF_VisualBuild(ByVal card As Document)
    Dim values As New Collection, selected As Collection, key As String, keys As String, i As Long, row As Long
    Dim source As Document, output As Document, marker As Range, item As Variant, role As Variant
    Dim issue As String, draft As String, at As Long, before As Long, message As String
    STF_VisualPrepare
    STF_RefreshTypes: STF_CollectFields
    For i = 2 To card.Tables(1).Rows.Count
        key = STF_Cell(card.Tables(1).Cell(i, 3))
        If Len(key) > 0 And STF_EditorFieldNeeded(key) Then
            values.Add STF_Cell(card.Tables(1).Cell(i, 2)), key
            If Len(keys) > 0 Then keys = keys & ","
            keys = keys & key
        End If
    Next i
    values.Add keys, "STF_KEYS"
    Set selected = STF_Selected(card)
    STF_ValidateModules selected
    For Each role In Array("contract", "invoice", "act")
        If role = "contract" Or STF_Exists(STF_VisualPath(CStr(role))) Then
            Set source = STF_OpenReadOnly(STF_VisualPath(CStr(role)))
            issue = STF_TemplateIssue(source.Content.Text, values)
            If role = "contract" And selected.Count = 0 And InStr(source.Content.Text, "{{MODULES}}") > 0 Then issue = "Выберите хотя бы один блок прав."
            source.Close wdDoNotSaveChanges
            If Len(issue) > 0 Then GoTo Invalid
        End If
    Next role
    For Each item In selected
        Set source = STF_OpenReadOnly(STF_Path(STF_Path(STF_Root(), "modules"), CStr(item) & ".docx"))
        issue = STF_TemplateIssue(source.Content.Text, values)
        source.Close wdDoNotSaveChanges
        If Len(issue) > 0 Then GoTo Invalid
    Next item
    On Error GoTo Failed
    Set output = VB_Clone(STF_VisualPath("contract"))
    Set marker = output.Content.Duplicate
    If marker.Find.Execute(FindText:="{{MODULES}}", MatchCase:=False, MatchWildcards:=False, Wrap:=wdFindStop) Then
        marker.Text = "": at = marker.Start
        For Each item In selected
            Set marker = output.Range(at, at): before = output.Content.End
            marker.InsertFile FileName:=STF_Path(STF_Path(STF_Root(), "modules"), CStr(item) & ".docx")
            at = at + output.Content.End - before
        Next item
    ElseIf selected.Count > 0 Then
        STF_Fail "В исходном договоре не назначено место вставки прав."
    End If
    For Each role In Array("invoice", "act")
        If STF_Exists(STF_VisualPath(CStr(role))) Then
            Set marker = output.Range(output.Content.End - 1, output.Content.End - 1)
            marker.InsertBreak wdSectionBreakNextPage
            Set marker = output.Range(output.Content.End - 1, output.Content.End - 1)
            marker.InsertFile FileName:=STF_VisualPath(CStr(role))
        End If
    Next role
    For Each item In Split(keys, ",")
        If Len(CStr(item)) > 0 Then
            STF_ReplaceField output, CStr(item), CStr(values(CStr(item)))
            STF_Set output, "field." & CStr(item), CStr(values(CStr(item)))
        End If
    Next item
    STF_Unfilled output: STF_NumberDocument output
    STF_Set output, "kind", "document": STF_Set output, "managed", "no": STF_Set output, "id", STF_NewID()
    output.Save
    output.Windows(1).Visible = True: output.Activate
    Exit Sub
Invalid:
    For row = 2 To card.Tables(1).Rows.Count
        issue = Replace(issue, STF_Cell(card.Tables(1).Cell(row, 3)), "«" & STF_Cell(card.Tables(1).Cell(row, 1)) & "»")
    Next row
    STF_Fail issue
Failed:
    message = Err.Description
    If Not output Is Nothing Then VB_Discard output
    STF_Fail "Сборка остановлена: " & message & ". Размеченные исходники не изменены."
End Sub

Public Sub STF_VisualEditBlock(ByVal moduleID As String)
    Dim snapshot As Document, doc As Document, block As String, item As Variant, target As Range
    Set snapshot = STF_OpenReadOnly(STF_Path(STF_Path(STF_Root(), "modules"), moduleID & ".docx"))
    If STF_Get(snapshot, "visual.profile") <> STF_VisualProfile() Then
        snapshot.Close wdDoNotSaveChanges
        STF_Fail "Этот блок относится к другому шаблону. Откройте его библиотеку отдельно."
    End If
    block = STF_Get(snapshot, "visual.block"): snapshot.Close wdDoNotSaveChanges
    STF_VisualOpenRights
    Set doc = ActiveDocument
    For Each item In Split(Trim$(STF_Get(doc, "visual.marks")), ",")
        If STF_Get(doc, "visual.kind." & CStr(item)) = "b" And STF_Get(doc, "visual.ref." & CStr(item)) = block Then
            Set target = STF_VisualRange(doc, CStr(item))
            If Not target Is Nothing Then target.Select: Exit Sub
        End If
    Next item
    STF_Fail "Блок удалён из исходной библиотеки. Обновите её список."
End Sub

Public Sub STF_VisualBlockActive(ByVal moduleID As String, ByVal enabled As Boolean)
    Dim snapshot As Document, doc As Document, opened As Document, block As String, owned As Boolean
    Set snapshot = STF_OpenReadOnly(STF_Path(STF_Path(STF_Root(), "modules"), moduleID & ".docx"))
    If STF_Get(snapshot, "visual.profile") <> STF_VisualProfile() Then
        snapshot.Close wdDoNotSaveChanges
        STF_Fail "Этот блок относится к другому шаблону. Откройте его библиотеку отдельно."
    End If
    block = STF_Get(snapshot, "visual.block"): snapshot.Close wdDoNotSaveChanges
    For Each opened In Documents
        If opened.FullName = STF_VisualPath("rights") Then Set doc = opened: Exit For
    Next opened
    If doc Is Nothing Then Set doc = Documents.Open(FileName:=STF_VisualPath("rights"), Visible:=False, AddToRecentFiles:=False): owned = True
    If Not doc.Saved Or doc.ReadOnly Then STF_Fail "Сохраните и закройте исходную библиотеку перед изменением статуса."
    If enabled Then STF_Set doc, "visual.block.active." & block, "yes" Else STF_Set doc, "visual.block.active." & block, "no"
    doc.Save
    If owned Then doc.Close wdDoNotSaveChanges
    STF_VisualRefreshRights
End Sub

Private Function VB_BlockOrder(ByVal doc As Document) As Collection
    Dim result As New Collection, ids() As String, positions() As Long, count As Long
    Dim item As Variant, target As Range, i As Long, j As Long, id As String, at As Long
    For Each item In Split(Trim$(STF_Get(doc, "visual.marks")), ",")
        If Len(CStr(item)) > 0 And STF_Get(doc, "visual.kind." & CStr(item)) = "b" Then
            Set target = STF_VisualRange(doc, CStr(item))
            If target Is Nothing Then STF_Fail "Потеряна граница блока прав."
            count = count + 1: ReDim Preserve ids(1 To count): ReDim Preserve positions(1 To count)
            ids(count) = CStr(item): positions(count) = target.Start
        End If
    Next item
    For i = 1 To count
        For j = i + 1 To count
            If positions(j) < positions(i) Then
                id = ids(i): ids(i) = ids(j): ids(j) = id
                at = positions(i): positions(i) = positions(j): positions(j) = at
            End If
        Next j
        result.Add ids(i)
    Next i
    Set VB_BlockOrder = result
End Function
