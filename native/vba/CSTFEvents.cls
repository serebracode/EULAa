Option Explicit
Public WithEvents App As Word.Application

Private Sub App_DocumentBeforeSave(ByVal Doc As Document, SaveAsUI As Boolean, Cancel As Boolean)
    On Error GoTo Failed
    If gSTFWriting Or SaveAsUI Then Exit Sub
    If STF_Get(Doc, "managed") <> "yes" And Not STF_LibrarySource(Doc.FullName) Then Exit Sub
    If STF_Get(Doc, "externalChanged") = "yes" Then
        Cancel = True
        STF_Fail "GitHub обновил этот шаблон или модуль. Откройте его заново из библиотеки или сохраните свои правки отдельным DOCX через Сохранить как."
    End If
    If STF_Get(Doc, "managed") <> "yes" Then Exit Sub
    ' Each ordinary Save creates a new revision; an archived DOCX is never overwritten.
    Cancel = True
    STF_SaveLibrary Doc
    Exit Sub
Failed:
    Cancel = True
    MsgBox "Сохранение в библиотеку не выполнено: " & Err.Description & vbCr & "Предыдущие редакции сохранены.", vbExclamation, "STF License Builder"
End Sub

Private Sub App_DocumentOpen(ByVal Doc As Document)
    Dim id As String, head As String, latest As String, wasSaved As Boolean
    On Error GoTo Done
    If Doc.ReadOnly Then Exit Sub
    If STF_Get(Doc, "managed") <> "yes" And Not STF_LibrarySource(Doc.FullName) Then Exit Sub
    wasSaved = Doc.Saved
    STF_Set Doc, "externalChanged", "no"
    Doc.Saved = wasSaved
    If STF_Get(Doc, "managed") <> "yes" Then Exit Sub
    id = Trim$(STF_Get(Doc, "id"))
    If Not STF_ValidID(id) Then Exit Sub
    head = STF_Head(id)
    If Len(head) = 0 Then Exit Sub
    latest = STF_Path(STF_Path(STF_Path(STF_Root(), "documents"), id), head & ".docx")
    If Doc.FullName = latest Then STF_Set Doc, "revision", head
Done:
End Sub
