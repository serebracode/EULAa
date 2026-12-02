Option Explicit

Public Sub STF_FormatOutput(ByVal doc As Document)
    Dim table As Table, row As Row, cell As Cell, paragraph As Paragraph
    Dim width As Single, i As Long, parts As Variant, value As String, at As Long
    doc.Content.Font.Name = "Times New Roman"
    doc.Content.Font.Size = 11
    For Each paragraph In doc.Paragraphs
        value = Replace(paragraph.Range.Text, vbCr, "")
        If InStr(value, "единолично составил настоящий Акт") > 0 Then
            Do While Left$(paragraph.Range.Text, 1) = vbTab
                paragraph.Range.Characters(1).Delete
            Loop
            paragraph.Format.FirstLineIndent = 0
            paragraph.Format.LeftIndent = 0
            paragraph.Format.RightIndent = 0
        End If
        If Left$(Trim$(value), 8) = "г. Минск" Then
            at = InStrRev(value, vbTab)
            If at > 0 Then
                value = "г. Минск" & vbTab & Trim$(Mid$(value, at + 1))
                paragraph.Range.Text = value & vbCr
                With paragraph.Format
                    .LeftIndent = 0: .RightIndent = 0: .FirstLineIndent = 0
                    .Alignment = wdAlignParagraphLeft
                    .TabStops.ClearAll
                    width = paragraph.Range.Sections(1).PageSetup.PageWidth - paragraph.Range.Sections(1).PageSetup.LeftMargin - paragraph.Range.Sections(1).PageSetup.RightMargin
                    .TabStops.Add Position:=width, Alignment:=wdAlignTabRight
                End With
            End If
        End If
    Next paragraph
    For Each table In doc.Tables
        With table.Range.ParagraphFormat
            .FirstLineIndent = 0: .LeftIndent = 0: .RightIndent = 0
            .SpaceBefore = 0: .SpaceAfter = 0
            .LineSpacingRule = wdLineSpaceSingle
        End With
        table.Range.Font.Name = "Times New Roman"
        table.Range.Font.Size = 11
        If table.Rows(1).Cells.Count = 4 Then
            width = table.Range.Sections(1).PageSetup.PageWidth - table.Range.Sections(1).PageSetup.LeftMargin - table.Range.Sections(1).PageSetup.RightMargin
            parts = Array(0.045, 0.28, 0.445, 0.23)
            table.AllowAutoFit = False
            table.Rows.SetLeftIndent LeftIndent:=0, RulerStyle:=wdAdjustNone
            For Each row In table.Rows
                row.HeightRule = wdRowHeightAuto
                For Each cell In row.Cells
                    cell.VerticalAlignment = wdCellAlignVerticalCenter
                    cell.Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
                Next cell
                If row.Cells.Count = 4 Then
                    For i = 1 To 4
                        row.Cells(i).SetWidth ColumnWidth:=width * parts(i - 1), RulerStyle:=wdAdjustNone
                    Next i
                End If
            Next row
            table.TopPadding = 3: table.BottomPadding = 3
            table.LeftPadding = 4: table.RightPadding = 4
        End If
    Next table
End Sub
