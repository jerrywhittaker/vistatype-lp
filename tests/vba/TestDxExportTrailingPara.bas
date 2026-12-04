Attribute VB_Name = "TestDxExportTrailingPara"
'@uses Dx_Cut_Export_To_Selection
'
' Braille Export Selected Text does not end the new file with an empty paragraph the transcriber
' did not select (12/4/2026, found while fixing issue #63). The export is a clone of the saved
' book, cut down to the selection by the bookmarks DxExportStart and DxExportEnd. The old cut
' stopped at the book's last paragraph mark, which Word will not delete, so every export that
' ended before the end of the book ended with an empty paragraph in the book's LAST paragraph's
' style - a blank line in the braille.
'
' Two hidden scratch books are saved to %TEMP%: one section, and three sections with each break
' on a line of its own. A third book has its breaks at the ends of paragraphs instead (Layout >
' Breaks typed at the end of a line). In every book the first paragraph is Heading 1, the third
' Heading 2 and the last Heading 3, and the second is indented half an inch.
'
' FIRST the test proves the fault, on both the one-section and the three-section book: the OLD
' steps - the cut, then "add a mark if the text does not end in one" - leave an empty last
' paragraph in Heading 3. A bookmark at the very end of a book is refused with 4608, which is
' why the macro's end bookmark now stops one short. Then Dx_Cut_Export_To_Selection runs on a
' fresh clone for each case. The Selection is never touched, every document is closed unsaved
' and the saved scratch file is deleted whatever happens.
'
' Version: 1.0  Date: 12/4/2026
'
Option Explicit

Private Const DXTP_FILE As String = "vt_test_dx_export_trailing.docx"

Public Function TestDxExportTrailingPara_Suite() As TestSuite
    Dim Suite As New TestSuite
    Suite.Description = "Braille Export Selected Text ends with the selection, not a blank line"

    TestDxExportTrailingPara_All Suite.Test("the export ends where the selection ends")

    Set TestDxExportTrailingPara_Suite = Suite
End Function

Private Function DxTp_Path() As String
    DxTp_Path = Environ$("TEMP") & "\" & DXTP_FILE
End Function

' The text with paragraph marks and section breaks made visible.
Private Function DxTp_Show(ByVal s As String) As String
    DxTp_Show = Replace(Replace(s, vbCr, "|"), Chr$(12), "<SB>")
End Function

' shape 0 = one section; 1 = each break on a line of its own; 2 = each break ends a paragraph.
Private Function DxTp_Book(ByVal shape As Long) As Document
    Dim d As Document
    Dim r As Range
    Dim i As Long

    Set d = Documents.Add(Visible:=False)
    d.Content.Text = "S1 A" & vbCr & "S1 B" & vbCr & "S2 A" & vbCr & vbCr & "S2 B" & vbCr & "S3 A" & vbCr & "S3 B"
    For i = 1 To d.Paragraphs.Count
        d.Paragraphs(i).Style = d.Styles(wdStyleNormal)
    Next i
    d.Paragraphs(1).Style = d.Styles(wdStyleHeading1)
    d.Paragraphs(2).LeftIndent = 36
    d.Paragraphs(3).Style = d.Styles(wdStyleHeading2)
    d.Paragraphs(d.Paragraphs.Count).Style = d.Styles(wdStyleHeading3)
    If shape = 1 Then
        Set r = d.Paragraphs(6).Range: r.Collapse wdCollapseStart: r.InsertBreak wdSectionBreakNextPage
        Set r = d.Paragraphs(3).Range: r.Collapse wdCollapseStart: r.InsertBreak wdSectionBreakNextPage
    ElseIf shape = 2 Then
        Set r = d.Paragraphs(5).Range: r.MoveEnd wdCharacter, -1: r.Collapse wdCollapseEnd: r.InsertBreak wdSectionBreakNextPage
        Set r = d.Paragraphs(2).Range: r.MoveEnd wdCharacter, -1: r.Collapse wdCollapseEnd: r.InsertBreak wdSectionBreakNextPage
    End If
    Set DxTp_Book = d
End Function

' Where a piece of text starts in the book, as a character position.
Private Function DxTp_At(ByVal d As Document, ByVal needle As String) As Long
    DxTp_At = InStr(d.Content.Text, needle) - 1
End Function

' The export as the macro makes it: bookmarks on the book, saved, cloned hidden. The end mark stops
' one short of the book's last paragraph mark, as the macro's does.
Private Function DxTp_Clone(ByVal src As Document, ByVal s As Long, ByVal e As Long) As Document
    If e > src.Content.End - 1 Then e = src.Content.End - 1
    If src.Bookmarks.Exists("DxExportStart") Then src.Bookmarks("DxExportStart").Delete
    If src.Bookmarks.Exists("DxExportEnd") Then src.Bookmarks("DxExportEnd").Delete
    src.Bookmarks.Add Name:="DxExportStart", Range:=src.Range(s, s)
    src.Bookmarks.Add Name:="DxExportEnd", Range:=src.Range(e, e)
    On Error Resume Next
    Kill DxTp_Path()
    Err.Clear
    On Error GoTo 0
    src.SaveAs2 FileName:=DxTp_Path(), FileFormat:=wdFormatXMLDocument
    Set DxTp_Clone = Documents.Add(Template:=DxTp_Path(), Visible:=False)
End Function

' The steps Version 1.4 of Dx_ExportSelectionToNewFile ran, kept here to prove the fault.
Private Sub DxTp_Old_Steps(ByVal destDoc As Document)
    Dim startPos As Long, endPos As Long
    startPos = destDoc.Bookmarks("DxExportStart").Range.Start
    endPos = destDoc.Bookmarks("DxExportEnd").Range.End
    If endPos < destDoc.Range.End - 1 Then destDoc.Range(endPos, destDoc.Range.End - 1).Delete
    If startPos > 0 Then destDoc.Range(0, startPos).Delete
    If Right(destDoc.Range.Text, 1) <> vbCr Then destDoc.Range.InsertAfter vbCr
End Sub

' One case through the new helper: the whole text, and the last paragraph's style and indent.
Private Sub DxTp_Case(ByVal T As TestCase, ByVal src As Document, ByVal label As String, _
                      ByVal s As Long, ByVal e As Long, ByVal wantText As String, _
                      ByVal wantStyle As String, ByVal wantIndent As Single)
    Dim d As Document
    Set d = DxTp_Clone(src, s, e)
    Dx_Cut_Export_To_Selection d
    T.IsEqual DxTp_Show(d.Content.Text), wantText, label & ": text"
    T.IsEqual CStr(d.Paragraphs.Last.Style), wantStyle, label & ": last paragraph's style"
    T.IsEqual d.Paragraphs.Last.LeftIndent, wantIndent, label & ": last paragraph's indent"
    T.IsEqual d.Bookmarks.Count, 0, label & ": no bookmarks left"
    d.Close SaveChanges:=False
End Sub

Private Sub TestDxExportTrailingPara_All(ByVal T As TestCase)
    Dim src As Document
    Dim d As Document
    Dim stage As String
    Dim errNum As Long
    Dim shape As Long
    Dim h1 As String, h2 As String, h3 As String, nm As String
    On Error GoTo Failed

    ' THE FAULT, first, on the one-section book and the three-section book alike.
    For shape = 0 To 1
        stage = "running the old steps on book shape " & shape
        Set src = DxTp_Book(shape)
        If shape = 1 Then T.IsEqual src.Sections.Count, 3, "the scratch book has three sections"
        h3 = src.Styles(wdStyleHeading3).NameLocal
        Set d = DxTp_Clone(src, 0, DxTp_At(src, "S1 B") + 5)
        DxTp_Old_Steps d
        T.IsEqual DxTp_Show(d.Content.Text), "S1 A|S1 B||", _
            "before, " & src.Sections.Count & " section(s): the old export ends with an empty paragraph (the fault)"
        T.IsEqual CStr(d.Paragraphs.Last.Style), h3, _
            "before, " & src.Sections.Count & " section(s): in the book's last paragraph's style"
        d.Close SaveChanges:=False
        Set d = Nothing
        Set d = DxTp_Clone(src, 0, DxTp_At(src, "S1 B") + 2)
        DxTp_Old_Steps d
        T.IsEqual DxTp_Show(d.Content.Text), "S1 A|S1||", _
            "before, " & src.Sections.Count & " section(s): mid-paragraph too (the fault)"
        d.Close SaveChanges:=False
        Set d = Nothing
        src.Close SaveChanges:=False
        Set src = Nothing
    Next shape

    ' A bookmark at the very end of a book is refused - why the end mark stops one short.
    stage = "checking a bookmark at the end of a book"
    Set src = DxTp_Book(0)
    On Error Resume Next
    src.Bookmarks.Add Name:="DxExportEnd", Range:=src.Range(src.Content.End, src.Content.End)
    errNum = Err.Number
    Err.Clear
    On Error GoTo Failed
    T.IsEqual errNum, 4608, "a bookmark at the very end of the book is refused (4608)"
    src.Close SaveChanges:=False
    Set src = Nothing

    ' THE CURE, on each book.
    For shape = 0 To 2
        stage = "exporting from book shape " & shape
        Set src = DxTp_Book(shape)
        h1 = src.Styles(wdStyleHeading1).NameLocal
        h2 = src.Styles(wdStyleHeading2).NameLocal
        h3 = src.Styles(wdStyleHeading3).NameLocal
        nm = src.Styles(wdStyleNormal).NameLocal

        DxTp_Case T, src, "shape " & shape & ", first section, mid-paragraph", _
            0, DxTp_At(src, "S1 B") + 2, "S1 A|S1|", nm, 36
        DxTp_Case T, src, "shape " & shape & ", first section, to the end of a paragraph's text", _
            0, DxTp_At(src, "S1 B") + 4, "S1 A|S1 B|", nm, 36
        ' The mark ending S1 B is a section break in shape 2; it becomes the export's last mark.
        DxTp_Case T, src, "shape " & shape & ", first section, with its paragraph mark", _
            0, DxTp_At(src, "S1 B") + 5, "S1 A|S1 B|", nm, 36
        DxTp_Case T, src, "shape " & shape & ", middle section, one paragraph with its mark", _
            DxTp_At(src, "S2 A"), DxTp_At(src, "S2 A") + 5, "S2 A|", h2, 0
        DxTp_Case T, src, "shape " & shape & ", middle section, a selected empty paragraph stays", _
            DxTp_At(src, "S2 A"), DxTp_At(src, "S2 A") + 6, "S2 A||", nm, 0
        DxTp_Case T, src, "shape " & shape & ", last section, middle paragraph with its mark", _
            DxTp_At(src, "S3 A"), DxTp_At(src, "S3 A") + 5, "S3 A|", nm, 0
        DxTp_Case T, src, "shape " & shape & ", last paragraph of the book, mark and all", _
            DxTp_At(src, "S3 B"), src.Content.End, "S3 B|", h3, 0
        If shape = 1 Then
            ' Across the break: the break was selected and stays.
            DxTp_Case T, src, "shape 1, across a section break", _
                DxTp_At(src, "S1 B"), DxTp_At(src, "S2 A") + 5, "S1 B|<SB>S2 A|", h2, 0
            ' Ending ON a break on a line of its own: neither the break nor its line is left.
            DxTp_Case T, src, "shape 1, first section and the break after it", _
                0, DxTp_At(src, "S2 A"), "S1 A|S1 B|", nm, 36
        End If
        src.Close SaveChanges:=False
        Set src = Nothing
    Next shape

    Kill DxTp_Path()
    Exit Sub
Failed:
    T.Fail "VBA error " & Err.Number & " while " & stage & " - " & Err.Description
    On Error Resume Next
    If Not d Is Nothing Then d.Close SaveChanges:=False
    If Not src Is Nothing Then src.Close SaveChanges:=False
    Kill DxTp_Path()
    Err.Clear
End Sub
