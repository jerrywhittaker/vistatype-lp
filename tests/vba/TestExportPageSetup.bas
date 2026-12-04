Attribute VB_Name = "TestExportPageSetup"
'@uses Lp_Fill_Export_Doc
'
' Export Selected Text gives the new document the page setup of the section the selection is in
' (found while fixing issue #63, 12/4/2026). The export is a clone of the book, made by
' Documents.Add from the saved book; emptying it leaves ONE section with the page setup of the
' book's LAST section, and the old line "destDoc.PageSetup = srcDoc.PageSetup" copied nothing.
'
' A hidden scratch book is saved to %TEMP% with two sections that differ the way the reported
' book's did - section 1 portrait, 1 inch margins, no gutter, grid line pitch at 29 lines a page;
' section 2 landscape, half-inch margins, a quarter-inch gutter, at 15 lines - and the grid
' switched off again, which leaves the pitch behind in the file.
'
' FIRST the test proves the fault on that book, so it cannot pass on a book without it: the
' whole document's PageSetup refuses a margin (4608), and the OLD steps - empty the clone, paste
' a selection from section 1, "destDoc.PageSetup = srcDoc.PageSetup" - leave the export
' landscape. Then Lp_Fill_Export_Doc runs on a fresh clone for a selection inside section 1,
' inside section 2, and across both.
'
' The scratch books are made Visible:=False, the Selection is never touched, every document is
' closed unsaved and the saved scratch file is deleted whatever happens.
'
' Version: 1.0  Date: 12/4/2026
'
Option Explicit

Private Const EXPSU_FILE As String = "vt_test_export_pagesetup.docx"

Public Function TestExportPageSetup_Suite() As TestSuite
    Dim Suite As New TestSuite
    Suite.Description = "Export Selected Text keeps the selection's page setup (issue #63 follow-on)"

    TestExportPageSetup_All Suite.Test("the export has the page setup of the section the selection is in")

    Set TestExportPageSetup_Suite = Suite
End Function

Private Function ExpSu_Path() As String
    ExpSu_Path = Environ$("TEMP") & "\" & EXPSU_FILE
End Function

' Two sections differing in grid line pitch, orientation and margins, saved so it can be cloned.
Private Function ExpSu_Book() As Document
    Dim d As Document
    Dim r As Range

    Set d = Documents.Add(Visible:=False)
    d.Content.Text = "Section one, portrait" & vbCr & "Section two, landscape"
    Set r = d.Paragraphs(2).Range
    r.Collapse wdCollapseStart
    r.InsertBreak wdSectionBreakNextPage

    With d.Sections(1).PageSetup
        .TopMargin = 72: .BottomMargin = 72: .LeftMargin = 72: .RightMargin = 72
        ' Mirror margins belong to the whole document in Word, not to one section (measured
        ' 12/4/2026: turning it on in section 2 turned it on in section 1), so both have it.
        .MirrorMargins = True
        .Gutter = 0
        .LayoutMode = wdLayoutModeLineGrid
        .LinesPage = 29
        .LayoutMode = wdLayoutModeDefault
    End With
    With d.Sections(2).PageSetup
        .Orientation = wdOrientLandscape
        .TopMargin = 36: .BottomMargin = 36: .LeftMargin = 36: .RightMargin = 36
        .MirrorMargins = True
        .Gutter = 18
        .LayoutMode = wdLayoutModeLineGrid
        .LinesPage = 15
        .LayoutMode = wdLayoutModeDefault
    End With

    On Error Resume Next
    Kill ExpSu_Path()
    Err.Clear
    On Error GoTo 0
    d.SaveAs2 FileName:=ExpSu_Path(), FileFormat:=wdFormatXMLDocument
    Set ExpSu_Book = d
End Function

' The export document as the macro makes it: a hidden clone of the saved book.
Private Function ExpSu_Clone() As Document
    Set ExpSu_Clone = Documents.Add(Template:=ExpSu_Path(), Visible:=False)
End Function

Private Sub ExpSu_Check(ByVal T As TestCase, ByVal d As Document, ByVal k As Long, ByVal label As String, _
                        ByVal orient As Long, ByVal w As Single, ByVal h As Single, _
                        ByVal margin As Single, ByVal mirror As Boolean, ByVal gutter As Single)
    With d.Sections(k).PageSetup
        T.IsEqual .Orientation, orient, label & ": orientation"
        T.IsEqual Round(.PageWidth, 1), Round(w, 1), label & ": page width"
        T.IsEqual Round(.PageHeight, 1), Round(h, 1), label & ": page height"
        T.IsEqual Round(.TopMargin, 1), Round(margin, 1), label & ": top margin"
        T.IsEqual Round(.BottomMargin, 1), Round(margin, 1), label & ": bottom margin"
        T.IsEqual Round(.LeftMargin, 1), Round(margin, 1), label & ": left margin"
        T.IsEqual Round(.RightMargin, 1), Round(margin, 1), label & ": right margin"
        T.IsEqual .MirrorMargins, mirror, label & ": mirror margins"
        T.IsEqual Round(.Gutter, 1), Round(gutter, 1), label & ": gutter"
    End With
End Sub

Private Sub TestExportPageSetup_All(ByVal T As TestCase)
    Dim src As Document
    Dim d As Document
    Dim stage As String
    Dim errNum As Long
    Dim s2 As Long
    On Error GoTo Failed

    stage = "making and saving the scratch book"
    Set src = ExpSu_Book()
    T.IsEqual src.Sections.count, 2, "the scratch book has two sections"
    s2 = src.Sections(2).Range.Start

    ' THE FAULT, first. The whole document's PageSetup refuses a margin on this book (issue #63).
    stage = "checking the whole document's PageSetup refuses a margin"
    On Error Resume Next
    src.PageSetup.TopMargin = 72
    errNum = Err.Number
    Err.Clear
    On Error GoTo Failed
    T.IsEqual errNum, 4608, "the whole document's PageSetup refuses a margin (the #63 fault)"

    ' The old steps on a selection from section 1: the export comes out landscape.
    stage = "running the old export steps"
    Set d = ExpSu_Clone()
    d.Content.Delete
    d.Range(0, 0).FormattedText = src.Range(0, 7).FormattedText
    On Error Resume Next
    d.PageSetup = src.PageSetup
    Err.Clear
    On Error GoTo Failed
    T.IsEqual d.Sections(1).PageSetup.Orientation, wdOrientLandscape, _
        "before: the old export of a portrait page comes out landscape (the fault)"
    T.IsEqual Round(d.Sections(1).PageSetup.TopMargin, 1), 36, _
        "before: and with the last section's half-inch margin"
    d.Close SaveChanges:=False
    Set d = Nothing

    stage = "exporting a selection inside section 1"
    Set d = ExpSu_Clone()
    Lp_Fill_Export_Doc d, src.Range(0, 7)
    T.IsEqual d.Sections.count, 1, "inside section 1: one section"
    ExpSu_Check T, d, 1, "inside section 1", wdOrientPortrait, 612, 792, 72, True, 0
    d.Close SaveChanges:=False
    Set d = Nothing

    stage = "exporting a selection inside section 2"
    Set d = ExpSu_Clone()
    Lp_Fill_Export_Doc d, src.Range(s2, s2 + 7)
    T.IsEqual d.Sections.count, 1, "inside section 2: one section"
    ExpSu_Check T, d, 1, "inside section 2", wdOrientLandscape, 792, 612, 36, True, 18
    d.Close SaveChanges:=False
    Set d = Nothing

    ' Across the break: the cleanup takes the section break out, and the one section left
    ' takes the page setup of the section the selection starts in.
    stage = "exporting a selection across both sections"
    Set d = ExpSu_Clone()
    Lp_Fill_Export_Doc d, src.Range(0, s2 + 7)
    T.IsEqual d.Sections.count, 1, "across both: the section break is taken out"
    ExpSu_Check T, d, 1, "across both", wdOrientPortrait, 612, 792, 72, True, 0
    T.IsEqual Left$(d.Content.Text, 21), "Section one, portrait", "across both: section 1's text came over"
    T.IsEqual InStr(22, d.Content.Text, "Section") > 0, True, "across both: section 2's text came over"
    d.Close SaveChanges:=False
    Set d = Nothing

    src.Close SaveChanges:=False
    Set src = Nothing
    Kill ExpSu_Path()
    Exit Sub
Failed:
    T.Fail "VBA error " & Err.Number & " while " & stage & " - " & Err.Description
    On Error Resume Next
    If Not d Is Nothing Then d.Close SaveChanges:=False
    If Not src Is Nothing Then src.Close SaveChanges:=False
    Kill ExpSu_Path()
    Err.Clear
End Sub
