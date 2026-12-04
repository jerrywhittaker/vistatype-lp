Attribute VB_Name = "TestPageSetupSections"
'@uses Lp_Set_Book_Page_Setup
'@uses Lp_Fit_Style_Tab_To_Sections
'
' The attach's page setup goes on section by section (issue #63, 12/4/2026). A hidden scratch
' book is made with two sections whose document grid line pitch differs - section 1 at 29
' lines a page, section 2 turned landscape at 15 - and the grid then switched off again, which
' leaves the pitch behind in the file exactly as the reported book had it. On that book every
' assignment to the WHOLE document's PageSetup raises 4608 "Value out of range"; the test
' checks that first, so it cannot pass on a book that never had the fault. Then
' Lp_Set_Book_Page_Setup runs three ways:
'   - a re-attach of a portrait book: section 2 stays landscape, 11 by 8.5, and both sections
'     get half-inch margins, mirror, a quarter-inch gutter and no header or footer distance;
'   - a first attach of the same: section 2 is turned portrait, 8.5 by 11;
'   - a landscape (screen) book, 7.76 by 5.82: both sections landscape at that size.
' And the reference page number line on the landscape page (Jerry, 12/4/2026): a "Print Pg Num"
' paragraph in each section, the style's right tab at the portrait text width (7.5"), then
' Lp_Fit_Style_Tab_To_Sections run TWICE. Each paragraph must end with exactly one right tab at
' its own section's text width - 7.5" portrait, 10" landscape - and the second run must change
' nothing (no tabs piled up).
'
' Like TestPgTags, the scratch book is made Visible:=False, never touches the Selection, and
' is closed unsaved whatever happens.
'
' Version: 1.0  Date: 12/4/2026
'
Option Explicit

Public Function TestPageSetupSections_Suite() As TestSuite
    Dim Suite As New TestSuite
    Suite.Description = "Page setup goes on each section (issue #63)"

    TestPageSetup_Reattach Suite.Test("re-attach, portrait book: a landscape section stays landscape")
    TestPageSetup_FirstAttach Suite.Test("first attach, portrait book: every section turned portrait")
    TestPageSetup_Landscape Suite.Test("landscape (screen) book: every section landscape")
    TestPageSetup_PgNumTabs Suite.Test("the page number's right tab is at each section's own right margin")

    Set TestPageSetupSections_Suite = Suite
End Function

' Two sections differing in grid line pitch, section 2 landscape. Checks that the whole
' document's PageSetup refuses a margin, which is the fault being guarded against.
Private Function TestPageSetup_Book(ByVal T As TestCase) As Document
    Dim d As Document
    Dim r As Range
    Dim errNum As Long

    Set d = Documents.Add(Visible:=False)
    d.Content.Text = "Section one, portrait" & vbCr & "Section two, landscape"
    Set r = d.Paragraphs(2).Range
    r.Collapse wdCollapseStart
    r.InsertBreak wdSectionBreakNextPage

    d.Sections(2).PageSetup.Orientation = wdOrientLandscape
    d.Sections(1).PageSetup.LayoutMode = wdLayoutModeLineGrid
    d.Sections(1).PageSetup.LinesPage = 29
    d.Sections(2).PageSetup.LayoutMode = wdLayoutModeLineGrid
    d.Sections(2).PageSetup.LinesPage = 15
    d.Sections(1).PageSetup.LayoutMode = wdLayoutModeDefault
    d.Sections(2).PageSetup.LayoutMode = wdLayoutModeDefault

    T.IsEqual d.Sections.count, 2, "the scratch book has two sections"
    T.IsEqual d.Sections(2).PageSetup.Orientation, wdOrientLandscape, "section 2 starts landscape"

    On Error Resume Next
    d.PageSetup.TopMargin = InchesToPoints(1)
    errNum = Err.Number
    Err.Clear
    On Error GoTo 0
    T.IsEqual errNum, 4608, "the whole document's PageSetup refuses a margin (the fault)"

    Set TestPageSetup_Book = d
End Function

' The margins, mirror, gutter and header distances every section must end with.
Private Sub TestPageSetup_Check_Margins(ByVal T As TestCase, ByVal d As Document)
    Dim k As Long
    For k = 1 To d.Sections.count
        With d.Sections(k).PageSetup
            T.IsEqual Round(.TopMargin, 1), 36, "section " & k & " top margin is 0.5 inch"
            T.IsEqual Round(.BottomMargin, 1), 36, "section " & k & " bottom margin is 0.5 inch"
            T.IsEqual Round(.LeftMargin, 1), 36, "section " & k & " left margin is 0.5 inch"
            T.IsEqual Round(.RightMargin, 1), 36, "section " & k & " right margin is 0.5 inch"
            T.IsEqual .MirrorMargins, True, "section " & k & " has mirror margins"
            T.IsEqual Round(.Gutter, 1), 18, "section " & k & " has a 0.25 inch gutter"
            T.IsEqual Round(.HeaderDistance, 1), 0, "section " & k & " has no header distance"
            T.IsEqual Round(.FooterDistance, 1), 0, "section " & k & " has no footer distance"
        End With
    Next k
End Sub

Private Sub TestPageSetup_Check_Page(ByVal T As TestCase, ByVal d As Document, ByVal k As Long, _
                                     ByVal orient As Long, ByVal w As Single, ByVal h As Single)
    With d.Sections(k).PageSetup
        T.IsEqual .Orientation, orient, "section " & k & " orientation"
        T.IsEqual Round(.PageWidth, 1), Round(w, 1), "section " & k & " page width"
        T.IsEqual Round(.PageHeight, 1), Round(h, 1), "section " & k & " page height"
    End With
End Sub

Private Sub TestPageSetup_Reattach(ByVal T As TestCase)
    Dim d As Document
    Dim stage As String
    On Error GoTo Failed
    stage = "making the scratch book"
    Set d = TestPageSetup_Book(T)
    stage = "running Lp_Set_Book_Page_Setup"
    Lp_Set_Book_Page_Setup d, 0.5, 0.5, 0.5, 0.5, True, 0.25, "P", 8.5, 11, True
    stage = "reading the sections"
    TestPageSetup_Check_Margins T, d
    TestPageSetup_Check_Page T, d, 1, wdOrientPortrait, 612, 792
    TestPageSetup_Check_Page T, d, 2, wdOrientLandscape, 792, 612
    d.Close SaveChanges:=False
    Exit Sub
Failed:
    T.Fail "VBA error " & Err.Number & " while " & stage & " - " & Err.Description
    On Error Resume Next
    If Not d Is Nothing Then d.Close SaveChanges:=False
    Err.Clear
End Sub

Private Sub TestPageSetup_FirstAttach(ByVal T As TestCase)
    Dim d As Document
    Dim stage As String
    On Error GoTo Failed
    stage = "making the scratch book"
    Set d = TestPageSetup_Book(T)
    stage = "running Lp_Set_Book_Page_Setup"
    Lp_Set_Book_Page_Setup d, 0.5, 0.5, 0.5, 0.5, True, 0.25, "P", 8.5, 11, False
    stage = "reading the sections"
    TestPageSetup_Check_Margins T, d
    TestPageSetup_Check_Page T, d, 1, wdOrientPortrait, 612, 792
    TestPageSetup_Check_Page T, d, 2, wdOrientPortrait, 612, 792
    d.Close SaveChanges:=False
    Exit Sub
Failed:
    T.Fail "VBA error " & Err.Number & " while " & stage & " - " & Err.Description
    On Error Resume Next
    If Not d Is Nothing Then d.Close SaveChanges:=False
    Err.Clear
End Sub

Private Sub TestPageSetup_Landscape(ByVal T As TestCase)
    Dim d As Document
    Dim stage As String
    On Error GoTo Failed
    stage = "making the scratch book"
    Set d = TestPageSetup_Book(T)
    stage = "running Lp_Set_Book_Page_Setup"
    Lp_Set_Book_Page_Setup d, 0.5, 0.5, 0.5, 0.5, True, 0.25, "L", 7.76, 5.82, True
    stage = "reading the sections"
    TestPageSetup_Check_Margins T, d
    TestPageSetup_Check_Page T, d, 1, wdOrientLandscape, InchesToPoints(7.76), InchesToPoints(5.82)
    TestPageSetup_Check_Page T, d, 2, wdOrientLandscape, InchesToPoints(7.76), InchesToPoints(5.82)
    d.Close SaveChanges:=False
    Exit Sub
Failed:
    T.Fail "VBA error " & Err.Number & " while " & stage & " - " & Err.Description
    On Error Resume Next
    If Not d Is Nothing Then d.Close SaveChanges:=False
    Err.Clear
End Sub

Private Sub TestPageSetup_PgNumTabs(ByVal T As TestCase)
    Dim d As Document
    Dim st As Style
    Dim stage As String
    Dim k As Long
    Dim p1 As Paragraph, p2 As Paragraph
    On Error GoTo Failed
    stage = "making the scratch book"
    Set d = TestPageSetup_Book(T)
    Set st = d.Styles.Add("Print Pg Num", wdStyleTypeParagraph)
    st.ParagraphFormat.TabStops.Add Position:=540, Alignment:=wdAlignTabRight
    ' Paragraph 2 is the section break's own; the landscape text is the first of section 2.
    Set p1 = d.Sections(1).Range.Paragraphs(1)
    Set p2 = d.Sections(2).Range.Paragraphs(1)
    p1.Style = st
    p2.Style = st
    stage = "running Lp_Set_Book_Page_Setup"
    Lp_Set_Book_Page_Setup d, 0.5, 0.5, 0.5, 0.5, False, 0, "P", 8.5, 11, True
    T.IsEqual Round(p2.TabStops(1).Position, 1), 540, "before: the landscape page number stops at 7.5 inch"
    For k = 1 To 2
        stage = "running Lp_Fit_Style_Tab_To_Sections, run " & k
        Lp_Fit_Style_Tab_To_Sections d, "Print Pg Num", wdTabLeaderSpaces, False
        stage = "reading the tabs, run " & k
        TestPageSetup_Check_Tab T, p1, 540, "portrait, run " & k
        TestPageSetup_Check_Tab T, p2, 720, "landscape, run " & k
    Next k
    T.IsEqual d.Styles("Print Pg Num").ParagraphFormat.TabStops.Count, 1, "the style keeps one tab"
    T.IsEqual Round(d.Styles("Print Pg Num").ParagraphFormat.TabStops(1).Position, 1), 540, "the style's tab is still 7.5 inch"
    d.Close SaveChanges:=False
    Exit Sub
Failed:
    T.Fail "VBA error " & Err.Number & " while " & stage & " - " & Err.Description
    On Error Resume Next
    If Not d Is Nothing Then d.Close SaveChanges:=False
    Err.Clear
End Sub

' Word's TabStops also lists its default stops past the last set one (CustomTab False), so only
' the set ones are counted.
Private Sub TestPageSetup_Check_Tab(ByVal T As TestCase, ByVal p As Paragraph, ByVal wanted As Single, _
                                    ByVal label As String)
    Dim i As Long
    Dim n As Long
    Dim pos As Single
    Dim align As Long
    For i = 1 To p.TabStops.Count
        If p.TabStops(i).CustomTab Then
            n = n + 1
            pos = p.TabStops(i).Position
            align = p.TabStops(i).Alignment
        End If
    Next i
    T.IsEqual n, 1, label & ": one tab stop set"
    T.IsEqual Round(pos, 1), Round(wanted, 1), label & ": at the section's right margin"
    T.IsEqual align, wdAlignTabRight, label & ": right-aligned"
End Sub
