Attribute VB_Name = "TestTocSectionTabs"
'@uses Lp_Set_Book_Page_Setup
'@uses Lp_Fit_Style_Tab_To_Sections
'@uses Lp_Section_Text_Width
'
' A TOC line's right (leader) tab lands at its own section's right margin (Jerry, 12/4/2026,
' after issue #63). Hidden scratch books, each first checked for the fault on the old behavior,
' so no case can pass on a book that never had it:
'   - a TOC on a page turned landscape in a portrait book: the line's tab is the style's 7.5",
'     the page's text is 10" wide;
'   - a whole-landscape book, 11 by 8.5 and 17 by 11: the style's tab is right, but a TOC line
'     with a hand-set tab also kept the template's old 7.5" right tab (adding a tab stop to a
'     line writes the style's right tab onto it - measured on the build box) and its page
'     number stopped there;
'   - a mirrored book with a half-inch gutter: the text starts an inch in, so it is 7" wide,
'     not the 7.5" the old width (page less the two margins) gave.
' Lp_Fit_Style_Tab_To_Sections runs TWICE in each. Every TOC line must end with ONE right tab,
' at its section's text width, with dots; a hand-set left tab must stay; the second run must
' change nothing. The style itself is never changed.
'
' Like TestPageSetupSections, the books are made Visible:=False, never touch the Selection, and
' are closed unsaved whatever happens.
'
' Version: 1.0  Date: 12/4/2026
'
Option Explicit

Public Function TestTocSectionTabs_Suite() As TestSuite
    Dim Suite As New TestSuite
    Suite.Description = "A TOC line's right tab is at its own section's margin"

    TestTocTabs_LandscapeSection Suite.Test("a TOC on a landscape page in a portrait book")
    TestTocTabs_WholeLandscape Suite.Test("whole-landscape book, 11 by 8.5: a TOC line with a tab of its own"), 11, 8.5
    TestTocTabs_WholeLandscape Suite.Test("whole-landscape book, 17 by 11: a TOC line with a tab of its own"), 17, 11
    TestTocTabs_Gutter Suite.Test("mirrored book with a gutter: the tabs leave out the gutter")

    Set TestTocSectionTabs_Suite = Suite
End Function

' The TOC 1 style with one right dotted tab at pos (points), as the template and the old attach
' leave it. Cleared one at a time, as the attach does.
Private Sub TestTocTabs_Style_Tab(ByVal d As Document, ByVal pos As Single)
    Dim i As Long
    With d.Styles(wdStyleTOC1).ParagraphFormat
        For i = .TabStops.Count To 1 Step -1
            .TabStops(i).Clear
        Next i
        .TabStops.Add Position:=pos, Alignment:=wdAlignTabRight, Leader:=wdTabLeaderDots
        .LeftIndent = 54
        .FirstLineIndent = -54
    End With
End Sub

Private Function TestTocTabs_Para(ByVal d As Document, ByVal prefix As String) As Paragraph
    Dim p As Paragraph
    For Each p In d.Paragraphs
        If Left$(p.Range.Text, Len(prefix)) = prefix Then
            Set TestTocTabs_Para = p
            Exit Function
        End If
    Next p
End Function

' Set right-aligned stops on the paragraph, left to right: "540/1 720/1" (position/leader).
Private Function TestTocTabs_Rights(ByVal p As Paragraph) As String
    Dim i As Long
    Dim s As String
    For i = 1 To p.TabStops.Count
        With p.TabStops(i)
            If .CustomTab And .Alignment = wdAlignTabRight Then
                s = s & IIf(s = "", "", " ") & Round(.Position, 0) & "/" & .Leader
            End If
        End With
    Next i
    TestTocTabs_Rights = s
End Function

Private Function TestTocTabs_Others(ByVal p As Paragraph) As String
    Dim i As Long
    Dim s As String
    For i = 1 To p.TabStops.Count
        With p.TabStops(i)
            If .CustomTab And .Alignment <> wdAlignTabRight Then
                s = s & IIf(s = "", "", " ") & Round(.Position, 0) & "/" & .Alignment
            End If
        End With
    Next i
    TestTocTabs_Others = s
End Function

Private Sub TestTocTabs_LandscapeSection(ByVal T As TestCase)
    Dim d As Document
    Dim r As Range
    Dim k As Long
    Dim stage As String
    On Error GoTo Failed
    stage = "making the scratch book"
    Set d = Documents.Add(Visible:=False)
    d.Content.Text = "PORT line" & vbTab & "3" & vbCr & "LAND line" & vbTab & "5" & vbCr & _
                     "HAND" & vbTab & "set" & vbTab & "7"
    TestTocTabs_Style_Tab d, 540
    d.Content.Style = d.Styles(wdStyleTOC1)
    ' A hand-set left tab at 2.5" on the third line.
    TestTocTabs_Para(d, "HAND").TabStops.Add Position:=180, Alignment:=wdAlignTabLeft
    Set r = TestTocTabs_Para(d, "LAND").Range
    r.Collapse wdCollapseStart
    r.InsertBreak wdSectionBreakNextPage
    d.Sections(2).PageSetup.Orientation = wdOrientLandscape
    stage = "running Lp_Set_Book_Page_Setup"
    Lp_Set_Book_Page_Setup d, 0.5, 0.5, 0.5, 0.5, False, 0, "P", 8.5, 11, True

    T.IsEqual d.Sections.Count, 2, "the scratch book has two sections"
    T.IsEqual TestTocTabs_Para(d, "LAND").Range.Sections(1).Index, 2, "the TOC line is in section 2"
    T.IsEqual TestTocTabs_Para(d, "HAND").Range.Sections(1).Index, 2, "the hand-tabbed line is in section 2"
    With d.Sections(2).PageSetup
        T.IsEqual .Orientation, wdOrientLandscape, "section 2 stays landscape"
        T.IsEqual Round(.PageWidth - .LeftMargin - .RightMargin - .Gutter, 0), 720, "section 2's text is 10 inch wide"
    End With
    T.IsEqual TestTocTabs_Rights(TestTocTabs_Para(d, "LAND")), "540/1", _
              "before: the landscape TOC line's right tab is at 7.5 inch (the fault)"

    For k = 1 To 2
        stage = "running Lp_Fit_Style_Tab_To_Sections, run " & k
        Lp_Fit_Style_Tab_To_Sections d, "TOC 1", wdTabLeaderDots, True
        stage = "reading the tabs, run " & k
        T.IsEqual TestTocTabs_Rights(TestTocTabs_Para(d, "PORT")), "540/1", "portrait line, run " & k & ": one dotted right tab at 7.5 inch"
        T.IsEqual TestTocTabs_Rights(TestTocTabs_Para(d, "LAND")), "720/1", "landscape line, run " & k & ": one dotted right tab at 10 inch"
        T.IsEqual TestTocTabs_Rights(TestTocTabs_Para(d, "HAND")), "720/1", "hand-tabbed line, run " & k & ": one dotted right tab at 10 inch"
        T.IsEqual TestTocTabs_Others(TestTocTabs_Para(d, "HAND")), "180/0", "hand-tabbed line, run " & k & ": its own left tab at 2.5 inch stays"
    Next k
    T.IsEqual d.Styles(wdStyleTOC1).ParagraphFormat.TabStops.Count, 1, "the style keeps one tab"
    T.IsEqual Round(d.Styles(wdStyleTOC1).ParagraphFormat.TabStops(1).Position, 0), 540, "the style's tab is still 7.5 inch"
    d.Close SaveChanges:=False
    Exit Sub
Failed:
    T.Fail "VBA error " & Err.Number & " while " & stage & " - " & Err.Description
    On Error Resume Next
    If Not d Is Nothing Then d.Close SaveChanges:=False
    Err.Clear
End Sub

Private Sub TestTocTabs_WholeLandscape(ByVal T As TestCase, ByVal wIn As Single, ByVal hIn As Single)
    Dim d As Document
    Dim k As Long
    Dim wanted As Long
    Dim stage As String
    On Error GoTo Failed
    stage = "making the scratch book"
    wanted = Round(InchesToPoints(wIn - 1), 0)
    Set d = Documents.Add(Visible:=False)
    d.Content.Text = "LINE one" & vbTab & "5" & vbCr & "HAND" & vbTab & "set" & vbTab & "7"
    ' The template's 7.5" tab, and a tab set by hand on the second line while it was there.
    TestTocTabs_Style_Tab d, 540
    d.Content.Style = d.Styles(wdStyleTOC1)
    TestTocTabs_Para(d, "HAND").TabStops.Add Position:=180, Alignment:=wdAlignTabLeft
    stage = "running Lp_Set_Book_Page_Setup"
    Lp_Set_Book_Page_Setup d, 0.5, 0.5, 0.5, 0.5, False, 0, "L", wIn, hIn, False
    ' What the attach's style step does: the style's tab at the text width.
    TestTocTabs_Style_Tab d, wanted

    T.IsEqual d.Sections(1).PageSetup.Orientation, wdOrientLandscape, "the book is landscape"
    T.IsEqual TestTocTabs_Rights(TestTocTabs_Para(d, "LINE")), wanted & "/1", "before: a plain TOC line already has the right tab"
    T.IsEqual TestTocTabs_Rights(TestTocTabs_Para(d, "HAND")), "540/1 " & wanted & "/1", _
              "before: the hand-tabbed line also kept the old 7.5 inch right tab (the fault)"

    For k = 1 To 2
        stage = "running Lp_Fit_Style_Tab_To_Sections, run " & k
        Lp_Fit_Style_Tab_To_Sections d, "TOC 1", wdTabLeaderDots, True
        stage = "reading the tabs, run " & k
        T.IsEqual TestTocTabs_Rights(TestTocTabs_Para(d, "LINE")), wanted & "/1", "plain line, run " & k & ": one dotted right tab at the margin"
        T.IsEqual TestTocTabs_Rights(TestTocTabs_Para(d, "HAND")), wanted & "/1", "hand-tabbed line, run " & k & ": one dotted right tab at the margin"
        T.IsEqual TestTocTabs_Others(TestTocTabs_Para(d, "HAND")), "180/0", "hand-tabbed line, run " & k & ": its own left tab stays"
    Next k
    d.Close SaveChanges:=False
    Exit Sub
Failed:
    T.Fail "VBA error " & Err.Number & " while " & stage & " - " & Err.Description
    On Error Resume Next
    If Not d Is Nothing Then d.Close SaveChanges:=False
    Err.Clear
End Sub

Private Sub TestTocTabs_Gutter(ByVal T As TestCase)
    Dim d As Document
    Dim st As Style
    Dim k As Long
    Dim stage As String
    On Error GoTo Failed
    stage = "making the scratch book"
    Set d = Documents.Add(Visible:=False)
    d.Content.Text = "LINE one" & vbTab & "5" & vbCr & "PGN" & vbTab & "14"
    TestTocTabs_Style_Tab d, 540
    Set st = d.Styles.Add("Print Pg Num", wdStyleTypeParagraph)
    st.ParagraphFormat.TabStops.Add Position:=540, Alignment:=wdAlignTabRight
    TestTocTabs_Para(d, "LINE").Style = d.Styles(wdStyleTOC1)
    TestTocTabs_Para(d, "PGN").Style = st
    stage = "running Lp_Set_Book_Page_Setup"
    Lp_Set_Book_Page_Setup d, 0.5, 0.5, 0.5, 0.5, True, 0.5, "P", 8.5, 11, False

    stage = "measuring the text"
    With d.Sections(1).PageSetup
        T.IsEqual .MirrorMargins, True, "the book has mirror margins"
        T.IsEqual Round(.PageWidth - .LeftMargin - .RightMargin, 0), 540, _
                  "before: page less the two margins - the old tab - is 7.5 inch"
    End With
    T.IsEqual Round(d.Paragraphs(1).Range.Characters(1).Information(wdHorizontalPositionRelativeToPage), 0), 72, _
              "the gutter moves the text an inch in on page 1, so the text is 7 inch wide (the fault)"
    T.IsEqual Round(Lp_Section_Text_Width(d.Sections(1).PageSetup), 0), 504, "the text width leaves out the gutter"

    For k = 1 To 2
        stage = "running Lp_Fit_Style_Tab_To_Sections, run " & k
        Lp_Fit_Style_Tab_To_Sections d, "TOC 1", wdTabLeaderDots, True
        Lp_Fit_Style_Tab_To_Sections d, "Print Pg Num", wdTabLeaderSpaces, False
        stage = "reading the tabs, run " & k
        T.IsEqual TestTocTabs_Rights(TestTocTabs_Para(d, "LINE")), "504/1", "TOC line, run " & k & ": one dotted right tab at 7 inch"
        T.IsEqual TestTocTabs_Rights(TestTocTabs_Para(d, "PGN")), "504/0", "page number line, run " & k & ": one right tab at 7 inch"
    Next k

    stage = "turning the mirror off"
    With d.Sections(1).PageSetup
        .MirrorMargins = False
        .Gutter = 0
    End With
    T.IsEqual Round(Lp_Section_Text_Width(d.Sections(1).PageSetup), 0), 540, "no gutter: the text width is 7.5 inch"
    d.Close SaveChanges:=False
    Exit Sub
Failed:
    T.Fail "VBA error " & Err.Number & " while " & stage & " - " & Err.Description
    On Error Resume Next
    If Not d Is Nothing Then d.Close SaveChanges:=False
    Err.Clear
End Sub
