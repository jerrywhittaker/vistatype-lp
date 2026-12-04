Attribute VB_Name = "TestImportPageNumTabs"
'@uses Lp_Set_Book_Page_Setup
'@uses Lp_Fit_Page_Number_And_TOC_Tabs
'
' Import Selected Text (large print): reference page numbers and TOC lines imported from a
' portrait document reach the margin of the landscape page they land on (reported by Jerry,
' 12/4/2026, on 3.0.754).
'
' A portrait source is saved to %TEMP% and put into a hidden book with the import's own steps 3,
' 5 and 6 - open it hidden, leave off its last paragraph marks, Range.FormattedText - which is
' everything the import does to the text apart from Normalize Styles (which sets no tab stop).
' The import macro itself cannot run here: it opens a file dialog.
'   - a portrait book with a landscape section: the imported lines take the book's style tab,
'     section 1's 7.5", on a 10" page;
'   - a whole-landscape book: a line that carries a right tab of its own brings it along, and
'     its number stops there.
' Each book is checked for the fault first, so neither case can pass on a book without it. Then
' Lp_Fit_Page_Number_And_TOC_Tabs runs TWICE (a second import, or a later attach): every line
' must end with ONE right tab at its own section's margin, a hand-set left tab must stay, the
' second run must change nothing, and the book's styles must be what they were.
'
' Hidden books, never the Selection, closed unsaved; the scratch file is deleted.
'
' Version: 1.0  Date: 12/4/2026
'
Option Explicit

Private Const IMPTAB_FILE As String = "VtTestImportPageNumTabs.docx"

Public Function TestImportPageNumTabs_Suite() As TestSuite
    Dim Suite As New TestSuite
    Suite.Description = "Import Selected Text: page numbers and TOC lines reach the margin"

    TestImpTab_MixedBook Suite.Test("into a landscape section of a portrait book")
    TestImpTab_LandscapeBook Suite.Test("into a whole-landscape book: a line with a tab of its own")

    Set TestImportPageNumTabs_Suite = Suite
End Function

Private Function ImpTab_Path() As String
    ImpTab_Path = Environ$("TEMP") & "\" & IMPTAB_FILE
End Function

' One right tab at pos on the style, as the template and the attach leave it.
Private Sub ImpTab_Style_Tab(ByVal d As Document, ByVal sName As String, ByVal pos As Single, ByVal ldr As Long)
    Dim i As Long
    With d.Styles(sName).ParagraphFormat
        For i = .TabStops.Count To 1 Step -1
            .TabStops(i).Clear
        Next i
        .TabStops.Add Position:=pos, Alignment:=wdAlignTabRight, Leader:=ldr
    End With
End Sub

' A book with the two styles the fitting reads, both tabs at pos.
Private Function ImpTab_New_Book(ByVal pos As Single) As Document
    Dim d As Document
    Set d = Documents.Add(Visible:=False)
    d.Styles.Add "Print Pg Num", wdStyleTypeParagraph
    ImpTab_Style_Tab d, "Print Pg Num", pos, wdTabLeaderSpaces
    ImpTab_Style_Tab d, "TOC 1", pos, wdTabLeaderDots
    Set ImpTab_New_Book = d
End Function

Private Function ImpTab_Para(ByVal d As Document, ByVal prefix As String) As Paragraph
    Dim p As Paragraph
    For Each p In d.Paragraphs
        If Left$(p.Range.Text, Len(prefix)) = prefix Then
            Set ImpTab_Para = p
            Exit Function
        End If
    Next p
End Function

' Set right-aligned stops, left to right: "540/0 720/0" (position/leader).
Private Function ImpTab_Rights(ByVal ts As TabStops) As String
    Dim i As Long
    Dim s As String
    For i = 1 To ts.Count
        With ts(i)
            If .CustomTab And .Alignment = wdAlignTabRight Then
                s = s & IIf(s = "", "", " ") & Round(.Position, 0) & "/" & .Leader
            End If
        End With
    Next i
    ImpTab_Rights = s
End Function

Private Function ImpTab_Others(ByVal p As Paragraph) As String
    Dim i As Long
    Dim s As String
    For i = 1 To p.TabStops.Count
        With p.TabStops(i)
            If .CustomTab And .Alignment <> wdAlignTabRight Then
                s = s & IIf(s = "", "", " ") & Round(.Position, 0) & "/" & .Alignment
            End If
        End With
    Next i
    ImpTab_Others = s
End Function

' The portrait source: 8.5 by 11, half-inch margins, both styles at 7.5". ownTab > 0 gives the
' line "SPGB" a right tab of its own at that position, the style's cleared on it.
Private Sub ImpTab_Save_Source(ByVal ownTab As Single)
    Dim s As Document
    Dim p As Paragraph
    Dim i As Long
    Set s = ImpTab_New_Book(540)
    Lp_Set_Book_Page_Setup s, 0.5, 0.5, 0.5, 0.5, False, 0, "P", 8.5, 11, False
    s.Content.Text = "SRC body." & vbCr & "SPGA 12" & vbTab & "pn12" & vbCr & _
                     "STOCA Chapter one" & vbTab & "5" & vbCr & "STOCB" & vbTab & "hand" & vbTab & "7" & vbCr & _
                     "SPGB 13" & vbTab & "pn13" & vbCr & "SRC end."
    s.Content.Style = s.Styles(wdStyleNormal)
    ImpTab_Para(s, "SPGA").Style = s.Styles("Print Pg Num")
    ImpTab_Para(s, "SPGB").Style = s.Styles("Print Pg Num")
    ImpTab_Para(s, "STOCA").Style = s.Styles("TOC 1")
    ImpTab_Para(s, "STOCB").Style = s.Styles("TOC 1")
    ImpTab_Para(s, "STOCB").TabStops.Add Position:=180, Alignment:=wdAlignTabLeft
    If ownTab > 0 Then
        Set p = ImpTab_Para(s, "SPGB")
        For i = p.TabStops.Count To 1 Step -1
            If p.TabStops(i).CustomTab Then p.TabStops(i).Clear
        Next i
        p.TabStops.Add Position:=ownTab, Alignment:=wdAlignTabRight
    End If
    On Error Resume Next
    Kill ImpTab_Path()
    On Error GoTo 0
    s.SaveAs2 FileName:=ImpTab_Path(), FileFormat:=wdFormatXMLDocument
    s.Close SaveChanges:=False
End Sub

' The import's steps 3, 5 and 6, at the start of the paragraph that begins with prefix.
Private Sub ImpTab_Import(ByVal d As Document, ByVal prefix As String)
    Dim src As Document
    Dim sourceRange As Range
    Dim targetRange As Range
    Set targetRange = ImpTab_Para(d, prefix).Range
    targetRange.Collapse wdCollapseStart
    Set src = Documents.Open(FileName:=ImpTab_Path(), Visible:=False)
    Set sourceRange = src.Content
    Do While sourceRange.Characters.Count > 1 And _
       (sourceRange.Characters.Last.Previous.Text = vbCr)
        sourceRange.End = sourceRange.End - 1
    Loop
    targetRange.FormattedText = sourceRange.FormattedText
    src.Close SaveChanges:=False
End Sub

Private Sub TestImpTab_MixedBook(ByVal T As TestCase)
    Dim d As Document
    Dim r As Range
    Dim k As Long
    Dim nm As Variant
    Dim stage As String
    On Error GoTo Failed
    stage = "saving the portrait source"
    ImpTab_Save_Source 0
    stage = "making the book"
    Set d = ImpTab_New_Book(540)
    d.Content.Text = "M1 text." & vbCr & "MPG1 2" & vbTab & "pn2" & vbCr & "M2 text." & vbCr & _
                     "MPG2 3" & vbTab & "pn3" & vbCr & "M2 insert here." & vbCr & "M2 end."
    d.Content.Style = d.Styles(wdStyleNormal)
    ImpTab_Para(d, "MPG1").Style = d.Styles("Print Pg Num")
    ImpTab_Para(d, "MPG2").Style = d.Styles("Print Pg Num")
    Set r = ImpTab_Para(d, "M2 text").Range
    r.Collapse wdCollapseStart
    r.InsertBreak wdSectionBreakNextPage
    d.Sections(2).PageSetup.Orientation = wdOrientLandscape
    Lp_Set_Book_Page_Setup d, 0.5, 0.5, 0.5, 0.5, False, 0, "P", 8.5, 11, True
    ' The book as the attach leaves it: its own landscape line already at 10".
    Lp_Fit_Page_Number_And_TOC_Tabs d
    T.IsEqual ImpTab_Rights(ImpTab_Para(d, "MPG2").TabStops), "720/0", "before: the book's own landscape line is at 10 inch"

    stage = "importing"
    ImpTab_Import d, "M2 insert"
    For Each nm In Array("SPGA", "STOCA", "STOCB", "SPGB")
        T.IsEqual ImpTab_Para(d, nm).Range.Sections(1).Index, 2, nm & " landed in the landscape section"
    Next nm
    T.IsEqual ImpTab_Rights(ImpTab_Para(d, "SPGA").TabStops), "540/0", _
              "before: an imported page number line stops at 7.5 inch on a 10 inch page (the fault)"
    T.IsEqual ImpTab_Rights(ImpTab_Para(d, "STOCA").TabStops), "540/1", _
              "before: an imported TOC line stops at 7.5 inch on a 10 inch page (the fault)"

    For k = 1 To 2
        stage = "running Lp_Fit_Page_Number_And_TOC_Tabs, run " & k
        Lp_Fit_Page_Number_And_TOC_Tabs d
        stage = "reading the tabs, run " & k
        T.IsEqual ImpTab_Rights(ImpTab_Para(d, "MPG1").TabStops), "540/0", "the book's portrait line, run " & k & ": 7.5 inch"
        T.IsEqual ImpTab_Rights(ImpTab_Para(d, "MPG2").TabStops), "720/0", "the book's landscape line, run " & k & ": 10 inch"
        T.IsEqual ImpTab_Rights(ImpTab_Para(d, "SPGA").TabStops), "720/0", "imported page number line, run " & k & ": one right tab at 10 inch"
        T.IsEqual ImpTab_Rights(ImpTab_Para(d, "SPGB").TabStops), "720/0", "second imported page number line, run " & k & ": one right tab at 10 inch"
        T.IsEqual ImpTab_Rights(ImpTab_Para(d, "STOCA").TabStops), "720/1", "imported TOC line, run " & k & ": one dotted right tab at 10 inch"
        T.IsEqual ImpTab_Rights(ImpTab_Para(d, "STOCB").TabStops), "720/1", "imported hand-tabbed TOC line, run " & k & ": one dotted right tab at 10 inch"
        T.IsEqual ImpTab_Others(ImpTab_Para(d, "STOCB")), "180/0", "imported hand-tabbed TOC line, run " & k & ": its left tab at 2.5 inch stays"
    Next k
    T.IsEqual ImpTab_Rights(d.Styles("Print Pg Num").ParagraphFormat.TabStops), "540/0", "the book's Print Pg Num style is unchanged"
    T.IsEqual ImpTab_Rights(d.Styles("TOC 1").ParagraphFormat.TabStops), "540/1", "the book's TOC 1 style is unchanged"
    d.Close SaveChanges:=False
    Kill ImpTab_Path()
    Exit Sub
Failed:
    T.Fail "VBA error " & Err.Number & " while " & stage & " - " & Err.Description
    On Error Resume Next
    If Not d Is Nothing Then d.Close SaveChanges:=False
    Kill ImpTab_Path()
    Err.Clear
End Sub

Private Sub TestImpTab_LandscapeBook(ByVal T As TestCase)
    Dim d As Document
    Dim k As Long
    Dim stage As String
    On Error GoTo Failed
    stage = "saving the portrait source"
    ' SPGB carries a right tab of its own at 6.5 inch.
    ImpTab_Save_Source 468
    stage = "making the book"
    Set d = ImpTab_New_Book(720)
    Lp_Set_Book_Page_Setup d, 0.5, 0.5, 0.5, 0.5, False, 0, "L", 11, 8.5, False
    d.Content.Text = "TGT before." & vbCr & "TGT insert here." & vbCr & "TGT end."
    d.Content.Style = d.Styles(wdStyleNormal)

    stage = "importing"
    ImpTab_Import d, "TGT insert"
    T.IsEqual ImpTab_Rights(ImpTab_Para(d, "SPGA").TabStops), "720/0", _
              "before: a line on the style alone takes this book's style, 10 inch"
    T.IsEqual ImpTab_Rights(ImpTab_Para(d, "SPGB").TabStops), "468/0 720/0", _
              "before: the line's own 6.5 inch tab came with it, and its number stops there (the fault)"

    For k = 1 To 2
        stage = "running Lp_Fit_Page_Number_And_TOC_Tabs, run " & k
        Lp_Fit_Page_Number_And_TOC_Tabs d
        stage = "reading the tabs, run " & k
        T.IsEqual ImpTab_Rights(ImpTab_Para(d, "SPGA").TabStops), "720/0", "page number line, run " & k & ": one right tab at 10 inch"
        T.IsEqual ImpTab_Rights(ImpTab_Para(d, "SPGB").TabStops), "720/0", "line with its own tab, run " & k & ": one right tab at 10 inch"
        T.IsEqual ImpTab_Rights(ImpTab_Para(d, "STOCB").TabStops), "720/1", "hand-tabbed TOC line, run " & k & ": one dotted right tab at 10 inch"
        T.IsEqual ImpTab_Others(ImpTab_Para(d, "STOCB")), "180/0", "hand-tabbed TOC line, run " & k & ": its left tab stays"
    Next k
    T.IsEqual ImpTab_Rights(d.Styles("Print Pg Num").ParagraphFormat.TabStops), "720/0", "the book's Print Pg Num style is unchanged"
    d.Close SaveChanges:=False
    Kill ImpTab_Path()
    Exit Sub
Failed:
    T.Fail "VBA error " & Err.Number & " while " & stage & " - " & Err.Description
    On Error Resume Next
    If Not d Is Nothing Then d.Close SaveChanges:=False
    Kill ImpTab_Path()
    Err.Clear
End Sub
