Attribute VB_Name = "TestAltText"
'@uses Lp_Alt_Tidy
'@uses Lp_Alt_Label
'@uses Lp_Alt_Drop_Auto_Line
'@uses Lp_Alt_Tally
'@uses Dx_Alt_Tally
'@uses Dx_Alt_Summary
'@uses Lp_Alt_Summary
'@uses Lp_Alt_How_Many
'@uses Lp_Alt_Collect
'@uses Lp_Alt_Read
'@uses Lp_Alt_Write
'@uses Lp_Alt_To_Box
'@uses Lp_Alt_Apart
'@uses Lp_Alt_Convert_Hits
'@uses Lp_Alt_Delete_Hits
'@uses Lp_Rvp_Prefix_Get
'@uses Lp_Rvp_Insert_Prefix
'
' Alt-Text on the large print tab (438 to 441), Jerry, 12/27/2026: the words the box shows, and in
' a hidden scratch book of its own, real pictures - two in one paragraph, one with no Alt-Text, one
' floating, one that ends the book - listed in order, their Alt-Text moved into boxes below them in
' the order of the pictures, and deleted, each with ONE Ctrl+Z putting everything back.
'
' The scratch book is the same exception TestReviewProdnotes makes (README.md): Visible:=False, no
' Selection, no table, no template. The picture is a small .bmp the test writes in %TEMP%.
'
' Version: 1.1  Date: 12/29/2026 - braille: Alt-Text to TranscriberNote (453, 454)
' Version: 1.0  Date: 12/27/2026
'
Option Explicit

Public Function TestAltText_Suite() As TestSuite
    Dim Suite As New TestSuite
    Suite.Description = "The pictures' Alt-Text is reviewed, moved into boxes and deleted"

    With Suite.Test("Alt-Text comes out as clean paragraphs")
        .IsEqual Lp_Alt_Tidy("  A cat.  "), "A cat."
        .IsEqual Lp_Alt_Tidy("A cat." & vbCrLf & vbCrLf & "Description automatically generated"), _
                 "A cat." & vbCr & "Description automatically generated"
        .IsEqual Lp_Alt_Tidy("A" & vbLf & "B" & Chr$(11) & "C" & vbTab & "D"), "A" & vbCr & "B" & vbCr & "C D"
        .IsEqual Lp_Alt_Tidy(" " & vbCrLf & " "), ""
        .IsEqual Lp_Alt_Tidy(""), ""
    End With

    With Suite.Test("Word's own line about automatic Alt-Text is not printed")
        .IsEqual Lp_Alt_Drop_Auto_Line("A cat." & vbCr & "Description automatically generated"), "A cat."
        .IsEqual Lp_Alt_Drop_Auto_Line("A cat." & vbCr & "AI-generated content may be incorrect."), "A cat."
        .IsEqual Lp_Alt_Drop_Auto_Line("A cat." & vbCr & "On a mat."), "A cat." & vbCr & "On a mat."
        .IsEqual Lp_Alt_Drop_Auto_Line("Description automatically generated"), "Description automatically generated"
    End With

    With Suite.Test("a box never has the indent of the style, or of the box above or below")
        .IsEqual Lp_Alt_Apart(0, 0, 0), 0.5
        .IsEqual Lp_Alt_Apart(0, 0.5, 0), 1
        .IsEqual Lp_Alt_Apart(0, 0.5, 1), 1.5
        .IsEqual Lp_Alt_Apart(9, -1000, 9), 9.5
    End With

    With Suite.Test("the box and its messages say which, and what was done")
        .IsEqual Lp_Alt_Label(3, 1200), "Alt-Text 3 of 1,200"
        .IsEqual Lp_Alt_Tally(4, 2, 1, 3), "Edited: 4     Deleted: 2     Box Red: 1     Box Blue: 3"
        .IsEqual Lp_Alt_How_Many(1), "1 picture"
        .IsEqual Lp_Alt_How_Many(1200), "1,200 pictures"
        .IsEqual InStr(Lp_Alt_Summary(0, 0, 0, 0), "Ctrl+Z"), 0
        .IsEqual (InStr(Lp_Alt_Summary(1, 0, 0, 0), "Ctrl+Z") > 0), True
    End With

    TestAltText_In_A_Book Suite.Test("in a scratch book: pictures listed, converted, deleted, one undo each")

    TestAltText_Breaks_And_Styles Suite.Test("in a scratch book: a page break stays below the box, and no character style comes along")

    With Suite.Test("the braille box says TN Style")
        .IsEqual Dx_Alt_Tally(4, 2, 1200), "Edited: 4     Deleted: 2     TN Style: 1,200"
        .IsEqual InStr(Dx_Alt_Summary(0, 0, 0), "Ctrl+Z"), 0
        .IsEqual (InStr(Dx_Alt_Summary(0, 0, 1), "Ctrl+Z") > 0), True
    End With

    TestAltText_To_TN Suite.Test("in a scratch book: Alt-Text to TranscriberNote, with nothing of large print's")

    Set TestAltText_Suite = Suite
End Function

' Writes a 2 x 2 picture and gives back its path.
Private Function TestAlt_Bmp() As String
    Dim b(0 To 69) As Byte
    Dim f As Integer
    Dim i As Long

    b(0) = 66: b(1) = 77: b(2) = 70: b(10) = 54
    b(14) = 40: b(18) = 2: b(22) = 2: b(26) = 1: b(28) = 24: b(34) = 16
    For i = 54 To 69
        b(i) = 90
    Next i
    TestAlt_Bmp = Environ$("TEMP") & "\VistaType-alttext-test.bmp"
    On Error Resume Next
    Kill TestAlt_Bmp
    On Error GoTo 0
    f = FreeFile
    Open TestAlt_Bmp For Binary Access Write As #f
    Put #f, 1, b
    Close #f
End Function

Private Sub TestAlt_Add(ByVal d As Document, ByVal bmp As String, ByVal at As Long, ByVal words As String)
    Dim s As InlineShape

    Set s = d.InlineShapes.AddPicture(fileName:=bmp, LinkToFile:=False, SaveWithDocument:=True, _
                                      Range:=d.Range(at, at))
    s.AlternativeText = words
End Sub

Private Function TestAlt_Para(ByVal d As Document, ByVal n As Long) As String
    TestAlt_Para = Replace(d.Paragraphs(n).Range.Text, vbCr, "")
End Function

' 1 picture, page break  2 picture, then words in a blue character style
Private Sub TestAltText_Breaks_And_Styles(ByVal T As TestCase)
    Dim d As Document
    Dim stRed As Style, stBlueWords As Style
    Dim hits As Collection
    Dim bmp As String, stage As String, red As String
    Dim brk As Range

    On Error GoTo Failed
    stage = "making the scratch book"
    bmp = TestAlt_Bmp()
    red = Lp_Rvp_Prefix_Get("Box Red")
    If red <> "" Then red = red & " "
    Set d = Documents.Add(Visible:=False)
    Set stRed = d.Styles.Add("Box Red", wdStyleTypeParagraph)
    stRed.Font.Size = 28
    Set stBlueWords = d.Styles.Add("Blue Words", wdStyleTypeCharacter)
    stBlueWords.Font.Color = wdColorBlue
    stBlueWords.Font.Size = 9
    ' InsertBreak, not Chr$(12) in the text: Word never comes back from a Content.Text that starts
    ' with a page break (measured 12/27/2026)
    d.Content.Text = vbCr & "blue words" & vbCr & "End."
    d.Range(0, 0).InsertBreak wdPageBreak
    d.Styles(wdStyleDefaultParagraphFont).Visibility = True      ' True HIDES it, as the template has it
    Set brk = d.Range(0, 1)
    T.IsEqual brk.Text, Chr$(12), "the page break is in the first paragraph"
    d.Range(d.Content.End - 16, d.Content.End - 6).Style = stBlueWords
    TestAlt_Add d, bmp, d.Content.End - 16, "Beside blue."
    TestAlt_Add d, bmp, 0, "Before a break."

    stage = "converting"
    Set hits = Lp_Alt_Collect(d)
    T.IsEqual Lp_Alt_Convert_Hits(hits, stRed, "Box Red"), 2
    T.IsEqual InStr(d.Content.Text, "Before a break.") < InStr(d.Content.Text, Chr$(12)), True, _
              "the box is above the page break"
    T.IsEqual (InStr(d.Content.Text, "Before a break." & vbCr & Chr$(12)) > 0), True, _
              "and the break is not inside it"
    T.IsEqual InStr(d.Content.Text, red & "Beside blue.") > 0, True
    With d.Paragraphs(d.Paragraphs.count - 1)
        T.IsEqual .Style.NameLocal, "Box Red"
        T.IsEqual .Range.Font.Size, 28, "not the 9 of the character style beside it"
        T.IsEqual .Range.Font.Color, stRed.Font.Color, "nor its blue"
        T.IsEqual .SpaceAfter, 28, "the space Normalize Styles gives"
    End With
    T.IsEqual d.Styles(wdStyleDefaultParagraphFont).Visibility, True, "Default Paragraph Font stays out of the Styles pane"
    Lp_Rvp_Insert_Prefix d.Paragraphs(d.Paragraphs.count).Range, "Box Red"
    T.IsEqual d.Styles(wdStyleDefaultParagraphFont).Visibility, True, "nor does a prodnote's prefix show it"

    d.Close SaveChanges:=False
    Kill bmp
    Exit Sub

Failed:
    T.Fail "VBA error " & Err.Number & " while " & stage & " - " & Err.Description
    On Error Resume Next
    If Not d Is Nothing Then d.Close SaveChanges:=False
    Kill bmp
    Err.Clear
End Sub

' 1 a centered picture  2 the last paragraph, a picture
Private Sub TestAltText_To_TN(ByVal T As TestCase)
    Dim d As Document
    Dim stTN As Style
    Dim hits As Collection
    Dim bmp As String, stage As String, before As String

    On Error GoTo Failed
    stage = "making the scratch book"
    bmp = TestAlt_Bmp()
    Set d = Documents.Add(Visible:=False)
    Set stTN = d.Styles.Add("TranscriberNote", wdStyleTypeParagraph)
    stTN.Font.Size = 11
    stTN.ParagraphFormat.SpaceAfter = 3
    stTN.ParagraphFormat.RightIndent = 0
    d.Content.Text = vbCr
    d.Paragraphs(1).Alignment = wdAlignParagraphCenter
    TestAlt_Add d, bmp, d.Paragraphs(2).Range.Start, "A dog."
    TestAlt_Add d, bmp, 0, "Image description: A cat." & vbCrLf & vbCrLf & "On a mat."
    before = d.Content.Text

    stage = "converting"
    Set hits = Lp_Alt_Collect(d)
    T.IsEqual Lp_Alt_Convert_Hits(hits, stTN, "TranscriberNote"), 2
    T.IsEqual d.Paragraphs.count, 5
    T.IsEqual TestAlt_Para(d, 2), "Image description: A cat.", "no prefix, and the words as they were"
    T.IsEqual TestAlt_Para(d, 3), "On a mat."
    T.IsEqual TestAlt_Para(d, 5), "A dog.", "at the end of the book too"
    T.IsEqual d.Paragraphs(2).Style.NameLocal, "TranscriberNote"
    T.IsEqual d.Paragraphs(3).Style.NameLocal, "TranscriberNote"
    T.IsEqual d.Paragraphs(5).Style.NameLocal, "TranscriberNote"
    T.IsEqual d.Paragraphs(2).SpaceAfter, 3, "the style's own space after"
    T.IsEqual d.Paragraphs(2).RightIndent, 0, "and its own indent"
    T.IsEqual d.Paragraphs(2).Alignment, wdAlignParagraphLeft, "not the picture's centering"
    T.IsEqual d.Paragraphs(2).Range.Font.Bold, False
    T.IsEqual d.Paragraphs(1).KeepWithNext, False, "the picture's paragraph is untouched"
    T.IsEqual d.InlineShapes.count, 2, "the pictures stay"
    T.IsEqual Lp_Alt_Collect(d).count, 0, "and have no Alt-Text"
    d.Undo 1
    T.IsEqual d.Content.Text, before, "one undo takes the notes out"
    T.IsEqual Lp_Alt_Collect(d).count, 2, "and puts the Alt-Text back"

    d.Close SaveChanges:=False
    Kill bmp
    Exit Sub

Failed:
    T.Fail "VBA error " & Err.Number & " while " & stage & " - " & Err.Description
    On Error Resume Next
    If Not d Is Nothing Then d.Close SaveChanges:=False
    Kill bmp
    Err.Clear
End Sub

Private Sub TestAltText_In_A_Book(ByVal T As TestCase)
    Dim d As Document
    Dim stRed As Style, stBlue As Style
    Dim hits As Collection
    Dim shp As Shape
    Dim box As Range
    Dim bmp As String, stage As String, red As String, before As String
    Dim n As Long

    On Error GoTo Failed
    stage = "making the scratch book"
    bmp = TestAlt_Bmp()
    red = Lp_Rvp_Prefix_Get("Box Red")
    If red <> "" Then red = red & " "
    Set d = Documents.Add(Visible:=False)
    Set stRed = d.Styles.Add("Box Red", wdStyleTypeParagraph)
    Set stBlue = d.Styles.Add("Box Blue", wdStyleTypeParagraph)
    stRed.Font.Size = 18
    ' 1 two pictures  2 Float anchor.  3 no Alt-Text  4 the last paragraph, a picture
    d.Content.Text = vbCr & "Float anchor." & vbCr & vbCr
    d.Paragraphs(1).Alignment = wdAlignParagraphCenter
    TestAlt_Add d, bmp, d.Paragraphs(4).Range.Start, "Image description: Last one."
    TestAlt_Add d, bmp, d.Paragraphs(3).Range.Start, ""
    TestAlt_Add d, bmp, 0, "Second."
    TestAlt_Add d, bmp, 0, "First." & vbCrLf & vbCrLf & "More of the first."
    Set shp = d.Shapes.AddPicture(fileName:=bmp, LinkToFile:=False, SaveWithDocument:=True, _
                                  Anchor:=d.Paragraphs(2).Range)
    shp.AlternativeText = "Floating."

    stage = "listing the pictures"
    Set hits = Lp_Alt_Collect(d)
    T.IsEqual hits.count, 4, "the picture with no Alt-Text is not listed"
    T.IsEqual Lp_Alt_Read(hits(1)), "First." & vbCr & "More of the first."
    T.IsEqual Lp_Alt_Read(hits(2)), "Second."
    T.IsEqual Lp_Alt_Read(hits(3)), "Floating.", "the floating one is where its anchor is"
    T.IsEqual Lp_Alt_Read(hits(4)), "Image description: Last one."
    before = d.Content.Text

    stage = "converting all to Box Red"
    n = Lp_Alt_Convert_Hits(hits, stRed, "Box Red")
    T.IsEqual n, 4, "all four converted"
    T.IsEqual TestAlt_Para(d, 2), red & "First."
    T.IsEqual TestAlt_Para(d, 3), "More of the first."
    T.IsEqual TestAlt_Para(d, 4), red & "Second.", "below the first picture's box"
    T.IsEqual TestAlt_Para(d, 5), "Float anchor."
    T.IsEqual TestAlt_Para(d, 6), red & "Floating."
    T.IsEqual TestAlt_Para(d, 9), IIf(red = "", "Image description: Last one.", red & "Last one.")
    T.IsEqual d.Paragraphs.count, 9, "no empty paragraph is left behind"
    T.IsEqual d.Paragraphs(3).Style.NameLocal, "Box Red"
    T.IsEqual d.Paragraphs(9).Style.NameLocal, "Box Red"
    T.IsEqual d.Paragraphs(1).Style.NameLocal, d.Styles(wdStyleNormal).NameLocal, "the picture's own style"
    T.IsEqual d.Paragraphs(1).Alignment, wdAlignParagraphCenter, "the picture stays centered"
    T.IsEqual d.Paragraphs(2).Alignment, wdAlignParagraphLeft, "and its box is not"
    T.IsEqual d.Paragraphs(1).KeepWithNext, True, "the picture stays with its box"
    T.IsEqual d.Paragraphs(5).KeepWithNext, True, "so does the paragraph a floating one is anchored in"
    T.IsEqual d.Paragraphs(8).KeepWithNext, True, "and the one that ended the book"
    T.IsEqual d.Paragraphs(7).KeepWithNext, False, "not a picture that had no Alt-Text"
    T.IsEqual d.Paragraphs(2).KeepWithNext, False, "nor the box"
    T.IsEqual d.Paragraphs(2).RightIndent, d.Paragraphs(3).RightIndent, "one Alt-Text is one box"
    T.IsEqual (d.Paragraphs(3).RightIndent <> d.Paragraphs(4).RightIndent), True, "the next picture's is another"
    T.IsEqual (d.Paragraphs(4).RightIndent <> stRed.ParagraphFormat.RightIndent), True, "nor does it join a caption"
    T.IsEqual d.Paragraphs(2).Range.Font.Size, 18, "every character at the style's size"
    T.IsEqual d.InlineShapes.count, 4, "every picture is still there"
    T.IsEqual Lp_Alt_Collect(d).count, 0, "and has no Alt-Text, so a second run finds nothing"

    stage = "one Ctrl+Z after Convert All"
    d.Undo 1
    T.IsEqual d.Content.Text, before, "one undo takes the boxes out"
    T.IsEqual d.Paragraphs(1).KeepWithNext, False, "and the keep with next"
    T.IsEqual Lp_Alt_Read(hits(1)), "First." & vbCr & "More of the first.", "the same list still finds it"
    T.IsEqual Lp_Alt_Read(hits(2)), "Second.", "and the second"
    T.IsEqual Lp_Alt_Read(hits(3)), "Floating.", "and the floating one"
    T.IsEqual Lp_Alt_Read(hits(4)), "Image description: Last one.", "and the last"
    Set hits = Lp_Alt_Collect(d)
    T.IsEqual hits.count, 4, "and puts the Alt-Text back in the pictures"

    stage = "an edit, and one Ctrl+Z"
    Lp_Alt_Write hits(2), "Changed." & vbCr & "Twice."
    T.IsEqual Lp_Alt_Read(hits(2)), "Changed." & vbCr & "Twice."
    Lp_Alt_Write hits(3), "Floating, changed."
    T.IsEqual Lp_Alt_Read(hits(3)), "Floating, changed."
    d.Undo 2
    T.IsEqual Lp_Alt_Read(hits(2)), "Second.", "the same list reads what the undo put back"
    T.IsEqual Lp_Alt_Read(hits(3)), "Floating."

    stage = "one at a time, the second picture below the first one's box"
    Set box = Lp_Alt_To_Box(hits(1), stRed, "Box Red", Nothing)
    T.IsEqual box.Paragraphs.count, 2, "the box is both paragraphs"
    Set box = Lp_Alt_To_Box(hits(2), stBlue, "Box Blue", box)
    T.IsEqual TestAlt_Para(d, 3), "More of the first."
    T.IsEqual d.Paragraphs(4).Style.NameLocal, "Box Blue"
    T.IsEqual Lp_Alt_Read(hits(2)), "", "the second picture's Alt-Text has moved out"
    T.IsEqual Lp_Alt_Read(hits(4)), "Image description: Last one.", "a later one is still found"

    stage = "deleting the rest"
    Set hits = Lp_Alt_Collect(d)
    T.IsEqual hits.count, 2
    before = d.Content.Text
    T.IsEqual Lp_Alt_Delete_Hits(hits), 2
    T.IsEqual Lp_Alt_Collect(d, True).count, 0, "nor when only the first is looked for"
    T.IsEqual Lp_Alt_Collect(d).count, 0, "no Alt-Text is left"
    T.IsEqual d.Content.Text, before, "the book itself is untouched"
    d.Undo 1
    T.IsEqual Lp_Alt_Collect(d).count, 2, "one undo puts it back"
    T.IsEqual Lp_Alt_Collect(d, True).count, 1, "looking for the first stops at one"

    d.Close SaveChanges:=False
    Kill bmp
    Exit Sub

Failed:
    T.Fail "VBA error " & Err.Number & " while " & stage & " - " & Err.Description
    On Error Resume Next
    If Not d Is Nothing Then d.Close SaveChanges:=False
    Kill bmp
    Err.Clear
End Sub
