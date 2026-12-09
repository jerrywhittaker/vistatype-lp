Attribute VB_Name = "TestEquationReview"
'@uses Sh_Eqr_Label
'@uses Sh_Eqr_Button_Caption
'@uses Sh_Eqr_Edit_Help
'@uses Sh_Count_MathType_Equations
'@uses Sh_Eqr_Collect
'@uses Sh_Eqr_Merge
'@uses Sh_Eqr_Holding
'@uses Sh_Eqr_Live
'@uses Sh_Eqr_Kind_Of
'@uses Sh_Eqr_Is_MathType_Shape
'@uses Dx_Rvp_First_From
'@uses Lp_Locp_Step
'
' Equation Review (Jerry, 12/6/2026): the helpers behind Review Equations (432). The top line,
' then a hidden scratch book with two Word (OMML) equations: none found in an empty book (435),
' both found and in the order of the book, none of them MathType, two lists merged in book order,
' which equation holds a place, one deleted stepped over, and where the box opens. MathType
' equations are NOT made here - putting one in can start MathType's own window, which hangs a
' Word with no desktop; Sh_Eqr_Is_MathType_Shape is the same test as message 401's count.
' Visible:=False, no Selection, closed unsaved, every error a failure (README.md).
'
' Version: 1.2  Date: 12/9/2026 - the line saying how to edit the equation
' Version: 1.1  Date: 12/9/2026 - the counts on the menu's buttons
' Version: 1.0  Date: 12/6/2026
'
Option Explicit

Public Function TestEquationReview_Suite() As TestSuite
    Dim Suite As New TestSuite
    Suite.Description = "Equation Review steps through the equations in the book"

    With Suite.Test("the line at the top of the box")
        .IsEqual Sh_Eqr_Label(3, 120, ""), "Equation 3 of 120"
        .IsEqual Sh_Eqr_Label(1, 1528, "MathType"), "Equation 1 of 1,528 - MathType"
        .IsEqual Sh_Eqr_Label(7, 9, "OMML"), "Equation 7 of 9 - OMML"
    End With

    With Suite.Test("the counts on the menu's buttons (431)")
        .IsEqual Sh_Eqr_Button_Caption("All Equations", 1528), "All Equations - Count = 1,528"
        .IsEqual Sh_Eqr_Button_Caption("MathType Equations", 0), "MathType Equations - Count = 0"
        .IsEqual Sh_Eqr_Button_Caption("OMML Equations", 12345), "OMML Equations - Count = 12,345"
    End With

    With Suite.Test("the line saying how to edit the equation (432)")
        .IsEqual Sh_Eqr_Edit_Help("OMML", True), "Correct the selected OMML equation on the screen or click the equation's right bar to open the OMML editor."
        .IsEqual Sh_Eqr_Edit_Help("OMML", False), "Correct the selected OMML equation on the screen or click the equation's right bar to open the OMML editor."
        .IsEqual Sh_Eqr_Edit_Help("MathType", True), "Double click the equation to edit in MathType."
        .IsEqual Sh_Eqr_Edit_Help("MathType", False), "MathType must be installed in order to edit this equation."
        .IsEqual Sh_Eqr_Edit_Help("", True), "", "an equation deleted since: no line"
    End With

    With Suite.Test("Next and Previous go round the ends (404's rule)")
        .IsEqual Lp_Locp_Step(3, 3, True), 1
        .IsEqual Lp_Locp_Step(1, 3, False), 3
        .IsEqual Lp_Locp_Step(1, 3, True), 2
    End With

    TestEquationReview_In_A_Book Suite.Test("in a book: found in order, merged, held, one deleted stepped over")

    Set TestEquationReview_Suite = Suite
End Function

' "a x^2 b" / "2^3" / "the end": two equations, the first in a line of text.
Private Sub TestEquationReview_In_A_Book(ByVal T As TestCase)
    Dim d As Document, r As Range
    Dim hits As Collection, a As New Collection, b As New Collection, m As Collection
    Dim stage As String, betweenPos As Long

    On Error GoTo Failed
    stage = "making the scratch book"
    Set d = Documents.Add(Visible:=False)
    d.Content.Text = "a x^2 b" & vbCr & "2^3" & vbCr & "the end"
    T.IsEqual Sh_Count_MathType_Equations(d) + d.OMaths.Count, 0, "no equations yet: Equation Review says so (435)"

    Set r = d.Paragraphs(1).Range
    r.SetRange r.Start + 2, r.Start + 5
    r.OMaths.Add r
    d.OMaths(1).BuildUp
    Set r = d.Paragraphs(2).Range
    r.MoveEnd wdCharacter, -1
    r.OMaths.Add r
    d.OMaths(2).BuildUp
    T.IsEqual d.OMaths.Count, 2, "the scratch book has 2 equations"

    stage = "finding them"
    T.IsEqual Sh_Count_MathType_Equations(d), 0, "the menu's MathType count"
    T.IsEqual d.OMaths.Count, 2, "the menu's OMML count"
    Set hits = Sh_Eqr_Collect(d, 2)
    T.IsEqual hits.Count, 2, "OMML Equations finds both"
    T.IsEqual hits(1).Start < hits(2).Start, True, "in the order of the book"
    T.IsEqual hits(1).Start, d.OMaths(1).Range.Start, "the first is the first equation"
    T.IsEqual Sh_Eqr_Collect(d, 0).Count, 2, "All Equations finds both"
    T.IsEqual Sh_Eqr_Collect(d, 1).Count, 0, "MathType Equations finds none"
    T.IsEqual Sh_Eqr_Kind_Of(hits(1)), "OMML", "the kind on the top line"
    T.IsEqual Sh_Eqr_Kind_Of(d.Paragraphs(3).Range), "", "plain text is neither kind"

    stage = "merging"
    a.Add hits(2)
    b.Add hits(1)
    Set m = Sh_Eqr_Merge(a, b)
    T.IsEqual m.Count, 2, "merged: both"
    T.IsEqual m(1).Start, hits(1).Start, "merged: in the order of the book, whichever list"
    T.IsEqual m(2).Start, hits(2).Start, "merged: the second second"
    T.IsEqual Sh_Eqr_Merge(New Collection, New Collection).Count, 0, "two empty lists: none"

    stage = "which equation holds a place"
    T.IsEqual Sh_Eqr_Holding(hits, hits(1).Start), 1, "at the start of the first"
    T.IsEqual Sh_Eqr_Holding(hits, hits(2).Start + 1), 2, "inside the second"
    betweenPos = d.Paragraphs(1).Range.End - 1
    T.IsEqual Sh_Eqr_Holding(hits, betweenPos), 0, "text between them: none"
    T.IsEqual Sh_Eqr_Holding(hits, d.Paragraphs(3).Range.Start + 2), 0, "after the last: none"
    T.IsEqual Sh_Eqr_Holding(New Collection, 5), 0, "an empty list: none"

    stage = "where the box opens"
    T.IsEqual Dx_Rvp_First_From(hits, 0), 1, "from the top: the first"
    T.IsEqual Dx_Rvp_First_From(hits, betweenPos), 2, "from between: the second"
    T.IsEqual Dx_Rvp_First_From(hits, d.Content.End), 1, "from past the last: round to the first"

    stage = "deleting the first"
    T.IsEqual Sh_Eqr_Live(hits(1)), True, "the first is live"
    d.OMaths(1).Range.Delete
    T.IsEqual Sh_Eqr_Live(hits(1)), False, "deleted: stepped over"
    T.IsEqual Sh_Eqr_Live(hits(2)), True, "the second still live"

    d.Close SaveChanges:=False
    Exit Sub

Failed:
    T.Fail "VBA error " & Err.Number & " while " & stage & " - " & Err.Description
    On Error Resume Next
    If Not d Is Nothing Then d.Close SaveChanges:=False
    Err.Clear
End Sub
