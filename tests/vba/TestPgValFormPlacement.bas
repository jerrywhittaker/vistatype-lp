Attribute VB_Name = "TestPgValFormPlacement"
'
' The two $pg validation menus - LP and Braille user forms "Validate $pg Tags (364)" and
' "Delete/change/add $pg (366)" - are placed from the top margin of the document's FIRST section
' (found while fixing issue #63, 12/4/2026). They read ActiveDocument.PageSetup.TopMargin, which
' is wdUndefined (9999999) on a book whose sections differ in top margin, and that put the box
' ten million points above the page.
'
' A UserForm cannot be shown headlessly (its Initialize hangs an invisible Word), so this checks
' the two readings the forms choose between, on a hidden two-section scratch book, and works the
' form's own sum through with each. tests/test_pgval_form_placement.py holds the forms to the
' section reading.
'
' FIRST the fault: the whole document's top margin reads 9999999, and the old sum lands the box
' millions of points above the page. Then the reading the forms now take - the section the start
' of the document is in - gives section 1's margin, and the sum lands just above the page.
'
' Version: 1.0  Date: 12/4/2026
'
Option Explicit

Public Function TestPgValFormPlacement_Suite() As TestSuite
    Dim Suite As New TestSuite
    Suite.Description = "The $pg validation menus sit above the page (issue #63 follow-on)"

    TestPgValFormPlacement_TwoSections Suite.Test("a book whose sections differ in top margin")

    Set TestPgValFormPlacement_Suite = Suite
End Function

' The forms' own sum: the top of the body text on screen, less the top margin at the zoom, less
' the form's height. 200 points down the screen, 100% zoom, a form 60 points high.
Private Function PgValForm_Top(ByVal pageTopGap As Double) As Double
    PgValForm_Top = 200 - pageTopGap * 1 - 60
End Function

Private Sub TestPgValFormPlacement_TwoSections(ByVal T As TestCase)
    Dim d As Document
    Dim r As Range
    Dim topRange As Range
    On Error GoTo Failed

    Set d = Documents.Add(Visible:=False)
    d.Content.Text = "Section one" & vbCr & "Section two"
    Set r = d.Paragraphs(2).Range
    r.Collapse wdCollapseStart
    r.InsertBreak wdSectionBreakNextPage
    d.Sections(1).PageSetup.TopMargin = 72
    d.Sections(2).PageSetup.TopMargin = 36
    T.IsEqual d.Sections.count, 2, "the scratch book has two sections"

    ' THE FAULT, first.
    T.IsEqual CLng(d.PageSetup.TopMargin), CLng(wdUndefined), _
        "before: the whole document's top margin reads 9999999 (the fault)"
    T.IsEqual PgValForm_Top(d.PageSetup.TopMargin) < -1000000, True, _
        "before: the old sum puts the box millions of points above the page"

    ' The reading the forms take now.
    Set topRange = d.Content
    topRange.Collapse wdCollapseStart
    T.IsEqual Round(topRange.Sections(1).PageSetup.TopMargin, 1), 72, _
        "after: the start of the document reads section 1's top margin"
    T.IsEqual Round(PgValForm_Top(topRange.Sections(1).PageSetup.TopMargin), 1), 68, _
        "after: the box lands just above the page"

    d.Close SaveChanges:=False
    Exit Sub
Failed:
    T.Fail "VBA error " & Err.Number & " - " & Err.Description
    On Error Resume Next
    If Not d Is Nothing Then d.Close SaveChanges:=False
    Err.Clear
End Sub
