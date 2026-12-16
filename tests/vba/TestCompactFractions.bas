Attribute VB_Name = "TestCompactFractions"
'@uses Dx_Compact_One_Fraction
'@uses Dx_Fraction_Edge_Is_Clear
'
' Braille Full File Cleanup turns typed fractions into compact ones. A typed fraction in a table
' cell made the search find the same one for ever (Jerry, 12/16/2026, the Physics DAISY book). If
' that comes back this test does not fail, it hangs; tests/test_fraction_search_never_loops.py
' catches it first, without Word.
'
' Version: 1.0  Date: 12/16/2026
'
Option Explicit

Public Function TestCompactFractions_Suite() As TestSuite
    Dim Suite As New TestSuite
    Suite.Description = "Typed fractions to compact ones, in and out of tables (braille)"

    Dim d As Document, t As Table, half As String, cellEnd As String
    half = ChrW(189)
    cellEnd = Chr(13) & Chr(7)

    Set d = Documents.Add(Visible:=False)
    d.Content.Text = "Start 1/2 a" & vbCr & "cell" & vbCr & "End 1/2 b, 21/2"
    Set t = d.Tables.Add(d.Paragraphs(2).Range, 2, 2)
    t.Cell(1, 1).Range.Text = "1/2"
    t.Cell(1, 2).Range.Text = "x 1/2 y (1/2)z"
    t.Cell(2, 1).Range.Text = "1/2/2026"
    t.Cell(2, 2).Range.Text = "t1/2"
    d.Activate
    Dx_Compact_One_Fraction "1/2", half

    With Suite.Test("fractions in table cells are converted, and the search ends")
        .IsEqual t.Cell(1, 1).Range.Text, half & cellEnd
        .IsEqual t.Cell(1, 2).Range.Text, "x " & half & " y (" & half & ")z" & cellEnd
        .IsEqual t.Cell(2, 2).Range.Text, "t" & half & cellEnd
    End With

    With Suite.Test("the text before and after the table is converted too")
        .IsOk InStr(d.Content.Text, "Start " & half & " a") > 0, "before"
        .IsOk InStr(d.Content.Text, "End " & half & " b") > 0, "after"
    End With

    With Suite.Test("a date and a longer number are left alone")
        .IsEqual t.Cell(2, 1).Range.Text, "1/2/2026" & cellEnd
        .IsOk InStr(d.Content.Text, "21/2") > 0, "21/2"
    End With

    d.Close SaveChanges:=wdDoNotSaveChanges
    Set TestCompactFractions_Suite = Suite
End Function
