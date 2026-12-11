Attribute VB_Name = "TestTrailingPagenums"
'@uses Sh_Drop_Trailing_Pagenums
'
' The DAISY/NIMAS converter drops the page numbers at the very end of a book - <pagenum> elements
' with nothing after them but closing tags (Jerry, 12/11/2026: no text follows them, so joining
' them would make no sense). Big Ideas Math Grade 5 Volume 2 (NIMAS) ends with ten, A29 to A38,
' after its photo credits; the shapes below are that book's. Nothing here touches a document.
'
' Version: 1.0  Date: 12/11/2026
'
Option Explicit

Private Function Pg(ByVal n As String) As String
    Pg = "<pagenum id=""p" & n & """ page=""special"">" & n & "</pagenum>"
End Function

Public Function TestTrailingPagenums_Suite() As TestSuite
    Dim Suite As New TestSuite
    Suite.Description = "Page numbers at the end of the book dropped (DAISY/NIMAS)"

    Dim t As String, endTags As String, i As Long
    endTags = " </level3> </level2> </level1> </rearmatter> </book> </dtbook>"

    With Suite.Test("Big Ideas: ten page numbers after the last text are all dropped")
        t = "<p><strong>Design Elements:</strong> Valdis Torms</p>"
        For i = 29 To 38
            t = t & " " & Pg("A" & i)
        Next i
        .IsEqual Sh_Drop_Trailing_Pagenums(t & endTags), _
                 "<p><strong>Design Elements:</strong> Valdis Torms</p>" & Space(10) & endTags
    End With

    With Suite.Test("one page number on its own at the end is dropped too")
        .IsEqual Sh_Drop_Trailing_Pagenums("<p>The end.</p>" & Pg("212") & "</book></dtbook>"), _
                 "<p>The end.</p></book></dtbook>"
    End With

    With Suite.Test("empty (self-closing) page numbers at the end are dropped")
        .IsEqual Sh_Drop_Trailing_Pagenums("<p>The end.</p><pagenum id=""pagenum_0000163"" />" & vbCrLf & _
                 "<pagenum page=""normal"" id=""pagenum_0000164""/></book></dtbook>"), _
                 "<p>The end.</p>" & vbCrLf & "</book></dtbook>"
    End With

    With Suite.Test("page numbers with text after them are kept, to be joined as always")
        t = "<p>a</p>" & Pg("A29") & Pg("A30") & "<p>Index</p></book></dtbook>"
        .IsEqual Sh_Drop_Trailing_Pagenums(t), t
    End With

    With Suite.Test("only the run after the last text goes; earlier page numbers stay")
        t = "<p>a</p>" & Pg("5") & "<p>b</p>"
        .IsEqual Sh_Drop_Trailing_Pagenums(t & Pg("6") & Pg("7") & "</dtbook>"), t & "</dtbook>"
    End With

    With Suite.Test("a picture or an empty paragraph after them keeps them")
        t = "<p>a</p>" & Pg("6") & "<img src=""x.jpg"" alt=""""/></dtbook>"
        .IsEqual Sh_Drop_Trailing_Pagenums(t), t
        t = "<p>a</p>" & Pg("6") & "<p></p></dtbook>"
        .IsEqual Sh_Drop_Trailing_Pagenums(t), t
    End With

    With Suite.Test("look-alike tags, a book with no page numbers, and an empty string are left alone")
        t = "<p>a</p><pagenumber id=""p1"" /></dtbook>"
        .IsEqual Sh_Drop_Trailing_Pagenums(t), t
        .IsEqual Sh_Drop_Trailing_Pagenums("<p>a</p></dtbook>"), "<p>a</p></dtbook>"
        .IsEqual Sh_Drop_Trailing_Pagenums(""), ""
    End With

    With Suite.Test("a big book: only its end is looked at, and the rest comes back whole")
        t = String(200000, "x")
        .IsEqual Sh_Drop_Trailing_Pagenums("<p>" & t & "</p>" & Pg("9") & "</dtbook>"), "<p>" & t & "</p></dtbook>"
    End With

    Set TestTrailingPagenums_Suite = Suite
End Function
