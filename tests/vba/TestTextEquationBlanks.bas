Attribute VB_Name = "TestTextEquationBlanks"
'@uses Lp_Clm_Find_And_Compress
'
' Fix Common File Errors compresses text equations (Lp_Clm_Find_And_Compress). A fill-in line whose
' answer is a blank - "598.44 - 45.61 = ________" - was left alone, because the blank was not math
' and so nothing stood on the right of the sign. Jerry, 12/11/2026: compress them; the blank is
' kept as it is. The lines below are Big Ideas Math Gr 5 Vol 2's. Runs on a hidden scratch document.
'
' Version: 1.0  Date: 12/11/2026
'
Option Explicit

Private Function Hs() As String
    Hs = ChrW(8202)
End Function

' Compress one paragraph of text on a hidden scratch document and hand back what it became.
Private Function Squeezed(ByVal txt As String) As String
    Dim d As Document
    Set d = Documents.Add(Visible:=False)
    On Error GoTo Done
    d.Content.Text = txt
    Lp_Clm_Find_And_Compress d.Content, False
    Squeezed = d.Paragraphs(1).Range.Text
    Squeezed = Left$(Squeezed, Len(Squeezed) - 1)
Done:
    d.Close SaveChanges:=False
End Function

Public Function TestTextEquationBlanks_Suite() As TestSuite
    Dim Suite As New TestSuite
    Suite.Description = "Text equations with an answer blank compressed"
    Dim docs As Long
    docs = Documents.Count

    With Suite.Test("a decimal fill-in line is compressed, its blank kept")
        .IsEqual Squeezed("598.44 " & ChrW(8722) & " 45.61 = ________"), _
                 "598.44" & ChrW(8722) & "45.61" & Hs & "=" & Hs & "________"
    End With

    With Suite.Test("a whole-number fill-in line is compressed")
        .IsEqual Squeezed("509 " & ChrW(215) & " 5 = _______"), "509" & ChrW(215) & "5" & Hs & "=" & Hs & "_______"
    End With

    With Suite.Test("a blank ending a sentence: the period stays, the words before are left")
        .IsEqual Squeezed("Use the product of the denominators: 3 " & ChrW(215) & " 4 = _______."), _
                 "Use the product of the denominators: 3" & ChrW(215) & "4" & Hs & "=" & Hs & "_______."
    End With

    With Suite.Test("a blank in the middle of a sentence: the words after it are left")
        .IsEqual Squeezed("There are 5 " & ChrW(215) & " 2 = ________ of these rectangles."), _
                 "There are 5" & ChrW(215) & "2" & Hs & "=" & Hs & "________ of these rectangles."
    End With

    With Suite.Test("a decimal line with an answer was compressed before and still is")
        .IsEqual Squeezed("0.5 " & ChrW(215) & " 1,000 = 500"), "0.5" & ChrW(215) & "1,000" & Hs & "=" & Hs & "500"
    End With

    With Suite.Test("a blank with no sign of comparison is left alone")
        .IsEqual Squeezed("Name: ________  Date: ______"), "Name: ________  Date: ______"
    End With

    With Suite.Test("underscores mixed with letters are not a blank")
        .IsEqual Squeezed("my_var = _x_"), "my_var = _x_"
    End With

    With Suite.Test("running it twice changes nothing")
        Dim once As String
        once = Squeezed("0.9 " & ChrW(247) & " 0.1 = _______")
        .IsEqual Squeezed(once), once
    End With

    With Suite.Test("no scratch document left open")
        .IsEqual Documents.Count, docs
    End With

    Set TestTextEquationBlanks_Suite = Suite
End Function
