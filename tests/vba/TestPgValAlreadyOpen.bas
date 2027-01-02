Attribute VB_Name = "TestPgValAlreadyOpen"
'@uses Sh_PgVal_Press_Means
'
' Validate $pg Tags pressed while a validation is already open (Jerry, 1/1/2027).
'
' With Validate $pg Tags (364) or Delete/change/add $pg (366) on screen, the ribbon button started a
' second validation - of the tag list itself when 364 was up. It goes back to the list now. Showing
' a form hangs an invisible Word, so this tests the decision alone; that both buttons ask it, first
' thing, is tests/test_pgval_already_open.py.
'
' Version: 1.0  Date: 1/1/2027
'
Option Explicit

Public Function TestPgValAlreadyOpen_Suite() As TestSuite
    Dim Suite As New TestSuite
    Suite.Description = "Validate $pg Tags pressed while a validation is already open"

    With Suite.Test("no validation open: start one")
        .IsEqual Sh_PgVal_Press_Means(0, False, False, False), "start"
    End With
    With Suite.Test("364 or 366 up, pressed from the list or its book: go to the list")
        .IsEqual Sh_PgVal_Press_Means(2, True, True, True), "list"
        .IsEqual Sh_PgVal_Press_Means(4, True, True, True), "list"
    End With
    With Suite.Test("pressed from a different document: say so first (457)")
        .IsEqual Sh_PgVal_Press_Means(2, True, True, False), "otherbook"
        .IsEqual Sh_PgVal_Press_Means(4, True, True, False), "otherbook"
    End With
    With Suite.Test("the list was closed by hand: start a new one")
        .IsEqual Sh_PgVal_Press_Means(2, False, True, True), "start"
        .IsEqual Sh_PgVal_Press_Means(4, False, True, False), "start"
        .IsEqual Sh_PgVal_Press_Means(4, False, False, False), "start"
    End With
    With Suite.Test("the book was closed: say so and stop (372)")
        .IsEqual Sh_PgVal_Press_Means(2, True, False, True), "bookgone"
        .IsEqual Sh_PgVal_Press_Means(4, True, False, False), "bookgone"
    End With

    Set TestPgValAlreadyOpen_Suite = Suite
End Function
