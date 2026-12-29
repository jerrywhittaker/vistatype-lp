Attribute VB_Name = "TestAutoCorrectTables"
'@uses Sh_AC_Pick_Table
'@uses Sh_AC_Differences
'@uses Sh_AC_Shrinks_Too_Far
'@uses Sh_AutoCorrect_Switch
'@uses Sh_AC_Is_English
'@uses Sh_AC_Is_Another_List
'@uses Sh_AC_Catch_Up
'@uses Sh_AC_Snapshot
'@uses Sh_AC_Apply
'@uses Sh_AC_Write
'@uses Sh_AC_Read
'@uses Sh_AC_Table_File
'@uses Sh_Setting_Read
'@uses Sh_Setting_Write
'@uses Sh_Settings_File
'
' The three "Replace text as you type" lists - ordinary documents, large print, braille - and
' issue #21: the record of which list is up said "DEF" while Word held the large print list,
' because Word stores its list only on a clean quit. The switch trusted the record, left the book's
' list standing in an ordinary document, and the next book wrote it over AutoCorrect-DEF.txt.
' Every ordinary-only entry was gone for good. Measured on the build box, 3.0.517, 9/29/2026.
'
' The first half is pure: which table a list is closest to. The second half runs the real switch
' against Word's real AutoCorrect list and the real list files, so it BACKS UP all three files
' and the record first and puts every one of them back - and puts Word's list back too, because
' the runner quits Word cleanly and Word then stores whatever list the test left in it.
'
' Version: 1.2  Date: 12/28/2026 - issue #57: the switch with the cursor in Spanish text
' Version: 1.1  Date: 11/28/2026 - issue #57: the guard's limits, and the real switch against an
'                                 18-entry braille file, a cut list and an emptied one
' Version: 1.0  Date: 9/29/2026
'
Option Explicit

Private Const T_DEF_NAME As String = "vtqqdefonly"
Private Const T_LP_NAME As String = "vtqqlponly"

' "a=1|b=2" as a name-to-replacement list, compared the way Sh_AC_Snapshot compares.
Private Function T_List(ByVal spec As String) As Object
    Dim d As Object
    Dim parts As Variant
    Dim i As Long
    Dim eq As Long

    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = 1
    If Len(spec) > 0 Then
        parts = Split(spec, "|")
        For i = LBound(parts) To UBound(parts)
            eq = InStr(parts(i), "=")
            d.Item(Left$(parts(i), eq - 1)) = Mid$(parts(i), eq + 1)
        Next i
    End If
    Set T_List = d
End Function

Private Function T_Tables(ByVal defSpec As Variant, ByVal lpSpec As Variant, ByVal brlSpec As Variant) As Object
    ' Null leaves that table out, as if it had no file.
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    If Not IsNull(defSpec) Then d.Add "DEF", T_List(defSpec)
    If Not IsNull(lpSpec) Then d.Add "LP", T_List(lpSpec)
    If Not IsNull(brlSpec) Then d.Add "BRL", T_List(brlSpec)
    Set T_Tables = d
End Function

Private Function T_Copy(ByVal src As Object) As Object
    Dim d As Object
    Dim k As Variant
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = 1
    For Each k In src.Keys
        d.Item(k) = src.Item(k)
    Next k
    Set T_Copy = d
End Function

Private Function T_Word_Has(ByVal nm As String) As Boolean
    Dim p As Object
    Dim r As Object
    If Sh_AC_Snapshot(p, r) Then T_Word_Has = p.Exists(nm)
End Function

Private Function T_File_Has(ByVal cfgType As String, ByVal nm As String) As Boolean
    Dim d As Object
    If Sh_AC_Read(cfgType, d) Then T_File_Has = d.Exists(nm)
End Function

Public Function TestAutoCorrectTables_Suite() As TestSuite
    Dim Suite As New TestSuite
    Suite.Description = "The three AutoCorrect lists (issue #21)"

    ' Shapes used below: DEF has two ordinary-only entries (the fractions, say); LP and BRL are
    ' the same list without them, as both book configurations leave them.
    Const DEF_LIST As String = "teh=the|adn=and|1/2=HALF|1/4=QUARTER"
    Const BOOK_LIST As String = "teh=the|adn=and"

    With Suite.Test("entries two lists disagree on are counted")
        .IsEqual Sh_AC_Differences(T_List(BOOK_LIST), T_List(BOOK_LIST)), 0
        .IsEqual Sh_AC_Differences(T_List(DEF_LIST), T_List(BOOK_LIST)), 2
        .IsEqual Sh_AC_Differences(T_List(BOOK_LIST), T_List(DEF_LIST)), 2
        .IsEqual Sh_AC_Differences(T_List("teh=the|adn=and"), T_List("teh=THE|adn=and")), 1
        .IsEqual Sh_AC_Differences(T_List("teh=the"), T_List("TEH=the")), 0
    End With

    With Suite.Test("the fault: record says ordinary, Word holds the large print list")
        .IsEqual Sh_AC_Pick_Table("DEF", T_List(BOOK_LIST), T_Tables(DEF_LIST, BOOK_LIST, Null)), "LP"
        ' ...and when braille's list is the same, it cannot be told, so no file may be written.
        .IsEqual Sh_AC_Pick_Table("DEF", T_List(BOOK_LIST), T_Tables(DEF_LIST, BOOK_LIST, BOOK_LIST)), ""
    End With

    With Suite.Test("the mirror: record says large print, Word holds the ordinary list")
        ' The leak through the wall, had the record been trusted.
        .IsEqual Sh_AC_Pick_Table("LP", T_List(DEF_LIST), T_Tables(DEF_LIST, BOOK_LIST, BOOK_LIST)), "DEF"
        .IsEqual Sh_AC_Pick_Table("LP", T_List(DEF_LIST & "|3/4=MINE"), T_Tables(DEF_LIST, BOOK_LIST, BOOK_LIST)), "DEF"
        .IsEqual Sh_AC_Pick_Table("BRL", T_List(DEF_LIST), T_Tables(DEF_LIST, BOOK_LIST, BOOK_LIST)), "DEF"
    End With

    With Suite.Test("entries added last session still belong to the recorded list")
        .IsEqual Sh_AC_Pick_Table("DEF", T_List(DEF_LIST & "|3/4=MINE"), T_Tables(DEF_LIST, BOOK_LIST, BOOK_LIST)), "DEF"
        .IsEqual Sh_AC_Pick_Table("DEF", T_List(DEF_LIST), T_Tables(DEF_LIST, BOOK_LIST, BOOK_LIST)), "DEF"
    End With

    With Suite.Test("a tie between the two books goes to the record")
        .IsEqual Sh_AC_Pick_Table("LP", T_List(BOOK_LIST & "|bk=book"), T_Tables(DEF_LIST, BOOK_LIST, BOOK_LIST)), "LP"
        .IsEqual Sh_AC_Pick_Table("BRL", T_List(BOOK_LIST), T_Tables(DEF_LIST, BOOK_LIST, BOOK_LIST)), "BRL"
    End With

    With Suite.Test("the first switch on a machine, with no list files yet")
        .IsEqual Sh_AC_Pick_Table("", T_List(DEF_LIST), T_Tables(Null, Null, Null)), "DEF"
        .IsEqual Sh_AC_Pick_Table("LP", T_List(DEF_LIST), T_Tables(Null, Null, Null)), "LP"
        .IsEqual Sh_AC_Pick_Table("", T_List(BOOK_LIST), T_Tables(DEF_LIST, BOOK_LIST, Null)), "LP"
    End With

    ' Issue #57, 11/28/2026: on the build box an 18-entry braille file was put up over a
    ' 915-entry list and took the whole list with it. The guard refuses any change that loses
    ' more than half - and never judges a list of under 50.
    With Suite.Test("English is English whatever the country, and a mixed selection is not (issue #57)")
        .IsOk Sh_AC_Is_English(wdEnglishUS)
        .IsOk Sh_AC_Is_English(wdEnglishUK)
        .NotOk Sh_AC_Is_English(wdSpanish)
        .NotOk Sh_AC_Is_English(wdItalian)
        .NotOk Sh_AC_Is_English(wdUndefined)
    End With

    With Suite.Test("the guard refuses a list that loses more than half (issue #57)")
        .IsOk Sh_AC_Shrinks_Too_Far(18, 915), "18 over 915 is the measured fault"
        .IsOk Sh_AC_Shrinks_Too_Far(0, 915), "an empty list"
        .IsOk Sh_AC_Shrinks_Too_Far(457, 915), "just under half"
        .NotOk Sh_AC_Shrinks_Too_Far(458, 915), "just over half is allowed"
        .NotOk Sh_AC_Shrinks_Too_Far(915, 915), "the same list"
        .NotOk Sh_AC_Shrinks_Too_Far(940, 915), "a list that grew"
        .NotOk Sh_AC_Shrinks_Too_Far(0, 49), "under 50 is never judged"
        .IsOk Sh_AC_Shrinks_Too_Far(0, 50), "50 is"
    End With

    RunTheRealSwitch Suite

    Set TestAutoCorrectTables_Suite = Suite
End Function

' The measured fault, end to end, against Word's own list and the real files.
Private Sub RunTheRealSwitch(ByVal Suite As TestSuite)
    Dim fso As Object
    Dim cfg As Variant
    Dim path As String
    Dim hadFile(0 To 2) As Boolean
    Dim i As Long
    Dim origRecord As String
    Dim origPlain As Object
    Dim origRich As Object
    Dim defList As Object
    Dim lpList As Object
    Dim nowPlain As Object
    Dim nowRich As Object
    Dim runError As String
    Dim en As Document

    Set fso = CreateObject("Scripting.FileSystemObject")

    With Suite.Test("the list folder can be reached")
        .IsOk Len(Sh_AC_Table_File("DEF")) > 0, "Sh_AC_Table_File returned nothing"
    End With
    If Len(Sh_AC_Table_File("DEF")) = 0 Then Exit Sub
    If Not Sh_AC_Snapshot(origPlain, origRich) Then
        Suite.Test("Word's list can be read").Fail "Sh_AC_Snapshot failed"
        Exit Sub
    End If
    If origPlain.Exists(T_DEF_NAME) Or origPlain.Exists(T_LP_NAME) Then
        Suite.Test("Word's list is clean before the test").Fail "a test entry was left from an earlier run"
        Exit Sub
    End If

    ' A backup left by a run that was killed part way is the ONLY copy of that list. Copying over
    ' it would lose the real list for good, so stop and leave it for a person to put back.
    For Each cfg In Array("DEF", "LP", "BRL")
        If fso.FileExists(Sh_AC_Table_File(CStr(cfg)) & ".vttest") Then
            Suite.Test("no backup is left from an earlier run").Fail _
                Sh_AC_Table_File(CStr(cfg)) & ".vttest exists - put it back by hand first"
            Exit Sub
        End If
    Next cfg

    ' --- Back up the three files and the record.
    i = 0
    For Each cfg In Array("DEF", "LP", "BRL")
        path = Sh_AC_Table_File(CStr(cfg))
        hadFile(i) = fso.FileExists(path)
        If hadFile(i) Then fso.CopyFile path, path & ".vttest", True
        i = i + 1
    Next cfg
    origRecord = Sh_Setting_Read("AutoCorrectTables", "Loaded", "")

    On Error GoTo Failed

    ' The switch works only with the cursor in English text (issue #57), so there has to be some.
    Set en = Documents.Add
    en.Content.Text = "one two"
    en.Content.LanguageID = wdEnglishUS
    Selection.SetRange 2, 2

    ' --- The state issue #21 measured: a clean quit in a large print book stored the LP list,
    '     the next session recorded "DEF", and Word then ended without a proper quit.
    Set defList = T_Copy(origPlain)
    defList.Item(T_DEF_NAME) = "ORDINARY ONLY"
    Set lpList = T_Copy(origPlain)
    lpList.Item(T_LP_NAME) = "LARGE PRINT ONLY"
    Sh_AC_Write "DEF", defList
    Sh_AC_Write "LP", lpList
    If hadFile(2) Then fso.DeleteFile Sh_AC_Table_File("BRL"), True
    Sh_AC_Apply lpList, origPlain, origRich                 ' Word holds the LP list
    Sh_Setting_Write "AutoCorrectTables", "Loaded", "DEF"   ' and the record says ordinary

    ' An ordinary document comes to the front: the first switch of this Word session.
    Sh_AutoCorrect_Switch "DEF"

    With Suite.Test("an ordinary document gets the ordinary list back though the record was wrong")
        .IsOk T_Word_Has(T_DEF_NAME), "the ordinary-only entry is not in Word"
        .NotOk T_Word_Has(T_LP_NAME), "the large print entry is still in Word"
        .IsEqual Sh_Setting_Read("AutoCorrectTables", "Loaded", ""), "DEF"
    End With

    With Suite.Test("AutoCorrect-DEF.txt is not overwritten with the large print list")
        .IsOk T_File_Has("DEF", T_DEF_NAME), "AutoCorrect-DEF.txt lost the ordinary-only entry"
        .NotOk T_File_Has("DEF", T_LP_NAME), "AutoCorrect-DEF.txt took the large print entry"
        .IsOk T_File_Has("LP", T_LP_NAME), "AutoCorrect-LP.txt lost its own entry"
        .NotOk T_File_Has("LP", T_DEF_NAME), "AutoCorrect-LP.txt took the ordinary entry"
    End With

    ' Then a large print book: the old code wrote the LP list over AutoCorrect-DEF.txt HERE.
    Sh_AutoCorrect_Switch "LP"

    With Suite.Test("the next large print book keeps both files apart")
        .IsOk T_Word_Has(T_LP_NAME), "the large print entry is not in Word"
        .NotOk T_Word_Has(T_DEF_NAME), "the ordinary-only entry leaked into the large print list"
        .IsOk T_File_Has("DEF", T_DEF_NAME), "AutoCorrect-DEF.txt lost the ordinary-only entry"
        .NotOk T_File_Has("DEF", T_LP_NAME), "AutoCorrect-DEF.txt took the large print entry"
    End With

    ' Issue #57. Everything below needs Word's stock list (about 900 entries) to judge against.
    With Suite.Test("Word's list is big enough for the guard tests")
        .IsOk origPlain.Count >= 100, "Word holds only " & CStr(origPlain.Count) & " plain entries"
    End With
    If origPlain.Count < 100 Then GoTo Restore

    ' A braille file of 18 entries, as found on the build box. Putting it up would
    ' delete everything else in Word's list; the guard makes it again from the whole list.
    Sh_AC_Write "BRL", T_List("1/3=x|1/5=x|1/6=x|1/8=x|2/3=x|2/5=x|3/5=x|3/8=x|4/5=x|5/6=x|5/8=x|7/8=x|1/7=x|1/9=x|1/10=x|0/3=x|1/1=x|9/9=x")
    Sh_AutoCorrect_Switch "BRL"

    With Suite.Test("an 18-entry braille file does not cut Word's list (issue #57)")
        .IsOk T_Word_Has(T_LP_NAME), "Word's list lost its entries to the small braille file"
        .IsOk T_File_Has("BRL", T_LP_NAME), "AutoCorrect-BRL.txt was not made again from the whole list"
        .IsEqual Sh_Setting_Read("AutoCorrectTables", "Loaded", ""), "BRL"
    End With

    ' A list cut down in Word: three entries where AutoCorrect-BRL.txt holds the whole list. The
    ' cut list must not be saved over that file, and the next table must bring the list back.
    If Sh_AC_Snapshot(nowPlain, nowRich) Then Sh_AC_Apply T_List("1/3=x|1/5=x|1/6=x"), nowPlain, nowRich
    Sh_AutoCorrect_Switch "LP"

    With Suite.Test("a cut list is not saved, and the next table puts it back (issue #57)")
        .IsOk T_File_Has("BRL", T_LP_NAME), "the cut list was written over AutoCorrect-BRL.txt"
        .IsOk T_Word_Has(T_LP_NAME), "the large print list did not go back up"
        .IsEqual Sh_Setting_Read("AutoCorrectTables", "Loaded", ""), "LP"
    End With

    ' A list emptied of every plain entry, as the build box was found.
    If Sh_AC_Snapshot(nowPlain, nowRich) Then Sh_AC_Apply CreateObject("Scripting.Dictionary"), nowPlain, nowRich
    Sh_AutoCorrect_Switch "DEF"

    With Suite.Test("an emptied list gets the table asked for put back (issue #57)")
        .IsOk T_Word_Has(T_DEF_NAME), "the ordinary list did not go back up"
        .IsEqual Sh_Setting_Read("AutoCorrectTables", "Loaded", ""), "DEF"
    End With

    ' THE CURSOR IN SPANISH TEXT. AutoCorrect.Entries is then the Spanish list, which the switch
    ' used to save as one of the three tables (issue #57, 12/28/2026).
    Dim es As Document, esBefore As Object, esAfter As Object, esRich As Object
    Set es = Documents.Add
    es.Content.Text = "uno dos tres"
    es.Content.LanguageID = wdSpanish
    Selection.SetRange 4, 4
    es.Saved = True
    Sh_AC_Snapshot esBefore, esRich
    Sh_AutoCorrect_Switch "LP"
    Sh_AC_Catch_Up                      ' still in Spanish: nothing may happen
    Sh_AC_Snapshot esAfter, esRich
    With Suite.Test("with the cursor in Spanish the switch waits and touches nothing (issue #57)")
        .IsEqual Sh_Setting_Read("AutoCorrectTables", "Loaded", ""), "DEF"
        .IsOk T_File_Has("DEF", "teh"), "AutoCorrect-DEF.txt lost its English entries"
        .IsEqual Sh_AC_Differences(esBefore, esAfter), 0, "the Spanish list was changed"
        .IsOk es.Saved, "the document was marked as changed"
        .IsEqual Selection.LanguageID, CLng(wdSpanish)
    End With

    es.Content.InsertAfter vbCr & "one two"
    es.Paragraphs(2).Range.LanguageID = wdEnglishUS
    Selection.SetRange es.Paragraphs(2).Range.Start + 2, es.Paragraphs(2).Range.Start + 2
    Sh_AC_Catch_Up
    With Suite.Test("and is done when the cursor reaches English text (issue #57)")
        .IsEqual Sh_Setting_Read("AutoCorrectTables", "Loaded", ""), "LP"
        .IsOk T_Word_Has(T_LP_NAME), "the large print list did not go up"
        .IsOk T_File_Has("DEF", T_DEF_NAME), "AutoCorrect-DEF.txt lost its own entry"
        .IsOk T_File_Has("DEF", "teh"), "AutoCorrect-DEF.txt lost its English entries"
    End With

    ' A table that is really the Spanish list, as an earlier build could leave it.
    If esBefore.Count >= 100 Then
        Sh_AC_Write "BRL", esBefore
        Sh_AutoCorrect_Switch "BRL"
        With Suite.Test("a table holding the Spanish list is made again, not put up (issue #57)")
            .IsOk T_File_Has("BRL", T_LP_NAME), "AutoCorrect-BRL.txt still holds the Spanish list"
            .IsOk T_Word_Has("teh"), "Word's English list was replaced"
        End With
    Else
        Suite.Test("Word has a Spanish list to test with").Fail CStr(esBefore.Count) & " entries"
    End If

Restore:
    ' --- Everything back as it was, whatever happened above. Reached through Resume on an error,
    '     so the handler is no longer active and On Error Resume Next really does hold here.
    On Error Resume Next
    If Not es Is Nothing Then es.Close wdDoNotSaveChanges
    If Not en Is Nothing Then en.Activate
    ' Not only after a whole read: a list left EMPTY (Sh_AC_Snapshot False, but the lists set)
    ' must be filled back too, or Word's clean quit stores the empty list.
    Sh_AC_Snapshot nowPlain, nowRich
    If Not nowPlain Is Nothing Then Sh_AC_Apply origPlain, nowPlain, nowRich
    i = 0
    For Each cfg In Array("DEF", "LP", "BRL")
        path = Sh_AC_Table_File(CStr(cfg))
        If fso.FileExists(path) Then fso.DeleteFile path, True
        If fso.FileExists(path & ".new") Then fso.DeleteFile path & ".new", True
        If hadFile(i) Then fso.MoveFile path & ".vttest", path
        i = i + 1
    Next cfg
    If Len(origRecord) > 0 Then
        Sh_Setting_Write "AutoCorrectTables", "Loaded", origRecord
    Else
        ' Sh_Setting_Write refuses "" on purpose, because "" deletes the key - which is exactly
        ' what is wanted here: there was no record before the test.
        System.PrivateProfileString(Sh_Settings_File(), "AutoCorrectTables", "Loaded") = ""
    End If
    Err.Clear
    On Error GoTo 0

    On Error Resume Next
    If Not en Is Nothing Then en.Close wdDoNotSaveChanges
    On Error GoTo 0

    If Len(runError) > 0 Then Suite.Test("the real switch ran without a VBA error").Fail runError

    With Suite.Test("Word's list and the list files are put back after the test")
        .NotOk T_Word_Has(T_DEF_NAME), "a test entry was left in Word"
        .NotOk T_Word_Has(T_LP_NAME), "a test entry was left in Word"
        .IsEqual Sh_Setting_Read("AutoCorrectTables", "Loaded", ""), origRecord
        i = 0
        For Each cfg In Array("DEF", "LP", "BRL")
            .IsEqual fso.FileExists(Sh_AC_Table_File(CStr(cfg))), hadFile(i), CStr(cfg) & " file presence"
            i = i + 1
        Next cfg
    End With
    Exit Sub

Failed:
    ' Nothing that could raise belongs in here: an error inside an active handler would leave
    ' this Sub without reaching the restore. It is reported after the restore instead.
    runError = "VBA error " & Err.Number & " - " & Err.Description
    Resume Restore
End Sub
