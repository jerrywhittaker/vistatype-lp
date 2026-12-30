Attribute VB_Name = "TestDocAfterSaveAs"
'@uses Sh_Doc_After_Save_As
'@uses Sh_Bare_Doc_Name
'@uses Sh_Close_And_Reopen
'
' Saving to OneDrive makes Word swap the document for a fresh one (issue #55, reproduced by Jerry
' 12/30/2026): whoever holds the old one gets 5825 "Object has been deleted". The build box has no
' OneDrive, so the swap is made by hand: a scratch document is saved and closed, and a second one is
' then saved under the same name. Each test checks that the old one really is dead before relying
' on it.
'
' THE SCRATCH DOCUMENTS HAVE TO BE Visible:=True, unlike the other tests'. One made with
' Visible:=False is not thrown away by Close - Word keeps it, alive, and refuses its name to the
' next (5153). Word itself is hidden, so nothing shows. They live in the temp folder, never touch
' the Selection, and are closed and deleted at the end.
'
' Version: 1.0  Date: 12/30/2026
'
Option Explicit

Public Function TestDocAfterSaveAs_Suite() As TestSuite
    Dim Suite As New TestSuite
    Suite.Description = "The document is found again after a save to OneDrive (issue #55)"

    TestAfterSave_Names Suite.Test("a name is the same with or without folder, address or extension")
    TestAfterSave_Swapped Suite.Test("a swapped document is found by the name just saved")
    TestAfterSave_Alive Suite.Test("a document that was not swapped is handed straight back")
    TestAfterSave_Unknown Suite.Test("another open document is never handed back by mistake")
    TestAfterSave_TwoAlike Suite.Test("Book.docx is found with Book.doc open beside it")

    Set TestDocAfterSaveAs_Suite = Suite
End Function

Private Sub TestAfterSave_Names(ByVal T As TestCase)
    T.IsEqual Sh_Bare_Doc_Name("C:\Users\x\OneDrive\New Book.docx"), "new book", "a disk path"
    T.IsEqual Sh_Bare_Doc_Name("https://d.docs.live.net/123/Documents/New Book.docx"), "new book", "a web address"
    T.IsEqual Sh_Bare_Doc_Name("https://d.docs.live.net/123/Documents/New%20Practice%20Book%20One.docx"), _
              "new practice book one", "a web address as Word really gives it, spaces as %20"
    T.IsEqual Sh_Bare_Doc_Name("https://d.docs.live.net/1/R%C3%A9sum%C3%A9%20100%25.docx"), _
              "r" & ChrW(233) & "sum" & ChrW(233) & " 100%", "accents and a percent sign"
    T.IsEqual Sh_Bare_Doc_Name("C:\Books\50%20off.docx"), "50%20off", "a disk name is left as it is"
    T.IsEqual Sh_Bare_Doc_Name("New Book"), "new book", "the name alone"
    T.IsEqual Sh_Bare_Doc_Name(Chr$(34) & "New Book.docx" & Chr$(34)), "new book", "in quotation marks"
    T.IsEqual Sh_Bare_Doc_Name("Unit 1.5"), "unit 1.5", "a period in the name is kept"
    T.IsEqual Sh_Bare_Doc_Name("Unit 1.5.docx"), "unit 1.5", "and with an extension"
    T.IsEqual Sh_Bare_Doc_Name(""), "", "nothing"
End Sub

Private Function TestAfterSave_Path(ByVal leaf As String) As String
    TestAfterSave_Path = Environ$("TEMP") & "\" & leaf & ".docx"
End Function

Private Function TestAfterSave_Make(ByVal leaf As String) As Document
    Dim d As Document
    Set d = Documents.Add(Visible:=True)
    d.Content.Text = leaf
    d.SaveAs2 fileName:=TestAfterSave_Path(leaf), FileFormat:=wdFormatXMLDocument, AddToRecentFiles:=False
    Set TestAfterSave_Make = d
End Function

Private Sub TestAfterSave_Drop(ByVal d As Document, ByVal leaf As String)
    On Error Resume Next
    If Not d Is Nothing Then d.Close SaveChanges:=wdDoNotSaveChanges
    Kill TestAfterSave_Path(leaf)
    Err.Clear
    On Error GoTo 0
End Sub

' What Err.Number the document gives when its folder is read: 0 when it is alive.
Private Function TestAfterSave_ErrorOf(ByVal d As Document) As Long
    Dim p As String
    On Error Resume Next
    p = d.Path
    TestAfterSave_ErrorOf = Err.Number
    Err.Clear
    On Error GoTo 0
End Function

Private Sub TestAfterSave_Swapped(ByVal T As TestCase)
    Const LEAF As String = "VtTest55 Swapped"
    Dim old As Document
    Dim fresh As Document
    Dim got As Document

    Set old = TestAfterSave_Make(LEAF)
    old.Close SaveChanges:=wdDoNotSaveChanges
    Set fresh = TestAfterSave_Make(LEAF)

    T.IsEqual TestAfterSave_ErrorOf(old), 5825, "the old document is dead (the fault), got " & TestAfterSave_ErrorOf(old)
    Set got = Sh_Doc_After_Save_As(old, "https://d.docs.live.net/87/Documents/VtTest55%20Swapped.docx")
    T.IsEqual Not (got Is Nothing), True, "found from the web address OneDrive gives (3.0.843 missed it)"
    Set got = Sh_Doc_After_Save_As(old, LEAF)
    T.IsEqual Not (got Is Nothing), True, "the fresh one is found"
    If Not got Is Nothing Then T.IsEqual got.FullName, fresh.FullName, "and it is the right one"
    T.IsEqual (Sh_Close_And_Reopen(old) Is Nothing), True, "the reopen answers Nothing for a dead one"
    Set got = Sh_Close_And_Reopen(old, LEAF)
    T.IsEqual Not (got Is Nothing), True, "given the name, the reopen finds the live one"
    If Not got Is Nothing Then
        T.IsEqual got.FullName, TestAfterSave_Path(LEAF), "and reopens that"
        Set fresh = got
    End If

    TestAfterSave_Drop fresh, LEAF
End Sub

Private Sub TestAfterSave_Alive(ByVal T As TestCase)
    Const LEAF As String = "VtTest55 Alive"
    Dim d As Document
    Dim got As Document

    Set d = TestAfterSave_Make(LEAF)
    Set got = Sh_Doc_After_Save_As(d, "some other name")
    T.IsEqual Not (got Is Nothing), True, "found"
    If Not got Is Nothing Then T.IsEqual got.FullName, d.FullName, "the same document"
    TestAfterSave_Drop d, LEAF
End Sub

Private Sub TestAfterSave_Unknown(ByVal T As TestCase)
    Const LEAF As String = "VtTest55 Gone"
    Const OTHER As String = "VtTest55 Other"
    Const THIRD As String = "VtTest55 Third"
    Dim gone As Document
    Dim d2 As Document
    Dim d3 As Document

    Set d2 = TestAfterSave_Make(OTHER)
    Set d3 = TestAfterSave_Make(THIRD)
    Set gone = TestAfterSave_Make(LEAF)
    gone.Close SaveChanges:=wdDoNotSaveChanges

    T.IsEqual TestAfterSave_ErrorOf(gone), 5825, "the old document is dead (the fault)"
    T.IsEqual (Sh_Doc_After_Save_As(gone, LEAF) Is Nothing), True, "nothing, rather than the wrong book"

    TestAfterSave_Drop d3, THIRD
    T.IsEqual (Sh_Doc_After_Save_As(gone, LEAF, 2) Is Nothing), True, "nor with one fewer open"

    TestAfterSave_Drop d2, OTHER
    TestAfterSave_Drop Nothing, LEAF
End Sub

' The whole name wins. The name alone, with two documents answering to it, is not enough.
Private Sub TestAfterSave_TwoAlike(ByVal T As TestCase)
    Const LEAF As String = "VtTest55 Alike"
    Dim gone As Document
    Dim oldType As Document
    Dim fresh As Document
    Dim got As Document
    Dim docPath As String

    docPath = Environ$("TEMP") & "\" & LEAF & ".doc"
    Set oldType = Documents.Add(Visible:=True)
    oldType.SaveAs2 fileName:=docPath, FileFormat:=wdFormatDocument, AddToRecentFiles:=False
    Set gone = TestAfterSave_Make(LEAF)
    gone.Close SaveChanges:=wdDoNotSaveChanges
    Set fresh = TestAfterSave_Make(LEAF)

    T.IsEqual TestAfterSave_ErrorOf(gone), 5825, "the old document is dead (the fault)"
    Set got = Sh_Doc_After_Save_As(gone, LEAF & ".docx", 2)
    T.IsEqual Not (got Is Nothing), True, "found by its whole name"
    If Not got Is Nothing Then T.IsEqual got.FullName, fresh.FullName, "and it is the .docx"
    T.IsEqual (Sh_Doc_After_Save_As(gone, LEAF, 2) Is Nothing), True, "not guessed from the name alone"

    TestAfterSave_Drop fresh, LEAF
    T.IsEqual (Sh_Doc_After_Save_As(gone, LEAF & ".docx", 2) Is Nothing), True, "the .doc is not taken for the .docx"
    TestAfterSave_Drop oldType, LEAF
    On Error Resume Next
    Kill docPath
    Err.Clear
    On Error GoTo 0
End Sub
