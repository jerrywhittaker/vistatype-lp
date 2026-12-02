Attribute VB_Name = "TestBookType"
'@uses Sh_Detect_Book_Type
'@uses Sh_Book_Type_From_Opf
'
' NIMAS or DAISY, worked out from the book's folder for Convert DAISY/NIMAS to Word (Jerry,
' 12/1/2026). The rule was measured that day on nine real book folders on the build box; these
' build small folders of their own in %TEMP% and delete them afterwards. File reads and writes do
' not hang (TestErrorLog does the same). Nothing here touches a document.
'
' Version: 1.0  Date: 12/1/2026
'
Option Explicit

' Writes a file as UTF-8, the way a book's .opf comes. Its own code, NOT the add-in's.
Private Sub TestBookType_Write(ByVal path As String, ByVal text As String)
    Dim stm As Object
    Set stm = CreateObject("ADODB.Stream")
    stm.Charset = "utf-8"
    stm.Open
    stm.WriteText text
    stm.SaveToFile path, 2
    stm.Close
End Sub

' A new, empty folder under %TEMP%, holding the files named (comma separated). An .opf file gets
' the dc:Format given; every other file is empty.
Private Function TestBookType_Folder(ByVal name As String, ByVal files As String, _
                                     Optional ByVal opfFormat As String = "") As String
    Dim folder As String, f As Variant, body As String
    folder = Environ$("TEMP") & "\VistaType-booktype-" & name & "\"
    TestBookType_Remove folder
    MkDir Left$(folder, Len(folder) - 1)
    If files <> "" Then
        For Each f In Split(files, ",")
            body = ""
            If LCase$(Right$(f, 4)) = ".opf" Then
                body = "<?xml version=""1.0"" encoding=""utf-8""?>" & vbCrLf _
                     & "<package xmlns=""http://openebook.org/namespaces/oeb-package/1.0/"">" & vbCrLf _
                     & "  <metadata><dc-metadata xmlns:dc=""http://purl.org/dc/elements/1.1/"">" & vbCrLf _
                     & "    <dc:Title>Caf" & ChrW(&HE9) & " Math</dc:Title>" & vbCrLf _
                     & "    " & opfFormat & vbCrLf _
                     & "  </dc-metadata></metadata>" & vbCrLf & "</package>" & vbCrLf
            End If
            TestBookType_Write folder & f, body
        Next f
    End If
    TestBookType_Folder = folder
End Function

Private Sub TestBookType_Remove(ByVal folder As String)
    Dim f As String
    On Error Resume Next
    f = Dir(folder & "*.*", vbNormal)
    Do While f <> ""
        Kill folder & f
        f = Dir(folder & "*.*", vbNormal)
    Loop
    RmDir Left$(folder, Len(folder) - 1)
End Sub

Public Function TestBookType_Suite() As TestSuite
    Dim Suite As New TestSuite
    Dim folder As String
    Suite.Description = "NIMAS or DAISY from the book's folder"

    With Suite.Test("the .opf's dc:Format names the type")
        .IsEqual Sh_Book_Type_From_Opf("<dc:Format>NIMAS 1.1</dc:Format>"), "NIMAS"
        .IsEqual Sh_Book_Type_From_Opf("<dc:Format>ANSI/NISO Z39.86-2005</dc:Format>"), "DAISY"
        .IsEqual Sh_Book_Type_From_Opf("<DC:FORMAT>nimas 1.1</DC:FORMAT>"), "NIMAS", "any case"
        .IsEqual Sh_Book_Type_From_Opf("<dc:Format scheme=""x"">" & vbCrLf & "  ANSI/NISO Z39.86-2005  " _
                                       & vbCrLf & "</dc:Format >"), "DAISY", "attributes and white space"
    End With

    With Suite.Test("an .opf that does not say gives nothing")
        .IsEqual Sh_Book_Type_From_Opf(""), ""
        .IsEqual Sh_Book_Type_From_Opf("<dc:Title>NIMAS Z39.86</dc:Title>"), "", "not in dc:Format"
        .IsEqual Sh_Book_Type_From_Opf("<dc:Format>text/xml</dc:Format>"), ""
        .IsEqual Sh_Book_Type_From_Opf("<dc:Formats>NIMAS</dc:Formats>"), "", "another element"
    End With

    With Suite.Test("a NIMAS .opf")
        folder = TestBookType_Folder("opfnimas", "book.xml,book.opf,book.pdf", "<dc:Format>NIMAS 1.1</dc:Format>")
        .IsEqual Sh_Detect_Book_Type(folder), "NIMAS"
        .IsEqual Sh_Detect_Book_Type(Left$(folder, Len(folder) - 1)), "NIMAS", "folder without its last \"
        TestBookType_Remove folder
    End With

    With Suite.Test("a DAISY .opf wins over a .pdf beside it")
        folder = TestBookType_Folder("opfdaisy", "book.xml,book.opf,book.pdf", _
                                     "<dc:Format>ANSI/NISO Z39.86-2005</dc:Format>")
        .IsEqual Sh_Detect_Book_Type(folder), "DAISY"
        TestBookType_Remove folder
    End With

    With Suite.Test("no .opf: a .ncx is DAISY")
        folder = TestBookType_Folder("ncx", "book.xml,book.ncx,book.pdf")
        .IsEqual Sh_Detect_Book_Type(folder), "DAISY"
        TestBookType_Remove folder
    End With

    With Suite.Test("no .opf: a .smil is DAISY")
        folder = TestBookType_Folder("smil", "book.xml,part001.smil")
        .IsEqual Sh_Detect_Book_Type(folder), "DAISY"
        TestBookType_Remove folder
    End With

    With Suite.Test("an .opf that does not say falls through to the .ncx")
        folder = TestBookType_Folder("opfsilent", "book.xml,book.opf,book.ncx", "<dc:Format>text/xml</dc:Format>")
        .IsEqual Sh_Detect_Book_Type(folder), "DAISY"
        TestBookType_Remove folder
    End With

    With Suite.Test("no .opf, .ncx or .smil: a .pdf is NIMAS")
        folder = TestBookType_Folder("pdf", "book.xml,book.pdf")
        .IsEqual Sh_Detect_Book_Type(folder), "NIMAS"
        TestBookType_Remove folder
    End With

    With Suite.Test("a folder that does not say gives nothing, never a guess")
        folder = TestBookType_Folder("empty", "")
        .IsEqual Sh_Detect_Book_Type(folder), "", "empty folder"
        TestBookType_Remove folder
        folder = TestBookType_Folder("xmlonly", "book.xml")
        .IsEqual Sh_Detect_Book_Type(folder), "", "only the .xml"
        TestBookType_Remove folder
        .IsEqual Sh_Detect_Book_Type(""), "", "no folder"
        .IsEqual Sh_Detect_Book_Type(Environ$("TEMP") & "\VistaType-booktype-none\"), "", "no such folder"
    End With

    Set TestBookType_Suite = Suite
End Function
