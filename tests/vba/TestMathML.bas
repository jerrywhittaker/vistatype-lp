Attribute VB_Name = "TestMathML"
'@uses Sh_MathML_Prefix
'@uses Sh_MathML_Placeholder
'@uses Sh_MathML_Fragments
'@uses Sh_MathML_To_Placeholders
'@uses Sh_MathML_Altimg
'@uses Sh_MathML_Picture_Path
'@uses Sh_File_Is_There
'@uses Sh_MathML_Picture_Elsewhere
'@uses Sh_MathML_Picture_Files
'@uses Sh_MathML_Still_Shows
'@uses Sh_MathML_Blank_Message
'@uses Sh_MathML_Picture_Scale
'@uses Sh_MathML_Typed_Roots
'@uses Sh_Page_After_Tag
'@uses Sh_Root_Page_Text
'@uses Sh_Root_Note_Text
'@uses Sh_Put_Root_Note
'@uses Sh_Picture_Says_96
'@uses Sh_Picture_Size_Pt
'@uses Sh_Picture_U32BE
'@uses Sh_Read_File_Bytes
'@uses Sh_MathML_With_Namespace
'@uses Sh_Strip_Xml_Declaration
'@uses Sh_OMML_Package
'@uses Sh_Xml_Start_Tag_Length
'@uses Sh_Xml_Attribute
'@uses Sh_Xml_Unescape
'@uses Sh_Url_Unescape
'@uses Sh_MathML_Placeholder_Positions
'@uses Sh_MathML_Wrap_Fences
'@uses Sh_MathML_Wrap_Fences_In
'@uses Sh_MathML_Longdiv_For_Word
'@uses Sh_MathML_Namespace
'@uses Sh_Picture_Is_Svg
'@uses Sh_Svg_Size_Pt
'@uses Sh_Svg_ViewBox_Pt
'@uses Sh_Html_Img_Sources
'@uses Sh_Svg_Png_Chunk
'@uses Sh_Delete_Folder
'@uses Sh_Pic_Set_Size
'@uses Sh_Pic_Size_Is
'@uses Sh_Close_Unsaved
'@uses Sh_Svg_Temp_Folder
'@uses Sh_Svg_Sweep_Old
'@uses Sh_MathML_Put_MathType
'@uses Sh_MathML_Put_Picture
'
' The string helpers behind the DAISY/NIMAS converter's equations (issue #37): finding a book's
' MathML and its prefix, parking each equation as a placeholder, the picture path from altimg,
' and the namespace put back for MSXML. Large print and braille both get Word equations (OMML)
' or, in large print only, the pictures. Nothing here touches a document. The parts that do -
' Find, InsertXML, AddPicture - are for the headless conversion and for real Word.
'
' From the review of 10/18/2026: start tags read with their quoted values (a ">" in alttext), and
' the altimg unescaped as XML and as a URL.
'
' Version: 2.0  Date: 12/18/2026 - review: sizes read back, the scratch document's Web Options
'                                beat a user's Unicode default, the temporary folder and its
'                                sweep, and the PNGs kept as files, not in memory
' Version: 1.9  Date: 12/18/2026 - .svg equation pictures: the viewBox read as points, the PNGs
'                                Word makes of them, and both kinds of equation that show them -
'                                a MathType equation and a picture - in a hidden scratch book (Jerry)
' Version: 1.8  Date: 12/14/2026 - square roots typed as a symbol, and the note about them (Jerry)
' Version: 1.7  Date: 12/14/2026 - 300 dpi equation pictures that say 96 are shrunk (Jerry)
' Version: 1.6  Date: 12/14/2026 - an equation picture that is not where the .xml says (issue #66)
' Version: 1.5  Date: 11/5/2026  - long division as a Word equation keeps its dividend (issue #50):
'                                reshaped for Word's own stylesheet, which is run on it
' Version: 1.4  Date: 10/20/2026 - brackets MML2OMML.XSL used to split, (-5) into "(|5)" (issue #38):
'                                the MathML is wrapped, and Word's own stylesheet is run on it
' Version: 1.3  Date: 10/20/2026 - the braille MathML text tests and the braille cleanup park
'                                tests are gone with the code they tested: braille gets Word
'                                equations (OMML) now (Jerry)
' Version: 1.2  Date: 10/18/2026 - where the placeholders are, read from the text (the speed fix)
' Version: 1.1  Date: 10/18/2026 - the review's examples
' Version: 1.0  Date: 10/18/2026
'
Option Explicit

Private Function NIMAS_Sample() As String
    ' The shape of the Imagine IM A1 7&8 book: the prefix declared once on the root, inline math.
    NIMAS_Sample = "<dtbook xmlns=""http://www.daisy.org/z3986/2005/dtbook/"" " & _
        "xmlns:m=""http://www.w3.org/1998/Math/MathML"" version=""2005-3"">" & _
        "<p>Solve <m:math id=""m1"" display=""inline"" altimg=""./images/U07C01/EQp010-001.jpg"" alttext="""">" & _
        "<m:mi>x</m:mi><m:mo>+</m:mo><m:mn>2</m:mn></m:math> for x.</p>" & _
        "<p>Then <m:math id=""m2"" display=""inline"" altimg=""./images/U07C01/EQp010-002.jpg"" alttext="""">" & vbCrLf & _
        "  <m:msup><m:mi>y</m:mi><m:mn>2</m:mn></m:msup>" & vbCrLf & "</m:math>.</p></dtbook>"
End Function

Private Function Pic_Eq(ByVal altimg As String) As String
    Pic_Eq = "<m:math altimg=""" & altimg & """><m:mi>x</m:mi></m:math>"
End Function

Private Sub Pic_Book_File(ByVal path As String)
    Dim f As Integer
    f = FreeFile
    Open path For Output As #f
    Print #f, "x"
    Close #f
End Sub

Private Function Svg_File(ByVal path As String, ByVal body As String) As String
    ' A text file holding body. Answers path.
    Dim f As Integer
    On Error Resume Next
    Kill path
    On Error GoTo 0
    f = FreeFile
    Open path For Output As #f
    Print #f, body
    Close #f
    Svg_File = path
End Function

Private Function Svg_Box(ByVal widthPx As String, ByVal heightPx As String, ByVal viewBox As String) As String
    ' A small .svg as the Physics DAISY book writes them: width and height in pixels at 300 dpi,
    ' the viewBox in points. viewBox "" leaves it out.
    Svg_Box = "<svg xmlns=""http://www.w3.org/2000/svg"" version=""1.1"" width=""" & widthPx & _
              """ height=""" & heightPx & """" & IIf(viewBox = "", "", " viewBox=""" & viewBox & """") & ">" & _
              "<rect x=""0"" y=""0"" width=""60"" height=""12"" fill=""black""/></svg>"
End Function

Private Function Root_Eq(ByVal inside As String) As String
    Root_Eq = "<m:math alttext=""x"">" & inside & "</m:math>"
End Function

Private Function Pic_Jpg(ByVal path As String, ByVal w As Long, ByVal h As Long, ByVal dpi As Long) As String
    ' The start of a JPEG, enough to say its size and its dots per inch. Answers path.
    Dim b As Variant, out() As Byte, i As Long, f As Integer
    b = Array(&HFF, &HD8, &HFF, &HE0, 0, 16, &H4A, &H46, &H49, &H46, 0, 1, 1, _
              1, dpi \ 256, dpi Mod 256, dpi \ 256, dpi Mod 256, 0, 0, _
              &HFF, &HC0, 0, 17, 8, h \ 256, h Mod 256, w \ 256, w Mod 256, 3, _
              1, &H22, 0, 2, &H11, 1, 3, &H11, 1, &HFF, &HD9)
    ReDim out(0 To UBound(b))
    For i = 0 To UBound(b)
        out(i) = b(i)
    Next i
    On Error Resume Next
    Kill path
    On Error GoTo 0
    f = FreeFile
    Open path For Binary Access Write As #f
    Put #f, 1, out
    Close #f
    Pic_Jpg = path
End Function

Private Function Pic_Book() As String
    ' A book folder in TEMP whose pictures are named as issue #66's are.
    Dim b As String
    b = Environ$("TEMP") & "\VistaType-eqpics-test\"
    On Error Resume Next
    MkDir b
    MkDir b & "images"
    MkDir b & "images\U01"
    On Error GoTo 0
    Pic_Book_File b & "images\eqp002_001.jpg"
    Pic_Book_File b & "images\eqp003_001.jpg"
    Pic_Book_File b & "images\U01\EQp003-001.jpg"
    Pic_Book_File b & "images\eqp004_001.jpg"
    Pic_Book_File b & "images\EQp005-001.jpg"
    Pic_Book = b
End Function

Private Sub Pic_Book_Gone(ByVal b As String)
    On Error Resume Next
    Kill b & "images\U01\*.jpg"
    Kill b & "images\*.jpg"
    RmDir b & "images\U01"
    RmDir b & "images"
    RmDir Left$(b, Len(b) - 1)
End Sub

Private Function Eq(ByVal body As String) As String
    ' One equation as Sh_MathML_Put_Equation receives it: the namespace back on its own tag.
    Eq = "<m:math xmlns:m=""http://www.w3.org/1998/Math/MathML"">" & body & "</m:math>"
End Function

Private Function Mo(ByVal ch As String) As String
    Mo = "<m:mo>" & ch & "</m:mo>"
End Function

Private Function Minus() As String
    Minus = ChrW(&H2212)
End Function

Private Function Omml_Parts(ByVal mathml As String) As String
    ' Word's own MML2OMML.XSL run on mathml, as Sh_MathML_Put_Equation runs it, and the brackets
    ' it made, each as its number of parts: "1" for (-5) as one part, "2" for (-5) split in
    ' two, "1 2" for two brackets. "ERROR" when the stylesheet or the MathML cannot be read.
    Dim src As Object, xsl As Object, out As Object, d As Object
    Dim omml As String, r As String
    On Error GoTo Failed
    Set xsl = CreateObject("MSXML2.DOMDocument.6.0")
    xsl.async = False
    If Not xsl.Load(Application.Path & "\MML2OMML.XSL") Then GoTo Failed
    Set src = CreateObject("MSXML2.DOMDocument.6.0")
    src.async = False
    If Not src.loadXML(mathml) Then GoTo Failed
    omml = src.transformNode(xsl)
    Set out = CreateObject("MSXML2.DOMDocument.6.0")
    out.async = False
    If Not out.loadXML(omml) Then GoTo Failed
    out.setProperty "SelectionNamespaces", "xmlns:m='http://schemas.openxmlformats.org/officeDocument/2006/math'"
    For Each d In out.selectNodes("//m:d")
        r = r & " " & CStr(d.selectNodes("m:e").length)
    Next d
    Omml_Parts = Trim$(r)
    Exit Function
Failed:
    Omml_Parts = "ERROR"
End Function

Private Function Omml_Of(ByVal mathml As String) As String
    ' Word's own MML2OMML.XSL run on mathml after the two reshapings Sh_MathML_Put_Equation does,
    ' the OMML as text. "ERROR" when the stylesheet or the MathML cannot be read.
    Dim src As Object, xsl As Object
    On Error GoTo Failed
    Set xsl = CreateObject("MSXML2.DOMDocument.6.0")
    xsl.async = False
    If Not xsl.Load(Application.Path & "\MML2OMML.XSL") Then GoTo Failed
    Set src = CreateObject("MSXML2.DOMDocument.6.0")
    src.async = False
    If Not src.loadXML(Sh_MathML_Longdiv_For_Word(Sh_MathML_Wrap_Fences(mathml))) Then GoTo Failed
    Omml_Of = src.transformNode(xsl)
    Exit Function
Failed:
    Omml_Of = "ERROR"
End Function

Public Function TestMathML_Suite() As TestSuite
    Dim Suite As New TestSuite
    Suite.Description = "MathML equations in a DAISY/NIMAS book"

    Dim x As String, f As Variant

    x = NIMAS_Sample()

    ' --- Finding the MathML, and how it is written.
    With Suite.Test("the prefix declared on the root is found")
        .IsEqual Sh_MathML_Prefix(x), "m:"
        .IsEqual Sh_MathML_Prefix(Replace(Replace(x, "m:", "mml:"), "xmlns:m=", "xmlns:mml=")), "mml:"
    End With

    With Suite.Test("MathML as the default namespace on a bare math element is found")
        .IsEqual Sh_MathML_Prefix("<p><math xmlns=""http://www.w3.org/1998/Math/MathML""><mi>x</mi></math></p>"), ""
    End With

    With Suite.Test("a book with no MathML says so")
        .IsEqual Sh_MathML_Prefix("<dtbook><p>No equations here. 2 + 2 = 4</p></dtbook>"), "#"
        .IsEqual Sh_MathML_Prefix(""), "#"
        ' A declaration with no equation after it is no MathML.
        .IsEqual Sh_MathML_Prefix("<dtbook xmlns:m=""http://www.w3.org/1998/Math/MathML""><p>x</p></dtbook>"), "#"
        ' <m:math> under some other namespace is not MathML.
        .IsEqual Sh_MathML_Prefix("<dtbook xmlns:m=""http://example.com/other""><m:math>x</m:math></dtbook>"), "#"
    End With

    ' --- Parking each equation as a placeholder.
    With Suite.Test("placeholders are fixed width, so none is the start of another")
        .IsEqual Sh_MathML_Placeholder(1), "VTEQ000001"
        .IsEqual Sh_MathML_Placeholder(12), "VTEQ000012"
        .IsEqual Sh_MathML_Placeholder(2139), "VTEQ002139"
    End With

    With Suite.Test("every equation is listed, in order, whole")
        f = Sh_MathML_Fragments(x, "m:")
        .IsEqual UBound(f), 1
        .IsEqual Left$(f(0), 15), "<m:math id=""m1"""
        .IsEqual Right$(f(0), 9), "</m:math>"
        .IsEqual Left$(f(1), 15), "<m:math id=""m2"""
        .IsEqual Right$(f(1), 9), "</m:math>"
        .IsOk InStr(f(1), "<m:msup>") > 0, "the second equation runs across lines and is still whole"
    End With

    With Suite.Test("no equations, an empty list")
        f = Sh_MathML_Fragments("<p>none</p>", "m:")
        .IsEqual UBound(f), -1
    End With

    With Suite.Test("each equation becomes its placeholder and nothing else changes")
        .IsEqual Sh_MathML_To_Placeholders(x, "m:"), _
            "<dtbook xmlns=""http://www.daisy.org/z3986/2005/dtbook/"" " & _
            "xmlns:m=""http://www.w3.org/1998/Math/MathML"" version=""2005-3"">" & _
            "<p>Solve VTEQ000001 for x.</p><p>Then VTEQ000002.</p></dtbook>"
        .IsEqual Sh_MathML_To_Placeholders("<p>none</p>", "m:"), "<p>none</p>"
    End With

    With Suite.Test("an empty math element is one equation, not the start of the next")
        f = Sh_MathML_Fragments("<p><m:math id=""e""/> and <m:math id=""f""><m:mi>z</m:mi></m:math></p>", "m:")
        .IsEqual UBound(f), 1
        .IsEqual f(0), "<m:math id=""e""/>"
        .IsEqual Sh_MathML_To_Placeholders("<p><m:math id=""e""/> and <m:math id=""f""><m:mi>z</m:mi></m:math></p>", "m:"), _
            "<p>VTEQ000001 and VTEQ000002</p>"
    End With

    With Suite.Test("<m:mathx> or the like is not taken for a math element")
        .IsEqual UBound(Sh_MathML_Fragments("<p><m:mathx>q</m:mathx></p>", "m:")), -1
    End With

    ' --- The picture an altimg names.
    With Suite.Test("altimg is read from the opening tag")
        f = Sh_MathML_Fragments(x, "m:")
        .IsEqual Sh_MathML_Altimg(f(0)), "./images/U07C01/EQp010-001.jpg"
        .IsEqual Sh_MathML_Altimg("<m:math alttext='a' altimg='pic.jpg'><m:mi>x</m:mi></m:math>"), "pic.jpg"
        .IsEqual Sh_MathML_Altimg("<m:math id=""m3""><m:mi>x</m:mi></m:math>"), ""
    End With

    With Suite.Test("altimg becomes a Windows path in the book folder")
        .IsEqual Sh_MathML_Picture_Path("C:\Books\Imagine\", "./images/U07C01/EQp010-001.jpg"), _
            "C:\Books\Imagine\images\U07C01\EQp010-001.jpg"
        .IsEqual Sh_MathML_Picture_Path("C:\Books\Imagine", "images/EQ 1.jpg"), "C:\Books\Imagine\images\EQ 1.jpg"
        .IsEqual Sh_MathML_Picture_Path("C:\Books\Imagine\", "images/EQ%201.jpg"), "C:\Books\Imagine\images\EQ 1.jpg"
        .IsEqual Sh_MathML_Picture_Path("C:\Books\Imagine\", "D:/pics/eq.jpg"), "D:\pics\eq.jpg"
        .IsEqual Sh_MathML_Picture_Path("C:\Books\Imagine\", ""), ""
    End With

    ' --- The namespace put back, for MSXML (large print, Word equations).
    With Suite.Test("the prefix's namespace goes back on the equation's own tag")
        .IsEqual Sh_MathML_With_Namespace("<m:math id=""m1""><m:mi>x</m:mi></m:math>", "m:"), _
            "<m:math xmlns:m=""http://www.w3.org/1998/Math/MathML"" id=""m1""><m:mi>x</m:mi></m:math>"
        .IsEqual Sh_MathML_With_Namespace("<mml:math><mml:mi>x</mml:mi></mml:math>", "mml:"), _
            "<mml:math xmlns:mml=""http://www.w3.org/1998/Math/MathML""><mml:mi>x</mml:mi></mml:math>"
        .IsEqual Sh_MathML_With_Namespace("<math><mi>x</mi></math>", ""), _
            "<math xmlns=""http://www.w3.org/1998/Math/MathML""><mi>x</mi></math>"
    End With

    With Suite.Test("an equation that already declares it is left alone")
        .IsEqual Sh_MathML_With_Namespace("<m:math xmlns:m=""http://www.w3.org/1998/Math/MathML""><m:mi>x</m:mi></m:math>", "m:"), _
            "<m:math xmlns:m=""http://www.w3.org/1998/Math/MathML""><m:mi>x</m:mi></m:math>"
    End With

    ' --- The OMML package for InsertXML.
    With Suite.Test("the XML declaration MSXML puts on its answer comes off")
        .IsEqual Sh_Strip_Xml_Declaration("<?xml version=""1.0"" encoding=""UTF-16""?>" & vbCrLf & "<m:oMath/>"), "<m:oMath/>"
        .IsEqual Sh_Strip_Xml_Declaration("<m:oMath/>"), "<m:oMath/>"
    End With

    With Suite.Test("the equation sits inside one paragraph of a Flat-OPC package")
        Dim pkg As String
        pkg = Sh_OMML_Package("<m:oMath>Q</m:oMath>")
        .IsOk Left$(pkg, 13) = "<pkg:package ", "starts with the package"
        .IsOk InStr(pkg, "<w:body><w:p><m:oMath>Q</m:oMath></w:p></w:body>") > 0, "the equation is inside one w:p"
        .IsOk InStr(pkg, "pkg:name=""/_rels/.rels""") > 0, "carries the relationships part"
        .IsOk Right$(pkg, 14) = "</pkg:package>", "ends with the package"
    End With

    ' --- The review, 10/18/2026: start tags with a ">" inside a quoted value.
    With Suite.Test("a start tag ends at its own >, not one inside a quoted value")
        .IsEqual Sh_Xml_Start_Tag_Length("<m:math alttext=""x > 2"">x</m:math>"), 24
        .IsEqual Sh_Xml_Start_Tag_Length("<a b='>' c=""'"">x"), 15
        .IsEqual Sh_Xml_Start_Tag_Length("<a b=""x>"), 0
        .IsEqual Sh_Xml_Start_Tag_Length("no tag"), 0
    End With

    With Suite.Test("an attribute is read as an attribute, never from inside another value")
        .IsEqual Sh_Xml_Attribute("<m:math alttext=""x > 2"" altimg=""EQ1.jpg"">", "altimg"), "EQ1.jpg"
        .IsEqual Sh_Xml_Attribute("<m:math alttext='altimg=""no""' altimg=""yes.jpg"">", "altimg"), "yes.jpg"
        .IsEqual Sh_Xml_Attribute("<m:math alttext = 'a' >", "alttext"), "a"
        .IsEqual Sh_Xml_Attribute("<m:math id=""m1"">", "altimg"), ""
    End With

    With Suite.Test("altimg is found after a raw > in alttext")
        .IsEqual Sh_MathML_Altimg("<m:math alttext=""x > 2"" altimg=""./images/EQ1.jpg""><m:mi>x</m:mi></m:math>"), _
            "./images/EQ1.jpg"
    End With

    With Suite.Test("an empty math element with a > in a value does not swallow the next one")
        f = Sh_MathML_Fragments("<p><m:math alttext=""a>b""/> and <m:math id=""f""><m:mi>z</m:mi></m:math></p>", "m:")
        .IsEqual UBound(f), 1
        .IsEqual f(0), "<m:math alttext=""a>b""/>"
        .IsEqual f(1), "<m:math id=""f""><m:mi>z</m:mi></m:math>"
    End With

    ' --- altimg as XML, then as a URL.
    With Suite.Test("XML entities in an attribute become their characters")
        .IsEqual Sh_Xml_Unescape("7&amp;8/EQ&#x20;1&#46;jpg"), "7&8/EQ 1.jpg"
        .IsEqual Sh_Xml_Unescape("&lt;&gt;&quot;&apos;"), "<>""'"
        .IsEqual Sh_Xml_Unescape("&amp;lt;"), "&lt;"
        .IsEqual Sh_Xml_Unescape("AT&T &bogus; &#;"), "AT&T &bogus; &#;"
        .IsEqual Sh_Xml_Unescape("&#x1D465;"), ChrW(&HD835) & ChrW(&HDC65)
    End With

    With Suite.Test("percent escapes become their characters, read as UTF-8")
        .IsEqual Sh_Url_Unescape("EQ%201%C3%A9.jpg"), "EQ 1" & ChrW(233) & ".jpg"
        .IsEqual Sh_Url_Unescape("100% and %zz"), "100% and %zz"
        .IsEqual Sh_Url_Unescape("a%E9b"), "a" & ChrW(233) & "b"
        .IsEqual Sh_Url_Unescape("plain.jpg"), "plain.jpg"
    End With

    With Suite.Test("the picture path reads entities and escapes")
        .IsEqual Sh_MathML_Picture_Path("C:\Books\Imagine IM  A1 7&8\", "./images/7&amp;8/EQ%201.jpg"), _
            "C:\Books\Imagine IM  A1 7&8\images\7&8\EQ 1.jpg"
    End With

    ' --- Square roots typed as a symbol in front of a number (Jerry, 12/14/2026).
    Dim rt As String, pgs As String, nt As String, rd As Document
    rt = "<m:mo id=""a"">" & ChrW(&H221A) & "</m:mo> <m:mn id=""b"">2</m:mn>"

    With Suite.Test("root signs typed as a symbol are counted, with their reference pages")
        .IsEqual Sh_MathML_Typed_Roots("<p>$pg2<p></p></pagenum>" & Root_Eq("<m:mrow>" & rt & "</m:mrow>") & _
            "<p>$pg3</pagenum><p></p>" & Root_Eq(rt) & Root_Eq(rt & rt) & _
            "<p>$pg20</pagenum>" & Root_Eq("<m:mtext>&#x221A;5</m:mtext>"), "m:", pgs), 4
        .IsEqual pgs, "2, 3 (2 equations), 20"
        .IsEqual Sh_MathML_Typed_Roots(Root_Eq("<m:mo>&#8730;</m:mo><m:mn>7</m:mn>"), "m:", pgs), 1
        .IsEqual pgs, "not numbered"
    End With

    With Suite.Test("a real root, a sign with no number, and a sign in alttext are not counted")
        .IsEqual Sh_MathML_Typed_Roots(Root_Eq("<m:msqrt><m:mn>2</m:mn></m:msqrt>") & _
            Root_Eq("<m:mo>" & ChrW(&H221A) & "</m:mo><m:mi>x</m:mi>") & _
            "<m:math alttext=""" & ChrW(&H221A) & "2""><m:msqrt><m:mn>2</m:mn></m:msqrt></m:math>", "m:", pgs), 0
        .IsEqual pgs, ""
    End With

    With Suite.Test("the note goes in front of the book, red, and the book's first paragraph keeps its style")
        nt = Sh_Root_Note_Text(6, "2, 3 (2 equations)", True)
        .IsOk InStr(nt, "6 equations in this book have") > 0
        .IsOk InStr(nt, "Reference pages: 2, 3 (2 equations).") > 0
        .IsOk InStr(nt, "braille") > 0 And InStr(Sh_Root_Note_Text(1, "2", False), "braille") = 0
        .IsOk InStr(Sh_Root_Note_Text(1, "2", False), "One equation in this book has") > 0
        Set rd = Documents.Add(Visible:=False)
        rd.Content.Text = "Title" & vbCr & "Text"
        rd.Paragraphs(1).Style = rd.Styles(wdStyleHeading1)
        Sh_Put_Root_Note rd, nt
        .IsEqual rd.Content.Text, nt & "Title" & vbCr & "Text" & vbCr
        .IsEqual rd.Paragraphs(1).Range.Font.Color, wdColorRed
        .IsEqual rd.Paragraphs(3).Style.NameLocal, rd.Styles(wdStyleNormal).NameLocal
        .IsEqual rd.Paragraphs(4).Style.NameLocal, rd.Styles(wdStyleHeading1).NameLocal
        .IsOk rd.Paragraphs(4).Range.Font.Color <> wdColorRed
        rd.Close SaveChanges:=False
        ' A book that opens with a table: in front of it, not in its first cell.
        Set rd = Documents.Add(Visible:=False)
        rd.Tables.Add rd.Range(0, 0), 2, 2
        rd.Tables(1).Cell(1, 1).Range.Text = "a"
        Sh_Put_Root_Note rd, nt
        .IsEqual rd.Range(0, 0).Information(wdWithInTable), False
        .IsEqual rd.Tables.Count, 1
        .IsEqual rd.Tables(1).Rows.Count, 2
        .IsEqual rd.Tables(1).Range.Start, Len(nt)
        rd.Close SaveChanges:=False
    End With

    ' --- Issue #66: the pictures are in the book, under other names than the .xml gives.
    Dim bk As String, s437 As String
    bk = Pic_Book()

    With Suite.Test("equation pictures not where the .xml says are found in the images folder")
        f = Sh_MathML_Picture_Files(bk, Array(Pic_Eq("./images/U00C00/EQp002-001.jpg"), _
                Pic_Eq("./images/U01/EQp003-001.jpg"), Pic_Eq("./images/U09/EQp005-001.jpg"), _
                Pic_Eq("./images/U09/EQp999-001.jpg"), Pic_Eq("")))
        .IsEqual LBound(f), 1
        .IsEqual UBound(f), 5
        .IsEqual LCase$(f(1)), LCase$(bk & "images\eqp002_001.jpg"), "renamed and moved up a folder"
        .IsEqual f(2), bk & "images\U01\EQp003-001.jpg", "the file the .xml names wins"
        .IsEqual f(3), bk & "images\EQp005-001.jpg", "same name, moved up a folder"
        .IsEqual f(4), bk & "images\U09\EQp999-001.jpg", "not found keeps the named path"
        .IsEqual f(5), "", "no altimg, no picture"
    End With

    With Suite.Test("one picture two different names lead to is given to neither")
        f = Sh_MathML_Picture_Files(bk, Array(Pic_Eq("images/U01/EQp004-001.jpg"), _
                Pic_Eq("images/U02/EQp004-001.jpg")))
        .IsEqual f(1), bk & "images\U01\EQp004-001.jpg"
        .IsEqual f(2), bk & "images\U02\EQp004-001.jpg"
        ' The same name twice is one picture used twice.
        f = Sh_MathML_Picture_Files(bk, Array(Pic_Eq("images/U01/EQp004-001.jpg"), _
                Pic_Eq("images/U01/EQp004-001.jpg")))
        .IsEqual LCase$(f(2)), LCase$(bk & "images\eqp004_001.jpg")
    End With

    With Suite.Test("a path with a wildcard in it, or one Windows cannot read, is not a file")
        .IsEqual Sh_File_Is_There(bk & "images\*.jpg"), False
        .IsEqual Sh_File_Is_There("Q:\no such drive\a.jpg"), False
        .IsEqual Sh_File_Is_There(""), False
        .IsEqual Sh_File_Is_There(bk & "images\eqp002_001.jpg"), True
    End With

    With Suite.Test("equation pictures that say 96 dpi but are really 300 are shrunk to 0.32")
        Dim p39 As String, p82 As String, p20 As String, p300 As String
        p39 = Pic_Jpg(bk & "images\p39.jpg", 44, 39, 96)
        p82 = Pic_Jpg(bk & "images\p82.jpg", 77, 82, 96)
        p20 = Pic_Jpg(bk & "images\p20.jpg", 24, 20, 96)
        p300 = Pic_Jpg(bk & "images\p300.jpg", 371, 100, 300)
        .IsEqual Sh_Picture_Size_Pt(Sh_Read_File_Bytes(p39))(1), 29.25
        .IsEqual Sh_Picture_Size_Pt(Sh_Read_File_Bytes(p300))(3), 300
        .IsEqual Sh_MathML_Picture_Scale(Array(p82, p39, p82)), 0.32, "the Core Curriculum book"
        .IsEqual Sh_MathML_Picture_Scale(Array(p82, p20, p82)), 1, "a real 96 dpi line is 20 pixels"
        .IsEqual Sh_MathML_Picture_Scale(Array(p300, p300)), 1, "marked 300, already right"
        .IsEqual Sh_MathML_Picture_Scale(Array(p300, p39)), 0.32, "only the 96 ones are looked at"
        .IsEqual Sh_MathML_Picture_Scale(Array("", bk & "images\none.jpg")), 1, "no pictures"
        .IsEqual Sh_MathML_Picture_Scale(Array()), 1
        .IsEqual Sh_Picture_Says_96(Empty), False
    End With
    Pic_Book_Gone bk

    With Suite.Test("message 313 says when equations are blank")
        .IsEqual Sh_MathML_Still_Shows(65, 0), "so each one still shows its picture from the book."
        .IsEqual Left$(Sh_MathML_Still_Shows(65, 65), 43), "and 65 equations are blank on the page, bec"
        .IsOk InStr(Sh_MathML_Still_Shows(65, 1), "except that 1 equation is blank") > 0, "one of 65"
        .IsEqual InStr(Sh_MathML_Still_Shows(65, 65), "shows its picture"), 0
    End With

    With Suite.Test("message 437 says the equations are empty and MathType will draw them")
        s437 = Sh_MathML_Blank_Message("DAISY", 1819, 1819)
        .IsOk InStr(s437, "1,819 of the 1,819 MathType equations in this book are empty. They are functioning equations but") > 0, "all of them"
        .IsOk InStr(s437, "pictures of the equations are missing, or are in a format Word cannot use.") > 0, "why"
        .IsOk InStr(s437, "will use MathType to fix this after the book is saved") > 0, "the cure"
        .IsOk InStr(s437, "factory settings (Times New Roman, 12 point)") > 0, "the settings"
        s437 = Sh_MathML_Blank_Message("NIMAS", 65, 1)
        .IsOk InStr(s437, "1 of the 65 MathType equations in this book is empty. It is a functioning equation but") > 0, "one"
    End With

    ' --- Where the placeholders are, read once from the book's text (the speed fix).
    With Suite.Test("placeholder places are read from the text, counted from 0")
        f = Sh_MathML_Placeholder_Positions("ab VTEQ000001 and VTEQ000002.", 2)
        .IsEqual LBound(f), 1
        .IsEqual UBound(f), 2
        .IsEqual f(1), 3
        .IsEqual f(2), 18
        f = Sh_MathML_Placeholder_Positions("VTEQ000001", 1)
        .IsEqual f(1), 0
    End With

    With Suite.Test("each table cell end (CR and BEL) is one place in the book, not two")
        f = Sh_MathML_Placeholder_Positions("x" & Chr$(13) & Chr$(7) & "VTEQ000001", 1)
        .IsEqual f(1), 2
        ' Two cells and a row end before the second one; a BEL AFTER a placeholder moves nothing.
        f = Sh_MathML_Placeholder_Positions("VTEQ000001" & Chr$(13) & Chr$(7) & "y" & Chr$(13) & Chr$(7) & _
                                            Chr$(13) & Chr$(7) & "VTEQ000002" & Chr$(13) & Chr$(7), 2)
        .IsEqual f(1), 0
        .IsEqual f(2), 14
    End With

    With Suite.Test("a placeholder that is missing, or out of order, is -1")
        f = Sh_MathML_Placeholder_Positions("VTEQ000002 VTEQ000001", 2)
        .IsEqual f(1), 11
        .IsEqual f(2), -1
        f = Sh_MathML_Placeholder_Positions("VTEQ000001 VTEQ000003", 3)
        .IsEqual f(1), 0
        .IsEqual f(2), -1
        .IsEqual f(3), 11
        f = Sh_MathML_Placeholder_Positions("", 1)
        .IsEqual f(1), -1
    End With

    With Suite.Test("no placeholders asked for, an empty list")
        f = Sh_MathML_Placeholder_Positions("VTEQ000001", 0)
        .IsEqual UBound(f), -1
    End With

    ' --- Issue #50: long division as a Word equation lost its dividend.
    Dim ld As String, ldOmml As String
    ld = Eq("<m:mn>5</m:mn><m:menclose notation=""longdiv""><m:mn>2</m:mn></m:menclose>")

    With Suite.Test("long division: ')' and a top-bar menclose in place of longdiv")
        .IsEqual Sh_MathML_Longdiv_For_Word(ld), _
            Eq("<m:mn>5</m:mn><m:mrow>" & Mo(")") & "<m:menclose notation=""top""><m:mn>2</m:mn></m:menclose></m:mrow>")
    End With

    With Suite.Test("long division: Word's own stylesheet keeps the dividend, under a top bar")
        ldOmml = Omml_Of(ld)
        .IsOk ldOmml <> "ERROR", "MML2OMML.XSL ran"
        .IsOk InStr(ldOmml, ">2<") > 0, "the dividend 2 is in the Word equation"
        .IsOk InStr(ldOmml, ">)<") > 0, "the ')' is in the Word equation"
        .IsOk InStr(ldOmml, "borderBox") > 0, "the dividend has its top bar"
    End With

    With Suite.Test("long division: MathML with none, or another menclose, comes back as it came")
        x = Eq("<m:mn>5</m:mn>" & Mo("+") & "<m:mn>2</m:mn>")
        .IsEqual Sh_MathML_Longdiv_For_Word(x), x
        x = Eq("<m:menclose notation=""box""><m:mn>2</m:mn></m:menclose>")
        .IsEqual Sh_MathML_Longdiv_For_Word(x), x
        .IsEqual Sh_MathML_Longdiv_For_Word("<m:math>not closed"), "<m:math>not closed"
    End With

    ' --- Issue #38: brackets Word's MML2OMML.XSL used to split at the one operator inside.
    Dim m5 As String, pb As String, wrapped As String
    m5 = Eq("<m:mrow><m:mo stretchy=""false"">(</m:mo>" & Mo(Minus()) & "<m:mn>5</m:mn><m:mo stretchy=""false"">)</m:mo></m:mrow>")
    pb = Eq("<m:mrow>" & Mo("(") & "<m:mi>P</m:mi>" & Mo("+") & "<m:mi>b</m:mi>" & Mo(")") & "</m:mrow>")

    With Suite.Test("(-5): what is inside the brackets becomes one mrow")
        .IsEqual Sh_MathML_Wrap_Fences(m5), _
            Eq("<m:mrow><m:mo stretchy=""false"">(</m:mo><m:mrow>" & Mo(Minus()) & "<m:mn>5</m:mn></m:mrow>" & _
               "<m:mo stretchy=""false"">)</m:mo></m:mrow>")
    End With

    With Suite.Test("(P+b), [x+y], |x+y|, {x+y}: the same")
        .IsEqual Sh_MathML_Wrap_Fences(pb), _
            Eq("<m:mrow>" & Mo("(") & "<m:mrow><m:mi>P</m:mi>" & Mo("+") & "<m:mi>b</m:mi></m:mrow>" & Mo(")") & "</m:mrow>")
        .IsEqual Sh_MathML_Wrap_Fences(Eq("<m:mrow>" & Mo("[") & "<m:mi>x</m:mi>" & Mo("+") & "<m:mi>y</m:mi>" & Mo("]") & "</m:mrow>")), _
            Eq("<m:mrow>" & Mo("[") & "<m:mrow><m:mi>x</m:mi>" & Mo("+") & "<m:mi>y</m:mi></m:mrow>" & Mo("]") & "</m:mrow>")
        .IsEqual Sh_MathML_Wrap_Fences(Eq("<m:mrow>" & Mo("|") & "<m:mi>x</m:mi>" & Mo("+") & "<m:mi>y</m:mi>" & Mo("|") & "</m:mrow>")), _
            Eq("<m:mrow>" & Mo("|") & "<m:mrow><m:mi>x</m:mi>" & Mo("+") & "<m:mi>y</m:mi></m:mrow>" & Mo("|") & "</m:mrow>")
        .IsEqual Sh_MathML_Wrap_Fences(Eq("<m:mrow>" & Mo("{") & "<m:mi>x</m:mi>" & Mo("+") & "<m:mi>y</m:mi>" & Mo("}") & "</m:mrow>")), _
            Eq("<m:mrow>" & Mo("{") & "<m:mrow><m:mi>x</m:mi>" & Mo("+") & "<m:mi>y</m:mi></m:mrow>" & Mo("}") & "</m:mrow>")
    End With

    With Suite.Test("a list keeps its commas: (3, 4) and {1, 2} come back exactly as they came")
        x = Eq("<m:mrow>" & Mo("(") & "<m:mn>3</m:mn>" & Mo(",") & "<m:mn>4</m:mn>" & Mo(")") & "</m:mrow>")
        .IsEqual Sh_MathML_Wrap_Fences(x), x
        x = Eq("<m:mrow>" & Mo("{") & "<m:mn>1</m:mn>" & Mo(",") & "<m:mn>2</m:mn>" & Mo("}") & "</m:mrow>")
        .IsEqual Sh_MathML_Wrap_Fences(x), x
    End With

    With Suite.Test("nested brackets: ((-5)+1) - the inner and the outer are each one part")
        .IsEqual Sh_MathML_Wrap_Fences(Eq("<m:mrow>" & Mo("(") & "<m:mrow>" & Mo("(") & Mo(Minus()) & "<m:mn>5</m:mn>" & Mo(")") & _
                                          "</m:mrow>" & Mo("+") & "<m:mn>1</m:mn>" & Mo(")") & "</m:mrow>")), _
            Eq("<m:mrow>" & Mo("(") & "<m:mrow><m:mrow>" & Mo("(") & "<m:mrow>" & Mo(Minus()) & "<m:mn>5</m:mn></m:mrow>" & Mo(")") & _
               "</m:mrow>" & Mo("+") & "<m:mn>1</m:mn></m:mrow>" & Mo(")") & "</m:mrow>")
    End With

    With Suite.Test("left alone: brackets that do not match, mixed operators, brackets mid-row")
        x = Eq("<m:mrow>" & Mo("(") & Mo(Minus()) & "<m:mn>5</m:mn>" & Mo("]") & "</m:mrow>")
        .IsEqual Sh_MathML_Wrap_Fences(x), x
        x = Eq("<m:mrow>" & Mo("(") & "<m:mi>x</m:mi>" & Mo("+") & "<m:mi>y</m:mi>" & Mo(Minus()) & "<m:mi>z</m:mi>" & Mo(")") & "</m:mrow>")
        .IsEqual Sh_MathML_Wrap_Fences(x), x
        x = Eq("<m:mrow><m:mn>2</m:mn>" & Mo("(") & Mo(Minus()) & "<m:mn>5</m:mn>" & Mo(")") & "</m:mrow>")
        .IsEqual Sh_MathML_Wrap_Fences(x), x
        x = Eq("<m:mrow>" & Mo("(") & "<m:mi>x</m:mi>" & Mo(")") & "</m:mrow>")
        .IsEqual Sh_MathML_Wrap_Fences(x), x
    End With

    With Suite.Test("MathML with no prefix, and MathML that cannot be read")
        .IsEqual Sh_MathML_Wrap_Fences("<math xmlns=""http://www.w3.org/1998/Math/MathML""><mrow><mo>(</mo><mo>" & Minus() & _
                                       "</mo><mn>5</mn><mo>)</mo></mrow></math>"), _
            "<math xmlns=""http://www.w3.org/1998/Math/MathML""><mrow><mo>(</mo><mrow><mo>" & Minus() & _
            "</mo><mn>5</mn></mrow><mo>)</mo></mrow></math>"
        .IsEqual Sh_MathML_Wrap_Fences("<m:math><m:mi>x</m:mi></m:math>"), "<m:math><m:mi>x</m:mi></m:math>"
        .IsEqual Sh_MathML_Wrap_Fences(""), ""
    End With

    With Suite.Test("Word's own MML2OMML.XSL: split before, one part after; a list still two")
        .IsEqual Omml_Parts(m5), "2", "(-5) as it is in the book - got {0}, expected {1}"
        .IsEqual Omml_Parts(Sh_MathML_Wrap_Fences(m5)), "1", "(-5) wrapped - got {0}, expected {1}"
        .IsEqual Omml_Parts(pb), "2", "(P+b) as it is in the book - got {0}, expected {1}"
        .IsEqual Omml_Parts(Sh_MathML_Wrap_Fences(pb)), "1", "(P+b) wrapped - got {0}, expected {1}"
        x = Eq("<m:mrow>" & Mo("(") & "<m:mn>3</m:mn>" & Mo(",") & "<m:mn>4</m:mn>" & Mo(")") & "</m:mrow>")
        .IsEqual Omml_Parts(Sh_MathML_Wrap_Fences(x)), "2", "(3, 4) is still a list of two - got {0}, expected {1}"
        wrapped = Sh_MathML_Wrap_Fences(Eq("<m:mrow>" & Mo("(") & "<m:mrow>" & Mo("(") & Mo(Minus()) & "<m:mn>5</m:mn>" & Mo(")") & _
                                           "</m:mrow>" & Mo("+") & "<m:mn>1</m:mn>" & Mo(")") & "</m:mrow>"))
        .IsEqual Omml_Parts(wrapped), "1 1", "((-5)+1) - got {0}, expected {1}"
    End With

    ' --- .svg equation pictures (Jerry, 12/18/2026): the Physics DAISY book's 1,820.
    Dim vb As Variant
    With Suite.Test("an .svg's size is its viewBox, read as points")
        vb = Sh_Svg_ViewBox_Pt("<svg xmlns=""http://www.w3.org/2000/svg"" version=""1.1"" width=""508.7088125px"" " & _
                               "height=""172.08267916666668px"" viewBox=""0 0 122.090115 41.299843"">")
        .IsEqual vb(0), 122.09, "the Physics book's first picture, width - got {0}, expected {1}"
        .IsEqual vb(1), 41.3, "height - got {0}, expected {1}"
        vb = Sh_Svg_ViewBox_Pt("<svg viewBox=""0 0 164.47 17.22"">")
        .IsEqual vb(0), 164.47
        .IsEqual vb(1), 17.22
        vb = Sh_Svg_ViewBox_Pt("<svg viewBox=""-1.5 -2 30 40.25"">")
        .IsEqual vb(0), 30, "a viewBox that does not start at 0"
        .IsEqual vb(1), 40.25
    End With
    With Suite.Test("viewBox numbers split by commas, spaces or both")
        vb = Sh_Svg_ViewBox_Pt("<svg viewBox=""0,0,20,10"">")
        .IsEqual vb(0), 20
        .IsEqual vb(1), 10
        vb = Sh_Svg_ViewBox_Pt("<svg viewBox=""0, 0 ,20 , 10"">")
        .IsEqual vb(0), 20, "commas with spaces round them"
        .IsEqual vb(1), 10
        vb = Sh_Svg_ViewBox_Pt("<svg" & vbLf & "  viewBox=""0" & vbTab & "0" & vbLf & "7 8""/>")
        .IsEqual vb(0), 7, "tabs and line breaks"
        .IsEqual vb(1), 8
    End With
    With Suite.Test("an .svg with no usable viewBox has no size")
        .IsOk IsEmpty(Sh_Svg_ViewBox_Pt("<svg width=""20pt"" height=""10pt"">")), "width and height only"
        .IsOk IsEmpty(Sh_Svg_ViewBox_Pt("<svg width=""508px"" height=""172px""><rect viewBox=""0 0 1 1""/></svg>")), _
              "a viewBox on another element"
        .IsOk IsEmpty(Sh_Svg_ViewBox_Pt("<svg viewBox='0, 0 ,  20.5'>")), "three numbers"
        .IsOk IsEmpty(Sh_Svg_ViewBox_Pt("<svg viewBox=""0 0 10 10 10"">")), "five numbers"
        .IsOk IsEmpty(Sh_Svg_ViewBox_Pt("<svg viewBox=""0 0 0 10"">")), "no width"
        .IsOk IsEmpty(Sh_Svg_ViewBox_Pt("<svg viewBox=""0 0 a 10"">")), "not a number"
        .IsOk IsEmpty(Sh_Svg_ViewBox_Pt("<svg viewBox=""0 0 2000 10"">")), "wider than 22 inches"
        .IsOk IsEmpty(Sh_Svg_ViewBox_Pt("<svg viewBox="""">")), "empty"
        .IsOk IsEmpty(Sh_Svg_ViewBox_Pt("<html><body>not a picture</body></html>")), "not an .svg"
        .IsOk IsEmpty(Sh_Svg_ViewBox_Pt("")), "nothing"
    End With
    With Suite.Test("the <svg> tag is found after a declaration, a comment, or with a prefix")
        vb = Sh_Svg_ViewBox_Pt("<?xml version=""1.0""?>" & vbLf & "<!-- made by dvisvgm -->" & vbLf & _
                               "<svgx viewBox=""0 0 1 1""/><svg viewBox=""0 0 5 6"">")
        .IsEqual vb(0), 5, "svgx is not svg"
        .IsEqual vb(1), 6
        vb = Sh_Svg_ViewBox_Pt("<svg:svg xmlns:svg=""http://www.w3.org/2000/svg"" viewBox=""0 0 7.5 8"">")
        .IsEqual vb(0), 7.5
    End With
    With Suite.Test("an .svg is known by its extension, capitals or not")
        .IsEqual Sh_Picture_Is_Svg("C:\Books\Physics\images\673610_1_en_12_chapter_tex_equao.svg"), True
        .IsEqual Sh_Picture_Is_Svg("C:\Books\Physics\images\EQ.SVG"), True
        .IsEqual Sh_Picture_Is_Svg("C:\Books\Imagine\images\EQp346-001.jpg"), False
        .IsEqual Sh_Picture_Is_Svg("C:\Books\x.svgz"), False
        .IsEqual Sh_Picture_Is_Svg(""), False
    End With
    With Suite.Test("the <img> sources of Word's filtered HTML, in order")
        Dim srcs As Collection
        Set srcs = Sh_Html_Img_Sources("<p class=MsoNormal><img width=448 height=149 id=""Graphic 1"" " & _
            "src=""vtsvg1_files/image001.png""></p>" & vbCrLf & "<p><IMG width=4 src='a%20b/image002.png'></p>" & _
            "<p><imgx src=""no.png""><img alt=""none""><img data-src=""no.png"" src = c/image003.png></p>")
        .IsEqual srcs.Count, 4
        .IsEqual srcs(1), "vtsvg1_files/image001.png"
        .IsEqual srcs(2), "a b/image002.png", "unescaped as a URL"
        .IsEqual srcs(3), "", "an <img> with no src keeps its place"
        .IsEqual srcs(4), "c/image003.png", "src without quotes, after data-src"
        .IsEqual Sh_Html_Img_Sources("").Count, 0
    End With

    ' Word itself makes the PNGs, in a hidden scratch document, and both kinds of equation that
    ' show a picture take the .svg at its viewBox size. Everything is made in TEMP and deleted.
    Dim sv As String, svDir As String, svGood As String, svBad As String, pics As Object
    Dim docsLeft As Long, made As Long, d As Document, od As Document, r As Range, ok As Boolean
    svDir = Environ$("TEMP") & "\VistaType-svgtest\"
    Sh_Delete_Folder svDir
    MkDir Left$(svDir, Len(svDir) - 1)
    svGood = Svg_File(svDir & "Good.svg", Svg_Box("250px", "50px", "0 0 60 12"))
    svBad = Svg_File(svDir & "nobox.svg", Svg_Box("250px", "50px", ""))
    sv = svDir & "png\"
    MkDir Left$(sv, Len(sv) - 1)
    With Suite.Test("an .svg file's size, read from its bytes")
        vb = Sh_Svg_Size_Pt(Sh_Read_File_Bytes(svGood))
        .IsEqual vb(0), 60
        .IsEqual vb(1), 12
        .IsOk IsEmpty(Sh_Svg_Size_Pt(Sh_Read_File_Bytes(svBad))), "no viewBox"
        .IsOk IsEmpty(Sh_Svg_Size_Pt(Empty)), "no file"
    End With
    ' Before any MathType equation goes in. After the MathType test below, Word raised
    ' -2147467259 reading an .svg's LockAspectRatio in a new hidden document, and once ignored its
    ' new size (measured 12/18/2026); see the note in Sh_MathML_Put_Picture.
    With Suite.Test("an .svg equation picture goes in at its viewBox size, not 4.17 times that")
        Set d = Documents.Add(Visible:=False)
        d.Content.Text = "a VTEQ000001 b"
        ok = Sh_MathML_Put_Picture(d.Range(2, 12), svGood)
        .IsOk ok
        .IsEqual d.InlineShapes.Count, 1
        If d.InlineShapes.Count = 1 Then
            .IsEqual Round(d.InlineShapes(1).Width, 1), 60, "got {0}, expected {1}"
            .IsEqual Round(d.InlineShapes(1).Height, 1), 12
            .IsEqual d.InlineShapes(1).LockAspectRatio, msoTrue
        End If
        .IsEqual InStr(d.Content.Text, "VTEQ"), 0, "the placeholder is gone"
        d.Close SaveChanges:=wdDoNotSaveChanges
    End With
    With Suite.Test("Word makes a PNG of each .svg that has a viewBox, and nothing is left open")
        Set pics = CreateObject("Scripting.Dictionary")
        made = Sh_Svg_Png_Chunk(Array(svBad, svGood, svDir & "missing.svg"), 0, 2, sv, 1, pics)
        .IsEqual made, 1
        ' By name, not by Documents.Count, which lagged a close by one here (measured 12/18/2026).
        docsLeft = 0
        For Each od In Documents
            If LCase$(Left$(od.FullName, Len(sv))) = LCase$(sv) Then docsLeft = docsLeft + 1
        Next od
        .IsEqual docsLeft, 0, "the scratch document is closed"
        .IsOk pics.Exists(LCase$(svGood)), "keyed on the path in small letters"
        .IsOk Not pics.Exists(LCase$(svBad)), "no viewBox: left for the blank stand-in"
        If pics.Exists(LCase$(svGood)) Then
            .IsEqual pics(LCase$(svGood))(1), "png"
            .IsEqual Sh_Picture_Size_Pt(Sh_Read_File_Bytes(CStr(pics(LCase$(svGood))(0))))(2), "png", _
                     "the PNG's own file, kept in the folder until the walk is over"
            .IsEqual pics(LCase$(svGood))(2), 60, "the viewBox's width, in points"
            .IsEqual pics(LCase$(svGood))(3), 12
        End If
    End With
    With Suite.Test("Word's own size steps: Sh_Pic_Size_Is allows a point, or 2 per cent")
        Set d = Documents.Add(Visible:=False)
        d.Content.Text = "a"
        Set r = d.Range(0, 0)
        Dim sp As InlineShape
        Set sp = d.InlineShapes.AddPicture(fileName:=svGood, LinkToFile:=False, SaveWithDocument:=True, Range:=r)
        .IsOk Sh_Pic_Set_Size(sp, 60, 12), "set and read back"
        .IsEqual Round(sp.Width, 1), 60
        .IsEqual Round(sp.Height, 1), 12
        .IsOk Sh_Pic_Size_Is(sp, 60.9, 12.9), "within a point"
        .IsOk Not Sh_Pic_Size_Is(sp, 62, 12), "two points out on 60"
        .IsOk Sh_Pic_Set_Size(sp, 600, 120), "ten times"
        .IsEqual Round(sp.Width, 0), 600
        .IsOk Not Sh_Pic_Set_Size(Nothing, 60, 12), "no picture"
        .IsOk Not Sh_Pic_Set_Size(sp, 0, 12), "no width"
        Sh_Close_Unsaved d
    End With
    With Suite.Test("a user's Web Options saved as Unicode cannot stop the PNGs (review, 12/18/2026)")
        Dim sv2 As String, encWas As Long, bytesU As Variant
        sv2 = svDir & "u\"
        MkDir Left$(sv2, Len(sv2) - 1)
        ' The fault first: a document saved as Unicode filtered HTML has no <img> tags to read.
        Set d = Documents.Add(Visible:=False)
        d.InlineShapes.AddPicture fileName:=svGood, LinkToFile:=False, SaveWithDocument:=True, Range:=d.Range(0, 0)
        d.WebOptions.Encoding = 1200               ' msoEncodingUnicodeLittleEndian
        ' The chunk's page size: on Word's own, Word does not let go of the .htm after Close, and
        ' the test folder cannot be deleted (measured 12/18/2026; see Sh_Svg_Png_Chunk).
        d.PageSetup.PageWidth = 1584
        d.PageSetup.PageHeight = 1584
        d.SaveAs2 fileName:=sv2 & "u.htm", FileFormat:=wdFormatFilteredHTML, AddToRecentFiles:=False
        Sh_Close_Unsaved d
        bytesU = Sh_Read_File_Bytes(sv2 & "u.htm")
        .IsEqual Sh_Html_Img_Sources(StrConv(bytesU, vbUnicode)).Count, 0, "Unicode: tags not readable - got {0}"
        ' Then the chunk, with Word's own default set to Unicode the way a user could set it.
        encWas = Application.DefaultWebOptions.Encoding
        Application.DefaultWebOptions.Encoding = 1200
        Set pics = CreateObject("Scripting.Dictionary")
        made = Sh_Svg_Png_Chunk(Array(svGood), 0, 0, sv2, 1, pics)
        Application.DefaultWebOptions.Encoding = encWas
        .IsEqual made, 1, "the scratch document's own Web Options win - got {0}"
        .IsEqual Application.DefaultWebOptions.Encoding, encWas, "the default is put back"
    End With
    With Suite.Test("a temporary folder of its own; old ones left by a crash are taken away, nothing else")
        Dim tf As String, sw As String, fh As Integer
        tf = Sh_Svg_Temp_Folder()
        .IsEqual Right$(tf, 1), "\"
        .IsOk InStr(tf, "\VistaType-svg-") > 0, tf
        .IsOk Dir(Left$(tf, Len(tf) - 1), vbDirectory) <> "", "it is there"
        Sh_Delete_Folder tf
        .IsEqual Dir(Left$(tf, Len(tf) - 1), vbDirectory), "", "and gone"
        sw = svDir & "sweep"
        MkDir sw
        MkDir sw & "\VistaType-svg-old"
        MkDir sw & "\VistaType-svg-open"
        MkDir sw & "\Other"
        Svg_File sw & "\VistaType-svg-old\a.png", "x"
        Svg_File sw & "\Other\a.png", "x"
        fh = FreeFile
        Open sw & "\VistaType-svg-open\b.png" For Binary Access Read Write Lock Read Write As #fh
        Sh_Svg_Sweep_Old sw, Now + 1
        .IsEqual Dir(sw & "\VistaType-svg-old", vbDirectory), "", "a leftover is deleted"
        .IsEqual Dir(sw & "\VistaType-svg-old~", vbDirectory), "", "renamed, then deleted"
        .IsOk Dir(sw & "\Other\a.png") <> "", "another folder is left alone"
        .IsOk Dir(sw & "\VistaType-svg-open\b.png") <> "", "one with a file open in it is left alone"
        Close #fh
        Sh_Svg_Sweep_Old sw, Now - 1
        .IsOk Dir(sw & "\Other\a.png") <> "", "and one changed since is left alone"
    End With
    With Suite.Test("a MathType equation shows the .svg's PNG at its viewBox size; with none, the blank one")
        Set d = Documents.Add(Visible:=False)
        d.Content.Text = "a VTEQ000001 b VTEQ000002 c"
        Set r = d.Range(2, 12)
        ok = Sh_MathML_Put_MathType(r, "<m:math xmlns:m=""http://www.w3.org/1998/Math/MathML""><m:mi>x</m:mi></m:math>", _
                                    svGood, pics)
        .IsOk ok, "the first equation went in"
        If d.InlineShapes.Count = 1 Then
            .IsEqual Round(d.InlineShapes(1).Width, 1), 60, "first, the PNG - got {0}, expected {1}"
        End If
        ' Found, not counted: the object's EMBED field code makes the text longer than it looks.
        Set r = d.Content
        r.Find.Execute FindText:="VTEQ000002", MatchCase:=True, Forward:=True, Wrap:=wdFindStop
        ok = Sh_MathML_Put_MathType(r, "<m:math xmlns:m=""http://www.w3.org/1998/Math/MathML""><m:mi>y</m:mi></m:math>", _
                                    svGood, Nothing)
        .IsOk ok, "the second equation went in"
        .IsEqual d.InlineShapes.Count, 2
        If d.InlineShapes.Count = 2 Then
            .IsEqual d.InlineShapes(1).OLEFormat.ProgID, "Equation.DSMT4"
            .IsEqual Round(d.InlineShapes(1).Width, 1), 60, "the PNG, at the viewBox's width - got {0}, expected {1}"
            .IsEqual Round(d.InlineShapes(1).Height, 1), 12
            .IsEqual Round(d.InlineShapes(2).Width, 1), 12, "no PNG: the blank 12 point stand-in"
        End If
        d.Close SaveChanges:=wdDoNotSaveChanges
    End With
    Sh_Delete_Folder svDir
    With Suite.Test("the test's own folder is deleted, files and all")
        .IsEqual Dir(Left$(svDir, Len(svDir) - 1), vbDirectory), ""
    End With

    Set TestMathML_Suite = Suite
End Function
