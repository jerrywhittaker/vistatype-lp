"""A DAISY book's MathType equations were blank on the page (issue #66, Jerry, 12/14/2026).

The .xml named ./images/U00C00/EQp002-001.jpg and the file was images\\eqp002_001.jpg, so every
equation got the blank stand-in, and message 313 said each one showed its picture. The lookup and
the wording run for real in tests/vba/TestMathML.bas; these check that the converter uses them.
"""
from test_toc_never_deletes_a_line import module_text, procedures

CONVERTER = "Sh_Convert_XML_File_To_Word_Document"


def _body(repo_root, name):
    return "\n".join(procedures(module_text(repo_root))[name])


def test_the_walk_uses_the_pictures_found_for_the_whole_book(repo_root):
    body = _body(repo_root, "Sh_MathML_Put_In")
    find = body.index("picFiles = Sh_MathML_Picture_Files(folderPath, fragments)")
    assert find < body.index("For i = 1 To n") < body.index("picPath = picFiles(i)")
    assert body.index("Sh_Math_MT_Blank = 0") < find, "the count is not started again for each book"


def test_blank_equations_are_counted_only_once_they_are_in(repo_root):
    body = _body(repo_root, "Sh_MathML_Put_MathType")
    placed = body.index("If para.InlineShapes.count <= shapesBefore Then Exit Function")
    assert placed < body.index("If IsEmpty(size) Then Sh_Math_MT_Blank = Sh_Math_MT_Blank + 1")


def test_313_never_claims_a_picture_without_counting(repo_root):
    conv = _body(repo_root, CONVERTER)
    code = "\n".join(l for l in conv.split("\n") if not l.strip().startswith("'"))
    # No MathType, braille, 402 canceled, MathType not reached.
    assert code.count("Sh_MathML_Still_Shows(Sh_Math_MT_Count, Sh_Math_MT_Blank)") == 4
    assert "shows its picture from the book" not in code
    assert "show their pictures from the book" not in code


def test_pictures_wrongly_marked_96_dpi_are_shrunk_for_both_outputs(repo_root):
    """Braille equations "came out in large print" (Jerry, 12/14/2026): 300 dpi pictures marked 96.
    Large print the same, at his asking, later that day."""
    walk = _body(repo_root, "Sh_MathML_Put_In")
    reset = walk.index("Sh_Math_Pic_Scale = 1")
    scale = walk.index('\n    Sh_Math_Pic_Scale = Sh_MathML_Picture_Scale(picFiles)')
    assert reset < walk.index("If n <= 0 Then Exit Function"), "the last book's answer is kept"
    assert "Sh_GP_String_2" not in walk, "only one of large print and braille is sized"
    assert reset < scale < walk.index("For i = 1 To n")
    for sub in ("Sh_MathML_Put_MathType", "Sh_MathML_Put_Picture"):
        body = _body(repo_root, sub)
        assert "Sh_Picture_Says_96(size)" in body and "* Sh_Math_Pic_Scale" in body, sub
