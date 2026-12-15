"""A root sign typed as a symbol in front of a number gets a note in the book (Jerry, 12/14/2026).

Six of the Core Curriculum book's equations are <m:mo>(root sign)</m:mo><m:mn>2</m:mn>, not a real
root. The count, the pages, the words and the placing run for real in tests/vba/TestMathML.bas;
this checks that the converter uses them, and where.
"""
from test_toc_never_deletes_a_line import module_text, procedures


def test_the_converter_puts_the_note_in_before_the_font_and_the_save(repo_root):
    conv = "\n".join(procedures(module_text(repo_root))["Sh_Convert_XML_File_To_Word_Document"])
    count = conv.index("rootCount = Sh_MathML_Typed_Roots(importText, mathPrefix, rootPages)")
    put_in = conv.rindex("mathNote = Sh_MathML_Put_In(")
    note = conv.index("Sh_Put_Root_Note finalDoc,")
    font = conv.index("Sh_Set_Whole_Document_Font doc")
    # After the equations: they are put in by position, and the note would move every one.
    assert count < put_in < note < font < conv.index("dlgSaveAs.Execute")
    assert 'If mathMode <> "PICTURE" Then rootCount' in conv
