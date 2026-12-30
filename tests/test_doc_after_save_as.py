"""Saving to OneDrive swaps the document (issue #55, reproduced by Jerry 12/30/2026 on 3.0.841).

Word throws the document away during the Save As and puts a fresh one in its place, so the attach
got 5825 "Object has been deleted" from the first line that touched the old one. What the helper does
is tested in Word (tests/vba/TestDocAfterSaveAs.bas); these pin that both savers use it, in time.
"""
import re

from test_toc_never_deletes_a_line import module_text, procedures


def body(repo_root, name):
    return "\n".join(procedures(module_text(repo_root))[name])


def test_the_attach_finds_the_document_before_touching_it(repo_root):
    after = body(repo_root, "Lp_Attach_The_Template").split("dlgSaveAs.Execute\n", 1)[1]
    found = after.index("Set doc = Sh_Doc_After_Save_As(doc, savedAs)")
    assert found < after.index("Sh_Close_And_Reopen(doc, savedAs)")
    assert not re.search(r"\bdoc\.", after[:found])


def test_the_converter_finds_the_document_before_touching_it(repo_root):
    after = body(repo_root, "Sh_Convert_XML_File_To_Word_Document").split("dlgSaveAs.Execute\n", 1)[1]
    found = after.index("Sh_Doc_After_Save_As(doc, savedAs)")
    assert found < after.index("If doc.Path <>")
    for name in ("doc", "currentdoc", "finalDoc"):
        assert "Set %s = liveDoc" % name in after


def test_the_name_is_read_before_the_save(repo_root):
    for name in ("Lp_Attach_The_Template", "Sh_Convert_XML_File_To_Word_Document"):
        text = body(repo_root, name)
        assert text.index("savedAs = Sh_Save_Dialog_Name(dlgSaveAs)") < text.index("dlgSaveAs.Execute\n")


def test_the_reopen_checks_the_document_before_reading_its_folder(repo_root):
    text = body(repo_root, "Sh_Close_And_Reopen")
    assert text.index("Sh_Doc_Still_There(targetDoc)") < text.index("targetDoc.Path")


def test_the_active_document_is_never_assumed_to_be_the_saved_one(repo_root):
    assert "ActiveDocument" not in body(repo_root, "Sh_Doc_After_Save_As")


def test_240_says_saved_only_when_the_save_went_through(repo_root):
    """A full disk or a refused upload fails IN .Execute: then nothing is on disk."""
    text = body(repo_root, "Lp_Attach_The_Template")
    failed = text.split("AttachFailed:")[-1]
    assert failed.index("If Not saveDone Then") < failed.index("Your document was saved before this happened.")
    assert text.count("saveDone = True") == 1
    assert re.search(r"dlgSaveAs\.Execute\n\s*saveDone = True", text)


def test_the_converter_looks_again_after_402(repo_root):
    after = body(repo_root, "Sh_Convert_XML_File_To_Word_Document").split("Sh_Ask_Modeless(lpNote", 1)[1]
    assert after.index("Sh_Doc_After_Save_As(doc, savedAs, 1)") < after.index("Sh_Doc_Is_Open(doc)")


def test_a_failed_reopen_takes_the_bar_down(repo_root):
    after = body(repo_root, "Lp_Attach_The_Template").split("Sh_Close_And_Reopen(doc, savedAs)", 1)[1]
    assert after.index("Sh_Progress_Close") < after.index("VistaType LP (233)")
