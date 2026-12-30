"""A save that fails during the conversion says what is and is not on disk (issue #58).

11/30/2026: the save after MathType's Format Equations failed with 5460 on a full disk, and 240
said "Nothing has been saved. Ctrl+Z may put the document back". The book had been saved before
the formatting. The first save failing is 450 now, the second 451, and 240 after a save no longer
says that nothing was saved. The words themselves are tested in tests/vba/TestSaveFailed.bas.
"""
from test_toc_never_deletes_a_line import module_text, procedures, strip_comment

CONVERTER = "Sh_Convert_XML_File_To_Word_Document"


def _code(repo_root, name):
    return [c for c in (strip_comment(l).strip() for l in procedures(module_text(repo_root))[name]) if c]


def test_every_save_is_marked_before_and_after(repo_root):
    code = _code(repo_root, CONVERTER)
    saves = [i for i, c in enumerate(code) if c in ("doc.Save", "dlgSaveAs.Execute")]
    assert len(saves) == 3, f"expected three saves, found {len(saves)}: mark a new one with saveStage"
    first = saves[:2]
    for i in first:
        assert code[i - 1] == "saveStage = 1", code[i - 1:i + 2]
        after_save = i + 1
        if code[i] == "dlgSaveAs.Execute":
            # Issue #55: the document is found again first, because OneDrive swaps it.
            assert code[i + 1] == "Set liveDoc = Sh_Doc_After_Save_As(doc, savedAs)"
            after_save = code.index("End If", i) + 1
        assert code[after_save] in ("saveStage = 2", 'If doc.Path <> "" Then saveStage = 2'), code[i:after_save + 1]
    # Saved by hand while 402 waited, after the Save As was declined.
    assert 'If saveStage < 2 And doc.Path <> "" Then saveStage = 2' in code[saves[1]:saves[2]]
    before, after = code[:saves[2]], code[saves[2]:]
    assert "If saveStage = 2 And Not mtSkip Then saveStage = 3" in before
    assert "If saveStage = 3 Then saveStage = 4" in after


def test_a_failed_save_gets_its_own_message_and_is_logged(repo_root):
    code = _code(repo_root, CONVERTER)
    text = "\n".join(code[code.index("ConvertFailed:"):])
    gate = text.index("If (saveStage = 1 Or saveStage = 3)")
    log = text.index("Sh_Write_Error_Log")
    say = text.index("Sh_Say Sh_Save_Failed_Text(")
    later = text.index("If saveStage >= 2 Then")
    assert gate < log < say < later
    assert text.index("(403)") < gate, "a closed book is 403, not a failed save"
    assert "was saved before this happened" in text[later:], (
        "240 after a save must not say that nothing has been saved")


def test_the_wrong_drive_is_never_named(repo_root):
    # On a first save the drive picked in Save As is not known; the TEMP drive is not it.
    code = _code(repo_root, CONVERTER)
    assert not any("Environ$(\"TEMP\")" in c for c in code[code.index("ConvertFailed:"):])


def test_240_keeps_its_own_words_for_everyone_else(repo_root):
    text = "\n".join(_code(repo_root, "Sh_Report_Error"))
    assert 'If savedNote = "" Then savedNote = "Nothing has been saved.' in text
