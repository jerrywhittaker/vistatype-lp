"""Prodnotes and Alt-Text (438, and 452 for braille) looks before it opens a menu - Jerry, 12/29/2026.

The Prodnotes button looks for prodnotes and the Alt-Text button for Alt-Text. With none, it says so
and the box stays, so the other can be chosen. The macros on the menus then need not look.
"""
import pytest

from test_lp_alt_text import click, code


@pytest.mark.parametrize("name, brl", [("Lp_Prodnotes_Or_Alt_Text_Form", "False"),
                                       ("Dx_Prodnotes_Or_Alt_Text_Form", "True")])
@pytest.mark.parametrize("button, choice", [("ProdnotesButton", "Prodnotes"), ("AltTextButton", "Alt-Text")])
def test_each_button_looks_and_stays_when_there_are_none(repo_root, name, brl, button, choice):
    body = click(repo_root, name, button)
    look = body.index(f'If Not Sh_Pat_Has_Any("{choice}", {brl}) Then Exit Sub')
    assert look < body.index(f'Lp_Pat_Choice = "{choice}"') < body.index("Unload Me")


def test_the_look_says_419_or_442_for_the_right_tab(repo_root):
    body = code(repo_root, "Sh_Pat_Has_Any")
    assert 'IIf(forBrl, "Braille Macros (419)", "VistaType LP (419)")' in body
    assert "Lp_Alt_Say_None forBrl" in body
    # typed in an open review box and not yet in the picture: saved before it is counted
    assert body.index("Lp_Alt_Save_Edit") < body.index("Lp_Alt_Collect(ActiveDocument, True)")


def test_the_menus_macros_do_not_look_again(repo_root):
    for name in ("Lp_Convert_All_Prodnotes_To_Box", "Lp_Convert_All_Alt_Text_To_Box",
                 "Dx_Convert_All_Alt_Text_To_TN", "Lp_Alt_Delete_All"):
        body = code(repo_root, name)
        assert "None" not in body and "Sh_Document_Has_Prodnotes" not in body, name


def test_what_can_be_reached_another_way_still_looks(repo_root):
    """Older toolbars run these two without 438 or 452; and a review box cannot open on an empty list."""
    assert "marked.count = 0" in code(repo_root, "Sh_Delete_Prodnote_Paragraphs")
    assert "Braille Macros (279)" in code(repo_root, "Dx_Change_Prodnotes_To_Transcriber_Notes")
    for name in ("Dx_Rvp_Open", "Lp_Alt_Open"):
        assert "If hits.count = 0 Then" in code(repo_root, name), name
