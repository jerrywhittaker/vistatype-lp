"""Prodnotes and Alt-Text on the Braille Macros tab - Jerry, 12/29/2026.

Built as the large print one is (test_lp_alt_text.py): the button asks Prodnotes or Alt-Text (452),
Prodnotes opens Prodnote Review (417) and Alt-Text opens Alt-Text Review (453). Converting gives
the TranscriberNote style and nothing else, and needs the BANA template. The engine is large
print's, so what saves typing and follows the cursor is held there; what happens to the book is
tests/vba/TestAltText.bas.
"""
import re

from test_lp_alt_text import click, code, form
from test_toc_never_deletes_a_line import module_text, procedures


def test_the_button_asks_first_and_opens_one_menu(repo_root):
    body = code(repo_root, "Dx_Prodnotes_Alt_Text_Menu_Starter")
    ask = body.index("Dx_Prodnotes_Or_Alt_Text_Form.Show")
    assert body.index('Lp_Pat_Choice = ""') < ask
    for choice, menu in (("Prodnotes", "Dx_Prodnotes_Alt_Text_Menu_Form"), ("Alt-Text", "Dx_Alt_Text_Menu_Form")):
        assert re.search(rf'Case "{choice}"\s+Unload {menu}\s+{menu}\.Show', body[ask:])
    assert 'Lp_Pat_Choice = "Prodnotes"' in click(repo_root, "Dx_Prodnotes_Or_Alt_Text_Form", "ProdnotesButton")
    assert 'Lp_Pat_Choice = "Alt-Text"' in click(repo_root, "Dx_Prodnotes_Or_Alt_Text_Form", "AltTextButton")


def test_the_alt_text_menu_runs_its_three_macros(repo_root):
    macros = procedures(module_text(repo_root))
    for button, macro in (("ReviewAltTextButton", "Dx_Review_Alt_Text"),
                          ("ConvertAllButton", "Dx_Convert_All_Alt_Text_To_TN"),
                          ("DeleteAllButton", "Dx_Delete_All_Alt_Text")):
        assert f'Run_After_Menu "{macro}"' in click(repo_root, "Dx_Alt_Text_Menu_Form", button)
        assert not macros[macro][0].startswith("Private"), "OnTime cannot reach a Private sub"
    # Jerry, 12/29/2026: the two picture tools are on large print's 344 only
    for menu in ("Dx_Alt_Text_Menu_Form", "Dx_Prodnotes_Alt_Text_Menu_Form"):
        assert "Lp_Resize_Pictures_In_Range" not in form(repo_root, menu)
        assert "Lp_Locate_Picture" not in form(repo_root, menu)


def test_both_converts_need_the_bana_template(repo_root):
    needs = code(repo_root, "Dx_Alt_Has_Template")
    assert "Braille Macros (394)" in needs and "Braille Macros (455)" in needs
    whole = code(repo_root, "Dx_Convert_All_Alt_Text_To_TN")
    assert whole.index("Dx_Alt_Has_Template") < whole.index("Lp_Alt_Collect") < whole.index("Sh_Ask(") \
        < whole.index("Lp_Alt_Convert_Whole")
    one = code(repo_root, "Lp_Alt_Box_Convert")
    assert one.index("Dx_Alt_Has_Template(Lp_Alt_Doc)") < one.index("Lp_Alt_To_Box")
    assert "Dx_Alt_Has_Template" not in code(repo_root, "Lp_Alt_Open"), "the box opens on any book"


def test_the_engine_never_names_the_large_print_box_alone(repo_root):
    """Naming the wrong form creates it, invisible, and reads an empty text box as a delete."""
    for name in ("Lp_Alt_Show", "Lp_Alt_Save_Edit", "Lp_Alt_Off_Screen"):
        body = code(repo_root, name)
        assert "Lp_Alt_Box()" in body and "_Form" not in body, name
    for name in ("Lp_Alt_Open", "Lp_Alt_Finish", "Lp_Alt_Box"):
        body = code(repo_root, name)
        assert "Dx_Review_Alt_Text_Form" in body and "Lp_Review_Alt_Text_Form" in body, name


def test_every_message_is_titled_for_its_tab(repo_root):
    macros = procedures(module_text(repo_root))
    text = "\n".join("\n".join(macros[n]) for n in macros if n.startswith(("Lp_Alt_", "Dx_Alt_")))
    for number in (442, 443, 444, 445, 446, 447, 448, 449):
        assert f'"Braille Macros ({number})", "VistaType LP ({number})"' in text, number


def test_no_large_print_prefix_on_the_braille_box(repo_root):
    assert "Prefix" not in form(repo_root, "Dx_Review_Alt_Text_Form")


def test_switching_boxes_keeps_what_word_refused(repo_root):
    """440 to 454 on a protected document: closing the old box would lose the typing unasked."""
    body = code(repo_root, "Lp_Alt_Open")
    assert body.index("If Not Lp_Alt_Save_Edit() Then Exit Sub") < body.index("Lp_Alt_Finish")
