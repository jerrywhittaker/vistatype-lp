"""Prodnotes and Alt-Text on the VistaType LP tab - Jerry, 12/27/2026.

The File Cleanup button Prodnote Review became Prodnotes and Alt-Text, as on the braille tab. It asks
Prodnotes or Alt-Text (438). Prodnotes opens 425 as before; Alt-Text opens a menu with the same
choices (439), a box that stays open (440), and Convert All (441, the question of 427 with its words
changed). What happens to the book is tests/vba/TestAltText.bas.
"""
import re

from test_toc_box_stays_open import form_code
from test_toc_never_deletes_a_line import module_text, procedures


def code(repo_root, name):
    return "\n".join(c for c in procedures(module_text(repo_root))[name] if not c.strip().startswith("'"))


def form(repo_root, name):
    return "\n".join(form_code(repo_root, name))


def click(repo_root, name, button):
    return re.search(rf"Sub {button}_Click\(\)(.*?)End Sub", form(repo_root, name), re.S).group(1)


def test_the_button_asks_first_and_opens_one_menu(repo_root):
    body = code(repo_root, "Lp_Prodnotes_Menu_Starter")
    ask = body.index("Lp_Prodnotes_Or_Alt_Text_Form.Show")
    assert body.index('Lp_Pat_Choice = ""') < ask
    assert re.search(r'Case "Prodnotes"\s+Unload Lp_Prodnotes_Menu_Form\s+Lp_Prodnotes_Menu_Form\.Show', body[ask:])
    assert re.search(r'Case "Alt-Text"\s+Unload Lp_Alt_Text_Menu_Form\s+Lp_Alt_Text_Menu_Form\.Show', body[ask:])
    assert 'Lp_Pat_Choice = "Prodnotes"' in click(repo_root, "Lp_Prodnotes_Or_Alt_Text_Form", "ProdnotesButton")
    assert 'Lp_Pat_Choice = "Alt-Text"' in click(repo_root, "Lp_Prodnotes_Or_Alt_Text_Form", "AltTextButton")


def test_the_alt_text_menu_runs_the_three_macros(repo_root):
    macros = procedures(module_text(repo_root))
    for button, macro in (("ReviewAltTextButton", "Lp_Review_Alt_Text"),
                          ("ConvertAllButton", "Lp_Convert_All_Alt_Text_To_Box"),
                          ("DeleteAllButton", "Lp_Delete_All_Alt_Text")):
        assert f'Run_After_Menu "{macro}"' in click(repo_root, "Lp_Alt_Text_Menu_Form", button)
        assert macros[macro][0].startswith("Public Sub"), "OnTime cannot reach a Private sub"


def test_both_converts_ask_for_the_template_first(repo_root):
    """Jerry: an error message if the LP template is not attached."""
    assert "VistaType LP (135)" in code(repo_root, "Lp_Alt_Has_Template")
    whole = code(repo_root, "Lp_Convert_All_Alt_Text_To_Box")
    assert whole.index("Lp_Alt_Has_Template") < whole.index(".Show") < whole.index("Lp_Alt_Convert_Whole")
    one = code(repo_root, "Lp_Alt_Box_Convert")
    assert one.index("Lp_Alt_Has_Template") < one.index("Lp_Alt_To_Box")


def test_no_replace_all_inside_an_undo_record(repo_root):
    """A Replace All inside an undo record crashes Word (docs/Undo-Audit.md)."""
    for name in ("Lp_Alt_To_Box", "Lp_Alt_Convert_Hits", "Lp_Alt_Delete_Hits", "Lp_Alt_Box_Convert",
                 "Lp_Alt_Delete", "Lp_Alt_Save_Edit", "Lp_Alt_Write", "Lp_Rvp_Insert_Prefix"):
        assert "wdReplaceAll" not in code(repo_root, name), name


def test_typed_alt_text_is_saved_before_the_picture_is_left(repo_root):
    """Alt-Text is edited in the box, so leaving a picture without saving would lose the typing."""
    move = code(repo_root, "Lp_Alt_Move")
    assert move.index("Lp_Alt_Save_Edit") < move.index("Lp_Alt_Go n")
    one = code(repo_root, "Lp_Alt_Box_Convert")
    assert one.index("Lp_Alt_Save_Edit") < one.index("Lp_Alt_To_Box")
    watch = code(repo_root, "Lp_Alt_Watch_Cursor")
    assert watch.index("Lp_Alt_Save_Edit") < watch.index("wdSelectionShape"), "a click in the text saves too"
    assert watch.index("Lp_Alt_Save_Edit") < watch.index("Sh_Box_On_Top"), "under a newer box too"
    for name in ("Lp_Alt_Done", "Lp_Alt_KeyToDocument", "Lp_Alt_Finish"):
        assert "Lp_Alt_Save_Edit" in code(repo_root, name), name
    finish = code(repo_root, "Lp_Alt_Finish")
    assert finish.index("Lp_Alt_Save_Edit") < finish.index("Lp_Alt_IsOn = False")
    # filling the box must not count as typing
    show = code(repo_root, "Lp_Alt_Show")
    assert show.index("Lp_Alt_Filling = True") < show.index(".AltWordsText.Text =") < show.index("Lp_Alt_Filling = False")


def test_the_whole_book_jobs_close_the_review_box(repo_root):
    """Left open, 440 would go on showing words the pictures no longer have."""
    for name in ("Lp_Convert_All_Alt_Text_To_Box", "Dx_Convert_All_Alt_Text_To_TN", "Lp_Alt_Delete_All"):
        body = code(repo_root, name)
        looks = "Lp_Alt_Convert_Whole" if name.startswith("Lp_Convert") else "Lp_Alt_Collect"
        assert body.index("If Lp_Alt_IsOn Then Lp_Alt_Finish") < body.index(looks), name


def test_a_refused_save_stays_on_the_picture(repo_root):
    """Going on would paint over what was typed."""
    for name in ("Lp_Alt_Move", "Lp_Alt_Box_Convert", "Lp_Alt_KeyToDocument", "Lp_Alt_Watch_Cursor"):
        assert "If Not Lp_Alt_Save_Edit() Then Exit Sub" in code(repo_root, name), name
    save = code(repo_root, "Lp_Alt_Save_Edit")
    assert "Lp_Alt_Dirty = True" in save[save.index("eom:"):]
    assert "VistaType LP (449)" in code(repo_root, "Lp_Alt_Done")
    # an error box at every cursor movement would lock the transcriber out of the book
    watch = code(repo_root, "Lp_Alt_Watch_Cursor")
    assert watch.index("If Lp_Alt_Refused Then Exit Sub") < watch.index("Lp_Alt_Save_Edit")


def test_saving_or_closing_the_document_saves_what_was_typed(repo_root):
    events = (repo_root / "src" / "vba" / "VtEvents.cls").read_bytes().decode("latin-1")
    for event in ("App_DocumentBeforeSave", "App_DocumentBeforeClose"):
        assert "Lp_Alt_Before_Save Doc" in re.search(rf"Sub {event}\(.*?End Sub", events, re.S).group(0)


def test_the_document_in_front_stays_in_front(repo_root):
    """Closing the review box brings its own document forward, which may be another one."""
    for name in ("Lp_Convert_All_Alt_Text_To_Box", "Dx_Convert_All_Alt_Text_To_TN", "Lp_Alt_Delete_All",
                 "Lp_Alt_Open"):
        body = code(repo_root, name)
        assert body.index("Set book = ActiveDocument") < body.index("Lp_Alt_Finish") \
            < body.index("Sh_Focus_Document book"), name
        looks = "Lp_Alt_Convert_Whole" if name.startswith("Lp_Convert") else "Lp_Alt_Collect"
        assert body.index("Sh_Focus_Document book") < body.index(looks), name


def test_a_click_is_matched_to_the_right_picture(repo_root):
    watch = code(repo_root, "Lp_Alt_Watch_Cursor")
    assert "Sel.StoryType <> wdMainTextStory" in watch
    assert watch.index("Lp_Alt_Hits(Lp_Alt_At), Sel") < watch.index("For i = 1"), "the one on screen first"
    assert "Anchor.Start" in code(repo_root, "Lp_Alt_Is_Selected"), "names are not unique"


def test_delete_all_asks_first(repo_root):
    body = code(repo_root, "Lp_Alt_Delete_All")
    assert body.index("Sh_Ask(") < body.index("Lp_Alt_Delete_Hits")


def test_the_cursor_watch_is_wired_and_only_the_newest_box_watches(repo_root):
    events = (repo_root / "src" / "vba" / "VtEvents.cls").read_bytes().decode("latin-1")
    assert re.search(r"^\s*Lp_Alt_Watch_Cursor Sel\s*$", events, re.M)
    assert 'Sh_Box_On_Top() <> IIf(Lp_Alt_ForBrl, "dalt", "lalt")' in code(repo_root, "Lp_Alt_Watch_Cursor")


def test_note_361_names_the_button(repo_root):
    note = form(repo_root, "Sh_Prodnote_Info_Form")
    assert "Prodnote Review" not in note
    assert note.count('""Prodnotes and Alt-Text""') == 2
