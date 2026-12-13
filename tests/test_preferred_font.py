"""The preferred font for new documents (Jerry, 12/13/2026): chosen in 424, saved in VistaType.ini,
and already on when 338 opens for a document that is not yet large print. The pure helpers are in
tests/vba/TestLpPrefs.bas; a UserForm cannot be shown headlessly, so this holds the source."""
import re
from pathlib import Path

from test_lp_prefs import body, first


def form(repo_root, name):
    text = (Path(repo_root) / "src/forms" / f"{name}.frm").read_bytes().decode("latin-1").replace("\r\n", "\n")
    return "\n".join(l for l in text.split("\n") if not l.strip().startswith("'"))


def sub(text, name):
    return re.search(rf"Private Sub {name}\([^)]*\)\n(.*?)\nEnd Sub", text, re.S).group(1)


def test_the_attach_saves_it_whichever_choice_was_picked(repo_root):
    lines = body(repo_root, "Lp_Attach_The_Template")
    save = first(lines, r"^\s*If Lp_Pref_Chosen Then Lp_Pref_Save_Font Lp_Pref_Chosen_Font\s*$")
    used = first(lines, r"^\s*Lp_Pref_Chosen = False\b")
    assert save is not None and used is not None and save < used
    assert re.match(r"\s*End If", [l for l in lines[:save] if l.strip() and not l.strip().startswith("'")][-1]), (
        "outside the Save as my default test")


def test_only_the_attach_saves_it(repo_root):
    for p in (Path(repo_root) / "src/forms").glob("*.frm"):
        assert b"Lp_Pref_Save_Font" not in p.read_bytes(), p.name


def test_338_uses_it_for_new_documents_only(repo_root):
    frm = form(repo_root, "Lp_Attach_An_Lp_Template_Form")
    init = sub(frm, "UserForm_Initialize")
    assert (init.index("Lp_Doc_Font_At_Open = ActiveDocument") <
            init.index("Use_Preferred_Font Lp_Pref_Preferred_Font()"))
    use = sub(frm, "Use_Preferred_Font")
    buttons = use.index("FontSans.Value =")
    assert use.index('If Lp_Doc_Font_At_Open <> "" Then Exit Sub') < buttons
    assert use.index("If FontSans.Enabled = False Then Exit Sub") < buttons


def test_an_unchanged_preference_leaves_the_font_buttons_alone(repo_root):
    click = sub(form(repo_root, "Lp_Attach_An_Lp_Template_Form"), "SpacingItalicsButton_Click")
    assert click.index("fontBefore =") < click.index("Lp_Spacing_Italics_Form.Show")
    assert "If Lp_Pref_Chosen_Font <> fontBefore Then Use_Preferred_Font Lp_Pref_Chosen_Font" in click


def test_424_lists_it_and_hands_it_over(repo_root):
    frm = form(repo_root, "Lp_Spacing_Italics_Form")
    assert "Spacing, Italics, & Font Settings (424)" in frm
    assert 'FontLabel.Caption = "Preferred font for new documents"' in frm
    okay = sub(frm, "OkayButton_Click")
    assert okay.index("Lp_Pref_Chosen_Font = fonts(") < okay.index("Lp_Pref_Chosen = True")
