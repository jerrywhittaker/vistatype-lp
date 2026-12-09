"""Equation Review - Jerry, 12/6/2026.

A new button, "Equation Review", the LAST one in the File Cleanup group on BOTH ribbon tabs. On a
document with no equations it says so (435) and nothing opens. Otherwise it opens Equation Review
(431), a menu: All Equations, MathType Equations, OMML Equations, Cancel. The choice opens Review
Equations (432), a box that stays open: Next, Previous, Done. Shared by both tabs (Sh_Eqr_*); the
messages are titled VistaType LP or Braille Macros by the tab the button was pressed on.

Each part below fails silently in Word: a button not last in its group is in the wrong place on the
transcriber's ribbon; a menu opened before the check stands over a document with nothing to review;
For Each over OMaths took 27 minutes on a 1,861-equation book; a box that does not join the shared
list of boxes gets no F6; a bare MsgBox is none of Tahoma, Okay or an Alt key. The helpers that
take numbers and Ranges are tested in Word by tests/vba/TestEquationReview.bas.
"""
import re

from test_toc_box_stays_open import form_code
from test_toc_never_deletes_a_line import module_text, procedures, strip_comment

STARTERS = {"Lp_Equation_Review_Menu_Starter": "True", "Dx_Equation_Review_Menu_Starter": "False"}
MENU = "Sh_Equation_Review_Menu_Form"
BOX = "Sh_Equation_Review_Form"


def _ribbon(repo_root):
    return (repo_root / "src" / "ribbon" / "customUI14.xml").read_text(encoding="utf-8")


def _code(repo_root, name):
    return [strip_comment(c) for c in procedures(module_text(repo_root))[name]]


def _frm(repo_root, form):
    return (repo_root / "src" / "forms" / f"{form}.frm").read_bytes().decode("latin-1")


def test_the_button_is_last_in_file_cleanup_on_both_tabs(repo_root):
    xml = _ribbon(repo_root)
    for tab, group, prefix in (("tab_VistaType_LP", "grp_mso_c1_1C1CE543", "Lp"),
                               ("tab_Braille_Macros", "grp_mso_c1_18AD7D7A", "Dx")):
        t = re.search(rf'<tab id="{tab}".*?</tab>', xml, re.S).group(0)
        g = re.search(rf'<group id="{group}" label="File Cleanup".*?</group>', t, re.S).group(0)
        ids = re.findall(r'<button id="([^"]+)"', g)
        assert ids[-1] == f"btn_{prefix}_Equation_Review_Menu_Starter", (tab, ids)
        b = re.search(rf'<button id="{ids[-1]}"[^>]*/>', g).group(0)
        assert 'label="Equation Review"' in b
        assert f'tag="{prefix}_Equation_Review_Menu_Starter"' in b
        assert 'onAction="RibbonAction"' in b


def test_the_starters_check_for_equations_before_the_menu(repo_root):
    for name, forLP in STARTERS.items():
        body = [c.strip() for c in _code(repo_root, name) if c.strip()]
        assert f"Sh_Eqr_Menu_Start {forLP}" in body, (name, body)
    body = "\n".join(_code(repo_root, "Sh_Eqr_Menu_Start"))
    doc = body.index('Application.Run MacroName:="Sh_Is_Doc_Open"')
    check = body.index("If mtCount + ommlCount = 0 Then")
    say = body.index('Sh_Say "There are no equations in this document.", '
                     'IIf(Sh_Eqr_ForLP, "VistaType LP (435)", "Braille Macros (435)")')
    show = body.index(f"With {MENU}")
    assert ".Show" in body[show:]
    assert doc < check < say < show, "no equations: say so, and the menu never opens"
    assert "vbModeless" not in body, "the menu is modal; only the box stays open"
    for check_name in ("Lp_Is_The_Attached_Template_LP", "Lp_Is_Lp_Template_Attached",
                       "Dx_Is_BANA_Template_Attached"):
        assert check_name not in body, "any document - no template check"


def test_each_menu_button_shows_its_count(repo_root):
    """Jerry, 12/9/2026: "All Equations - Count = nnnnn", and the same for MathType and OMML.
    Counted once, before the menu opens; set after the Unload, or Show would build a fresh form
    without them."""
    body = "\n".join(_code(repo_root, "Sh_Eqr_Menu_Start"))
    assert "mtCount = Sh_Count_MathType_Equations(ActiveDocument)" in body, "the same count as 401"
    assert "ommlCount = ActiveDocument.OMaths.count" in body
    unload = body.index(f"Unload {MENU}")
    show = body.index(".Show")
    for button, words, n in (("AllButton", "All Equations", "mtCount + ommlCount"),
                             ("MathTypeButton", "MathType Equations", "mtCount"),
                             ("OMMLButton", "OMML Equations", "ommlCount")):
        line = f'.{button}.Caption = Sh_Eqr_Button_Caption("{words}", {n})'
        assert unload < body.index(line) < show, button
    cap = "\n".join(_code(repo_root, "Sh_Eqr_Button_Caption"))
    assert 'words & " - Count = " & Format(n, "#,##0")' in cap


def test_the_box_says_how_to_edit_each_equation(repo_root):
    """Jerry, 12/9/2026: a line above "Use F6 or Shift+F6..." - OMML is corrected on the screen,
    MathType by a double click, or MathType must be installed. Set wherever the top line is, so a
    cursor moved into another equation gets it too. The wording is tested in Word by
    tests/vba/TestEquationReview.bas."""
    show = "\n".join(_code(repo_root, "Sh_Eqr_Show_Count"))
    assert "EditHelp.Caption = Sh_Eqr_Edit_Help(thisKind, Sh_Eqr_MT_Installed)" in show
    opener = "\n".join(_code(repo_root, "Sh_Eqr_Open"))
    assert opener.index("Sh_Eqr_MT_Installed = Sh_MathType_Is_Installed()") < opener.index(".Show vbModeless")
    text = "\n".join(_code(repo_root, "Sh_Eqr_Edit_Help"))
    for line in ("Correct the selected OMML equation on the screen or click the equation's right bar to open the OMML editor.",
                 "Double click the equation to edit in MathType.",
                 "MathType must be installed in order to edit this equation."):
        assert f'"{line}"' in text, line


def test_the_titles_follow_the_tab_and_are_written_out(repo_root):
    """Written out in full, so tests/test_message_numbers_unique.py can see each number."""
    text = module_text(repo_root)
    for n in (433, 434, 435, 436):
        assert f'IIf(Sh_Eqr_ForLP, "VistaType LP ({n})", "Braille Macros ({n})")' in text, n


def test_no_constant_shares_a_name_with_a_procedure(repo_root):
    """VBA ignores case: SH_EQR_ALL beside Sub Sh_Eqr_All stopped the whole module compiling
    (found in review, 12/6/2026). The VBA test bundle cannot see it - it takes only what it uses."""
    text = module_text(repo_root)
    consts = {m.lower() for m in re.findall(r"^\s*(?:Private |Public )?Const\s+(\w+)", text, re.M)}
    procs = {m.lower() for m in re.findall(
        r"^\s*(?:Private |Public )?(?:Sub|Function|Property \w+)\s+(\w+)", text, re.M)}
    assert not (consts & procs), sorted(consts & procs)


def test_the_menu_form(repo_root):
    raw = _frm(repo_root, MENU)
    assert 'Caption         =   "Equation Review (431)"' in raw
    code = "\n".join(form_code(repo_root, MENU))
    for button, macro in (("AllButton", "Sh_Eqr_All"), ("MathTypeButton", "Sh_Eqr_MathType"),
                          ("OMMLButton", "Sh_Eqr_OMML")):
        m = re.search(rf"Sub {button}_Click\(\)(.*?)End Sub", code, re.S)
        assert m and f'Run_After_Menu "{macro}"' in m.group(1), button
    cancel = re.search(r"Sub CancelButton_Click\(\)(.*?)End Sub", code, re.S)
    assert cancel and "Unload Me" in cancel.group(1) and "Run_After_Menu" not in cancel.group(1)
    # The red X is Cancel (Jerry, 10/11/2026): nothing runs.
    x = re.search(r"Sub UserForm_QueryClose\(.*?\)(.*?)End Sub", code, re.S)
    assert x is None or "Run_After_Menu" not in x.group(1)
    for macro in ("Sh_Eqr_All", "Sh_Eqr_MathType", "Sh_Eqr_OMML"):
        assert procedures(module_text(repo_root)).get(macro), f"{macro} is missing"
        assert re.search(rf"^Public Sub {macro}\(\)", module_text(repo_root), re.M), (
            f"{macro} must be Public with no arguments: the OnTime bridge runs it by name")


def test_the_box_stays_open_and_its_x_is_done(repo_root):
    raw = _frm(repo_root, BOX)
    assert 'Caption         =   "Review Equations (432)"' in raw
    code = "\n".join(form_code(repo_root, BOX))
    for button, macro in (("NextButton", "Sh_Eqr_Next"), ("PrevButton", "Sh_Eqr_Previous"),
                          ("DoneButton", "Sh_Eqr_Done")):
        m = re.search(rf"Sub {button}_Click\(\)(.*?)End Sub", code, re.S)
        assert m and macro in m.group(1), button
    x = re.search(r"Sub UserForm_QueryClose\(.*?\)(.*?)End Sub", code, re.S).group(1)
    assert "Cancel = True" in x and "Sh_Eqr_Done" in x
    opener = "\n".join(_code(repo_root, "Sh_Eqr_Open"))
    assert f"{BOX}.Show vbModeless" in opener
    # joins the list of boxes before the box first moves the selection
    assert opener.index("Sh_Eqr_BindKeys") < opener.index(f"{BOX}.Show vbModeless") < opener.index("Sh_Eqr_Go first")


def test_the_box_is_on_the_shared_lists(repo_root):
    shared = (repo_root / "src" / "vba" / "ShNonModalMessage.bas").read_bytes().decode("latin-1")
    sprocs = procedures(shared)
    assert re.search(r'Case "eqr"\s+Sh_Eqr_ToggleFocus', "\n".join(sprocs["Sh_Box_ToggleFocus"]))
    assert re.search(r'Case "eqr"\s+Sh_Eqr_AltKey key', "\n".join(sprocs["Sh_Box_AltKey"]))
    assert re.search(r'Case "eqr"\s+(\'.*\s+)?Sh_Box_AltKeys = "NPD"', "\n".join(sprocs["Sh_Box_AltKeys"]))
    events = (repo_root / "src" / "vba" / "VtEvents.cls").read_bytes().decode("latin-1")
    hook = re.search(r"Private Sub App_WindowSelectionChange\(.*?End Sub", events, re.S).group(0)
    assert "Sh_Eqr_Watch_Cursor Sel" in hook
    watch = "\n".join(_code(repo_root, "Sh_Eqr_Watch_Cursor"))
    assert 'If Sh_Box_On_Top() <> "eqr" Then Exit Sub' in watch
    assert "Sh_Eqr_Holding(" in watch, "found by halving the list, not by reading every equation"


def test_omml_equations_are_read_by_index(repo_root):
    for name in ("Sh_Eqr_Collect", "Sh_Eqr_Menu_Start"):
        body = "\n".join(_code(repo_root, name))
        assert not re.search(r"For Each \w+ In \w+\.OMaths", body), (
            f"{name}: For Each over OMaths took 27 minutes on a 1,861-equation book")
    collect = "\n".join(_code(repo_root, "Sh_Eqr_Collect"))
    assert "doc.OMaths(i).Range.Duplicate" in collect
    mt = "\n".join(_code(repo_root, "Sh_Eqr_Is_MathType_Shape"))
    assert 'LCase$(Left$(progId, 13)) = "equation.dsmt"' in mt, "the same test as message 401's count"


def test_messages_go_through_sh_say_and_done_says_nothing(repo_root):
    procs = procedures(module_text(repo_root))
    eqr = {n: [strip_comment(c) for c in v] for n, v in procs.items() if n.startswith("Sh_Eqr_")}
    text = "\n".join("\n".join(v) for v in eqr.values())
    assert "MsgBox" not in text
    for n in (433, 434, 435, 436):
        assert f'"VistaType LP ({n})", "Braille Macros ({n})"' in text, f"message {n} is missing"
    for quiet in ("Sh_Eqr_Done", "Sh_Eqr_Finish"):
        assert "Sh_Say" not in "\n".join(eqr[quiet]), f"{quiet}: Done just closes (Jerry, 12/6/2026)"
    assert "UndoClear" not in text and "StartCustomRecord" not in text, "it changes nothing"
