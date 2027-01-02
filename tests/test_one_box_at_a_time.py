"""No other macro starts while a box that stays open is up (Jerry, 1/2/2027, issue #72).

A modeless box leaves the ribbon working, so a template could be attached, or Full File Cleanup
run, in the middle of a $pg validation. Sh_Box_Blocks is asked first, in RibbonAction and at the
top of every macro that has a keyboard shortcut. See docs/Reported-Errors.md.

Each of these fails silently in Word: a box whose title here is not its window's whole title is
never found, so it blocks nothing; a shortcut without the check goes round it. What each press
means is tested in tests/vba/TestModelessBoxes.bas. The windows themselves need Word on a screen.
"""
import re

import pytest

from test_box_alt_keys_in_book import BOXES
from test_form_caption_constants_match import caption, constant_value
from test_toc_never_deletes_a_line import module_text, procedures


def procs(repo_root, module):
    return procedures((repo_root / "src/vba" / module).read_bytes().decode("latin-1"))


def first_statement(lines):
    """The first line that does something: not the Sub line, a Dim, a comment or a blank."""
    for c in lines:
        c = c.strip()
        if c and not c.startswith("'") and not re.match(r"(Public |Private )?(Sub|Dim)\b", c):
            return c
    return ""


def shortcut_macros(repo_root):
    found = set()
    for p in (repo_root / "src/keymap").glob("*.xml"):
        found |= {m.lower() for m in re.findall(r'macroName="LPANDBRL\.\w+\.(\w+)"', p.read_text(encoding="utf-8"))}
    return found


def test_the_ribbon_asks_first(repo_root):
    first = first_statement(procs(repo_root, "RibbonCallbacks.bas")["RibbonAction"])
    assert re.match(r"If Sh_Box_Blocks\(control\.Tag\) Then Exit Sub", first), first


def test_every_shortcut_has_its_macro(repo_root):
    """Ctrl+Alt+Shift+P, C outlived the macro it ran by three months (issue #73)."""
    have = {k.lower() for k in procedures(module_text(repo_root))}
    assert shortcut_macros(repo_root) <= have, shortcut_macros(repo_root) - have


def test_every_shortcut_asks_first(repo_root):
    by_lower = {k.lower(): (k, v) for k, v in procedures(module_text(repo_root)).items()}
    macros = shortcut_macros(repo_root)
    assert len(macros) >= 6
    for m in macros:
        name, lines = by_lower[m]
        assert re.match(rf'If Sh_Box_Blocks\("{name}"\) Then Exit Sub', first_statement(lines)), (
            f"{name} has a shortcut and does not ask Sh_Box_Blocks first")


@pytest.mark.parametrize("key", [k for k in BOXES if k not in ("msg", "pg2", "pg4")])
def test_each_box_has_its_whole_title(repo_root, key):
    who, form, _ = BOXES[key]
    body = "\n".join(procs(repo_root, "ShNonModalMessage.bas")["Sh_Box_Title"])
    m = re.search(rf'Case "{who}"\s*\n\s*Sh_Box_Title = "([^"]*)"', body)
    assert m, f"{who} has no title in Sh_Box_Title, so it blocks nothing"
    assert m.group(1) == caption(repo_root, form + ".frm")


def test_the_pg_menus_use_their_own_titles(repo_root):
    body = "\n".join(procs(repo_root, "ShNonModalMessage.bas")["Sh_Box_Title"])
    assert re.search(r"pgMenu = 2 Then Sh_Box_Title = SH_PGVAL_TITLE_LIST", body)
    assert re.search(r"pgMenu = 4 Then Sh_Box_Title = SH_PGVAL_TITLE_DOC", body)
    assert constant_value(repo_root, "ShNonModalMessage.bas", "SH_PGVAL_TITLE_LIST")


def test_every_box_that_joins_the_list_is_known(repo_root):
    """A box added later must be in BOXES, which is what the title test above goes through."""
    joined = set()
    for p in (repo_root / "src/vba").glob("*.bas"):
        joined |= set(re.findall(r'^\s*Sh_Box_Opened "(\w+)"', p.read_bytes().decode("latin-1"), re.M))
    assert joined == {who for who, _, _ in BOXES.values()}


def test_own_buttons_are_ribbon_macros(repo_root):
    body = "\n".join(procs(repo_root, "ShNonModalMessage.bas")["Sh_Box_Own_Buttons"])
    xml = (repo_root / "src/ribbon/customUI14.xml").read_text(encoding="utf-8")
    tags = {t.lower() for t in re.findall(r'tag="([^"]+)"', xml)}
    own = {n for s in re.findall(r'= "\|([^"]*)\|"', body) for n in s.split("|")}
    assert own and own <= tags, own - tags


def test_a_failed_macro_takes_its_progress_bar_down(repo_root):
    """Left up, the bar would look like a job still running and refuse every button."""
    code = "\n".join(procs(repo_root, "RibbonCallbacks.bas")["RibbonAction"])
    failed = code[code.index("Failed:"):]
    assert failed.index("errNum = Err.Number") < failed.index("Sh_Progress_Close") < failed.index("Sh_Report_Error")


def test_the_bars_x_does_not_free_the_buttons_under_a_running_job(repo_root):
    """Found in review: the X unloaded the bar, and the block went with it, mid-job. The X is now
    remembered, and anything only a running job calls puts the block back."""
    p = procs(repo_root, "ShNonModalMessage.bas")
    assert any("Sh_Progress_Dismissed = True" in c for c in p["Sh_Progress_Dismiss"])
    for name in ("Sh_Progress_Open", "Sh_Progress_Say", "Sh_Progress_Show", "Sh_Spin_DoEvents"):
        assert any("Sh_Progress_Dismissed = False" in c for c in p[name]), name
    # The tick runs from a timer, job or no job, so it must not.
    assert not any("Sh_Progress_Dismissed" in c for c in p["Sh_Progress_Tick"])
    form = (repo_root / "src/forms/Sh_Convert_Progress_Form.frm").read_bytes().decode("latin-1")
    close = form[form.index("Sub UserForm_QueryClose"):]
    assert "Cancel = True" in close and "Sh_Progress_Dismiss" in close
