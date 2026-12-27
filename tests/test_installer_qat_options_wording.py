"""The installer's three toolbar options say "Quick Access Toolbar" and "the VistaType LP icons".

Jerry, 12/8/2026: the Restore option read "...then add its icons"; it now says "...then add the
VistaType LP icons", and the Mine option says "the VistaType LP icons" too, instead of "the
VistaType LP and Braille Macros icons". On all three options, "toolbar" became "Quick Access
Toolbar".

Jerry, 12/26/2026: the check box above the options went, a "leave my QAT unchanged" option was
added, and the page has its own heading instead of "Select Additional Tasks".
"""

import re

EXPECTED = {
    "vista": "Replace my Quick Access Toolbar with the standard VistaType LP and Braille Macros "
             "Quick Access Toolbar (save my current QAT so I can put it back later)",
    "mine": "Keep my Quick Access Toolbar exactly as it is, and add the VistaType LP icons on the end",
    "restore": "Put back the Quick Access Toolbar I had before VistaType LP and Braille Macros was "
               "installed, then add the VistaType LP icons",
    "none": "Leave my QAT unchanged. I will add the VistaType LP icons from the VTLP QAT Icons ribbon.",
}


def descriptions(repo_root):
    text = (repo_root / "installer" / "vistatype.iss").read_text(encoding="utf-8-sig")
    return dict(re.findall(r'^Name: "qat(\w+)";[^\n]*\n\s*Description: "([^"]*)"', text, re.M))


def test_the_options_have_the_new_wording(repo_root):
    found = descriptions(repo_root)
    assert found == EXPECTED


def test_no_bare_toolbar_left_in_the_options(repo_root):
    for name in EXPECTED:
        bare = re.sub("Quick Access Toolbar", "", descriptions(repo_root)[name])
        assert "toolbar" not in bare.lower(), name


def test_page_wording(repo_root):
    text = (repo_root / "installer" / "vistatype.iss").read_text(encoding="utf-8-sig")
    for line in (
        "WizardSelectTasks=Quick Access Toolbar (QAT) Settings",
        "SelectTasksDesc=Choose how the installation should handle the QAT.",
        "ReadyMemoTasks=Quick Access Toolbar choice:",
    ):
        assert "\n" + line + "\n" in text


def test_every_choice_is_a_radio_button_under_one_heading(repo_root):
    text = (repo_root / "installer" / "vistatype.iss").read_text(encoding="utf-8-sig")
    tasks = text.split("\n[Tasks]", 1)[1].split("\n[Run]", 1)[0]
    entries = re.findall(r'^Name: "[^"]*";(?:[^\n]*\\\n)*[^\n]*', tasks, re.M)
    assert len(entries) == 4
    assert all("Flags: exclusive" in e for e in entries)
    assert len({re.search(r'GroupDescription: "([^"]*)"', e).group(1) for e in entries}) == 1


def test_upgrade_reads_the_old_names(repo_root):
    """Without this an upgrade moves a user who kept their own toolbar to "Replace"."""
    text = (repo_root / "installer" / "vistatype.iss").read_text(encoding="utf-8-sig")
    body = text.split("function QatChoiceFromRecord(", 1)[1].split("\nend;", 1)[0]
    for name in ("qat\\mine", "qat\\restore", "qat\\vista", "qatmine", "qatrestore", "qatvista"):
        assert "'%s'" % name in body, name


def test_ready_page_wraps_long_lines(repo_root):
    """Jerry, 12/8/2026: the Ready to Install box cut the chosen option off at its right edge."""
    text = (repo_root / "installer" / "vistatype.iss").read_text(encoding="utf-8-sig")
    body = text.split("procedure InitializeWizard();", 1)[1].split("\nend;", 1)[0]
    assert "WizardForm.ReadyMemo.WordWrap := True;" in body


def test_ready_page_wraps_under_the_indent(repo_root):
    """Jerry, 12/8/2026: wrapped lines started at the left edge; they must keep their indent."""
    text = (repo_root / "installer" / "vistatype.iss").read_text(encoding="utf-8-sig")
    assert "function UpdateReadyMemo(" in text
    body = text.split("function UpdateReadyMemo(", 1)[1].split("\nend;", 1)[0]
    assert "WrapWithIndent(" in body
    helper = text.split("function WrapWithIndent(", 1)[1].split("\nend;", 1)[0]
    assert "Rest := Indent +" in helper


def test_ready_page_lists_only_the_choice(repo_root):
    """Jerry, 12/26/2026. Inno puts quotation marks round it, which must come off."""
    text = (repo_root / "installer" / "vistatype.iss").read_text(encoding="utf-8-sig")
    body = text.split("function UpdateReadyMemo(", 1)[1].split("\nend;", 1)[0]
    assert "RemoveQuotes(WizardSelectedTasks(True))" in body
    assert "Text + MemoTasksInfo" not in body
