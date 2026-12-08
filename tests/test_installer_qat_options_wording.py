"""The installer's three toolbar options say "Quick Access Toolbar" and "the VistaType LP icons".

Jerry, 12/8/2026: the Restore option read "...then add its icons"; it now says "...then add the
VistaType LP icons", and the Mine option says "the VistaType LP icons" too, instead of "the
VistaType LP and Braille Macros icons". On all three options, "toolbar" became "Quick Access
Toolbar".
"""

import re

EXPECTED = {
    "vista": "Replace my Quick Access Toolbar with the standard VistaType LP and Braille Macros "
             "Quick Access Toolbar (mine is saved, and I can get it back)",
    "mine": "Keep my Quick Access Toolbar exactly as it is, and add the VistaType LP icons on the end",
    "restore": "Put back the Quick Access Toolbar I had before VistaType LP and Braille Macros was "
               "installed, then add the VistaType LP icons",
}


def descriptions(repo_root):
    text = (repo_root / "installer" / "vistatype.iss").read_text(encoding="utf-8-sig")
    return dict(re.findall(r'^Name: "qat\\(\w+)";\s*Description: "([^"]*)"', text, re.M))


def test_three_options_have_the_new_wording(repo_root):
    found = descriptions(repo_root)
    for name, wording in EXPECTED.items():
        assert found.get(name) == wording, name


def test_no_bare_toolbar_left_in_the_options(repo_root):
    for name in EXPECTED:
        bare = re.sub("Quick Access Toolbar", "", descriptions(repo_root)[name])
        assert "toolbar" not in bare.lower(), name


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
