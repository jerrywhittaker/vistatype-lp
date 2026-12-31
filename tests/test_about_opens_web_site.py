"""Version & Updates opens the VistaType LP web site, from one form.

Jerry, 12/31/2026: the current version button on Software Agreement (343) opened a PDF on his
Dropbox. It opens vistatypelp.org now, with the version number on the address so the page can say
whether there is a newer one. The braille form (328) was deleted and the braille tab opens 343.
A UserForm blocks the headless runner, so this holds the source.
"""
from test_toc_box_stays_open import form_code
from test_toc_never_deletes_a_line import procedures

FORM = "Lp_About_Title_And_Agreement"


def code(lines):
    return "\n".join(l for l in lines if not l.strip().startswith("'"))


def test_the_button_opens_the_site_with_the_version(repo_root):
    body = code(procedures("\n".join(form_code(repo_root, FORM)))["ViewVersion_Click"])
    assert '"https://vistatypelp.org/?version=" & VT_VERSION' in body
    assert "dropbox" not in body.lower()
    assert "Exit Sub" in body.split("NoInternet:")[0].split("FollowHyperlink")[1], (
        "a page that opened must not go on to the message saying it did not")
    assert "Sh_Say" in body and "MsgBox" not in body


def test_both_tabs_open_the_same_form(repo_root):
    text = (repo_root / "src/vba/LPandBrlMacros.bas").read_bytes().decode("utf-8")
    procs = procedures(text.replace("\r\n", "\n"))
    for name in ("Lp_About", "Dx_About"):
        assert FORM + ".Show" in code(procs[name]), name


def test_the_braille_form_is_gone_everywhere_the_build_looks(repo_root):
    assert not list((repo_root / "src/forms").glob("Dx_About*"))
    for path in ("Makefile", "tools/windows/Import-Vba.ps1", "src/vba/LPandBrlMacros.bas"):
        text = (repo_root / path).read_bytes().decode("utf-8")
        assert "Dx_About_Title_And_Agreement" not in text, path


def test_the_copyright_years_on_the_form_agree(repo_root):
    """343 shows the years twice: a label in the .frx, and the end of the agreement text."""
    frx = (repo_root / "src/forms" / (FORM + ".frx")).read_bytes()
    text = (repo_root / "src/vba/LPandBrlMacros.bas").read_bytes().decode("utf-8")
    doc = (repo_root / "docs/Software-Agreement.md").read_text(encoding="utf-8")
    assert b"        Copyright 2015-2027 Jerry Whittaker\r\n" in frx
    assert '" 2015-2027 Jerry Whittaker  -' in text
    assert "2015\u20132027 Jerry Whittaker" in doc


def test_the_installer_and_readme_carry_the_same_years(repo_root):
    iss = (repo_root / "installer/vistatype.iss").read_bytes().decode("utf-8")
    readme = (repo_root / "README.md").read_text(encoding="utf-8")
    assert iss.count("Copyright (C) 2015-2027 Jerry Whittaker") == 2
    assert readme.count("2015\u20132027 Jerry Whittaker") == 2
