"""TOCTabSetting - the "Right Margin Tab Setting" figure - is gone (found while fixing issue #63,
12/4/2026).

It was the page width less the two margins, so in a mirrored book it left out the gutter. It was
worked out in three places - LP user form "Attach LP Template & Select Output Media" (338),
Lp_Get_Doc_Setup_Params and Sh_Doc_Info - stored nowhere, shown in no box (only in a test display
that is commented out), and since 89cf8da it drove no tab: the TOC and page number tabs come from
Lp_Section_Text_Width, which does leave out the gutter. A figure nobody reads cannot be wrong if
it does not exist, so it was removed rather than corrected.

This checks the code, comments aside, never mentions it again - including the declaration, so a
line put back without one would show up here rather than as a compile error on a transcriber's
machine.
"""
import pathlib


def _code_lines(path):
    text = path.read_bytes().decode("latin-1")
    return [l for l in text.splitlines() if not l.lstrip().startswith("'")]


def test_no_code_works_out_or_declares_toc_tab_setting(repo_root):
    files = sorted((repo_root / "src" / "vba").glob("*.bas")) \
        + sorted((repo_root / "src" / "vba").glob("*.cls")) \
        + sorted((repo_root / "src" / "forms").glob("*.frm"))
    assert files
    hits = [f"{p.name}: {l.strip()}" for p in files for l in _code_lines(p)
            if "toctabsetting" in l.lower()]
    assert hits == []


def test_form_338_is_still_crlf(repo_root):
    raw = (repo_root / "src" / "forms" / "Lp_Attach_An_Lp_Template_Form.frm").read_bytes()
    assert raw.count(b"\n") == raw.count(b"\r\n")
