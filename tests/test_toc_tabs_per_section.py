"""LP attach: every TOC line's right (leader) tab lands at its own section's right margin.

Jerry, 12/4/2026, after issue #63: TOCs do sit on landscape pages - whole books in landscape or
on 11 by 17, and books with a TOC on a page turned landscape. Measured on the build box the same
day: a TOC line on a landscape page in a portrait book kept the style's 7.5" tab; a TOC line that
carried a hand-set tab also kept the template's old 7.5" right tab, even in a whole-landscape
book; and in a mirrored book every tab sat past the right margin by the gutter's width.

These are checks on the source. The helpers on real scratch books are
tests/vba/TestTocSectionTabs.bas.
"""
from test_toc_never_deletes_a_line import module_text, procedures

SUB = "Lp_Set_TOC_and_Print_Page_Num_Tab_Stops"
FIT = "Lp_Fit_Style_Tab_To_Sections"
FIT_ALL = "Lp_Fit_Page_Number_And_TOC_Tabs"
TOC_PARA = "Lp_Fit_TOC_Para_Tab"
WIDTH = "Lp_Section_Text_Width"


def _code(lines):
    return [l for l in lines if not l.lstrip().startswith("'")]


def test_the_style_tab_is_section_ones_text_width(repo_root):
    body = "\n".join(_code(procedures(module_text(repo_root))[SUB]))
    assert f"tabPos = {WIDTH}(ActiveDocument.Sections(1).PageSetup)" in body
    assert "TOCTabSetting" not in body


def test_toc_lines_and_page_number_lines_are_fitted_per_section(repo_root):
    # Since 12/4/2026 the fitting lives in Lp_Fit_Page_Number_And_TOC_Tabs, so Import Selected
    # Text can run it too; the attach calls it on the book.
    procs = procedures(module_text(repo_root))
    assert f"{FIT_ALL} ActiveDocument" in "\n".join(_code(procs[SUB]))
    body = "\n".join(_code(procs[FIT_ALL]))
    assert f'{FIT} Doc, "Print Pg Num", wdTabLeaderSpaces, False' in body
    assert "For tocNum = 1 To 5" in body
    assert f'{FIT} Doc, "TOC " & tocNum, wdTabLeaderDots, True' in body


def test_the_width_leaves_out_the_gutter_and_the_fit_uses_it(repo_root):
    procs = procedures(module_text(repo_root))
    width = "\n".join(_code(procs[WIDTH]))
    assert "ps.PageWidth - ps.LeftMargin - ps.RightMargin" in width
    assert "If ps.GutterPos <> wdGutterPosTop Then w = w - ps.Gutter" in width
    fit = "\n".join(_code(procs[FIT]))
    assert f"wanted = {WIDTH}(p.Range.Sections(1).PageSetup)" in fit
    assert f"{TOC_PARA} p, wanted" in fit


def test_a_toc_line_keeps_its_other_tabs_and_nothing_calls_clearall(repo_root):
    procs = procedures(module_text(repo_root))
    body = _code(procs[TOC_PARA])
    text = "\n".join(body)
    assert "ByVal p As Paragraph, ByVal wanted As Single" in text
    # Only right-aligned set stops are ever cleared.
    assert ".CustomTab And .Alignment = wdAlignTabRight" in text
    assert "tabLeader = stops(lastRight).Leader" in text
    assert "stops.Add Position:=wanted, Alignment:=wdAlignTabRight, Leader:=tabLeader" in text
    for name in (SUB, FIT_ALL, FIT, TOC_PARA, WIDTH):
        assert not any("ClearAll" in l for l in _code(procs[name])), name


def test_the_vba_test_is_wired_in(repo_root):
    vba = (repo_root / "tests" / "vba" / "TestTocSectionTabs.bas").read_bytes().decode("latin-1")
    for name in ("Lp_Set_Book_Page_Setup", FIT, WIDTH):
        assert f"'@uses {name}" in vba
    runner = (repo_root / "tests" / "vba" / "VtRunTests.bas").read_bytes().decode("latin-1")
    assert "TestTocSectionTabs_Suite()" in runner
