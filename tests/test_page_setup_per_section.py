"""The attach puts the page setup on each section, not on the whole document (issue #63, 12/4/2026).

On a book whose sections differ in document grid line pitch, every assignment to
ActiveDocument.PageSetup raises 4608 "Value out of range" - margins, mirror, gutter, header
distance and page size alike (measured on the reported book and on a two-section test book).
Lp_Attach_The_Template stopped at "Setting page/screen margins and gutter sizes" on an old book
being re-attached. Each section's own PageSetup takes the same values.

These are checks on the source. The helper on a real two-section book is
tests/vba/TestPageSetupSections.bas.
"""
import re

from test_toc_never_deletes_a_line import module_text, procedures

ATTACH = "Lp_Attach_The_Template"
HELPER = "Lp_Set_Book_Page_Setup"
RESIZE = "Lp_ResizePicturesAndShapesToFitPageWidthAndPageHeight"

# An assignment to the whole document's PageSetup, written either way.
DOC_LEVEL_SET = re.compile(
    r"^\s*(ActiveDocument\.PageSetup\.\w+\s*=|With\s+ActiveDocument\.PageSetup\b)", re.I
)


def _code(lines):
    return [l for l in lines if not l.lstrip().startswith("'")]


def test_the_attach_sets_no_page_setup_on_the_whole_document(repo_root):
    procs = procedures(module_text(repo_root))
    for name in (ATTACH, HELPER, RESIZE):
        bad = [l for l in _code(procs[name]) if DOC_LEVEL_SET.search(l)]
        assert bad == [], f"{name} uses the whole document's PageSetup: {bad}"


def test_the_attach_calls_the_per_section_helper(repo_root):
    procs = procedures(module_text(repo_root))
    calls = [l for l in _code(procs[ATTACH]) if HELPER + " ActiveDocument" in l]
    assert len(calls) == 1
    helper = _code(procs[HELPER])
    assert any("For Each sec In Doc.Sections" in l for l in helper)
    assert any("With sec.PageSetup" in l for l in helper)


def test_the_vba_test_is_wired_in(repo_root):
    vba = (repo_root / "tests" / "vba" / "TestPageSetupSections.bas").read_bytes().decode("latin-1")
    assert f"'@uses {HELPER}" in vba
    runner = (repo_root / "tests" / "vba" / "VtRunTests.bas").read_bytes().decode("latin-1")
    assert "TestPageSetupSections_Suite()" in runner
