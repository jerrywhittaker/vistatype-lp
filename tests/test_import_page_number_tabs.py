"""Import Selected Text (large print): reference page numbers and TOC lines imported from a
portrait document reach the margin of the landscape page they land on (reported by Jerry,
12/4/2026, on 3.0.754).

Measured on the build box with the import's own steps: on a landscape page of a portrait book the
imported lines took the book's style tab, section 1's 7.5", and stopped 2.53" short on a 10" page;
in a whole-landscape book a line that carried a right tab of its own brought it along and stopped
there. The import now runs the attach's own fitting, Lp_Fit_Page_Number_And_TOC_Tabs, on the book
once the text is in.

These are checks on the source. The fitting on real books is tests/vba/TestImportPageNumTabs.bas.
"""
from test_toc_never_deletes_a_line import procedures

IMPORT = "Lp_Import_Exported_Selection_File"
FIT_ALL = "Lp_Fit_Page_Number_And_TOC_Tabs"


def _code(lines):
    return [l.strip() for l in lines if not l.lstrip().startswith("'")]


def _import_code(repo_root):
    path = repo_root / "src" / "vba" / "LpExportImportSelectedText.bas"
    return _code(procedures(path.read_bytes().decode("latin-1"))[IMPORT])


def test_the_import_fits_the_tabs_after_the_text_is_in(repo_root):
    code = _import_code(repo_root)
    placed = code.index("targetRange.FormattedText = sourceRange.FormattedText")
    fits = [i for i, l in enumerate(code) if l == f"{FIT_ALL} destDoc"]
    assert len(fits) == 1, fits
    assert fits[0] > placed
    # On this book, not the hidden file: destDoc is active again before the large print test.
    activate = code.index("destDoc.Activate")
    assert activate < fits[0]
    assert code[fits[0] - 2] == "If Lp_Is_The_Attached_Template_LP = True Then"


def test_the_import_never_clears_all_tab_stops(repo_root):
    assert not any("ClearAll" in l for l in _import_code(repo_root))


def test_the_vba_test_is_wired_in(repo_root):
    vba = (repo_root / "tests" / "vba" / "TestImportPageNumTabs.bas").read_bytes().decode("latin-1")
    assert f"'@uses {FIT_ALL}" in vba
    runner = (repo_root / "tests" / "vba" / "VtRunTests.bas").read_bytes().decode("latin-1")
    assert "TestImportPageNumTabs_Suite()" in runner
