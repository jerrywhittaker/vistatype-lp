"""Export Selected Text gives the new document the selection's page setup (found while fixing
issue #63, 12/4/2026).

The export is a clone of the book; emptying it leaves one section with the page setup of the
book's LAST section, and the line "destDoc.PageSetup = srcDoc.PageSetup" that was meant to put
it right copied nothing (measured on the build box). Lp_Fill_Export_Doc now copies the page
setup onto each section of the export, never onto the whole document.

These are checks on the source. The helper on a real two-section book is
tests/vba/TestExportPageSetup.bas.
"""
import re

from test_toc_never_deletes_a_line import procedures

MACRO = "Lp_Export_Selection_To_NewFile"
HELPER = "Lp_Fill_Export_Doc"

# Any use of a whole document's PageSetup: ActiveDocument.PageSetup, destDoc.PageSetup, ...
DOC_LEVEL = re.compile(r"\b(ActiveDocument|srcDoc|destDoc)\.PageSetup\b", re.I)


def _module(repo_root):
    path = repo_root / "src" / "vba" / "LpExportImportSelectedText.bas"
    return procedures(path.read_bytes().decode("latin-1"))


def test_the_export_never_uses_a_whole_documents_page_setup(repo_root):
    procs = _module(repo_root)
    for name in (MACRO, HELPER):
        bad = [l for l in procs[name] if DOC_LEVEL.search(l)]
        assert bad == [], f"{name} uses a whole document's PageSetup: {bad}"


def test_the_export_fills_its_document_through_the_helper(repo_root):
    procs = _module(repo_root)
    assert sum(f"{HELPER} destDoc, rangeToCopy" in l for l in procs[MACRO]) == 1
    helper = procs[HELPER]
    assert any("destDoc.Sections(k).PageSetup" in l for l in helper)
    assert any("rangeToCopy.Sections(k).PageSetup" in l for l in helper)
    for prop in ("Orientation", "PageWidth", "PageHeight", "TopMargin", "LeftMargin",
                 "MirrorMargins", "Gutter"):
        assert any(f"fromSetup.{prop}" in l for l in helper), prop


def test_the_vba_test_is_wired_in(repo_root):
    vba = (repo_root / "tests" / "vba" / "TestExportPageSetup.bas").read_bytes().decode("latin-1")
    assert f"'@uses {HELPER}" in vba
    runner = (repo_root / "tests" / "vba" / "VtRunTests.bas").read_bytes().decode("latin-1")
    assert "TestExportPageSetup_Suite()" in runner
