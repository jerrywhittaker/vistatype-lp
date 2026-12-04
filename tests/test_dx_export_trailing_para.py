"""Braille Export Selected Text ends with the selection, not with a blank line (12/4/2026, found
while fixing issue #63).

The export is a clone of the saved book cut down to the selection by two bookmarks. The old
cut stopped at the book's last paragraph mark, which Word will not delete, so every export
that ended before the end of the book ended with an empty paragraph (measured on the build
box). Dx_Cut_Export_To_Selection now does the cut and takes that paragraph off. And a
selection taking in the book's last mark put a bookmark at the very end of the book, which
Word refuses with 4608, so the end bookmark stops one short.

These are checks on the source. The helper on real books is
tests/vba/TestDxExportTrailingPara.bas.
"""
from test_toc_never_deletes_a_line import procedures

MACRO = "Dx_ExportSelectionToNewFile"
HELPER = "Dx_Cut_Export_To_Selection"


def _module(repo_root):
    path = repo_root / "src" / "vba" / "DxExportImportSelectedText.bas"
    return procedures(path.read_bytes().decode("latin-1"))


def _code(lines):
    return [l.split("'", 1)[0] for l in lines]


def test_the_export_is_cut_by_the_helper(repo_root):
    macro = _code(_module(repo_root)[MACRO])
    assert sum(f"{HELPER} destDoc" in l for l in macro) == 1
    # The cut lives in the helper only, not a second copy in the macro.
    assert not any(".Delete" in l and "destDoc.Range(" in l for l in macro)
    # The old "one mark" line could only add a mark, never take the extra one off.
    assert not any("InsertAfter vbCr" in l for l in macro)


def test_the_end_bookmark_stops_short_of_the_last_mark(repo_root):
    macro = _code(_module(repo_root)[MACRO])
    assert any("If endPos > srcDoc.Content.End - 1 Then endPos = srcDoc.Content.End - 1" in l
               for l in macro)
    assert any('Name:="DxExportEnd", Range:=srcDoc.Range(endPos, endPos)' in l for l in macro)


def test_the_helper_takes_off_only_an_unselected_empty_paragraph(repo_root):
    helper = _code(_module(repo_root)[HELPER])
    assert any('lastStart < destDoc.Bookmarks("DxExportEnd").Range.End Then Exit For' in l
               for l in helper)
    assert any("Paragraphs.Last.Range.Delete" in l for l in helper)
    # Never the page setup: DBT makes its own pages (Jerry, 9/24/2026).
    assert not any("PageSetup" in l for l in helper)


def test_the_vba_test_is_wired_in(repo_root):
    vba = (repo_root / "tests" / "vba" / "TestDxExportTrailingPara.bas").read_bytes().decode("latin-1")
    assert f"'@uses {HELPER}" in vba
    runner = (repo_root / "tests" / "vba" / "VtRunTests.bas").read_bytes().decode("latin-1")
    assert "TestDxExportTrailingPara_Suite()" in runner
