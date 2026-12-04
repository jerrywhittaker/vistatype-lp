"""The two $pg validation menus are placed from the top margin of the document's first section
(found while fixing issue #63, 12/4/2026).

LP and Braille user forms "Validate $pg Tags (364)" and "Delete/change/add $pg (366)" read
ActiveDocument.PageSetup.TopMargin to sit just above the page. On a book whose sections differ in
top margin that reads 9999999 (wdUndefined, measured on the build box), which put the box ten
million points above the page. They now read the section the start of the document is in.

A UserForm cannot be shown headlessly, so these are checks on the source. The two readings, on a
real two-section book, are tests/vba/TestPgValFormPlacement.bas.
"""
import re

import pytest

FORMS = ("Sh_Valid_Ref_Pg_No_2_Form.frm", "Sh_Valid_Ref_Pg_No_4_Form.frm")
DOC_LEVEL = re.compile(r"\bActiveDocument\.PageSetup\b", re.I)


def _code(repo_root, name):
    raw = (repo_root / "src" / "forms" / name).read_bytes()
    return raw, [l for l in raw.decode("latin-1").splitlines() if not l.lstrip().startswith("'")]


@pytest.mark.parametrize("name", FORMS)
def test_the_menu_never_reads_the_whole_documents_page_setup(repo_root, name):
    _, code = _code(repo_root, name)
    assert [l for l in code if DOC_LEVEL.search(l)] == []


@pytest.mark.parametrize("name", FORMS)
def test_the_menu_reads_the_first_sections_top_margin(repo_root, name):
    _, code = _code(repo_root, name)
    assert sum("pageTopGap = topRange.Sections(1).PageSetup.TopMargin" in l for l in code) == 1
    assert sum("- pageTopGap * zoomF" in l for l in code) == 2


@pytest.mark.parametrize("name", FORMS)
def test_the_form_is_still_crlf(repo_root, name):
    raw, _ = _code(repo_root, name)
    assert raw.count(b"\n") == raw.count(b"\r\n")


def test_the_vba_test_is_wired_in(repo_root):
    runner = (repo_root / "tests" / "vba" / "VtRunTests.bas").read_bytes().decode("latin-1")
    assert "TestPgValFormPlacement_Suite()" in runner
