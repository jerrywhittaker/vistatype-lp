"""Validate $pg Tags pressed while a validation is already open (Jerry, 1/1/2027).

With Validate $pg Tags (364) or Delete/change/add $pg (366) on screen, the ribbon button started a
second validation. Both buttons now ask Sh_PgVal_Already_Open first. On the large print side it has
to come before the tag count: that count stops with End, which wipes out the open validation.

What each press means is tests/vba/TestPgValAlreadyOpen.bas; these are checks on the source.
"""
import re

import pytest

from test_toc_never_deletes_a_line import module_text, procedures, strip_comment

BUTTONS = ("Lp_Validate_Dollar_PG", "Dx_Ref_Pg_Number_Sequence_Menu")
GUARD = "If Sh_PgVal_Already_Open() Then Exit Sub"


def _helper(repo_root, name):
    text = (repo_root / "src/vba/ShNonModalMessage.bas").read_text(encoding="utf-8")
    m = re.search(r"(?:Sub|Function) " + name + r"\(.*?^End (?:Sub|Function)", text, re.S | re.M)
    assert m, f"{name} is missing from ShNonModalMessage.bas"
    return "\n".join(strip_comment(l) for l in m.group(0).splitlines())


@pytest.mark.parametrize("name", BUTTONS)
def test_the_button_asks_before_anything_else(repo_root, name):
    code = [strip_comment(l).strip() for l in procedures(module_text(repo_root))[name]]
    code = [l for l in code if l and not re.match(r"(Public |Private )?Sub ", l)]
    assert code[0] == 'Application.Run MacroName:="Sh_Is_Doc_Open"'
    assert code[1] == GUARD


@pytest.mark.parametrize("name, starts", [
    ("Lp_AutoTag_Page_Numbers", 'Application.Run MacroName:="Lp_Validate_Dollar_pg"'),
    ("Dx_AutoTag_Page_Numbers", "Sh_Validation_Choices_Form.Show")])
def test_autotag_closes_the_old_list_before_validating(repo_root, name, starts):
    code = [strip_comment(l).strip() for l in procedures(module_text(repo_root))[name]]
    code = [l for l in code if l]
    assert code[code.index(starts) - 1] == "Sh_PgVal_Close_Old_List"


def test_going_back_to_the_list_does_not_move_on_to_the_next_tag(repo_root):
    for name in ("Sh_PgVal_Already_Open", "Sh_PgVal_Show_List"):
        code = _helper(repo_root, name)
        assert "ReturnToTempAndAdvance" not in code
        assert "LastParaStart" not in code


def test_the_list_is_active_before_its_menu_is_placed(repo_root):
    code = _helper(repo_root, "Sh_PgVal_Show_List")
    assert code.index("Sh_PgVal_TempDoc.Activate") < code.index("Sh_PgVal_SwapToTempForm")


def test_the_document_in_front_is_read_before_done_changes_it(repo_root):
    for name in ("Sh_PgVal_Already_Open", "Sh_PgVal_Close_Old_List"):
        code = _helper(repo_root, name)
        assert code.index("Set hereDoc = ActiveDocument") < code.index("Sh_PgVal_Done")


def test_the_vba_test_is_wired_in(repo_root):
    runner = (repo_root / "tests/vba/VtRunTests.bas").read_text(encoding="latin-1")
    assert "TestPgValAlreadyOpen_Suite()" in runner
