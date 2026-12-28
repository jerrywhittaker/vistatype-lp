"""A review box chosen from another document opens on THAT document (issue #69, 12/28/2026).

Review Prodnotes (418, 426), Review Equations (432) and Review Alt-Text (440) stay open. Chosen
again from a second document, the old run is ended first - and ending it brings the box's own
document forward. Reading ActiveDocument only after that opened the box on the old document, with
no error: a prodnote could be deleted in the wrong book. The document in front must be noted
before the box is closed, and brought back after. A box cannot be shown headlessly, so the order
of the lines is what is held here.

Locate This Picture (404) had the same fault (issue #70): it looked in the old document, and the
selection to look in was read there too, so one made in the second document was ignored.
"""
import pytest

from test_toc_never_deletes_a_line import module_text, procedures, strip_comment


@pytest.mark.parametrize("opener, finish, collect", [
    ("Dx_Rvp_Open", "Dx_Rvp_Finish", "Dx_Rvp_Collect(book)"),
    ("Sh_Eqr_Open", "Sh_Eqr_Finish", "Sh_Eqr_Collect(book, kind)"),
    ("Lp_Review_Alt_Text", "Lp_Alt_Finish", "Lp_Alt_Collect(book)"),
    ("Lp_Locate_Picture", "Lp_Locp_Finish", "Set r = Selection.Range"),
])
def test_the_document_in_front_is_noted_before_the_old_box_closes(repo_root, opener, finish, collect):
    body = [strip_comment(c).strip() for c in procedures(module_text(repo_root))[opener]]
    body = [c for c in body if c]
    assert body.count(finish) == 1
    at = body.index(finish)
    assert body[at - 1] == "Set book = ActiveDocument", "read before the box closes"
    assert body[at + 1] == "Sh_Focus_Document book", "and brought back after"
    assert at < next(i for i, c in enumerate(body) if collect in c), "then its contents are looked for"
