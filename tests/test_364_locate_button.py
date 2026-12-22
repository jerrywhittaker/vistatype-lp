"""Validate $pg Tags (364): the Locate button's words fit and say "document", not "Document".

Jerry, 12/22/2026: the last "t" was cut off and the capital D was not wanted. The button went
from 222 to 240 points and the form was widened to match. The directions box quotes the button,
so its words must agree. The button's own width is binary; the form's width is what is checked.
"""
import re

FORMS = "src/forms/"
WORDS = "Locate the selected $pg code in the document"


def test_locate_button_words(repo_root):
    frx = (repo_root / FORMS / "Sh_Valid_Ref_Pg_No_2_Form.frx").read_bytes().decode("latin-1")
    directions = (repo_root / FORMS / "Sh_Valid_Ref_Pg_No_1_Form.frm").read_bytes().decode("latin-1")
    assert frx.count(WORDS) == 2  # caption and hover text
    assert directions.count("'" + WORDS + "'") == 2
    assert "code in the Document" not in frx + directions


def test_form_wide_enough_for_wider_button(repo_root):
    frm = (repo_root / FORMS / "Sh_Valid_Ref_Pg_No_2_Form.frm").read_bytes().decode("latin-1")
    width = float(re.search(r"ClientWidth\s*=\s*([\d.]+)", frm).group(1))
    assert width >= 504 * 20  # twips
