"""Word equations, superscripts and subscripts are enlarged in LARGE PRINT ONLY (Jerry, 11/12/2026).

Lp_Size_Equations sets every equation's letters at the book's size, its scripts at base x 29/22
(Jerry, 12/5/2026), display equations left justified, and an in-line equation's fractions written
across. It must be called from large print alone - the LP attach and Lp_Normalize_Styles (which an
imported selection runs too) - never from braille, the DAISY/NIMAS converter or an ordinary
document, and after every pass that lays one size over the whole book, or that pass undoes it.
The attach tells Normalize Styles not to (False) and keeps its own later step, so a big book is not
done twice. Tested for real in Word by tests/vba/TestEquationSize.bas.
"""
import re

from test_toc_never_deletes_a_line import module_text, procedures, strip_comment


def test_called_only_from_the_lp_attach(repo_root):
    procs = procedures(module_text(repo_root))
    callers = [name for name, lines in procs.items() if name != "Lp_Size_Equations"
               and any(re.search(r"\bLp_Size_Equations\b", strip_comment(l)) for l in lines)]
    assert sorted(callers) == ["Lp_Attach_The_Template", "Lp_Normalize_Styles"], callers


def test_the_attach_tells_normalize_not_to(repo_root):
    code = [strip_comment(l) for l in procedures(module_text(repo_root))["Lp_Attach_The_Template"]]
    calls = [l.strip() for l in code if re.search(r"\bLp_Normalize_Styles\b", l)]
    assert calls == ["Lp_Normalize_Styles False"], calls


def test_normalize_sizes_last_and_only_when_asked(repo_root):
    lines = procedures(module_text(repo_root))["Lp_Normalize_Styles"]
    assert re.search(r"Sub Lp_Normalize_Styles\(Optional ByVal sizeEquations As Boolean = True\)", lines[0]), lines[0]
    code = [strip_comment(l) for l in lines]
    size = [i for i, l in enumerate(code) if re.search(r"\bLp_Size_Equations\b", l)]
    guard = [i for i, l in enumerate(code) if re.match(r"\s*If sizeEquations Then\s*$", l)]
    assert len(size) == 1 and len(guard) == 1 and guard[0] < size[0], (size, guard)
    sizes = [i for i, l in enumerate(code) if re.search(r"\.Font\.Size\s*=|\.LineSpacing\s*=", l)]
    assert max(sizes) < size[0], "a size set after the equations would undo them"


def test_runs_after_every_whole_book_size(repo_root):
    code = [strip_comment(l) for l in procedures(module_text(repo_root))["Lp_Attach_The_Template"]]

    def at(pattern):
        hits = [i for i, l in enumerate(code) if re.search(pattern, l)]
        assert hits, pattern
        return hits

    size = at(r"\bLp_Size_Equations\b")[0]
    for before in (r"\bSh_Set_Whole_Document_Font\b", r"\bLp_Normalize_Styles\b",
                   r"\bLp_Restore_Style_Sizes\b"):
        assert max(at(before)) < size, f"{before} runs after Lp_Size_Equations and would undo it"
