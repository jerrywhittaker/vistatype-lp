"""Braille Full File Cleanup's "Converting typed fractions" must come to an end.

Jerry, 12/16/2026, 3.0.811: over an hour on the Physics DAISY book. After each hit the search range
was stretched back to the end of the book; when the hit is in a table cell, Word's Find then finds
the same fraction again, for ever (measured). The range may only be collapsed.
"""
import re

from test_toc_never_deletes_a_line import module_text, procedures


def test_the_fraction_search_only_collapses_its_range(repo_root):
    body = procedures(module_text(repo_root))["Dx_Compact_One_Fraction"]
    code = [l.strip().lower() for l in body if l.strip() and not l.strip().startswith("'")]
    start = code.index("do while scanrange.find.execute")
    loop = code[start:code.index("loop", start)]
    assert loop[-1] == "scanrange.collapse wdcollapseend"
    assert not [l for l in loop if re.match(r"scanrange\.(end|start|setrange)\b(?!.*\bthen\b)", l)]


def test_no_search_range_is_stretched_to_the_end_of_the_book(repo_root):
    """The same line anywhere else would be the same trap."""
    code = [l.strip() for l in module_text(repo_root).splitlines() if not l.strip().startswith("'")]
    bad = [l for l in code if re.match(r"\w+\.End\s*=\s*\w+\.Content\.End\s*$", l, re.I)]
    assert not bad, bad
