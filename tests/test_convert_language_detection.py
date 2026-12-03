"""Detect language automatically is off during the DAISY/NIMAS conversion (Jerry, 12/2/2026).

Word marked short, mostly-equation lines of Big Ideas Grade 5 Vol 2 German and French - a
different number on each run - when the book's .xml says en-US with 45 Spanish passages and
nothing else. Application.CheckLanguage is Word-wide, so the conversion captures it, switches
it off, and puts it back everywhere live spelling, grammar and pagination are put back -
including the error handler. Word cannot run here; these are checks on the source.
"""
from test_toc_never_deletes_a_line import module_text, procedures

CONVERTER = "Sh_Convert_XML_File_To_Word_Document"


def _lines(repo_root):
    return [l.strip() for l in procedures(module_text(repo_root))[CONVERTER]
            if l.strip() and not l.strip().startswith("'")]


def test_detection_is_captured_then_switched_off(repo_root):
    code = _lines(repo_root)
    cap = code.index("lang_Prev = Application.CheckLanguage")
    off = code.index("Application.CheckLanguage = False")
    assert cap < off
    # captured with the others, before optsSaved says they may be written back
    assert code.index("gram_Prev = Application.Options.CheckGrammarAsYouType") < cap
    assert cap < next(i for i, l in enumerate(code) if l.startswith("optsSaved = True"))


def test_detection_is_put_back_wherever_grammar_is(repo_root):
    code = _lines(repo_root)
    grams = [i for i, l in enumerate(code) if l == "Application.Options.CheckGrammarAsYouType = gram_Prev"]
    langs = [i for i, l in enumerate(code) if l == "Application.CheckLanguage = lang_Prev"]
    assert len(grams) >= 4 and len(langs) == len(grams)
    for g in grams:
        assert code[g + 1] == "Application.CheckLanguage = lang_Prev"
