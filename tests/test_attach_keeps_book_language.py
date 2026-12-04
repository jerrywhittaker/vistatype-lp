"""The book's language survives the LP attach (issue #61, Jerry, 12/3/2026).

Measured on VistaBuild: a German FineReader book turned English on the .AttachedTemplate line
of Lp_Attach_The_Template and on no other - the template's Normal is English (1031 -> 1033).
Text the book marks German itself came through; but in a German book, setting German on text
writes no mark, because Word stores only a language that differs from the style's. So each
style's language is noted just before the attach and put back just after.
"""
import re

from test_toc_never_deletes_a_line import module_text, procedures

ATTACH = "Lp_Attach_The_Template"


def _code(repo_root, name):
    return [l.strip() for l in procedures(module_text(repo_root))[name]
            if l.strip() and not l.strip().startswith("'")]


def test_languages_are_noted_before_and_put_back_after_the_attach(repo_root):
    code = _code(repo_root, ATTACH)
    attach = code.index(".AttachedTemplate = TemplatePathandName")
    assert code[attach - 2:attach] == ["Set styleLangs = Lp_Note_Style_Languages(ActiveDocument)",
                                       ".UpdateStylesOnOpen = True"]
    assert code[attach + 1:attach + 3] == [".UpdateStylesOnOpen = False",
                                           "Lp_Put_Style_Languages_Back ActiveDocument, styleLangs"]


def test_noting_reads_only(repo_root):
    body = "\n".join(_code(repo_root, "Lp_Note_Style_Languages"))
    assert "lid = sty.LanguageID" in body
    assert not re.search(r"\.LanguageID\s*=", body.replace("lid = sty.LanguageID", "")), \
        "noting must not change a language"
    assert "wdUndefined" in body, "table and list styles have no single language"


def test_only_changed_languages_are_put_back(repo_root):
    body = "\n".join(_code(repo_root, "Lp_Put_Style_Languages_Back"))
    assert "lid <> before(nm) Then targetDoc.Styles(CStr(nm)).LanguageID = before(nm)" in body
    assert "On Error Resume Next" in body, "a style taken away by the attach must not stop the rest"
