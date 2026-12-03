"""The book's own languages come through the DAISY/NIMAS conversion (Jerry, 12/3/2026).

Measured on VistaBuild, 12/3/2026, with Word's HTML importer (InsertFile): xml:lang= is
ignored and lang= is read; with Detect language automatically ON the importer drops lang= and
guesses (Spanish came in English, "6,000 lb = _______ T" in French); with it OFF every lang=
is kept, and switching it back on afterwards changed nothing imported. So the converter copies
each xml:lang to a lang, puts the book's language on <body>, and switches detection off for the
InsertFile line only. Word cannot run here; these are checks on the source, plus the regexes
run through Python's re, which reads these patterns the same way VBScript does.
"""
import re

from test_toc_never_deletes_a_line import module_text, procedures

CONVERTER = "Sh_Convert_XML_File_To_Word_Document"


def _code(repo_root):
    return [l.strip() for l in procedures(module_text(repo_root))[CONVERTER]
            if l.strip() and not l.strip().startswith("'")]


def _pattern(repo_root, proc):
    body = procedures(module_text(repo_root))[proc]
    line = next(l for l in body if l.strip().startswith("re.Pattern = "))
    return line.strip()[len('re.Pattern = "'):-1].replace('""', '"')


def test_xml_lang_is_copied_to_lang(repo_root):
    pat = _pattern(repo_root, "Sh_Copy_XmlLang_To_Lang")
    out = re.sub(pat, r"\1\2 lang=\2", '<dt xml:lang="es"><span>[base]</span></dt> <p xml:lang=\'fr\'>x</p>')
    assert out == '<dt xml:lang="es" lang="es"><span>[base]</span></dt> <p xml:lang=\'fr\' lang=\'fr\'>x</p>'


def test_the_book_language_comes_from_dtbook(repo_root):
    pat = _pattern(repo_root, "Sh_Book_Language")
    src = '<dtbook version="2005-3" xml:lang="en-US" xmlns="http://www.daisy.org/z3986/2005/dtbook/"><dt xml:lang="es">'
    assert re.search(pat, src, re.I).group(1) == "en-US"
    assert re.search(pat, "<book><dt xml:lang=\"es\">", re.I) is None


def test_the_converter_uses_both_before_the_htm_and_the_body(repo_root):
    code = _code(repo_root)
    copy = code.index("fileContent = Sh_Copy_XmlLang_To_Lang(fileContent)")
    lang = code.index("bookLang = Sh_Book_Language(fileContent)")
    htm = code.index("outStream.SaveToFile htmCopy, 2")
    assert code.index("fileContent = Sh_Tag_Prodnotes_As_Prodnote_Style(fileContent)") < copy < lang < htm
    body = next(i for i, l in enumerate(code) if '"</head><body" & IIf(bookLang <> ""' in l)
    assert htm < body


def test_detection_is_off_for_the_import_line_only(repo_root):
    code = _code(repo_root)
    ins = code.index("finalDoc.Range.InsertFile fileName:=importPath, ConfirmConversions:=False")
    assert code[ins - 3:ins] == ["lang_Prev = Application.CheckLanguage", "langSaved = True",
                                 "Application.CheckLanguage = False"]
    assert code[ins + 1:ins + 4] == ["finalDoc.Content.LanguageDetected = True",
                                     "Application.CheckLanguage = lang_Prev", "langSaved = False"]
    sets = [l for l in code if l.startswith("Application.CheckLanguage")]
    assert len(sets) == 2, "detection is touched only around the import"
    assert "If langSaved Then Application.CheckLanguage = lang_Prev" in code


def test_the_book_is_marked_checked_before_detection_goes_back_on(repo_root):
    """Issue #59, 12/3/2026: with Detect language put back on and the book unmarked, Word
    re-guessed short English lines as Italian, French and German the moment the picture loop
    touched the book (measured on VistaBuild). Marking the book as already checked first stopped
    it. The mark must come after the import and before detection goes back on."""
    code = _code(repo_root)
    ins = code.index("finalDoc.Range.InsertFile fileName:=importPath, ConfirmConversions:=False")
    mark = code.index("finalDoc.Content.LanguageDetected = True")
    back = code.index("Application.CheckLanguage = lang_Prev")
    assert ins < mark < back
