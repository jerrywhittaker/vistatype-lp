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


def test_detection_is_off_from_the_import_to_the_end(repo_root):
    """Issue #59, second try (12/3/2026): put back straight after the import, Word re-guessed
    short English lines during the equations and while box 401 waited, and 3.0.747's mark did
    not hold - the next edit cleared it (measured). Detection now goes off before the import and
    back on only through Sh_Language_Check_Back, at every way out."""
    code = _code(repo_root)
    ins = code.index("finalDoc.Range.InsertFile fileName:=importPath, ConfirmConversions:=False")
    assert code[ins - 3:ins] == ["lang_Prev = Application.CheckLanguage", "langSaved = True",
                                 "Application.CheckLanguage = False"]
    sets = [l for l in code if l.startswith("Application.CheckLanguage")]
    assert sets == ["Application.CheckLanguage = False"], "only Sh_Language_Check_Back puts it back"
    backs = [i for i, l in enumerate(code) if l.startswith("Sh_Language_Check_Back ")]
    assert len(backs) == 3, "the 402 closed-book exit, the declined Save As, and the very end"
    for b in backs:
        assert code[b + 1] == "langSaved = False"
    assert "If langSaved Then Sh_Language_Check_Back finalDoc, lang_Prev" in code


def test_every_exit_sub_after_the_import_puts_detection_back(repo_root):
    code = _code(repo_root)
    ins = code.index("finalDoc.Range.InsertFile fileName:=importPath, ConfirmConversions:=False")
    handler = code.index("ConvertFailed:")
    for i in range(ins, handler):
        if code[i] == "Exit Sub":
            near = code[max(ins, i - 12):i]
            assert any(l.startswith("Sh_Language_Check_Back ") for l in near), \
                f"an Exit Sub at code line {i} leaves Detect language off"


def test_the_last_thing_is_the_check_back(repo_root):
    """After 313 and the prodnote note: Word guesses while a box waits, too."""
    code = _code(repo_root)
    handler = code.index("ConvertFailed:")
    last_exit = max(i for i in range(handler) if code[i] == "Exit Sub")
    assert code[last_exit - 2:last_exit] == ["Sh_Language_Check_Back doc, lang_Prev", "langSaved = False"]
    s313 = next(i for i, l in enumerate(code) if '"Operation Complete (313)"' in l)
    note = code.index("Sh_Prodnote_Info_Form.Show")
    assert s313 < note < last_exit - 2


def test_the_check_back_marks_the_book_before_the_setting(repo_root):
    body = [l.strip() for l in procedures(module_text(repo_root))["Sh_Language_Check_Back"]
            if l.strip() and not l.strip().startswith("'")]
    assert body[0].startswith("Sub Sh_Language_Check_Back(ByVal doc As Document, ByVal wasOn As Boolean)")
    mark = body.index("doc.Content.LanguageDetected = True")
    back = body.index("Application.CheckLanguage = wasOn")
    assert mark < back
    assert "On Error Resume Next" in body[:mark], "a closed book must not stop the setting going back"
    assert "doc.Saved = wasSaved" in body, "the mark is not the user's edit; the saved state is kept"
