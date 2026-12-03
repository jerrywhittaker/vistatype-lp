"""Detect language automatically is off in large print and braille (Jerry, 12/3/2026).

With it on, Word re-guesses the language of an open book in the background and overwrites what
the book's xml:lang or ABBYY FineReader gave it. Both book configurations switch it off, and it
joins the settings ledger so an ordinary document gets the transcriber's own value back.
The store stamp is deliberately NOT bumped (docs/Word-Configuration-Rules.md).
"""
import re

from test_toc_never_deletes_a_line import module_text, procedures

LINE = "If Application.CheckLanguage <> False Then Application.CheckLanguage = False"


def test_both_books_switch_it_off_after_recording_what_is_in_force(repo_root):
    procs = procedures(module_text(repo_root))
    for sub, tag in (("MS_Set_Word_Config_For_Large_Print", "LP"),
                     ("MS_Set_Word_Config_For_Braille", "BRL")):
        code = [l.strip() for l in procs[sub]]
        assert LINE in code, sub
        rec = next(i for i, l in enumerate(code) if l.startswith(f'Sh_ConfiguredAs = "{tag}"'))
        assert rec < code.index(LINE), f"{sub}: switch it off only after Sh_ConfiguredAs records the book"


def test_it_is_in_the_ledger_read_and_put_back(repo_root):
    text = module_text(repo_root)
    procs = procedures(text)
    names = "".join(re.findall(r'nm = (?:nm & )?"([^"]*)"', "\n".join(procs["Sh_Tracked_Settings"])))
    lst = names.split(",")
    assert lst.index("CheckLanguage") == lst.index("CheckGrammarAsYouType") + 1
    assert len(lst) == 43
    live = " ".join(procs["Sh_Setting_Live"])
    put = " ".join(procs["Sh_Setting_Put"])
    assert 'Case "CheckLanguage": Sh_Setting_Live = Application.CheckLanguage' in live
    assert 'Case "CheckLanguage": If Application.CheckLanguage <> wanted Then Application.CheckLanguage = wanted' in put
    assert 'Private Const VT_STORE_STAMP_NOW As String = "13"' in text
