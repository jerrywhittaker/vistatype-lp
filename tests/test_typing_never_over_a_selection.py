"""Nothing is typed or pasted over selected text and left to Word to replace.

12/31/2026, Jerry. Word's "Typing replaces selected text" (Options.ReplaceSelection) governs macros
too: with it off, Selection.TypeText, TypeParagraph and Paste put the new text in front and leave
the selected text, and TypeBackspace only drops the selection. Every button on
Dashes/Primes/Fractions did that.

So before each of those calls the procedure must have left a bare cursor: a delete, a collapse, a
move without Extend, or typing something else. A source check, and a textual one: it does not
follow branches. The dialog box cannot be run in hidden Word.
"""
import re

from test_formatted_text_never_over_text import source_modules
from test_toc_never_deletes_a_line import procedures

TYPES = re.compile(r"\bSelection\.(TypeText|TypeParagraph|TypeBackspace|Paste\w*)\b", re.I)
RANGE_PASTE = re.compile(r"(?<!\bSelection)\.Paste(Special|AndFormat)?\b(?!\w)", re.I)
BARE = re.compile(
    r"\bSh_Clear_Selection_To_Type\b"
    r"|\bSelection\.(Delete|Cut|Collapse|TypeText|TypeParagraph|TypeBackspace|Paste\w*)\b"
    r"|\bSelection\.(HomeKey|EndKey|Move\w*)\b(?!.*\bExtend\b)", re.I)
SAME_POINT = re.compile(r"\bSelection\.SetRange\s+(\w+)\s*,\s*\1\s*$", re.I)   # a bare cursor
SELECTS = re.compile(
    r"\bSelection\.(HomeKey|EndKey|Move\w*)\b.*\bExtend\b"
    r"|\bSelection\.(InsertAfter|InsertBefore|WholeStory|Expand|Extend|SetRange)\b"
    r"|\.Select\b", re.I)

# A range pasted into that cannot hold text: (module, procedure).
PASTE_EXEMPT = {("LPandBrlMacros", "Lp_Locate_Picture")}   # a document it has just made


def typed_over(modules):
    found = []
    for module, text in sorted(modules.items()):
        for proc, lines in procedures(text).items():
            bare = False            # the user may arrive with text selected
            for code in lines:
                if TYPES.search(code) and not bare:
                    found.append((module, proc, code.strip()))
                if RANGE_PASTE.search(code) and (module, proc) not in PASTE_EXEMPT:
                    found.append((module, proc, code.strip()))
                if BARE.search(code) or SAME_POINT.search(code):
                    bare = True
                elif SELECTS.search(code):
                    bare = False
    return found


FIXTURE = '''Sub Good()
    Sh_Clear_Selection_To_Type
    Selection.TypeText Text:="2014"
    Selection.ToggleCharacterCode
    Selection.TypeText Text:=" "
    Selection.EndKey Unit:=wdLine, Extend:=wdExtend
    Selection.HomeKey Unit:=wdLine
    Selection.Paste
    Selection.SetRange p, p
    Selection.TypeText Text:=" "
End Sub
Sub Bad_Start()
    Selection.TypeText Text:="2014"
End Sub
Sub Bad_Extend()
    Selection.HomeKey Unit:=wdLine
    Selection.EndKey Unit:=wdLine, Extend:=wdExtend
    Selection.Paste
End Sub
Sub Bad_SetRange()
    Selection.SetRange p, q
    Selection.TypeText Text:=" "
End Sub
Sub Bad_Range()
    target.Paste
End Sub
'''


def test_the_checker_itself():
    assert [p for _, p, _ in typed_over({"Fixture": FIXTURE})] == [
        "Bad_Start", "Bad_Extend", "Bad_SetRange", "Bad_Range"]


def test_nothing_types_over_a_selection(repo_root):
    found = typed_over(source_modules(repo_root))
    assert found == [], (
        "typed or pasted where text may be selected - call Sh_Clear_Selection_To_Type first:\n"
        + "\n".join(f"  {m}.{p}: {line}" for m, p, line in found))


def test_enter_fraction_shows_the_marks_before_it_types(repo_root):
    """The codes are hidden text, and go in out of order while hidden text is not on screen."""
    form = source_modules(repo_root)["Dx_Type_Dashes_Form"]
    lines = procedures(form)["EnterFractionButton_Click"]
    marks = next(i for i, c in enumerate(lines) if "ShowAll = True" in c)
    clear = next(i for i, c in enumerate(lines) if "Sh_Clear_Selection_To_Type" in c)
    bad = next(i for i, c in enumerate(lines) if "Exit Sub" in c)
    typed = next(i for i, c in enumerate(lines) if "TypeText" in c)
    assert bad < marks < typed and bad < clear < typed
