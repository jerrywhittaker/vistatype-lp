"""Duplicate work taken out of the LP attach, File Cleanup and Normalize Styles (Jerry, 12/3/2026).

A review found the same work done twice on a first attach. Each removal below was checked by a
before-and-after attach on the build box. These tests keep the second copies from coming back.

- File Cleanup colored the $pg tags red at its start AND as its last pass. Only the last stays.
- The attach ran "Removing empty paragraphs" and the Abbyy pass again inside its new-book block,
  just after File Cleanup had run both on the same book.
- The attach ran Lp_Fix_Normal_Styles on every attach; File Cleanup runs it on a new book, so the
  attach now runs it only on a re-attach (File Cleanup is skipped then).
- Normalize Styles called Lp_Set_Table_Border_Weights twice, set Normal and the seven Para styles
  to the base size twice, and set AutomaticallyUpdate True only to set it False on the next line
  but one.

Lp_Apply_Base_Font_To_Styles in Normalize Styles is NOT a duplicate on every path: an imported
selection (Lp_Import_Exported_Selection_File) reaches Normalize Styles without the attach, and it
is the only place those styles get the font there. It stays.
"""
import re

from test_toc_never_deletes_a_line import module_text, procedures

ATTACH = "Lp_Attach_The_Template"
CLEANUP = "Lp_Fix_Common_File_Errors"
NORMALIZE = "Lp_Normalize_Styles"


def _procs(repo_root):
    return procedures(module_text(repo_root))


def _calls(lines, name):
    """Lines that call `name`, directly or through Application.Run."""
    pat = re.compile(r'(^\s*(Call\s+)?(If .+ Then\s+)?' + re.escape(name) + r'\b)|("(\w+\.)?' + re.escape(name) + r'")')
    return [c for c in lines if pat.search(c)]


def test_file_cleanup_colors_the_tags_once_and_last(repo_root):
    lines = _procs(repo_root)[CLEANUP]
    calls = [i for i, c in enumerate(lines) if _calls([c], "Sh_Color_Dollar_PG_Red")]
    assert len(calls) == 1, f"{CLEANUP} colors the $pg tags {len(calls)} times; once, as its last pass"
    steps = [i for i, c in enumerate(lines) if re.match(r"\s*Lp_Ffc_Step stepNo,", c)]
    assert calls[0] > steps[-2], "the one red pass must be the last pass"


def test_attach_does_not_repeat_file_cleanups_passes(repo_root):
    lines = _procs(repo_root)[ATTACH]
    for name in ("Lp_Fix_Abbyy_Text_and_Headers", "Sh_Replace_Multiple_Para_Marks_No_Warning"):
        assert not _calls(lines, name), f"{ATTACH} runs {name} again; File Cleanup already did"


def test_attach_runs_fix_normal_styles_only_on_a_reattach(repo_root):
    lines = _procs(repo_root)[ATTACH]
    calls = _calls(lines, "Lp_Fix_Normal_Styles")
    assert len(calls) == 1, f"{ATTACH} should call Lp_Fix_Normal_Styles once, got {len(calls)}"
    assert re.match(r"\s*If Lp_Doc_Was_Already_LP Then Lp_Fix_Normal_Styles\s*$", calls[0]), \
        "a new book has just had Lp_Fix_Normal_Styles from File Cleanup; only a re-attach needs it"
    assert _calls(_procs(repo_root)[CLEANUP], "Lp_Fix_Normal_Styles"), \
        "File Cleanup must still run Lp_Fix_Normal_Styles, or a new book never gets it"


def test_normalize_sets_table_borders_once(repo_root):
    lines = _procs(repo_root)[NORMALIZE]
    assert len(_calls(lines, "Lp_Set_Table_Border_Weights")) == 1


def test_normalize_sizes_normal_and_para_styles_once(repo_root):
    body = "\n".join(_procs(repo_root)[NORMALIZE])
    assert "Ensuring base font size for Normal and color paragraph styles" not in body
    assert body.count("sty.Font.Size = base\n") + body.count("sty.Font.Size = base\r") == 1, \
        "the one-size pass over the style list should be the only one"


def test_normalize_has_no_true_then_false_autoupdate(repo_root):
    body = "\n".join(_procs(repo_root)[NORMALIZE])
    assert "sty.AutomaticallyUpdate = True" not in body


def test_normalize_still_sets_the_font_for_imported_selections(repo_root):
    assert _calls(_procs(repo_root)[NORMALIZE], "Lp_Apply_Base_Font_To_Styles"), \
        "Normalize Styles is the only place an imported selection's styles get the font"
