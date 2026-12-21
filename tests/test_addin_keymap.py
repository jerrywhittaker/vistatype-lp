"""The add-in's own keyboard shortcuts -- src/keymap/addin-keymap.xml.

Word honors a key assignment stored in a loaded global add-in in every document, but the
attached template's comes first. Ctrl+Alt+Shift+I -> Sh_Doc_Info was put here on 11/16/2026 so it
would work in every book; in a braille book BANA's template won and the key marked Italian
(issue #67). Jerry dropped the shortcut on 12/21/2026: Document Settings has NO key, in the
add-in or in LargePrintTemplate.dotx. The tests below hold it that way.

inject_keymap.py REPLACES word/customizations.xml in the .dotm. The shell .dotm already had one
(seven MathType keys and a reference to its attached toolbars), so the file must keep carrying
them, or the build would silently drop them.
"""
import pathlib
import re
import zipfile

import pytest

import inject_keymap as mod

ROOT = pathlib.Path(__file__).resolve().parents[1]
KEYMAP = ROOT / "src" / "keymap" / "addin-keymap.xml"
LP_KEYMAP = ROOT / "src" / "keymap" / "lp-template-keymap.xml"
MAKEFILE = ROOT / "Makefile"
BUILT = ROOT / "dist" / "LPandBRL.dotm"
SHELL = ROOT / "LPandBRL.dotm"

# Ctrl (0x200) + Alt (0x400) + Shift (0x100) + I (0x49), as Word writes it.
DOC_INFO_KEY = "0749"
DOC_INFO_MACRO = "LPANDBRL.LPANDBRLMACROS.SH_DOC_INFO"


def bindings(xml):
    """kcmPrimary -> macro name, for the single-key macro bindings."""
    return dict(re.findall(
        r'<wne:keymap wne:kcmPrimary="([0-9A-F]{4})"><wne:macro wne:macroName="([^"]+)"/>',
        xml))


def test_document_settings_has_no_shortcut():
    """Issue #67: neither keymap may bind Sh_Doc_Info, or Ctrl+Alt+Shift+I, to anything."""
    for f in (KEYMAP, LP_KEYMAP):
        xml = f.read_text(encoding="utf-8")
        assert "SH_DOC_INFO" not in xml.upper(), f.name
        assert DOC_INFO_KEY not in bindings(xml), f.name


def test_the_build_puts_it_into_the_addin():
    text = MAKEFILE.read_text(encoding="utf-8")
    build = text.split("\nbuild:", 1)[1].split("\n\n", 1)[0]
    assert "inject_keymap.py dist/$(DOTM) src/keymap/addin-keymap.xml" in build
    # After the ribbon goes in, so nothing later in the recipe rewrites the package.
    assert build.index("inject_customui.py dist/$(DOTM)") < build.index("addin-keymap.xml")


def test_it_keeps_every_binding_the_shell_addin_already_had():
    """The shell .dotm is the base every build starts from; whatever keys it carries would be
    lost the moment the keymap part is replaced, unless this file carries them too."""
    if not SHELL.exists():
        pytest.skip("no shell LPandBRL.dotm in the repo root")
    with zipfile.ZipFile(SHELL) as z:
        if mod.PART not in z.namelist():
            return
        before = z.read(mod.PART).decode("utf-8")
    after = KEYMAP.read_text(encoding="utf-8")
    for key in re.findall(r"<wne:keymap\b[^>]*>.*?</wne:keymap>", before):
        assert key in after, "dropped from the add-in keymap: " + key
    # The toolbar reference points at word/_rels/customizations.xml.rels -> attachedToolbars.bin.
    if "<wne:toolbars>" in before:
        assert before[before.index("<wne:toolbars>"):] == after[after.index("<wne:toolbars>"):]


def test_the_built_addin_has_no_document_settings_key():
    """Only when a build is lying around; a fresh clone has no dist/."""
    if not BUILT.exists():
        pytest.skip("no dist/LPandBRL.dotm - run make build")
    with zipfile.ZipFile(BUILT) as z:
        built = z.read(mod.PART).decode("utf-8")
    if built != KEYMAP.read_text(encoding="utf-8"):
        pytest.skip("dist/LPandBRL.dotm predates this keymap - run make build")
    assert DOC_INFO_MACRO not in built.upper()
