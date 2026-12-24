"""The manual-install zip carries the guide's own steps, and every installer build makes one.

Jerry, 12/8/2026: a release carries a zip beside the Setup.exe, for computers that do not allow a
downloaded .exe to run. tools/lib/build_manual_zip.py builds it from the same dist/ files as the
installer and turns the "Manual installation" section of docs/Installation-Guide.md into its
READ ME FIRST.txt, so the zip's steps and the guide's cannot drift apart.
"""

import importlib.util
import re


def load(repo_root):
    spec = importlib.util.spec_from_file_location(
        "build_manual_zip", repo_root / "tools" / "lib" / "build_manual_zip.py")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def readme(repo_root):
    mod = load(repo_root)
    guide = (repo_root / "docs" / "Installation-Guide.md").read_text(encoding="utf-8")
    return mod.to_plain_text(mod.manual_section(guide), "9.9.9")


def test_readme_has_all_seven_steps_in_order(repo_root):
    text = readme(repo_root)
    found = [int(n) for n in re.findall(r"^Step (\d): ", text, re.M)]
    assert found == [1, 2, 3, 4, 5, 6, 7]


def test_readme_stops_at_the_end_of_the_manual_section(repo_root):
    text = readme(repo_root)
    # The section after it in the guide is troubleshooting; none of it belongs in the zip.
    assert "Need help?" not in text
    assert text.startswith("VistaType LP 9.9.9 - Manual installation")


def test_readme_is_plain_text(repo_root):
    text = readme(repo_root)
    assert "**" not in text and "`" not in text and "*" not in text
    assert not re.search(r"^\|", text, re.M)


def test_zip_never_carries_a_word_officeui(repo_root):
    mod = load(repo_root)
    shipped = mod.ADDIN + mod.FACES + mod.FONT_LICENSES
    assert not any(f.lower().endswith(".officeui") for f in shipped)
    assert {"LPandBRL.dotm", "LargePrintTemplate.dotx"} <= set(shipped)
    assert len(mod.FACES) == 4


def test_every_installer_build_makes_the_zip(repo_root):
    mk = (repo_root / "Makefile").read_text(encoding="utf-8")
    recipe = mk.split("\ninstaller-build:", 1)[1].split("\n\n", 1)[0]
    assert 'build_manual_zip.py "dist/$(MANUAL_ZIP)" $(APPVER)' in recipe


def test_file_table_keeps_its_indent_in_notepad(repo_root):
    """Jerry, 12/21/2026: a long description wrapped back to the left margin in Notepad. Every
    line of the file table is wrapped here instead, indented, and short enough not to rewrap."""
    text = readme(repo_root)
    block = text.split("You need these six files from it:", 1)[1].split("Step 1:", 1)[0]
    lines = [l for l in block.splitlines() if l.strip()]
    assert len(lines) >= 6
    for l in lines:
        assert l.startswith("  "), l
        assert len(l) <= 90, l


def test_file_table_gives_each_file_its_own_line(repo_root):
    """Jerry, 12/23/2026: the four font names ran together and wrapped at the indent of a new
    entry. Each name has a line to itself at two spaces; descriptions sit at six."""
    text = readme(repo_root)
    block = text.split("You need these six files from it:", 1)[1].split("Step 1:", 1)[0]
    lines = [l for l in block.splitlines() if l.strip()]
    names = [l.strip() for l in lines if not l.startswith("      ")]
    mod = load(repo_root)
    assert names == ["LPandBRL.dotm", "LargePrintTemplate.dotx"] + mod.FACES
