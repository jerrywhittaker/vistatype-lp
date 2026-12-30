"""The signed installer: `make installer-signed`, with the Certum card (12/30/2026).

Nothing here signs anything - that needs the card and a person typing its PIN. These pin the parts
that would do damage quietly: a retry that uses up PIN attempts, macros signed too late to be in
the installer, a signed add-in coming back to be built on, and a signed add-in in Word's STARTUP
folder being mistaken for a form edit.
"""
import hashlib
import io
import re
import zipfile
from pathlib import Path

import pytest

import build_manual_zip
import build_script_zip
import check_startup_unpulled as startup
import signed_files

ROOT = Path(__file__).resolve().parent.parent
MAKEFILE = (ROOT / "Makefile").read_text()
SCRIPT = (ROOT / "tools/windows/Sign-WithCard.ps1").read_text()


def recipe(target):
    m = re.search(r"^%s:.*\n((?:\t.*\n|\n)+)" % re.escape(target), MAKEFILE, re.M)
    assert m, "no %s target in the Makefile" % target
    return m.group(1)


@pytest.mark.parametrize("iss", ["vistatype.iss", "vistatype-font-only.iss"])
def test_inno_never_retries_a_signature(iss):
    """Inno retries twice by default, and each retry of a wrong PIN is another attempt used up."""
    text = (ROOT / "installer" / iss).read_text()
    assert re.search(r"^SignToolRetryCount=0\s*$", text, re.M)


def test_the_macros_are_signed_before_the_installer_is_packed():
    steps = recipe("installer-build")
    signed_at = "$(call sign-with-card,$(WIN_DIR)/dist/$(DOTM))"
    copied_up = steps.index("scp -q $(addprefix dist/,$(SHIPFILES))")
    signed = steps.index(signed_at)
    packed = steps.index("$(WIN_ISCC)")
    assert copied_up < signed < packed


def test_the_signed_add_in_comes_back_only_for_the_zips():
    """The repo-root .dotm is what later builds start from, and dist/ is what gets promoted there."""
    after = recipe("installer-build").split("$(call sign-with-card,$(WIN_DIR)/dist/$(DOTM))", 1)[1]
    back = [line for line in after.splitlines()
            if "scp" in line and "$(WIN_HOST):" in line and "$(DOTM)" in line]
    assert len(back) == 1
    assert back[0].rstrip().endswith("build/signed/)")


def test_signing_happens_only_when_asked_for():
    for line in recipe("installer-build").splitlines():
        if re.search(r"sign-with-card|ISCC_SIGN|build/signed|--signed|signed_files", line) \
                and not line.startswith("\t@#"):
            assert "$(if $(SIGNING)," in line, line


def test_every_script_that_ships_is_signed():
    listed = re.search(r"^SIGN_SCRIPTS := (.*)$", MAKEFILE, re.M).group(1).split()
    shipped = [Path(s).name for s in build_script_zip.SOURCES if s.endswith(".ps1")]
    assert sorted(listed) == sorted(shipped)


def test_an_everyday_build_is_checked_for_a_signature():
    """Before the ribbon goes in, and so before anything can copy the file onward."""
    steps = recipe("build")
    assert steps.index("check_dotm_unsigned.py dist/$(DOTM)") < steps.index("inject_customui.py")


def test_the_card_is_checked_before_a_version_number_is_used():
    first_line = re.search(r"^installer-signed:(.*)$", MAKEFILE, re.M).group(1)
    assert "check-sign-config" in first_line


def test_the_exit_code_is_not_swallowed_by_the_redirection():
    """`echo 0> file` reads the 0 as part of the redirection and writes an empty file."""
    assert not re.search(r'echo %errorlevel%\s*>', SCRIPT)


def test_no_pin_is_ever_passed():
    assert not re.search(r"\$pin\b|-pin\b|/p ", SCRIPT, re.I)


@pytest.fixture
def box(monkeypatch, tmp_path):
    """A last build, and whatever hash the test says is in Word's STARTUP folder."""
    built = tmp_path / "LPandBRL.dotm"
    built.write_bytes(b"the unsigned build")
    monkeypatch.setattr(startup, "BUILT", built)
    monkeypatch.setattr(startup, "STAMP", tmp_path / ".startup-hash")
    monkeypatch.setattr(startup, "SIGNED", tmp_path / ".signed-hash")
    monkeypatch.setattr(startup, "read_host", lambda: "box")
    monkeypatch.setattr(startup.sys, "argv", ["check"])
    monkeypatch.delenv("ALLOW_STARTUP_OVERWRITE", raising=False)

    def installed(content):
        digest = hashlib.sha256(content).hexdigest().upper()
        monkeypatch.setattr(startup, "on_the_box",
                            lambda host: {"WORD": "0", "HASH": digest, "SIZE": "1", "WHEN": "now"})
        return digest
    return installed


def test_an_installed_signed_add_in_is_not_a_form_edit(box):
    startup.SIGNED.write_text(box(b"the signed build") + "\n")
    assert startup.main() == 0


def test_a_form_edit_on_top_of_a_signed_add_in_still_stops_the_build(box):
    startup.SIGNED.write_text(box(b"the signed build") + "\n")
    box(b"the signed build, with a form edited")
    with pytest.raises(SystemExit) as stop:
        startup.main()
    assert stop.value.code == 1


# --- the zip files: anything released to the public is signed (Jerry, 12/30/2026) ---

def dotm(*parts):
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as z:
        z.writestr("word/vbaProject.bin", b"code")
        for p in parts:
            z.writestr(p, b"..Open Source Developer Jerry Whittaker..")
    return out.getvalue()


SIGNED_PS1 = b"code\r\n# SIG # Begin signature block\r\n# MII\r\n# SIG # End signature block\r\n"


def test_a_dotm_needs_all_three_signatures():
    assert signed_files.dotm_signed(dotm(*signed_files.WORD_PARTS))
    assert not signed_files.dotm_signed(dotm(*signed_files.WORD_PARTS[:2]))
    assert not signed_files.dotm_signed(dotm())


def test_an_exe_without_a_certificate_table_is_unsigned():
    exe = bytearray(512)
    exe[:2], exe[0x3C:0x40], exe[0x80:0x84] = b"MZ", (0x80).to_bytes(4, "little"), b"PE\0\0"
    exe[0x98:0x9A] = (0x10B).to_bytes(2, "little")
    assert not signed_files.exe_signed(bytes(exe))
    exe[0x98 + 128:0x98 + 136] = (400).to_bytes(4, "little") + (64).to_bytes(4, "little")
    exe[410:410 + len(signed_files.SIGNER)] = signed_files.SIGNER
    assert signed_files.exe_signed(bytes(exe))


@pytest.fixture
def tree(monkeypatch, tmp_path):
    """A stand-in repo: unsigned files where the build keeps them, signed copies in build/signed."""
    monkeypatch.chdir(tmp_path)
    for src, _ in build_script_zip.layout("1.0"):
        Path(src).parent.mkdir(parents=True, exist_ok=True)
        Path(src).write_bytes(dotm() if src.endswith(".dotm") else b"x")
    Path("docs").mkdir()
    Path("docs/Installation-Guide.md").write_text("## Manual installation\n\nCopy the files.\n")
    Path("build/signed").mkdir(parents=True)
    Path("build/signed/LPandBRL.dotm").write_bytes(dotm(*signed_files.WORD_PARTS))
    for s in build_script_zip.SOURCES:
        if s.endswith(".ps1"):
            (Path("build/signed") / Path(s).name).write_bytes(SIGNED_PS1)
    return tmp_path


BUILDERS = [build_manual_zip, build_script_zip]


def make_zip(monkeypatch, builder, *extra):
    monkeypatch.setattr(builder.sys, "argv", ["build", "dist/out.zip", "1.0", *extra])
    assert builder.main() == 0
    return signed_files.unsigned_in("dist/out.zip")


@pytest.mark.parametrize("builder", BUILDERS)
def test_a_signed_zip_holds_nothing_unsigned(tree, monkeypatch, builder):
    assert make_zip(monkeypatch, builder, "--signed") == []


@pytest.mark.parametrize("builder", BUILDERS)
def test_the_release_check_sees_an_unsigned_zip(tree, monkeypatch, builder):
    assert any(n.endswith("LPandBRL.dotm") for n in make_zip(monkeypatch, builder))


@pytest.mark.parametrize("builder", BUILDERS)
def test_a_signed_zip_refuses_an_unsigned_add_in(tree, monkeypatch, builder):
    Path("build/signed/LPandBRL.dotm").write_bytes(dotm())
    with pytest.raises(SystemExit):
        make_zip(monkeypatch, builder, "--signed")
