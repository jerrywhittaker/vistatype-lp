"""The signed installer: `make installer-signed`, with the Certum card (12/30/2026).

Nothing here signs anything - that needs the card and a person typing its PIN. These pin the parts
that would do damage quietly: a retry that uses up PIN attempts, macros signed too late to be in
the installer, a signed add-in coming back to be built on, and a signed add-in in Word's STARTUP
folder being mistaken for a form edit.
"""
import hashlib
import re
from pathlib import Path

import pytest

import check_startup_unpulled as startup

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
    copied_up = steps.index("scp -q $(addprefix dist/,$(SHIPFILES))")
    signed = steps.index('-Target "$(WIN_DIR)/dist/$(DOTM)"')
    packed = steps.index("$(WIN_ISCC)")
    assert copied_up < signed < packed


def test_the_signed_add_in_never_comes_back():
    """The repo-root .dotm is what later builds start from, and dist/ is what gets promoted there."""
    after = recipe("installer-build").split('-Target "$(WIN_DIR)/dist/$(DOTM)"', 1)[1]
    assert not re.search(r'scp[^\n]*\$\(WIN_HOST\):[^\n]*\$\(DOTM\)', after)


def test_signing_happens_only_when_asked_for():
    for line in recipe("installer-build").splitlines():
        if "SIGN_CARD" in line or "ISCC_SIGN" in line:
            assert "$(if $(SIGNING)," in line, line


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
