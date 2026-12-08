"""The installer's third toolbar option names VistaType LP instead of saying "its icons".

Jerry, 12/8/2026: the Restore option on the installer's toolbar page read "...then add its
icons". It now reads "...then add the VistaType LP icons", so it says whose icons they are.
"""

NEW = ("Put back the toolbar I had before VistaType LP and Braille Macros was installed, "
       "then add the VistaType LP icons")


def iss(repo_root):
    return (repo_root / "installer" / "vistatype.iss").read_text(encoding="utf-8-sig")


def test_restore_option_names_vistatype_lp(repo_root):
    text = iss(repo_root)
    restore = [line for line in text.splitlines() if line.startswith('Name: "qat\\restore"')]
    assert len(restore) == 1
    assert f'Description: "{NEW}"' in restore[0]


def test_old_wording_is_gone(repo_root):
    assert "then add its icons" not in iss(repo_root)
