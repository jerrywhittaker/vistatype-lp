"""The VistaTypeLP Sans button on form 338 says what the font is better for.

Jerry, 12/6/2026: on Attach LP Template & Select Output Media (338,
Lp_Attach_An_Lp_Template_Form) the FontSans option button read "VistaTypeLP Sans (specially
designed for low vision reading)". It now reads "VistaTypeLP Sans (better for math and foreign
language)", and so does its hover text (ControlTipText), which adds " radio button".

Both are stored only in the binary .frx, not in the .frm's code. Word writes a caption there as
single-byte text or as UTF-16LE, so the bytes are searched in both encodings.
"""

FORM = "Lp_Attach_An_Lp_Template_Form"
NEW = "VistaTypeLP Sans (better for math and foreign language)"
OLD = "specially designed for low vision reading"
ENCODINGS = ("ascii", "utf-16-le")


def frx(repo_root):
    return (repo_root / "src" / "forms" / f"{FORM}.frx").read_bytes()


def count(data, text):
    return sum(data.count(text.encode(enc)) for enc in ENCODINGS)


def test_font_sans_caption_and_tip_have_the_new_wording(repo_root):
    data = frx(repo_root)
    # Once as the caption, once inside the hover text.
    assert count(data, NEW) == 2
    assert count(data, NEW + " radio button") == 1


def test_the_old_wording_is_gone(repo_root):
    assert count(frx(repo_root), OLD) == 0
