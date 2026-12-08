"""The hidden "VTLP QAT Icons" tab holds only the VistaType LP Quick Access Toolbar buttons.

Jerry, 12/8/2026: the hidden tab that was labeled "LP and BRL QAT Icons" is now labeled "VTLP QAT
Icons", and holds only the eight VistaType LP buttons the installer adds to the toolbar. The 14
Word commands it also carried (Open, Save, Font and so on) were taken off it. The tab's id and the
eight button ids are unchanged, because toolbars in the field name the buttons by id.
"""

import re

TAB_ID = "tab_LP_and_BRL_QAT_Icons"
BUTTONS = [
    "btn_Sh_Doc_Info",
    "btn_Lp_Toggle_Space_After_Current_Para",
    "btn_Lp_Keep_With_Next_Para",
    "btn_Sh_Move_Paragraph_To_Next_Page",
    "btn_Sh_Keep_Lines_Of_Para_Together",
    "btn_Sh_Apply_Title_Case_Capitalization",
    "btn_Sh_Show_Recommended_Styles_Pane",
    "btn_MS_Reset_Word_Configuration",
]


def tab(repo_root):
    xml = (repo_root / "src" / "ribbon" / "customUI14.xml").read_text(encoding="utf-8")
    m = re.search(rf'<tab id="{TAB_ID}"[^>]*>.*?</tab>', xml, re.S)
    assert m, "hidden QAT tab missing"
    return m.group(0)


def test_label_and_hidden(repo_root):
    opening = tab(repo_root).split(">", 1)[0]
    assert 'label="VTLP QAT Icons"' in opening
    assert 'visible="false"' in opening


def test_only_the_eight_vistatype_buttons(repo_root):
    t = tab(repo_root)
    assert "<control " not in t
    assert re.findall(r'<button id="([^"]+)"', t) == BUTTONS


def test_icons_only_toolbar_still_has_the_eight(repo_root):
    qat = (repo_root / "installer" / "qat-icons-only.officeUI").read_text(encoding="utf-8-sig")
    for bid in BUTTONS:
        assert f"x1:{bid}" in qat, bid
