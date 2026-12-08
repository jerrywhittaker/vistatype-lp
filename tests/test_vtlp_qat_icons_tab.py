"""The hidden "VTLP QAT Icons" tab holds only the VistaType LP Quick Access Toolbar buttons.

Jerry, 12/8/2026: the hidden tab that was labeled "LP and BRL QAT Icons" is now labeled "VTLP QAT
Icons", and holds only the eight VistaType LP buttons the installer adds to the toolbar. The 14
Word commands it also carried (Open, Save, Font and so on) were taken off it. The tab's id and the
eight button ids are unchanged, because toolbars in the field name the buttons by id.

Later the same day: Jerry wanted the tab SEEN, so a transcriber can right-click its icons onto the
toolbar themselves, and unticked by default in Customize the Ribbon. The add-in's own copy (the
definition the toolbars point at) is always hidden; the installer puts a copy on the user's ribbon like the other two tabs, which they can hide
or move in Customize the Ribbon.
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


def test_label_and_the_add_ins_copy_is_hidden(repo_root):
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


def test_offered_on_the_users_ribbon_with_all_eight(repo_root):
    import build_ribbon_tabs as mod
    xml = (repo_root / "src" / "ribbon" / "customUI14.xml").read_text(encoding="utf-8")
    body, counts = mod.generate(xml)
    assert ("VTLP QAT Icons", "vt_tab_VTLP_QAT_Icons", 8) in counts
    head, tab = body.split('<mso:tab id="vt_tab_VTLP_QAT_Icons"', 1)[1].split(">", 1)
    assert 'visible="false"' in head, "unticked in Customize the Ribbon until the user ticks it"
    tab = tab.split("</mso:tab>", 1)[0]
    assert re.findall(r'idQ="x1:([^"]+)"', tab) == BUTTONS
    # The other two tabs are still written ticked.
    assert body.count('insertBeforeQ="mso:TabInsert" visible="true">') == 2


def test_the_installer_removes_version_2_2s_tab(repo_root):
    """Jerry, 12/8/2026: on upgrade from 2.2, its "LP and BRL QAT Icons" tab goes. Recognized by
    its label AND its one group, mso_c2.4EA2EBA; only that group is removed. The script cannot be
    run on Linux, so this checks the rule is there and placed before the tabs are written."""
    ps = (repo_root / "installer" / "scripts" / "Merge-Qat.ps1").read_text(encoding="utf-8-sig")
    block = ps.split('if ($Tabs -eq "Install") {', 1)[1].split("Load-Template $TabsTemplate", 1)[0]
    assert '-ne "LP and BRL QAT Icons"' in block
    assert '"mso_c2_4EA2EBA"' in block
    assert "RemoveChild($g)" in block
