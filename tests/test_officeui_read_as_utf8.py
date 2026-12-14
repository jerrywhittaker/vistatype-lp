"""Issue #65: installing must not garble accented letters in the user's own ribbon names.

Windows PowerShell 5.1's Get-Content reads a UTF-8 file with no byte order mark in the local code
page, and Word.officeUI is one. PowerShell cannot run here; tests/installer/Test-MergeQat-Tabs.ps1
case 5 runs the real scripts on the build box. This checks nobody goes back to Get-Content.
"""
import pytest


@pytest.mark.parametrize("name", ["Merge-Qat.ps1", "Remove-Qat.ps1", "Install-VistaTypeLP.ps1"])
def test_officeui_is_never_read_with_get_content(repo_root, name):
    text = (repo_root / "installer" / "scripts" / name).read_text(encoding="utf-8-sig")
    code = [l for l in text.splitlines() if not l.lstrip().startswith("#")]
    assert not [l for l in code if "Get-Content" in l and "-Raw" in l]


@pytest.mark.parametrize("name", ["Merge-Qat.ps1", "Remove-Qat.ps1"])
def test_both_the_live_file_and_the_saved_copy_use_the_xml_reader(repo_root, name):
    text = (repo_root / "installer" / "scripts" / name).read_text(encoding="utf-8-sig")
    assert "$doc = Read-Xml $Target" in text
    assert "$bakDoc = Read-Xml $bak" in text
