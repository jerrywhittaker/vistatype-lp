"""Issue #51: a VistaType LP button the user put on the toolbar by hand survives a reinstall.

Merge-Qat.ps1's Remove-OurEntries took out EVERY toolbar entry pointing at the add-in in the Mine
and Restore choices, then put back only the eight VistaType LP icons - so a Delete Prodnotes button
the transcriber had added was gone after every reinstall, with nothing said. Now an add-in button
is taken out only if a template or the last install's manifest names it.

PowerShell cannot run here; tests/installer/Test-MergeQat-Tabs.ps1 case 6 runs the real script on
the build box (12/28/2026: the old script failed four of its checks, the new one passes them all).
An uninstall takes such a button off, manifest or not: without the add-in it does nothing, and
left there it kept the user's saved toolbar from being put back.
This checks the rule is still in place.
"""


def _script(repo_root):
    return (repo_root / "installer" / "scripts" / "Merge-Qat.ps1").read_text(encoding="utf-8-sig")


def test_only_buttons_an_install_writes_are_taken_out(repo_root):
    body = _script(repo_root).split("function Remove-OurEntries(", 1)[1].split("\n}", 1)[0]
    keep = body.index("if ($uri -eq $DotmPath -and $ourNames -notcontains $l) {")
    assert keep < body.index("continue\n        }", keep) < body.index("RemoveChild($c)")


def test_the_names_come_from_the_templates_and_the_manifest(repo_root):
    s = _script(repo_root)
    assert "Remove-OurEntries $doc $shared $fullItems $ourNames" in s
    assert "@($fullItems) + @($icons.Items)" in s
    names = s.split("function Get-OurToolbarNames(", 1)[1].split("\n}", 1)[0]
    assert "vtqatmanifest" in names
    # read before Write-Manifest replaces it with this install's
    assert s.index("$ourNames = Get-OurToolbarNames") < s.rindex("Write-Manifest $Target")


def test_the_box_test_covers_issue_51(repo_root):
    t = (repo_root / "tests" / "installer" / "Test-MergeQat-Tabs.ps1").read_text(encoding="utf-8")
    assert t.count('Check "6 #51:') == 9


def test_uninstall_takes_off_every_button_for_the_add_in(repo_root):
    s = (repo_root / "installer" / "scripts" / "Remove-Qat.ps1").read_text(encoding="utf-8-sig")
    ours = s.index("$isOurs = Test-AddInEntry $doc $c")
    assert ours < s.index("elseif ($ourKeys.Count -gt 0)"), "asked before the manifest"
    assert "if (Test-AddInEntry $bakDoc $c) { continue }" in s, "nor put back from the saved toolbar"
