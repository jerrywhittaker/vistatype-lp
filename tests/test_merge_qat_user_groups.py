"""Issue #64: an upgrade must not delete a ribbon group or tab the transcriber built.

Jerry, 12/8/2026, "fix it". Merge-Qat.ps1's Test-OurGroup used to call a group VistaType LP's if
it held ANY add-in button, so a group on Home mixing Document Settings with Word's Bold was
deleted on upgrade, and so was a custom tab of the user's holding one. Now a Word-renumbered
group is ours only if it carries the label of one of the template's groups AND holds nothing but
add-in buttons, and a tab is only a copy of ours if one of its groups passes that test.

PowerShell cannot run here; tests/installer/Test-MergeQat-Tabs.ps1 runs the real script on the
build box (passed 12/8/2026; the unfixed script failed its five #64 checks). This checks the
rule is still in place.
"""


def script(repo_root):
    return (repo_root / "installer" / "scripts" / "Merge-Qat.ps1").read_text(encoding="utf-8-sig")


def test_any_add_in_control_no_longer_makes_a_group_ours(repo_root):
    body = script(repo_root).split("function Test-OurGroup(", 1)[1].split("\n}", 1)[0]
    assert "$templateGroupLabels" in body
    assert "$ours -eq $all" in body
    assert "if ((Get-OurControlNames $doc $g).Count -gt 0) { return $true }" not in body


def test_every_call_passes_the_labels(repo_root):
    s = script(repo_root)
    calls = [line for line in s.splitlines() if "Test-OurGroup $doc $g $wantGroups" in line]
    assert len(calls) == 3
    assert all("$wantLabels" in c for c in calls)


def test_the_box_test_covers_issue_64(repo_root):
    t = (repo_root / "tests" / "installer" / "Test-MergeQat-Tabs.ps1").read_text(encoding="utf-8")
    for label in ("My Mixed", "My Tab", "Only VistaType", "renumbered", "LP and BRL QAT Icons"):
        assert label in t
