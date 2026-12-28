<#
Runs installer/scripts/Merge-Qat.ps1 for real against throwaway Word.officeUI files and checks
what it does to the ribbon tabs. Windows PowerShell only, so it runs on the build box:

    powershell -NoProfile -ExecutionPolicy Bypass -File Test-MergeQat-Tabs.ps1 `
        -MergeScript Merge-Qat.ps1 -TabsTemplate ribbon-tabs.officeUI -Legacy22 Word.officeUI

-Legacy22 is the repo-root Word.officeUI, the ribbon version 2.2 shipped.

Works in a scratch folder under %TEMP%, with APPDATA pointed there so qat.log stays off the real
profile, and deletes the folder at the end. Never touches Word or the real Word.officeUI.
Exit code = number of failed checks.

Cases:
  1. Fresh install: the three VistaType LP tabs, VTLP QAT Icons unticked.
  2. Issue #64 (12/8/2026): groups and a tab the transcriber built survive an upgrade - a group
     on Home mixing Document Settings with Word's Bold, a Word-only group, and a custom tab with
     a mixed group and a group of only VistaType LP buttons under their own name.
  3. A VistaType LP tab Word renumbered (the user moved or renamed it): refreshed in place, its
     groups not doubled - the 3.0.96 shape the #64 fix must not bring back.
  4. Upgrade from 2.2: "LP and BRL QAT Icons" removed (12/8/2026).
  5. Issue #65 (12/13/2026): accented letters in the user's own names, and in the path of another
     add-in's buttons, come through two installs, a Restore and an uninstall unchanged.
     Remove-Qat.ps1 and the two qat-*.officeUI files must be beside Merge-Qat.ps1
     (they are, in an unzipped Script Install).
  6. Issue #51 (12/28/2026): a VistaType LP button the user added to the toolbar by hand stays, in
     its place, through reinstalls in Mine and through Restore when it is in the saved toolbar;
     the eight VistaType LP icons are there once each, after it; a button an earlier install wrote
     and one pointing at another copy of the add-in still go. An uninstall takes the hand-added
     button off and leaves the user's own toolbar. The same files as case 5.
#>
param(
    [Parameter(Mandatory=$true)][string]$MergeScript,
    [Parameter(Mandatory=$true)][string]$TabsTemplate,
    [Parameter(Mandatory=$true)][string]$Legacy22
)
$ErrorActionPreference = "Stop"
$MergeScript  = (Resolve-Path $MergeScript).Path
$TabsTemplate = (Resolve-Path $TabsTemplate).Path
$Legacy22     = (Resolve-Path $Legacy22).Path

$MSO  = "http://schemas.microsoft.com/office/2009/07/customui"
$root = Join-Path $env:TEMP ("vt-mergeqat-test-" + [guid]::NewGuid().ToString("N").Substring(0, 8))
New-Item -ItemType Directory -Path $root | Out-Null
$env:APPDATA = $root
$script:fail = 0

function Check($name, $ok) {
    if ($ok) { Write-Host "PASS  $name" } else { Write-Host "FAIL  $name"; $script:fail++ }
}

function Invoke-Merge($target) {
    & powershell -NoProfile -ExecutionPolicy Bypass -File $MergeScript -Mode None -Tabs Install `
        -TabsTemplate $TabsTemplate -TargetPaths $target | Out-Null
    if ($LASTEXITCODE -ne 0) { throw "Merge-Qat.ps1 exited $LASTEXITCODE on $target" }
}

function Read-Ribbon($path) {
    $x = New-Object Xml.XmlDocument
    $x.Load($path)
    $ns = New-Object Xml.XmlNamespaceManager $x.NameTable
    $ns.AddNamespace("mso", $MSO)
    return @{ Doc = $x; Ns = $ns }
}

function New-Case($name, $content) {
    $dir = Join-Path $root $name
    New-Item -ItemType Directory -Path $dir | Out-Null
    $path = Join-Path $dir "Word.officeUI"
    [IO.File]::WriteAllText($path, $content, (New-Object Text.UTF8Encoding $false))
    return $path
}

$empty = '<mso:customUI xmlns:mso="' + $MSO + '"><mso:ribbon><mso:tabs></mso:tabs></mso:ribbon></mso:customUI>'

# The template's own group count for each tab, to spot doubled groups.
$tpl = Read-Ribbon $TabsTemplate
$tplGroups = @{}
foreach ($t in $tpl.Doc.SelectNodes("//mso:tab", $tpl.Ns)) {
    $tplGroups[$t.GetAttribute("id")] = $t.SelectNodes("mso:group", $tpl.Ns).Count
}

try {
    # ---- 1. fresh install --------------------------------------------------------------------
    $c1 = New-Case "fresh" $empty
    Invoke-Merge $c1
    $r = Read-Ribbon $c1
    foreach ($id in $tplGroups.Keys) {
        $n = $r.Doc.SelectNodes("//mso:tab[@id='$id']", $r.Ns).Count
        Check "1 fresh: $id written once" ($n -eq 1)
    }
    $qat = $r.Doc.SelectSingleNode("//mso:tab[@id='vt_tab_VTLP_QAT_Icons']", $r.Ns)
    Check "1 fresh: VTLP QAT Icons unticked" ($qat -and $qat.GetAttribute("visible") -eq "false")
    $fresh = [IO.File]::ReadAllText($c1)
    $pfx = [regex]::Match($fresh, 'idQ="([A-Za-z0-9]+):btn_').Groups[1].Value
    Check "1 fresh: add-in prefix found ($pfx)" ($pfx -ne "")

    # ---- 2. issue #64: the transcriber's own groups and tab ----------------------------------
    $user = '<mso:tab idQ="mso:TabHome">' +
              '<mso:group id="mso_c1.AAAA0001" label="My Mixed" autoScale="true">' +
                '<mso:control idQ="' + $pfx + ':btn_Sh_Doc_Info" visible="true"/>' +
                '<mso:control idQ="mso:Bold" visible="true"/></mso:group>' +
              '<mso:group id="mso_c1.AAAA0002" label="My Word Only" autoScale="true">' +
                '<mso:control idQ="mso:Italic" visible="true"/></mso:group>' +
            '</mso:tab>' +
            '<mso:tab id="mso_c1.BBBB0001" label="My Tab">' +
              '<mso:group id="mso_c1.BBBB0002" label="Mine" autoScale="true">' +
                '<mso:control idQ="' + $pfx + ':btn_Sh_Doc_Info" visible="true"/>' +
                '<mso:control idQ="mso:Bold" visible="true"/></mso:group>' +
              '<mso:group id="mso_c1.BBBB0003" label="Only VistaType" autoScale="true">' +
                '<mso:control idQ="' + $pfx + ':btn_Lp_Keep_With_Next_Para" visible="true"/></mso:group>' +
            '</mso:tab>'
    $withUser = ([regex]'<mso:tabs\s*>').Replace($fresh, '<mso:tabs>' + $user, 1)
    $c2 = New-Case "user64" $withUser
    Invoke-Merge $c2
    $r = Read-Ribbon $c2
    foreach ($label in @("My Mixed", "My Word Only", "Mine", "Only VistaType")) {
        Check "2 #64: group '$label' kept" ($r.Doc.SelectNodes("//mso:group[@label='$label']", $r.Ns).Count -eq 1)
    }
    Check "2 #64: tab 'My Tab' kept" ($r.Doc.SelectNodes("//mso:tab[@label='My Tab']", $r.Ns).Count -eq 1)
    Check "2 #64: both Bold buttons kept" ($r.Doc.SelectNodes("//mso:control[@idQ='mso:Bold']", $r.Ns).Count -eq 2)
    foreach ($id in $tplGroups.Keys) {
        $t = $r.Doc.SelectNodes("//mso:tab[@id='$id']", $r.Ns)
        Check "2 #64: $id once, $($tplGroups[$id]) group(s)" ($t.Count -eq 1 -and $t[0].SelectNodes("mso:group", $r.Ns).Count -eq $tplGroups[$id])
    }

    # ---- 3. a VistaType LP tab Word renumbered -----------------------------------------------
    $c3 = New-Case "renumbered" $fresh
    $r = Read-Ribbon $c3
    $tab = $r.Doc.SelectSingleNode("//mso:tab[@id='vt_tab_VistaType_LP']", $r.Ns)
    $tab.SetAttribute("id", "mso_c9.1111")
    $i = 0
    foreach ($g in $tab.SelectNodes("mso:group", $r.Ns)) { $i++; $g.SetAttribute("id", "mso_c9.2$i") }
    $r.Doc.Save($c3)
    Invoke-Merge $c3
    $r = Read-Ribbon $c3
    Check "3 renumbered: no second VistaType LP tab added" ($r.Doc.SelectNodes("//mso:tab[@id='vt_tab_VistaType_LP']", $r.Ns).Count -eq 0)
    $tab = $r.Doc.SelectSingleNode("//mso:tab[@id='mso_c9.1111']", $r.Ns)
    $want = $tplGroups["vt_tab_VistaType_LP"]
    Check "3 renumbered: refreshed in place, $want group(s), not doubled" ($tab -and $tab.SelectNodes("mso:group", $r.Ns).Count -eq $want)

    # ---- 4. upgrade from 2.2 -----------------------------------------------------------------
    $c4 = New-Case "legacy22" ([IO.File]::ReadAllText($Legacy22))
    Invoke-Merge $c4
    $r = Read-Ribbon $c4
    Check "4 2.2: 'LP and BRL QAT Icons' removed" ($r.Doc.SelectNodes("//mso:tab[@label='LP and BRL QAT Icons']", $r.Ns).Count -eq 0)
    $qat = $r.Doc.SelectSingleNode("//mso:tab[@id='vt_tab_VTLP_QAT_Icons']", $r.Ns)
    Check "4 2.2: VTLP QAT Icons added unticked" ($qat -and $qat.GetAttribute("visible") -eq "false")

    # ---- 5. issue #65: accented letters ------------------------------------------------------
    # Built from character codes: this file has no byte order mark either. e-acute, n-tilde, and
    # a Greek letter that no Western code page holds.
    $name  = "R" + [char]0xE9 + "vision a" + [char]0xF1 + "o " + [char]0x03B1
    $other = "C:\Users\Ren" + [char]0xE9 + "\STARTUP\Other.dotm"
    $accented = '<mso:customUI xmlns:mso="' + $MSO + '" xmlns:x7="' + $other + '"><mso:ribbon>' +
        '<mso:qat><mso:sharedControls><mso:control idQ="x7:TheirButton" visible="true"/></mso:sharedControls></mso:qat>' +
        '<mso:tabs><mso:tab id="mso_c1.65" label="' + $name + '"><mso:group id="mso_c2.65" label="' + $name + '">' +
        '<mso:control idQ="mso:Bold" visible="true"/></mso:group></mso:tab></mso:tabs></mso:ribbon></mso:customUI>'
    function Check-Accents($what, $path) {
        $r = Read-Ribbon $path
        $t = $r.Doc.SelectSingleNode("//mso:tab[@id='mso_c1.65']", $r.Ns)
        Check "5 #65: ${what}: tab and group names unchanged" ($t -and $t.GetAttribute("label") -ceq $name -and
            $t.SelectSingleNode("mso:group", $r.Ns).GetAttribute("label") -ceq $name)
        $b = @($r.Doc.SelectNodes("//mso:sharedControls/mso:control", $r.Ns) | Where-Object { $_.GetAttribute("idQ") -like "*:TheirButton" })
        Check "5 #65: ${what}: the other add-in's button still points at it" ($b.Count -eq 1 -and
            $r.Doc.DocumentElement.GetNamespaceOfPrefix($b[0].GetAttribute("idQ").Split(":")[0]) -ceq $other)
    }
    $c5 = New-Case "accents" $accented
    $dir = Split-Path $MergeScript
    Invoke-Merge $c5; Check-Accents "first install" $c5
    Invoke-Merge $c5; Check-Accents "second install" $c5
    $full = Join-Path $dir "qat-template.officeUI"; $icons = Join-Path $dir "qat-icons-only.officeUI"
    foreach ($mode in "Vista", "Restore") {
        & powershell -NoProfile -ExecutionPolicy Bypass -File $MergeScript -Mode $mode -Tabs Install -FullTemplate $full `
            -IconsTemplate $icons -TabsTemplate $TabsTemplate -TargetPaths $c5 | Out-Null
    }
    Check-Accents "Replace, then Restore" $c5
    & powershell -NoProfile -ExecutionPolicy Bypass -File $MergeScript -Mode Vista -Tabs Install -FullTemplate $full `
        -IconsTemplate $icons -TabsTemplate $TabsTemplate -TargetPaths $c5 | Out-Null
    & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $dir "Remove-Qat.ps1") -TargetPaths $c5 | Out-Null
    Check-Accents "uninstall" $c5

    # ---- 6. issue #51: VistaType LP buttons the user put on the toolbar by hand ---------------
    $dotm = Join-Path $root "Microsoft\Word\STARTUP\LPandBRL.dotm"
    $iconNames = @([regex]::Matches([IO.File]::ReadAllText($icons), 'idQ="x1:(btn_[^"]+)"') | ForEach-Object { $_.Groups[1].Value })
    function Invoke-Qat($mode, $target) {
        & powershell -NoProfile -ExecutionPolicy Bypass -File $MergeScript -Mode $mode -Tabs Install -FullTemplate $full `
            -IconsTemplate $icons -TabsTemplate $TabsTemplate -TargetPaths $target | Out-Null
        if ($LASTEXITCODE -ne 0) { throw "Merge-Qat.ps1 -Mode $mode exited $LASTEXITCODE" }
    }
    # The visible toolbar as short names, in order: "mso:Bold", "vt:btn_...", separators left out.
    function Read-Bar($path) {
        $r = Read-Ribbon $path
        foreach ($c in $r.Doc.SelectNodes("//mso:sharedControls/mso:control", $r.Ns)) {
            $p, $l = $c.GetAttribute("idQ").Split(":")
            if ($p -eq "mso") { "mso:$l" }
            elseif ($r.Doc.DocumentElement.GetNamespaceOfPrefix($p) -eq $dotm) { "vt:$l" }
            else { "other:$l" }
        }
    }
    function Same($a, $b) { return ((@($a) -join ",") -ceq (@($b) -join ",")) }
    $theirs = @("mso:Bold", "vt:btn_Dx_Delete_Prodnotes_TEST", "mso:Italic")
    $wantBar = $theirs + @($iconNames | ForEach-Object { "vt:$_" })
    $handBar = '<mso:customUI xmlns:mso="' + $MSO + '" xmlns:x1="' + $dotm + '" xmlns:x4="C:\Old\LPandBRL.dotm"><mso:ribbon>' +
        '<mso:qat><mso:sharedControls><mso:control idQ="mso:Bold" visible="true"/>' +
        '<mso:control idQ="x1:btn_Dx_Delete_Prodnotes_TEST" visible="true"/>' +
        '<mso:control idQ="x4:btn_Old_Copy_TEST" visible="true"/>' +
        '<mso:control idQ="mso:Italic" visible="true"/></mso:sharedControls></mso:qat></mso:ribbon></mso:customUI>'

    Check "6 #51: the icons file holds 8 VistaType LP icons" ($iconNames.Count -eq 8)
    $c6 = New-Case "hand-added" $handBar
    Invoke-Qat "Mine" $c6
    Check "6 #51: Mine: their button kept in its place, dead one gone, icons after" (Same (Read-Bar $c6) $wantBar)
    Invoke-Qat "Mine" $c6
    Check "6 #51: Mine again: nothing lost, nothing doubled" (Same (Read-Bar $c6) $wantBar)
    # An icon an earlier install wrote and no template has any more: its manifest line says so.
    $t = [IO.File]::ReadAllText($c6).Replace("btn_Dx_Delete_Prodnotes_TEST", "btn_Retired_TEST")
    [IO.File]::WriteAllText($c6, $t, (New-Object Text.UTF8Encoding $false))
    Add-Content -LiteralPath "$c6.vtqatmanifest" -Value "item=control|$dotm|btn_Retired_TEST" -Encoding UTF8
    Invoke-Qat "Mine" $c6
    Check "6 #51: Mine: a retired icon VistaType LP wrote still goes" (Same (Read-Bar $c6) (@("mso:Bold", "mso:Italic") + @($iconNames | ForEach-Object { "vt:$_" })))

    # Standard toolbar, a button added to it by hand, then "keep mine".
    $c7 = New-Case "hand-added-vista" $empty
    Invoke-Qat "Vista" $c7
    $r = Read-Ribbon $c7
    $bar = $r.Doc.SelectSingleNode("//mso:sharedControls", $r.Ns)
    $el = $r.Doc.CreateElement("mso", "control", $MSO)
    $pfx7 = $r.Doc.DocumentElement.GetPrefixOfNamespace($dotm)
    $el.SetAttribute("idQ", "${pfx7}:btn_Dx_Delete_Prodnotes_TEST"); $el.SetAttribute("visible", "true")
    [void]$bar.AppendChild($el); $r.Doc.Save($c7)
    Invoke-Qat "Mine" $c7
    Check "6 #51: standard toolbar then Mine: standard one out, their button kept" (Same (Read-Bar $c7) (@("vt:btn_Dx_Delete_Prodnotes_TEST") + @($iconNames | ForEach-Object { "vt:$_" })))

    $c8 = New-Case "hand-added-restore" $handBar
    Invoke-Qat "Vista" $c8
    Invoke-Qat "Restore" $c8
    Check "6 #51: Restore: the saved toolbar back with their button in it" (Same (Read-Bar $c8) $wantBar)

    # Uninstall: the add-in is gone, so a button for it goes too, and their own toolbar is left.
    function Invoke-Remove($target) {
        & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $dir "Remove-Qat.ps1") -TargetPaths $target | Out-Null
        if ($LASTEXITCODE -ne 0) { throw "Remove-Qat.ps1 exited $LASTEXITCODE" }
    }
    Invoke-Remove $c8
    Check "6 #51: uninstall after Restore: only their Word buttons left" (Same (Read-Bar $c8) @("mso:Bold", "mso:Italic"))
    # Standard toolbar over a saved one, a button added by hand, Mine, uninstall: the saved one back.
    $c9 = New-Case "hand-added-uninstall" ($handBar -replace '<mso:control idQ="x[14]:[^>]*/>', '')
    Invoke-Qat "Vista" $c9
    $r = Read-Ribbon $c9
    $el = $r.Doc.CreateElement("mso", "control", $MSO)
    $el.SetAttribute("idQ", $r.Doc.DocumentElement.GetPrefixOfNamespace($dotm) + ":btn_Dx_Delete_Prodnotes_TEST"); $el.SetAttribute("visible", "true")
    [void]$r.Doc.SelectSingleNode("//mso:sharedControls", $r.Ns).AppendChild($el); $r.Doc.Save($c9)
    Invoke-Qat "Mine" $c9
    Invoke-Remove $c9
    Check "6 #51: uninstall after standard, then Mine: the saved toolbar back" (Same (Read-Bar $c9) @("mso:Bold", "mso:Italic"))
    # A saved toolbar holding a button for the add-in: put back without it.
    $c10 = New-Case "saved-has-button" $handBar
    Invoke-Qat "Vista" $c10
    Invoke-Remove $c10
    Check "6 #51: uninstall after standard: no dead button from the saved toolbar" (Same (Read-Bar $c10) @("mso:Bold", "mso:Italic"))
}
finally {
    Remove-Item -Recurse -Force $root -ErrorAction SilentlyContinue
}
Write-Host ("{0} check(s) failed" -f $script:fail)
exit $script:fail
