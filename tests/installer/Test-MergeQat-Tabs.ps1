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
}
finally {
    Remove-Item -Recurse -Force $root -ErrorAction SilentlyContinue
}
Write-Host ("{0} check(s) failed" -f $script:fail)
exit $script:fail
