<#
Runs the script installer (installer/scripts/Install-VistaTypeLP.ps1) for real against throwaway
folders and a throwaway registry key, and checks what it puts where. Windows PowerShell only, so
it runs on the build box, from an unzipped "VistaType LP <ver> Script Install":

    powershell -NoProfile -ExecutionPolicy Bypass -File Test-ScriptInstall.ps1 `
        -Files "<unzipped folder>\VistaType LP files"

It never shows a window and never touches Word, the real STARTUP folder, the real fonts or the
real Word.officeUI. One real value is rewritten by Merge-Qat.ps1 (HKCU\Software\VistaType LP,
UserRibbonTabs); it is put back at the end. Word must be installed. Exit code = failed checks.
#>
param([Parameter(Mandatory=$true)][string]$Files)
$ErrorActionPreference = 'Stop'
$Files  = (Resolve-Path -LiteralPath $Files).Path
$id     = [guid]::NewGuid().ToString('N').Substring(0, 8)
# An apostrophe, a space and parentheses: a real Windows user name can hold any of them.
$base   = Join-Path $env:TEMP "vt script test's ($id)"
$regTop = "HKCU:\Software\VistaTypeScriptTest-$id"
$realVt = 'HKCU:\Software\VistaType LP'
$tabsWas = (Get-ItemProperty -Path $realVt -Name UserRibbonTabs -ErrorAction SilentlyContinue).UserRibbonTabs
$script:fail = 0
function Check($name, $ok) { if ($ok) { Write-Host "PASS  $name" } else { Write-Host "FAIL  $name"; $script:fail++ } }
function Sha($p) { if (Test-Path -LiteralPath $p) { (Get-FileHash -LiteralPath $p).Hash } else { 'absent' } }

function New-Pc($name) {
    $r = Join-Path $base $name
    foreach ($d in 'Roaming', 'Local', 'Documents', 'Desktop') { New-Item -ItemType Directory -Path (Join-Path $r $d) -Force | Out-Null }
    New-Item -Path "$regTop\$name" -Force | Out-Null
    return @{ Root = $r; Reg = "$regTop\$name"
              Dotm = "$r\Roaming\Microsoft\Word\STARTUP\LPandBRL.dotm"
              Dotx = "$r\Roaming\Microsoft\Templates\LargePrintTemplate.dotx"
              Fonts = "$r\Local\Microsoft\Windows\Fonts"
              FontKey = "$regTop\$name\Microsoft\Windows NT\CurrentVersion\Fonts"
              Ui = @("$r\Roaming\Microsoft\Office\Word.officeUI", "$r\Local\Microsoft\Office\Word.officeUI")
              Log = "$r\Desktop\VistaType LP Install Log.txt" }
}
function Install($pc, $answer, $from = $Files, [switch]$WordRunning) {
    $a = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', (Join-Path $from 'Install-VistaTypeLP.ps1'),
           '-TestRoot', $pc.Root, '-TestRegistry', $pc.Reg, '-TestAnswer', $answer)
    if ($WordRunning) { $a += '-TestWordRunning' }
    $out = (& powershell.exe @a) -join "`n"
    return @{ Code = $LASTEXITCODE; Text = $out }
}
function Buttons($path, $part, $like) {
    [xml]$d = Get-Content -LiteralPath $path -Raw
    @($d.SelectNodes("//*[local-name()='$part']//*[@idQ]") | Where-Object {
        $u = $d.DocumentElement.GetNamespaceOfPrefix($_.GetAttribute('idQ').Split(':')[0]); $u -like $like }).Count
}
$OURS = '*LPandBRL.dotm'
$theirUi = '<mso:customUI xmlns:mso="http://schemas.microsoft.com/office/2009/07/customui"><mso:ribbon>' +
    '<mso:qat><mso:sharedControls><mso:control idQ="mso:FileSave" visible="true"/><mso:control idQ="mso:Bold" visible="true"/>' +
    '</mso:sharedControls></mso:qat><mso:tabs><mso:tab id="mso_c1.111" label="Hers"><mso:group id="mso_c2.222" label="G">' +
    '<mso:control idQ="mso:Italic" visible="true"/></mso:group></mso:tab></mso:tabs></mso:ribbon></mso:customUI>'
function Put-TheirUi($pc) {
    foreach ($f in $pc.Ui) { New-Item -ItemType Directory -Path (Split-Path $f) -Force | Out-Null; Set-Content -LiteralPath $f -Value $theirUi -Encoding UTF8 }
}

try {
    # 1. A clean computer, Replace
    $pc = New-Pc 'clean'; $r = Install $pc 'Vista'
    Check 'clean: ends well and says so' ($r.Code -eq 0 -and $r.Text -like '*was installed successfully*')
    if ($r.Code -ne 0) { Write-Host $r.Text; if (Test-Path -LiteralPath $pc.Log) { Get-Content -LiteralPath $pc.Log | Write-Host } }
    Check 'clean: Replace is preselected' ($r.Text -like '*PRESELECTED: Vista*')
    Check 'clean: no log left on the Desktop' (-not (Test-Path -LiteralPath $pc.Log))
    Check 'clean: the add-in is the one in the kit' ((Sha $pc.Dotm) -eq (Sha "$Files\LPandBRL.dotm"))
    Check 'clean: the template is the one in the kit' ((Sha $pc.Dotx) -eq (Sha "$Files\LargePrintTemplate.dotx"))
    $k = Get-Item -LiteralPath $pc.FontKey
    $names = @{ 'Regular' = 'VistaTypeLP Sans (TrueType)'; 'Bold' = 'VistaTypeLP Sans Bold (TrueType)'
                'Italic' = 'VistaTypeLP Sans Italic (TrueType)'; 'BoldItalic' = 'VistaTypeLP Sans Bold Italic (TrueType)' }
    foreach ($n in $names.Keys) {
        $p = "$($pc.Fonts)\VistaTypeLPSans-$n.ttf"
        Check "clean: font $n is in place and registered" ((Sha $p) -eq (Sha "$Files\VistaTypeLPSans-$n.ttf") -and $k.GetValue($names[$n]) -eq $p)
    }
    Check 'clean: three font licenses' (@(Get-ChildItem -LiteralPath "$($pc.Root)\Roaming\VistaType LP Sans Fonts").Count -eq 3)
    foreach ($f in 'Merge-Qat.ps1', 'Remove-Qat.ps1', 'qat-template.officeUI', 'qat-icons-only.officeUI', 'ribbon-tabs.officeUI', 'LICENSE.txt') {
        Check "clean: support file $f" ((Sha "$($pc.Root)\Roaming\VistaType LP\$f") -eq (Sha "$Files\$f"))
    }
    $tl = Get-ChildItem -Path "$($pc.Reg)\Microsoft\Office" | ForEach-Object { Get-Item -Path "$($_.PSPath)\Word\Security\Trusted Locations" }
    $mine = Get-Item -Path "$($tl.PSPath)\VistaTypeStartup"
    Check 'clean: trusted location' ($mine.GetValue('Path') -eq ((Split-Path $pc.Dotm) + '\') -and $mine.GetValue('AllowSubFolders') -eq 1 -and $tl.GetValue('AllowNetworkLocations') -eq 1)
    Check 'clean: records that it turned network locations on' ((Get-Item -LiteralPath "$($pc.Reg)\VistaType LP").GetValue('WeSetAllowNetworkLocations') -eq '1')
    foreach ($f in $pc.Ui) { Check 'clean: toolbar and tabs written' ((Buttons $f 'qat' $OURS) -gt 0 -and (Buttons $f 'tabs' $OURS) -gt 20) }
    Check 'clean: nothing backed up' (@(Get-ChildItem -LiteralPath "$($pc.Root)\Documents").Count -eq 0)

    # 2. The same computer again
    $r = Install $pc 'Vista'
    Check 'again: ends well' ($r.Code -eq 0)
    Check 'again: no backup of identical files' (@(Get-ChildItem -LiteralPath "$($pc.Root)\Documents").Count -eq 0)
    Check 'again: tabs not doubled' (@(([xml](Get-Content -LiteralPath $pc.Ui[0] -Raw)).SelectNodes("//*[local-name()='tab']")).Count -eq 3)

    # 3. An upgrade, keeping their toolbar
    $pc = New-Pc 'upgrade'; Put-TheirUi $pc
    foreach ($f in $pc.Dotm, $pc.Dotx) { New-Item -ItemType Directory -Path (Split-Path $f) -Force | Out-Null; Set-Content -LiteralPath $f -Value 'older' }
    New-Item -ItemType Directory -Path $pc.Fonts, "$($pc.Root)\Roaming\VistaType LP Fonts", "$(Split-Path $pc.Dotx)\Large Print Templates" -Force | Out-Null
    foreach ($f in 'VistaTypeLPSans-Bold.ttf', 'VistaTypeLPSans-Bold_0.ttf', 'VistaTypeLPLegible-Regular.ttf', 'Other.ttf') { Set-Content -LiteralPath "$($pc.Fonts)\$f" -Value 'older' }
    New-Item -Path $pc.FontKey -Force | Out-Null
    New-ItemProperty -LiteralPath $pc.FontKey -Name 'VistaTypeLP Sans Bold (TrueType)' -Value "$($pc.Fonts)\VistaTypeLPSans-Bold_0.ttf" | Out-Null
    New-ItemProperty -LiteralPath $pc.FontKey -Name 'VistaTypeLP Legible (TrueType)' -Value "$($pc.Fonts)\VistaTypeLPLegible-Regular.ttf" | Out-Null
    New-ItemProperty -LiteralPath $pc.FontKey -Name 'Other (TrueType)' -Value "$($pc.Fonts)\Other.ttf" | Out-Null
    $di = "$($pc.Reg)\Microsoft\Office\16.0\Word\Resiliency\DisabledItems"
    New-Item -Path $di -Force | Out-Null
    New-ItemProperty -LiteralPath $di -Name 'A1' -PropertyType Binary -Value ([Text.Encoding]::Unicode.GetBytes('x C:\STARTUP\LPandBRL.dotm')) | Out-Null
    New-ItemProperty -LiteralPath $di -Name 'B2' -PropertyType Binary -Value ([Text.Encoding]::Unicode.GetBytes('x C:\STARTUP\Swift.dotm')) | Out-Null
    $r = Install $pc 'Mine'
    Check 'upgrade: ends well' ($r.Code -eq 0)
    if ($r.Code -ne 0) { Write-Host $r.Text; if (Test-Path -LiteralPath $pc.Log) { Get-Content -LiteralPath $pc.Log | Write-Host } }
    Check 'upgrade: older add-in and template saved in Documents' (@(Get-ChildItem -LiteralPath "$($pc.Root)\Documents" -Recurse -File).Count -eq 2)
    Check 'upgrade: add-in and template replaced' ((Sha $pc.Dotm) -eq (Sha "$Files\LPandBRL.dotm") -and (Sha $pc.Dotx) -eq (Sha "$Files\LargePrintTemplate.dotx"))
    Check 'upgrade: old template folder gone' (-not (Test-Path -LiteralPath "$(Split-Path $pc.Dotx)\Large Print Templates"))
    $k = Get-Item -LiteralPath $pc.FontKey
    Check 'upgrade: bold font replaced and registered' ((Sha "$($pc.Fonts)\VistaTypeLPSans-Bold.ttf") -eq (Sha "$Files\VistaTypeLPSans-Bold.ttf") -and $k.GetValue('VistaTypeLP Sans Bold (TrueType)') -eq "$($pc.Fonts)\VistaTypeLPSans-Bold.ttf")
    Check 'upgrade: stray copy and Legible gone, another font kept' (@(Get-ChildItem -LiteralPath $pc.Fonts).Count -eq 5 -and $k.GetValue('Other (TrueType)') -and -not $k.GetValue('VistaTypeLP Legible (TrueType)'))
    $left = @((Get-Item -LiteralPath $di).GetValueNames())
    Check 'upgrade: only LPandBRL.dotm taken off Disabled Items' ($left.Count -eq 1 -and $left[0] -eq 'B2')
    foreach ($f in $pc.Ui) {
        Check 'keep: their two buttons and their tab kept, icons added' ((Buttons $f 'qat' '*2009/07/customui') -eq 2 -and (Buttons $f 'qat' $OURS) -gt 0 -and (Get-Content -LiteralPath $f -Raw) -like '*label="Hers"*')
    }

    # 4. Replace, then put theirs back; then leave alone
    $r = Install $pc 'Vista'
    Check 'replace: their Bold button is off the toolbar' ($r.Code -eq 0 -and (Get-Content -LiteralPath "$($pc.Ui[0]).vtqatbak" -Raw) -like '*mso:Bold*')
    $r = Install $pc 'Restore'
    Check 'restore: their two buttons are back, icons added' ($r.Code -eq 0 -and (Buttons $pc.Ui[0] 'qat' '*2009/07/customui') -eq 2 -and (Buttons $pc.Ui[0] 'qat' $OURS) -gt 0)
    $pc = New-Pc 'alone'; Put-TheirUi $pc; $r = Install $pc 'None'
    Check 'leave alone: toolbar untouched, tabs written' ($r.Code -eq 0 -and (Buttons $pc.Ui[0] 'qat' $OURS) -eq 0 -and (Buttons $pc.Ui[0] 'qat' '*') -eq 2 -and (Buttons $pc.Ui[0] 'tabs' $OURS) -gt 20)
    $r = Install $pc 'None'; Check 'update after Leave alone: it is preselected' ($r.Text -like '*PRESELECTED: None*')
    $r = Install $pc 'Mine'; $r = Install $pc 'Mine'; Check 'update after Keep: it is preselected' ($r.Text -like '*PRESELECTED: Mine*')
    Remove-Item -LiteralPath "$($pc.Dotm).vtlocktest" -ErrorAction SilentlyContinue
    Set-Content -LiteralPath "$($pc.Dotx).vtlocktest" -Value 'hers'; Remove-Item -LiteralPath $pc.Dotx
    $r = Install $pc 'None'; Check 'a template left renamed is saved in Documents' ($r.Code -eq 0 -and @(Get-ChildItem -LiteralPath "$($pc.Root)\Documents" -Recurse -File).Count -eq 1)

    # 5. Things that go wrong
    $pc = New-Pc 'running'; $r = Install $pc 'Vista' -WordRunning
    Check 'Word running: says so and changes nothing' ($r.Code -eq 1 -and $r.Text -like '*Microsoft Word is still running*' -and @(Get-ChildItem -LiteralPath $pc.Root -Recurse -File).Count -eq 0)
    $pc = New-Pc 'locked'; New-Item -ItemType Directory -Path (Split-Path $pc.Dotm) -Force | Out-Null; Set-Content -LiteralPath $pc.Dotm -Value 'older'
    $h = [IO.File]::Open($pc.Dotm, 'Open', 'Read', 'Read')
    try { $r = Install $pc 'Vista' } finally { $h.Close() }
    Check 'add-in in use: says so and changes nothing' ($r.Code -eq 1 -and $r.Text -like '*used by another program*' -and (Get-Content -LiteralPath $pc.Dotm) -eq 'older')
    $short = Join-Path $base 'short'; Copy-Item -LiteralPath $Files -Destination $short -Recurse; Remove-Item -LiteralPath "$short\LPandBRL.dotm"
    $pc = New-Pc 'missing'; $r = Install $pc 'Vista' $short
    Check 'missing file: names it and changes nothing' ($r.Code -eq 1 -and $r.Text -like '*LPandBRL.dotm*' -and @(Get-ChildItem -LiteralPath $pc.Root -Recurse -File).Count -eq 0)
    $pc = New-Pc 'damaged'; Put-TheirUi $pc; Set-Content -LiteralPath $pc.Ui[0] -Value '<mso:customUI broken'
    $r = Install $pc 'Vista'
    Check 'damaged Word.officeUI: reported, with a log' ($r.Code -eq 1 -and $r.Text -like '*Quick Access Toolbar could not be set up*' -and $r.Text -notlike '*successfully*' -and (Test-Path -LiteralPath $pc.Log))
    Check 'damaged Word.officeUI: the macros still went in' ((Sha $pc.Dotm) -eq (Sha "$Files\LPandBRL.dotm"))
}
finally {
    if ($null -ne $tabsWas) { Set-ItemProperty -Path $realVt -Name UserRibbonTabs -Value $tabsWas }
    elseif (Test-Path $realVt) { Remove-ItemProperty -Path $realVt -Name UserRibbonTabs -ErrorAction SilentlyContinue }
    Remove-Item -Path $regTop -Recurse -Force -ErrorAction SilentlyContinue
    Remove-Item -LiteralPath $base -Recurse -Force -ErrorAction SilentlyContinue
}
Write-Host "$script:fail failed"
exit $script:fail
