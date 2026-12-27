<#
    Install-VistaTypeLP.ps1  --  installs VistaType LP without Setup.exe

    For computers that will not run the .exe (Jerry, 12/13/2026). It is started by
    "Run me to install VistaType LP.cmd" and does what installer/vistatype.iss does, from the
    files beside it. It took over from five separate kits, one each for the font, the macros,
    the template, the ribbon and the Quick Access Toolbar.

    KEEP THIS IN STEP WITH vistatype.iss. Each step below names the part it copies.

    Nothing is on the screen except windows: the toolbar question, the result, and any error.
    A log goes to the Desktop only when something failed.

    Two differences from Setup.exe, both on purpose:
      * no entry in Windows' installed programs list, so no uninstaller;
      * an older add-in or template that differs is copied to Documents before it is replaced.

    Nothing needs administrator rights; everything is for the one Windows account.

    This file must stay plain ASCII: Windows PowerShell 5 reads a file with no byte order mark
    as the local code page. tests/test_script_zip.py checks that.
#>
[CmdletBinding()]
param(
    # Used by the .cmd: check that this computer lets the script work, start it again with no
    # console window, and say so with exit code 42. 43 means PowerShell is too old (Windows 7
    # and 8 as they came). Any other code means it was blocked.
    [switch] $Launch,

    # ---- testing only (tests/installer/Test-ScriptInstall.ps1) ----
    # A folder and a registry key to use in place of the user's own. No windows are shown.
    [string] $TestRoot,
    [string] $TestRegistry,
    [ValidateSet('Vista', 'Mine', 'Restore', 'None')][string] $TestAnswer = 'Vista',
    [switch] $TestWordRunning
)
$ErrorActionPreference = 'Stop'
$ProgressPreference    = 'SilentlyContinue'

$LAUNCHED = 42
$TOO_OLD  = 43
$filesDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$psExe    = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'

if ($Launch) {
    if ($PSVersionTable.PSVersion.Major -lt 5) { exit $TOO_OLD }
    try {
        if ($ExecutionContext.SessionState.LanguageMode -ne 'FullLanguage') { exit 1 }
        Add-Type -AssemblyName System.Windows.Forms, System.Drawing
        $si = New-Object System.Diagnostics.ProcessStartInfo
        $si.FileName        = $psExe
        $si.Arguments       = '-NoProfile -STA -ExecutionPolicy Bypass -File "{0}"' -f $MyInvocation.MyCommand.Path
        $si.UseShellExecute = $false
        $si.CreateNoWindow  = $true
        [void][System.Diagnostics.Process]::Start($si)
        exit $LAUNCHED
    } catch { exit 1 }
}

# There is no console to show an unexpected error in, so nothing may end this script silently.
trap {
    if ($TestRoot) { Write-Output "UNEXPECTED: $_" }
    else {
        try {
            Add-Type -AssemblyName System.Windows.Forms
            [void][System.Windows.Forms.MessageBox]::Show("VistaType LP was not fully installed.`r`n`r`n$_", 'VistaType LP')
        } catch { }
    }
    exit 1
}

# ------------------------------------------------------------------ where things go
$testing = [bool]$TestRoot
if ($testing) {
    if (-not $TestRegistry) { throw 'TestRoot needs TestRegistry as well' }
    $env:APPDATA      = Join-Path $TestRoot 'Roaming'
    $env:LOCALAPPDATA = Join-Path $TestRoot 'Local'
    $docs     = Join-Path $TestRoot 'Documents'
    $desktop  = Join-Path $TestRoot 'Desktop'
    $software = $TestRegistry
} else {
    $docs     = [Environment]::GetFolderPath('MyDocuments')
    $desktop  = [Environment]::GetFolderPath('Desktop')
    if (-not $docs)    { $docs    = $env:USERPROFILE }
    if (-not $desktop) { $desktop = $env:USERPROFILE }
    $software = 'HKCU:\Software'
}

$startupDir  = Join-Path $env:APPDATA 'Microsoft\Word\STARTUP'
$templateDir = Join-Path $env:APPDATA 'Microsoft\Templates'
$supportDir  = Join-Path $env:APPDATA 'VistaType LP'
$licenseDir  = Join-Path $env:APPDATA 'VistaType LP Sans Fonts'
$fontDir     = Join-Path $env:LOCALAPPDATA 'Microsoft\Windows\Fonts'
$fontsKey    = "$software\Microsoft\Windows NT\CurrentVersion\Fonts"
$vtKey       = "$software\VistaType LP"
$dotm        = Join-Path $startupDir  'LPandBRL.dotm'
$dotx        = Join-Path $templateDir 'LargePrintTemplate.dotx'
$officeUi    = @((Join-Path $env:APPDATA      'Microsoft\Office\Word.officeUI'),
                 (Join-Path $env:LOCALAPPDATA 'Microsoft\Office\Word.officeUI'))

# ------------------------------------------------------------------ what is installed
# File name -> the registry value name Setup.exe writes for it.
$faces = [ordered]@{
    'VistaTypeLPSans-Regular.ttf'    = 'VistaTypeLP Sans (TrueType)'
    'VistaTypeLPSans-Bold.ttf'       = 'VistaTypeLP Sans Bold (TrueType)'
    'VistaTypeLPSans-Italic.ttf'     = 'VistaTypeLP Sans Italic (TrueType)'
    'VistaTypeLPSans-BoldItalic.ttf' = 'VistaTypeLP Sans Bold Italic (TrueType)'
}
$fontLicenses = 'OFL.txt', 'OFL-NotoSansMath.txt', 'OFL-NotoSansSymbols.txt'
$supportFiles = 'Merge-Qat.ps1', 'Remove-Qat.ps1', 'qat-template.officeUI',
                'qat-icons-only.officeUI', 'ribbon-tabs.officeUI', 'LICENSE.txt'
$legible      = 'VistaTypeLPLegible-Regular.ttf', 'VistaTypeLPLegible-Bold.ttf',
                'VistaTypeLPLegible-Italic.ttf', 'VistaTypeLPLegible-BoldItalic.ttf'
$allFiles     = @('LPandBRL.dotm', 'LargePrintTemplate.dotx') + @($faces.Keys) + $fontLicenses + $supportFiles

$version = ''
try { $version = (Get-Content -LiteralPath (Join-Path $filesDir 'version.txt') -TotalCount 1).Trim() } catch { }
$product = "VistaType LP $version".Trim()

# The toolbar choices, word for word as Setup.exe has them ([Tasks] in vistatype.iss). Jerry's
# wording, 12/26/2026.
$QatHeading = 'Quick Access Toolbar (QAT) Settings'
$QatChoose  = 'Choose how the installation should handle the QAT.'
$QatIntro   = 'There are eight VistaType LP specific icons which are required on the QAT. Make your choice below, then click Okay.'
$QatWhere   = 'The QAT is the small row of icons directly above or below the Word ribbon.'
$QatChoices = [ordered]@{
    'Vista'   = 'Replace my Quick Access Toolbar with the standard VistaType LP and Braille Macros Quick Access Toolbar (save my current QAT so I can put it back later)'
    'Mine'    = 'Keep my Quick Access Toolbar exactly as it is, and add the VistaType LP icons on the end'
    'Restore' = 'Put back the Quick Access Toolbar I had before VistaType LP and Braille Macros was installed, then add the VistaType LP icons'
    'None'    = 'Leave my QAT unchanged. I will add the VistaType LP icons from the VTLP QAT Icons ribbon.'
}

# ------------------------------------------------------------------ log, problems, windows
$script:Log      = New-Object System.Collections.Generic.List[string]
$script:Problems = New-Object System.Collections.Generic.List[string]
$script:Notes    = New-Object System.Collections.Generic.List[string]
function Write-Step([string]$m)  { $script:Log.Add($m) }
function Add-Problem([string]$m, [string]$detail) {
    $script:Problems.Add($m); $script:Log.Add("FAILED: $m")
    if ($detail) { $script:Log.Add("        $detail") }
}

if (-not $testing) {
    Add-Type -AssemblyName System.Windows.Forms, System.Drawing
    [System.Windows.Forms.Application]::EnableVisualStyles()
}

$WIDTH = 520
function New-Window([string]$title) {
    $f = New-Object System.Windows.Forms.Form
    $f.Text = $title
    $f.Font = New-Object System.Drawing.Font('Tahoma', 10)
    $f.FormBorderStyle = 'FixedDialog'
    $f.MaximizeBox = $false; $f.MinimizeBox = $false
    $f.StartPosition = 'CenterScreen'
    $f.AutoSize = $true; $f.AutoSizeMode = 'GrowAndShrink'
    # Nothing else of this script is on the screen, so a window that opened behind the others
    # would look like an install that had stopped.
    $f.TopMost = $true
    $f.Add_Shown({ param($s, $e) $s.Activate() })
    $p = New-Object System.Windows.Forms.FlowLayoutPanel
    $p.FlowDirection = 'TopDown'; $p.WrapContents = $false
    $p.AutoSize = $true; $p.AutoSizeMode = 'GrowAndShrink'
    $p.Padding = New-Object System.Windows.Forms.Padding(14)
    $f.Controls.Add($p)
    return $f
}
function Add-Text($form, [string]$text) {
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $text; $l.UseMnemonic = $false
    $l.AutoSize = $true
    $l.MaximumSize = New-Object System.Drawing.Size($WIDTH, 0)
    $l.Margin = New-Object System.Windows.Forms.Padding(3, 3, 3, 14)
    $form.Controls[0].Controls.Add($l)
}
function Add-Button($row, [string]$caption, $result) {
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $caption; $b.DialogResult = $result
    $b.Size = New-Object System.Drawing.Size(100, 30)
    $row.Controls.Add($b)
    return $b
}
function Add-ButtonRow($form) {
    $row = New-Object System.Windows.Forms.FlowLayoutPanel
    $row.AutoSize = $true; $row.Anchor = 'Right'
    $form.Controls[0].Controls.Add($row)
    return $row
}

function Show-Message([string]$title, [string]$text) {
    if ($testing) { Write-Output "WINDOW: $title"; Write-Output $text; return }
    $f = New-Window $title
    Add-Text $f $text
    $ok = Add-Button (Add-ButtonRow $f) '&Okay' 'OK'
    $f.AcceptButton = $ok; $f.CancelButton = $ok
    [void]$f.ShowDialog(); $f.Dispose()
}

# Yes or No, with No chosen and the X meaning No.
function Show-YesNo([string]$title, [string]$text) {
    if ($testing) { return $false }
    $f = New-Window $title
    Add-Text $f $text
    $row = Add-ButtonRow $f
    $yes = Add-Button $row '&Yes' 'Yes'
    $no  = Add-Button $row '&No'  'No'
    $f.AcceptButton = $no; $f.CancelButton = $no
    $f.ActiveControl = $no
    $r = $f.ShowDialog(); $f.Dispose()
    return ($r -eq 'Yes')
}

function Show-ToolbarQuestion([bool]$canRestore, [string]$first) {
    if ($testing) { return $TestAnswer }
    $f = New-Window $product
    Add-Text $f ($QatHeading + "`r`n" + $QatChoose + "`r`n`r`n" + $QatIntro + "`r`n`r`n" + $QatWhere)
    $radios = @{}
    foreach ($mode in $QatChoices.Keys) {
        if ($mode -eq 'Restore' -and -not $canRestore) { continue }
        $r = New-Object System.Windows.Forms.RadioButton
        $r.Text = '&' + $QatChoices[$mode]          # Alt+R, K, P, L
        $r.CheckAlign = 'TopLeft'; $r.TextAlign = 'TopLeft'
        $box = [System.Windows.Forms.TextRenderer]::MeasureText($QatChoices[$mode], $f.Font,
               (New-Object System.Drawing.Size(($WIDTH - 30), 0)), 'WordBreak')
        $r.Size = New-Object System.Drawing.Size($WIDTH, ($box.Height + 12))
        $r.Checked = ($mode -eq $first)
        $f.Controls[0].Controls.Add($r)
        $radios[$mode] = $r
    }
    $ok = Add-Button (Add-ButtonRow $f) '&Okay' 'OK'
    $f.AcceptButton = $ok
    $f.ActiveControl = $radios[$first]
    $res = $f.ShowDialog()
    $answer = 'None'                                # the X leaves the toolbar alone
    if ($res -eq 'OK') { foreach ($m in $radios.Keys) { if ($radios[$m].Checked) { $answer = $m } } }
    $f.Dispose()
    return $answer
}

function Save-Log {
    try {
        if (-not (Test-Path -LiteralPath $desktop)) { New-Item -ItemType Directory -Path $desktop -Force | Out-Null }
        $path = Join-Path $desktop 'VistaType LP Install Log.txt'
        $head = @("$product script install", "Run at     : $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')",
                  "PowerShell : $($PSVersionTable.PSVersion)",
                  "Windows    : $([Environment]::OSVersion.VersionString)", '')
        Set-Content -LiteralPath $path -Value ($head + $script:Log.ToArray()) -Encoding UTF8
        return "`r`n`r`nA log was saved on your Desktop as `"VistaType LP Install Log.txt`". If you need help, email it to jerry@vistatypelp.org."
    } catch { return '' }
}

# ------------------------------------------------------------------ helpers
function Get-Sha([string]$p) { (Get-FileHash -LiteralPath $p -Algorithm SHA256).Hash }
function Test-Same([string]$a, [string]$b) {
    (Test-Path -LiteralPath $a) -and (Test-Path -LiteralPath $b) -and ((Get-Sha $a) -eq (Get-Sha $b))
}
function New-Folder([string]$p) { if (-not (Test-Path -LiteralPath $p)) { New-Item -ItemType Directory -Path $p -Force | Out-Null } }
function New-Key([string]$p)    { if (-not (Test-Path -LiteralPath $p)) { New-Item -Path $p -Force | Out-Null } }
function Remove-Quietly([string]$p) {
    if (Test-Path -LiteralPath $p) { try { Remove-Item -LiteralPath $p -Recurse -Force } catch { Write-Step "Left in place, in use: $p" } }
}
# Copies one of the files beside this script, clears Windows' "from the internet" mark, and
# proves the copy is the same file.
function Install-File([string]$name, [string]$dest) {
    $src = Join-Path $filesDir $name
    New-Folder (Split-Path -Parent $dest)
    Copy-Item -LiteralPath $src -Destination $dest -Force
    Unblock-File -LiteralPath $dest -ErrorAction SilentlyContinue
    if (-not (Test-Same $src $dest)) { throw "the copy of $name does not match the original" }
    Write-Step "Installed $dest"
}
# vistatype.iss FileIsInUse: renaming is the real test.
function Test-InUse([string]$p) {
    if (-not (Test-Path -LiteralPath $p)) { return $false }
    $tmp = "$p.vtlocktest"
    try { Move-Item -LiteralPath $p -Destination $tmp -Force } catch { return $true }
    # Antivirus can open it between the two renames, so the way back gets several tries.
    for ($i = 1; $i -le 10; $i++) {
        try { Move-Item -LiteralPath $tmp -Destination $p -Force; return $false } catch { Start-Sleep -Milliseconds 500 }
    }
    return $true
}
# A copy Test-InUse could not rename back on an earlier run.
function Restore-LockTest([string]$p) {
    if ((Test-Path -LiteralPath "$p.vtlocktest") -and -not (Test-Path -LiteralPath $p)) {
        Move-Item -LiteralPath "$p.vtlocktest" -Destination $p -Force
    }
}
function Get-RunningOffice {
    if ($testing) { if ($TestWordRunning) { 'Microsoft Word' }; return }
    if (Get-Process -Name WINWORD -ErrorAction SilentlyContinue) { 'Microsoft Word' }
    if (Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue) { 'Microsoft Outlook' }
}
# An older file that is not the one being installed is copied to Documents first.
function Backup-Older([string]$installed, [string]$name, [string]$folder) {
    if (-not (Test-Path -LiteralPath $installed)) { return }
    if (Test-Same $installed (Join-Path $filesDir $name)) { return }
    $dir = Join-Path $docs $folder
    New-Folder $dir
    $copy = Join-Path $dir ('{0} backup {1}{2}' -f [IO.Path]::GetFileNameWithoutExtension($name),
                            (Get-Date -Format 'yyyy-MM-dd HHmmss'), [IO.Path]::GetExtension($name))
    Copy-Item -LiteralPath $installed -Destination $copy -Force
    if (-not (Test-Same $installed $copy)) { throw "the older $name could not be backed up" }
    Write-Step "Backed up the older $name to $copy"
}

# Both registry views, as vistatype.iss does: 64-bit Office writes only the 64-bit one.
function Get-HklmKeyValue([string]$sub, [string]$name) {
    foreach ($view in 'Registry64', 'Registry32') {
        try {
            $k = [Microsoft.Win32.RegistryKey]::OpenBaseKey('LocalMachine', $view).OpenSubKey($sub)
            if ($k) { $v = [string]$k.GetValue($name); $k.Close(); return @{ Value = $v } }
        } catch { }
    }
    return $null
}
function Test-WordInstalled {
    $exe = Get-HklmKeyValue 'SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\winword.exe' ''
    if ($exe -and $exe.Value -and (Test-Path -LiteralPath $exe.Value.Trim('"'))) { return $true }
    if (Get-HklmKeyValue 'SOFTWARE\Classes\Word.Application\CurVer' '') { return $true }
    foreach ($v in '16.0', '15.0', '14.0') { if (Get-HklmKeyValue "SOFTWARE\Microsoft\Office\$v\Word\InstallRoot" '') { return $true } }
    return $false
}
function Get-OfficeVersion {
    foreach ($v in '16.0', '15.0', '14.0') { if (Get-HklmKeyValue "SOFTWARE\Microsoft\Office\$v\Word\InstallRoot" '') { return $v } }
    foreach ($v in '16.0', '15.0', '14.0') { if (Test-Path "$software\Microsoft\Office\$v\Word") { return $v } }
    $cur = Get-HklmKeyValue 'SOFTWARE\Classes\Word.Application\CurVer' ''
    if ($cur) { foreach ($n in '16', '15', '14') { if ($cur.Value -like "*.$n*") { return "$n.0" } } }
    if (Test-WordInstalled) { return '16.0' }
    return ''
}

# ------------------------------------------------------------------ the steps
# vistatype.iss: the [Files] font entries, RemoveLegacyLegibleFont, RemoveSupersededSansFaces.
function Install-Font {
    $os = [Environment]::OSVersion.Version
    if ($os.Major -lt 10 -or ($os.Major -eq 10 -and $os.Build -lt 17134)) {
        $script:Notes.Add('This version of Windows is too old for the VistaTypeLP Sans font, so it was not installed. Everything else works without it.')
        return
    }
    New-Folder $fontDir
    New-Key $fontsKey

    # Windows' own calls to load a font in this sign-in. Without them the registry values
    # still make Windows load it at the next sign-in.
    $gdi = $null
    if (-not $testing) {
        try {
            Add-Type -Namespace VistaType -Name FontApi -MemberDefinition @'
[DllImport("gdi32.dll", CharSet = CharSet.Unicode)]
public static extern int AddFontResourceW(string lpFileName);
[DllImport("gdi32.dll", CharSet = CharSet.Unicode)]
public static extern bool RemoveFontResourceW(string lpFileName);
[DllImport("user32.dll", CharSet = CharSet.Unicode)]
public static extern System.IntPtr SendMessageTimeoutW(System.IntPtr hWnd, uint Msg, System.IntPtr wParam,
    System.IntPtr lParam, uint fuFlags, uint uTimeout, out System.IntPtr lpdwResult);
'@
            $gdi = [VistaType.FontApi]
        } catch { Write-Step "Windows' font calls are not available: $($_.Exception.Message)" }
    }

    Get-ChildItem -LiteralPath $fontDir -Filter 'VistaTypeLPSans-*.vtold-*' -File | ForEach-Object { Remove-Quietly $_.FullName }

    $notLoaded = $false
    foreach ($f in $faces.Keys) {
        $src = Join-Path $filesDir $f; $dest = Join-Path $fontDir $f; $old = ''
        $registered = [string](Get-Item -LiteralPath $fontsKey).GetValue($faces[$f])
        if ($registered -eq $dest -and (Test-Same $src $dest)) { Write-Step "Already installed: $f"; continue }
        try {
            if (Test-Path -LiteralPath $dest) {
                # A font Windows has loaded cannot be overwritten, but it can be renamed
                # (measured on the build box, 11/16/2026).
                if ($gdi) { [void]$gdi::RemoveFontResourceW($dest) }
                $old = "$($dest.Substring(0, $dest.Length - 4)).vtold-$(Get-Date -Format 'yyyyMMddHHmmss')"
                Move-Item -LiteralPath $dest -Destination $old -Force
            }
            Install-File $f $dest
            New-ItemProperty -LiteralPath $fontsKey -Name $faces[$f] -Value $dest -PropertyType String -Force | Out-Null
            if (-not $gdi -or $gdi::AddFontResourceW($dest) -le 0) { $notLoaded = $true }
        } catch {
            if ($old -and (Test-Path -LiteralPath $old)) {
                try { Move-Item -LiteralPath $old -Destination $dest -Force } catch { Write-Step "The older $f is still at $old" }
                $old = ''
            }
            throw
        }
        if ($old) { Remove-Quietly $old }
    }
    foreach ($l in $fontLicenses) { Install-File $l (Join-Path $licenseDir $l) }

    # VistaTypeLP Legible, dropped 8/20/2026: matched on the file a value points at, or its name.
    $retired = 0
    $key = Get-Item -LiteralPath $fontsKey
    foreach ($name in $key.GetValueNames()) {
        $data = ([string]$key.GetValue($name)).ToLower()
        $hit = $name.ToLower().Contains('vistatypelp legible')
        foreach ($f in $legible) { if ($data.Contains($f.ToLower())) { $hit = $true } }
        if ($hit) { Remove-ItemProperty -LiteralPath $fontsKey -Name $name; $retired++; Write-Step "Unregistered $name" }
    }
    foreach ($f in $legible) { Remove-Quietly (Join-Path $fontDir $f) }
    $left = @($legible | Where-Object { Test-Path -LiteralPath (Join-Path $fontDir $_) }).Count
    if ($left -eq 0 -and $retired -gt 0) { Remove-Quietly (Join-Path $env:APPDATA 'VistaType LP Fonts') }

    # Stray older copies of VistaTypeLP Sans, only now that the four values point at our four files.
    $strays = @(Get-ChildItem -LiteralPath $fontDir -Filter 'VistaTypeLPSans-*.ttf' -File |
                Where-Object { @($faces.Keys) -notcontains $_.Name })
    foreach ($s in $strays) {
        $key = Get-Item -LiteralPath $fontsKey
        foreach ($name in $key.GetValueNames()) {
            if (([string]$key.GetValue($name)).ToLower().Contains($s.Name.ToLower())) { Remove-ItemProperty -LiteralPath $fontsKey -Name $name }
        }
        Remove-Quietly $s.FullName
    }

    if ($gdi) {
        $r = [IntPtr]::Zero      # tell running programs: WM_FONTCHANGE to every window, 5 seconds
        [void]$gdi::SendMessageTimeoutW([IntPtr]0xFFFF, 0x001D, [IntPtr]::Zero, [IntPtr]::Zero, 2, 5000, [ref]$r)
    }
    if ($notLoaded -and -not $testing) {
        $script:Notes.Add('Sign out of Windows and back in before you use the VistaTypeLP Sans font.')
    }
}

# vistatype.iss: [Files], [InstallDelete], and the trusted location in CurStepChanged.
function Install-Macros([string]$ver) {
    Backup-Older $dotm 'LPandBRL.dotm' 'VistaType LP Add-in Backups'
    Install-File 'LPandBRL.dotm' $dotm
    foreach ($f in 'unins000.exe', 'unins000.dat') { Remove-Quietly (Join-Path $startupDir $f) }
    New-Key $vtKey
    if ($ver) {
        $tl = "$software\Microsoft\Office\$ver\Word\Security\Trusted Locations"
        $mine = "$tl\VistaTypeStartup"
        New-Key $tl; New-Key $mine
        # Recorded so that an uninstall turns this off only if VistaType LP turned it on.
        if ((Get-Item -LiteralPath $tl).GetValue('AllowNetworkLocations') -ne 1) {
            New-ItemProperty -LiteralPath $vtKey -Name WeSetAllowNetworkLocations -Value '1' -PropertyType String -Force | Out-Null
        }
        New-ItemProperty -LiteralPath $tl    -Name AllowNetworkLocations -Value 1 -PropertyType DWord -Force | Out-Null
        New-ItemProperty -LiteralPath $mine  -Name Path            -Value "$startupDir\" -PropertyType String -Force | Out-Null
        New-ItemProperty -LiteralPath $mine  -Name Description     -Value 'VistaType LP STARTUP add-ins' -PropertyType String -Force | Out-Null
        New-ItemProperty -LiteralPath $mine  -Name AllowSubFolders -Value 1 -PropertyType DWord -Force | Out-Null
        New-ItemProperty -LiteralPath $vtKey -Name OfficeVersion   -Value $ver -PropertyType String -Force | Out-Null
        Write-Step "Trusted location set for Office $ver"
    }
    # EnableDisabledAddIn: only an entry naming lpandbrl.dotm, which is UTF-16 inside the value.
    foreach ($v in '16.0', '15.0', '14.0') {
        $di = "$software\Microsoft\Office\$v\Word\Resiliency\DisabledItems"
        if (-not (Test-Path -LiteralPath $di)) { continue }
        $key = Get-Item -LiteralPath $di
        foreach ($name in $key.GetValueNames()) {
            $b = $key.GetValue($name)
            if ($b -isnot [byte[]]) { continue }
            $text = [Text.Encoding]::ASCII.GetString([byte[]]@($b | Where-Object { $_ -ne 0 })).ToLower()
            if ($text.Contains('lpandbrl.dotm')) {
                Remove-ItemProperty -LiteralPath $di -Name $name
                Write-Step "Took LPandBRL.dotm off Word $v's Disabled Items list"
            }
        }
    }
}

function Install-Template([string]$ver) {
    Backup-Older $dotx 'LargePrintTemplate.dotx' 'VistaType LP Template Backups'
    Install-File 'LargePrintTemplate.dotx' $dotx
    Remove-Quietly (Join-Path $templateDir 'Large Print Templates')

    # VistaType LP looks in Word's own User templates folder. Setup.exe always uses the usual
    # one, and so does this; say so when Word has been told to look elsewhere.
    $g = "$software\Microsoft\Office\$ver\Common\General"
    if ($ver -and (Test-Path -LiteralPath $g)) {
        $moved = [string](Get-Item -LiteralPath $g).GetValue('UserTemplates')
        if ($moved -and $moved.TrimEnd('\') -ne $templateDir) {
            $script:Notes.Add("Word keeps its templates in a different folder on this computer. Copy LargePrintTemplate.dotx from`r`n$templateDir`r`nto`r`n$moved")
        }
    }
}

# How many VistaType LP buttons a Word.officeUI holds, on the toolbar ('qat') or ribbon ('tabs').
function Get-ButtonCount([string]$path, [string]$part) {
    $d = New-Object System.Xml.XmlDocument       # not Get-Content: see Read-Xml in Merge-Qat.ps1
    $s = [System.IO.File]::OpenRead($path)
    try { $d.Load($s) } finally { $s.Close() }
    $n = 0
    foreach ($c in $d.SelectNodes("//*[local-name()='$part']//*[@idQ]")) {
        $p = $c.GetAttribute('idQ').Split(':')[0]
        if ($d.DocumentElement.GetNamespaceOfPrefix($p) -like '*LPandBRL.dotm') { $n++ }
    }
    return $n
}

# vistatype.iss [Run]: ONE run of Merge-Qat.ps1, so its record for the uninstaller covers both
# the toolbar and the tabs.
function Install-ToolbarAndRibbon([string]$mode) {
    foreach ($f in $supportFiles) { Install-File $f (Join-Path $supportDir $f) }
    Write-Step "Toolbar choice: $mode"
    # Continue: under Stop, PowerShell 5.1 turns anything the child writes to its error stream
    # into an error here, and the checks below would never run.
    $ErrorActionPreference = 'Continue'
    $out = & $psExe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $supportDir 'Merge-Qat.ps1') `
               -Mode $mode -Tabs Install `
               -FullTemplate  (Join-Path $supportDir 'qat-template.officeUI') `
               -IconsTemplate (Join-Path $supportDir 'qat-icons-only.officeUI') `
               -TabsTemplate  (Join-Path $supportDir 'ribbon-tabs.officeUI') 2>&1 | ForEach-Object { "$_" }
    $code = $LASTEXITCODE
    $ErrorActionPreference = 'Stop'
    foreach ($line in $out) { Write-Step "  $line" }
    if ($code -ne 0) { throw "Merge-Qat.ps1 ended with code $code" }
    # Merge-Qat.ps1 logs a file it could not write as "!!" and still ends normally.
    $bad = @($out | Where-Object { $_ -match '^\s*!!' })
    if ($bad.Count -gt 0) { throw ($bad -join ' ').Trim() }
    foreach ($f in $officeUi) {
        if ((Get-ButtonCount $f 'tabs') -eq 0) { throw "no VistaType LP ribbon buttons in $f" }
        if ($mode -ne 'None' -and (Get-ButtonCount $f 'qat') -eq 0) { throw "no VistaType LP toolbar icons in $f" }
    }
}

# The choice to preselect: the one made last time, as Setup.exe does, or Replace. Clicking
# through an update must not replace a toolbar the user had asked to keep. Merge-Qat.ps1 records
# the choice whichever installer ran it; Setup.exe's own record is for installs older than that.
function Get-FirstChoice {
    foreach ($f in $officeUi) {
        if (-not (Test-Path -LiteralPath "$f.vtqatmanifest")) { continue }
        $line = @(Get-Content -LiteralPath "$f.vtqatmanifest" | Where-Object { $_ -match '^mode=(\w+)' })[0]
        if ($line -eq 'mode=Vista' -or $line -eq 'mode=None') { return $line.Substring(5) }
        if ($line -eq 'mode=Mine' -or $line -eq 'mode=Restore') { return 'Mine' }
    }
    $k = "$software\Microsoft\Windows\CurrentVersion\Uninstall\VistaType LP + Braille Macros_is1"
    if (-not (Test-Path -LiteralPath $k)) { return 'Vista' }
    $tasks = (Get-Item -LiteralPath $k).GetValue('Inno Setup: Selected Tasks')
    if ($null -eq $tasks) { return 'Vista' }
    # 'qat\mine' up to 12/26/2026, 'qatmine' since.
    if ($tasks -match 'qat\\?(mine|restore)') { return 'Mine' }
    if ($tasks -match 'qat\\?vista') { return 'Vista' }
    return 'None'
}

# ------------------------------------------------------------------ the install
function Stop-Install([string]$text) {
    $script:Log.Add("STOPPED: $text")
    Show-Message "$product was not installed" ($text + "`r`n`r`nNothing was changed.")
    exit 1
}

try {
    # With nothing on screen at first, a second double-click is easy to make.
    $mutex = New-Object System.Threading.Mutex($false, $(if ($testing) { "VistaTypeLPInstall-$PID" } else { 'VistaTypeLPInstall' }))
    $alone = $true
    try { $alone = $mutex.WaitOne(0) } catch [System.Threading.AbandonedMutexException] { }
    if (-not $alone) { Show-Message $product 'VistaType LP is already being installed. Wait for its message.'; exit 1 }

    # Before anything is changed: the files, then Word and Outlook, then locks (OfficeIsClear).
    $missing = @($allFiles | Where-Object { -not (Test-Path -LiteralPath (Join-Path $filesDir $_)) })
    if ($missing.Count -gt 0) {
        Stop-Install ("These files are missing from the `"VistaType LP files`" folder:`r`n`r`n    " + ($missing -join "`r`n    ") +
            "`r`n`r`nExtract the whole zip again, then run this again. If a file goes missing again, your antivirus may be removing it.")
    }

    $running = @(Get-RunningOffice)
    if ($running.Count -gt 0) {
        $verb = if ($running.Count -gt 1) { 'are' } else { 'is' }
        Stop-Install (($running -join ' and ') + " $verb still running.`r`n`r`nClose every Word and Outlook window and run this again.`r`n`r`n" +
            'If you have already closed them, one may still be running with no window on screen. Sign out of Windows and back in, then run this again.')
    }
    foreach ($f in $dotm, $dotx) {
        Restore-LockTest $f
        if (Test-InUse $f) {
            Stop-Install ("This file is being used by another program, so it cannot be replaced:`r`n`r`n$f`r`n`r`n" +
                'This is usually antivirus, a backup program, or Windows Search reading the file. Wait a moment and run this again, or restart the computer.')
        }
    }
    if (-not (Test-WordInstalled)) {
        if (-not (Show-YesNo $product ("Microsoft Word does not appear to be installed on this computer.`r`n`r`n" +
                'VistaType LP is an add-in for Word: on its own it does nothing. If Word is not installed, install it first and then run this again.' +
                "`r`n`r`nContinue anyway?"))) { exit 1 }
    }
    $ver = Get-OfficeVersion

    # One failure does not stop the others; each is reported at the end.
    try { Install-Font } catch { Add-Problem 'The VistaTypeLP Sans font could not be installed.' $_.Exception.Message }
    $macros = $false
    try { Install-Macros $ver; $macros = $true } catch { Add-Problem 'The VistaType LP macros could not be installed.' $_.Exception.Message }
    try { Install-Template $ver } catch { Add-Problem 'The large print template could not be installed.' $_.Exception.Message }

    # Last, the toolbar. Its icons and the ribbon tabs point into the add-in, so without the
    # add-in they would all be blank.
    if ($macros -or (Test-Path -LiteralPath $dotm)) {
        $canRestore = $false
        foreach ($f in $officeUi) {
            if ((Test-Path -LiteralPath "$f.vtqatbak") -and (Get-Item -LiteralPath "$f.vtqatbak").Length -gt 0) { $canRestore = $true }
        }
        $mode = Show-ToolbarQuestion $canRestore (Get-FirstChoice)
        if ($testing) { Write-Output "PRESELECTED: $(Get-FirstChoice)" }
        try {
            # Word reads the toolbar and ribbon only as it starts, and may have been opened since.
            for ($i = 1; @(Get-RunningOffice).Count -gt 0; $i++) {
                if ($i -gt 3) { throw 'Word or Outlook was opened during the installation and was not closed.' }
                Show-Message $product ((@(Get-RunningOffice) -join ' and ') + " was opened before the installation finished.`r`n`r`nClose every Word and Outlook window, then press Okay.")
            }
            Install-ToolbarAndRibbon $mode
        }
        catch { Add-Problem 'The ribbon tabs or the Quick Access Toolbar could not be set up.' $_.Exception.Message }
    } else {
        Add-Problem 'The ribbon tabs and the Quick Access Toolbar were not set up, because they need the macros.'
    }

    # Antivirus can take a file away seconds after it was copied.
    foreach ($pair in @(@('LPandBRL.dotm', $dotm), @('LargePrintTemplate.dotx', $dotx))) {
        if ($script:Problems.Count -eq 0 -and -not (Test-Same (Join-Path $filesDir $pair[0]) $pair[1])) {
            Add-Problem "$($pair[0]) was installed, and then something removed or changed it. This is usually antivirus: tell it to allow the file, then run this again."
        }
    }
} catch {
    Add-Problem 'The installation stopped before it was finished.' $_.Exception.Message
}

if ($script:Problems.Count -gt 0) {
    $saved = Save-Log
    Show-Message "$product was not fully installed" ("These parts did not install:`r`n`r`n    " +
        ($script:Problems -join "`r`n    ") + "`r`n`r`nRestart the computer and run this again before you open Word." + $saved)
    exit 1
}
$text = "$product was installed successfully.`r`n`r`n" +
        'The macros, the ribbon tabs and the template are ready to use now. Start Word and look for the VistaType LP and Braille Macros tabs.'
foreach ($n in $script:Notes) { $text += "`r`n`r`n$n" }
Show-Message $product $text
exit 0
