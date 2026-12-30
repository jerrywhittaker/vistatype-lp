<#
.SYNOPSIS
    Sign a file with the Certum card, from a build that is being driven over SSH.

.DESCRIPTION
    Used by `make installer-signed` and `make font-installer-signed` (12/30/2026). Inno Setup calls
    it for the uninstaller and the Setup.exe; the Makefile calls it for the install scripts and the .dotm.

    The card cannot be used from an SSH session at all: Windows refuses access to it, and the PIN
    window would have no desktop to open on. So the signing runs as a scheduled task in the desktop
    session of whoever is signed in to the build box, and this script waits for it.

    It never sees the PIN. The PIN is typed into Windows' own window on the build box, once for each
    signing run: three for a .dotm (Word wants three signature formats) and one for anything else.

    It NEVER retries. Too many wrong PINs lock the card, so a failure stops the build and a person
    decides what happens next. For the same reason the .iss files set SignToolRetryCount=0.

.PARAMETER Target
    The file to sign. Several can be named with ; between them, as long as none is a .dotm. They are
    handed to signtool together, so that one PIN should do for all of them.

.PARAMETER CheckOnly
    Sign nothing: see that the tools, the certificate and the card are all there, and that somebody
    is signed in at an unlocked desktop. No PIN is asked for.
#>
param(
    [Parameter(Mandatory = $true)][string]$Thumbprint,
    [Parameter(Mandatory = $true)][string]$SignTool,
    [string]$Target,
    [string]$OffSignDir = 'C:\vt-signing\officesips-x64',
    [string]$TimestampUrl = 'http://time.certum.pl',
    [int]$TimeoutSeconds = 600,
    [switch]$CheckOnly
)
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'

function Fail([string]$Message) {
    Write-Host "ERROR: $Message"
    exit 1
}

# Run a batch file in the signed-in user's desktop session. Returns its output and exit code.
function Invoke-OnDesktop([string[]]$Lines, [string]$Title, [int]$Seconds) {
    $id = [guid]::NewGuid().ToString('N')
    $work = Join-Path $env:TEMP "vt-sign-$id"
    $task = "VT-Sign-$id"
    New-Item -ItemType Directory -Path $work | Out-Null
    $started = Join-Path $work 'started.txt'
    $done = Join-Path $work 'done.txt'
    $out = Join-Path $work 'out.txt'
    try {
        # The redirection comes FIRST: "echo 0> file" reads the 0 as part of it and writes nothing.
        # done.txt is written under another name and renamed, so it is never seen half written.
        $body = @('@echo off', "title $Title", "echo $Title", "echo started> `"$started`"") + $Lines +
                @("> `"$done.tmp`" echo %errorlevel%", "move /y `"$done.tmp`" `"$done`" > nul")
        $cmd = Join-Path $work 'run.cmd'
        Set-Content -LiteralPath $cmd -Encoding ASCII -Value ($body -replace '\{OUT\}', $out)
        $action = New-ScheduledTaskAction -Execute 'cmd.exe' -Argument "/c `"$cmd`""
        $who = New-ScheduledTaskPrincipal -UserId $env:USERNAME -LogonType Interactive
        Register-ScheduledTask -TaskName $task -Action $action -Principal $who -Force | Out-Null
        Start-ScheduledTask -TaskName $task
        $clock = [Diagnostics.Stopwatch]::StartNew()
        while (-not (Test-Path -LiteralPath $done)) {
            if ($clock.Elapsed.TotalSeconds -gt 20 -and -not (Test-Path -LiteralPath $started)) {
                Fail 'nothing started on the build box desktop. Sign in to Windows there and try again.'
            }
            if ($clock.Elapsed.TotalSeconds -gt $Seconds) {
                Stop-ScheduledTask -TaskName $task -ErrorAction SilentlyContinue
                Fail "gave up after $Seconds seconds waiting for: $Title"
            }
            Start-Sleep -Milliseconds 500
        }
        $text = if (Test-Path -LiteralPath $out) { (Get-Content -LiteralPath $out) -join "`r`n" } else { '' }
        return @{ Code = [int](Get-Content -LiteralPath $done -First 1).Trim(); Text = $text }
    }
    finally {
        Unregister-ScheduledTask -TaskName $task -Confirm:$false -ErrorAction SilentlyContinue
        Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
    }
}

try {
    $Thumbprint = ($Thumbprint -replace '\s', '').ToUpperInvariant()
    if ($Thumbprint -notmatch '^[0-9A-F]{40}$') { Fail 'WIN_SIGN_THUMBPRINT must be the 40-character thumbprint of the certificate.' }
    if (-not (Test-Path -LiteralPath $SignTool)) { Fail "signtool not found on the build box at $SignTool" }
    $SignTool = [IO.Path]::GetFullPath($SignTool)
    $offsign = Join-Path $OffSignDir 'offsign.bat'
    if (-not (Test-Path -LiteralPath $offsign)) { Fail "no $offsign on the build box. Run tools/windows/Setup-SigningTools.ps1 there." }

    $cert = Get-Item -LiteralPath "Cert:\CurrentUser\My\$Thumbprint" -ErrorAction SilentlyContinue
    if (-not $cert) { Fail "the signing certificate $Thumbprint is not in Windows on the build box. See docs/Code-Signing.md." }
    if ($cert.NotAfter -lt (Get-Date)) { Fail "the signing certificate expired on $($cert.NotAfter.ToString('M/d/yyyy'))." }
    # LogonUI is the lock screen. A PIN window cannot be seen, or answered, behind it.
    if (Get-Process LogonUI -ErrorAction SilentlyContinue) { Fail 'the build box is at the lock screen. Unlock it, so the PIN window can be seen, and try again.' }

    if ($CheckOnly) {
        $r = Invoke-OnDesktop @('certutil -silent -scinfo > "{OUT}" 2>&1') 'Checking the signing card - no PIN needed' 90
        if (($r.Text -replace '\s', '') -notmatch $Thumbprint) {
            Fail 'the signing card was not found. Put the Certum card in its reader, check the reader is connected to the build box, and try again.'
        }
        Write-Host "Signing card found: $($cert.GetNameInfo('SimpleName', $false)), expires $($cert.NotAfter.ToString('M/d/yyyy'))."
        exit 0
    }

    if (-not $Target) { Fail 'no file was named to sign.' }
    $files = @($Target -split ';' | Where-Object { $_ } | ForEach-Object { [IO.Path]::GetFullPath($_) })
    foreach ($f in $files) { if (-not (Test-Path -LiteralPath $f)) { Fail "nothing to sign at $f" } }
    $name = ($files | ForEach-Object { [IO.Path]::GetFileName($_) }) -join ', '
    $macros = @($files | Where-Object { [IO.Path]::GetExtension($_) -eq '.dotm' }).Count -gt 0
    if ($macros -and $files.Count -gt 1) { Fail 'a .dotm has to be signed on its own.' }
    $sign = "sign /sha1 $Thumbprint /fd SHA256 /tr $TimestampUrl /td SHA256"

    if ($macros) {
        # offsign.bat clears any old signature, then signs and verifies three times. Its first
        # argument is signtool's FOLDER and must end in a backslash.
        $folder = [IO.Path]::GetDirectoryName($SignTool) + '\'
        $lines = @("cd /d `"$OffSignDir`"", "call offsign.bat `"$folder`" `"$sign`" `"verify /pa`" `"$($files[0])`" > `"{OUT}`" 2>&1")
        $title = "Signing $name - type the card PIN each time it asks, 3 times"
    }
    else {
        $quoted = ($files | ForEach-Object { "`"$_`"" }) -join ' '
        $lines = @("`"$SignTool`" $sign $quoted > `"{OUT}`" 2>&1")
        $title = "Signing $name - type the card PIN when it asks"
    }
    Write-Host "Waiting for the card PIN on the build box: $title"
    $r = Invoke-OnDesktop $lines $title $TimeoutSeconds
    if ($r.Code -ne 0) {
        Write-Host $r.Text
        Fail "$name was NOT signed (exit $($r.Code)). It was not tried again, to protect the card's PIN attempts."
    }

    # Do not take the exit code's word for it.
    if ($macros) {
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $zip = [IO.Compression.ZipFile]::OpenRead($files[0])
        try { $parts = @($zip.Entries | Where-Object { $_.FullName -like 'word/vbaProjectSignature*.bin' }) } finally { $zip.Dispose() }
        if ($parts.Count -ne 3) { Write-Host $r.Text; Fail "$name carries $($parts.Count) macro signatures and Word wants 3." }
    }
    $ErrorActionPreference = 'Continue'
    foreach ($f in $files) {
        $one = [IO.Path]::GetFileName($f)
        $v = (& $SignTool verify /pa /v $f 2>&1 | Out-String)
        if ($LASTEXITCODE -ne 0) { Write-Host $v; Fail "$one is NOT validly signed." }
        if (($v -replace '\s', '') -notmatch $Thumbprint) { Write-Host $v; Fail "$one is signed, but not with the certificate asked for." }
        if ($v -notmatch 'The signature is timestamped') { Write-Host $v; Fail "$one is signed but NOT timestamped - it would stop being trusted when the certificate expires." }
        Write-Host "Signed, timestamped and verified: $one"
    }
    exit 0
}
catch { Fail "$_" }
