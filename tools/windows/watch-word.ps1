# watch-word.ps1 - issue #56 (Word dies with BEX64 c0000005 on a 2nd/3rd LP attach).
# Rewritten 11/25/2026 after the 20:09 and 20:13 crashes (Jerry approved the change).
# 12/4/2026 (Jerry approved, build-box cleanup): ONE MiniPlus dump per crash instead of two
# full ones, and arms only with >= 4 GB free. Brought into the repo the same day; until then
# the only copy was the one on the box. Installed BY HAND (no make target) to
# C:\Tools\ProcDump\, run by the logon task "VistaProcDump" (S4U as jerry, Highest).
#
# Attaches ProcDump to Jerry's interactive Word (console session only - never to a Word
# started over SSH by the build or test scripts) and writes a full dump at the FIRST
# first-chance access violation, before Office's own crash handler ends Word.
#
#   procdump64 -accepteula -mp -g -e 1 -f C0000005 -n 1 <pid> C:\CrashDumps
#
#   -mp  MiniPlus instead of Full (-ma). A full dump was about 1.2 GB and two per crash filled
#        C: (issue #58). ProcDump 12.02's own help warns that "CLR processes are dumped as
#        Full (-ma)" and Word loads clr.dll through SWIFT, so the dump may still come out full
#        size - check the size of the next one before relying on the saving.
#
#   -g   native debugger. Word hosts .NET (SWIFT loads clr.dll); without -g ProcDump never
#        saw the native C0000005 (measured 11/25/2026).
#   -n 1 the first first-chance AV only. On 11/25 the same AV repeated 10 times in 30-45 s
#        while Word was still alive; the first dump is the valuable one. (Was -n 2, the second
#        being the "Unhandled" pass of the same fault - one is enough.)
#
# Rules (each one fixes a measured fault of the 11/25 morning version):
#   * Dumps are never rotated or deleted while Word runs.
#   * Once ProcDump detaches from a Word with Word still running (dump count reached), it is
#     NOT re-attached to that Word. The watcher waits for that Word to exit.
#   * A session's dumps are the files named in its own ProcDump output. Dumps of any other
#     session are never touched.
#   * Word exit code non-zero (255 and 4 seen), or unknown: that session's dumps are renamed
#     *-CRASH-exit<N>.dmp and kept. Exit code 0: that session's dumps are deleted - UNLESS
#     Windows logged a crash for that Word (Application log, Event 1000, WINWORD, same
#     process id), in which case they are kept as *-CRASH-exit0-event1000.dmp. 12/8/2026
#     (Jerry, "fix the watcher script"): on 12/4 13:30 Word crashed (Event 1000, BEX64
#     c0000005) 20 s after starting, the exit code still read 0, and the one dump of it was
#     deleted. The exit code alone cannot be trusted to say "ended normally".
#   * Free-space guard at attach: >= 4 GB free arms it; under 4 GB it refuses to arm and says
#     so in the log (once per Word), checking again every 30 s. A full dump was about 1.2 GB.
#   * Old dumps are cleared by the daily task "VistaBoxCleanup" (Clean-BuildBox.ps1): kept
#     *-CRASH-*.dmp files in C:\CrashDumps go after 14 days - copy one off to keep it longer.
#   * Never attaches while another ProcDump is already attached to that Word.
#
# Full ProcDump output goes into the log under a header per Word session.
# Log: C:\Tools\ProcDump\watch.log
$ErrorActionPreference = 'Continue'
$ProcDump    = 'C:\Tools\ProcDump\procdump64.exe'
$DumpDir     = 'C:\CrashDumps'
$Log         = 'C:\Tools\ProcDump\watch.log'
$OutDir      = 'C:\Tools\ProcDump\sessions'
$DumpType    = '-mp'
$DumpCount   = 1
$MinFreeGB   = 4

New-Item -ItemType Directory -Force $DumpDir, $OutDir | Out-Null

function Write-Log([string]$msg) {
    Add-Content -Path $Log -Value ("{0}  {1}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $msg)
}

function Get-FreeGB { [math]::Round((Get-PSDrive C).Free / 1GB, 1) }

function Get-ConsoleSessionId {
    # The session owning explorer.exe for this user is the interactive desktop.
    $e = Get-Process explorer -ErrorAction SilentlyContinue | Where-Object { $_.SessionId -ne 0 } | Select-Object -First 1
    if ($e) { return $e.SessionId } else { return $null }
}

function Test-OtherProcDumpOn([int]$wpid) {
    $p = @(Get-CimInstance Win32_Process -Filter "Name='procdump64.exe'" -ErrorAction SilentlyContinue |
           Where-Object { $_.CommandLine -match "\s$wpid\s" })
    return ($p.Count -gt 0)
}

function Read-Output([string]$path) {
    # ProcDump writes UTF-16 when redirected; decode it, else read it as plain text.
    if (-not (Test-Path $path)) { return @() }
    $b = [IO.File]::ReadAllBytes($path)
    if ($b.Length -gt 1 -and ($b | Select-Object -First 200 | Where-Object { $_ -eq 0 }).Count -gt 20) {
        $t = [Text.Encoding]::Unicode.GetString($b)
    } else { $t = [Text.Encoding]::Default.GetString($b) }
    @(($t -replace "`0", '') -split "`r?`n" | Where-Object { $_ -match '\S' })
}

function Get-SessionDumps([string[]]$lines) {
    # Files this ProcDump run itself reported writing.
    $names = @()
    foreach ($l in $lines) {
        if ($l -match 'Dump \d+ initiated:\s*(.+\.dmp)\s*$') { $names += $Matches[1].Trim() }
    }
    @($names | Select-Object -Unique | Where-Object { Test-Path $_ } | ForEach-Object { Get-Item $_ })
}

# True if Windows logged a crash (Event 1000, "Application Error") for this Word process
# since it started. Event 1000 is written by Windows Error Reporting as the process dies,
# so it is the record Event Viewer shows; the message carries the process id in hex.
function Test-WindowsSawCrash([int]$wpid, [datetime]$since) {
    $hex = '0x{0:x}' -f $wpid
    for ($try = 0; $try -lt 4; $try++) {
        $ev = @(Get-WinEvent -FilterHashtable @{ LogName = 'Application'; Id = 1000; StartTime = $since.AddSeconds(-5) } -ErrorAction SilentlyContinue |
                Where-Object { $_.Message -match 'WINWORD\.EXE' -and $_.Message -match ('process id: ' + $hex + '(\s|$)') })
        if ($ev.Count -gt 0) { return $true }
        Start-Sleep -Seconds 5   # give Windows Error Reporting time to write the event
    }
    return $false
}

function Get-ExitCode($proc, [string[]]$lines) {
    $l = $lines | Where-Object { $_ -match 'Exit Code 0x([0-9A-Fa-f]+)' } | Select-Object -Last 1
    if ($l -match 'Exit Code 0x([0-9A-Fa-f]+)') { return [Convert]::ToInt64($Matches[1], 16) }
    try { if ($proc.HasExited) { return [int64]$proc.ExitCode } } catch { }
    return $null
}

Write-Log "watcher started (pid $PID) - rules: first AV kept, $DumpType -n $DumpCount, no re-attach to the same Word, arm only at >= $MinFreeGB GB free"
$done     = @{}   # Word pids finished with: never attach again
$refused  = @{}   # Word pids already logged as refused for space
$failures = @{}   # attach failures per pid

while ($true) {
    $sid = Get-ConsoleSessionId
    $word = $null
    if ($sid) {
        $word = Get-Process WINWORD -ErrorAction SilentlyContinue |
                Where-Object { $_.SessionId -eq $sid -and -not $done.ContainsKey($_.Id) } |
                Sort-Object StartTime | Select-Object -First 1
    }
    if (-not $word) { Start-Sleep -Seconds 5; continue }
    $wpid = $word.Id
    $null = $word.Handle   # hold a handle so the exit code can be read after Word exits
    $wordStarted = $word.StartTime

    if (Test-OtherProcDumpOn $wpid) {
        if (-not $refused.ContainsKey("pd$wpid")) { Write-Log "another ProcDump is already attached to Word pid $wpid - not attaching, waiting"; $refused["pd$wpid"] = 1 }
        Start-Sleep -Seconds 5; continue
    }

    $freeGB = Get-FreeGB
    if ($freeGB -lt $MinFreeGB) {
        if (-not $refused.ContainsKey($wpid)) {
            $have = @(Get-ChildItem $DumpDir -Filter *.dmp -ErrorAction SilentlyContinue | ForEach-Object { "$($_.Name) ($([int]($_.Length / 1MB)) MB)" }) -join ', '
            Write-Log "REFUSING TO ARM for Word pid $wpid - only $freeGB GB free on C: (need $MinFreeGB GB). Dumps in ${DumpDir}: $have. Checking again every 30 s."
            $refused[$wpid] = 1
        }
        Start-Sleep -Seconds 30; continue
    }

    $start = Get-Date
    $out   = Join-Path $OutDir ("word-{0}-{1:yyyyMMdd-HHmmss}.txt" -f $wpid, $start)
    $pdArgs = "-accepteula $DumpType -g -e 1 -f C0000005 -n $DumpCount $wpid $DumpDir"
    $kept = @(Get-ChildItem $DumpDir -Filter *.dmp -ErrorAction SilentlyContinue).Count
    Write-Log "==== Word session: pid $wpid, session $sid, started $($word.StartTime) (free $freeGB GB, dumps already in folder $kept) ===="
    Write-Log "attach: procdump64 $pdArgs"
    $pd = Start-Process -FilePath $ProcDump -ArgumentList $pdArgs -RedirectStandardOutput $out `
          -RedirectStandardError "$out.err" -WindowStyle Hidden -PassThru
    $pd.WaitForExit()

    $lines = @(Read-Output $out) + @(Read-Output "$out.err")
    foreach ($l in $lines) { Add-Content -Path $Log -Value ("    | " + $l) }
    Remove-Item $out, "$out.err" -Force -ErrorAction SilentlyContinue
    $mine = @(Get-SessionDumps $lines)

    if (-not $word.HasExited) {
        if ($mine.Count -eq 0 -and -not ($lines -match 'Dump count reached')) {
            # Attach failed (no dump, Word alive). Retry a few times, then leave this Word alone.
            $failures[$wpid] = 1 + [int]$failures[$wpid]
            Write-Log "procdump ended (code $($pd.ExitCode)) without a dump, Word pid $wpid still running - attach failure $($failures[$wpid]) of 3"
            if ($failures[$wpid] -ge 3) { Write-Log "giving up on Word pid $wpid"; $done[$wpid] = 1 }
            Start-Sleep -Seconds 10; continue
        }
        Write-Log "ProcDump detached after $($mine.Count) dump(s): $(($mine | ForEach-Object Name) -join ', '). NOT re-attaching to Word pid $wpid; waiting for it to exit."
        $word.WaitForExit()
    }
    $done[$wpid] = 1

    $code = Get-ExitCode $word $lines
    if ($code -eq 0 -and $mine.Count -gt 0 -and (Test-WindowsSawCrash $wpid $wordStarted)) {
        foreach ($d in $mine) {
            $new = $d.BaseName + "-CRASH-exit0-event1000.dmp"
            Rename-Item $d.FullName $new
            Write-Log "CRASH: Word pid $wpid exit code read 0 but Windows logged a crash (Event 1000); kept $new ($([int]($d.Length / 1MB)) MB)"
        }
    } elseif ($code -eq 0) {
        foreach ($d in $mine) { Remove-Item $d.FullName -Force -ErrorAction SilentlyContinue; Write-Log "Word ended normally (exit 0) - deleted this session's dump $($d.Name)" }
    } else {
        $tag = if ($null -eq $code) { 'unknown' } else { "$code" }
        if ($mine.Count -gt 0) {
            foreach ($d in $mine) {
                $new = $d.BaseName + "-CRASH-exit$tag.dmp"
                Rename-Item $d.FullName $new
                Write-Log "CRASH: Word pid $wpid exited with code $tag; kept $new ($([int]($d.Length / 1MB)) MB)"
            }
        } else {
            Write-Log "CRASH: Word pid $wpid exited with code $tag and NO dump was written"
        }
    }
    Write-Log "==== end of Word session pid $wpid (exit code $code, free $(Get-FreeGB) GB) ===="
    Start-Sleep -Seconds 3
}
