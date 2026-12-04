# Clean-BuildBox.ps1 - keeps C: on VistaBuild from filling up with leftovers. Added 12/4/2026
# (Jerry approved) after C: was down to 4 GB free: 4.8 GB of Word temp files (~WRF*.tmp) left
# by every headless Word the builds and tests start, 1.4 GB of VistaWatch captures, and old
# crash dumps. Installed BY HAND (no make target), like watch-word.ps1 and watch42.ps1, to
# C:\Tools\Cleanup\ - outside the build folder, whose tools/ is wiped before every build.
#
# Install:  scp tools/windows/Clean-BuildBox.ps1 vistabuild:C:/Temp/
#           ssh vistabuild "powershell -NoProfile -ExecutionPolicy Bypass -File C:\Temp\Clean-BuildBox.ps1 -Install"
#   (copies itself to C:\Tools\Cleanup\ and registers the task "VistaBoxCleanup": daily at
#    3:00 AM, or as soon as the box is up after that, and at every logon; as SYSTEM, so
#    nothing shows on the screen)
# Remove:   ... -File C:\Tools\Cleanup\Clean-BuildBox.ps1 -Remove   (the log stays)
# Run now:  Start-ScheduledTask VistaBoxCleanup, or run the script with no switch.
#
# Does NOTHING while any Word is running, in any session: a running Word owns its temp files,
# and ProcDump may be attached to it (killing ProcDump kills Word). Never touches Desktop or
# Documents. One line per run in C:\Tools\Cleanup\cleanup.log.
#
# What goes, when no Word is running:
#   * every file in INetCache\Content.Word, for SYSTEM (the SSH builds' Word) and for jerry
#   * files older than 2 days in C:\Windows\Temp, jerry's Temp and SYSTEM's Temp
#   * VistaWatch capture-* folders older than 14 days (issue #42 watcher)
#   * *.dmp older than 14 days in C:\CrashDumps (issue #56 watcher - copy a dump off to keep it)
#     and in jerry's AppData\Local\CrashDumps (Windows' own crash dumps)
param([switch]$Install, [switch]$Remove)

$TaskName = 'VistaBoxCleanup'
$Home_    = 'C:\Tools\Cleanup'
$Log      = Join-Path $Home_ 'cleanup.log'
$User     = 'C:\Users\jerry'
$SysLocal = 'C:\Windows\System32\config\systemprofile\AppData\Local'

if ($Remove) {
    Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false -ErrorAction SilentlyContinue
    "Removed the task $TaskName. The log stays in $Home_."
    return
}

if ($Install) {
    New-Item -ItemType Directory -Force -Path $Home_ | Out-Null
    $me = $MyInvocation.MyCommand.Path
    $dest = Join-Path $Home_ 'Clean-BuildBox.ps1'
    if ($me -ne $dest) { Copy-Item $me $dest -Force }
    $act  = New-ScheduledTaskAction -Execute 'powershell.exe' `
            -Argument "-NoProfile -NonInteractive -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$dest`""
    $trig = @((New-ScheduledTaskTrigger -Daily -At '3:00AM'), (New-ScheduledTaskTrigger -AtLogOn))
    $set  = New-ScheduledTaskSettingsSet -StartWhenAvailable -ExecutionTimeLimit (New-TimeSpan -Hours 1) `
            -MultipleInstances IgnoreNew -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries
    $prin = New-ScheduledTaskPrincipal -UserId 'SYSTEM' -LogonType ServiceAccount -RunLevel Highest
    Register-ScheduledTask -TaskName $TaskName -Action $act -Trigger $trig -Settings $set -Principal $prin -Force | Out-Null
    Get-ScheduledTask -TaskName $TaskName | Select-Object TaskName, State | Format-Table -AutoSize
    return
}

New-Item -ItemType Directory -Force -Path $Home_ | Out-Null
function Write-Log([string]$m) {
    Add-Content -Path $Log -Value ("{0}  {1}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $m)
    # Keep the log small: about 2,000 lines is years of daily runs.
    $lines = @(Get-Content $Log)
    if ($lines.Count -gt 2000) { Set-Content -Path $Log -Value ($lines | Select-Object -Last 2000) }
}
function Get-FreeGB { [math]::Round((Get-PSDrive C).Free / 1GB, 2) }

$word = @(Get-Process WINWORD -ErrorAction SilentlyContinue)
if ($word.Count -gt 0) {
    Write-Log ("skipped - Word is running (pid {0}); free {1} GB" -f (($word.Id) -join ','), (Get-FreeGB))
    return
}

$before  = Get-FreeGB
$script:freed = [int64]0
$script:count = 0
$script:locked = 0
function Remove-These($items) {
    foreach ($i in @($items)) {
        if ($null -eq $i) { continue }
        $size = if ($i.PSIsContainer) {
            [int64](Get-ChildItem -LiteralPath $i.FullName -Recurse -Force -File -ErrorAction SilentlyContinue |
                    Measure-Object Length -Sum).Sum
        } else { [int64]$i.Length }
        try {
            Remove-Item -LiteralPath $i.FullName -Recurse -Force -ErrorAction Stop
            $script:freed += $size; $script:count++
        } catch { $script:locked++ }
    }
}

$twoDays      = (Get-Date).AddDays(-2)
$fourteenDays = (Get-Date).AddDays(-14)

foreach ($d in "$SysLocal\Microsoft\Windows\INetCache\Content.Word", "$User\AppData\Local\Microsoft\Windows\INetCache\Content.Word") {
    Remove-These (Get-ChildItem -LiteralPath $d -Force -File -ErrorAction SilentlyContinue)
}
foreach ($d in 'C:\Windows\Temp', "$User\AppData\Local\Temp", "$SysLocal\Temp") {
    Remove-These (Get-ChildItem -LiteralPath $d -Recurse -Force -File -ErrorAction SilentlyContinue |
                  Where-Object { $_.LastWriteTime -lt $twoDays })
}
Remove-These (Get-ChildItem -LiteralPath "$User\VistaWatch" -Directory -Filter 'capture-*' -ErrorAction SilentlyContinue |
              Where-Object { $_.LastWriteTime -lt $fourteenDays })
foreach ($d in 'C:\CrashDumps', "$User\AppData\Local\CrashDumps") {
    Remove-These (Get-ChildItem -LiteralPath $d -Force -File -Filter '*.dmp' -ErrorAction SilentlyContinue |
                  Where-Object { $_.LastWriteTime -lt $fourteenDays })
}

Write-Log ("freed {0:N2} GB ({1} items, {2} in use and skipped); free {3} GB -> {4} GB" -f
           ($script:freed / 1GB), $script:count, $script:locked, $before, (Get-FreeGB))
