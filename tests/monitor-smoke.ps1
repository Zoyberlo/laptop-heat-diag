# Smoke test of the background monitor: 1.5 minutes of samples every 5 s, one report built into the outbox
# (nothing is sent, no update check), no sampling or report errors in the log. The weekly cooling test runs at once
# for 15 s (it stops early if someone uses the PC: then its row says so). Disk: writes per process, free space of the
# system drive, and the hourly SSD log (written a minute after the start, where smartctl reads a drive).
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$base = Join-Path ([IO.Path]::GetTempPath()) ('hd-monitor-smoke-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
try {
    # a cooling test result written by a version before the throttling columns: the new row must give it the new header
    New-Item -ItemType Directory -Path (Join-Path $base 'data') -Force | Out-Null
    [IO.File]::WriteAllText((Join-Path $base 'data\selftest.csv'), "Time,Sec,Status,Mode,W30,WLast,MHz,CpuC,CpuCMax,FanRpm,ZoneC,UnitsSec,Threads`r`n2026-12-10 14:05:00,180,ok,balanced,15,11.5,1900,84,85,4800,,1500,12`r`n", (New-Object Text.UTF8Encoding $true))
    $ps = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $p = Start-Process -FilePath $ps -Wait -PassThru -WindowStyle Hidden -ArgumentList (
        '-NoProfile -ExecutionPolicy Bypass -File "{0}" -BaseDir "{1}" -IntervalSec 5 -RunMinutes 1.5 -ReportEveryMinutes 1.2 -NoSend -NoUpdate -SelfTestNow -SelfTestSeconds 15' -f (Join-Path $root 'monitor.ps1'), $base)
    $log = Join-Path $base 'monitor.log'
    $logText = if (Test-Path -LiteralPath $log) { [IO.File]::ReadAllText($log) } else { '' }
    Write-Host '--- monitor.log'; Write-Host $logText
    $fail = @()
    if ($p.ExitCode -ne 0) { $fail += "monitor exit code $($p.ExitCode)" }
    if ($logText -notmatch 'started: pid') { $fail += 'the monitor did not start' }
    if ($logText -match 'sample failed|report failed|write failed|cooling test failed|urgent letters:|disk log failed|\s(devices|battery): ') { $fail += 'errors in monitor.log' }
    if ($logText -notmatch 'cooling test result: ') { $fail += 'no cooling test result in monitor.log' }
    $zip = @(Get-ChildItem -LiteralPath (Join-Path $base 'reports') -Recurse -Filter 'report-*.zip' -ErrorAction SilentlyContinue)
    if (-not $zip.Count) { $fail += 'no report zip was built' }
    $txt = @(Get-ChildItem -LiteralPath (Join-Path $base 'reports') -Recurse -Filter 'report-*.txt' -ErrorAction SilentlyContinue | Sort-Object LastWriteTime | Select-Object -Last 1)
    if ($txt.Count) {
        $report = [IO.File]::ReadAllText($txt[0].FullName)
        Write-Host '--- report (start)'; Write-Host ($report.Substring(0, [math]::Min(1500, $report.Length)))
        foreach ($need in 'ЗАГАЛОМ', 'Версія програми', 'ХТО НАВАНТАЖУВАВ ПРОЦЕСОР', 'ТЕСТ ОХОЛОДЖЕННЯ', 'ОБСЛУГОВУВАННЯ') { if (-not $report.Contains($need)) { $fail += "the report has no '$need'" } }
    } else { $fail += 'no report text' }
    $rows = @(Get-ChildItem -LiteralPath (Join-Path $base 'data') -Filter 'samples-*.csv' -ErrorAction SilentlyContinue | ForEach-Object { Import-Csv -LiteralPath $_.FullName })
    if ($rows.Count -lt 8) { $fail += "only $($rows.Count) samples in 1.5 min" }
    $free = @($rows | Where-Object { $_.SysFreeGB })
    if (-not $free.Count) { $fail += 'no free space of the system drive in the samples' } else { Write-Host ('free space: ' + $free[0].SysFreeGB + ' of ' + $free[0].SysSizeGB + ' GB') }
    if ($logText -match 'counters not available: [^\r\n]*\b(MemAvail|DiskWr|ProcCpu)\b') {
        # a PC whose counter registry is broken ("lodctr /R" repairs it): the report must say the data is incomplete
        Write-Host 'core counters missing on this PC: checking that the report says so'
        if ($txt.Count -and -not $report.Contains('Windows не віддає частину лічильників')) { $fail += 'core counters missing but the report does not say so' }
    } else {
        if (-not @($rows | Where-Object { $_.DiskWrMBs -ne '' -and $null -ne $_.DiskWrMBs }).Count) { $fail += 'no disk writes in the samples' }
        $ph = Get-ChildItem -LiteralPath (Join-Path $base 'data') -Filter 'procs-*.csv' | Select-Object -First 1
        if (-not $ph -or ([IO.File]::ReadAllLines($ph.FullName)[0] -notmatch ',WrMBs$')) { $fail += 'procs files have no WrMBs column' }
    }
    $dk = @(Get-ChildItem -LiteralPath (Join-Path $base 'data') -Filter 'disk-*.csv' -ErrorAction SilentlyContinue | ForEach-Object { Import-Csv -LiteralPath $_.FullName })
    if ($dk.Count) {
        foreach ($d in $dk) { Write-Host ('SSD log: ' + ($d.PSObject.Properties | ForEach-Object { $_.Name + '=' + $_.Value }) -join ' ') }
        if (@($dk | Where-Object { -not $_.Model -or -not $_.Serial }).Count) { $fail += 'SSD log rows without model or serial' }
        if ($txt.Count -and -not $report.Contains('ДИСКИ (запис, знос і вільне місце)')) { $fail += 'SSD log written but the report has no disk section' }
    } else { Write-Host 'no SSD log: smartctl reads no drive here' }
    # a missing file throws in Import-Csv whatever -ErrorAction says: PCs without a battery have no battery.csv
    $batFile = Join-Path $base 'data\battery.csv'
    $bat = @(if (Test-Path -LiteralPath $batFile) { Import-Csv -LiteralPath $batFile })
    if ($bat.Count) {
        Write-Host ('battery: ' + ($bat[0].PSObject.Properties | ForEach-Object { $_.Name + '=' + $_.Value }) -join ' ')
        if ($txt.Count -and -not $report.Contains('БАТАРЕЯ (знос)')) { $fail += 'battery.csv written but the report has no battery section' }
    } else { Write-Host 'no battery here' }
    if ($txt.Count -and -not $report.Contains('Усі підключені пристрої працюють без помилок') -and -not $report.Contains('ПРИСТРОЇ З ПОМИЛКАМИ')) { $fail += 'the report says nothing about devices' }
    $stFile = Join-Path $base 'data\selftest.csv'
    $st = @(if (Test-Path -LiteralPath $stFile) { Import-Csv -LiteralPath $stFile })
    if ($st.Count -lt 2 -or $st[-1].Status -notmatch '^(ok|aborted: user)$') { $fail += 'no cooling test row' } else { Write-Host ('cooling test: ' + ($st[-1].PSObject.Properties | ForEach-Object { $_.Name + '=' + $_.Value }) -join ' ') }
    if ((Test-Path -LiteralPath $stFile) -and ([IO.File]::ReadAllLines($stFile)[0] -notmatch ',PerfPct,LimitPct,PassivePct,Kpp37,CIdle,CLoad,WIdle,CPerW,CSrc,SpreadC$')) { $fail += 'selftest.csv did not get the throttling and maintenance columns' }
    if ($st.Count -ge 2 -and $st[-1].Status -eq 'ok' -and -not $st[-1].PerfPct -and @($rows | Where-Object { $_.PerfPct }).Count) { $fail += 'cooling test row without PerfPct' }
    if (-not (Test-Path -LiteralPath (Join-Path $base 'data\README.md'))) { $fail += 'no README.md in the data folder' }
    if ($zip.Count) {
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $za = [IO.Compression.ZipFile]::OpenRead($zip[0].FullName)
        try { if (-not @($za.Entries | Where-Object { $_.FullName -eq 'README.md' }).Count) { $fail += 'no README.md in the report zip' } } finally { $za.Dispose() }
    }
    $oo = @(Get-ChildItem -LiteralPath (Join-Path $base 'data') -Filter 'oneoff-2*.csv' | ForEach-Object { Import-Csv -LiteralPath $_.FullName } | Where-Object { $_.Phase -eq 'selftest' })
    if (-not $oo.Count) { $fail += 'the cooling test is not in the one-off phases' }
    if ($fail.Count) { $fail | ForEach-Object { Write-Host ('FAIL ' + $_) }; exit 1 }
    "monitor smoke test passed: $($rows.Count) samples, report $($zip[0].Name)"
} finally {
    Remove-Item -LiteralPath $base -Recurse -Force -ErrorAction SilentlyContinue
}
