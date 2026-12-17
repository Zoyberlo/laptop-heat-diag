# Smoke test of the background monitor: 1.5 minutes of samples every 5 s, one report built into the outbox
# (nothing is sent, no update check), no sampling or report errors in the log. The weekly cooling test runs at once
# for 15 s (it stops early if someone uses the PC: then its row says so).
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$base = Join-Path ([IO.Path]::GetTempPath()) ('hd-monitor-smoke-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
try {
    $ps = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $p = Start-Process -FilePath $ps -Wait -PassThru -WindowStyle Hidden -ArgumentList (
        '-NoProfile -ExecutionPolicy Bypass -File "{0}" -BaseDir "{1}" -IntervalSec 5 -RunMinutes 1.5 -ReportEveryMinutes 1.2 -NoSend -NoUpdate -SelfTestNow -SelfTestSeconds 15' -f (Join-Path $root 'monitor.ps1'), $base)
    $log = Join-Path $base 'monitor.log'
    $logText = if (Test-Path -LiteralPath $log) { [IO.File]::ReadAllText($log) } else { '' }
    Write-Host '--- monitor.log'; Write-Host $logText
    $fail = @()
    if ($p.ExitCode -ne 0) { $fail += "monitor exit code $($p.ExitCode)" }
    if ($logText -notmatch 'started: pid') { $fail += 'the monitor did not start' }
    if ($logText -match 'sample failed|report failed|write failed|cooling test failed|urgent letters:') { $fail += 'errors in monitor.log' }
    if ($logText -notmatch 'cooling test result: ') { $fail += 'no cooling test result in monitor.log' }
    $zip = @(Get-ChildItem -LiteralPath (Join-Path $base 'reports') -Recurse -Filter 'report-*.zip' -ErrorAction SilentlyContinue)
    if (-not $zip.Count) { $fail += 'no report zip was built' }
    $txt = @(Get-ChildItem -LiteralPath (Join-Path $base 'reports') -Recurse -Filter 'report-*.txt' -ErrorAction SilentlyContinue | Sort-Object LastWriteTime | Select-Object -Last 1)
    if ($txt.Count) {
        $report = [IO.File]::ReadAllText($txt[0].FullName)
        Write-Host '--- report (start)'; Write-Host ($report.Substring(0, [math]::Min(1500, $report.Length)))
        foreach ($need in 'ЗАГАЛОМ', 'Версія програми', 'ХТО НАВАНТАЖУВАВ ПРОЦЕСОР', 'ТЕСТ ОХОЛОДЖЕННЯ') { if (-not $report.Contains($need)) { $fail += "the report has no '$need'" } }
    } else { $fail += 'no report text' }
    $rows = @(Get-ChildItem -LiteralPath (Join-Path $base 'data') -Filter 'samples-*.csv' -ErrorAction SilentlyContinue | ForEach-Object { Import-Csv -LiteralPath $_.FullName })
    if ($rows.Count -lt 8) { $fail += "only $($rows.Count) samples in 1.5 min" }
    $st = @(Import-Csv -LiteralPath (Join-Path $base 'data\selftest.csv') -ErrorAction SilentlyContinue)
    if (-not $st.Count -or $st[0].Status -notmatch '^(ok|aborted: user)$') { $fail += 'no cooling test row' } else { Write-Host ('cooling test: ' + ($st[0].PSObject.Properties | ForEach-Object { $_.Name + '=' + $_.Value }) -join ' ') }
    $oo = @(Get-ChildItem -LiteralPath (Join-Path $base 'data') -Filter 'oneoff-2*.csv' | ForEach-Object { Import-Csv -LiteralPath $_.FullName } | Where-Object { $_.Phase -eq 'selftest' })
    if (-not $oo.Count) { $fail += 'the cooling test is not in the one-off phases' }
    if ($fail.Count) { $fail | ForEach-Object { Write-Host ('FAIL ' + $_) }; exit 1 }
    "monitor smoke test passed: $($rows.Count) samples, report $($zip[0].Name)"
} finally {
    Remove-Item -LiteralPath $base -Recurse -Force -ErrorAction SilentlyContinue
}
