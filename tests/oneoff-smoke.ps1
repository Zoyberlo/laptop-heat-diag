# Smoke test of the one-off check without admin rights, stress test, Defender scan or energy report:
# it must finish and write its summary. USERPROFILE points to a scratch folder so the phases it records
# never land in a real monitor's data.
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$tmp = Join-Path ([IO.Path]::GetTempPath()) ('hd-oneoff-smoke-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
New-Item -ItemType Directory -Force -Path (Join-Path $tmp 'profile\HeatDiagMonitor\data'), (Join-Path $tmp 'profile\AppData\Local'), (Join-Path $tmp 'profile\AppData\Roaming'), (Join-Path $tmp 'out') | Out-Null
try {
    $psi = New-Object Diagnostics.ProcessStartInfo (Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe')
    $psi.Arguments = '-NoProfile -ExecutionPolicy Bypass -File "{0}" -NoElevate -NoPause -Minutes 0.3 -NoStress -NoScan -SkipEnergy -OutDir "{1}"' -f (Join-Path $root 'heat-diag.ps1'), (Join-Path $tmp 'out')
    $psi.UseShellExecute = $false; $psi.CreateNoWindow = $true; $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true
    $psi.EnvironmentVariables['USERPROFILE'] = Join-Path $tmp 'profile'
    # with a made-up profile Windows cannot resolve LocalAppData: PowerShell would then put its module cache into the
    # current folder (the repository)
    $psi.EnvironmentVariables['LOCALAPPDATA'] = Join-Path $tmp 'profile\AppData\Local'
    $psi.EnvironmentVariables['APPDATA'] = Join-Path $tmp 'profile\AppData\Roaming'
    $psi.WorkingDirectory = $tmp
    $p = [Diagnostics.Process]::Start($psi)
    $errTask = $p.StandardError.ReadToEndAsync()
    $out = $p.StandardOutput.ReadToEnd()
    $p.WaitForExit()
    $err = $errTask.Result
    $fail = @()
    if ($p.ExitCode -ne 0) { $fail += "exit code $($p.ExitCode)" }
    if ($err.Trim()) { Write-Host '--- stderr'; Write-Host $err; $fail += 'errors on stderr' }
    $sum = @(Get-ChildItem -LiteralPath (Join-Path $tmp 'out') -Recurse -Filter 'summary.txt' -ErrorAction SilentlyContinue)
    if (-not $sum.Count) { Write-Host $out; $fail += 'no summary.txt' }
    else {
        $s = [IO.File]::ReadAllText($sum[0].FullName)
        Write-Host '--- summary (start)'; Write-Host ($s.Substring(0, [math]::Min(2000, $s.Length)))
        foreach ($need in 'Smart App Control', 'Windows', 'Хто писав на диск') { if (-not $s.Contains($need)) { $fail += "the summary has no '$need'" } }
        # the security part: what the checks for trojans say about this machine. A clean GitHub runner must have no threat.
        $new = 'Заборона запуску', 'Закрита папка', 'Блокування антивіруса', 'Прихована програма', 'Чужий доступ', 'Обмеження Windows', 'Не встановилося', 'Користувачі Windows'
        $sf = Join-Path $sum[0].DirectoryName 'security_findings.csv'
        $sec = @(if (Test-Path -LiteralPath $sf) { Import-Csv -LiteralPath $sf })
        Write-Host '--- security findings of the checks for trojans'
        if ($env:GITHUB_ACTIONS) {
            foreach ($x in @($sec | Where-Object { $_.Category -in $new -or $_.Severity -eq 'high' })) { Write-Host ('[{0}] {1} | {2} | {3}' -f $x.Severity, $x.Category, $x.Item, $x.Detail) }
            if (@($sec | Where-Object { $_.Category -in $new -and $_.Severity -eq 'high' }).Count) { $fail += 'a false alarm on a clean machine' }
        }
        if (-not $s.Contains('Перелік перевірок безпеки: ')) { $fail += 'the summary has no number of the list of checks' }
        foreach ($x in 'Користувачі Windows', 'Група адміністраторів') { if ($s -match ("(?m)^$x" + ': ')) { $fail += "the list of users was not read: $x" } }
        $ps = Join-Path $sum[0].DirectoryName 'processes_summary.csv'
        if ((Test-Path -LiteralPath $ps) -and ([IO.File]::ReadAllLines($ps)[0] -notmatch 'AvgWrMBs')) { $fail += 'processes_summary.csv has no AvgWrMBs' }
    }
    $phases = @(Get-ChildItem -LiteralPath (Join-Path $tmp 'profile\HeatDiagMonitor\data') -Filter 'oneoff-*.csv' -ErrorAction SilentlyContinue)
    if (-not $phases.Count) { $fail += 'the one-off phases were not recorded' }
    # the "running" marker for the monitor: the planned end first, then the real end, which is already past
    $act = @(Import-Csv -LiteralPath (Join-Path $tmp 'profile\HeatDiagMonitor\data\oneoff-active.csv') -ErrorAction SilentlyContinue)
    if ($act.Count -ne 2 -or $act[0].Run -ne $act[1].Run -or [string]::CompareOrdinal([string]$act[1].End, (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')) -gt 0 -or
        [string]::CompareOrdinal([string]$act[0].End, [string]$act[1].End) -le 0) { $fail += 'oneoff-active.csv: expected a planned and a real end' }
    $n1006 = @(Get-WinEvent -FilterHashtable @{ LogName = 'Microsoft-Windows-Partition/Diagnostic'; Id = 1006; StartTime = (Get-Date).AddDays(-60) } -MaxEvents 1 -ErrorAction SilentlyContinue).Count
    if ($n1006 -and -not (Test-Path -LiteralPath (Join-Path $sum[0].DirectoryName 'disks_history.csv'))) { $fail += 'no disks_history.csv' }
    if ($sum.Count -and -not (Test-Path -LiteralPath (Join-Path $sum[0].DirectoryName 'README.md'))) { $fail += 'no README.md (what the files mean) in the one-off archive' }
    if ($fail.Count) { $fail | ForEach-Object { Write-Host ('FAIL ' + $_) }; exit 1 }
    'one-off smoke test passed'
} finally {
    Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
}
