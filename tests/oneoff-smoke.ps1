# Smoke test of the one-off check without admin rights, stress test, Defender scan or energy report:
# it must finish and write its summary. USERPROFILE points to a scratch folder so the phases it records
# never land in a real monitor's data.
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$tmp = Join-Path ([IO.Path]::GetTempPath()) ('hd-oneoff-smoke-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
New-Item -ItemType Directory -Force -Path (Join-Path $tmp 'profile\HeatDiagMonitor\data'), (Join-Path $tmp 'out') | Out-Null
try {
    $psi = New-Object Diagnostics.ProcessStartInfo (Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe')
    $psi.Arguments = '-NoProfile -ExecutionPolicy Bypass -File "{0}" -NoElevate -NoPause -Minutes 0.3 -NoStress -NoScan -SkipEnergy -OutDir "{1}"' -f (Join-Path $root 'heat-diag.ps1'), (Join-Path $tmp 'out')
    $psi.UseShellExecute = $false; $psi.CreateNoWindow = $true; $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true
    $psi.EnvironmentVariables['USERPROFILE'] = Join-Path $tmp 'profile'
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
        foreach ($need in 'Smart App Control', 'Windows') { if (-not $s.Contains($need)) { $fail += "the summary has no '$need'" } }
    }
    $phases = @(Get-ChildItem -LiteralPath (Join-Path $tmp 'profile\HeatDiagMonitor\data') -Filter 'oneoff-*.csv' -ErrorAction SilentlyContinue)
    if (-not $phases.Count) { $fail += 'the one-off phases were not recorded' }
    if ($fail.Count) { $fail | ForEach-Object { Write-Host ('FAIL ' + $_) }; exit 1 }
    'one-off smoke test passed'
} finally {
    Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
}
