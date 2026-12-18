#requires -Version 5.1
# End to end: the monitor reads a sensor file that says the CPU is at 101 °C with the fan standing still for over a
# minute and puts two urgent letters into its outbox (nothing is sent). A second run within 6 hours adds none.
# Only these two kinds are counted: a runner short of space on C: may add a 'space' letter, which is right.
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$base = Join-Path ([IO.Path]::GetTempPath()) ('hd-alerts-e2e-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
$data = Join-Path $base 'data'
New-Item -ItemType Directory -Force -Path $data | Out-Null
$inv = [Globalization.CultureInfo]::InvariantCulture
$bom = New-Object Text.UTF8Encoding $true
function Add-SensorRows([datetime]$From, [datetime]$To) {
    $p = Join-Path $data ('sensors-{0}.csv' -f (Get-Date).ToString('yyyy-MM-dd', $inv))
    if (-not (Test-Path -LiteralPath $p)) { [IO.File]::WriteAllText($p, "Time,CpuC,PkgW,CpuMHz,FanRpm,EcC,Limits`r`n", $bom) }
    $sb = New-Object Text.StringBuilder
    for ($t = $From; $t -le $To; $t = $t.AddSeconds(10)) { [void]$sb.Append(('{0},101,24.5,3100,0,,' -f $t.ToString('yyyy-MM-dd HH:mm:ss', $inv))).Append("`r`n") }
    [IO.File]::AppendAllText($p, $sb.ToString(), $bom)
}
function Invoke-Monitor([double]$Minutes) {
    $ps = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $p = Start-Process -FilePath $ps -PassThru -WindowStyle Hidden -ArgumentList (
        '-NoProfile -ExecutionPolicy Bypass -File "{0}" -BaseDir "{1}" -IntervalSec 5 -RunMinutes {2} -NoSend -NoUpdate' -f (Join-Path $root 'monitor.ps1'), $base, $Minutes.ToString($inv))
    # the elevated logger writes a row every 10 s: keep doing that while the monitor runs
    $last = Get-Date
    while (-not $p.HasExited) {
        Start-Sleep -Seconds 2
        $now = Get-Date
        if (($now - $last).TotalSeconds -ge 10) { Add-SensorRows $last.AddSeconds(10) $now; $last = $now }
    }
    $p.ExitCode
}
try {
    $now = Get-Date
    Add-SensorRows $now.AddSeconds(-90) $now
    $code = Invoke-Monitor 0.5
    $log = [IO.File]::ReadAllText((Join-Path $base 'monitor.log'))
    Write-Host '--- monitor.log'; Write-Host $log
    $fail = @()
    if ($code -ne 0) { $fail += "monitor exit code $code" }
    if ($log -match 'urgent letters:|sample failed') { $fail += 'errors in monitor.log' }
    $outbox = Join-Path $base 'reports\outbox'
    foreach ($kind in 'hot', 'fan') {
        $z = @(Get-ChildItem -LiteralPath $outbox -Filter "alert-*-$kind.zip" -ErrorAction SilentlyContinue)
        if ($z.Count -ne 1) { $fail += "expected one '$kind' letter, found $($z.Count)"; continue }
        $txt = [IO.File]::ReadAllText([IO.Path]::ChangeExtension($z[0].FullName, '.txt'))
        $subject = ($txt -split "`r`n")[0]
        Write-Host ('--- ' + $kind + ': ' + $subject); Write-Host ($txt.Substring(0, [math]::Min(900, $txt.Length)))
        if ($subject -notmatch ('^Ноутбук {0}: ТЕРМІНОВО — ' -f [regex]::Escape($env:COMPUTERNAME))) { $fail += "$kind subject: $subject" }
        if ($kind -eq 'hot' -and $txt -notmatch '101 °C') { $fail += 'the hot letter has no temperature' }
        if ($kind -eq 'fan' -and $txt -notmatch 'Вентилятор не крутиться') { $fail += 'the fan letter does not say what happened' }
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $zf = [IO.Compression.ZipFile]::OpenRead($z[0].FullName)
        try { $names = @($zf.Entries | ForEach-Object { $_.Name }) } finally { $zf.Dispose() }
        if ($names -notcontains 'alert.txt' -or -not ($names -like 'sensors-*.csv')) { $fail += "$kind zip: $($names -join ', ')" }
    }
    $st = [IO.File]::ReadAllText((Join-Path $base 'state.json')) | ConvertFrom-Json
    if ([int]$st.alertDayN -lt 2 -or -not $st.alertLast.hot -or -not $st.alertLast.fan) { $fail += 'state: ' + ($st | ConvertTo-Json -Compress) }
    # again within 6 hours: still hot, but no new letter
    $code = Invoke-Monitor 0.4
    $n = @(Get-ChildItem -LiteralPath $outbox -Filter 'alert-*.zip' | Where-Object { $_.Name -match '-(hot|fan)\.zip$' }).Count
    if ($n -ne 2) { $fail += "the second run added letters: $n in the outbox" }
    if ($fail.Count) { $fail | ForEach-Object { Write-Host ('FAIL ' + $_) }; exit 1 }
    'urgent letters end-to-end test passed'
} finally {
    Remove-Item -LiteralPath $base -Recurse -Force -ErrorAction SilentlyContinue
}
