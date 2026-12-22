#requires -Version 5.1
# Urgent letters and the weekly cooling test of monitor.ps1, on its own functions (taken out of the script by its
# syntax tree): rate limit, reading new rows of the sensor file, the "one-off check is running" marker, and the
# cooling-test section of the daily report with the numbers of a real T14s Gen 1 AMD (balanced mode: 15 -> 11 W).
$ErrorActionPreference = 'Stop'
$Root = Split-Path -Parent $PSScriptRoot
. (Join-Path $Root 'mailer.ps1')

$fail = 0
function Check([string]$Name, [bool]$Ok, [string]$Got = '') {
    if ($Ok) { Write-Host "ok   $Name" } else { Write-Host "FAIL $Name  $Got" -ForegroundColor Red; $script:fail++ }
}

$ast = [Management.Automation.Language.Parser]::ParseFile((Join-Path $Root 'monitor.ps1'), [ref]$null, [ref]$null)
foreach ($n in 'Get-Num', 'F', 'Format-Dur', 'ConvertTo-Time', 'Format-Time', 'ConvertTo-CsvField', 'Import-Period', 'Test-OneOffActive',
    'Update-SensorTail', 'Get-TailRun', 'Test-AlertAllowed', 'Get-ColStat', 'Get-SelfTestSection', 'Get-MaintenanceSection') {
    $fd = $ast.FindAll({ param($a) $a -is [Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq $n }, $true) | Select-Object -First 1
    if (-not $fd) { throw "monitor.ps1 has no function $n" }
    . ([scriptblock]::Create($fd.Extent.Text))
}
$Inv = [Globalization.CultureInfo]::InvariantCulture; $Uk = [Globalization.CultureInfo]::GetCultureInfo('uk-UA'); $TimeFmt = 'yyyy-MM-dd HH:mm:ss'
$ModeNames = @{ efficiency = 'максимальна економія'; 'better-battery' = 'краща автономність'; balanced = 'збалансований'; performance = 'максимальна продуктивність' }
$DataDir = Join-Path ([IO.Path]::GetTempPath()) ('hd-alerts-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
New-Item -ItemType Directory -Path $DataDir | Out-Null
$OneOffActivePath = Join-Path $DataDir 'oneoff-active.csv'
$SelfTestPath = Join-Path $DataDir 'selftest.csv'
$SensTail = @{ Path = ''; Pos = 0L; Idx = $null; Rows = New-Object Collections.Generic.List[object] }
$Cfg = @{ alerts = $true; weeklyTest = $true }
$MaxC = 95; $HotC = 95; $WarmC = 90   # Get-CpuLimits for the Ryzen 4650U
$Bom = New-Object Text.UTF8Encoding $true
try {
    # ---- rate limit: one letter of a kind in 6 hours, 4 a day, none when switched off
    $now = Get-Date
    $State = @{ alertLast = @{}; alertDay = ''; alertDayN = 0; zoneFlat = $false }
    Check 'first letter allowed' (Test-AlertAllowed 'hot')
    $State.alertLast.hot = Format-Time $now.AddHours(-1); $State.alertDayN = 1
    Check 'same kind within 6 h held' (-not (Test-AlertAllowed 'hot'))
    Check 'other kind allowed' (Test-AlertAllowed 'fan')
    $State.alertLast.hot = Format-Time $now.AddHours(-6.5)
    Check 'same kind after 6 h allowed' (Test-AlertAllowed 'hot')
    $State.alertDayN = 4
    Check 'fifth letter of the day held' (-not (Test-AlertAllowed 'freeze'))
    $State.alertDay = $now.AddDays(-1).ToString('yyyy-MM-dd', $Inv)
    Check 'a new day starts a new count' ((Test-AlertAllowed 'freeze') -and $State.alertDayN -eq 0)
    $Cfg.alerts = $false
    Check 'switched off: nothing' (-not (Test-AlertAllowed 'crash'))
    $Cfg.alerts = $true

    # ---- sensor tail: only new rows, partial last line kept for later, runs of hot rows / a still fan
    $sp = Join-Path $DataDir ('sensors-{0}.csv' -f $now.ToString('yyyy-MM-dd', $Inv))
    $old = @(for ($k = 20; $k -ge 10; $k--) { '{0},70,10,3000,3000,,' -f (Format-Time $now.AddSeconds(-10 * $k - 600)) })
    [IO.File]::WriteAllText($sp, "Time,CpuC,PkgW,CpuMHz,FanRpm,EcC,Limits`r`n" + ($old -join "`r`n") + "`r`n", $Bom)
    Update-SensorTail
    Check 'rows older than 6 min dropped' ($SensTail.Rows.Count -eq 0) ([string]$SensTail.Rows.Count)
    $hot = @(for ($k = 9; $k -ge 1; $k--) { '{0},{1},25,3900,4900,,PPT=25;Thm=95' -f (Format-Time $now.AddSeconds(-10 * $k)), (95 + $k % 3) })
    [IO.File]::AppendAllText($sp, ($hot -join "`r`n") + "`r`n" + (Format-Time $now) + ',97,25', $Bom)   # the last line is still being written
    Update-SensorTail
    Check 'new rows read, partial line not yet' ($SensTail.Rows.Count -eq 9) ([string]$SensTail.Rows.Count)
    [IO.File]::AppendAllText($sp, ",3900,4900,,`r`n", $Bom)
    Update-SensorTail
    Check 'partial line read once complete' ($SensTail.Rows.Count -eq 10 -and $SensTail.Rows[-1].C -eq 97 -and $SensTail.Rows[-1].F -eq 4900) ([string]$SensTail.Rows.Count)
    $run = Get-TailRun { param($r) $null -ne $r.C -and $r.C -ge 95 }
    Check 'hot run of 90 s found' ($run -and $run.Sec -ge 89 -and $run.CMax -eq 97 -and [math]::Round($run.FAvg) -eq 4900) ($run | Out-String)
    $fanRun = Get-TailRun { param($r) $null -ne $r.F -and $r.F -eq 0 -and $null -ne $r.C -and $r.C -gt 80 }
    Check 'no still-fan run while it spins' ($null -eq $fanRun)
    # a fresh tail on a big file starts near its end
    $SensTail = @{ Path = ''; Pos = 0L; Idx = $null; Rows = New-Object Collections.Generic.List[object] }
    $big = Join-Path $DataDir 'big'
    New-Item -ItemType Directory -Path $big | Out-Null
    $DataDirSave = $DataDir; $DataDir = $big
    $lines = New-Object Collections.Generic.List[string]
    for ($k = 6000; $k -ge 0; $k--) { $lines.Add(('{0},85,12,2000,{1},,' -f (Format-Time $now.AddSeconds(-$k)), $(if ($k -le 70) { 0 } else { 2500 }))) }
    [IO.File]::WriteAllText((Join-Path $big ('sensors-{0}.csv' -f $now.ToString('yyyy-MM-dd', $Inv))), "Time,CpuC,PkgW,CpuMHz,FanRpm,EcC,Limits`r`n" + ($lines -join "`r`n") + "`r`n", $Bom)
    Update-SensorTail
    $fanRun = Get-TailRun { param($r) $null -ne $r.F -and $r.F -eq 0 -and $null -ne $r.C -and $r.C -gt 80 }
    Check 'big file: tail read from its end' ($SensTail.Rows.Count -gt 300 -and $SensTail.Rows.Count -le 361) ([string]$SensTail.Rows.Count)
    Check 'still fan at 85 °C for 70 s found' ($fanRun -and $fanRun.Sec -ge 69 -and $fanRun.Sec -le 71) ($fanRun | Out-String)
    $DataDir = $DataDirSave
    # stale data (the logger stopped) is not a run
    $SensTail.Rows.Clear(); $SensTail.Rows.Add([pscustomobject]@{ T = $now.AddSeconds(-120); C = 99; F = 0; W = 20 }); $SensTail.Rows.Add([pscustomobject]@{ T = $now.AddSeconds(-50); C = 99; F = 0; W = 20 })
    Check 'stale rows are not a run' ($null -eq (Get-TailRun { param($r) $r.C -ge 95 }))

    # ---- the one-off check marker
    Check 'no marker: not running' (-not (Test-OneOffActive))
    [IO.File]::WriteAllText($OneOffActivePath, ("Start,End,Run`r`n{0},{1},A`r`n" -f (Format-Time $now.AddMinutes(-5)), (Format-Time $now.AddMinutes(40))))
    Check 'planned end ahead: running' (Test-OneOffActive)
    [IO.File]::AppendAllText($OneOffActivePath, ("{0},{1},A`r`n" -f (Format-Time $now.AddMinutes(-5)), (Format-Time $now.AddSeconds(-30))))
    Check 'finished: not running' (-not (Test-OneOffActive))

    # ---- cooling test section of the daily report
    $cols = 'Time,Sec,Status,Mode,W30,WLast,MHz,CpuC,CpuCMax,FanRpm,ZoneC,UnitsSec,Threads'
    function Write-SelfTests([string[]]$Rows) { [IO.File]::WriteAllText($SelfTestPath, $cols + "`r`n" + ($Rows -join "`r`n") + "`r`n", $Bom) }
    $From = [datetime]'2026-12-16 17:00'; $To = [datetime]'2026-12-17 17:00'
    $RefSustainedW = 18.0
    Write-SelfTests @(
        '2026-12-03 14:05:00,180,ok,balanced,15,11.5,1900,84,85,4800,85.1,1500,12',
        '2026-12-10 14:05:00,180,ok,balanced,15.2,11.5,1900,84,85,4800,85.1,1490,12',
        '2026-12-17 14:05:00,180,ok,balanced,15,11,1800,85,86,4900,85.1,1450,12')
    $r = Get-SelfTestSection $From $To
    $txt = $r.Lines -join "`n"
    Write-Host ('     ' + ($r.Lines -join "`n     "))
    Check 'latest result in words' ($txt -match 'Останній: 17\.12 14:05, режим живлення «збалансований»: 11 Вт наприкінці \(на початку 15 Вт\), 85 °C \(до 86\), вентилятор 4900 об/хв, 1,8 ГГц') $txt
    Check 'earlier results of the same mode' ($txt -match 'Раніше в тому самому режимі: 10\.12 — 11,5 Вт, 84 °C, вентилятор 4800 об/хв, 1,9 ГГц; 03\.12') $txt
    Check 'unchanged: said so' ($txt -match 'Так само, як раніше') $txt
    Check 'power falls within 3 min at 85 °C: firmware holds the heat' ($txt -match 'Потужність падає вже за 3 хв \(15 → 11 Вт\), а процесор при цьому 85 °C: прошивка стримує нагрів') $txt
    Check 'T14s reference only as a hint in balanced mode' ($txt -match 'Орієнтир: справний T14s Gen 1 AMD тримає близько 18 Вт' -and -not $r.Flags.Count) ($r.Flags -join ' | ')
    Check 'fresh good result among the ok lines' ($r.Oks.Count -eq 1 -and -not $r.Tag) ($r.Oks -join ' | ')

    Write-SelfTests @(
        '2026-12-03 14:05:00,180,ok,balanced,15,11.5,1900,84,85,4800,,1500,12',
        '2026-12-10 14:05:00,180,ok,balanced,15,11.5,1900,84,85,4800,,1490,12',
        '2026-12-17 14:05:00,180,ok,balanced,14,9,1500,93,96,5000,,1200,12',
        '2026-12-17 15:30:00,42,aborted: user,balanced,14,,,,,,,,12')
    $r = Get-SelfTestSection $From $To
    $txt = $r.Lines -join "`n"
    Check 'worse than before: flagged' (($r.Flags -join ' ') -match '9 Вт проти 11,5 Вт' -and $r.Tag -eq 'охолодження') ($r.Flags -join ' | ')
    Check '96 °C in the test: flagged' (($r.Flags -join ' ') -match '96 °C') ($r.Flags -join ' | ')
    Check 'aborted try explained' ($txt -match 'Спробу 17\.12 15:30 перервано через 42 с: хтось почав користуватися ноутбуком') $txt
    $r2 = Get-SelfTestSection ([datetime]'2026-12-18 17:00') ([datetime]'2026-12-19 17:00')
    Check 'old test: shown, not flagged again' ($r2.Lines.Count -and -not $r2.Flags.Count) ($r2.Flags -join ' | ')

    Write-SelfTests @('2026-12-17 14:05:00,180,ok,performance,20,12,2100,90,92,5200,,1700,12')
    $r = Get-SelfTestSection $From $To
    Check 'performance mode below the T14s reference: flagged' (($r.Flags -join ' ') -match 'справний T14s Gen 1 AMD тримає близько 18 Вт') ($r.Flags -join ' | ')
    Check 'first result in a mode said so' (($r.Lines -join ' ') -match 'перший результат у режимі «максимальна продуктивність»') ($r.Lines -join ' | ')
    $RefSustainedW = $null
    $r = Get-SelfTestSection $From $To
    Check 'other laptops: no T14s reference' (($r.Lines -join ' ') -notmatch 'T14s' -and -not $r.Flags.Count) ($r.Lines -join ' | ')
    Check 'results without throttling columns: no throttling verdict' (($r.Lines -join ' ') -notmatch 'тротлінг|базової') ($r.Lines -join ' | ')

    # ---- throttling in the cooling test (columns added 2026-12-20: PerfPct, LimitPct, PassivePct, Kpp37)
    $cols = 'Time,Sec,Status,Mode,W30,WLast,MHz,CpuC,CpuCMax,FanRpm,ZoneC,UnitsSec,Threads,PerfPct,LimitPct,PassivePct,Kpp37'
    Write-SelfTests @('2026-12-17 14:05:00,180,ok,balanced,15,12,1785,78,80,4800,,1500,12,85,100,100,0')
    $r = Get-SelfTestSection $From $To
    Check 'below base clock while cool: throttling, not from heat' (($r.Flags -join ' ') -match 'тротлінг — під навантаженням частота 1,8 ГГц, нижче базової \(2,1 ГГц\), не від температури' -and $r.Tag -eq 'тротлінг' -and -not $r.Oks.Count) (($r.Flags -join ' | ') + ' / ' + $r.Tag)
    Write-SelfTests @('2026-12-17 14:05:00,180,ok,balanced,15,12,1680,92,94,5200,,1500,12,80,100,100,0')
    $r = Get-SelfTestSection $From $To
    Check 'below base clock near the limit: throttling from heat' (($r.Flags -join ' ') -match 'нижче базової \(2,1 ГГц\), від перегріву') ($r.Flags -join ' | ')
    Write-SelfTests @('2026-12-17 14:05:00,180,ok,balanced,15,12,1890,78,80,4800,,1500,12,90,100,100,3')
    $r = Get-SelfTestSection $From $To
    Check 'firmware limit events: said and counted' (($r.Flags -join ' ') -match 'прошивка обмежувала частоту, хоча процесор не перегрітий' -and ($r.Lines -join ' ') -match 'Kernel-Processor-Power 37\) під час тесту: 3\.') (($r.Flags -join ' | ') + ' / ' + ($r.Lines -join ' | '))
    Write-SelfTests @('2026-12-17 14:05:00,180,ok,efficiency,10,8,1470,70,72,3500,,900,12,70,100,100,0')
    $r = Get-SelfTestSection $From $To
    Check 'efficiency mode, cool: explained, not flagged' (($r.Lines -join ' ') -match 'не обовʼязково проблема' -and -not $r.Flags.Count -and -not $r.Tag) (($r.Flags -join ' | ') + ' / ' + ($r.Lines -join ' | '))
    Write-SelfTests @('2026-12-17 14:05:00,180,ok,balanced,15,12,2560,85,86,4900,,1500,12,122,100,100,0')
    $r = Get-SelfTestSection $From $To
    Check 'above base clock: no throttling, an ok line' (($r.Lines -join ' ') -match '122% від базової: тротлінгу немає' -and -not $r.Flags.Count -and $r.Oks.Count -eq 1) (($r.Flags -join ' | ') + ' / ' + ($r.Lines -join ' | '))
    Write-SelfTests @('2026-12-17 14:05:00,180,ok,balanced,15,12,2400,80,82,4900,,1500,12,114,100,60,0')
    $r = Get-SelfTestSection $From $To
    Check 'ACPI passive limit said' (($r.Lines -join ' ') -match 'Термозона ACPI пригальмовувала процесор: до 60% швидкості') ($r.Lines -join ' | ')

    # ---- maintenance advice (columns added 2026-12-20: CIdle, CLoad, WIdle, CPerW, CSrc, SpreadC)
    $r = Get-MaintenanceSection $From $To
    Check 'rows without the new columns: not enough data, no advice' (($r.Lines -join ' ') -match 'Даних замало для поради' -and -not $r.Flags.Count) ($r.Lines -join ' | ')
    $cols = 'Time,Sec,Status,Mode,W30,WLast,MHz,CpuC,CpuCMax,FanRpm,ZoneC,UnitsSec,Threads,PerfPct,LimitPct,PassivePct,Kpp37,CIdle,CLoad,WIdle,CPerW,CSrc,SpreadC'
    $okRow = { param($t, $mode, $cIdle, $cLoad, $wIdle, $wl, $cpw, $src, $spread, $fan) '{0},180,ok,{1},15,{2},2000,{3},{4},{5},,1500,12,95,100,100,0,{6},{3},{7},{8},{9},{10}' -f $t, $mode, $wl, $cLoad, ($cLoad + 1), $fan, $cIdle, $wIdle, $cpw, $src, $spread }
    Write-SelfTests @(
        (& $okRow '2026-12-03 14:05:00' balanced 45 80 3 15 2.9 sensor 6 4800),
        (& $okRow '2026-12-10 14:05:00' balanced 45 81 3 15 3 sensor 7 4800),
        (& $okRow '2026-12-17 14:05:00' balanced 46 81 3 15 2.9 sensor 6 4850))
    $r = Get-MaintenanceSection $From $To
    $txt = $r.Lines -join "`n"
    Write-Host ('     ' + ($r.Lines -join "`n     "))
    Check 'healthy: heat per watt, same as before, cooling fine' ($txt -match 'Нагрів на ват: 2,9 °C/Вт — процесор 46 → 81 °C, потужність 3 → 15 Вт' -and $txt -match 'Так само, як у попередніх тестах' -and $txt -match 'Охолодження в нормі' -and -not $r.Flags.Count) $txt
    Check 'healthy: even cores said' ($txt -match 'Різниця між ядрами під навантаженням 6 °C') $txt
    Write-SelfTests @(
        (& $okRow '2026-12-03 14:05:00' balanced 45 80 3 15 2.9 sensor '' 4800),
        (& $okRow '2026-12-10 14:05:00' balanced 45 81 3 15 3 sensor '' 4800),
        (& $okRow '2026-12-17 14:05:00' balanced 46 89 3 13 4.3 sensor '' 4900))
    $r = Get-MaintenanceSection $From $To
    $txt = $r.Lines -join "`n"
    Check 'heat per watt up 48%: dust, flagged' ($txt -match 'на 48% більше, ніж у попередніх тестах у тому самому режимі \(2,9 °C/Вт\)' -and ($r.Flags -join ' ') -match 'Почистити радіатор і вентилятор від пилу' -and $r.Tag -eq 'обслуговування') (($r.Flags -join ' | ') + ' / ' + $txt)
    Check 'heat per watt over 4: said' ($txt -match '4,3 °C на кожен ват — багато') $txt
    Check 'AMD without per-core temperatures: no spread line' ($txt -notmatch 'ядрами|ядро') $txt
    $r2 = Get-MaintenanceSection ([datetime]'2026-12-18 17:00') ([datetime]'2026-12-19 17:00')
    Check 'old test: advice shown, not flagged again' (($r2.Lines -join ' ') -match 'Що зробити' -and -not $r2.Flags.Count) ($r2.Flags -join ' | ')
    Write-SelfTests @((& $okRow '2026-12-17 14:05:00' balanced 50 90 4 30 1.5 sensor 18 5200))
    $r = Get-MaintenanceSection $From $To
    Check 'cores 18 °C apart: thermal paste' (($r.Lines -join ' ') -match 'найгарячіше ядро на 18 °C гарячіше' -and ($r.Flags -join ' ') -match 'Замінити термопасту\.' -and ($r.Flags -join ' ') -notmatch 'пилу') ($r.Flags -join ' | ')
    Write-SelfTests @(
        (& $okRow '2026-12-03 14:05:00' balanced 45 84 3 15 3.2 sensor 6 5000),
        (& $okRow '2026-12-10 14:05:00' balanced 45 84 3 15 3.2 sensor 6 5000),
        (& $okRow '2026-12-17 14:05:00' balanced 45 85 3 15 3.3 sensor 6 4000))
    $r = Get-MaintenanceSection $From $To
    Check 'fan 20% slower at the same heat: fan advice' (($r.Lines -join ' ') -match 'Вентилятор тепер крутиться на 20% повільніше' -and ($r.Flags -join ' ') -match 'Перевірити вентилятор' -and ($r.Flags -join ' ') -notmatch 'радіатор') ($r.Flags -join ' | ')
    Write-SelfTests @((& $okRow '2026-12-17 14:05:00' balanced 45 85 3 15 3.3 sensor '' 0))
    $r = Get-MaintenanceSection $From $To
    Check 'fan standing at 85 °C: fan advice' (($r.Lines -join ' ') -match 'Вентилятор не крутився під навантаженням \(85 °C\)' -and ($r.Flags -join ' ') -match 'Перевірити вентилятор') ($r.Lines -join ' | ')
    Write-SelfTests @(
        (& $okRow '2026-12-10 14:05:00' balanced 40 62 3 15 1.8 zone '' ''),
        (& $okRow '2026-12-17 14:05:00' performance 40 70 3 20 1.8 zone '' ''))
    $r = Get-MaintenanceSection $From $To
    $txt = $r.Lines -join "`n"
    Check 'ACPI zone: said it is approximate; other mode not compared' ($txt -match 'за термозоною ACPI' -and $txt -notmatch 'попередніх тестах' -and $txt -match 'Охолодження в нормі') $txt
    $a = Get-CoolingAdvice @(@{ Time = Get-Date; Mode = ''; C = $null; CIdle = $null; W = 15; WIdle = 3; Spread = $null; Fan = $null })
    Check 'one-off without temperatures: no advice' (($a.Lines -join ' ') -match 'Даних замало' -and -not $a.Actions.Count -and -not $a.Ok) ($a.Lines -join ' | ')
    $a = Get-CoolingAdvice @(@{ Time = Get-Date; Mode = ''; C = 92; CIdle = 45; W = 14; WIdle = 3; Spread = $null; Fan = 5600 })
    Check 'one-off: heat per watt computed from C and W' (($a.Lines -join ' ') -match 'Нагрів на ват: 4,3 °C/Вт' -and ($a.Actions -join ' ') -match 'пилу') ($a.Lines -join ' | ')

    Remove-Item -LiteralPath $SelfTestPath
    $r = Get-SelfTestSection $From $To
    Check 'no test yet: when it will run' (($r.Lines -join ' ') -match 'Ще не було') ($r.Lines -join ' | ')
    $r = Get-MaintenanceSection $From $To
    Check 'no test yet: advice after the first one' (($r.Lines -join ' ') -match 'після першого тесту охолодження' -and -not $r.Flags.Count) ($r.Lines -join ' | ')
} finally { Remove-Item -LiteralPath $DataDir -Recurse -Force -ErrorAction SilentlyContinue }

if ($fail) { Write-Host "$fail check(s) failed" -ForegroundColor Red; exit 1 }
Write-Host 'all alert and cooling test checks passed'
