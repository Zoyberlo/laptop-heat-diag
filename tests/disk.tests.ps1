#requires -Version 5.1
# Disk features of the monitor (folded in from DiskWatch), on its own functions taken out of monitor.ps1 by its syntax
# tree: smartctl's JSON for NVMe and SATA drives, the daily report's disk section (writes per day by the calendar,
# wear, media errors, unsafe shutdowns, free space), the 15-minute write windows behind the "heavy writes" letters,
# the SSD letters (once per change) and the "C: almost full" letter. Numbers of the real laptop: UMIS RPETJ512MGE2QDQ,
# 20.8 TB written, 5% used, 32 unsafe shutdowns; C: 175 GB.
$ErrorActionPreference = 'Stop'
$Root = Split-Path -Parent $PSScriptRoot
. (Join-Path $Root 'mailer.ps1')

$fail = 0
function Check([string]$Name, [bool]$Ok, [string]$Got = '') {
    if ($Ok) { Write-Host "ok   $Name" } else { Write-Host "FAIL $Name  $Got" -ForegroundColor Red; $script:fail++ }
}

$ast = [Management.Automation.Language.Parser]::ParseFile((Join-Path $Root 'monitor.ps1'), [ref]$null, [ref]$null)
foreach ($n in 'Get-Num', 'F', 'Format-Dur', 'ConvertTo-Time', 'Format-Time', 'ConvertTo-CsvField', 'Import-Period', 'Get-DiskSection',
    'Add-WriteSample', 'Close-WriteWindow', 'Test-AlertAllowed', 'Test-SsdAlerts', 'Test-SpaceAlert', 'Get-SsdTemp') {
    $fd = $ast.FindAll({ param($a) $a -is [Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq $n }, $true) | Select-Object -First 1
    if (-not $fd) { throw "monitor.ps1 has no function $n" }
    . ([scriptblock]::Create($fd.Extent.Text))
}
$Inv = [Globalization.CultureInfo]::InvariantCulture; $Uk = [Globalization.CultureInfo]::GetCultureInfo('uk-UA'); $TimeFmt = 'yyyy-MM-dd HH:mm:ss'
$DataDir = Join-Path ([IO.Path]::GetTempPath()) ('hd-disk-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
New-Item -ItemType Directory -Path $DataDir | Out-Null
$Interval = 10
$Cfg = @{ alerts = $true }
$Bom = New-Object Text.UTF8Encoding $true
try {
    # ---- smartctl JSON
    $nvme = '{"model_name":"UMIS RPETJ512MGE2QDQ","serial_number":"SS0L25152X3RC0AH17M ","power_on_time":{"hours":11211},"temperature":{"current":38},' +
        '"smart_status":{"passed":true},"nvme_smart_health_information_log":{"critical_warning":0,"available_spare":100,"percentage_used":5,' +
        '"data_units_read":50000000,"data_units_written":40625000,"unsafe_shutdowns":32,"media_errors":0,"power_on_hours":11211}}' | ConvertFrom-Json
    $h = ConvertFrom-SmartJson $nvme '/dev/sda'
    Check 'NVMe: writes in decimal GB' ($h.Bus -eq 'NVMe' -and $h.WrittenGB -eq 20800 -and $h.ReadGB -eq 25600) ($h | Out-String)
    Check 'NVMe: wear, spare, errors, unsafe shutdowns, hours' ($h.WearPct -eq 5 -and $h.SparePct -eq 100 -and $h.MediaErrors -eq 0 -and $h.CriticalWarning -eq 0 -and $h.UnsafeShutdowns -eq 32 -and $h.PowerOnHours -eq 11211 -and $h.TempC -eq 38) ($h | Out-String)
    Check 'NVMe: serial trimmed' ($h.Serial -eq 'SS0L25152X3RC0AH17M') $h.Serial
    $sata = '{"model_name":"Samsung SSD 860 EVO 500GB","serial_number":"S3Z1NB0K","logical_block_size":512,"smart_status":{"passed":true},"power_on_time":{"hours":12000},' +
        '"temperature":{"current":33},"ata_smart_attributes":{"table":[{"id":5,"name":"Reallocated_Sector_Ct","value":99,"raw":{"value":2}},' +
        '{"id":177,"name":"Wear_Leveling_Count","value":93,"raw":{"value":70}},{"id":187,"name":"Reported_Uncorrect","value":100,"raw":{"value":1}},' +
        '{"id":241,"name":"Total_LBAs_Written","value":99,"raw":{"value":40000000000}},{"id":174,"name":"Unexpect_Power_Loss_Ct","value":100,"raw":{"value":12}}]}}' | ConvertFrom-Json
    $h = ConvertFrom-SmartJson $sata '/dev/sdb'
    Check 'SATA: LBAs written, wear from the normalised value' ($h.Bus -eq 'SATA' -and $h.WrittenGB -eq 20480 -and $h.WearPct -eq 7 -and $null -eq $h.ReadGB) ($h | Out-String)
    Check 'SATA: reallocated + uncorrectable, unsafe shutdowns, verdict ok' ($h.MediaErrors -eq 3 -and $h.UnsafeShutdowns -eq 12 -and $h.CriticalWarning -eq 0) ($h | Out-String)
    $intel = '{"model_name":"INTEL SSDSC2KW256G8","serial_number":"X","smart_status":{"passed":false},"ata_smart_attributes":{"table":[{"id":241,"name":"Host_Writes_32MiB","value":100,"raw":{"value":100000}}]}}' | ConvertFrom-Json
    $h = ConvertFrom-SmartJson $intel 'x'
    Check 'SATA: 32 MiB units; failing verdict is a critical warning' ([math]::Round($h.WrittenGB, 1) -eq 3355.4 -and $h.CriticalWarning -eq 4) ($h | Out-String)
    $hddJson = '{"model_name":"TOSHIBA MQ04ABF100","serial_number":"Z9","rotation_rate":5400,"smart_status":{"passed":true},"power_on_time":{"hours":9100},"temperature":{"current":41},' +
        '"ata_smart_attributes":{"table":[{"id":5,"name":"Reallocated_Sector_Ct","value":100,"raw":{"value":8}},{"id":192,"name":"Power-Off_Retract_Count","value":100,"raw":{"value":310}},' +
        '{"id":197,"name":"Current_Pending_Sector","value":100,"raw":{"value":3}},{"id":198,"name":"Offline_Uncorrectable","value":100,"raw":{"value":3}},{"id":231,"name":"Other","value":10,"raw":{"value":0}}]}}'
    $h = ConvertFrom-SmartJson ($hddJson | ConvertFrom-Json) '/dev/sda'
    Check 'hard disk: told by its rotation rate, no wear, bad sectors counted once' ($h.Media -eq 'HDD' -and $null -eq $h.WearPct -and $h.MediaErrors -eq 11 -and $null -eq $h.UnsafeShutdowns -and $h.TempC -eq 41) ($h | Out-String)
    $h = ConvertFrom-SmartJson (($hddJson -replace '"rotation_rate":5400,', '') | ConvertFrom-Json) '/dev/sda' 'HDD'
    Check 'hard disk without admin rights: told by Windows' ($h.Media -eq 'HDD' -and $null -eq $h.WearPct -and $h.MediaErrors -eq 11) ($h | Out-String)
    Check 'SSDs: marked as SSD or left open' ((ConvertFrom-SmartJson $nvme 'x').Media -eq 'SSD' -and (ConvertFrom-SmartJson $sata 'x').Media -eq '')
    $disks = @([pscustomobject]@{ Number = 0; Model = 'SAMSUNG MZVLB256'; Media = 'SSD' }, [pscustomobject]@{ Number = 1; Model = 'TOSHIBA MQ04ABF100'; Media = 'HDD' })
    Check 'smartctl name to Windows disk' ((Get-DriveMedia '/dev/sda' '' $disks) -eq 'SSD' -and (Get-DriveMedia '/dev/sdb' '' $disks) -eq 'HDD' -and (Get-DriveMedia '/dev/csmi0,1' 'TOSHIBA MQ04ABF100' $disks) -eq 'HDD' -and (Get-DriveMedia '/dev/csmi0,0' 'Unknown' $disks) -eq '')
    # the minute reading: a hard disk is asked once and never again (it may be asleep)
    $asked = New-Object Collections.Generic.List[string]; $SsdHealth = @{}; $SsdPauseUntil = [datetime]::MinValue; $SsdSlowRuns = 0
    $SsdDevs = @([pscustomobject]@{ name = '/dev/sda' }, [pscustomobject]@{ name = '/dev/sdb' })
    function Read-SmartDevice($D) {
        $asked.Add($D.name); $isH = $D.name -eq '/dev/sdb'
        $SsdHealth[$D.name] = @{ At = Get-Date; H = [pscustomobject]@{ Media = $(if ($isH) { 'HDD' } else { 'SSD' }) } }
        [pscustomobject]@{ temperature = [pscustomobject]@{ current = $(if ($isH) { 55 } else { 40 }) } }
    }
    $t1 = Get-SsdTemp; $t2 = Get-SsdTemp; $t3 = Get-SsdTemp
    Check 'minute reading: the SSD each time, the hard disk once, its heat not taken for the SSD' (($asked -join ',') -eq '/dev/sda,/dev/sdb,/dev/sda,/dev/sda' -and $t1 -eq 40 -and $t3 -eq 40) (($asked -join ',') + ' ' + $t1 + ' ' + $t3)
    Check 'a USB stick without health data: nothing' ($null -eq (ConvertFrom-SmartJson ('{"model_name":"Flash","device":{"type":"scsi"}}' | ConvertFrom-Json) 'y'))
    Check 'warning bits in words' ((Get-SsdWarnText 3) -eq 'резерв вільних блоків нижче порогу, температура поза межами') (Get-SsdWarnText 3)
    $smart = Join-Path $Root 'tools\smartctl.exe'
    if (Test-Path -LiteralPath $smart) {
        $dev = @(((& $smart --scan-open -j 2>$null) -join "`n" | ConvertFrom-Json).devices | Where-Object { $_.type -match 'nvme' -or $_.type -eq 'ata' })
        foreach ($d in $dev) {
            $h = ConvertFrom-SmartJson ((& $smart -i -A -j -d $d.type $d.name 2>$null) -join "`n" | ConvertFrom-Json) $d.name
            # A cloud VM's virtual NVMe (GitHub runners: "MSFT NVMe Accelerator", "Microsoft NVMe Direct Disk")
            # answers SMART with every lifetime counter at zero: nothing real to check there.
            if ($h -and $h.WrittenGB -eq 0 -and $h.PowerOnHours -eq 0) { Write-Host ('skip this PC: {0} {1} has no lifetime counters (virtual disk)' -f $d.name, $h.Model); continue }
            if ($h) { Check ('this PC: {0} {1}, {2} TB written, {3}% used' -f $d.name, $h.Model, [math]::Round($h.WrittenGB / 1000, 1), $h.WearPct) ($h.Model -and $h.WrittenGB -gt 0 -and $null -ne $h.WearPct) ($h | Out-String) }
        }
    }

    # ---- free space thresholds
    Check 'low: 8 GB of 175' (Test-LowSpace 8 175)
    Check 'low: 17 GB of 175 (under 10%)' (Test-LowSpace 17 175)
    Check 'fine: 107 GB of 175' (-not (Test-LowSpace 107 175))
    Check 'fine: 90 GB of 1 TB (under 10% but plenty)' (-not (Test-LowSpace 90 1000))
    Check 'low: 40 GB of 1 TB' (Test-LowSpace 40 1000)

    # ---- the report's disk section
    $To = [datetime]'2026-12-18 17:00'; $From = [datetime]'2026-12-17 17:00'
    $cols = 'Time,Model,Serial,WrittenGB,ReadGB,WearPct,SparePct,MediaErrors,CriticalWarning,UnsafeShutdowns,PowerOnHours,TempC,Bus,Dev'
    function Write-Disk([string]$Day, [string[]]$Rows) { [IO.File]::WriteAllText((Join-Path $DataDir "disk-$Day.csv"), $cols + "`r`n" + ($Rows -join "`r`n") + "`r`n", $Bom) }
    $u = 'UMIS RPETJ512MGE2QDQ,SS0L,'
    Write-Disk '2026-12-08' @("2026-12-08 01:00:00,${u}20500,25000,5,100,0,0,31,11000,35,NVMe,/dev/sda")
    Write-Disk '2026-12-17' @("2026-12-17 16:00:00,${u}20780,25500,5,100,0,0,31,11190,36,NVMe,/dev/sda")
    Write-Disk '2026-12-18' @("2026-12-18 10:00:00,${u}20800,25550,5,100,0,0,32,11200,37,NVMe,/dev/sda", "2026-12-18 16:00:00,${u}20810,25600,5,100,0,0,32,11206,38,NVMe,/dev/sda")
    $samp = New-Object Collections.Generic.List[object]
    foreach ($k in 0..359) {
        $t = $From.AddSeconds(60 * $k)
        $free = if ($k -eq 100) { '106.2' } elseif ($k % 60 -eq 0) { '107.4' } else { '' }
        $samp.Add([pscustomobject]@{ Time = Format-Time $t; DiskWrMBs = '0.5'; DiskMBs = '2'; SysFreeGB = $free; SysSizeGB = $(if ($free) { '175.3' } else { '' }) })
    }
    $r = Get-DiskSection $From $To $samp 1
    $txt = $r.Lines -join "`n"
    Write-Host ('     ' + ($r.Lines -join "`n     "))
    Check 'lifetime writes and power-on hours' ($txt -match 'SSD UMIS RPETJ512MGE2QDQ \(NVMe\): за весь час записано 20,81 ТБ, прочитано 25,6 ТБ; увімкнений 11206 год') $txt
    Check 'written in the period' ($txt -match 'Запис: за цей період 30 ГБ') $txt
    Check 'per day by the calendar, TB a year' ($txt -match 'у середньому 29 ГБ на день за 11 дн\. спостереження \(за календарем.*близько 10,6 ТБ на рік') $txt
    Check 'unsafe shutdown matched with the crash' ($txt -match 'раптових вимкнень живлення 32 \(\+1 за період; Windows теж записала аварійне вимкнення\)') $txt
    Check 'healthy drive among the ok lines' (($r.Oks -join ' ') -match 'SSD UMIS RPETJ512MGE2QDQ \(NVMe\): знос 5%, помилок носія немає' -and -not $r.Flags.Count) (($r.Oks + $r.Flags) -join ' | ')
    Check 'Windows totals in decimal GB' ($txt -match 'Усі диски за даними Windows: записано 1,9 ГБ, прочитано 5,7 ГБ за 1 год 0 хв роботи') $txt
    Check 'free space now and lowest' ($txt -match 'зараз вільно 107,4 ГБ з 175 ГБ \(61%\); найменше за період — 106,2 ГБ \(17\.12 18:40\)') $txt
    Check 'enough room: ok line' (($r.Oks -join ' ') -match 'вільно 107 ГБ з 175 ГБ') ($r.Oks -join ' | ')

    Write-Disk '2026-12-18' @("2026-12-18 10:00:00,${u}20800,25550,5,100,0,0,32,11200,37,NVMe,/dev/sda", "2026-12-18 16:00:00,${u}20810,25600,85,9,2,1,32,11206,38,NVMe,/dev/sda")
    $samp[100].SysFreeGB = '8.2'
    $r = Get-DiskSection $From $To $samp 0
    $fl = $r.Flags -join ' | '
    Check 'new media errors flagged' ($fl -match 'нові помилки носія \(0 → 2\)' -and $r.Tags -contains 'помилки SSD') $fl
    Check 'critical warning in words' ($fl -match 'сам повідомляє про проблему: резерв вільних блоків нижче порогу' -and $r.Tags -contains 'попередження SSD') $fl
    Check 'wear past 80% flagged' ($fl -match 'витратив 85% свого ресурсу' -and $r.Tags -contains 'знос SSD') $fl
    Check 'C: almost full flagged' ($fl -match 'лишалось мало місця: 8,2 ГБ з 175 ГБ \(17\.12 18:40\)' -and $r.Tags -contains 'мало місця') $fl
    Check 'unsafe shutdown without a Windows record: no match claimed' (($r.Lines -join ' ') -match '\(\+1 за період\)') ($r.Lines -join ' | ')

    # a hard disk next to the SSD (the Media column came later: rows without it stay SSDs)
    $cols = 'Time,Model,Serial,WrittenGB,ReadGB,WearPct,SparePct,MediaErrors,CriticalWarning,UnsafeShutdowns,PowerOnHours,TempC,Bus,Dev,Media'
    Write-Disk '2026-12-17' @("2026-12-17 16:00:00,${u}20780,25500,5,100,0,0,31,11190,36,NVMe,/dev/sda,SSD", '2026-12-17 16:00:00,TOSHIBA MQ04ABF100,Z9,,,,,8,0,,9100,41,SATA,/dev/sdb,HDD')
    Write-Disk '2026-12-18' @("2026-12-18 16:00:00,${u}20810,25600,5,100,0,0,32,11206,38,NVMe,/dev/sda,SSD", '2026-12-18 16:00:00,TOSHIBA MQ04ABF100,Z9,,,,,8,0,,9110,44,SATA,/dev/sdb,HDD')
    $samp[100].SysFreeGB = '106.2'
    $r = Get-DiskSection $From $To $samp 0
    $txt = $r.Lines -join "`n"
    Write-Host ('     ' + ($r.Lines -join "`n     "))
    Check 'hard disk named, no wear, says what it does not report' ($txt -match 'Жорсткий диск TOSHIBA MQ04ABF100 \(SATA\): скільки записано, цей диск не повідомляє; увімкнений 9110 год' -and $txt -match 'Стан: пошкоджених секторів 8, 44 °C' -and $txt -match 'HDD\) — не SSD') $txt
    Check 'old bad sectors: a flag, the SSD stays fine' (($r.Flags -join ' ') -match 'Жорсткий диск .*: пошкоджених секторів 8 \(нових за період немає\)' -and ($r.Oks -join ' ') -match 'SSD UMIS .*знос 5%, помилок носія немає' -and -not $r.Tags.Count) (($r.Flags + $r.Tags) -join ' | ')
    Write-Disk '2026-12-18' @('2026-12-18 16:00:00,TOSHIBA MQ04ABF100,Z9,,,,,20,4,,9110,63,SATA,/dev/sdb,HDD')
    $r = Get-DiskSection $From $To $samp 0
    $fl = $r.Flags -join ' | '
    Check 'hard disk: new bad sectors, failing verdict, heat' ($fl -match 'нові пошкоджені сектори \(8 → 20\)' -and $fl -match 'не пройшов власну перевірку SMART' -and $fl -match 'нагрівався до 63 °C' -and ($r.Tags -join ',') -eq 'помилки диска,диск відмовляє,диск гарячий') ($fl + ' / ' + ($r.Tags -join ','))

    # ---- 15-minute write windows
    $sent = New-Object Collections.Generic.List[object]
    function Send-WriteAlerts($HitP, $HitD, $Procs) { $sent.Add(@{ P = $HitP.ToArray(); D = $HitD.ToArray() }) }
    $quiet = $false
    function Test-AlertQuiet { $quiet }
    $WrWin = $null; $WrStreak = @{}; $WrWinSec = 900
    $m = @{ Procs = @{ steamwebhelper = @{ Wr = 0.8 }; chrome = @{ Wr = 0.1 } }; DiskWr = @{ 0 = 20.0; 1 = 0.2 } }
    $t0 = [datetime]'2026-12-18 12:00'
    $feed = { param([int]$From, [int]$To) for ($s = $From; $s -le $To; $s += 10) { Add-WriteSample $m $t0.AddSeconds($s) } }
    & $feed 0 900
    Check 'one window over the limits: no letter yet' ($sent.Count -eq 0 -and $WrStreak['p:steamwebhelper'] -eq 1 -and $WrStreak['d:0'] -eq 1 -and -not $WrStreak.ContainsKey('p:chrome')) ($WrStreak | Out-String)
    & $feed 910 1800
    Check 'two windows in a row: a letter' ($sent.Count -eq 1) ([string]$sent.Count)
    if ($sent.Count) {
        $p = $sent[0].P; $d = $sent[0].D
        Check 'the program and its rate' ($p.Count -eq 1 -and $p[0].Name -eq 'steamwebhelper' -and [math]::Round($p[0].GBh, 1) -eq 3 -and $p[0].Min -eq 30) ($p | Out-String)
        Check 'the disk and its rate' ($d.Count -eq 1 -and $d[0].Disk -eq 0 -and [math]::Round($d[0].GBh) -eq 75) ($d | Out-String)
    }
    & $feed 2000 2890   # a 190 s gap (sleep): the count starts over
    Check 'a gap starts over' ($sent.Count -eq 1 -and $WrStreak.Count -eq 0) ($WrStreak | Out-String)
    $quiet = $true
    & $feed 2900 4700
    Check 'no letter while the one-off check runs' ($sent.Count -eq 1) ([string]$sent.Count)

    # ---- SSD letters: once per change, retried when held back
    $letters = New-Object Collections.Generic.List[string]
    function Send-Alert([string]$Kind, [string]$What, [string[]]$Lines, [datetime]$At) { $letters.Add($Kind + ': ' + $What + ' | ' + ($Lines -join ' ')); $State.alertLast[$Kind] = Format-Time (Get-Date); $State.alertDayN++; $true }
    $State = @{ ssd = @{}; alertLast = @{}; alertDay = ''; alertDayN = 0 }
    $hd = [pscustomobject]@{ Model = 'UMIS RPETJ512MGE2QDQ'; Serial = 'SS0L'; WrittenGB = 20800.0; WearPct = 5.0; SparePct = 100.0; MediaErrors = 0.0; CriticalWarning = 0.0; TempC = 38.0 }
    Test-SsdAlerts $hd
    Check 'first sight: remembered, no letter' ($letters.Count -eq 0 -and $State.ssd['SS0L'].Media -eq 0) ($letters -join ' || ')
    $hd.MediaErrors = 2; Test-SsdAlerts $hd; Test-SsdAlerts $hd
    Check 'new media errors: one letter' ($letters.Count -eq 1 -and $letters[0] -match '^ssd-errors: SSD UMIS RPETJ512MGE2QDQ: нові помилки носія \| .*було 0, тепер 2') ($letters -join ' || ')
    $hd.WearPct = 79; Test-SsdAlerts $hd; $hd.WearPct = 81; Test-SsdAlerts $hd; $hd.WearPct = 82; Test-SsdAlerts $hd
    Check 'wear past 80%: one letter' ($letters.Count -eq 2 -and $letters[1] -match '^ssd-wear: .*знос 81%.*перейшов межу 80%') ($letters -join ' || ')
    $hd.CriticalWarning = 2; Test-SsdAlerts $hd; Test-SsdAlerts $hd
    Check 'overheating warning: one letter about heat' ($letters.Count -eq 3 -and $letters[2] -match '^ssd-warning: .*температура поза межами.*диск перегрівся') ($letters -join ' || ')
    $hd.CriticalWarning = 0; Test-SsdAlerts $hd; $hd.CriticalWarning = 2; Test-SsdAlerts $hd
    Check 'again within 6 h: held back, kept for later' ($letters.Count -eq 3 -and $State.ssd['SS0L'].Warn -eq 0) ([string]$State.ssd['SS0L'].Warn)
    $State.alertLast['ssd-warning'] = Format-Time (Get-Date).AddHours(-7); Test-SsdAlerts $hd
    Check 'held-back letter goes out later' ($letters.Count -eq 4) ([string]$letters.Count)
    $Cfg.alerts = $false; $hd.MediaErrors = 5; Test-SsdAlerts $hd
    $hz = [pscustomobject]@{ Model = 'TOSHIBA MQ04ABF100'; Serial = 'Z9'; WrittenGB = $null; WearPct = $null; SparePct = $null; MediaErrors = 8.0; CriticalWarning = 0.0; TempC = 44.0; Media = 'HDD' }
    $Cfg.alerts = $true; $nl = $letters.Count; $State.alertDayN = 0; $State.alertLast.Remove('ssd-errors')
    Test-SsdAlerts $hz; $hz.MediaErrors = 20; Test-SsdAlerts $hz
    Check 'hard disk: a letter in its own words' ($letters.Count -eq $nl + 1 -and $letters[-1] -match 'Жорсткий диск TOSHIBA MQ04ABF100: нові пошкоджені сектори' -and $letters[-1] -match 'пошкоджених секторів 20, 44 °C' -and $letters[-1] -notmatch 'знос|SSD TOSHIBA') ($letters[-1])
    if ($letters.Count -gt $nl) { $letters.RemoveAt($letters.Count - 1) }
    $Cfg.alerts = $false
    Check 'letters off: none, but the change is taken' ($letters.Count -eq 4 -and $State.ssd['SS0L'].Media -eq 5) ($letters -join ' || ')
    $Cfg.alerts = $true

    # ---- C: almost full
    $State = @{ ssd = @{}; alertLast = @{}; alertDay = ''; alertDayN = 0; spaceLow = '' }
    $letters.Clear()
    $Space = [pscustomobject]@{ Drive = 'C:'; FreeGB = 4.2; SizeGB = 175.3; Pct = 2.4 }
    Test-SpaceAlert; Test-SpaceAlert
    Check 'under 5 GB: one letter' ($letters.Count -eq 1 -and $letters[0] -match '^space: на диску C: лишилось 4,2 ГБ \| На системному диску C: лишилось 4,2 ГБ вільного місця з 175 ГБ') ($letters -join ' || ')
    $Space.FreeGB = 8; Test-SpaceAlert
    Check 'room again: reset' ($State.spaceLow -eq '') $State.spaceLow
    $State.alertLast.space = Format-Time (Get-Date).AddHours(-7); $Space.FreeGB = 3; Test-SpaceAlert
    Check 'full again: a new letter' ($letters.Count -eq 2) ([string]$letters.Count)
} finally { Remove-Item -LiteralPath $DataDir -Recurse -Force -ErrorAction SilentlyContinue }

if ($fail) { Write-Host "$fail check(s) failed" -ForegroundColor Red; exit 1 }
Write-Host 'all disk checks passed'
