#requires -Version 5.1
<#
.SYNOPSIS
    Фоновий монітор нагріву й зависань ноутбука. Раз на день надсилає звіт на пошту.
.DESCRIPTION
    Кожні 10 с знімає показники: навантаження, частота, температура, вати, диск, пам'ять і хто
    навантажує процесор. Працює з низьким пріоритетом і в режимі ефективності Windows, щоб не
    заважати роботі. Окремий потік ловить повні зависання системи й вікна, що не відповідають.
    Раз на день складає звіт і надсилає його через Gmail (пароль застосунку зашифровано для цього
    користувача Windows). Встановлюється з вікна ui.ps1: завдання планувальника запускає монітор
    при вході в систему без жодного вікна.
.EXAMPLE
    .\monitor.ps1 -BaseDir C:\temp\hm -IntervalSec 5 -RunMinutes 4 -ReportEveryMinutes 3 -NoSend
    Short test: samples every 5 s, builds a report after 3 minutes and keeps it in the outbox.
.EXAMPLE
    .\monitor.ps1 -ReportNow
    Builds and sends a report for the time since the last one (asks the running monitor if there is one).
#>
param(
    [string]$BaseDir = (Join-Path $env:USERPROFILE 'HeatDiagMonitor'),
    [int]$IntervalSec = 0,          # 0 = from config.json (10 s)
    [switch]$ReportNow,
    [switch]$NoSend,                # build reports but keep them in reports\outbox
    [double]$RunMinutes = 0,        # testing: stop after this many minutes
    [double]$ReportEveryMinutes = 0, # testing: report on this period instead of once a day
    [switch]$TestMail,              # send one letter with the stored settings and exit (used by ui.ps1)
    [string]$To,                    #   recipient instead of the configured one
    [string]$Subject,
    [string]$BodyFile,
    [string]$Attach,
    [switch]$NoUpdate,              # no automatic updates from GitHub (they are also off in the test modes above)
    [switch]$SelfTestNow,           # testing: run the cooling test at once, whatever the time, power and idle time
    [int]$SelfTestSeconds = 180     # length of the cooling test's load
)

$ErrorActionPreference = 'Continue'
$Inv = [Globalization.CultureInfo]::InvariantCulture
$Uk = [Globalization.CultureInfo]::GetCultureInfo('uk-UA')
$Utf8Bom = New-Object Text.UTF8Encoding $true
. (Join-Path $PSScriptRoot 'mailer.ps1')
# Automatic updates (update.ps1): signed releases from GitHub. An older copy without update.ps1 just runs.
$HdLoaded = $false
$UpdPath = Join-Path $PSScriptRoot 'update.ps1'
if (Test-Path -LiteralPath $UpdPath) { try { . $UpdPath; $HdLoaded = $true } catch { } }
$AppVersion = if ($HdLoaded) { Get-HdVersion $PSScriptRoot } else { '0.0' }
$UpdStage = Join-Path $BaseDir 'update'

$DataDir = Join-Path $BaseDir 'data'
$ReportDir = Join-Path $BaseDir 'reports'
$Outbox = Join-Path $ReportDir 'outbox'
$SentDir = Join-Path $ReportDir 'sent'
$ConfigPath = Join-Path $BaseDir 'config.json'
$SecretPath = Join-Path $BaseDir 'secret.bin'
$StatePath = Join-Path $BaseDir 'state.json'
$LogPath = Join-Path $BaseDir 'monitor.log'
$FlagReport = Join-Path $BaseDir 'report-now.flag'
$FlagStop = Join-Path $BaseDir 'stop.flag'
foreach ($d in $BaseDir, $DataDir, $ReportDir, $Outbox, $SentDir) {
    if (-not (Test-Path -LiteralPath $d)) { New-Item -ItemType Directory -Path $d -Force | Out-Null }
}

# What every data file and column means, for a person or an AI given the data folder or a report archive: README.md
# in data\ and in each archive. The text ships with the program (lib\DATA-README.md), so updates keep it current.
$DataReadme = Join-Path $PSScriptRoot 'lib\DATA-README.md'
function Copy-DataReadme([string]$Dest) {
    if (-not (Test-Path -LiteralPath $DataReadme)) { return }
    try {
        $t = Join-Path $Dest 'README.md'
        if ((Test-Path -LiteralPath $t) -and (Get-FileHash -LiteralPath $t).Hash -eq (Get-FileHash -LiteralPath $DataReadme).Hash) { return }
        Copy-Item -LiteralPath $DataReadme -Destination $t -Force -ErrorAction Stop
    } catch { }
}
Copy-DataReadme $DataDir

function Write-Log([string]$Text) {
    try {
        if ((Test-Path -LiteralPath $LogPath) -and (Get-Item -LiteralPath $LogPath).Length -gt 1MB) {
            Move-Item -LiteralPath $LogPath -Destination ($LogPath -replace '\.log$', '.old.log') -Force
        }
        [IO.File]::AppendAllText($LogPath, ('{0} {1}{2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Text, "`r`n"))
    } catch { }
}

# A single letter with the stored settings: the window uses it to check Gmail and to send the one-off report.
if ($TestMail) {
    $res = Join-Path $BaseDir 'mail-result.txt'
    try {
        $cfg = Read-MonitorConfig $ConfigPath
        if ($To) { $cfg.mailTo = $To }
        $pass = Read-MailSecret $SecretPath
        if (-not $pass) { throw 'no Gmail app password stored' }
        $subj = if ($Subject) { $Subject } else { 'Ноутбук {0}: моніторинг увімкнено' -f $env:COMPUTERNAME }
        $body = if ($BodyFile -and (Test-Path -LiteralPath $BodyFile)) { [IO.File]::ReadAllText($BodyFile) } else {
            ("Фоновий моніторинг ноутбука {0} увімкнено.`r`n`r`nЩоденні звіти надходитимуть на цю адресу приблизно о {1}:00. " +
             "Якщо в цей час ноутбук буде вимкнений, звіт прийде після наступного ввімкнення.") -f $env:COMPUTERNAME, $cfg.reportHour
        }
        Send-HeatMail -Config $cfg -Password $pass -Subject $subj -Body $body -Attachments @($Attach | Where-Object { $_ })
        [IO.File]::WriteAllText($res, 'OK')
        exit 0
    } catch {
        [IO.File]::WriteAllText($res, ('ERR ' + $_), (New-Object Text.UTF8Encoding $false))
        exit 1
    }
}

# One monitor per data folder.
$MutexName = 'Local\HeatDiagMonitor-' + ([BitConverter]::ToString(([Security.Cryptography.MD5]::Create()).ComputeHash([Text.Encoding]::UTF8.GetBytes($BaseDir.ToLowerInvariant()))) -replace '-', '').Substring(0, 12)
$Mutex = New-Object Threading.Mutex($false, $MutexName)
$Owned = $false
try { $Owned = $Mutex.WaitOne(0) } catch [Threading.AbandonedMutexException] { $Owned = $true }
if (-not $Owned) {
    if ($ReportNow) { New-Item -ItemType File -Path $FlagReport -Force | Out-Null; 'The monitor is running: it will build and send a report within a few seconds.' }
    exit 0
}

# ------------------------------------------------------------------ settings and state
$Cfg = Read-MonitorConfig $ConfigPath
$Interval = if ($IntervalSec -gt 0) { $IntervalSec } elseif ([int]$Cfg.intervalSec -ge 5) { [int]$Cfg.intervalSec } else { 10 }
$NLogical = [Environment]::ProcessorCount
$TimeFmt = 'yyyy-MM-dd HH:mm:ss'

function ConvertTo-Time([string]$S) {
    $t = [datetime]::MinValue
    if ($S -and [datetime]::TryParseExact($S, $TimeFmt, $Inv, [Globalization.DateTimeStyles]::None, [ref]$t)) { return $t }
    $null
}
function Format-Time([datetime]$T) { $T.ToString($TimeFmt, $Inv) }

$State = [ordered]@{
    version = 1; pid = $PID; started = Format-Time (Get-Date); lastSample = ''; interval = $Interval
    lastReport = ''; nextReport = ''; lastReportFile = ''; lastReportSubject = ''
    lastSendOk = $null; lastSendAt = ''; lastSendError = ''; outbox = 0; meCpuPct = $null; meMemMB = $null; running = $true
    appVersion = $AppVersion; lastUpdateCheck = ''; lastUpdateError = ''
    alertLast = @{}; alertDay = ''; alertDayN = 0; lastCrashCheck = ''; lastSelfTest = ''; selfTestTry = ''; zoneFlat = $false
    ssd = @{}; lastDiskLog = ''; spaceLow = ''; lastWheaCheck = ''; whea = @{}; lastBattery = ''
}
$PrevLastSample = $null
if (Test-Path -LiteralPath $StatePath) {
    try {
        $old = [IO.File]::ReadAllText($StatePath) | ConvertFrom-Json
        foreach ($k in 'lastReport', 'lastReportFile', 'lastReportSubject', 'lastSendOk', 'lastSendAt', 'lastSendError', 'alertDay', 'alertDayN', 'lastCrashCheck', 'lastSelfTest', 'selfTestTry', 'zoneFlat', 'lastDiskLog', 'spaceLow', 'lastWheaCheck', 'lastBattery') { if ($null -ne $old.$k) { $State[$k] = $old.$k } }
        if ($old.alertLast) { foreach ($p in $old.alertLast.PSObject.Properties) { $State.alertLast[$p.Name] = [string]$p.Value } }
        if ($old.whea) { foreach ($p in $old.whea.PSObject.Properties) { $State.whea[$p.Name] = [string]$p.Value } }   # hardware error -> its last letter
        # per SSD (by serial): the values the last urgent letter was about, so a letter goes once per change
        if ($old.ssd) { foreach ($p in $old.ssd.PSObject.Properties) { $v = $p.Value; $State.ssd[$p.Name] = @{ Media = $v.Media; Wear = $v.Wear; Warn = $v.Warn } } }
        $PrevLastSample = ConvertTo-Time ([string]$old.lastSample)
    } catch { }
}
if (-not (ConvertTo-Time $State.lastReport)) { $State.lastReport = Format-Time (Get-Date) }

function Get-NextReport {
    $last = ConvertTo-Time $State.lastReport
    if ($ReportEveryMinutes -gt 0) { return $last.AddMinutes($ReportEveryMinutes) }
    $s = $last.Date.AddHours([int]$Cfg.reportHour)
    if ($s -le $last) { $s = $s.AddDays(1) }
    $s
}

function Save-State {
    $State.nextReport = Format-Time (Get-NextReport)
    $State.outbox = @(Get-ChildItem -LiteralPath $Outbox -Filter *.zip -ErrorAction SilentlyContinue).Count
    try {
        $tmp = $StatePath + '.tmp'
        [IO.File]::WriteAllText($tmp, (([pscustomobject]$State) | ConvertTo-Json -Depth 4), (New-Object Text.UTF8Encoding $false))
        Move-Item -LiteralPath $tmp -Destination $StatePath -Force
    } catch { }
}

# ------------------------------------------------------------------ data files
$SampleCols = 'Time', 'CpuPct', 'FreqMHz', 'PerfPct', 'LimitPct', 'DpcPct', 'IntPct', 'ZoneC', 'PassivePct', 'PkgW', 'SsdC',
    'MemFreeMB', 'CommitPct', 'PageReadsSec', 'DiskBusyPct', 'DiskLatMs', 'DiskQueue', 'DiskMBs', 'GpuPct',
    'Power', 'BattPct', 'Saver', 'PowerMode', 'IdleSec', 'App', 'MaxLateMs', 'HungWin', 'Top', 'TopIo', 'TopMem',
    'GpuIntPct', 'GpuDisPct', 'GpuDisC', 'GpuTop', 'DiskWrMBs', 'SysFreeGB', 'SysSizeGB'
$ProcCols = 'Time', 'Name', 'Cpu', 'IoMBs', 'Idle', 'Detail', 'WrMBs'
$EpisodeCols = 'Start', 'Seconds', 'Kind', 'Process'
$DeviceCols = 'Time', 'Name', 'Class', 'Code', 'Problem', 'HardwareId'
$BatteryCols = 'Time', 'Battery', 'DesignWh', 'FullWh', 'HealthPct', 'Cycles'
$BatteryPath = Join-Path $DataDir 'battery.csv'   # one row a day, one file for all days: the trend takes months

function ConvertTo-CsvField($V) {
    if ($null -eq $V) { return '' }
    if ($V -is [double] -or $V -is [single] -or $V -is [decimal]) {
        if ([double]::IsNaN([double]$V)) { return '' }
        return ([double]$V).ToString('0.##', $Inv)
    }
    if ($V -is [bool]) { return $(if ($V) { '1' } else { '0' }) }
    $s = [string]$V
    if ($s -match '[",\r\n]') { return '"' + $s.Replace('"', '""') + '"' }
    $s
}

$HeaderOk = New-Object 'Collections.Generic.HashSet[string]'
function Add-DataLines([string]$Kind, [string[]]$Cols, [datetime]$When, $Rows) {
    if ($null -eq $Rows -or $Rows.Count -eq 0) { return }   # .Count, not @(): @() of a List of arrays fails in PS 5.1
    $path = Join-Path $DataDir ('{0}-{1}.csv' -f $Kind, $When.ToString('yyyy-MM-dd', $Inv))
    $sb = New-Object Text.StringBuilder
    $head = $Cols -join ','
    if (-not [IO.File]::Exists($path)) { [void]$sb.Append($head).Append("`r`n") }
    elseif (-not $script:HeaderOk.Contains($path)) {
        # A day file started by an older version has fewer columns (new ones are only ever appended):
        # put the new header on it, so the old rows read with the new columns empty.
        try {
            $lines = [IO.File]::ReadAllLines($path, $Utf8Bom)
            if ($lines.Count -and $lines[0] -ne $head -and $head.StartsWith($lines[0] + ',')) { $lines[0] = $head; [IO.File]::WriteAllLines($path, $lines, $Utf8Bom) }
        } catch { }
    }
    [void]$script:HeaderOk.Add($path)
    foreach ($r in $Rows) { [void]$sb.Append((@($r | ForEach-Object { ConvertTo-CsvField $_ }) -join ',')).Append("`r`n") }
    try { [IO.File]::AppendAllText($path, $sb.ToString(), $Utf8Bom) } catch { Write-Log ('write failed: ' + $_.Exception.Message) }
}

function Add-Episode([datetime]$Start, [double]$Seconds, [string]$Kind, [string]$What) {
    Add-DataLines 'episodes' $EpisodeCols $Start @(, @((Format-Time $Start), [math]::Round($Seconds, 1), $Kind, $What))
}

# ------------------------------------------------------------------ native helper, priority, counters
try {
    if (-not ('HeatDiag.Watch' -as [type])) { Add-Type -TypeDefinition ([IO.File]::ReadAllText((Join-Path $PSScriptRoot 'HeatDiag.cs'))) -ErrorAction Stop }
} catch {
    Write-Log ('cannot compile HeatDiag.cs: ' + $_.Exception.Message)
    exit 1
}
# Stay out of the way: below-normal priority and Windows efficiency mode. The freeze-watch thread opts out of both.
try { [Diagnostics.Process]::GetCurrentProcess().PriorityClass = [Diagnostics.ProcessPriorityClass]::BelowNormal } catch { }
$EcoOk = [HeatDiag.Native]::EcoMode()

$C = [ordered]@{
    CpuTime   = '\Processor Information(_Total)\% Processor Time'
    CpuPerf   = '\Processor Information(_Total)\% Processor Performance'
    CpuBase   = '\Processor Information(_Total)\Processor Frequency'
    CpuActual = '\Processor Information(_Total)\Actual Frequency'
    CpuLimit  = '\Processor Information(_Total)\% Performance Limit'
    CpuDpc    = '\Processor Information(_Total)\% DPC Time'
    CpuInt    = '\Processor Information(_Total)\% Interrupt Time'
    TzHp      = '\Thermal Zone Information(*)\High Precision Temperature'
    TzTemp    = '\Thermal Zone Information(*)\Temperature'
    TzPassive = '\Thermal Zone Information(*)\% Passive Limit'
    Energy    = '\Energy Meter(*)\Power'
    MemAvail  = '\Memory\Available MBytes'
    MemCommit = '\Memory\% Committed Bytes In Use'
    MemReads  = '\Memory\Page Reads/sec'
    DiskIdle  = '\PhysicalDisk(_Total)\% Idle Time'
    DiskLat   = '\PhysicalDisk(_Total)\Avg. Disk sec/Transfer'
    DiskQueue = '\PhysicalDisk(_Total)\Current Disk Queue Length'
    DiskBytes = '\PhysicalDisk(_Total)\Disk Bytes/sec'
    DiskWr    = '\PhysicalDisk(*)\Disk Write Bytes/sec'   # per disk ("0 C:") and _Total
    ProcCpu   = '\Process(*)\% Processor Time'
    ProcIo    = '\Process(*)\IO Data Bytes/sec'
    ProcWr    = '\Process(*)\IO Write Bytes/sec'
    ProcMem   = '\Process(*)\Working Set - Private'
    ProcId    = '\Process(*)\ID Process'
}
$Pdh = New-Object HeatDiag.PdhSampler
$CAll = [ordered]@{}; foreach ($k in $C.Keys) { $CAll[$k] = $C[$k] }
$Missing = @()
foreach ($k in @($C.Keys)) { if (-not $Pdh.Add($C[$k])) { $Missing += $k; $C.Remove($k) } }
if ($Missing.Count) { Write-Log ('counters not available: ' + ($Missing -join ', ') + ' (' + (@($Missing | ForEach-Object { $CAll[$_] }) -join '; ') + ')') }
# When counters went missing or came back, for the report: it says which data it does not have instead of showing
# zeros or dashes as if they were measured.
$CounterLog = New-Object Collections.Generic.List[object]
if ($Missing.Count) { $CounterLog.Add(@{ T = Get-Date; Back = $false; Keys = @($Missing) }) }
# Without the counters of processes the programs are read from the system's own table (HeatDiag.ProcTable).
$ProcTab = $null
function Set-ProcTable {
    $script:ProcTab = $null
    if ($Missing -notcontains 'ProcCpu') { return }
    try { $t = New-Object HeatDiag.ProcTable; if ($t.Collect()) { $script:ProcTab = $t; Write-Log 'processes: read from the system table instead of the counters' } } catch { Write-Log ('processes: no system table: ' + $_.Exception.Message) }
}
Set-ProcTable
# Counters missing at the start are tried again every 10 min: right after logon some are not ready yet, and a broken
# counter registry ("lodctr /R" repairs it) comes back without restarting the monitor.
function Add-MissingCounters {
    $back = @(foreach ($k in @($script:Missing)) { if ($Pdh.Add($CAll[$k])) { $C[$k] = $CAll[$k]; $k } })
    if ($back.Count) {
        $script:Missing = @($script:Missing | Where-Object { $back -notcontains $_ })
        $null = $Pdh.Collect()
        $CounterLog.Add(@{ T = Get-Date; Back = $true; Keys = $back })
        Write-Log ('counters back: ' + ($back -join ', '))
        if ($back -contains 'ProcCpu') { Set-ProcTable }
    }
}
# What a missing core counter takes away from the report (the energy meter or high-precision zone temperature is
# simply absent on many laptops and says nothing).
function Get-MissingCoreText {
    $g = New-Object Collections.Generic.List[string]
    if (@($Missing | Where-Object { $_ -like 'Mem*' }).Count) { $g.Add('памʼять') }
    if (@($Missing | Where-Object { $_ -like 'Disk*' }).Count) { $g.Add('диски') }
    if (-not $ProcTab -and @($Missing | Where-Object { $_ -like 'Proc*' }).Count) { $g.Add('процеси') }
    if (@($Missing | Where-Object { $_ -like 'CpuTime' -or $_ -like 'CpuPerf' }).Count) { $g.Add('процесор') }
    $g -join ', '
}
# GPU engines are many counters: read them once a minute (the value is the average over that minute).
$PdhGpu = New-Object HeatDiag.PdhSampler
$GpuOk = $PdhGpu.Add('\GPU Engine(*)\Utilization Percentage')
$null = $Pdh.Collect()
if ($GpuOk) { $null = $PdhGpu.Collect() }

function Read-Series([string]$Key) {
    if ($ProcTab -and $Key -like 'Proc*') { return $ProcTab.Read($Key) }
    if ($C.Contains($Key)) { return $Pdh.Read($C[$Key]) }
    $null
}
function Read-Total([string]$Key) {
    $s = Read-Series $Key
    if ($s -and $s.Values.Length -and -not [double]::IsNaN($s.Values[0])) { return $s.Values[0] }
    $null
}

# SSD temperature through smartctl, once a minute (NVMe answers without admin rights). The same call gives the
# drive's health (lifetime writes, wear, errors): the latest is kept for the hourly disk log.
$SmartExe = Join-Path $PSScriptRoot 'tools\smartctl.exe'
$SsdDevs = @()
if (Test-Path -LiteralPath $SmartExe) {
    try {
        $scan = (& $SmartExe --scan-open -j 2>$null) -join "`n" | ConvertFrom-Json -ErrorAction Stop
        $SsdDevs = @($scan.devices | Where-Object { $_.type -match 'nvme' -or $_.type -eq 'ata' })
    } catch { }
}
$SsdAll = $SsdDevs   # kept when slow readings switch the minute temperature off: the hourly log still reads them
$SsdHealth = @{}     # device name -> @{ At; H = ConvertFrom-SmartJson }
$DriveMedia = @{}    # device name -> 'SSD', 'HDD' or '' (as Windows says; NVMe drives are always SSDs)
function Read-SmartDevice($D) {
    try {
        $o = (& $SmartExe -i -A -j -d $D.type $D.name 2>$null) -join "`n" | ConvertFrom-Json -ErrorAction Stop
        if (-not $DriveMedia.ContainsKey([string]$D.name)) {
            $DriveMedia[[string]$D.name] = if ($D.type -match 'nvme') { 'SSD' } else { Get-DriveMedia ([string]$D.name) ([string]$o.model_name) (Get-DiskInventory) }
        }
        $h = ConvertFrom-SmartJson $o ([string]$D.name) $DriveMedia[[string]$D.name]
        if ($h) { $script:SsdHealth[[string]$D.name] = @{ At = Get-Date; H = $h } }
        return $o
    } catch { }
    $null
}
# A slow smartctl (the laptop is under heavy load) pauses SSD readings for 10 min; three slow runs in a row turn them off.
$SsdPauseUntil = [datetime]::MinValue
$SsdSlowRuns = 0
function Get-SsdTemp {
    if (-not $SsdDevs.Count -or (Get-Date) -lt $script:SsdPauseUntil) { return $null }
    $max = $null
    $t = [Diagnostics.Stopwatch]::StartNew()
    foreach ($d in $SsdDevs) {
        # A hard disk is asked once, then only by the hourly disk log: a question every minute would keep it from ever
        # going to sleep. Its temperature is no SSD temperature either.
        if ([string]$SsdHealth[[string]$d.name].H.Media -eq 'HDD') { continue }
        $o = Read-SmartDevice $d
        if ($o -and [string]$SsdHealth[[string]$d.name].H.Media -ne 'HDD') {
            $c = $o.temperature.current
            if ($null -ne $c -and ($null -eq $max -or $c -gt $max)) { $max = [double]$c }
        }
    }
    if ($t.ElapsedMilliseconds -gt 3000) {
        $script:SsdSlowRuns++
        if ($script:SsdSlowRuns -ge 3) { $script:SsdDevs = @(); Write-Log ('SSD temperature off: smartctl was slow 3 times in a row, last {0} ms' -f $t.ElapsedMilliseconds) }
        else { $script:SsdPauseUntil = (Get-Date).AddMinutes(10); Write-Log ('SSD temperature paused for 10 min: smartctl took {0} ms' -f $t.ElapsedMilliseconds) }
    } else { $script:SsdSlowRuns = 0 }
    $max
}

# Integrated and discrete video separately (the discrete one also gives its temperature while busy), plus the top process.
function Get-GpuInfo {
    $r = @{ Max = $null; Int = $null; Dis = $null; DisC = $null; Top = '' }
    if (-not $GpuOk) { return $r }
    $null = $PdhGpu.Collect()
    $s = $PdhGpu.Read('\GPU Engine(*)\Utilization Percentage')
    $r.Max = Get-GpuPct $s
    try {
        $best = $null
        foreach ($g in [HeatDiag.Gpus]::Measure($s.Names, $s.Values, $true)) {
            if ($g.Kind -eq 'integrated') { if ($null -eq $r.Int -or $g.Pct -gt $r.Int) { $r.Int = [math]::Round($g.Pct, 1) } }
            else {
                if ($null -eq $r.Dis -or $g.Pct -gt $r.Dis) { $r.Dis = [math]::Round($g.Pct, 1) }
                if (-not [double]::IsNaN($g.TempC)) { $r.DisC = $g.TempC }
            }
            if ($g.TopPid -and $g.TopPidPct -ge 5 -and ($null -eq $best -or $g.TopPidPct -gt $best.TopPidPct)) { $best = $g }
        }
        if ($best) {
            $pn = try { (Get-Process -Id $best.TopPid -ErrorAction Stop).ProcessName } catch { 'pid' + $best.TopPid }
            $r.Top = '{0}:{1}' -f $pn, ([double]$best.TopPidPct).ToString('0', $Inv)
        }
    } catch { }
    $r
}
function Get-GpuPct($s) {
    $eng = @{}
    for ($i = 0; $i -lt $s.Names.Length; $i++) {
        $v = $s.Values[$i]
        # > 1000 %: a counter glitch (Windows sometimes returns values like 3e12), not real load
        if ([double]::IsNaN($v) -or $v -le 0 -or $v -gt 1000) { continue }
        if ($s.Names[$i] -match '_luid_(.+?)_phys_(\d+)_eng_(\d+)_') { $k = $Matches[1] + $Matches[2] + $Matches[3]; $eng[$k] = [double]$eng[$k] + $v }
    }
    $max = 0.0
    foreach ($v in $eng.Values) { if ($v -gt $max) { $max = $v } }
    [math]::Min(100.0, [double]$max)   # 100.0: with an int 100 PowerShell picks Min(int, int) and throws on a huge value
}

# For a busy script host or service host: which script / services it runs and who started it, so the report can say
# "powershell (DiskWatch.ps1 ← svchost)". Only a file name and the parent's name are kept, never the command line
# (it can hold passwords). Looked up once per process (cached 10 min), only while it uses 1%+ of the whole CPU.
$TagRx = '^(powershell|pwsh|cmd|wscript|cscript|mshta|python\d*|pythonw\d*|node|java|javaw|rundll32|regsvr32|svchost|dllhost|msiexec)$'
$TagCache = @{}
function Get-ProcTag([int]$ProcId, [string]$Name) {
    $c = $script:TagCache[$ProcId]
    if ($c -and $c.Name -eq $Name -and ((Get-Date) - $c.At).TotalMinutes -lt 10) { return $c.Tag }
    $tag = ''
    try {
        if ($ProcId -eq $PID) { $tag = 'цей монітор' }
        else {
            $p = Get-CimInstance Win32_Process -Filter "ProcessId=$ProcId" -Property CommandLine, ParentProcessId -ErrorAction Stop
            $parent = ''
            if ($p.ParentProcessId) { try { $parent = (Get-Process -Id $p.ParentProcessId -ErrorAction Stop).ProcessName } catch { } }
            if ($Name -eq 'svchost') {
                $what = (@(Get-CimInstance Win32_Service -Filter "ProcessId=$ProcId" -Property Name -ErrorAction Stop | ForEach-Object { $_.Name } | Select-Object -First 3)) -join '+'
                $parent = ''
            } else {
                $cl = [string]$p.CommandLine
                $what = if (-not $cl) { 'з правами адміністратора' }
                    elseif ($cl -match '(?i)([^\\/"''\s]+\.(ps1|psm1|py|pyw|js|mjs|cjs|jar|bat|cmd|vbs|vbe|wsf|hta|dll))\b') { $Matches[1] }
                    elseif ($cl -match '(?i)\s-(e|ec|enc|encodedcommand)\s') { '-EncodedCommand' }
                    elseif ($cl -match '(?i)\s(-c|-command|/c)\s') { 'команда' }
                    else { '' }
            }
            $tag = (@($what, $(if ($parent) { '← ' + $parent } else { '' })) | Where-Object { $_ }) -join ' '
        }
    } catch { $tag = '' }
    $tag = ($tag -replace '[,;"\r\n]', ' ').Trim()
    if ($script:TagCache.Count -gt 300) { $script:TagCache.Clear() }
    $script:TagCache[$ProcId] = @{ Name = $Name; Tag = $tag; At = Get-Date }
    $tag
}

$MinerRx = 'xmrig|xmr-stak|nbminer|t-rex|phoenixminer|lolminer|gminer|nanominer|cpuminer|minerd|ccminer|srbminer|teamredminer|ethminer|nicehash|excavator|claymore|wildrig|coinminer'
$MinerPorts = 3333, 3334, 3335, 3336, 4444, 5555, 6666, 7777, 8888, 9999, 10128, 10343, 13333, 14433, 14444, 15555, 17777, 18081, 20535, 45560, 45700
$SeenNames = @{}
$SeenPool = @{}

# A trojan miner stops as soon as Task Manager opens and goes on after it is closed, so the owner sees a quiet laptop.
# Compared here: the minute before a process viewer opened, the time it was open and the three minutes after it closed.
$Viewers = @{ Taskmgr = 1; procexp = 1; procexp64 = 1; ProcessHacker = 1; SystemInformer = 1; perfmon = 1; AnVir = 1 }
function New-HideWatch { @{ Phase = ''; Prev = New-Object Collections.Generic.List[object]; Open = New-Object Collections.Generic.List[object]; After = New-Object Collections.Generic.List[object]; Cand = $null; At = $null; End = $null; Fast = $false } }
# The load of one program in one sample, in percent: of the CPU, or of the graphics card (only its busiest program is known).
function Get-HideShare($X, [string]$Kind, [string]$Name) {
    if ($Kind -eq 'CPU') { return [double]$X.Procs[$Name] }
    if ($X.GpuApp -eq $Name) { [double]$X.Gpu } else { 0.0 }
}
function Get-HideMean($List, [string]$Kind, [string]$Name) { [double](@($List | ForEach-Object { Get-HideShare $_ $Kind $Name }) | Measure-Object -Average).Average }
# The program whose load fell when the viewer opened, or nothing. The one in front before that does not count: games and
# players slow down by themselves when another window covers them.
function Get-HideCandidate($H) {
    if ($H.Open.Count -lt 2) { return }
    $front = @($H.Prev | ForEach-Object { $_.App }) + 'MsMpEng'
    $best = $null
    $names = @(foreach ($n in @($H.Prev | ForEach-Object { $_.Procs.Keys } | Select-Object -Unique)) { , @('CPU', $n) }) + @(foreach ($n in @($H.Prev | ForEach-Object { $_.GpuApp } | Where-Object { $_ } | Select-Object -Unique)) { , @('GPU', $n) })
    foreach ($p in $names) {
        if ($front -contains $p[1]) { continue }
        $b = Get-HideMean $H.Prev $p[0] $p[1]
        if ($b -lt 20) { continue }
        $o = Get-HideMean $H.Open $p[0] $p[1]
        if ($o -le 0.3 * $b -and ($null -eq $best -or $b - $o -gt $best.Before - $best.Open)) { $best = @{ Kind = $p[0]; Name = $p[1]; Before = $b; Open = $o } }
    }
    $best
}
# $X: Time, Gpu and GpuApp (the busiest program there), App (in front), Idle (s), Procs (name -> % of the CPU),
# Open (a viewer is running). Returns an episode (Start, Seconds, What) when a hiding program was seen.
function Step-HideWatch($H, $X) {
    $done = $false
    switch ($H.Phase) {
        '' {
            if (-not $X.Open) {
                # after minutes without the user Windows does its own work and drops it when they come back: not counted
                if ($X.Idle -ge 180) { $H.Prev.Clear() } else { $H.Prev.Add($X); if ($H.Prev.Count -gt 6) { $H.Prev.RemoveAt(0) } }
                return
            }
            # this first sample is half before and half after: left out
            if ($H.Prev.Count -ge 3) { $H.Phase = 'open'; $H.At = $X.Time; $H.Open.Clear(); $H.After.Clear(); $H.Cand = $null; $H.Fast = [double]$H.Prev[$H.Prev.Count - 1].Gpu -ge 20 }
            else { $H.Phase = 'skip' }
        }
        'skip' { if (-not $X.Open) { $H.Phase = ''; $H.Prev.Clear() } }
        'open' {
            if ($X.Open) { if ($H.Open.Count -lt 12) { $H.Open.Add($X) } else { $H.Fast = $false } }
            else {
                $H.End = $X.Time; $H.Cand = Get-HideCandidate $H
                if ($H.Cand) { $H.Phase = 'after'; $H.Fast = $H.Cand.Kind -eq 'GPU' } else { $done = $true }
            }
        }
        'after' {
            if ($X.Open) { $done = $true } else {
                $H.After.Add($X)
                $n = $H.After.Count
                # half a minute at its former load, or three minutes without it
                $done = $n -ge 18 -or ($n -ge 3 -and (Get-HideMean $H.After.GetRange($n - 3, 3) $H.Cand.Kind $H.Cand.Name) -ge 0.7 * $H.Cand.Before)
            }
        }
    }
    if (-not $done) { return }
    $res = $null
    if ($H.Cand) {
        $c = $H.Cand; $back = $null
        for ($i = 0; $i + 3 -le $H.After.Count; $i++) { $m3 = Get-HideMean $H.After.GetRange($i, 3) $c.Kind $c.Name; if ($null -eq $back -or $m3 -gt $back) { $back = $m3 } }
        $res = [pscustomobject]@{ Start = $H.At; Seconds = ($H.End - $H.At).TotalSeconds; What = ('{0}: {1} {2}->{3}->{4}' -f $c.Name, $c.Kind, [math]::Round($c.Before), [math]::Round($c.Open), $(if ($null -ne $back) { [math]::Round($back) } else { '-' })) }
    }
    $H.Phase = if ($X.Open) { 'skip' } else { '' }
    $H.Prev.Clear(); $H.Open.Clear(); $H.After.Clear(); $H.Cand = $null; $H.Fast = $false
    if ($res) { $res }
}
# What the report says about it. $Eps: 'hide' episodes of the last week; $From: start of the report's own period.
# One time may be a coincidence (a program finished its work just then); a load that also comes back twice is not.
function Get-HideSection($Eps, [datetime]$From) {
    $res = @{ Flags = @(); Suspect = $false }
    $list = @(foreach ($e in @($Eps)) {
            if ($e -and [string]$e.Process -match '^(.+): (CPU|GPU) (\d+)->(\d+)->(\d+|-)$') {
                [pscustomobject]@{ Name = $Matches[1]; Kind = $(if ($Matches[2] -eq 'CPU') { 'процесора' } else { 'відеоядра' }); Before = [int]$Matches[3]; Open = [int]$Matches[4]; After = $Matches[5]; Back = ($Matches[5] -ne '-' -and [int]$Matches[5] -ge 0.6 * [int]$Matches[3]); Time = ConvertTo-Time ([string]$e.Start) }
            }
        })
    foreach ($g in @($list | Group-Object Name)) {
        if (-not @($g.Group | Where-Object { $_.Time -ge $From }).Count) { continue }
        $back = @($g.Group | Where-Object { $_.Back })
        $x = if ($back.Count) { $back[-1] } else { $g.Group[-1] }
        $what = 'навантаження {0} від «{1}» впало з {2}% до {3}%, щойно відкрили Диспетчер завдань{4}' -f $x.Kind, $g.Name, $x.Before, $x.Open, $(if ($x.Back) { ', і повернулося до {0}%, коли його закрили' -f $x.After } else { '' })
        if ($back.Count -ge 2) {
            $res.Suspect = $true
            $res.Flags += 'Схоже на майнер, який ховається: {0}. За тиждень так було {1} {2}. Запустіть разову перевірку (вкладка «Разова перевірка»): вона покаже, що це за програма і що робити далі.' -f $what, $back.Count, (Get-Plural $back.Count 'раз' 'рази' 'разів')
        } elseif ($back.Count -or $g.Count -ge 2) {
            $res.Flags += 'Варто перевірити: {0}. Це може бути збіг. Коли ноутбук знову зашумить, відкрийте Диспетчер завдань на хвилину, закрийте й подивіться завтрашній звіт.' -f $what
        }
    }
    $res
}

function Get-Sample {
    $null = $Pdh.Collect()
    if ($ProcTab) { $null = $ProcTab.Collect() }
    $m = [ordered]@{}
    $m.CpuPct = Read-Total 'CpuTime'
    $m.PerfPct = Read-Total 'CpuPerf'
    $actual = Read-Total 'CpuActual'
    $base = Read-Total 'CpuBase'
    $m.FreqMHz = if ($actual -gt 0) { $actual } elseif ($base -and $null -ne $m.PerfPct) { $base * $m.PerfPct / 100 } else { $null }
    $m.LimitPct = Read-Total 'CpuLimit'
    $m.DpcPct = Read-Total 'CpuDpc'
    $m.IntPct = Read-Total 'CpuInt'

    $zone = $null
    $hp = Read-Series 'TzHp'
    $useHp = $hp -and $hp.Names.Length
    $src = if ($useHp) { $hp } else { Read-Series 'TzTemp' }
    if ($src) {
        foreach ($v in $src.Values) {
            if ([double]::IsNaN($v) -or $v -le 0) { continue }
            $t = if ($useHp) { $v / 10 - 273.15 } else { $v - 273.15 }
            if ($null -eq $zone -or $t -gt $zone) { $zone = $t }
        }
    }
    $m.ZoneC = $zone
    $pass = $null
    $ps = Read-Series 'TzPassive'
    if ($ps) { foreach ($v in $ps.Values) { if (-not [double]::IsNaN($v) -and ($null -eq $pass -or $v -lt $pass)) { $pass = $v } } }
    $m.PassivePct = $pass

    $pkg = $null
    $e = Read-Series 'Energy'
    if ($e) {
        for ($i = 0; $i -lt $e.Names.Length; $i++) {
            if ($e.Names[$i] -match '_pkg$' -and -not [double]::IsNaN($e.Values[$i])) { $pkg = [double]$pkg + $e.Values[$i] / 1000 }
        }
    }
    $m.PkgW = $pkg
    $m.MemFreeMB = Read-Total 'MemAvail'
    $m.CommitPct = Read-Total 'MemCommit'
    $m.PageReadsSec = Read-Total 'MemReads'
    $idle = Read-Total 'DiskIdle'
    $m.DiskBusyPct = if ($null -ne $idle) { [math]::Max(0, 100 - $idle) } else { $null }
    $lat = Read-Total 'DiskLat'
    $m.DiskLatMs = if ($null -ne $lat) { $lat * 1000 } else { $null }
    $m.DiskQueue = Read-Total 'DiskQueue'
    $db = Read-Total 'DiskBytes'
    $m.DiskMBs = if ($null -ne $db) { $db / 1MB } else { $null }
    # writes per physical disk (instance "0 C:": the number is the disk's) and all together
    $m.DiskWrMBs = $null; $m.DiskWr = @{}
    $dw = Read-Series 'DiskWr'
    if ($dw) {
        for ($i = 0; $i -lt $dw.Names.Length; $i++) {
            $v = $dw.Values[$i]
            if ([double]::IsNaN($v)) { continue }
            if ($dw.Names[$i] -eq '_Total') { $m.DiskWrMBs = $v / 1MB }
            elseif ($dw.Names[$i] -match '^(\d+)') { $m.DiskWr[[int]$Matches[1]] = $v / 1MB }
        }
    }

    # Processes: % of the whole CPU, several instances of one program added up.
    $procs = @{}
    $memBy = @{}
    $m.Viewer = $false
    $cpu = Read-Series 'ProcCpu'
    $io = Read-Series 'ProcIo'
    $wr = Read-Series 'ProcWr'
    $mem = Read-Series 'ProcMem'
    $ids = Read-Series 'ProcId'
    if ($cpu) {
        $nId = if ($ids) { $ids.Names.Length } else { 0 }
        $nIo = if ($io) { $io.Names.Length } else { 0 }
        $nWr = if ($wr) { $wr.Names.Length } else { 0 }
        $nMem = if ($mem) { $mem.Names.Length } else { 0 }
        for ($i = 0; $i -lt $cpu.Names.Length; $i++) {
            $n = $cpu.Names[$i]
            if ($n -eq '_Total' -or $n -eq 'Idle') { continue }
            $c = $cpu.Values[$i]
            if ([double]::IsNaN($c)) { $c = 0 }
            $o = 0.0
            if ($i -lt $nIo -and $io.Names[$i] -eq $n -and -not [double]::IsNaN($io.Values[$i])) { $o = $io.Values[$i] }
            $w = 0.0
            if ($i -lt $nWr -and $wr.Names[$i] -eq $n -and -not [double]::IsNaN($wr.Values[$i])) { $w = $wr.Values[$i] }
            $name = $n -replace '#\d+$', ''
            if ($i -lt $nMem -and $mem.Names[$i] -eq $n -and -not [double]::IsNaN($mem.Values[$i])) { $memBy[$name] = [double]$memBy[$name] + $mem.Values[$i] / 1MB }
            if ($Viewers.ContainsKey($name)) { $m.Viewer = $true }
            if (-not $SeenNames.ContainsKey($name)) {
                $SeenNames[$name] = 1
                if ($name -match $MinerRx) { Add-Episode (Get-Date) 0 'suspect' $name }
            }
            if ($c -lt 0.05 -and $o -lt 10KB) { continue }
            $p = $procs[$name]
            if (-not $p) { $p = @{ Cpu = 0.0; Io = 0.0; Wr = 0.0; Parts = @{} }; $procs[$name] = $p }
            $share = $c / $NLogical
            $p.Cpu += $share
            $p.Io += $o / 1MB
            $p.Wr += $w / 1MB
            $tag = ''
            if ($share -ge 1 -and $name -match $TagRx -and $i -lt $nId -and $ids.Names[$i] -eq $n -and -not [double]::IsNaN($ids.Values[$i])) { $tag = Get-ProcTag ([int]$ids.Values[$i]) $name }
            $pt = $p.Parts[$tag]
            if (-not $pt) { $pt = @{ Cpu = 0.0; Io = 0.0; Wr = 0.0 }; $p.Parts[$tag] = $pt }
            $pt.Cpu += $share; $pt.Io += $o / 1MB; $pt.Wr += $w / 1MB
        }
    }
    $m.Procs = $procs
    $m.TopIo = (@($procs.GetEnumerator() | Where-Object { $_.Value.Io -ge 0.5 } | Sort-Object { $_.Value.Io } -Descending | Select-Object -First 3 |
        ForEach-Object { '{0}:{1}' -f $_.Key, $_.Value.Io.ToString('0.#', $Inv) })) -join ' '
    $m.TopMem = (@($memBy.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 3 |
        ForEach-Object { '{0}:{1}' -f $_.Key, [math]::Round($_.Value) })) -join ' '
    $m
}

function Test-PoolConnections {
    $conns = @(Get-NetTCPConnection -State Established -ErrorAction SilentlyContinue | Where-Object { $MinerPorts -contains [int]$_.RemotePort -and -not (Test-LocalAddress $_.RemoteAddress) })
    foreach ($c in $conns) {
        $k = '{0}|{1}|{2}' -f $c.OwningProcess, $c.RemoteAddress, $c.RemotePort
        if ($SeenPool.ContainsKey($k)) { continue }
        $SeenPool[$k] = 1
        $pn = try { (Get-Process -Id $c.OwningProcess -ErrorAction Stop).ProcessName } catch { 'pid ' + $c.OwningProcess }
        Add-Episode (Get-Date) 0 'pool' ('{0} -> {1}:{2}' -f $pn, $c.RemoteAddress, $c.RemotePort)
    }
}

# ------------------------------------------------------------------ report
function Get-Num($V) {
    if ($null -eq $V -or "$V" -eq '') { return $null }
    $d = 0.0
    if ([double]::TryParse([string]$V, [Globalization.NumberStyles]::Float, $Inv, [ref]$d)) { return $d }
    $null
}
function F($V, [string]$Fmt = '0') { if ($null -eq $V) { return '—' }; ([double]$V).ToString($Fmt, $Uk) }
function Format-Dur([double]$Sec) {
    if ($Sec -lt 60) { return '{0} с' -f (F $Sec '0.#') }
    $m = [math]::Round($Sec / 60)
    if ($m -lt 60) { return '{0} хв' -f $m }
    '{0} год {1} хв' -f [math]::Floor($m / 60), ($m % 60)
}
function Get-Plural([int]$N, [string]$One, [string]$Few, [string]$Many) {
    $n10 = $N % 10; $n100 = $N % 100
    if ($n10 -eq 1 -and $n100 -ne 11) { return $One }
    if ($n10 -ge 2 -and $n10 -le 4 -and ($n100 -lt 12 -or $n100 -gt 14)) { return $Few }
    $Many
}

function Import-Period([string]$Kind, [datetime]$From, [datetime]$To, [string]$TimeCol) {
    $fromS = Format-Time $From; $toS = Format-Time $To
    $out = New-Object Collections.Generic.List[object]
    for ($d = $From.Date; $d -le $To.Date; $d = $d.AddDays(1)) {
        $p = Join-Path $DataDir ('{0}-{1}.csv' -f $Kind, $d.ToString('yyyy-MM-dd', $Inv))
        if (-not (Test-Path -LiteralPath $p)) { continue }
        foreach ($r in (Import-Csv -LiteralPath $p -Encoding UTF8)) {
            $t = [string]$r.$TimeCol
            if ([string]::CompareOrdinal($t, $fromS) -ge 0 -and [string]::CompareOrdinal($t, $toS) -lt 0) { $out.Add($r) }
        }
    }
    , $out
}

function Get-Ev([hashtable]$Filter, [int]$Max = 1000) {
    try { @(Get-WinEvent -FilterHashtable $Filter -MaxEvents $Max -ErrorAction Stop) } catch { @() }
}

$ModelText = ''
$ModelType = ''
try {
    $csp = Get-CimInstance Win32_ComputerSystemProduct -ErrorAction Stop
    $ModelText = ('{0} {1}' -f $csp.Vendor, $(if ($csp.Version -and $csp.Version -notmatch '^(None|System Version)$') { $csp.Version } else { $csp.Name })).Trim()
    $ModelType = [string]$csp.Name
} catch { }
$LaptopId = Get-LaptopId
$Laptop = Get-LaptopHelp $LaptopId
$CpuName = ''
try { $CpuName = ([string](Get-CimInstance Win32_Processor -ErrorAction Stop | Select-Object -First 1).Name).Trim() } catch { }
# ThinkPad T14s Gen 1 AMD (machine types 20UH, 20UJ): Notebookcheck measured about 18 W of sustained load in the
# best-performance mode on a healthy unit.
$RefSustainedW = if (($ModelText -match 'T14s Gen 1' -or $ModelType -match '^20U[HJ]') -and $CpuName -match 'AMD') { 18.0 } else { $null }

# Maintenance advice from the weekly cooling tests (Get-CoolingAdvice in mailer.ps1): heat per watt and its trend,
# the spread between cores, the fan. A fresh test in the period that calls for something is also a flag.
function Get-MaintenanceSection([datetime]$From, [datetime]$To) {
    $res = @{ Lines = New-Object Collections.Generic.List[string]; Flags = New-Object Collections.Generic.List[string]; Tag = '' }
    $all = @()
    if (Test-Path -LiteralPath $SelfTestPath) { try { $all = @(Import-Csv -LiteralPath $SelfTestPath -Encoding UTF8 | Where-Object { $_.Status -eq 'ok' }) } catch { } }
    if (-not $all.Count) {
        $res.Lines.Add('Порада зʼявиться після першого тесту охолодження (він іде сам раз на тиждень).')
        return $res
    }
    $tests = @($all | ForEach-Object {
            $src = [string]$_.CSrc
            @{ Time = (ConvertTo-Time ([string]$_.Time)); Mode = [string]$_.Mode; Src = $src
                C = $(if ($null -ne (Get-Num $_.CLoad)) { Get-Num $_.CLoad } elseif ($null -ne (Get-Num $_.CpuC)) { Get-Num $_.CpuC } else { $null })
                CIdle = (Get-Num $_.CIdle); W = (Get-Num $_.WLast); WIdle = (Get-Num $_.WIdle); CPerW = (Get-Num $_.CPerW)
                Spread = (Get-Num $_.SpreadC); Fan = (Get-Num $_.FanRpm) }
        } | Where-Object { $_.Time })
    if (-not $tests.Count) { return $res }
    $adv = Get-CoolingAdvice $tests
    $lt = $tests[-1].Time
    $res.Lines.Add(('За тестом {0}{1}:' -f $lt.ToString('dd.MM HH:mm', $Inv), $(if ($tests.Count -gt 1) { ' (тестів усього: {0})' -f $tests.Count } else { '' })))
    foreach ($x in $adv.Lines) { $res.Lines.Add('  ' + $x) }
    if ($adv.Actions.Count) {
        $res.Lines.Add('Що зробити:')
        foreach ($x in $adv.Actions) { $res.Lines.Add('  → ' + $x) }
        if ($lt -ge $From -and $lt -lt $To) { $res.Flags.Add('Обслуговування: ' + ($adv.Actions -join ' ')); $res.Tag = 'обслуговування' }
    } elseif ($adv.Ok) { $res.Lines.Add('Охолодження в нормі: чистити чи міняти термопасту зараз не потрібно.') }
    $res
}

# The weekly cooling test in the daily report: the latest result next to the earlier ones in the same power mode, and
# what it means. Flags only for a test inside the report's period, so a finding is not repeated every day.
function Get-SelfTestSection([datetime]$From, [datetime]$To) {
    $res = @{ Lines = New-Object Collections.Generic.List[string]; Flags = New-Object Collections.Generic.List[string]; Oks = New-Object Collections.Generic.List[string]; Tag = '' }
    $all = @()
    if (Test-Path -LiteralPath $SelfTestPath) { try { $all = @(Import-Csv -LiteralPath $SelfTestPath -Encoding UTF8) } catch { } }
    if (-not $all.Count) {
        if ($Cfg.weeklyTest -ne $false) { $res.Lines.Add('Ще не було: тест запуститься сам, коли ноутбук буде від мережі й ним не користуватимуться 20 хв (з 8:00 до 22:00).') }
        return $res
    }
    $mode = { param($m) if ($ModeNames[[string]$m]) { $ModeNames[[string]$m] } elseif ($m) { [string]$m } else { 'невідомий' } }
    $one = {
        param($r, [switch]$Full)
        $p = New-Object Collections.Generic.List[string]
        $w = Get-Num $r.WLast; $w0 = Get-Num $r.W30; $c = Get-Num $r.CpuC; $cm = Get-Num $r.CpuCMax; $fan = Get-Num $r.FanRpm; $mhz = Get-Num $r.MHz; $z = Get-Num $r.ZoneC; $u = Get-Num $r.UnitsSec
        if ($null -ne $w) { $p.Add(('{0} Вт{1}' -f (F $w '0.#'), $(if ($Full -and $null -ne $w0) { ' наприкінці (на початку {0} Вт)' -f (F $w0 '0.#') } else { '' }))) }
        if ($null -ne $c) { $p.Add(('{0} °C{1}' -f (F $c), $(if ($Full -and $null -ne $cm -and $cm -ge $c + 1) { ' (до {0})' -f (F $cm) } else { '' }))) }
        elseif ($null -ne $z -and -not $State.zoneFlat) { $p.Add(('термозона ACPI {0} °C' -f (F $z '0.#'))) }
        if ($null -ne $fan) { $p.Add(('вентилятор {0} об/хв' -f (F $fan))) }
        if ($null -ne $mhz) { $p.Add(('{0} ГГц' -f (F ($mhz / 1000) '0.0'))) }
        if ($Full -and $null -ne $c -and $null -ne $z -and -not $State.zoneFlat) { $p.Add(('термозона ACPI {0} °C' -f (F $z '0.#'))) }
        if ($Full -and $null -ne $u) { $p.Add(('швидкість обчислень {0}' -f (F $u))) }
        $p -join ', '
    }
    $ok = @($all | Where-Object { $_.Status -eq 'ok' })
    $lastTry = $all[-1]
    if ($ok.Count) {
        $r = $ok[-1]
        $rt = ConvertTo-Time ([string]$r.Time)
        $res.Lines.Add(('Останній: {0}, режим живлення «{1}»: {2}.' -f $rt.ToString('dd.MM HH:mm', $Inv), (& $mode $r.Mode), (& $one $r -Full)))
        $prev = @($ok | Select-Object -SkipLast 1 | Where-Object { $_.Mode -eq $r.Mode } | Select-Object -Last 4)
        if ($prev.Count) {
            [array]::Reverse($prev)
            $res.Lines.Add('Раніше в тому самому режимі: ' + ((@($prev | ForEach-Object { '{0} — {1}' -f (ConvertTo-Time ([string]$_.Time)).ToString('dd.MM', $Inv), (& $one $_) })) -join '; ') + '.')
        }
        $other = @($ok | Select-Object -SkipLast 1 | Where-Object { $_.Mode -ne $r.Mode } | Select-Object -Last 1)
        if ($other.Count) { $res.Lines.Add(('В іншому режимі («{0}», {1}): {2}. З ним не порівнюю: прошивка дає різну потужність у різних режимах.' -f (& $mode $other[0].Mode), (ConvertTo-Time ([string]$other[0].Time)).ToString('dd.MM', $Inv), (& $one $other[0]))) }

        $mean = New-Object Collections.Generic.List[string]
        $fresh = $rt -ge $From -and $rt -lt $To
        $w = Get-Num $r.WLast; $w0 = Get-Num $r.W30; $c = Get-Num $r.CpuC; $cm = Get-Num $r.CpuCMax; $fan = Get-Num $r.FanRpm
        $bad = $false
        if ($null -ne $cm -and $cm -ge $HotC) {
            $mean.Add(('За 3 хв навантаження процесор нагрівся до {0} °C: охолодження не справляється (пил у радіаторі, висохла термопаста або закриті отвори).' -f (F $cm)))
            if ($fresh) { $res.Flags.Add(('Тест охолодження: процесор нагрівся до {0} °C за 3 хв навантаження. Охолодження не справляється.' -f (F $cm))) }
            $bad = $true
        }
        if ($null -ne $fan -and $fan -lt 100 -and $null -ne $c -and $c -ge 70) {
            $mean.Add(('Вентилятор не крутився ({0} об/хв) при {1} °C.' -f (F $fan), (F $c)))
            if ($fresh) { $res.Flags.Add(('Тест охолодження: вентилятор не крутився при {0} °C.' -f (F $c))) }
            $bad = $true
        }
        if ($null -ne $w -and $prev.Count) {
            $pw = @($prev | ForEach-Object { Get-Num $_.WLast } | Where-Object { $null -ne $_ } | Sort-Object)
            if ($pw.Count) {
                $med = $pw[[int][math]::Floor(($pw.Count - 1) / 2)]
                $ratio = $w / [math]::Max(0.1, $med)
                if ($ratio -le 0.85) {
                    $mean.Add(('Процесор тримає {0} Вт проти {1} Вт раніше в тому самому режимі ({2}% менше): охолодження погіршилось (пил, термопаста) або змінилися обмеження прошивки.' -f (F $w '0.#'), (F $med '0.#'), (F ((1 - $ratio) * 100))))
                    if ($fresh) { $res.Flags.Add(('Тест охолодження: {0} Вт проти {1} Вт раніше в тому самому режимі ({2}% менше). Охолодження погіршилось.' -f (F $w '0.#'), (F $med '0.#'), (F ((1 - $ratio) * 100)))) }
                    $bad = $true
                } elseif ($ratio -ge 1.15) { $mean.Add(('Тримає більше, ніж раніше в тому самому режимі ({0} Вт проти {1} Вт): охолодження не гірше.' -f (F $w '0.#'), (F $med '0.#'))) }
                else { $mean.Add(('Так само, як раніше в тому самому режимі ({0} Вт проти {1} Вт): охолодження не погіршилось.' -f (F $w '0.#'), (F $med '0.#'))) }
            }
        } elseif ($null -ne $w) { $mean.Add(('Це перший результат у режимі «{0}»: з ним порівнюватимуться наступні тижні.' -f (& $mode $r.Mode))) }
        if ($null -ne $w -and $null -ne $w0 -and $w0 -gt 0 -and $w / $w0 -le 0.8) {
            $why = if ($null -ne $c -and $c -ge $WarmC - 2) { 'і температура біля межі: це нагрів' }
                elseif ($null -ne $c -and $c -ge $WarmC - 10) { 'а процесор при цьому {0} °C: прошивка стримує нагрів, знижуючи потужність. Якщо з тижнями ватів стає менше при тій самій температурі, це пил чи термопаста' -f (F $c) }
                elseif ($null -ne $c) { 'а температура невисока: це обмеження потужності, яке задає прошивка в цьому режимі, а не перегрів' }
                else { 'процесор доходить до межі температури чи потужності, яку задає прошивка' }
            $mean.Add(('Потужність падає вже за 3 хв ({0} → {1} Вт), {2}.' -f (F $w0 '0.#'), (F $w '0.#'), $why))
        }
        if ($RefSustainedW -and $null -ne $w) {
            if ($r.Mode -eq 'performance') {
                if ($w -lt $RefSustainedW * 0.85) {
                    $mean.Add(('Справний T14s Gen 1 AMD у режимі «максимальна продуктивність» тримає близько {0} Вт тривалого навантаження (за вимірами Notebookcheck), а цей — {1} Вт: охолодження гірше за норму.' -f (F $RefSustainedW), (F $w '0.#')))
                    if ($fresh) { $res.Flags.Add(('Тест охолодження: {0} Вт у режимі «максимальна продуктивність», а справний T14s Gen 1 AMD тримає близько {1} Вт.' -f (F $w '0.#'), (F $RefSustainedW))) }
                    $bad = $true
                } else { $mean.Add(('Це близько до справного T14s Gen 1 AMD: той тримає близько {0} Вт у режимі «максимальна продуктивність» (Notebookcheck).' -f (F $RefSustainedW))) }
            } else { $mean.Add(('Орієнтир: справний T14s Gen 1 AMD тримає близько {0} Вт у режимі «максимальна продуктивність» (Notebookcheck). У режимі «{1}» прошивка дає менше, тож порівнювати варто з тестами в тому самому режимі.' -f (F $RefSustainedW), (& $mode $r.Mode))) }
        }

        # Throttling (results from 2026-12-20 on carry these columns): the clock under full load against the base clock,
        # firmware limit events, the "% Performance Limit" and the ACPI passive limit.
        $thr = $false
        $pp = Get-Num $r.PerfPct; $lp = Get-Num $r.LimitPct; $pa = Get-Num $r.PassivePct; $kp = Get-Num $r.Kpp37; $mhz = Get-Num $r.MHz
        $saving = [string]$r.Mode -in 'efficiency', 'better-battery'
        $hotT = ($null -ne $cm -and $cm -ge $HotC - 5) -or ($null -ne $pa -and $pa -lt 100)
        $fw = ($null -ne $kp -and $kp -gt 0) -or ($null -ne $lp -and $lp -lt 100)
        if ($null -ne $pp -and $pp -lt 100) {
            $clk = if ($null -ne $mhz -and $pp -gt 0) { 'частота {0} ГГц, нижче базової ({1} ГГц)' -f (F ($mhz / 1000) '0.0'), (F ($mhz / $pp / 10) '0.0') } else { 'частота {0}% від базової' -f (F $pp) }
            $why = if ($hotT) { 'від перегріву: процесор пригальмовує, щоб не перегрітися' }
                elseif ($fw) { 'прошивка обмежувала частоту, хоча процесор не перегрітий (обмеження живлення чи налаштування прошивки)' }
                else { 'не від температури: це обмеження потужності в цьому режимі живлення' }
            if ($saving -and -not $hotT) {
                $mean.Add(('Під повним навантаженням {0}. У режимі «{1}» Windows сама тримає частоту нижче, тож це не обовʼязково проблема; показовий тест — у режимі «збалансований» чи «максимальна продуктивність».' -f $clk, (& $mode $r.Mode)))
            } else {
                $mean.Add(('Тротлінг: під повним навантаженням {0}, {1}.' -f $clk, $why))
                if ($fresh) { $res.Flags.Add(('Тест охолодження: тротлінг — під навантаженням {0}, {1}.' -f $clk, $why)) }
                $thr = $true
            }
        } elseif ($null -ne $pp) {
            $mean.Add(('Частота під повним навантаженням {0}% від базової: тротлінгу немає.' -f (F $pp)))
        }
        if ($null -ne $kp -and $kp -gt 0) {
            $mean.Add(('Подій «частоту обмежує прошивка» (Kernel-Processor-Power 37) під час тесту: {0}.' -f (F $kp)))
            if ($fresh -and -not $thr -and -not $saving) { $res.Flags.Add(('Тест охолодження: прошивка обмежувала частоту процесора (подій Kernel-Processor-Power 37: {0}).' -f (F $kp))); $thr = $true }
        }
        if ($null -ne $pa -and $pa -lt 100) { $mean.Add(('Термозона ACPI пригальмовувала процесор: до {0}% швидкості.' -f (F $pa))) }

        if ($mean.Count) { $res.Lines.Add('Що це означає: ' + ($mean -join ' ')) }
        if ($fresh -and -not $bad -and -not $thr) { $res.Oks.Add(('Тест охолодження {0}: {1}.' -f $rt.ToString('dd.MM HH:mm', $Inv), (& $one $r))) }
        if ($fresh -and $bad) { $res.Tag = 'охолодження' } elseif ($fresh -and $thr) { $res.Tag = 'тротлінг' }
    } else { $res.Lines.Add('Завершених тестів ще немає.') }
    if ($lastTry.Status -ne 'ok') {
        $why = switch -Wildcard ([string]$lastTry.Status) { '*user' { 'хтось почав користуватися ноутбуком' } '*power' { 'ноутбук відʼєднали від мережі' } '*oneoff' { 'почалася разова перевірка' } '*stop' { 'монітор зупинили' } default { 'помилка' } }
        $res.Lines.Add(('Спробу {0} перервано через {1} с: {2}. Наступна — коли ноутбук знову простоїть 20 хв.' -f (ConvertTo-Time ([string]$lastTry.Time)).ToString('dd.MM HH:mm', $Inv), $lastTry.Sec, $why))
    }
    if ($Cfg.weeklyTest -eq $false) { $res.Lines.Add('Тест вимкнено в налаштуваннях.') }
    $res
}

# What the monitor saw in the last minute before an unexpected shutdown or a freeze (its data files, also of earlier days).
# $zoneFlat: the report's own verdict inside New-Report, the last report's (state) elsewhere.
function Get-CrashContext($C) {
    $boot = [datetime]$C.Boot
    $look = if ($C.LastAlive) { ([datetime]$C.LastAlive).AddHours(-12) } else { $boot.AddHours(-12) }
    $rs = Import-Period 'samples' $look $boot 'Time'
    if (-not $rs.Count) { return 'Монітор тоді не працював: за 12 год до цього записів немає.' }
    $lastT = ConvertTo-Time ([string]$rs[$rs.Count - 1].Time)
    if ($C.LastAlive -and $lastT -lt ([datetime]$C.LastAlive).AddMinutes(-3)) { return ('Монітор тоді не працював: його останній запис о {0}.' -f $lastT.ToString('dd.MM HH:mm:ss', $Inv)) }
    $w0 = Format-Time $lastT.AddSeconds(-60)
    $win = @($rs | Where-Object { [string]::CompareOrdinal([string]$_.Time, $w0) -ge 0 })
    $se = Import-Period 'sensors' $lastT.AddSeconds(-60) $lastT.AddSeconds(11) 'Time'
    $rng = {
        param($Vals, [string]$Fmt)
        $v = @($Vals | Where-Object { $null -ne $_ })
        if (-not $v.Count) { return $null }
        $a = F ($v | Measure-Object -Minimum).Minimum $Fmt; $b = F ($v | Measure-Object -Maximum).Maximum $Fmt
        if ($a -eq $b) { $b } else { '{0}–{1}' -f $a, $b }
    }
    $p = New-Object Collections.Generic.List[string]
    $x = & $rng @($win | ForEach-Object { Get-Num $_.CpuPct }) '0'; if ($x) { $p.Add("процесор $x%") }
    $x = & $rng @($win | ForEach-Object { Get-Num $_.FreqMHz } | Where-Object { $null -ne $_ } | ForEach-Object { $_ / 1000 }) '0.0'; if ($x) { $p.Add("$x ГГц") }
    $x = & $rng @($se | ForEach-Object { Get-Num $_.CpuC }) '0'
    if ($x) { $p.Add("температура процесора $x °C") }
    elseif (-not $zoneFlat) { $x = & $rng @($win | ForEach-Object { Get-Num $_.ZoneC }) '0'; if ($x) { $p.Add("термозона ACPI $x °C") } }
    $x = & $rng @($se | ForEach-Object { Get-Num $_.FanRpm }) '0'; if ($x) { $p.Add($(if ($x -eq '0') { 'вентилятор стояв (0 об/хв)' } else { "вентилятор $x об/хв" })) }
    $x = & $rng @($se | ForEach-Object { Get-Num $_.PkgW }) '0.#'
    if (-not $x) { $x = & $rng @($win | ForEach-Object { Get-Num $_.PkgW }) '0.#' }
    if ($x) { $p.Add("$x Вт") }
    $last = $win[-1]
    if ($last.Power -eq 'battery') { $b = Get-Num $last.BattPct; $p.Add($(if ($null -ne $b -and $b -ge 0) { 'від батареї, заряд {0}%' -f (F $b) } else { 'від батареї' })) }
    elseif ($last.Power -eq 'AC') { $p.Add('від мережі') }
    if ($last.App) { $p.Add('активна програма ' + $last.App) }
    $top = @{}
    foreach ($r in $win) { foreach ($tok in ([string]$r.Top -split ' ')) { $kv = $tok -split ':'; if ($kv.Count -eq 2) { $v = Get-Num $kv[1]; if ($null -ne $v) { $top[$kv[0]] = [double]$top[$kv[0]] + $v } } } }
    $tp = @($top.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 3 | Where-Object { $_.Value / $win.Count -ge 1 } | ForEach-Object { '{0} {1}%' -f $_.Key, (F ($_.Value / $win.Count)) })
    if ($tp.Count) { $p.Add('найбільше навантажували: ' + ($tp -join ', ')) }
    $head = if ($C.LastAlive) { 'Остання хвилина за даними монітора (до {0})' -f $lastT.ToString('HH:mm:ss', $Inv) } else { 'Останній запис монітора перед вимкненням — {0}; хвилина до нього' -f $lastT.ToString('dd.MM HH:mm:ss', $Inv) }
    $head + ': ' + ($p -join ', ') + '.'
}

# SSD writes, wear and health (disk-<date>.csv, once an hour) and free space of the system drive (samples, every
# 10 min). Writes per day go by the calendar, the time the laptop was off included: a drive's power-on hours can be
# far too low (deep idle is not counted), so they give no rates. $Crashes: unexpected shutdowns Windows logged.
function Get-DiskSection([datetime]$From, [datetime]$To, $Rows, [int]$Crashes) {
    $res = @{ Lines = New-Object Collections.Generic.List[string]; Flags = New-Object Collections.Generic.List[string]
        Oks = New-Object Collections.Generic.List[string]; Tags = New-Object Collections.Generic.List[string] }
    $fromS = Format-Time $From
    $gb = { param($v) if ($null -eq $v) { '—' } elseif ($v -ge 1000) { '{0} ТБ' -f (F ($v / 1000) '0.0#') } elseif ($v -ge 10) { '{0} ГБ' -f (F $v) } else { '{0} ГБ' -f (F $v '0.#') } }
    $drives = 0; $ssds = 0; $hdds = 0
    $all = Import-Period 'disk' $To.AddDays(-90) $To.AddSeconds(1) 'Time'   # assigned first: it returns its list wrapped
    foreach ($g in @($all | Group-Object Serial)) {
        $rs = @($g.Group | Sort-Object Time)
        $inP = @($rs | Where-Object { [string]::CompareOrdinal([string]$_.Time, $fromS) -ge 0 })
        if (-not $inP.Count) { continue }   # not seen in this period (taken out)
        $drives++
        $last = $inP[-1]; $first = $rs[0]
        $before = @($rs | Where-Object { [string]::CompareOrdinal([string]$_.Time, $fromS) -lt 0 })
        $p0 = if ($before.Count) { $before[-1] } else { $inP[0] }
        $lt = ConvertTo-Time ([string]$last.Time); $ft = ConvertTo-Time ([string]$first.Time)
        $w = Get-Num $last.WrittenGB; $w0 = Get-Num $p0.WrittenGB; $wf = Get-Num $first.WrittenGB
        $wear = Get-Num $last.WearPct; $wearF = Get-Num $first.WearPct; $spare = Get-Num $last.SparePct
        $med = Get-Num $last.MediaErrors; $med0 = Get-Num $p0.MediaErrors; $cw = Get-Num $last.CriticalWarning
        $us = Get-Num $last.UnsafeShutdowns; $us0 = Get-Num $p0.UnsafeShutdowns; $poh = Get-Num $last.PowerOnHours
        $isHdd = [string]$last.Media -eq 'HDD'
        if ($isHdd) { $hdds++ } else { $ssds++ }
        $name = '{0} {1}{2}' -f $(if ($isHdd) { 'Жорсткий диск' } else { 'SSD' }), $last.Model, $(if ($last.Bus) { ' (' + $last.Bus + ')' } else { '' })
        $errWord = if ($isHdd) { 'пошкоджених секторів' } else { 'помилок носія' }
        $hours = if ($null -ne $poh) { 'увімкнений {0} год за лічильником диска' -f (F $poh) } else { '' }
        if ($null -eq $w -and $null -eq (Get-Num $last.ReadGB)) { $res.Lines.Add(('{0}: скільки записано, цей диск не повідомляє{1}.' -f $name, $(if ($hours) { '; ' + $hours } else { '' }))) }   # most hard disks, some SATA SSDs
        else { $res.Lines.Add(('{0}: за весь час записано {1}, прочитано {2}{3}.' -f $name, (& $gb $w), (& $gb (Get-Num $last.ReadGB)), $(if ($hours) { '; ' + $hours } else { '' }))) }
        # writes: in this period, and per day by the calendar over all the days logged (up to 90)
        $wr = @()
        if ($null -ne $w -and $null -ne $w0 -and $p0 -ne $last) { $wr += 'за цей період {0}' -f (& $gb ([math]::Max(0, $w - $w0))) }
        $spanD = if ($lt -and $ft) { ($lt - $ft).TotalDays } else { 0 }
        if ($null -ne $w -and $null -ne $wf -and $spanD -ge 1) {
            $perDay = ($w - $wf) / $spanD
            $wr += 'у середньому {0} на день за {1} дн. спостереження (за календарем, разом із часом, коли ноутбук вимкнений), тобто близько {2} ТБ на рік' -f (& $gb $perDay), (F $spanD), (F ($perDay * 365 / 1000) '0.#')
        } elseif ($null -ne $w -and $null -ne $wf -and $spanD -ge 0.25) {
            $wr += 'за {0} спостереження {1}; якби так щодня, це близько {2} на день' -f (Format-Dur ($spanD * 86400)), (& $gb ($w - $wf)), (& $gb (($w - $wf) / $spanD))
        }
        if ($wr.Count) { $res.Lines.Add('  Запис: ' + ($wr -join '; ') + '.') }
        $hp = @()
        if ($null -ne $wear) { $hp += 'знос {0}%{1}' -f (F $wear), $(if ($null -ne $wearF -and $wear - $wearF -ge 1) { ' (+{0} за {1} дн.)' -f (F ($wear - $wearF)), (F $spanD) } else { '' }) }
        if ($null -ne $spare) { $hp += 'резервних блоків {0}%' -f (F $spare) }
        if ($null -ne $med) { $hp += '{0} {1}{2}' -f $errWord, (F $med), $(if ($null -ne $med0 -and $med -gt $med0) { ' (+{0} за період)' -f (F ($med - $med0)) } else { '' }) }
        if ($null -ne $us) {
            $hp += 'раптових вимкнень живлення {0}{1}' -f (F $us), $(if ($null -ne $us0 -and $us -gt $us0) { ' (+{0} за період{1})' -f (F ($us - $us0)), $(if ($Crashes) { '; Windows теж записала аварійне вимкнення' } else { '' }) } else { '' })
        }
        if ($null -ne (Get-Num $last.TempC)) { $hp += '{0} °C' -f (F (Get-Num $last.TempC)) }
        if ($hp.Count) { $res.Lines.Add('  Стан: ' + ($hp -join ', ') + '.') }
        $bad = $false
        if ($null -ne $med -and $null -ne $med0 -and $med -gt $med0) {
            $res.Flags.Add(('{0}: нові {1} ({2} → {3}): це дані, які диск не зміг прочитати чи записати. Диск починає псуватися: скопіюйте важливі файли на інший диск чи в хмару.' -f $name, $(if ($isHdd) { 'пошкоджені сектори' } else { 'помилки носія' }), (F $med0), (F $med)))
            $res.Tags.Add($(if ($isHdd) { 'помилки диска' } else { 'помилки SSD' })); $bad = $true
        } elseif ($null -ne $med -and $med -gt 0) { $res.Flags.Add(('{0}: {1} {2} (нових за період немає). Варто мати копію важливих файлів.' -f $name, $errWord, (F $med))); $bad = $true }
        if ($null -ne $cw -and $cw -ne 0) {
            $res.Flags.Add(('{0} сам повідомляє про проблему: {1}.' -f $name, $(if ($isHdd) { 'він не пройшов власну перевірку SMART і може скоро відмовити. Негайно скопіюйте з нього дані' } else { Get-SsdWarnText ([int]$cw) })))
            $res.Tags.Add($(if ($isHdd) { 'диск відмовляє' } else { 'попередження SSD' })); $bad = $true
        }
        if ($isHdd) {
            $ht = @($inP | ForEach-Object { Get-Num $_.TempC } | Where-Object { $null -ne $_ } | Measure-Object -Maximum).Maximum
            if ($null -ne $ht -and $ht -ge $HddHotC) { $res.Flags.Add(('{0} нагрівався до {1} °C. Жорсткі диски розраховані на температуру до {2} °C: від перегріву вони псуються.' -f $name, (F $ht), $HddHotC)); $res.Tags.Add('диск гарячий'); $bad = $true }
        }
        if ($null -ne $wear -and $wear -ge 80) {
            $res.Flags.Add(('{0} витратив {1}% свого ресурсу запису: час планувати заміну й мати копію важливих файлів.' -f $name, (F $wear)))
            $res.Tags.Add('знос SSD'); $bad = $true
        }
        if (-not $bad -and ($null -ne $wear -or $null -ne $med)) { $res.Oks.Add(('{0}: {1}{2} немає.' -f $name, $(if ($null -ne $wear) { 'знос {0}%, ' -f (F $wear) } else { '' }), $errWord)) }
    }
    if ($hdds) { $res.Lines.Add('  Жорсткий диск (HDD) — не SSD: він механічний і в десятки разів повільніший, тож Windows на ньому довго вмикається й «задумується», коли диск зайнятий. Заміна на SSD — найпомітніше прискорення для такого ноутбука. І тримайте копію важливих файлів, навіть коли ознак проблем не видно: за статистикою Backblaze, майже кожен четвертий жорсткий диск відмовляє без жодного попередження.') }
    if ($ssds) { $res.Lines.Add('  Що це означає: звичайна робота — 10–50 ГБ запису на день. Головне — знос: це частка ресурсу запису, яку диск уже витратив; якщо за рік він росте на кілька відсотків, диска вистачить на роки. Ці цифри рахує сам SSD, вони точні.') }
    elseif (-not $hdds -and -not @($SsdAll).Count) { $res.Lines.Add('Стану диска не видно: smartctl не знайшов внутрішнього диска, який би відповідав без прав адміністратора. Так буває, зокрема, коли диск працює через Intel RST (режим RAID у BIOS).') }

    # everything Windows wrote and read, all disks together (USB sticks too)
    $wSum = 0.0; $tSum = 0.0; $n = 0
    foreach ($r in $Rows) { $x = Get-Num $r.DiskWrMBs; if ($null -ne $x) { $wSum += $x; $n++; $t = Get-Num $r.DiskMBs; if ($null -ne $t) { $tSum += $t } } }
    if ($n) { $res.Lines.Add(('Усі диски за даними Windows: записано {0}, прочитано {1} за {2} роботи.' -f (& $gb ($wSum * $Interval * 1MB / 1e9)), (& $gb ([math]::Max(0, $tSum - $wSum) * $Interval * 1MB / 1e9)), (Format-Dur ($n * $Interval)))) }

    # free space on the system drive
    $sp = @($Rows | Where-Object { $null -ne (Get-Num $_.SysFreeGB) })
    if ($sp.Count) {
        $lo = $sp[0]; foreach ($r in $sp) { if ((Get-Num $r.SysFreeGB) -lt (Get-Num $lo.SysFreeGB)) { $lo = $r } }
        $cur = $sp[-1]; $size = Get-Num $cur.SysSizeGB; $free = Get-Num $cur.SysFreeGB; $min = Get-Num $lo.SysFreeGB; $loAt = (ConvertTo-Time ([string]$lo.Time)).ToString('dd.MM HH:mm', $Inv)
        $res.Lines.Add(('Диск {0} зараз вільно {1} ГБ з {2} ГБ ({3}%){4}.' -f $env:SystemDrive, (F $free '0.#'), (F $size), (F ($free / [math]::Max(1, $size) * 100)),
            $(if ($min -lt $free - 0.5) { '; найменше за період — {0} ГБ ({1})' -f (F $min '0.#'), $loAt } else { '' })))
        if (Test-LowSpace $min $size) {
            $res.Flags.Add(('На диску {0} лишалось мало місця: {1} ГБ з {2} ГБ ({3}). Коли системний диск майже повний, Windows гальмує й може зависати: їй ніде тримати файл підкачки, тимчасові файли й оновлення. Варто звільнити місце: «Параметри» → «Система» → «Памʼять».' -f
                $env:SystemDrive, (F $min '0.#'), (F $size), $loAt))
            $res.Tags.Add('мало місця')
        } else { $res.Oks.Add(('На диску {0} вільно {1} ГБ з {2} ГБ.' -f $env:SystemDrive, (F $free), (F $size))) }
    }
    $res
}

# Battery wear (battery.csv, once a day): how much of the factory capacity is left and how fast it goes down.
function Get-BatterySection([datetime]$From, [datetime]$To) {
    $res = @{ Lines = New-Object Collections.Generic.List[string]; Flags = New-Object Collections.Generic.List[string]; Oks = New-Object Collections.Generic.List[string]; Tag = '' }
    if (-not (Test-Path -LiteralPath $BatteryPath)) { return $res }
    $toS = Format-Time $To; $fromS = Format-Time $From
    $old = Format-Time $To.AddDays(-4)
    foreach ($g in @(Import-Csv -LiteralPath $BatteryPath -Encoding UTF8 | Where-Object { $null -ne (Get-Num $_.HealthPct) -and [string]::CompareOrdinal([string]$_.Time, $toS) -le 0 } | Group-Object Battery)) {
        $rs = @($g.Group | Sort-Object Time)
        $last = $rs[-1]
        if ([string]::CompareOrdinal([string]$last.Time, $old) -lt 0) { continue }   # not seen for days: taken out
        $h = Get-Num $last.HealthPct; $cy = Get-Num $last.Cycles
        $name = 'Батарея{0}' -f $(if ($last.Battery) { ' ' + $last.Battery } else { '' })
        $res.Lines.Add(('{0}: тримає {1}% заводської ємності ({2} з {3} Вт·год){4}.' -f $name, (F $h), (F (Get-Num $last.FullWh) '0.#'), (F (Get-Num $last.DesignWh) '0.#'), $(if ($null -ne $cy) { ', циклів заряду {0}' -f (F $cy) } else { '' })))
        # the trend over up to a year; the estimate wobbles by a percent or two, so nothing is said about less than 2 weeks
        $lt = ConvertTo-Time ([string]$last.Time)
        $yearS = Format-Time $lt.AddDays(-365)
        $first = @($rs | Where-Object { [string]::CompareOrdinal([string]$_.Time, $yearS) -ge 0 })[0]
        $days = ($lt - (ConvertTo-Time ([string]$first.Time))).TotalDays
        $drop = (Get-Num $first.HealthPct) - $h
        if ($days -ge 14) { $res.Lines.Add(('  За {0} дн. спостереження: {1}.' -f (F $days), $(if ($drop -ge 1) { 'мінус {0}% (було {1}%)' -f (F $drop), (F (Get-Num $first.HealthPct)) } else { 'без помітних змін' }))) }
        $fast = $days -ge 14 -and $drop -ge 10 -and $drop / $days -ge 10 / 60
        if ($h -lt $BatteryWorn) {
            $res.Flags.Add(('{0} зношена: тримає лише {1}% заводської ємності. Від неї ноутбук працює помітно менше й може раптово вимикатися, навіть коли показує заряд. Варто замінити. Якщо корпус чи тачпад вигнуло, батарея здулася: вимкніть ноутбук і віддайте майстру.' -f $name, (F $h)))
            $before = @($rs | Where-Object { [string]::CompareOrdinal([string]$_.Time, $fromS) -lt 0 })
            if (-not $before.Count -or (Get-Num $before[-1].HealthPct) -ge $BatteryWorn) { $res.Tag = 'батарея зношена' }   # in the subject once, not every day
        } elseif ($fast) { $res.Flags.Add(('{0} швидко втрачає ємність: мінус {1}% за {2} дн.' -f $name, (F $drop), (F $days))) }
        else { $res.Oks.Add(('{0}: {1}% заводської ємності.' -f $name, (F $h))) }
    }
    if ($res.Lines.Count) { $res.Lines.Add('  Що це означає: 80–90% після кількох років роботи звичайна річ. Нижче 60% батарею час міняти.') }
    $res
}

# Devices with an error in Device Manager (devices-<date>.csv, looked at every hour). $DevNow: what the last look
# found, $null when Windows gave no list.
function Get-DeviceSection([datetime]$From, [datetime]$To) {
    $res = @{ Lines = New-Object Collections.Generic.List[string]; Flags = New-Object Collections.Generic.List[string]; Oks = New-Object Collections.Generic.List[string]; Tag = '' }
    $fromS = Format-Time $From
    $all = Import-Period 'devices' $To.AddDays(-30) $To.AddSeconds(1) 'Time'   # assigned first: it returns its list wrapped
    foreach ($g in @($all | Group-Object { '{0}|{1}|{2}' -f $_.HardwareId, $_.Name, $_.Code })) {
        $rs = @($g.Group | Sort-Object Time)
        if ([string]::CompareOrdinal([string]$rs[-1].Time, $fromS) -lt 0) { continue }   # over before this period
        $x = $rs[-1]; $code = [int](Get-Num $x.Code)
        $first = ConvertTo-Time ([string]$rs[0].Time); $last = ConvertTo-Time ([string]$x.Time)
        $still = $null -ne $DevNow -and @($DevNow | Where-Object { $_.HardwareId -eq $x.HardwareId -and $_.Name -eq $x.Name -and $_.Code -eq $code }).Count
        $txt = '«{0}»: {1} (код {2} у диспетчері пристроїв), {3}' -f $x.Name, $x.Problem, $code,
            $(if ($still) { 'помилка є з {0}' -f $first.ToString('dd.MM HH:mm', $Inv) } else { 'помилка була з {0} до {1}, зараз її немає' -f $first.ToString('dd.MM HH:mm', $Inv), $last.ToString('dd.MM HH:mm', $Inv) })
        $res.Lines.Add($txt + '.')
        $res.Flags.Add(('Пристрій {0}. {1}' -f $txt, (Get-DeviceAdvice $code)))
        if ([string]::CompareOrdinal([string]$rs[0].Time, $fromS) -ge 0) { $res.Tag = 'помилка пристрою' }   # new in this period
    }
    if (-not $res.Lines.Count -and $null -ne $DevNow) { $res.Oks.Add('Усі підключені пристрої працюють без помилок.') }
    $res
}

function New-Report([datetime]$From, [datetime]$To, [string]$Reason) {
    $rows = Import-Period 'samples' $From $To 'Time'
    $procRows = Import-Period 'procs' $From $To 'Time'
    $eps = Import-Period 'episodes' $From $To 'Start'
    if ($rows.Count -eq 0) { return $null }
    # When the one-off check (heat-diag.ps1) ran, it wrote its phases here. Its stress test and cool-down are left out
    # of the heat and throttling verdicts, and its whole run out of the "load while nobody used the laptop" verdict.
    $ooRows = Import-Period 'oneoff' $From.AddHours(-6) $To.AddHours(6) 'End'
    $oneoff = @($ooRows | ForEach-Object { [pscustomobject]@{ Start = [string]$_.Start; End = [string]$_.End; Phase = [string]$_.Phase; Run = [string]$_.Run } })
    $inOneOff = { param([string]$T) foreach ($o in $oneoff) { if ([string]::CompareOrdinal($T, $o.Start) -ge 0 -and [string]::CompareOrdinal($T, $o.End) -le 0) { return $o.Phase } }; $null }

    $iv = [double]$Interval
    $covSec = $rows.Count * $iv
    $s = @{
        cpuSum = 0.0; cpuN = 0; zoneMax = $null; zoneMin = $null; zoneN = 0; zoneMaxAt = ''; z90 = 0; z95 = 0; pkgMax = $null; pkgSum = 0.0; pkgN = 0; ssdMax = $null
        loadN = 0; throttleN = 0; severeN = 0; minFreqLoad = $null; dpcMax = $null; dpcHighN = 0
        memMin = $null; memLowN = 0; commitMax = $null; diskSlowN = 0; diskLatMax = $null; diskBusyN = 0; gpuMax = $null
        gpuIMax = $null; gpuISum = 0.0; gpuIN = 0; gpuDMax = $null; gpuDOnN = 0; gpuDN = 0; gpuDCMax = $null; gpuDCAt = ''
        battN = 0; battMin = $null; saverN = 0; idleN = 0; idleCpuSum = 0.0; lateMax = $null
    }
    $modes = @{}; $apps = @{}; $hours = [ordered]@{}
    $diskBad = New-Object 'Collections.Generic.HashSet[string]'   # samples with the disk at 95%+ or answering in 100+ ms
    $memPeak = @{}; $memMinTop = ''; $gpuTop = @{}
    $thrT = New-Object Collections.Generic.List[string]   # samples under load with the clock below 60% of base
    $sevT = New-Object Collections.Generic.List[string]   # ... below a third of base
    foreach ($r in $rows) {
        $cpu = Get-Num $r.CpuPct; $perf = Get-Num $r.PerfPct; $fq = Get-Num $r.FreqMHz; $z = Get-Num $r.ZoneC; $w = Get-Num $r.PkgW
        $ssd = Get-Num $r.SsdC; $dpc = Get-Num $r.DpcPct; $mem = Get-Num $r.MemFreeMB; $com = Get-Num $r.CommitPct
        $lat = Get-Num $r.DiskLatMs; $busy = Get-Num $r.DiskBusyPct; $gpu = Get-Num $r.GpuPct; $idle = Get-Num $r.IdleSec; $late = Get-Num $r.MaxLateMs
        $hk = $r.Time.Substring(0, 13)
        $tph = if ($oneoff.Count) { & $inOneOff ([string]$r.Time) } else { $null }
        $heavy = $tph -in 'stress', 'cool', 'selftest'
        $h = $hours[$hk]
        if (-not $h) { $h = @{ CpuSum = 0.0; N = 0; Zone = $null; W = $null; Ssd = $null; MinFreq = $null; Apps = @{} }; $hours[$hk] = $h }
        $h.N++
        if ($null -ne $cpu) { $s.cpuSum += $cpu; $s.cpuN++; $h.CpuSum += $cpu }
        if ($null -ne $z -and -not $heavy) {
            if ($null -eq $s.zoneMax -or $z -gt $s.zoneMax) { $s.zoneMax = $z; $s.zoneMaxAt = $r.Time }
            if ($null -eq $s.zoneMin -or $z -lt $s.zoneMin) { $s.zoneMin = $z }
            $s.zoneN++
            if ($z -ge $WarmC) { $s.z90++ }   # z90, z95, c90, c95: rows at the "warm" and "hot" limits of this CPU (90 and 95 °C on most Ryzens)
            if ($z -ge $HotC) { $s.z95++ }
            if ($null -eq $h.Zone -or $z -gt $h.Zone) { $h.Zone = $z }
        }
        if ($null -ne $w) { $s.pkgSum += $w; $s.pkgN++; if ($null -eq $s.pkgMax -or $w -gt $s.pkgMax) { $s.pkgMax = $w }; if ($null -eq $h.W -or $w -gt $h.W) { $h.W = $w } }
        if ($null -ne $ssd) { if ($null -eq $s.ssdMax -or $ssd -gt $s.ssdMax) { $s.ssdMax = $ssd }; if ($null -eq $h.Ssd -or $ssd -gt $h.Ssd) { $h.Ssd = $ssd } }
        if (-not $heavy -and $null -ne $cpu -and $cpu -ge 50 -and $null -ne $perf) {
            $s.loadN++
            if ($perf -lt 60) { $s.throttleN++; $thrT.Add([string]$r.Time) }
            if ($null -ne $fq -and ($null -eq $s.minFreqLoad -or $fq -lt $s.minFreqLoad)) { $s.minFreqLoad = $fq }
            if ($null -ne $fq -and ($null -eq $h.MinFreq -or $fq -lt $h.MinFreq)) { $h.MinFreq = $fq }
        }
        if (-not $heavy -and $null -ne $cpu -and $cpu -ge 30 -and $null -ne $perf -and $perf -lt 35) { $s.severeN++; $sevT.Add([string]$r.Time) }
        if ($null -ne $dpc) { if ($null -eq $s.dpcMax -or $dpc -gt $s.dpcMax) { $s.dpcMax = $dpc }; if ($dpc -ge 5) { $s.dpcHighN++ } }
        if ($null -ne $mem) { if ($null -eq $s.memMin -or $mem -lt $s.memMin) { $s.memMin = $mem; $memMinTop = [string]$r.TopMem }; if ($mem -lt 500) { $s.memLowN++ } }
        foreach ($tok in ([string]$r.TopMem -split ' ')) {
            $kv = $tok -split ':'
            if ($kv.Count -eq 2) { $v = Get-Num $kv[1]; if ($null -ne $v -and $v -gt [double]$memPeak[$kv[0]]) { $memPeak[$kv[0]] = $v } }
        }
        if (($null -ne $busy -and $busy -ge 95) -or ($null -ne $lat -and $lat -ge 100)) { [void]$diskBad.Add($r.Time) }
        if ($null -ne $com -and ($null -eq $s.commitMax -or $com -gt $s.commitMax)) { $s.commitMax = $com }
        if ($null -ne $lat) { if ($null -eq $s.diskLatMax -or $lat -gt $s.diskLatMax) { $s.diskLatMax = $lat }; if ($lat -ge 100) { $s.diskSlowN++ } }
        if ($null -ne $busy -and $busy -ge 95) { $s.diskBusyN++ }
        if ($null -ne $gpu -and ($null -eq $s.gpuMax -or $gpu -gt $s.gpuMax)) { $s.gpuMax = $gpu }
        $gi = Get-Num $r.GpuIntPct; $gd = Get-Num $r.GpuDisPct; $gdc = Get-Num $r.GpuDisC
        if ($null -ne $gi) { $s.gpuISum += $gi; $s.gpuIN++; if ($null -eq $s.gpuIMax -or $gi -gt $s.gpuIMax) { $s.gpuIMax = $gi } }
        if ($null -ne $gd) { $s.gpuDN++; if ($gd -ge 5) { $s.gpuDOnN++ }; if ($null -eq $s.gpuDMax -or $gd -gt $s.gpuDMax) { $s.gpuDMax = $gd } }
        if ($null -ne $gdc -and ($null -eq $s.gpuDCMax -or $gdc -gt $s.gpuDCMax)) { $s.gpuDCMax = $gdc; $s.gpuDCAt = $r.Time }
        foreach ($tok in ([string]$r.GpuTop -split ' ')) { $kv = $tok -split ':'; if ($kv.Count -eq 2) { $v = Get-Num $kv[1]; if ($null -ne $v) { $gpuTop[$kv[0]] = [double]$gpuTop[$kv[0]] + $v } } }
        if ($r.Power -eq 'battery') { $s.battN++; $b = Get-Num $r.BattPct; if ($null -ne $b -and $b -ge 0 -and ($null -eq $s.battMin -or $b -lt $s.battMin)) { $s.battMin = $b } }
        if ($r.Saver -eq '1') { $s.saverN++ }
        if ($r.PowerMode) { $modes[$r.PowerMode] = [int]$modes[$r.PowerMode] + 1 }
        if ($null -ne $idle -and $idle -ge 300) { if (-not $tph) { $s.idleN++; if ($null -ne $cpu) { $s.idleCpuSum += $cpu } } }
        elseif ($r.App) { $apps[$r.App] = [int]$apps[$r.App] + 1; $h.Apps[$r.App] = [int]$h.Apps[$r.App] + 1 }
        if ($null -ne $late -and ($null -eq $s.lateMax -or $late -gt $s.lateMax)) { $s.lateMax = $late }
    }
    $min = { param($n) $n * $iv / 60 }
    $dur = { param($n) Format-Dur ($n * $iv) }

    # ---- sensors from LibreHardwareMonitor (written by the elevated logger; absent when it is not set up)
    # Real CPU temperature, fan (where the laptop gives it), package power. When the CPU temperature is there, it replaces the
    # ACPI thermal zone, which on many laptops is fake or flat.
    $sens = Import-Period 'sensors' $From $To 'Time'
    $sn = @{ cMax = $null; cMaxAt = ''; cSum = 0.0; cN = 0; allN = 0; tMax = $null; tMaxAt = ''; c90 = 0; c95 = 0; wMax = $null; wSum = 0.0; wN = 0; mhzMax = $null
        fanN = 0; fanMin = $null; fanMax = $null; fanSum = 0.0; fan0 = 0; fan0Hot = 0; fanFullHot = 0; fan2Min = $null; fan2Max = $null; ecMax = $null; coreMax = $null; coreMaxAt = '' }
    $sensHour = @{}; $limMax = [ordered]@{}; $ecRegMax = @{}
    $sT = New-Object 'Collections.Generic.List[long]'; $sC = New-Object 'Collections.Generic.List[object]'; $sF = New-Object 'Collections.Generic.List[object]'
    $sH = New-Object 'Collections.Generic.List[bool]'   # row taken during the one-off check's stress test / cool-down
    $fan0Runs = New-Object Collections.Generic.List[object]
    $sIv = 10.0
    if ($sens.Count) {
        foreach ($r in $sens) {
            $t = ConvertTo-Time ([string]$r.Time)
            $sT.Add($(if ($t) { $t.Ticks } else { 0L }))
            $sC.Add((Get-Num $r.CpuC)); $sF.Add((Get-Num $r.FanRpm))
            $sH.Add($(if ($oneoff.Count) { (& $inOneOff ([string]$r.Time)) -in 'stress', 'cool', 'selftest' } else { $false }))
        }
        # one row stands for the usual gap between rows (10 s by design), whatever the logger interval
        $gaps = New-Object Collections.Generic.List[double]
        for ($i = 1; $i -lt [math]::Min($sT.Count, 400); $i++) { $g = ($sT[$i] - $sT[$i - 1]) / 1e7; if ($g -gt 0 -and $g -le 120) { $gaps.Add($g) } }
        if ($gaps.Count) { $sIv = @($gaps | Sort-Object)[[int][math]::Floor($gaps.Count / 2)] }
        $run = $null
        for ($i = 0; $i -lt $sens.Count; $i++) {
            $r = $sens[$i]; $c = $sC[$i]; $fan = $sF[$i]
            $w = Get-Num $r.PkgW; $mhz = Get-Num $r.CpuMHz; $ec = Get-Num $r.EcC
            if ($null -ne $c) {
                $sn.allN++
                if ($sH[$i]) { if ($null -eq $sn.tMax -or $c -gt $sn.tMax) { $sn.tMax = $c; $sn.tMaxAt = [string]$r.Time } }
                else {
                    $sn.cSum += $c; $sn.cN++
                    if ($null -eq $sn.cMax -or $c -gt $sn.cMax) { $sn.cMax = $c; $sn.cMaxAt = [string]$r.Time }
                    if ($c -ge $WarmC) { $sn.c90++ }
                    if ($c -ge $HotC) { $sn.c95++ }
                }
                $hk = ([string]$r.Time).Substring(0, 13)
                if (-not $sensHour.ContainsKey($hk) -or $c -gt $sensHour[$hk]) { $sensHour[$hk] = $c }
            }
            if ($null -ne $w) { $sn.wSum += $w; $sn.wN++; if ($null -eq $sn.wMax -or $w -gt $sn.wMax) { $sn.wMax = $w } }
            if ($null -ne $mhz -and ($null -eq $sn.mhzMax -or $mhz -gt $sn.mhzMax)) { $sn.mhzMax = $mhz }
            if ($null -ne $ec -and $ec -gt 0 -and $ec -lt 128 -and ($null -eq $sn.ecMax -or $ec -gt $sn.ecMax)) { $sn.ecMax = $ec }
            $f2 = Get-Num $r.Fan2Rpm
            if ($null -ne $f2) { if ($null -eq $sn.fan2Min -or $f2 -lt $sn.fan2Min) { $sn.fan2Min = $f2 }; if ($null -eq $sn.fan2Max -or $f2 -gt $sn.fan2Max) { $sn.fan2Max = $f2 } }
            # the hottest core (outside the program's own load) and every sensor of the board (once a minute)
            $hc = Get-Num $r.CoreMaxC
            if ($null -ne $hc -and -not $sH[$i] -and ($null -eq $sn.coreMax -or $hc -gt $sn.coreMax)) { $sn.coreMax = $hc; $sn.coreMaxAt = [string]$r.Time }
            if ($r.EcTemps) { foreach ($kv in ([string]$r.EcTemps -split ';')) { $p = $kv -split '=', 2; $v = Get-Num $p[1]; if ($p.Count -eq 2 -and $null -ne $v -and (-not $ecRegMax.ContainsKey($p[0]) -or $v -gt $ecRegMax[$p[0]])) { $ecRegMax[$p[0]] = $v } } }
            foreach ($kv in ([string]$r.Limits -split ';')) {
                $p = $kv -split '=', 2
                if ($p.Count -eq 2 -and $p[0].Trim()) { $v = Get-Num $p[1]; if ($null -ne $v -and (-not $limMax.Contains($p[0].Trim()) -or $v -gt $limMax[$p[0].Trim()])) { $limMax[$p[0].Trim()] = $v } }
            }
            if ($null -ne $fan) {
                $sn.fanN++; $sn.fanSum += $fan
                if ($null -eq $sn.fanMin -or $fan -lt $sn.fanMin) { $sn.fanMin = $fan }
                if ($null -eq $sn.fanMax -or $fan -gt $sn.fanMax) { $sn.fanMax = $fan }
                if ($fan -eq 0) { $sn.fan0++ }
            }
            # the fan standing still while the CPU is hot: runs of such rows, with their times
            if ($null -ne $fan -and $fan -eq 0 -and $null -ne $c -and $c -ge 70) {
                $sn.fan0Hot++
                if ($run -and ($sT[$i] - $run.EndT) / 1e7 -le 3 * $sIv) { $run.EndT = $sT[$i]; $run.End = [string]$r.Time; $run.N++ }
                else { $run = @{ Start = [string]$r.Time; End = [string]$r.Time; EndT = $sT[$i]; N = 1 }; $fan0Runs.Add($run) }
            }
        }
        # the fan near its top speed and the CPU still near its limit: the cooling itself cannot keep up
        if ($null -ne $sn.fanMax -and $sn.fanMax -ge 1000) {
            for ($i = 0; $i -lt $sens.Count; $i++) {
                if (-not $sH[$i] -and $null -ne $sF[$i] -and $sF[$i] -ge 0.9 * $sn.fanMax -and $null -ne $sC[$i] -and $sC[$i] -ge $WarmC) { $sn.fanFullHot++ }
            }
        }
    }
    $useSensT = $sn.allN -gt 0
    $sdur = { param($n) Format-Dur ($n * $sIv) }
    $smin = { param($n) $n * $sIv / 60 }
    # A samples moment (clock below a share of base under load) gets the CPU temperature of the nearest sensor row
    # within 10 s: near the CPU's limit ($WarmC) means heat, anything cooler means a power or firmware limit.
    $classify = {
        param($Times)
        $res = @{ hot = 0; cool = 0; none = 0 }
        $j = 0
        foreach ($ts in $Times) {
            $tt = ConvertTo-Time $ts
            if (-not $tt -or -not $sT.Count) { $res.none++; continue }
            $t = $tt.Ticks
            while ($j + 1 -lt $sT.Count -and $sT[$j + 1] -le $t) { $j++ }
            $best = $null; $bd = [long]::MaxValue
            foreach ($k in $j, ($j + 1)) {
                if ($k -lt $sT.Count -and $null -ne $sC[$k]) { $d = [math]::Abs($sT[$k] - $t); if ($d -lt $bd) { $bd = $d; $best = $sC[$k] } }
            }
            if ($null -ne $best -and $bd -le 100000000L) { if ($best -ge $WarmC) { $res.hot++ } else { $res.cool++ } } else { $res.none++ }
        }
        $res
    }

    # processes: average share of the whole CPU over the covered time, and while nobody used the laptop
    # disk: MB read + written per process (all file I/O, network files included), and during the slow-disk moments
    $pAll = @{}; $pIdle = @{}; $ioAll = @{}; $ioBad = @{}; $pDet = @{}; $pDetIdle = @{}; $wrAll = @{}; $rdAll = @{}
    $selfRuns = @($oneoff | Where-Object { $_.Phase -eq 'selftest' })   # the monitor's own cooling test is not a culprit
    foreach ($p in $procRows) {
        $c = Get-Num $p.Cpu
        if ($null -ne $c -and $selfRuns.Count) { $pt = [string]$p.Time; foreach ($o in $selfRuns) { if ([string]::CompareOrdinal($pt, $o.Start) -ge 0 -and [string]::CompareOrdinal($pt, $o.End) -le 0) { $c = $null; break } } }
        if ($null -ne $c) {
            $pAll[$p.Name] = [double]$pAll[$p.Name] + $c
            $dt = [string]$p.Detail
            if ($dt) {
                if (-not $pDet[$p.Name]) { $pDet[$p.Name] = @{} }
                $pDet[$p.Name][$dt] = [double]$pDet[$p.Name][$dt] + $c
                if ($p.Idle -eq '1' -and -not ($oneoff.Count -and (& $inOneOff ([string]$p.Time)))) {
                    if (-not $pDetIdle[$p.Name]) { $pDetIdle[$p.Name] = @{} }
                    $pDetIdle[$p.Name][$dt] = [double]$pDetIdle[$p.Name][$dt] + $c
                }
            }
            if ($p.Idle -eq '1' -and -not ($oneoff.Count -and (& $inOneOff ([string]$p.Time)))) { $pIdle[$p.Name] = [double]$pIdle[$p.Name] + $c }
        }
        $io = Get-Num $p.IoMBs
        if ($io -gt 0) {
            $ioAll[$p.Name] = [double]$ioAll[$p.Name] + $io * $iv
            if ($diskBad.Contains($p.Time)) { $ioBad[$p.Name] = [double]$ioBad[$p.Name] + $io * $iv }
        }
        # writes apart from reads (rows of this version on: older ones have no WrMBs)
        $wrv = Get-Num $p.WrMBs
        if ($null -ne $wrv) {
            $wrAll[$p.Name] = [double]$wrAll[$p.Name] + $wrv * $iv
            if ($null -ne $io) { $rdAll[$p.Name] = [double]$rdAll[$p.Name] + [math]::Max(0, $io - $wrv) * $iv }
        }
    }
    $fmtMB = { param($mb) if ($mb -ge 1024) { '{0} ГБ' -f (F ($mb / 1024) '0.#') } else { '{0} МБ' -f (F $mb) } }
    # writes in decimal units, as the SSD counts them (Windows' counters are in binary MB)
    $fmtDec = { param($mib) $b = [double]$mib * 1MB; if ($b -ge 1e9) { '{0} ГБ' -f (F ($b / 1e9) '0.#') } else { '{0} МБ' -f (F ($b / 1e6)) } }
    # " (DiskWatch.ps1 ← svchost 15,1; -EncodedCommand ← claude 5,2)" after a program's share
    $detText = {
        param($Map, [string]$Name, [double]$Div)
        $d = $Map[$Name]
        if (-not $d -or $Div -le 0) { return '' }
        $parts = @($d.GetEnumerator() | Where-Object { $_.Value / $Div -ge 0.1 } | Sort-Object Value -Descending | Select-Object -First 3 | ForEach-Object { '{0} {1}' -f $_.Key, (F ($_.Value / $Div) '0.#') })
        if ($parts.Count) { ' (' + ($parts -join '; ') + ')' } else { '' }
    }
    $diskCulprits = (@($ioBad.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 4 | ForEach-Object { '{0} {1}' -f $_.Key, (& $fmtMB $_.Value) })) -join ', '

    # Windows events in the period
    $sys = Get-Ev @{ LogName = 'System'; Id = 41, 6008, 1001, 4101, 129, 153, 7, 11, 51, 2004, 37, 42, 107, 506, 507, 1; StartTime = $From; EndTime = $To } 3000
    $ev = @{ Kp41 = @(); E6008 = @(); Bsod = @(); GpuReset = @(); Disk = @(); LowMem = @(); Kpp = @(); Sleep = @() }
    foreach ($x in $sys) {
        $pn = [string]$x.ProviderName
        switch ($x.Id) {
            41 { if ($pn -match 'Kernel-Power') { $ev.Kp41 += $x } }
            6008 { if ($pn -eq 'EventLog') { $ev.E6008 += $x } }
            1001 { if ($pn -match 'WER-SystemErrorReporting|BugCheck') { $ev.Bsod += $x } }
            4101 { $ev.GpuReset += $x }
            # by provider: Kernel-Boot 153 and Hyper-V 129 are not disk events
            { $_ -in 129, 153, 7, 11, 51 } { if ($pn -match 'disk|stor|nvme|iaStor|ahci|amd_?sata') { $ev.Disk += $x } }
            2004 { $ev.LowMem += $x }
            37 { if ($pn -match 'Kernel-Processor-Power') { $ev.Kpp += $x } }
            { $_ -in 42, 107, 506, 507 } { if ($pn -match 'Kernel-Power') { $ev.Sleep += $x } }
            1 { if ($pn -match 'Power-Troubleshooter') { $ev.Sleep += $x } }
        }
    }
    $wheaG = Get-WheaGroups (Get-Ev @{ LogName = 'System'; ProviderName = 'Microsoft-Windows-WHEA-Logger'; StartTime = $From; EndTime = $To } $WheaMax); $wheaG = @($wheaG)
    $wheaN = [int]($wheaG | Measure-Object Count -Sum).Sum
    # Only the real crash/hang records: ".NET Runtime" also logs id 1000 (Windows' own multi-line telemetry).
    $appEv = Get-Ev @{ LogName = 'Application'; ProviderName = 'Application Error', 'Application Hang'; Id = 1000, 1002; StartTime = $From; EndTime = $To } 500
    $wer = @(Get-Ev @{ LogName = 'Application'; ProviderName = 'Windows Error Reporting'; Id = 1001; StartTime = $From; EndTime = $To } 300 |
        Where-Object { $_.Properties.Count -gt 5 -and [string]$_.Properties[2].Value -eq 'LiveKernelEvent' })
    # Windows Error Reporting re-sends a queued report (same dump file) many times a day until the upload works:
    # count each dump once, and only if the dump itself was written in this period (NAME-yyyyMMdd-HHmm.dmp).
    $werNew = New-Object Collections.Generic.List[object]
    $werSeen = @{}
    foreach ($x in @($wer | Sort-Object TimeCreated)) {
        $dm = if ($x.Properties.Count -gt 15) { [regex]::Match([string]$x.Properties[15].Value, '([^\\\s]+-(\d{8}-\d{4})\.dmp)') } else { [regex]::Match('', 'x') }
        $key = if ($dm.Success) { $dm.Groups[1].Value } elseif ($x.Properties.Count -gt 19 -and [string]$x.Properties[19].Value) { [string]$x.Properties[19].Value } else { [string]$x.RecordId }
        if ($werSeen.ContainsKey($key)) { continue }
        $werSeen[$key] = $true
        $when = $x.TimeCreated
        if ($dm.Success) { try { $when = [datetime]::ParseExact($dm.Groups[2].Value, 'yyyyMMdd-HHmm', $Inv) } catch { } }
        if ($when -ge $From.AddMinutes(-5)) { $werNew.Add($x) }
    }
    $wer = $werNew.ToArray()
    $thermalEv = Get-Ev @{ LogName = 'Microsoft-Windows-Kernel-Power/Thermal-Operational'; StartTime = $From; EndTime = $To } 200
    # Unexpected shutdowns: one per Kernel-Power 41 (with the 6008 of the same boot), plus a 6008 left alone.
    $crashes = Get-Crashes $ev.Kp41 $ev.E6008; $crashes = @($crashes)
    # Disk errors with the disk they are about (model and bus, also for a USB stick pulled out since).
    $diskGroups = @(); $diskLab = @{}
    if ($ev.Disk.Count) {
        $dNow = Get-DiskInventory; $dHist = Get-DiskHistory $From.AddDays(-30)
        foreach ($x in $ev.Disk) { $diskLab[[string]$x.RecordId] = Get-DiskEventLabel $x $dNow $dHist }
        $diskGroups = Get-DiskErrorGroups $ev.Disk $dNow $dHist; $diskGroups = @($diskGroups)
    }

    # sleep / standby / monitor off: stalls overlapping these are not freezes
    $quiet = New-Object Collections.Generic.List[object]
    $open = $null
    foreach ($x in ($ev.Sleep | Sort-Object TimeCreated)) {
        if ($x.Id -in 42, 506) { $open = $x.TimeCreated }
        elseif ($open) { $quiet.Add(@($open, $x.TimeCreated)); $open = $null }
    }
    foreach ($e in $eps) {
        if ($e.Kind -in 'gap', 'off') { $st = ConvertTo-Time $e.Start; $quiet.Add(@($st, $st.AddSeconds((Get-Num $e.Seconds)))) }
    }
    $freezes = @(); $sleepStalls = 0; $sleepSec = 0.0
    $hangs = @{}; $hangList = @(); $suspects = @(); $pools = @()
    foreach ($e in $eps) {
        $st = ConvertTo-Time $e.Start
        $sec = Get-Num $e.Seconds
        switch ($e.Kind) {
            'stall' {
                $isSleep = $sec -ge 60
                if (-not $isSleep) {
                    foreach ($q in $quiet) { if ($st -le $q[1].AddSeconds(30) -and $st.AddSeconds($sec) -ge $q[0].AddSeconds(-15)) { $isSleep = $true; break } }
                }
                if ($isSleep) { $sleepStalls++; $sleepSec += $sec } else { $freezes += [pscustomobject]@{ Start = $st; Sec = $sec } }
            }
            'hang' {
                $n = ([string]$e.Process -replace ' \(still hanging\)$', '')
                $g = $hangs[$n]
                if (-not $g) { $g = @{ N = 0; Max = 0.0; Sum = 0.0 }; $hangs[$n] = $g }
                $g.N++; $g.Sum += $sec; if ($sec -gt $g.Max) { $g.Max = $sec }
                $hangList += [pscustomobject]@{ Start = $st; Sec = $sec; Name = [string]$e.Process }
            }
            'suspect' { $suspects += [string]$e.Process }
            'pool' { $pools += [string]$e.Process }
            { $_ -in 'gap', 'off' } { $sleepSec += $sec }
        }
    }
    # context of a moment: the sample just before it
    $rowsArr = $rows.ToArray()
    function Get-Context([datetime]$T) {
        $key = Format-Time $T
        $best = $null
        foreach ($r in $rowsArr) { if ([string]::CompareOrdinal($r.Time, $key) -le 0) { $best = $r } else { break } }
        if (-not $best) { return '' }
        'CPU {0}%, {1} ГГц, {2} °C, диск {3}%, DPC {4}%, вільно {5} ГБ{6}' -f (F (Get-Num $best.CpuPct)), (F ((Get-Num $best.FreqMHz) / 1000) '0.0'), (F (Get-Num $best.ZoneC)),
            (F (Get-Num $best.DiskBusyPct)), (F (Get-Num $best.DpcPct) '0.#'), (F ((Get-Num $best.MemFreeMB) / 1024) '0.0'),
            ($(if ($best.App) { ', активна програма ' + $best.App } else { '' }) + $(if ($best.TopIo) { ', диск: ' + (([string]$best.TopIo -replace ':', ' ') -replace '(\d)( |$)', '$1 МБ/с$2') } else { '' }))
    }

    # ---- findings
    $flags = New-Object Collections.Generic.List[string]
    $oks = New-Object Collections.Generic.List[string]
    $tags = New-Object Collections.Generic.List[string]
    if ($freezes.Count) {
        $longest = ($freezes | Measure-Object Sec -Maximum).Maximum
        $flags.Add(('Система зависала повністю {0} {1}, найдовше {2}. Так буває через драйвер, прошивку або перегрів. Деталі нижче.' -f $freezes.Count, (Get-Plural $freezes.Count 'раз' 'рази' 'разів'), (Format-Dur $longest)))
        $tags.Add(('зависання {0}' -f $freezes.Count))
    } else { $oks.Add('Повних зависань системи не було.') }
    if ($hangs.Count) {
        $parts = @($hangs.GetEnumerator() | Sort-Object { $_.Value.Sum } -Descending | Select-Object -First 6 | ForEach-Object { '{0} {1}× (до {2})' -f $_.Key, $_.Value.N, (Format-Dur $_.Value.Max) })
        $total = ($hangList | Measure-Object).Count
        $flags.Add(('Програми не відповідали {0} {1}: {2}.' -f $total, (Get-Plural $total 'раз' 'рази' 'разів'), ($parts -join ', ')))
        if ($hangs.Contains('explorer') -or $hangs.Contains('dwm')) { $flags.Add('Зависав інтерфейс Windows (explorer): для користувача це виглядає як зависання всього ноутбука.') }
        $tags.Add(('не відповідали програми {0}' -f $total))
    } else { $oks.Add('Вікна програм не зависали.') }
    # An ACPI zone that does not move at all (27.9 °C under any load) is not a CPU sensor: say so instead of "ok".
    $zoneFlat = ($s.zoneN -ge 30 -and ($s.zoneMax - $s.zoneMin) -lt 1 -and $s.zoneMax -lt 50)
    if ($s.zoneN -ge 30) { $State.zoneFlat = [bool]$zoneFlat }   # for the urgent letters between reports
    if ($useSensT) {
        # real CPU temperature from the sensor; the ACPI zone is not used for verdicts then
        $c90min = & $smin $sn.c90
        if ($sn.cMax -ge $HotC) {
            $flags.Add(('Процесор нагрівався до {0} °C ({1}): {4} °C і вище {2}, {5} °C і вище {3}. Біля {6} °C цей процесор сам скидає частоту, щоб не перегрітися.' -f
                (F $sn.cMax), $sn.cMaxAt.Substring(11, 5), (& $sdur $sn.c95), (& $sdur $sn.c90), $HotC, $WarmC, $MaxC))
            $tags.Add(('перегрів {0}°C' -f [math]::Round($sn.cMax)))
            if ($c90min -ge 10) { $tags.Add('гарячий') }
        } elseif ($c90min -ge 10) {
            $flags.Add(('Процесор довго був гарячим: {3} °C і вище {0}, максимум {1} °C ({2}).' -f (& $sdur $sn.c90), (F $sn.cMax), $sn.cMaxAt.Substring(11, 5), $WarmC))
            $tags.Add('гарячий')
        } elseif ($sn.cN) { $oks.Add(('Температура процесора за датчиком до {0} °C ({1}), у середньому {2} °C{3}.' -f (F $sn.cMax), $sn.cMaxAt.Substring(11, 5), (F ($sn.cSum / $sn.cN)), $(if ($null -ne $sn.tMax) { ' (без стрес-тесту разової перевірки)' } else { '' }))) }
    } elseif ($zoneFlat) {
        $flags.Add(('Справжньої температури процесора не видно: термозона ACPI весь час показує {0} °C, це не датчик процесора. Щоб її бачити, встановіть датчики: вкладка «Фоновий моніторинг» → «Температура процесора й вентилятор».' -f (F $s.zoneMax)))
    } elseif ($null -ne $s.zoneMax) {
        if ($s.z95 -gt 0) { $flags.Add(('Процесор нагрівався до {0} °C, {2} °C і вище {1}.' -f (F $s.zoneMax), (& $dur $s.z95), $HotC)); $tags.Add('перегрів') }
        elseif ((& $min $s.z90) -ge 10) { $flags.Add(('Процесор довго був гарячим: {2} °C і вище {0}, максимум {1} °C.' -f (& $dur $s.z90), (F $s.zoneMax), $WarmC)); $tags.Add('гарячий') }
        else { $oks.Add(('Температура процесора до {0} °C ({1}).' -f (F $s.zoneMax), $s.zoneMaxAt.Substring(11, 5))) }
    }
    if ($sn.fanN) {
        if ((& $smin $sn.fan0Hot) -ge 2) {
            $runs = @($fan0Runs | Select-Object -First 5 | ForEach-Object { '{0}–{1}' -f $_.Start.Substring(11, 5), $_.End.Substring(11, 5) })
            $flags.Add(('УВАГА: вентилятор стояв (0 об/хв), коли процесор мав 70+ °C: разом {0} ({1}{2}). Так бути не повинно: схоже, вентилятор не крутиться або заклинив. Перевірте, чи він шумить під навантаженням, і почистіть його від пилу.' -f
                (& $sdur $sn.fan0Hot), ($runs -join ', '), $(if ($fan0Runs.Count -gt 5) { ' та ще {0}' -f ($fan0Runs.Count - 5) } else { '' })))
            $tags.Add('вентилятор?')
        } elseif ($sn.fanMax -gt 0) { $oks.Add(('Вентилятор крутився, до {0} об/хв.' -f (F $sn.fanMax))) }
        if ((& $smin $sn.fanFullHot) -ge 5) {
            $flags.Add(('Охолодження не встигає навіть на повних обертах вентилятора: {0} процесор тримався на {2}+ °C, коли вентилятор крутився на {1}+ об/хв. Найчастіша причина: пил у радіаторі або висохла термопаста.' -f
                (& $sdur $sn.fanFullHot), (F ([math]::Floor(0.9 * $sn.fanMax / 100) * 100)), $WarmC))
            $tags.Add('охолодження')
        }
    }
    $thrDone = $false
    if ($useSensT -and $thrT.Count) {
        # why the clock dropped: heat (near the CPU's limit at that moment) or a power / firmware limit
        $th = & $classify $thrT
        $share = if ($s.loadN) { $s.throttleN / $s.loadN * 100 } else { 0 }
        if (($s.loadN -ge (300 / $iv) -and $share -ge 20) -or (& $min $th.hot) -ge 2) {
            $parts = @()
            if ($th.hot) { $parts += 'через перегрів (процесор мав {1}+ °C) {0}' -f (& $dur $th.hot), $WarmC }
            if ($th.cool) { $parts += 'не через температуру, а через обмеження живлення чи прошивки {0} (зарядка, батарея, режим живлення, BIOS)' -f (& $dur $th.cool) }
            if ($th.none) { $parts += 'без даних датчика {0}' -f (& $dur $th.none) }
            $flags.Add(('Під навантаженням частота падала нижче 60% базової у {0}% часу ({1}), мінімум {2} МГц: {3}.' -f (F $share), (& $dur $s.throttleN), (F $s.minFreqLoad), ($parts -join '; ')))
            $tags.Add($(if ($th.hot -ge 2 * $th.cool) { 'тротлінг від перегріву' } elseif ($th.cool -ge 2 * $th.hot) { 'тротлінг не від перегріву' } else { 'тротлінг: перегрів і живлення' }))
            $thrDone = $true
        }
    }
    if (-not $thrDone -and $s.loadN -ge (300 / $iv)) {
        $share = $s.throttleN / $s.loadN * 100
        if ($share -ge 20) {
            $flags.Add(('Під навантаженням частота падала нижче 60% базової у {0}% часу ({1}), мінімум {2} МГц.' -f (F $share), (& $dur $s.throttleN), (F $s.minFreqLoad)))
            $tags.Add('тротлінг')
        } else { $oks.Add(('Під навантаженням частота трималась (мінімум {0} МГц).' -f (F $s.minFreqLoad))) }
    }
    if ((& $min $s.severeN) -ge 1) {
        $why = 'так поводиться ноутбук при сильному перегріві або слабкій зарядці'
        if ($useSensT) {
            $sv = & $classify $sevT
            if ($sv.hot -gt 0 -and $sv.hot -ge $sv.cool) { $why = 'процесор мав тоді {0}+ °C, тобто це перегрів' -f $WarmC }
            elseif ($sv.cool -gt 0) { $why = 'температура процесора була нормальна, тож причина в живленні: слабка чи не рідна зарядка, батарея, режим живлення або BIOS' }
        }
        $flags.Add(('Частота процесора падала нижче третини базової при навантаженні {0}: {1}.' -f (& $dur $s.severeN), $why))
        if (-not @($tags | Where-Object { $_ -like 'тротлінг*' }).Count) { $tags.Add('тротлінг') }
    }
    if ($null -ne $s.gpuDCMax -and $s.gpuDCMax -ge 87) {
        $flags.Add(('Дискретне відеоядро нагрівалось до {0} °C ({1}).' -f (F $s.gpuDCMax), $s.gpuDCAt.Substring(11, 5)))
        $tags.Add('гаряче відеоядро')
    }
    if ($ev.Kpp.Count) { $flags.Add(('Прошивка обмежувала частоту процесора (подія 37): {0} {1}.' -f $ev.Kpp.Count, (Get-Plural $ev.Kpp.Count 'раз' 'рази' 'разів'))) }
    if ($thermalEv.Count) { $flags.Add(('Windows записала {0} теплових подій (Thermal-Operational).' -f $thermalEv.Count)) }
    if ($s.dpcHighN -ge (60 / $iv) -or $s.dpcMax -ge 15) {
        $flags.Add(('Драйвери забирали процесор: DPC до {0}%, понад 5% {1}.' -f (F $s.dpcMax), (& $dur $s.dpcHighN)))
        $tags.Add('драйвери')
    }
    if ($s.diskSlowN -ge (60 / $iv)) {
        $flags.Add(('Диск відповідав повільно: затримка понад 100 мс {0}, максимум {1} мс.' -f (& $dur $s.diskSlowN), (F $s.diskLatMax)))
        $tags.Add('диск')
    }
    if ($s.diskBusyN -ge (60 / $iv)) {
        $flags.Add(('Диск був зайнятий на 95%+ {0}.' -f (& $dur $s.diskBusyN)))
        if (-not $tags.Contains('диск')) { $tags.Add('диск') }
    }
    if ($diskCulprits -and ($s.diskBusyN -ge (60 / $iv) -or $s.diskSlowN -ge (60 / $iv))) { $flags.Add('Найбільше читали й писали в ці хвилини: ' + $diskCulprits + '.') }
    foreach ($g in $diskGroups) {
        $flags.Add(('Помилки диска в журналі: {0}.{1}' -f (Format-DiskErrorGroup $g), $(if ($g.Removable) { ' Це не внутрішній диск ноутбука, а знімний накопичувач: ноутбуку його збої не шкодять, але програма, запущена з нього, може зависнути.' } else { '' })))
    }
    if (@($diskGroups | Where-Object { -not $_.Removable }).Count) { if (-not $tags.Contains('диск')) { $tags.Add('диск') } }
    elseif ($diskGroups.Count) { $tags.Add('збій флешки') }
    if ($null -ne $s.ssdMax) {
        if ($s.ssdMax -ge 70) { $flags.Add(('SSD нагрівався до {0} °C: при 70+ °C він сам сповільнюється.' -f (F $s.ssdMax))); $tags.Add('SSD гарячий') }
        else { $oks.Add(('SSD до {0} °C.' -f (F $s.ssdMax))) }
    }
    $miss = Get-MissingCoreText
    if ($miss) {
        $flags.Add(('Windows не віддає частину лічильників продуктивності, тож у звіті немає даних про: {0}. Програма тут ні до чого: пошкоджено реєстр лічильників Windows. Лікується так: PowerShell від імені адміністратора, команда «lodctr /R», потім перезавантаження. Монітор сам підхопить лічильники, щойно вони запрацюють.' -f $miss))
        $tags.Add('неповні дані')
    }
    if ($s.memLowN -ge (60 / $iv)) {
        $flags.Add(('Не вистачало памʼяті: вільно менше 500 МБ {0}, мінімум {1} МБ. Найбільше займали тоді: {2}.' -f (& $dur $s.memLowN), (F $s.memMin),
            ((@($memMinTop -split ' ' | Where-Object { $_ } | ForEach-Object { $kv = $_ -split ':'; '{0} {1}' -f $kv[0], (& $fmtMB (Get-Num $kv[1])) })) -join ', ')))
        $tags.Add('памʼять')
    }
    if ($ev.LowMem.Count) { $flags.Add(('Windows попереджала про нестачу памʼяті (подія 2004): {0}.' -f $ev.LowMem.Count)) }
    foreach ($c in @($crashes | Select-Object -Last 3)) { $flags.Add('Аварійне вимкнення. ' + $c.Text) }
    if ($crashes.Count -gt 3) { $flags.Add(('Усього аварійних вимкнень: {0}, усі в розділі «АВАРІЙНІ ВИМКНЕННЯ».' -f $crashes.Count)) }
    if ($crashes.Count) { $tags.Insert(0, $(if ($crashes.Count -gt 1) { 'аварійні вимкнення {0}' -f $crashes.Count } else { 'аварійне вимкнення' })) }
    $crash = @()
    if ($ev.Bsod.Count) { $crash += 'синіх екранів {0}' -f $ev.Bsod.Count }
    $wheaBad = @($wheaG | Where-Object { Test-WheaSerious $_ })
    foreach ($g in $wheaBad) { $flags.Add(('Залізо повідомило про збій (WHEA) — ' + (Format-WheaGroup $g) + '. ' + (Get-WheaAdvice $g.Kind $g.Fatal))) }
    if ($wheaBad.Count) { $tags.Add('апаратні помилки') }
    if ($ev.GpuReset.Count) { $crash += 'перезапусків відеодрайвера {0}' -f $ev.GpuReset.Count }
    if ($wer.Count) {
        $lkNames = @{ '117' = 'відеодрайвер'; '141' = 'відеоядро'; '144' = 'USB 3'; '193' = 'графіка Windows' }
        $lkCodes = @($wer | Group-Object { ([string]$_.Properties[5].Value).ToLower() } | Sort-Object Count -Descending | ForEach-Object { '{0}{1} ×{2}' -f $_.Name, $(if ($lkNames[$_.Name]) { ' ' + $lkNames[$_.Name] } else { '' }), $_.Count })
        $crash += 'драйвер переставав відповідати й Windows його перезапускала (LiveKernelEvent) {0}: {1}' -f $wer.Count, ($lkCodes -join ', ')
    }
    if ($crash.Count) { $flags.Add('Збої: ' + ($crash -join ', ') + '.'); $tags.Add('збої') }
    elseif (-not $crashes.Count) { $oks.Add($(if ($wheaN) { 'Аварійних вимкнень і синіх екранів не було.' } else { 'Аварійних вимкнень, синіх екранів і апаратних помилок не було.' })) }
    else { $oks.Add($(if ($wheaN) { 'Синіх екранів не було.' } else { 'Синіх екранів і апаратних помилок не було.' })) }
    if ($wheaN -and -not $wheaBad.Count) { $oks.Add(('Шина PCIe сама виправила дрібні помилки: {0}. Дані цілі, це нешкідливо.' -f $wheaN)) }
    $batSec = Get-BatterySection $From $To
    $devSec = Get-DeviceSection $From $To
    foreach ($q in $batSec, $devSec) {
        foreach ($x in $q.Flags) { $flags.Add($x) }
        foreach ($x in $q.Oks) { $oks.Add($x) }
        if ($q.Tag) { $tags.Add($q.Tag) }
    }
    if ($s.idleN -ge (300 / $iv)) {
        $idleAvg = $s.idleCpuSum / $s.idleN
        $topIdle = @($pIdle.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 4 | ForEach-Object { '{0} {1}%{2}' -f $_.Key, (F ($_.Value / $s.idleN) '0.#'), (& $detText $pDetIdle $_.Key $s.idleN) })
        if ($idleAvg -ge 10) {
            $flags.Add(('Коли ноутбуком не користувалися, процесор був зайнятий у середньому на {0}%: {1}.' -f (F $idleAvg), ($topIdle -join ', ')))
            $tags.Add('навантаження в простої')
        } else { $oks.Add(('У простої процесор відпочивав ({0}% у середньому).' -f (F $idleAvg))) }
    }
    $hideSec = Get-HideSection @(Import-Period 'episodes' $To.AddDays(-7) $To 'Start' | ForEach-Object { $_ } | Where-Object { $_.Kind -eq 'hide' }) $From
    foreach ($x in $hideSec.Flags) { $flags.Add($x) }
    if ($hideSec.Suspect -and -not ($suspects.Count -or $pools.Count)) { $tags.Insert(0, 'ПІДОЗРА НА МАЙНЕР') }
    if ($suspects.Count -or $pools.Count) {
        $flags.Add(('Підозра на майнер: {0}. Запустіть разову перевірку (вкладка «Разова перевірка»): вона шукає сліди троянів і підкаже, що робити.' -f ((@($suspects) + @($pools) | Sort-Object -Unique) -join '; ')))
        $tags.Insert(0, 'ПІДОЗРА НА МАЙНЕР')
    }
    # ---- program updates (update.ps1): the monitor's own and the elevated sensor logger's
    $updLines = New-Object Collections.Generic.List[string]
    $updSrc = @(
        @{ Path = (Join-Path $UpdStage 'history.csv'); Ok = 'Програму оновлено'; Name = 'програми' },
        @{ Path = (Join-Path $env:ProgramFiles 'HeatDiag\update\history.csv'); Ok = 'Запис датчиків оновлено'; Name = 'запису датчиків' })
    foreach ($src in $updSrc) {
        if (-not (Test-Path -LiteralPath $src.Path)) { continue }
        foreach ($h in @(Import-Csv -LiteralPath $src.Path -ErrorAction SilentlyContinue)) {
            $ht = ConvertTo-Time ([string]$h.Time)
            if (-not $ht -or $ht -lt $From -or $ht -gt $To) { continue }
            $when = $ht.ToString('dd.MM HH:mm', $Inv)
            switch ([string]$h.Event) {
                'ok' { $updLines.Add(('{0} з версії {1} до {2} ({3}).' -f $src.Ok, $h.From, $h.To, $when)) }
                'failed' { $updLines.Add(('Оновлення {0} до {1} не вдалося поставити ({2}), спробую пізніше: {3}' -f $src.Name, $h.To, $when, $h.Detail)) }
                'rolledback' { $flags.Add(('Нова версія {0} {1} не запустилась, тож повернуто попередню {2} ({3}).' -f $src.Name, $h.From, $h.To, $when)) }
                'rejected' { $flags.Add(('Оновлення {0} відхилено ({1}): реліз на GitHub не пройшов перевірку підпису чи контрольної суми, встановлену версію не змінено. {2}' -f $src.Name, $when, $h.Detail)) }
            }
        }
    }
    $sensVer = ''
    try { $vp = Join-Path $env:ProgramFiles 'HeatDiag\version.txt'; if (Test-Path -LiteralPath $vp) { $sensVer = ([IO.File]::ReadAllText($vp)).Trim() } } catch { }

    # ---- weekly cooling test
    $stSec = Get-SelfTestSection $From $To
    foreach ($x in $stSec.Flags) { $flags.Add($x) }
    foreach ($x in $stSec.Oks) { $oks.Add($x) }
    if ($stSec.Tag -and -not @($tags | Where-Object { $_ -like ($stSec.Tag + '*') }).Count) { $tags.Add($stSec.Tag) }
    $mtSec = Get-MaintenanceSection $From $To
    foreach ($x in $mtSec.Flags) { $flags.Add($x) }
    if ($mtSec.Tag) { $tags.Add($mtSec.Tag) }

    # ---- SSD writes, wear and free space
    $dsk = Get-DiskSection $From $To $rows $crashes.Count
    foreach ($x in $dsk.Flags) { $flags.Add($x) }
    foreach ($x in $dsk.Oks) { $oks.Add($x) }
    foreach ($x in $dsk.Tags) { if (-not $tags.Contains($x)) { $tags.Add($x) } }

    $me = ''
    if ($null -ne $State.meCpuPct) { $me = 'Сам монітор: {0}% процесора, {1} МБ памʼяті.' -f (F $State.meCpuPct '0.0#'), (F $State.meMemMB) }

    # ---- text
    $L = New-Object Collections.Generic.List[string]
    $L.Add(('Ноутбук {0}{1}' -f $env:COMPUTERNAME, $(if ($ModelText) { " ($ModelText)" } else { '' })))
    $L.Add(('Період: {0} – {1}' -f $From.ToString('dd.MM HH:mm', $Inv), $To.ToString('dd.MM HH:mm', $Inv)))
    $L.Add(('Ноутбук працював {0}; спав або був вимкнений {1}.' -f (Format-Dur $covSec), (Format-Dur ([math]::Max(0, ($To - $From).TotalSeconds - $covSec)))))
    $L.Add(('Версія програми: {0}{1}.' -f $(if ($AppVersion -eq '0.0') { 'без номера (копія не з релізу)' } else { $AppVersion }), $(if ($sensVer -and $sensVer -ne $AppVersion) { '; запису датчиків: ' + $sensVer } else { '' })))
    foreach ($x in $updLines) { $L.Add($x) }
    $L.Add('')
    if ($flags.Count) { $L.Add('ВАРТО УВАГИ'); foreach ($x in $flags) { $L.Add('[!] ' + $x) }; $L.Add('') }
    $L.Add('ГАРАЗД'); foreach ($x in $oks) { $L.Add('[ok] ' + $x) }
    $L.Add('')
    $L.Add('ЗАГАЛОМ')
    if ($s.cpuN) { $L.Add(('Процесор: у середньому {0}%{1}.' -f (F ($s.cpuSum / $s.cpuN)), $(if ($s.pkgN) { ', потужність до {0} Вт (у середньому {1} Вт)' -f (F $s.pkgMax '0.#'), (F ($s.pkgSum / $s.pkgN) '0.#') } else { '; потужності Windows не показує' }))) }
    else { $L.Add('Процесор: немає даних (Windows не віддала лічильники процесора).') }
    if ($null -ne $s.memMin) { $L.Add(('Памʼять: мінімум вільної {0} ГБ, зайнято до {1}% від доступного обсягу (з файлом підкачки).' -f (F ($s.memMin / 1024) '0.0'), (F $s.commitMax))) }
    else { $L.Add('Памʼять: немає даних (Windows не віддала лічильники памʼяті).') }
    if ($null -ne $s.diskLatMax) { $L.Add(('Диск: максимальна затримка {0} мс; зайнятий на 95%+ {1}.' -f (F $s.diskLatMax), (& $dur $s.diskBusyN))) }
    else { $L.Add('Диск: немає даних (Windows не віддала лічильники дисків).') }
    if ($s.gpuIN -or $s.gpuDN) {
        $vp = @()
        if ($s.gpuIN) { $vp += 'вбудоване в середньому {0}%, до {1}%' -f (F ($s.gpuISum / $s.gpuIN)), (F $s.gpuIMax) }
        if ($s.gpuDN) {
            $d = 'дискретне до {0}%, працювало {1}' -f (F $s.gpuDMax), (Format-Dur ($s.gpuDOnN / $s.gpuDN * $covSec))
            if ($null -ne $s.gpuDCMax) { $d += ', температура до {0} °C' -f (F $s.gpuDCMax) }
            $vp += $d
        }
        $L.Add('Відеоядро: ' + ($vp -join '; ') + '.')
    } elseif ($null -ne $s.gpuMax) { $L.Add(('Відеоядро: до {0}%.' -f (F $s.gpuMax))) }
    $pw = @()
    if ($s.battN) { $pw += 'від батареї {0} (заряд до {1}%)' -f (& $dur $s.battN), (F $s.battMin) } else { $pw += 'увесь час від мережі' }
    if ($s.saverN) { $pw += 'економія заряду {0}' -f (& $dur $s.saverN) }
    if ($modes.Count) {
        $names = @{ efficiency = 'максимальна економія'; 'better-battery' = 'краща автономність'; balanced = 'збалансований'; performance = 'максимальна продуктивність' }
        $pw += 'режим живлення: ' + ((@($modes.GetEnumerator() | Sort-Object Value -Descending | ForEach-Object { '{0} {1}%' -f $(if ($names[$_.Key]) { $names[$_.Key] } else { $_.Key }), (F ($_.Value / $rows.Count * 100)) })) -join ', ')
    }
    $L.Add('Живлення: ' + ($pw -join '; ') + '.')
    if ($s.idleN) { $L.Add(('Без миші й клавіатури 5+ хв: {0}.' -f (& $dur $s.idleN))) }
    $fromS = Format-Time $From; $toS = Format-Time $To
    foreach ($g in @($oneoff | Where-Object { $_.Phase -ne 'selftest' -and [string]::CompareOrdinal($_.End, $fromS) -ge 0 -and [string]::CompareOrdinal($_.Start, $toS) -le 0 } | Group-Object Run)) {
        $rs = ConvertTo-Time (@($g.Group | Sort-Object Start)[0].Start); $re = ConvertTo-Time (@($g.Group | Sort-Object End)[-1].End)
        $txt = 'Разова перевірка: {0}–{1}' -f $rs.ToString('dd.MM HH:mm', $Inv), $re.ToString('HH:mm', $Inv)
        foreach ($ph in @($g.Group | Where-Object { $_.Phase -in 'stress', 'scan' })) {
            $txt += ', {0} {1}–{2}' -f $(if ($ph.Phase -eq 'stress') { 'стрес-тест' } else { 'перевірка Defender' }), (ConvertTo-Time $ph.Start).ToString('HH:mm', $Inv), (ConvertTo-Time $ph.End).ToString('HH:mm', $Inv)
        }
        $L.Add($txt + '. Її власне навантаження не враховано у висновках про перегрів, тротлінг і простій.')
    }
    if ($null -ne $s.lateMax) { $L.Add(('Найбільша затримка потоку-сторожа: {0} мс (зависанням вважається від 1000 мс).' -f (F $s.lateMax))) }
    if ($me) { $L.Add($me) }
    if ($sens.Count) {
        $L.Add('')
        $L.Add('ДАТЧИКИ (LibreHardwareMonitor)')
        if ($useSensT) {
            $hot = ''
            if ($sn.c90) { $hot = '; {1} °C і вище {0}' -f (& $sdur $sn.c90), $WarmC; if ($sn.c95) { $hot += ', {1} °C і вище {0}' -f (& $sdur $sn.c95), $HotC } }
            $hot += '; сам скидає частоту біля {0} °C' -f $MaxC
            if ($sn.cN) { $L.Add(('Процесор: до {0} °C ({1}), у середньому {2} °C{3}.' -f (F $sn.cMax), $sn.cMaxAt.Substring(11, 5), (F ($sn.cSum / $sn.cN)), $hot)) }
            if ($null -ne $sn.tMax) { $L.Add(('Процесор під час стрес-тесту разової перевірки: до {0} °C ({1}); у висновках вище не враховано.' -f (F $sn.tMax), $sn.tMaxAt.Substring(11, 5))) }
        } else { $L.Add('Процесор: температуру датчик не віддав.') }
        if ($sn.wN) { $L.Add(('Потужність процесора: до {0} Вт, у середньому {1} Вт.' -f (F $sn.wMax '0.#'), (F ($sn.wSum / $sn.wN) '0.#'))) }
        if ($null -ne $sn.mhzMax) { $L.Add(('Найвища частота ядра: {0} МГц.' -f (F $sn.mhzMax))) }
        if ($sn.fanN) {
            $still = ''
            if ($sn.fan0) { $still = '; стояв {0}% часу' -f (F ($sn.fan0 / $sn.fanN * 100)); if ($sn.fan0Hot) { $still += ', з них {0}, коли процесор мав 70+ °C' -f (& $sdur $sn.fan0Hot) } }
            $L.Add(('Вентилятор: від {0} до {1} об/хв, у середньому {2}{3}.{4}' -f (F $sn.fanMin), (F $sn.fanMax), (F ($sn.fanSum / $sn.fanN)), $still, $(if ($sn.fan2Max -gt 0) { ' Другий вентилятор (зазвичай відеокарти): від {0} до {1} об/хв.' -f (F $sn.fan2Min), (F $sn.fan2Max) } elseif ($null -ne $sn.fan2Max) { ' Лічильник другого вентилятора весь час показує 0: або другого вентилятора немає, або він не крутиться.' } else { '' })))
        } else {
            $ss = Get-SensorsState
            $L.Add($(if ($ss -and $ss.fanSilent) { 'Вентилятор: лічильник обертів у ноутбуці є, але він весь час показує 0. Або ця модель обертів не повідомляє, або вентилятор справді не крутиться. Перевірте на слух, коли ноутбук гарячий.' }
                    elseif ($ss -and -not $ss.thinkPad -and $Laptop.Key) { 'Вентилятор: обертів не видно, ця модель {0} їх програмам не віддає. Що саме вона відповіла, записано в sensors-inventory.txt.' -f $Laptop.Brand }
                    else { 'Вентилятор: обертів не видно (ноутбук їх не віддає або контролер не відповів).' }))
        }
        if ($null -ne $sn.coreMax) { $L.Add(('Найгарячіше ядро: до {0} °C ({1}). Різницю між ядрами під повним навантаженням показує тест охолодження.' -f (F $sn.coreMax), $sn.coreMaxAt.Substring(11, 5))) }
        # ThinkPad: sensors by their EC address ("78"); other brands: by the name the maker's interface gives
        $ecHex = @($ecRegMax.Keys | Where-Object { $_ -match '^[0-9A-F]{2}$' } | Sort-Object); $ecNamed = @($ecRegMax.Keys | Where-Object { $_ -notmatch '^[0-9A-F]{2}$' } | Sort-Object)
        if ($ecNamed.Count) { $L.Add(('Датчики самого ноутбука ({0}), найвищі за період: ' -f $(if ($Laptop.Brand) { $Laptop.Brand } else { 'прошивка' })) + ((@($ecNamed | ForEach-Object { '{0} {1} °C' -f $_, (F $ecRegMax[$_]) })) -join ', ') + '.') }
        if ($ecHex.Count) { $L.Add('Датчики контролера ThinkPad (EC), найвищі за період: ' + ((@($ecHex | ForEach-Object { '0x{0} {1} °C' -f $_, (F $ecRegMax[$_]) })) -join ', ') + '. Що який означає, залежить від моделі (див. README.md).') }
        elseif ($null -ne $sn.ecMax) { $L.Add(('Датчик контролера плати (EC): до {0} °C.' -f (F $sn.ecMax))) }
        if ($limMax.Count) { $L.Add('Ліміти процесора, найбільші значення: ' + ((@($limMax.Keys | ForEach-Object { '{0} {1}' -f $_, (F $limMax[$_] '0.#') })) -join ', ') + '.') }
        $L.Add(('Записів датчиків: {0}, разом {1}.' -f $sens.Count, (Format-Dur ($sens.Count * $sIv))))
    }
    if ($stSec.Lines.Count) {
        $L.Add('')
        $L.Add('ТЕСТ ОХОЛОДЖЕННЯ (раз на тиждень: 3 хв повного навантаження, коли ноутбук від мережі й ним не користуються)')
        foreach ($x in $stSec.Lines) { $L.Add($x) }
    }
    if ($mtSec.Lines.Count) {
        $L.Add('')
        $L.Add('ОБСЛУГОВУВАННЯ (пил, термопаста, вентилятор; за тестами охолодження)')
        foreach ($x in $mtSec.Lines) { $L.Add($x) }
    }
    if ($dsk.Lines.Count) {
        $L.Add('')
        $L.Add('ДИСКИ (запис, знос і вільне місце)')
        foreach ($x in $dsk.Lines) { $L.Add($x) }
    }
    if ($batSec.Lines.Count) {
        $L.Add('')
        $L.Add('БАТАРЕЯ (знос)')
        foreach ($x in $batSec.Lines) { $L.Add($x) }
    }
    if ($devSec.Lines.Count) {
        $L.Add('')
        $L.Add('ПРИСТРОЇ З ПОМИЛКАМИ (диспетчер пристроїв)')
        foreach ($x in $devSec.Lines) { $L.Add('  ' + $x) }
    }
    $lap = Get-LaptopLines $LaptopId $CpuName (Get-WindowsKind)
    if (@($lap).Count) {
        $L.Add('')
        $L.Add(('КОРИСНЕ ДЛЯ ЦЬОГО НОУТБУКА ({0})' -f $ModelText))
        foreach ($x in $lap) { $L.Add($x) }
    }
    if ($wheaG.Count) {
        $L.Add('')
        $L.Add('АПАРАТНІ ПОМИЛКИ (WHEA: про них повідомляє саме залізо)')
        foreach ($g in $wheaG) { $L.Add('  ' + (Format-WheaGroup $g)) }
        # the serious ones are explained at the top of the report
        foreach ($x in @($wheaG | Where-Object { -not (Test-WheaSerious $_) } | ForEach-Object { Get-WheaAdvice $_.Kind $_.Fatal } | Select-Object -Unique)) { $L.Add('  Що це означає: ' + $x) }
        if ($wheaN -ge $WheaMax) { $L.Add(('  Пораховано лише останні {0}, насправді їх більше.' -f $WheaMax)) }
    }

    $L.Add('')
    $L.Add('ПО ГОДИНАХ')
    $L.Add('Година  CPU%  Темп°C   Вт  ГГц*  SSD°C  Завис.  Не відп.  Програма')
    $hSens = 0; $hZone = 0
    foreach ($hk in $hours.Keys) {
        $h = $hours[$hk]
        $fz = @($freezes | Where-Object { $_.Start.ToString('yyyy-MM-dd HH', $Inv) -eq $hk }).Count
        $hg = @($hangList | Where-Object { $_.Start.ToString('yyyy-MM-dd HH', $Inv) -eq $hk }).Count
        $topApp = @($h.Apps.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 1 | ForEach-Object { $_.Key })
        # the hour's max CPU temperature from the sensor when there is one, otherwise the ACPI zone
        $tv = $h.Zone
        if ($sensHour.ContainsKey($hk)) { $tv = $sensHour[$hk]; $hSens++ } elseif ($zoneFlat) { $tv = $null } elseif ($null -ne $h.Zone) { $hZone++ }
        $L.Add(('{0,-6} {1,5} {2,7} {3,4} {4,5} {5,6} {6,7} {7,9}  {8}' -f ($hk.Substring(11, 2) + ':00'), (F ($h.CpuSum / [math]::Max(1, $h.N))), (F $tv), (F $h.W),
            $(if ($null -ne $h.MinFreq) { F ($h.MinFreq / 1000) '0.0' } else { '—' }), (F $h.Ssd), $fz, $hg, ($topApp -join '')))
    }
    $L.Add('* мінімальна частота, коли процесор був завантажений на 50%+.')
    if ($hSens -and $hZone) { $L.Add('Темп°C: найвища температура процесора за годину з датчика LibreHardwareMonitor; у години без датчика це термозона ACPI, яка буває неточною.') }
    elseif ($hSens) { $L.Add('Темп°C: найвища температура процесора за годину з датчика LibreHardwareMonitor.') }
    elseif ($hZone) { $L.Add('Темп°C: термозона ACPI за даними Windows; на багатьох ноутбуках вона неточна або стоїть на місці.') }
    if ($zoneFlat -and -not $hSens) { $L.Add(('Темп°C: справжньої температури немає (термозона ACPI стоїть на {0} °C, датчики не встановлено).' -f (F $s.zoneMax))) }
    elseif ($zoneFlat) { $L.Add('Темп°C: у години без датчика температури немає, бо термозона ACPI тут несправжня.') }

    $L.Add('')
    $L.Add('ХТО НАВАНТАЖУВАВ ПРОЦЕСОР (% усього процесора в середньому за час роботи)')
    foreach ($x in @($pAll.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 10)) { $L.Add(('  {0,-28} {1,6}{2}' -f $x.Key, (F ($x.Value / $rows.Count) '0.0#'), (& $detText $pDet $x.Key $rows.Count))) }
    if (-not $pAll.Count) { $L.Add('  немає даних: Windows не віддала лічильники процесів') }
    $wrTop = @($wrAll.GetEnumerator() | Where-Object { $_.Value -ge 1 } | Sort-Object Value -Descending | Select-Object -First 8)
    if ($wrTop.Count) {
        $L.Add('')
        $L.Add('ХТО ПИСАВ НА ДИСК (за лічильниками Windows, тож це оцінка: сюди входять і pipes, і частина мережевого обміну)')
        $L.Add(('  {0,-28} {1,10} {2,10}' -f '', 'записано', 'прочитано'))
        foreach ($x in $wrTop) { $L.Add(('  {0,-28} {1,10} {2,10}' -f $x.Key, (& $fmtDec $x.Value), (& $fmtDec $rdAll[$x.Key]))) }
        if ($dsk.Lines.Count) { $L.Add('  Скільки справді записано на SSD, рахує сам диск: див. розділ «ДИСКИ».') }
    } elseif ($ioAll.Count) {
        $L.Add('')
        $L.Add('ХТО НАВАНТАЖУВАВ ДИСК (прочитано й записано за період, разом із мережевими файлами)')
        foreach ($x in @($ioAll.GetEnumerator() | Where-Object { $_.Value -ge 1 } | Sort-Object Value -Descending | Select-Object -First 8)) { $L.Add(('  {0,-28} {1,9}' -f $x.Key, (& $fmtMB $x.Value))) }
    }
    if ($gpuTop.Count) {
        $L.Add('')
        $L.Add('ХТО НАВАНТАЖУВАВ ВІДЕОЯДРО (% відеоядра в середньому за час роботи)')
        foreach ($x in @($gpuTop.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 6)) { $L.Add(('  {0,-28} {1,6}' -f $x.Key, (F ($x.Value / $rows.Count) '0.0#'))) }
    }
    if ($memPeak.Count) {
        $L.Add('')
        $L.Add('ХТО ЗАЙМАВ ПАМʼЯТЬ (найбільше за період)')
        foreach ($x in @($memPeak.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 8)) { $L.Add(('  {0,-28} {1,9}' -f $x.Key, (& $fmtMB $x.Value))) }
    }
    if ($s.idleN) {
        $L.Add('')
        $L.Add('КОЛИ НОУТБУКОМ НЕ КОРИСТУВАЛИСЯ (5+ хв без миші й клавіатури)')
        foreach ($x in @($pIdle.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 8)) { $L.Add(('  {0,-28} {1,6}{2}' -f $x.Key, (F ($x.Value / $s.idleN) '0.0#'), (& $detText $pDetIdle $x.Key $s.idleN))) }
    }
    if ($apps.Count) {
        $L.Add('')
        $L.Add('АКТИВНІ ПРОГРАМИ (час на передньому плані)')
        foreach ($x in @($apps.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 8)) { $L.Add(('  {0,-28} {1}' -f $x.Key, (Format-Dur ($x.Value * $iv)))) }
    }
    if ($freezes.Count) {
        $L.Add('')
        $L.Add('ПОВНІ ЗАВИСАННЯ СИСТЕМИ (стан за секунди до них)')
        foreach ($f in @($freezes | Select-Object -First 30)) { $L.Add(('  {0}  {1,7}  {2}' -f $f.Start.ToString('dd.MM HH:mm:ss', $Inv), (Format-Dur $f.Sec), (Get-Context $f.Start))) }
    }
    if ($crashes.Count) {
        $L.Add('')
        $L.Add('АВАРІЙНІ ВИМКНЕННЯ (за журналом Windows і даними монітора)')
        foreach ($c in $crashes) {
            $L.Add(('  {0}  {1}' -f ([datetime]$c.Boot).ToString('dd.MM HH:mm', $Inv), $c.Text))
            $ctx = try { Get-CrashContext $c } catch { 'Дані монітора прочитати не вдалося: ' + $_.Exception.Message }
            $L.Add('               ' + $ctx)
        }
    }
    if ($hangList.Count) {
        $L.Add('')
        $L.Add('ВІКНА, ЩО НЕ ВІДПОВІДАЛИ')
        foreach ($x in @($hangList | Select-Object -First 30)) { $L.Add(('  {0}  {1,7}  {2}  |  {3}' -f $x.Start.ToString('dd.MM HH:mm:ss', $Inv), (Format-Dur $x.Sec), $x.Name, (Get-Context $x.Start))) }
    }
    if ($sleepStalls -or $quiet.Count) {
        $L.Add('')
        $L.Add(('Сон, режим очікування, вимкнення: {0} {1}, разом {2}.' -f $quiet.Count, (Get-Plural $quiet.Count 'раз' 'рази' 'разів'), (Format-Dur $sleepSec)))
    }
    $evList = @($ev.Kp41) + @($ev.E6008) + @($ev.Bsod) + @($wheaG | ForEach-Object { $_.Recent }) + @($ev.GpuReset) + @($ev.Disk) + @($ev.LowMem) + @($wer) + @($appEv) | Where-Object { $_ } | Sort-Object TimeCreated
    if ($evList.Count) {
        $L.Add('')
        $L.Add('ПОДІЇ WINDOWS')
        foreach ($x in @($evList | Select-Object -Last 40)) {
            $msg = ([string]$x.Message -split "`r?`n" | Where-Object { $_.Trim() } | Select-Object -First 1)
            if ($x.Id -in 1000, 1002 -and $x.Properties.Count) { $msg = '{0}: {1}' -f $(if ($x.Id -eq 1002) { 'не відповідала' } else { 'аварійно закрилась' }), (([string]$x.Properties[0].Value -replace '\s+', ' ').Trim()) }
            if ($x.Id -eq 1001 -and $x.Properties.Count -gt 15 -and [string]$x.Properties[2].Value -eq 'LiveKernelEvent') {
                $dmp = [regex]::Match([string]$x.Properties[15].Value, '-(\d{8}-\d{4})\.dmp')
                $msg = 'LiveKernelEvent {0}: драйвер не відповідав, Windows його перезапустила{1}' -f $x.Properties[5].Value, $(if ($dmp.Success) { ' (дамп ' + [datetime]::ParseExact($dmp.Groups[1].Value, 'yyyyMMdd-HHmm', $Inv).ToString('dd.MM HH:mm', $Inv) + ')' } else { '' })
            }
            if ($x.ProviderName -match 'WHEA-Logger') { $wi = Get-WheaInfo $x; if ($wi) { $msg = '{0}: {1}' -f $(if ($wi.Fatal) { 'критична апаратна помилка' } else { 'виправлена апаратна помилка' }), $wi.What } }
            if ($x.Id -eq 41 -and $x.ProviderName -match 'Kernel-Power') { $msg = 'аварійне вимкнення, подробиці вище' }
            if ($x.Id -eq 6008) { $la = Get-6008Time $x; $msg = 'попередній сеанс обірвався' + $(if ($la) { ' ' + $la.ToString('dd.MM о HH:mm:ss', $Inv) } else { '' }) }
            if ($diskLab.ContainsKey([string]$x.RecordId)) { $msg = '{0}: {1}' -f (Get-DiskEventWhat $x.Id), $(if ($diskLab[[string]$x.RecordId]) { $diskLab[[string]$x.RecordId] } else { $msg }) }
            if ($msg.Length -gt 160) { $msg = $msg.Substring(0, 160) + '…' }
            $L.Add(('  {0}  {1} {2}  {3}' -f $x.TimeCreated.ToString('dd.MM HH:mm:ss', $Inv), ($x.ProviderName -replace '^Microsoft-Windows-', ''), $x.Id, $msg))
        }
    }
    $L.Add('')
    # counters Windows did not give: their data is not in this report (no zeros put in its place)
    $noData = @($Missing | Where-Object { -not ($ProcTab -and $_ -like 'Proc*') })
    if ($noData.Count) { $L.Add(('Недоступні лічильники Windows, їхніх даних у звіті немає: {0}.' -f (@($noData | ForEach-Object { $CAll[$_] }) -join ', '))) }
    if ($ProcTab) { $L.Add('Лічильники процесів Windows не працюють, тому дані про програми взято напряму із системної таблиці процесів.') }
    foreach ($ev in @($CounterLog | Where-Object { $_.Back -and $_.T -ge $From -and $_.T -lt $To })) { $L.Add(('Лічильники знову працюють з {0}: {1}.' -f $ev.T.ToString('dd.MM HH:mm', $Inv), (@($ev.Keys | ForEach-Object { $CAll[$_] }) -join ', '))) }
    $L.Add(('Монітор: інтервал {0} с, звіт {1}. Сирі дані в архіві: samples (показники), procs (процеси), episodes (зависання, сон), disk (стан дисків щогодини){2}.' -f $Interval, $(switch ($Reason) { 'manual' { 'на запит' } 'test' { 'тестовий' } default { 'щоденний' } }), ($(if ($sens.Count) { ', sensors (датчики LibreHardwareMonitor) і sensors-inventory (усі датчики, які він бачить)' } else { '' }) + $(if ($oneoff.Count) { ', oneoff (етапи разової перевірки)' } else { '' }) + $(if (Test-Path -LiteralPath $DataReadme) { '; що означає кожен файл і стовпець, пояснює README.md' } else { '' }))))

    $tagText = if ($tags.Count) { $tags -join ', ' } else { 'без помітних проблем' }
    $subject = 'Ноутбук {0}: {1} – {2}' -f $env:COMPUTERNAME, $To.ToString('dd.MM', $Inv), $tagText
    $body = $L -join "`r`n"

    # ---- archive: summary + the data files of the days in the period
    $name = 'report-{0}-{1}' -f $env:COMPUTERNAME, $To.ToString('yyyyMMdd-HHmm', $Inv)
    $stage = Join-Path ([IO.Path]::GetTempPath()) ('heatmon-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
    New-Item -ItemType Directory -Path $stage -Force | Out-Null
    try {
        [IO.File]::WriteAllText((Join-Path $stage 'summary.txt'), $body, $Utf8Bom)
        for ($d = $From.Date; $d -le $To.Date; $d = $d.AddDays(1)) {
            foreach ($k in 'samples', 'procs', 'episodes', 'sensors', 'temps', 'oneoff', 'disk', 'devices') {
                $p = Join-Path $DataDir ('{0}-{1}.csv' -f $k, $d.ToString('yyyy-MM-dd', $Inv))
                if (Test-Path -LiteralPath $p) { Copy-Item -LiteralPath $p -Destination $stage }
            }
        }
        $sensInvFile = Join-Path $DataDir 'sensors-inventory.txt'   # not $inv: names are case-insensitive and $Inv is the culture
        if (Test-Path -LiteralPath $sensInvFile) { Copy-Item -LiteralPath $sensInvFile -Destination $stage }
        foreach ($p in $SelfTestPath, $BatteryPath) { if (Test-Path -LiteralPath $p) { Copy-Item -LiteralPath $p -Destination $stage } }
        Copy-DataReadme $stage
        $cfgCopy = Read-MonitorConfig $ConfigPath
        [IO.File]::WriteAllText((Join-Path $stage 'monitor-info.txt'), (@(
            ('computer: {0} ({1})' -f $env:COMPUTERNAME, $ModelText), ('period: {0} .. {1}' -f (Format-Time $From), (Format-Time $To)),
            ('interval: {0} s, report hour: {1}, logical CPUs: {2}, SSD devices: {3}' -f $Interval, $cfgCopy.reportHour, $NLogical, (@($SsdDevs | ForEach-Object { $_.name }) -join ' ')),
            ('missing counters: {0}' -f ($Missing -join ', ')), ('efficiency mode: {0}' -f $EcoOk), ('monitor: {0}' -f $me), '', 'monitor.log (tail):'
        ) + @(if (Test-Path -LiteralPath $LogPath) { Get-Content -LiteralPath $LogPath -Tail 40 })) -join "`r`n", $Utf8Bom)
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $zip = Join-Path $Outbox ($name + '.zip')
        if (Test-Path -LiteralPath $zip) { Remove-Item -LiteralPath $zip -Force }
        [IO.Compression.ZipFile]::CreateFromDirectory($stage, $zip, [IO.Compression.CompressionLevel]::Optimal, $false)
        [IO.File]::WriteAllText(([IO.Path]::ChangeExtension($zip, '.txt')), ($subject + "`r`n" + $body), $Utf8Bom)
    } finally {
        Remove-Item -LiteralPath $stage -Recurse -Force -ErrorAction SilentlyContinue
    }
    @{ Zip = $zip; Subject = $subject; Body = $body }
}

function Send-Outbox {
    if ($NoSend) { return }
    $script:LastSendTry = $sw.Elapsed.TotalSeconds
    $items = @(Get-ChildItem -LiteralPath $Outbox -Filter *.zip -ErrorAction SilentlyContinue | Sort-Object Name)
    if (-not $items.Count) { return }
    $cfg = Read-MonitorConfig $ConfigPath
    $pass = $null
    try { $pass = Read-MailSecret $SecretPath } catch { $State.lastSendError = 'cannot read the stored password: ' + $_.Exception.Message }
    if (-not $pass) { $State.lastSendOk = $false; if (-not $State.lastSendError) { $State.lastSendError = 'no Gmail app password stored' }; return }
    foreach ($z in $items) {
        $txt = [IO.Path]::ChangeExtension($z.FullName, '.txt')
        $subject = $z.BaseName; $body = ''
        if (Test-Path -LiteralPath $txt) {
            $all = [IO.File]::ReadAllText($txt)
            $i = $all.IndexOf("`r`n")
            if ($i -gt 0) { $subject = $all.Substring(0, $i); $body = $all.Substring($i + 2) } else { $subject = $all }
        }
        try {
            Send-HeatMail -Config $cfg -Password $pass -Subject $subject -Body $body -Attachments @($z.FullName)
            Move-Item -LiteralPath $z.FullName -Destination $SentDir -Force
            if (Test-Path -LiteralPath $txt) { Move-Item -LiteralPath $txt -Destination $SentDir -Force }
            $State.lastSendOk = $true; $State.lastSendAt = Format-Time (Get-Date); $State.lastSendError = ''
            Write-Log ('sent ' + $z.Name)
        } catch {
            $State.lastSendOk = $false; $State.lastSendError = [string]$_
            Write-Log ('send failed: ' + $_)
            break
        }
    }
}

function Remove-OldFiles {
    $cut = (Get-Date).AddDays(-30)
    $cutDisk = (Get-Date).AddDays(-400)   # the hourly SSD log is tiny and its trend is worth a year
    Get-ChildItem -LiteralPath $DataDir -Filter *.csv -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -notin 'selftest.csv', 'battery.csv' -and $_.LastWriteTime -lt $(if ($_.Name -like 'disk-*') { $cutDisk } else { $cut }) } | Remove-Item -Force -ErrorAction SilentlyContinue
    Get-ChildItem -LiteralPath $SentDir -ErrorAction SilentlyContinue | Where-Object { $_.LastWriteTime -lt $cut.AddDays(-30) } | Remove-Item -Force -ErrorAction SilentlyContinue
    $old = @(Get-ChildItem -LiteralPath $Outbox -Filter *.zip -ErrorAction SilentlyContinue | Sort-Object Name -Descending | Select-Object -Skip 14)
    foreach ($z in $old) { Remove-Item -LiteralPath $z.FullName, ([IO.Path]::ChangeExtension($z.FullName, '.txt')) -Force -ErrorAction SilentlyContinue }
}

function Invoke-Report([string]$Reason) {
    $from = ConvertTo-Time $State.lastReport
    $to = Get-Date
    try {
        [HeatDiag.Watch]::TakeEpisodes() | ForEach-Object { Write-WatchEpisode $_ }
        # fresh values for the report
        try { Save-DeviceProblems } catch { Write-Log ('devices: ' + $_.Exception.Message) }
        try { Save-BatteryHealth } catch { Write-Log ('battery: ' + $_.Exception.Message) }
        $to = Get-Date
        $r = New-Report $from $to $Reason
        if ($r) {
            $State.lastReportFile = $r.Zip; $State.lastReportSubject = $r.Subject
            Write-Log ('report built: ' + [IO.Path]::GetFileName($r.Zip))
        } else { Write-Log 'report skipped: no samples in the period' }
        $State.lastReport = Format-Time $to
    } catch {
        Write-Log ('report failed: ' + $_.Exception.Message + ' @ ' + $_.InvocationInfo.ScriptLineNumber)
        $State.lastReport = Format-Time $to
    }
    Remove-OldFiles
    Send-Outbox
    [GC]::Collect()
    Save-State
}

function Write-WatchEpisode([string]$Line) {
    $p = $Line -split '\|', 4
    $t = ConvertTo-Time $p[0]
    if (-not $t) { return }
    $sec = [double]::Parse($p[1], $Inv)
    Add-Episode $t $sec $p[2] $p[3]
    # a full freeze of 5 s or more (a minute and longer is sleep): an urgent letter, once sleep is ruled out
    if ($p[2] -eq 'stall' -and $sec -ge 5 -and $sec -lt 60) { $PendingFreeze.Add(@{ Start = $t; Sec = $sec; Due = (Get-Date).AddSeconds(60) }) }
}

# ------------------------------------------------------------------ urgent letters
# Sent at once, not with the daily report: an unexpected shutdown found after the start, the CPU at its limit for over
# a minute, the fan standing still with the CPU over 80 °C for over a minute, a full freeze of the system; and for the
# disk: a program writing 2+ GB/h or a disk taking 50+ GB/h for 30 min, new SSD media errors, SSD wear past 80/90/100%,
# an SSD critical warning, under 5 GB free on the system drive. At most one letter of a kind in 6 hours and 4 a day;
# none about heat, freezes or writes while the one-off check or the cooling test runs.
# What the elevated sensor logger last said about itself (sensors-state.json); $null when it is not set up.
function Get-SensorsState {
    $p = Join-Path $BaseDir 'sensors-state.json'
    try { if (Test-Path -LiteralPath $p) { return [IO.File]::ReadAllText($p) | ConvertFrom-Json } } catch { }
    $null
}
# $MaxC: where this CPU slows itself down; $HotC: overheating; $WarmC: long at it is worth a note (Get-CpuLimits).
function Update-CpuLimits {
    $ss = Get-SensorsState
    $x = Get-CpuLimits $CpuName $(if ($ss) { $ss.tjMax } else { $null })
    $script:MaxC = $x.Max; $script:HotC = $x.Hot; $script:WarmC = $x.Warm
}
Update-CpuLimits
$PendingFreeze = New-Object Collections.Generic.List[object]
$SensTail = @{ Path = ''; Pos = 0L; Idx = $null; Rows = New-Object Collections.Generic.List[object] }
$OneOffActivePath = Join-Path $DataDir 'oneoff-active.csv'
$SelfTestPath = Join-Path $DataDir 'selftest.csv'
$ModeNames = @{ efficiency = 'максимальна економія'; 'better-battery' = 'краща автономність'; balanced = 'збалансований'; performance = 'максимальна продуктивність' }

# The one-off check (heat-diag.ps1) is running: it writes Start,End,Run rows into oneoff-active.csv, End being the
# planned end first and the real end when it finishes.
function Test-OneOffActive {
    if (-not (Test-Path -LiteralPath $OneOffActivePath)) { return $false }
    $last = @{}
    try { foreach ($r in @(Import-Csv -LiteralPath $OneOffActivePath)) { $last[[string]$r.Run] = $r } } catch { return $false }
    $now = Format-Time (Get-Date)
    foreach ($r in $last.Values) { if ([string]::CompareOrdinal([string]$r.Start, $now) -le 0 -and [string]::CompareOrdinal($now, [string]$r.End) -le 0) { return $true } }
    $false
}
function Test-AlertQuiet { (Test-OneOffActive) -or [bool]$SelfTest }

# New rows of today's sensor file (written by the elevated logger every 10 s), read from where the last call stopped;
# the last 6 minutes are kept.
function Update-SensorTail {
    $now = Get-Date
    $tl = $SensTail
    $p = Join-Path $DataDir ('sensors-{0}.csv' -f $now.ToString('yyyy-MM-dd', $Inv))
    if ($p -ne $tl.Path) { $tl.Path = $p; $tl.Pos = 0L; $tl.Idx = $null }
    if ([IO.File]::Exists($p)) {
        $fs = $null
        try {
            $fs = New-Object IO.FileStream($p, [IO.FileMode]::Open, [IO.FileAccess]::Read, ([IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete))
            if ($fs.Length -lt $tl.Pos) { $tl.Pos = 0L; $tl.Idx = $null }
            $partial = $false
            if (-not $tl.Idx) {
                $buf = New-Object byte[] ([int][math]::Min(4096, $fs.Length))
                $n = $fs.Read($buf, 0, $buf.Length)
                $nl = [Array]::IndexOf($buf, [byte]10, 0, $n)
                if ($nl -lt 0) { return }
                $cols = ([Text.Encoding]::UTF8.GetString($buf, 0, $nl).Trim().TrimStart([char]0xFEFF)) -split ','
                $tl.Idx = @{}; for ($i = 0; $i -lt $cols.Count; $i++) { $tl.Idx[$cols[$i]] = $i }
                $tl.Pos = [math]::Max([long]($nl + 1), $fs.Length - 32768)
                $partial = $tl.Pos -gt $nl + 1
            }
            if ($fs.Length -gt $tl.Pos) {
                $fs.Position = $tl.Pos
                $buf = New-Object byte[] ([int][math]::Min(1MB, $fs.Length - $tl.Pos))
                $n = $fs.Read($buf, 0, $buf.Length)
                $end = [Array]::LastIndexOf($buf, [byte]10, $n - 1)
                if ($end -ge 0) {
                    $tl.Pos += $end + 1
                    $ix = $tl.Idx
                    foreach ($ln in ([Text.Encoding]::UTF8.GetString($buf, 0, $end + 1) -split "`r?`n")) {
                        if ($partial) { $partial = $false; continue }
                        if (-not $ln) { continue }
                        $v = $ln -split ','
                        $rt = ConvertTo-Time $v[[int]$ix['Time']]
                        if (-not $rt) { continue }
                        $get = { param($c) if ($ix.ContainsKey($c) -and $ix[$c] -lt $v.Count) { Get-Num $v[$ix[$c]] } else { $null } }
                        $tl.Rows.Add([pscustomobject]@{ T = $rt; C = (& $get 'CpuC'); F = (& $get 'FanRpm'); W = (& $get 'PkgW') })
                    }
                }
            }
        } catch {
        } finally { if ($fs) { $fs.Dispose() } }
    }
    $cut = $now.AddMinutes(-6)
    while ($tl.Rows.Count -and $tl.Rows[0].T -lt $cut) { $tl.Rows.RemoveAt(0) }
}

# The run of sensor rows passing $Test that ends at the newest row (a gap of more than 30 s breaks it).
function Get-TailRun([scriptblock]$Test) {
    $rows = $SensTail.Rows
    $i = $rows.Count - 1
    if ($i -lt 0 -or ((Get-Date) - $rows[$i].T).TotalSeconds -gt 40 -or -not (& $Test $rows[$i])) { return $null }
    $a = $i
    while ($a -gt 0 -and ($rows[$a].T - $rows[$a - 1].T).TotalSeconds -le 30 -and (& $Test $rows[$a - 1])) { $a-- }
    $sel = $rows.GetRange($a, $i - $a + 1).ToArray()
    @{ From = $rows[$a].T; To = $rows[$i].T; Sec = ($rows[$i].T - $rows[$a].T).TotalSeconds; Rows = $sel
       CMax = ($sel | Measure-Object C -Maximum).Maximum; FAvg = (@($sel | Where-Object { $null -ne $_.F }) | Measure-Object F -Average).Average
       WAvg = (@($sel | Where-Object { $null -ne $_.W }) | Measure-Object W -Average).Average }
}

function Test-AlertAllowed([string]$Kind) {
    if ($Cfg.alerts -eq $false) { return $false }
    $now = Get-Date
    $day = $now.ToString('yyyy-MM-dd', $Inv)
    if ($State.alertDay -ne $day) { $State.alertDay = $day; $State.alertDayN = 0 }
    if ([int]$State.alertDayN -ge 4) { return $false }
    $last = ConvertTo-Time ([string]$State.alertLast[$Kind])
    -not ($last -and ($now - $last).TotalHours -lt 6)
}

# An urgent letter goes through the outbox like a report: sent at once, or as soon as the laptop is online again.
# Attached: the monitor's data of the day of the event and of today.
function Send-Alert([string]$Kind, [string]$What, [string[]]$Lines, [datetime]$At) {
    if (-not (Test-AlertAllowed $Kind)) { Write-Log ('urgent letter held back (switched off or over the limit): ' + $Kind); return $false }
    $now = Get-Date
    $State.alertLast[$Kind] = Format-Time $now
    $State.alertDayN = [int]$State.alertDayN + 1
    $subject = 'Ноутбук {0}: ТЕРМІНОВО — {1}' -f $env:COMPUTERNAME, $What
    $body = (@(('Ноутбук {0}{1}, {2}.' -f $env:COMPUTERNAME, $(if ($ModelText) { " ($ModelText)" } else { '' }), $now.ToString('dd.MM.yyyy HH:mm', $Inv)), '') + $Lines + @('',
        'Такі листи монітор надсилає одразу, не чекаючи щоденного звіту: не частіше разу на 6 год для кожного виду й не більше 4 на день. Вимкнути їх можна в програмі, у розділі фонового моніторингу («Термінові листи»). У вкладенні дані монітора за цей день.')) -join "`r`n"
    $name = 'alert-{0}-{1}-{2}' -f $env:COMPUTERNAME, $now.ToString('yyyyMMdd-HHmmss', $Inv), $Kind
    $stage = Join-Path ([IO.Path]::GetTempPath()) ('heatalert-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
    New-Item -ItemType Directory -Path $stage -Force | Out-Null
    try {
        [IO.File]::WriteAllText((Join-Path $stage 'alert.txt'), $body, $Utf8Bom)
        foreach ($d in @($At.Date, $now.Date | Sort-Object -Unique)) {
            foreach ($k in 'samples', 'sensors', 'temps', 'episodes', 'oneoff', 'procs', 'disk', 'devices') {
                $p = Join-Path $DataDir ('{0}-{1}.csv' -f $k, $d.ToString('yyyy-MM-dd', $Inv))
                if (Test-Path -LiteralPath $p) { try { Copy-Item -LiteralPath $p -Destination $stage -ErrorAction Stop } catch { } }
            }
        }
        Copy-DataReadme $stage
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $zip = Join-Path $Outbox ($name + '.zip')
        [IO.Compression.ZipFile]::CreateFromDirectory($stage, $zip, [IO.Compression.CompressionLevel]::Optimal, $false)
        [IO.File]::WriteAllText(([IO.Path]::ChangeExtension($zip, '.txt')), ($subject + "`r`n" + $body), $Utf8Bom)
    } finally {
        Remove-Item -LiteralPath $stage -Recurse -Force -ErrorAction SilentlyContinue
    }
    Write-Log ('urgent letter: ' + $Kind + ' - ' + $What)
    Send-Outbox
    Save-State
    $true
}

# Kernel-Power 41 written since the last look (at boot, before the monitor starts): mail what it was.
function Test-CrashAlert {
    $since = ConvertTo-Time ([string]$State.lastCrashCheck)
    if (-not $since) { $since = if ($PrevLastSample) { $PrevLastSample } else { (Get-Date).AddHours(-1) } }
    $now = Get-Date
    $kp = @(Get-Ev @{ LogName = 'System'; ProviderName = 'Microsoft-Windows-Kernel-Power'; Id = 41; StartTime = $since.AddSeconds(1) } 20)
    $State.lastCrashCheck = Format-Time $now
    if (-not $kp.Count) { return }
    $e6 = @(Get-Ev @{ LogName = 'System'; ProviderName = 'EventLog'; Id = 6008; StartTime = $since.AddMinutes(-5) } 20)
    $list = Get-Crashes $kp $e6; $list = @($list)
    if (-not $list.Count) { return }
    $c = $list[-1]
    $script:zoneFlat = [bool]$State.zoneFlat
    $ctx = try { Get-CrashContext $c } catch { '' }
    $lines = @('Ноутбук вимкнувся аварійно (без завершення роботи Windows).', $c.Text, '', $ctx)
    if ($list.Count -gt 1) { $lines += ''; $lines += ('Таких вимкнень з {0}: {1}.' -f $since.ToString('dd.MM HH:mm', $Inv), $list.Count) }
    $at = if ($c.LastAlive) { [datetime]$c.LastAlive } else { [datetime]$c.Boot }
    [void](Send-Alert 'crash' ('аварійне вимкнення {0}' -f $at.ToString('dd.MM о HH:mm', $Inv)) $lines $at)
}

function Test-HeatAlerts {
    if ($SensTail.Rows.Count -lt 3 -or (Test-AlertQuiet)) { return }
    $run = Get-TailRun { param($r) $null -ne $r.C -and $r.C -ge $HotC }
    if ($run -and $run.Sec -ge 60 -and (Test-AlertAllowed 'hot')) {
        $lines = @(
            ('Процесор тримається на {0} °C і вище вже {1} (до {2} °C){3}{4}.' -f $HotC, (Format-Dur $run.Sec), (F $run.CMax),
                $(if ($null -ne $run.FAvg) { ', вентилятор {0} об/хв' -f (F $run.FAvg) } else { '' }), $(if ($null -ne $run.WAvg) { ', {0} Вт' -f (F $run.WAvg '0.#') } else { '' })),
            '', 'Що це означає: на такій температурі процесор сам скидає частоту (ноутбук гальмує), а якщо й це не допомагає, ноутбук аварійно вимикається. Найчастіше причина — пил у радіаторі чи висохла термопаста, або закриті вентиляційні отвори (ноутбук на ковдрі чи на колінах).',
            '', (Get-CrashContext ([pscustomobject]@{ Boot = (Get-Date).AddSeconds(1); LastAlive = (Get-Date) })))
        [void](Send-Alert 'hot' ('процесор {0} °C понад хвилину' -f (F $run.CMax)) $lines (Get-Date))
    }
    $run = Get-TailRun { param($r) $null -ne $r.F -and $r.F -eq 0 -and $null -ne $r.C -and $r.C -gt 80 }
    if ($run -and $run.Sec -ge 60 -and (Test-AlertAllowed 'fan')) {
        $lines = @(
            ('Вентилятор не крутиться вже {0}, а процесор гарячий: {1} °C.' -f (Format-Dur $run.Sec), (F $run.CMax)),
            '', 'Що це означає: вентилятор мав би вже дути. Так буває, коли він забитий пилом, зламався чи відʼєднаний, або коли не працює датчик його обертів. Варто перевірити, чи чути вентилятор і чи йде тепле повітря з отвору збоку чи ззаду. Якщо ні — ноутбук краще не навантажувати до чистки чи ремонту.',
            '', (Get-CrashContext ([pscustomobject]@{ Boot = (Get-Date).AddSeconds(1); LastAlive = (Get-Date) })))
        [void](Send-Alert 'fan' ('вентилятор стоїть при {0} °C' -f (F $run.CMax)) $lines (Get-Date))
    }
}

# Freezes seen by the watch thread a minute ago: a letter unless Windows was going to sleep or waking up then.
function Test-FreezeAlerts {
    $now = Get-Date
    $due = @($PendingFreeze | Where-Object { $_.Due -le $now })
    if (-not $due.Count) { return }
    foreach ($x in $due) { [void]$PendingFreeze.Remove($x) }
    if (Test-AlertQuiet) { return }
    $real = New-Object Collections.Generic.List[object]
    foreach ($x in $due) {
        $sl = @(Get-Ev @{ LogName = 'System'; Id = 42, 107, 506, 507, 1; StartTime = $x.Start.AddSeconds(-120); EndTime = $x.Start.AddSeconds($x.Sec + 120) } 20 |
            Where-Object { $_.ProviderName -match 'Kernel-Power|Power-Troubleshooter' })
        if (-not $sl.Count) { $real.Add($x) }
    }
    if (-not $real.Count -or -not (Test-AlertAllowed 'freeze')) { return }
    $x = @($real | Sort-Object Sec -Descending)[0]
    $script:zoneFlat = [bool]$State.zoneFlat
    $lines = @(
        ('О {0} ноутбук повністю завис на {1}: не працювало ніщо, навіть сам монітор.{2}' -f $x.Start.ToString('HH:mm:ss', $Inv), (Format-Dur $x.Sec), $(if ($real.Count -gt 1) { ' Таких зависань за останні хвилини: {0}.' -f $real.Count } else { '' })),
        '', 'Що це означає: так буває через драйвер (відео, Wi-Fi, диск), прошивку або перегрів. Якщо це повторюється, у щоденному звіті буде видно, що відбувалося перед кожним зависанням.',
        '', (Get-CrashContext ([pscustomobject]@{ Boot = $x.Start; LastAlive = $x.Start })))
    [void](Send-Alert 'freeze' ('ноутбук завис на {0}' -f (Format-Dur $x.Sec)) $lines $x.Start)
}

# ---- disk writes, as DiskWatch: in 15-minute windows, per program (Windows' counters) and per disk. A program
# writing 2+ GB an hour, or a disk taking 50+ GB an hour, for two windows in a row (30 min) gets a letter.
# A gap in the samples (sleep) starts the count over.
$WrWin = $null
$WrStreak = @{}
$WrWinSec = 900
function Add-WriteSample($M, [datetime]$Now) {
    $w = $script:WrWin
    if (-not $w -or ($Now - $w.Last).TotalSeconds -gt 3 * $Interval + 30 -or $Now -lt $w.Last) {
        if ($w) { $script:WrStreak = @{} }
        $script:WrWin = @{ Start = $Now; Last = $Now; Sec = 0.0; Procs = @{}; Disks = @{} }
        return
    }
    $dt = ($Now - $w.Last).TotalSeconds
    $w.Last = $Now
    $w.Sec += $dt
    foreach ($kv in $M.Procs.GetEnumerator()) { if ($kv.Value.Wr -gt 0) { $w.Procs[$kv.Key] = [double]$w.Procs[$kv.Key] + $kv.Value.Wr * $dt } }
    if ($M.DiskWr) { foreach ($kv in $M.DiskWr.GetEnumerator()) { $w.Disks[$kv.Key] = [double]$w.Disks[$kv.Key] + $kv.Value * $dt } }
    if (($Now - $w.Start).TotalSeconds -lt $WrWinSec) { return }
    $script:WrWin = @{ Start = $Now; Last = $Now; Sec = 0.0; Procs = @{}; Disks = @{} }
    Close-WriteWindow $w
}

# A full window: rates in GB an hour (decimal, as SSDs count), streaks, letters.
function Close-WriteWindow($W) {
    if ($W.Sec -lt 0.8 * $WrWinSec) { $script:WrStreak = @{}; return }
    $hours = $W.Sec / 3600
    $procs = @($W.Procs.GetEnumerator() | ForEach-Object { [pscustomobject]@{ Name = $_.Key; GBh = $_.Value * 1MB / 1e9 / $hours } } | Sort-Object GBh -Descending)
    $new = @{}
    $hitP = New-Object Collections.Generic.List[object]; $hitD = New-Object Collections.Generic.List[object]
    foreach ($p in $procs) {
        if ($p.GBh -lt 2) { break }
        $k = 'p:' + $p.Name
        $new[$k] = [int]$WrStreak[$k] + 1
        if ($new[$k] -ge 2) { $hitP.Add([pscustomobject]@{ Name = $p.Name; GBh = $p.GBh; Min = $new[$k] * $WrWinSec / 60 }) }
    }
    foreach ($kv in $W.Disks.GetEnumerator()) {
        $gbh = $kv.Value * 1MB / 1e9 / $hours
        if ($gbh -lt 50) { continue }
        $k = 'd:' + $kv.Key
        $new[$k] = [int]$WrStreak[$k] + 1
        if ($new[$k] -ge 2) { $hitD.Add([pscustomobject]@{ Disk = [int]$kv.Key; GBh = $gbh; Min = $new[$k] * $WrWinSec / 60 }) }
    }
    $script:WrStreak = $new
    if (($hitP.Count -or $hitD.Count) -and -not (Test-AlertQuiet)) { Send-WriteAlerts $hitP $hitD $procs }
}

function Get-IdleText {
    $s = try { [HeatDiag.Native]::IdleSeconds() } catch { -1 }
    if ($s -lt 0) { return '' }
    if ($s -ge 300) { 'Ноутбуком зараз не користуються вже {0}.' -f (Format-Dur $s) } else { 'Ноутбуком зараз користуються.' }
}
function Get-SsdStateText {
    $t = @($SsdHealth.Values | Where-Object { $null -ne $_.H.WrittenGB } | ForEach-Object { $h = $_.H; '{0} {1}: за весь час записано {2} ТБ{3}.' -f $(if ($h.Media -eq 'HDD') { 'Жорсткий диск' } else { 'SSD' }), $h.Model, (F ($h.WrittenGB / 1000) '0.0#'), $(if ($null -ne $h.WearPct) { ', знос {0}%' -f (F $h.WearPct) } else { '' }) })
    $t
}

function Send-WriteAlerts($HitP, $HitD, $Procs) {
    $why = 'Цифри по програмах приблизні: Windows рахує все, що програма «пише», разом із pipes і частиною мережевого обміну. Скільки справді записано на SSD, рахує сам диск: це в щоденному звіті, розділ «ДИСКИ».'
    if ($HitD.Count -and (Test-AlertAllowed 'diskwrites')) {
        $inv = Get-DiskInventory
        $d = @($HitD | Sort-Object GBh -Descending)[0]
        $lab = Get-DiskLabel (@($inv | Where-Object { $_.Number -eq $d.Disk }) | Select-Object -First 1)
        if (-not $lab) { $lab = 'диск ' + $d.Disk }
        $top = @($Procs | Select-Object -First 3 | Where-Object { $_.GBh -ge 1 } | ForEach-Object { '{0} (~{1} ГБ/год)' -f $_.Name, (F $_.GBh '0.#') })
        $lines = @(('На {0} іде близько {1} ГБ запису на годину вже {2} хв (за лічильником Windows).' -f $lab, (F $d.GBh), (F $d.Min)),
            $(if ($top.Count) { 'Найбільше пише: ' + ($top -join ', ') + '.' } else { 'Жодна програма окремо не пише стільки: так пише сама Windows (файл підкачки, кеш) або драйвер.' }),
            (Get-IdleText), '',
            'Що це означає: такий потік за кілька годин записує сотні гігабайтів і помітно зношує SSD, а ноутбук гальмує. Так буває при встановленні великих оновлень чи ігор (тоді це скоро мине), але не повинно тривати годинами, коли ноутбуком не користуються.',
            $why, '') + @(Get-SsdStateText)
        [void](Send-Alert 'diskwrites' ('на диск іде {0} ГБ/год' -f (F $d.GBh)) $lines (Get-Date))
    }
    if ($HitP.Count -and (Test-AlertAllowed 'writes')) {
        $p = $HitP[0]
        $more = @($HitP | Select-Object -Skip 1 | ForEach-Object { '{0} (~{1} ГБ/год)' -f $_.Name, (F $_.GBh '0.#') })
        $lines = @(('Програма {0} записує на диск близько {1} ГБ на годину вже {2} хв (за лічильником Windows).{3}' -f $p.Name, (F $p.GBh '0.#'), (F $p.Min), $(if ($more.Count) { ' Так само: ' + ($more -join ', ') + '.' } else { '' })),
            (Get-IdleText), '',
            'Що це означає: так пишуть оновлення Windows, встановлення програм, завантаження великих файлів, синхронізація хмари — це нормально, якщо скоро минає. Якщо так триває годинами, а ноутбуком ніхто не користується, це вада програми чи драйвера (як у драйверів Nvidia 621.x, що безперервно писали свій журнал): вона зношує SSD і гальмує ноутбук.',
            $why, '') + @(Get-SsdStateText)
        [void](Send-Alert 'writes' ('{0} пише на диск {1} ГБ/год' -f $p.Name, (F $p.GBh '0.#')) $lines (Get-Date))
    }
}

# ---- SSD health once an hour into disk-<date>.csv (smartctl, as DiskWatch): lifetime writes and reads, wear, spare,
# media errors, critical warning, unsafe shutdowns, power-on hours, temperature. A letter when media errors grow,
# wear passes 80, 90 or 100%, or the drive raises a critical warning: once per change (held back = tried next hour).
$DiskCols = 'Time', 'Model', 'Serial', 'WrittenGB', 'ReadGB', 'WearPct', 'SparePct', 'MediaErrors', 'CriticalWarning', 'UnsafeShutdowns', 'PowerOnHours', 'TempC', 'Bus', 'Dev', 'Media'
function Save-DiskHealth {
    if (-not @($SsdAll).Count) { return }
    $now = Get-Date
    $rows = New-Object Collections.Generic.List[object]
    $list = New-Object Collections.Generic.List[object]
    foreach ($d in $SsdAll) {
        $x = $SsdHealth[[string]$d.name]
        if (-not $x -or ($now - $x.At).TotalMinutes -gt 5) { [void](Read-SmartDevice $d); $x = $SsdHealth[[string]$d.name] }   # minute readings paused or off
        if (-not $x -or ($now - $x.At).TotalMinutes -gt 5) { continue }
        $h = $x.H
        $list.Add($h)
        $rows.Add(@((Format-Time $now), $h.Model, $h.Serial, $h.WrittenGB, $h.ReadGB, $h.WearPct, $h.SparePct, $h.MediaErrors, $h.CriticalWarning, $h.UnsafeShutdowns, $h.PowerOnHours, $h.TempC, $h.Bus, $h.Dev, $h.Media))
    }
    Add-DataLines 'disk' $DiskCols $now $rows
    $State.lastDiskLog = Format-Time $now
    foreach ($h in $list) { Test-SsdAlerts $h }
}

function Test-SsdAlerts($H) {
    $key = [string]$H.Serial
    $prev = $State.ssd[$key]
    if (-not $prev) {
        # first sight: remember the values; a warning the drive raises right now is news even so
        $prev = @{ Media = $H.MediaErrors; Wear = $H.WearPct; Warn = 0 }
        $State.ssd[$key] = $prev
    }
    # $true: done with this change (letter sent, or letters are off); $false: held back, try again next hour
    $tell = { param($Kind, $What, $Lines) if ($Cfg.alerts -eq $false) { return $true }; if (-not (Test-AlertAllowed $Kind)) { return $false }; [bool](Send-Alert $Kind $What $Lines (Get-Date)) }
    $isHdd = [string]$H.Media -eq 'HDD'
    $name = '{0} {1}' -f $(if ($isHdd) { 'Жорсткий диск' } else { 'SSD' }), $H.Model
    # only what this drive reports: hard disks have no wear, SATA drives no spare blocks
    $now = @()
    if ($null -ne $H.WrittenGB) { $now += 'записано за весь час {0} ТБ' -f (F ($H.WrittenGB / 1000) '0.0#') }
    if ($null -ne $H.WearPct) { $now += 'знос {0}%' -f (F $H.WearPct) }
    if ($null -ne $H.SparePct) { $now += 'резервних блоків {0}%' -f (F $H.SparePct) }
    if ($null -ne $H.MediaErrors) { $now += '{0} {1}' -f $(if ($isHdd) { 'пошкоджених секторів' } else { 'помилок носія' }), (F $H.MediaErrors) }
    if ($null -ne $H.TempC) { $now += '{0} °C' -f (F $H.TempC) }
    $stateLines = @('', ('Стан диска зараз: {0}.' -f ($now -join ', ')))
    $copy = 'Варто якнайшвидше скопіювати важливі файли (документи, фото) на інший диск чи в хмару і показати ноутбук майстру: такий {0} міняють{1}.' -f $(if ($isHdd) { 'диск' } else { 'SSD' }), $(if ($isHdd) { ', найкраще одразу на SSD' } else { '' })
    $errNew = if ($isHdd) { 'нові пошкоджені сектори' } else { 'нові помилки носія' }
    if ($null -ne $H.MediaErrors -and $null -ne $prev.Media -and $H.MediaErrors -gt [double]$prev.Media) {
        $lines = @(('{0} повідомив про {3}: було {1}, тепер {2}. Це дані, які диск не зміг прочитати чи записати.' -f $name, (F $prev.Media), (F $H.MediaErrors), $errNew), '', ('Що це означає: диск починає псуватися. ' + $copy)) + $stateLines
        if (& $tell 'ssd-errors' ('{0}: {1}' -f $name, $errNew) $lines) { $prev.Media = $H.MediaErrors }
    } elseif ($null -ne $H.MediaErrors) { $prev.Media = $H.MediaErrors }
    $crossed = @(80, 90, 100 | Where-Object { $null -ne $H.WearPct -and $null -ne $prev.Wear -and [double]$prev.Wear -lt $_ -and $H.WearPct -ge $_ })
    if ($crossed.Count) {
        $lines = @(('{0} витратив {1}% свого ресурсу запису (перейшов межу {2}%).' -f $name, (F $H.WearPct), $crossed[-1]), '',
            'Що це означає: виробник обіцяє роботу диска до 100%; після цього він може перейти в режим лише читання чи відмовити. Час планувати заміну SSD і тримати копію важливих файлів.') + $stateLines
        if (& $tell 'ssd-wear' ('{0}: знос {1}%' -f $name, (F $H.WearPct)) $lines) { $prev.Wear = $H.WearPct }
    } elseif ($null -ne $H.WearPct) { $prev.Wear = $H.WearPct }
    $cw = [int]$H.CriticalWarning
    if ($cw -ne 0 -and $cw -ne [int]$prev.Warn) {
        $hot = ($cw -band (-bnot 2)) -eq 0
        $lines = @(('{0} сам повідомив про проблему: {1}.' -f $name, (Get-SsdWarnText $cw)), '',
            $(if ($hot) { 'Що це означає: диск перегрівся й сам себе гальмує (це схоже на зависання). Найчастіше так буває, коли перегрівається весь ноутбук: пил, висохла термопаста, закриті отвори.' } else { 'Що це означає: так диск попереджає про близьку відмову. ' + $copy })) + $stateLines
        if (& $tell 'ssd-warning' ('{0}: {1}' -f $name, (Get-SsdWarnText $cw)) $lines) { $prev.Warn = $cw }
    } elseif ($cw -eq 0) { $prev.Warn = 0 }
    $State.ssd[$key] = $prev
}

# Hardware errors Windows wrote since the last look (WHEA-Logger; after a freeze it writes them at the next start).
# A letter for everything but the PCIe errors the bus corrected itself, and about the same trouble once in 7 days: some
# firmware reports one old error again at every start. A letter held back by the limits is tried again at the next look.
$WheaMax = 500
function Test-WheaAlert {
    $now = Get-Date
    $since = ConvertTo-Time ([string]$State.lastWheaCheck)
    if (-not $since) { $since = if ($PrevLastSample) { $PrevLastSample } else { $now.AddHours(-1) } }
    $groups = Get-WheaGroups (Get-Ev @{ LogName = 'System'; ProviderName = 'Microsoft-Windows-WHEA-Logger'; StartTime = $since } $WheaMax)
    $news = @($groups | Where-Object { $_ -and ($_.Fatal -or $_.Kind -ne 'pcie') } | Where-Object {
            $told = ConvertTo-Time ([string]$State.whea[$_.Key])
            -not ($told -and ($now - $told).TotalDays -lt 7)
        })
    if ($news.Count -and $Cfg.alerts -ne $false) {
        if (-not (Test-AlertAllowed 'whea')) { return }
        $lines = @('Windows записала апаратну помилку. Про неї повідомило саме залізо, а не програма.', '') + @($news | ForEach-Object { '– ' + (Format-WheaGroup $_) + '.' }) + @('') +
            @($news | ForEach-Object { Get-WheaAdvice $_.Kind $_.Fatal } | Select-Object -Unique | ForEach-Object { 'Що це означає: ' + $_ }) +
            @('', 'Про ту саму помилку такий лист приходить не частіше разу на 7 днів, а всі нові є в щоденному звіті.')
        $names = @{ cpu = 'процесор'; memory = 'памʼять'; pcie = 'пристрій на шині PCIe'; other = 'без подробиць' }
        $what = 'апаратна помилка ({0})' -f ((@($news | ForEach-Object { $names[$_.Kind] } | Select-Object -Unique)) -join ', ')
        if (-not (Send-Alert 'whea' $what $lines ([datetime]$news[0].Last))) { return }
        foreach ($g in $news) { $State.whea[$g.Key] = Format-Time $now }
    }
    $State.lastWheaCheck = Format-Time $now
}

# Devices with an error in Device Manager, once an hour: a row for each while the error is there.
$DevNow = $null
function Save-DeviceProblems {
    $list = Get-DeviceProblems
    $script:DevNow = $list
    if ($null -eq $list -or -not $list.Count) { return }
    $now = Get-Date
    $rows = New-Object Collections.Generic.List[object]
    foreach ($d in $list) { $rows.Add(@((Format-Time $now), $d.Name, $d.Class, $d.Code, $d.Problem, $d.HardwareId)) }
    Add-DataLines 'devices' $DeviceCols $now $rows
}

# Battery capacity once a day into battery.csv.
function Save-BatteryHealth {
    $now = Get-Date
    $last = ConvertTo-Time ([string]$State.lastBattery)
    if ($last -and $last.Date -eq $now.Date) { return }
    $State.lastBattery = Format-Time $now
    $bats = @(Get-BatteryHealth)
    if (-not $bats.Count) { return }
    $txt = ''
    if (-not (Test-Path -LiteralPath $BatteryPath)) { $txt = ($BatteryCols -join ',') + "`r`n" }
    foreach ($b in $bats) { $txt += (@((Format-Time $now), $b.Name, $b.DesignWh, $b.FullWh, $b.HealthPct, $b.Cycles) | ForEach-Object { ConvertTo-CsvField $_ }) -join ','; $txt += "`r`n" }
    [IO.File]::AppendAllText($BatteryPath, $txt, $Utf8Bom)
}

# The system drive almost full (under 5 GB): Windows slows down and can freeze. Once, then again a day later if still so.
function Test-SpaceAlert {
    $sp = $script:Space
    if (-not $sp) { return }
    if ($sp.FreeGB -ge 5) { if ($sp.FreeGB -ge 7) { $State.spaceLow = '' }; return }
    $last = ConvertTo-Time ([string]$State.spaceLow)
    if (($last -and ((Get-Date) - $last).TotalHours -lt 24) -or -not (Test-AlertAllowed 'space')) { return }
    $others = @([IO.DriveInfo]::GetDrives() | Where-Object { $_.DriveType -eq 'Fixed' -and $_.IsReady -and $_.Name.TrimEnd('\') -ne $sp.Drive -and $_.TotalSize -ge 1GB } |
        ForEach-Object { '{0} вільно {1} ГБ з {2} ГБ' -f $_.Name.TrimEnd('\'), (F ($_.AvailableFreeSpace / 1GB)), (F ($_.TotalSize / 1GB)) })
    $lines = @(('На системному диску {0} лишилось {1} ГБ вільного місця з {2} ГБ.' -f $sp.Drive, (F $sp.FreeGB '0.#'), (F $sp.SizeGB)), '',
        'Що це означає: коли диск, з якого працює Windows, майже повний, вона гальмує й може зависати: їй ніде тримати файл підкачки, тимчасові файли й оновлення. Варто звільнити місце: «Параметри» → «Система» → «Памʼять» (тимчасові файли), видалити непотрібні програми, перенести фото й відео на інший диск.') +
        $(if ($others.Count) { @('', 'Інші диски: ' + ($others -join '; ') + '.') } else { @() })
    if (Send-Alert 'space' ('на диску {0} лишилось {1} ГБ' -f $sp.Drive, (F $sp.FreeGB '0.#')) $lines (Get-Date)) { $State.spaceLow = Format-Time (Get-Date) }
}

# ------------------------------------------------------------------ weekly cooling test
# Once a week, while the laptop is on mains power and nobody has touched it for 20 minutes: 3 minutes of full load
# on all threads at below-normal priority. It stops the moment someone moves the mouse or presses a key (checked
# every second), if the laptop is unplugged or the one-off check starts. Watts at the start and in the last minute,
# clock, CPU temperature and fan (sensor logger), ACPI zone and the Windows power mode go to selftest.csv; its time
# goes to the one-off phases file as 'selftest', so the heat and idle-load verdicts leave it out.
$SelfTest = $null
$MeCpuSkip = 0.0
$LastCpuPct = $null
$SelfTestForced = $false

function Test-SelfTestDue([double]$El) {
    if ($SelfTest) { return $false }
    if ($SelfTestNow) { return -not $script:SelfTestForced }
    if ($Cfg.weeklyTest -eq $false -or $RunMinutes -gt 0 -or $ReportEveryMinutes -gt 0 -or $El -lt 600) { return $false }
    $now = Get-Date
    if ($now.Hour -lt 8 -or $now.Hour -ge 22) { return $false }   # no fan noise at night
    $last = ConvertTo-Time ([string]$State.lastSelfTest)
    if ($last -and ($now - $last).TotalDays -lt 7) { return $false }
    $try = ConvertTo-Time ([string]$State.selfTestTry)
    if ($try -and ($now - $try).TotalMinutes -lt 60) { return $false }
    if ([HeatDiag.Native]::IdleSeconds() -lt 1200) { return $false }
    if ([HeatDiag.Native]::PowerSource() -ne 'AC' -or [HeatDiag.Native]::BatterySaver()) { return $false }
    if ($null -ne $LastCpuPct -and $LastCpuPct -ge 25) { return $false }   # something else is busy: the result would be off
    if ($null -ne $Slow.Gpu.Max -and $Slow.Gpu.Max -ge 15) { return $false }   # a game or a video, even with no mouse or keys (a gamepad)
    $es = [HeatDiag.Native]::ExecutionState()
    if ($es -ge 0 -and ($es -band 2)) { return $false }   # a program keeps the screen on: someone is watching something
    -not (Test-OneOffActive)
}

function Start-SelfTest {
    $now = Get-Date
    $Me.Refresh()
    $script:SelfTestForced = $true
    $script:SelfTest = @{ Start = $now; Stop = $null; Eval = $null; Status = ''; Sec = [math]::Max(10, $SelfTestSeconds); Mode = [string]$Slow.Mode
        Idle0 = [HeatDiag.Native]::IdleSeconds(); Cpu0 = $Me.TotalProcessorTime.TotalSeconds; Pts = New-Object Collections.Generic.List[object]; LastOneOff = 0 }
    if (-not $SelfTest.Mode) { $SelfTest.Mode = [HeatDiag.Native]::PowerMode() }
    $State.selfTestTry = Format-Time $now
    [HeatDiag.Stress]::Start($NLogical, 0)
    Write-Log ('cooling test started: {0} threads, {1} s, power mode {2}' -f $NLogical, $SelfTest.Sec, $SelfTest.Mode)
}

# Called every second while the load runs: why to stop now, or '' to go on.
function Get-SelfTestStop {
    $st = $SelfTest
    $now = Get-Date
    $el = ($now - $st.Start).TotalSeconds
    $st.Pts.Add(@($now, [HeatDiag.Stress]::CpuUnits()))
    if ($st.Idle0 -ge 0 -and [HeatDiag.Native]::IdleSeconds() -lt $st.Idle0 + $el - 3) { return 'aborted: user' }   # -1: no input info (a service session)
    if (-not $SelfTestNow -and [HeatDiag.Native]::PowerSource() -ne 'AC') { return 'aborted: power' }
    if (Test-Path -LiteralPath $FlagStop) { return 'aborted: stop' }
    if ($el - $st.LastOneOff -ge 5) { $st.LastOneOff = $el; if (Test-OneOffActive) { return 'aborted: oneoff' } }
    if ($el -ge $st.Sec) { return 'ok' }
    ''
}

function Stop-SelfTest([string]$Status) {
    $st = $SelfTest
    [HeatDiag.Stress]::Stop()
    $st.Stop = Get-Date; $st.Status = $Status; $st.Eval = $st.Stop.AddSeconds(20)
    $Me.Refresh()
    $script:MeCpuSkip += [math]::Max(0, $Me.TotalProcessorTime.TotalSeconds - $st.Cpu0)
    # the test and a minute of cooling down, as a phase of the one-off check: left out of the report's verdicts
    Add-DataLines 'oneoff' @('Start', 'End', 'Phase', 'Run') $st.Start @(, @((Format-Time $st.Start), (Format-Time $st.Stop.AddSeconds(60)), 'selftest', ('selftest-' + $st.Start.ToString('yyyyMMdd-HHmmss', $Inv))))
    Write-Log ('cooling test stopped: {0} after {1} s' -f $Status, [math]::Round(($st.Stop - $st.Start).TotalSeconds))
}

function Get-ColStat($Rows, [string]$Col, [datetime]$From, [datetime]$To) {
    $a = Format-Time $From; $b = Format-Time $To
    $sum = 0.0; $n = 0; $max = $null; $min = $null
    foreach ($r in $Rows) {
        $ts = [string]$r.Time
        if ([string]::CompareOrdinal($ts, $a) -lt 0 -or [string]::CompareOrdinal($ts, $b) -gt 0) { continue }
        $v = Get-Num $r.$Col
        if ($null -eq $v) { continue }
        $sum += $v; $n++
        if ($null -eq $max -or $v -gt $max) { $max = $v }
        if ($null -eq $min -or $v -lt $min) { $min = $v }
    }
    @{ Avg = $(if ($n) { $sum / $n } else { $null }); Max = $max; Min = $min; N = $n }
}

# 20 s after the stop, when the sensor logger has written the last seconds: the numbers of the test into selftest.csv.
function Save-SelfTestResult {
    $st = $SelfTest
    $script:SelfTest = $null
    $a = $st.Start; $b = $st.Stop
    $sec = ($b - $a).TotalSeconds
    # from 75 s before the start: the last minute of idle is the baseline for "heat per watt"
    $sm = Import-Period 'samples' $a.AddSeconds(-75) $b.AddSeconds(1) 'Time'
    $se = Import-Period 'sensors' $a.AddSeconds(-75) $b.AddSeconds(1) 'Time'
    $firstA = $a.AddSeconds(5); $firstB = $a.AddSeconds(35); $lastA = if ($b.AddSeconds(-60) -gt $a.AddSeconds(5)) { $b.AddSeconds(-60) } else { $a.AddSeconds(5) }
    $idleA = $a.AddSeconds(-70); $idleB = $a.AddSeconds(-5)
    $pick = { param($Col, $From, $To) $x = Get-ColStat $se $Col $From $To; if ($x.N) { $x } else { Get-ColStat $sm $Col $From $To } }
    $w30 = (& $pick 'PkgW' $firstA $firstB).Avg
    $wl = (& $pick 'PkgW' $lastA $b).Avg
    $mhz = (Get-ColStat $sm 'FreqMHz' $lastA $b).Avg
    if ($null -eq $mhz) { $mhz = (Get-ColStat $se 'CpuMHz' $lastA $b).Avg }
    $cl = Get-ColStat $se 'CpuC' $lastA $b
    $call = Get-ColStat $se 'CpuC' $a $b.AddSeconds(1)
    $fan = (Get-ColStat $se 'FanRpm' $lastA $b).Avg
    $zone = (Get-ColStat $sm 'ZoneC' $lastA $b).Max
    # throttling: the clock as % of the base clock in the last minute, the lowest "% Performance Limit" and ACPI
    # passive limit during the load, and firmware limit events (Kernel-Processor-Power 37) from the start until now
    $perf = (Get-ColStat $sm 'PerfPct' $lastA $b).Avg
    $limMin = (Get-ColStat $sm 'LimitPct' $firstA $b).Min
    $pasMin = (Get-ColStat $sm 'PassivePct' $firstA $b).Min
    $kpp = $null
    try { $kpp = @(Get-WinEvent -FilterHashtable @{ LogName = 'System'; ProviderName = 'Microsoft-Windows-Kernel-Processor-Power'; Id = 37; StartTime = $a } -MaxEvents 200 -ErrorAction Stop).Count }
    catch { if ($_.FullyQualifiedErrorId -match 'NoMatchingEventsFound') { $kpp = 0 } }
    # maintenance: heat per watt = how many °C the CPU warms up for each watt of load above idle (the CPU sensor, or
    # the ACPI zone where it is real and moved), and the spread between the hottest and coolest main core
    $wIdle = (& $pick 'PkgW' $idleA $idleB).Avg
    $cIdle = $null; $cLoad = $null; $cSrc = ''
    $ci = Get-ColStat $se 'CpuC' $idleA $idleB
    if ($cl.N -and $ci.N) { $cIdle = $ci.Avg; $cLoad = $cl.Avg; $cSrc = 'sensor' }
    elseif (-not $State.zoneFlat) {
        $zi = Get-ColStat $sm 'ZoneC' $idleA $idleB; $zl = Get-ColStat $sm 'ZoneC' $lastA $b
        if ($zi.N -and $zl.N -and $zl.Avg - $zi.Avg -ge 5) { $cIdle = $zi.Avg; $cLoad = $zl.Avg; $cSrc = 'zone' }
    }
    $cpw = $null
    if ($null -ne $cLoad -and $null -ne $wIdle -and $null -ne $wl -and $wl - $wIdle -ge 3 -and $cLoad -gt $cIdle) { $cpw = ($cLoad - $cIdle) / ($wl - $wIdle) }
    $spread = $null; $spN = 0; $spSum = 0.0
    foreach ($q in $se) {
        $ts = [string]$q.Time
        if ([string]::CompareOrdinal($ts, (Format-Time $lastA)) -lt 0 -or [string]::CompareOrdinal($ts, (Format-Time $b)) -gt 0) { continue }
        $hi = Get-Num $q.CoreMaxC; $lo = Get-Num $q.CoreMinC
        if ($null -ne $hi -and $null -ne $lo) { $spSum += $hi - $lo; $spN++ }
    }
    if ($spN) { $spread = $spSum / $spN }
    $ups = $null
    $pts = $st.Pts
    if ($pts.Count -ge 10) {
        $end = $pts[$pts.Count - 1]; $beg = $pts[0]
        foreach ($q in $pts) { if (($end[0] - $q[0]).TotalSeconds -le 60) { $beg = $q; break } }
        $dt = ($end[0] - $beg[0]).TotalSeconds
        if ($dt -ge 5) { $ups = ($end[1] - $beg[1]) / $dt }
    }
    $cols = 'Time', 'Sec', 'Status', 'Mode', 'W30', 'WLast', 'MHz', 'CpuC', 'CpuCMax', 'FanRpm', 'ZoneC', 'UnitsSec', 'Threads', 'PerfPct', 'LimitPct', 'PassivePct', 'Kpp37',
        'CIdle', 'CLoad', 'WIdle', 'CPerW', 'CSrc', 'SpreadC'
    $row = if ($st.Status -eq 'ok') { @((Format-Time $a), [math]::Round($sec), $st.Status, $st.Mode, $w30, $wl, $mhz, $cl.Avg, $call.Max, $fan, $zone, $ups, $NLogical, $perf, $limMin, $pasMin, $kpp,
            $cIdle, $cLoad, $wIdle, $(if ($null -ne $cpw) { [math]::Round($cpw, 2) }), $cSrc, $spread) }
        else { @((Format-Time $a), [math]::Round($sec), $st.Status, $st.Mode, $null, $null, $null, $null, $null, $null, $null, $null, $NLogical, $null, $null, $null, $null,
            $null, $null, $null, $null, '', $null) }   # numbers of a cut-short test mean nothing
    $line = (@($row | ForEach-Object { if ($_ -is [double]) { ([double]$_).ToString('0.#', $Inv) } else { ConvertTo-CsvField $_ } })) -join ','
    try {
        $head = $cols -join ','
        if (-not (Test-Path -LiteralPath $SelfTestPath)) { [IO.File]::WriteAllText($SelfTestPath, $head + "`r`n", $Utf8Bom) }
        else {
            # written by an older version with fewer columns (new ones are only appended): give it the new header
            $lines = [IO.File]::ReadAllLines($SelfTestPath, $Utf8Bom)
            if ($lines.Count -and $lines[0] -ne $head -and $head.StartsWith($lines[0] + ',')) { $lines[0] = $head; [IO.File]::WriteAllLines($SelfTestPath, $lines, $Utf8Bom) }
        }
        [IO.File]::AppendAllText($SelfTestPath, $line + "`r`n", $Utf8Bom)
    } catch { Write-Log ('cooling test: cannot write the result: ' + $_.Exception.Message) }
    if ($st.Status -eq 'ok') { $State.lastSelfTest = Format-Time $a }
    Write-Log ('cooling test result: ' + $line)
}

# ------------------------------------------------------------------ main
$sw = [Diagnostics.Stopwatch]::StartNew()
$LastSendTry = -1e9
if ($ReportNow) {
    Invoke-Report 'manual'
    $Mutex.ReleaseMutex()
    exit 0
}

Remove-Item -LiteralPath $FlagStop -Force -ErrorAction SilentlyContinue   # a stop request is for a running instance only
Write-Log ('started: pid {0}, every {1} s, data {2}, efficiency mode {3}' -f $PID, $Interval, $BaseDir, $EcoOk)
if ($PrevLastSample -and ((Get-Date) - $PrevLastSample).TotalSeconds -gt 60) {
    Add-Episode $PrevLastSample ((Get-Date) - $PrevLastSample).TotalSeconds 'off' 'monitor was not running (shutdown, sleep or logoff)'
}
[HeatDiag.Watch]::Start()
$Me = [Diagnostics.Process]::GetCurrentProcess()
$MeCpu0 = $Me.TotalProcessorTime.TotalSeconds
$MeT0 = $sw.Elapsed.TotalSeconds
$Slow = @{ Ssd = $null; Gpu = @{ Max = $null; Int = $null; Dis = $null; DisC = $null; Top = '' }; Mode = ''; At = -1e9 }
$LastNet = -1e9
$LastCfg = $sw.Elapsed.TotalSeconds
$LastSample = $null
$LastLoop = $null
$LastCrashCheck = -1e9
$LastWhea = -1e9
$LastSpace = -1e9
$Space = $null
$HideWatch = New-HideWatch
$LastDiskLog = -1e9
# Updates: first check 3 min after the start, then every updateHours. Not in the test modes.
$UpdOn = $HdLoaded -and -not $NoUpdate -and $RunMinutes -le 0 -and $ReportEveryMinutes -le 0
$UpdEvery = 3600 * [math]::Max(1, [double]$Cfg.updateHours)
$LastUpd = $sw.Elapsed.TotalSeconds - $UpdEvery + 180
# Only the real monitor is restarted through its task; any other copy by its own command line.
$UpdTask = if ([IO.Path]::GetFullPath($BaseDir).TrimEnd('\') -eq (Join-Path $env:USERPROFILE 'HeatDiagMonitor')) { 'HeatDiag Monitor' } else { '' }
$UpdConfirmed = $false
$UpdRestart = $false
$Next = $sw.Elapsed.TotalSeconds
$LastCtrRetry = 0.0
$Today = (Get-Date).Date
try {
    while ($true) {
        if (Test-Path -LiteralPath $FlagStop) { Remove-Item -LiteralPath $FlagStop -Force -ErrorAction SilentlyContinue; Write-Log 'stop requested'; break }
        if ($RunMinutes -gt 0 -and $sw.Elapsed.TotalMinutes -ge $RunMinutes) { break }
        $now = Get-Date
        $el = $sw.Elapsed.TotalSeconds
        if ($now.Date -ne $Today) { $Today = $now.Date; $SeenNames.Clear(); $SeenPool.Clear() }
        if ($LastLoop -and ($now - $LastLoop).TotalSeconds -gt [math]::Max(60, $Interval * 4)) {
            Add-Episode $LastLoop ($now - $LastLoop).TotalSeconds 'gap' 'no samples (sleep or the laptop was frozen)'
        }
        $LastLoop = $now
        try {
            if ($Missing.Count -and $el - $LastCtrRetry -ge 600) { $LastCtrRetry = $el; Add-MissingCounters }
            if ($el - $Slow.At -ge 60 -or $HideWatch.Fast) {
                $Slow.Ssd = Get-SsdTemp
                $Slow.Gpu = Get-GpuInfo
                $Slow.Mode = [HeatDiag.Native]::PowerMode()
                $Slow.At = $el
            }
            $m = Get-Sample
            $LastCpuPct = $m.CpuPct
            # free space of the system drive: every 10 min into that sample's row
            $sp = $null
            if ($el - $LastSpace -ge 600) { $LastSpace = $el; $sp = Get-SystemSpace; if ($sp) { $Space = $sp } }
            $idleSec = [HeatDiag.Native]::IdleSeconds()
            $isIdle = $idleSec -ge 300
            $top = @($m.Procs.GetEnumerator() | Where-Object { $_.Value.Cpu -ge 0.5 } | Sort-Object { $_.Value.Cpu } -Descending | Select-Object -First 3 |
                ForEach-Object { '{0}:{1}' -f $_.Key, $_.Value.Cpu.ToString('0.#', $Inv) }) -join ' '
            $ts = Format-Time $now
            Add-DataLines 'samples' $SampleCols $now @(, @(
                $ts, $m.CpuPct, $m.FreqMHz, $m.PerfPct, $m.LimitPct, $m.DpcPct, $m.IntPct, $m.ZoneC, $m.PassivePct, $m.PkgW, $Slow.Ssd,
                $m.MemFreeMB, $m.CommitPct, $m.PageReadsSec, $m.DiskBusyPct, $m.DiskLatMs, $m.DiskQueue, $m.DiskMBs, $Slow.Gpu.Max,
                [HeatDiag.Native]::PowerSource(), [HeatDiag.Native]::BatteryPct(), [HeatDiag.Native]::BatterySaver(), $Slow.Mode,
                [math]::Round($idleSec), [HeatDiag.Native]::ForegroundApp(), [HeatDiag.Watch]::TakeMaxLateMs(), [HeatDiag.Watch]::HungNow, $top, $m.TopIo, $m.TopMem,
                $Slow.Gpu.Int, $Slow.Gpu.Dis, $Slow.Gpu.DisC, $Slow.Gpu.Top, $m.DiskWrMBs, $(if ($sp) { [math]::Round($sp.FreeGB, 2) }), $(if ($sp) { [math]::Round($sp.SizeGB, 1) })))
            $plines = New-Object Collections.Generic.List[object]
            foreach ($kv in $m.Procs.GetEnumerator()) {
                if ($kv.Value.Cpu -ge 0.5 -or $kv.Value.Io -ge 1 -or $kv.Value.Wr -ge 0.05) {
                    # one row per script/service of the program ("" = the rest), so sums by Name stay as before
                    foreach ($pt in $kv.Value.Parts.GetEnumerator()) { $plines.Add(@($ts, $kv.Key, $pt.Value.Cpu, $pt.Value.Io, $isIdle, $pt.Key, $pt.Value.Wr)) }
                }
            }
            Add-DataLines 'procs' $ProcCols $now $plines
            Add-WriteSample $m $now
            $LastSample = $now
            $State.lastSample = $ts
            # does somebody hide from Task Manager? Not while our own load is running.
            if ($SelfTest -or ($m.Viewer -and -not $HideWatch.Phase -and (Test-OneOffActive))) { $HideWatch = New-HideWatch; if ($m.Viewer) { $HideWatch.Phase = 'skip' } }
            else {
                $shares = @{}
                foreach ($kv in $m.Procs.GetEnumerator()) { if ($kv.Value.Cpu -ge 0.5 -and -not $Viewers.ContainsKey($kv.Key)) { $shares[$kv.Key] = $kv.Value.Cpu } }
                $hid = Step-HideWatch $HideWatch ([pscustomobject]@{ Time = $now; Gpu = $Slow.Gpu.Max; GpuApp = ([string]$Slow.Gpu.Top -replace ':\d+$', ''); App = [HeatDiag.Native]::ForegroundApp(); Idle = $idleSec; Procs = $shares; Open = [bool]$m.Viewer })
                if ($hid) { Add-Episode $hid.Start $hid.Seconds 'hide' $hid.What }
            }
            if (-not $UpdConfirmed -and $HdLoaded) { $UpdConfirmed = $true; Confirm-HdUpdate $PSScriptRoot $UpdStage }
        } catch {
            Write-Log ('sample failed: ' + $_.Exception.Message + ' @ ' + $_.InvocationInfo.ScriptLineNumber)
        }
        foreach ($e in [HeatDiag.Watch]::TakeEpisodes()) { Write-WatchEpisode $e }

        # the weekly cooling test: start when due, write the result 20 s after the load stopped
        try {
            if ($SelfTest -and $SelfTest.Stop) { if ((Get-Date) -ge $SelfTest.Eval) { Save-SelfTestResult } }
            elseif (Test-SelfTestDue $el) { Start-SelfTest }
        } catch {
            Write-Log ('cooling test failed: ' + $_.Exception.Message + ' @ ' + $_.InvocationInfo.ScriptLineNumber)
            try { if ($SelfTest -and -not $SelfTest.Stop) { Stop-SelfTest 'aborted: error' } } catch { }
            $SelfTest = $null
        }
        # urgent letters
        try {
            Update-SensorTail
            if ($el -ge 60 -and $el - $LastCrashCheck -ge 1800) { $LastCrashCheck = $el; Test-CrashAlert }
            if ($el -ge 60 -and $el - $LastWhea -ge 600) { $LastWhea = $el; Test-WheaAlert }
            Test-HeatAlerts
            Test-FreezeAlerts
            Test-SpaceAlert
        } catch { Write-Log ('urgent letters: ' + $_.Exception.Message + ' @ ' + $_.InvocationInfo.ScriptLineNumber) }

        # SSD health into disk-<date>.csv once an hour, with its urgent letters
        if ($el -ge 60 -and $el - $LastDiskLog -ge 3600) {
            $LastDiskLog = $el
            try { Save-DiskHealth } catch { Write-Log ('disk log failed: ' + $_.Exception.Message + ' @ ' + $_.InvocationInfo.ScriptLineNumber) }
            # with it: devices with an error, and once a day the battery
            try { Save-DeviceProblems } catch { Write-Log ('devices: ' + $_.Exception.Message + ' @ ' + $_.InvocationInfo.ScriptLineNumber) }
            try { Save-BatteryHealth } catch { Write-Log ('battery: ' + $_.Exception.Message + ' @ ' + $_.InvocationInfo.ScriptLineNumber) }
        }
        if ($el - $LastNet -ge 300) { $LastNet = $el; try { Test-PoolConnections } catch { } }
        if ($el - $LastCfg -ge 300) { $LastCfg = $el; $Cfg = Read-MonitorConfig $ConfigPath; Update-CpuLimits }
        if ($UpdOn -and $Cfg.autoUpdate -ne $false -and $el - $LastUpd -ge $UpdEvery -and -not $SelfTest) {
            $LastUpd = $el
            $State.lastUpdateCheck = Format-Time (Get-Date)
            $State.lastUpdateError = ''
            try {
                if (Invoke-HdUpdate -Kind monitor -Dest $PSScriptRoot -Stage $UpdStage -ProgramDir ([string]$Cfg.programDir) -TaskName $UpdTask -Log { param($t) Write-Log $t }) { $UpdRestart = $true; break }
            } catch {
                $State.lastUpdateError = $_.Exception.Message
                Write-Log ('update check failed: ' + $_.Exception.Message)
            }
            $LastLoop = Get-Date   # a slow download is not a freeze
        }

        $Me.Refresh()
        $State.meCpuPct = [math]::Round([math]::Max(0, $Me.TotalProcessorTime.TotalSeconds - $MeCpu0 - $MeCpuSkip) / [math]::Max(1, $el - $MeT0) / $NLogical * 100, 3)
        $State.meMemMB = [math]::Round($Me.WorkingSet64 / 1MB)

        $reason = $null
        if (Test-Path -LiteralPath $FlagReport) { Remove-Item -LiteralPath $FlagReport -Force -ErrorAction SilentlyContinue; $reason = 'manual' }
        elseif ((Get-Date) -ge (Get-NextReport)) { $reason = $(if ($ReportEveryMinutes -gt 0) { 'test' } else { 'daily' }) }
        if ($reason) { Invoke-Report $reason }
        elseif ($State.outbox -gt 0 -and $el - $LastSendTry -ge 900 -and $el -ge 120) { Send-Outbox }
        Save-State

        $Next += $Interval
        $wait = $Next - $sw.Elapsed.TotalSeconds
        if ($wait -lt 0.5) { $Next = $sw.Elapsed.TotalSeconds + $Interval; $wait = $Interval }
        if ($SelfTest -and -not $SelfTest.Stop) {
            # under the cooling test's load: look every second whether someone touched the laptop, stop at once if so
            $until = $sw.Elapsed.TotalSeconds + $wait
            while ($SelfTest -and -not $SelfTest.Stop -and $sw.Elapsed.TotalSeconds -lt $until - 0.05) {
                Start-Sleep -Milliseconds ([int]([math]::Min(1.0, $until - $sw.Elapsed.TotalSeconds) * 1000))
                $why = try { Get-SelfTestStop } catch { 'aborted: error' }
                if ($why) { Stop-SelfTest $why }
            }
            $wait = $until - $sw.Elapsed.TotalSeconds
        }
        if ($wait -gt 0.05) { Start-Sleep -Milliseconds ([int]($wait * 1000)) }
    }
} finally {
    if ($SelfTest -and -not $SelfTest.Stop) { try { Stop-SelfTest 'aborted: stop' } catch { [HeatDiag.Stress]::Stop() } }
    [HeatDiag.Watch]::Stop()
    foreach ($e in [HeatDiag.Watch]::TakeEpisodes()) { Write-WatchEpisode $e }
    $State.running = $false
    Save-State
    $Pdh.Dispose(); $PdhGpu.Dispose()
    Write-Log $(if ($UpdRestart) { 'stopped for the update: the helper starts the new version' } else { 'stopped' })
    try { $Mutex.ReleaseMutex() } catch { }
}
