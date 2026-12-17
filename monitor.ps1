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
    [switch]$NoUpdate               # no automatic updates from GitHub (they are also off in the test modes above)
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
}
$PrevLastSample = $null
if (Test-Path -LiteralPath $StatePath) {
    try {
        $old = [IO.File]::ReadAllText($StatePath) | ConvertFrom-Json
        foreach ($k in 'lastReport', 'lastReportFile', 'lastReportSubject', 'lastSendOk', 'lastSendAt', 'lastSendError') { if ($null -ne $old.$k) { $State[$k] = $old.$k } }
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
        [IO.File]::WriteAllText($tmp, (([pscustomobject]$State) | ConvertTo-Json), (New-Object Text.UTF8Encoding $false))
        Move-Item -LiteralPath $tmp -Destination $StatePath -Force
    } catch { }
}

# ------------------------------------------------------------------ data files
$SampleCols = 'Time', 'CpuPct', 'FreqMHz', 'PerfPct', 'LimitPct', 'DpcPct', 'IntPct', 'ZoneC', 'PassivePct', 'PkgW', 'SsdC',
    'MemFreeMB', 'CommitPct', 'PageReadsSec', 'DiskBusyPct', 'DiskLatMs', 'DiskQueue', 'DiskMBs', 'GpuPct',
    'Power', 'BattPct', 'Saver', 'PowerMode', 'IdleSec', 'App', 'MaxLateMs', 'HungWin', 'Top', 'TopIo', 'TopMem',
    'GpuIntPct', 'GpuDisPct', 'GpuDisC', 'GpuTop'
$ProcCols = 'Time', 'Name', 'Cpu', 'IoMBs', 'Idle', 'Detail'
$EpisodeCols = 'Start', 'Seconds', 'Kind', 'Process'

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
    ProcCpu   = '\Process(*)\% Processor Time'
    ProcIo    = '\Process(*)\IO Data Bytes/sec'
    ProcMem   = '\Process(*)\Working Set - Private'
    ProcId    = '\Process(*)\ID Process'
}
$Pdh = New-Object HeatDiag.PdhSampler
$Missing = @()
foreach ($k in @($C.Keys)) { if (-not $Pdh.Add($C[$k])) { $Missing += $k; $C.Remove($k) } }
if ($Missing.Count) { Write-Log ('counters not available: ' + ($Missing -join ', ')) }
# GPU engines are many counters: read them once a minute (the value is the average over that minute).
$PdhGpu = New-Object HeatDiag.PdhSampler
$GpuOk = $PdhGpu.Add('\GPU Engine(*)\Utilization Percentage')
$null = $Pdh.Collect()
if ($GpuOk) { $null = $PdhGpu.Collect() }

function Read-Series([string]$Key) { if ($C.Contains($Key)) { return $Pdh.Read($C[$Key]) }; $null }
function Read-Total([string]$Key) {
    $s = Read-Series $Key
    if ($s -and $s.Values.Length -and -not [double]::IsNaN($s.Values[0])) { return $s.Values[0] }
    $null
}

# SSD temperature through smartctl, once a minute (NVMe answers without admin rights).
$SmartExe = Join-Path $PSScriptRoot 'tools\smartctl.exe'
$SsdDevs = @()
if (Test-Path -LiteralPath $SmartExe) {
    try {
        $scan = (& $SmartExe --scan-open -j 2>$null) -join "`n" | ConvertFrom-Json -ErrorAction Stop
        $SsdDevs = @($scan.devices | Where-Object { $_.type -match 'nvme' -or $_.type -eq 'ata' })
    } catch { }
}
# A slow smartctl (the laptop is under heavy load) pauses SSD readings for 10 min; three slow runs in a row turn them off.
$SsdPauseUntil = [datetime]::MinValue
$SsdSlowRuns = 0
function Get-SsdTemp {
    if (-not $SsdDevs.Count -or (Get-Date) -lt $script:SsdPauseUntil) { return $null }
    $max = $null
    $t = [Diagnostics.Stopwatch]::StartNew()
    foreach ($d in $SsdDevs) {
        try {
            $o = (& $SmartExe -A -j -d $d.type $d.name 2>$null) -join "`n" | ConvertFrom-Json -ErrorAction Stop
            $c = $o.temperature.current
            if ($null -ne $c -and ($null -eq $max -or $c -gt $max)) { $max = [double]$c }
        } catch { }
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

function Get-Sample {
    $null = $Pdh.Collect()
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

    # Processes: % of the whole CPU, several instances of one program added up.
    $procs = @{}
    $memBy = @{}
    $cpu = Read-Series 'ProcCpu'
    $io = Read-Series 'ProcIo'
    $mem = Read-Series 'ProcMem'
    $ids = Read-Series 'ProcId'
    if ($cpu) {
        $nId = if ($ids) { $ids.Names.Length } else { 0 }
        $nIo = if ($io) { $io.Names.Length } else { 0 }
        $nMem = if ($mem) { $mem.Names.Length } else { 0 }
        for ($i = 0; $i -lt $cpu.Names.Length; $i++) {
            $n = $cpu.Names[$i]
            if ($n -eq '_Total' -or $n -eq 'Idle') { continue }
            $c = $cpu.Values[$i]
            if ([double]::IsNaN($c)) { $c = 0 }
            $o = 0.0
            if ($i -lt $nIo -and $io.Names[$i] -eq $n -and -not [double]::IsNaN($io.Values[$i])) { $o = $io.Values[$i] }
            $name = $n -replace '#\d+$', ''
            if ($i -lt $nMem -and $mem.Names[$i] -eq $n -and -not [double]::IsNaN($mem.Values[$i])) { $memBy[$name] = [double]$memBy[$name] + $mem.Values[$i] / 1MB }
            if (-not $SeenNames.ContainsKey($name)) {
                $SeenNames[$name] = 1
                if ($name -match $MinerRx) { Add-Episode (Get-Date) 0 'suspect' $name }
            }
            if ($c -lt 0.05 -and $o -lt 10KB) { continue }
            $p = $procs[$name]
            if (-not $p) { $p = @{ Cpu = 0.0; Io = 0.0; Parts = @{} }; $procs[$name] = $p }
            $share = $c / $NLogical
            $p.Cpu += $share
            $p.Io += $o / 1MB
            $tag = ''
            if ($share -ge 1 -and $name -match $TagRx -and $i -lt $nId -and $ids.Names[$i] -eq $n -and -not [double]::IsNaN($ids.Values[$i])) { $tag = Get-ProcTag ([int]$ids.Values[$i]) $name }
            $pt = $p.Parts[$tag]
            if (-not $pt) { $pt = @{ Cpu = 0.0; Io = 0.0 }; $p.Parts[$tag] = $pt }
            $pt.Cpu += $share; $pt.Io += $o / 1MB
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
    $conns = @(Get-NetTCPConnection -State Established -ErrorAction SilentlyContinue | Where-Object { $MinerPorts -contains [int]$_.RemotePort })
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
try {
    $csp = Get-CimInstance Win32_ComputerSystemProduct -ErrorAction Stop
    $ModelText = ('{0} {1}' -f $csp.Vendor, $(if ($csp.Version -and $csp.Version -notmatch '^(None|System Version)$') { $csp.Version } else { $csp.Name })).Trim()
} catch { }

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
        $heavy = $tph -in 'stress', 'cool'
        $h = $hours[$hk]
        if (-not $h) { $h = @{ CpuSum = 0.0; N = 0; Zone = $null; W = $null; Ssd = $null; MinFreq = $null; Apps = @{} }; $hours[$hk] = $h }
        $h.N++
        if ($null -ne $cpu) { $s.cpuSum += $cpu; $s.cpuN++; $h.CpuSum += $cpu }
        if ($null -ne $z -and -not $heavy) {
            if ($null -eq $s.zoneMax -or $z -gt $s.zoneMax) { $s.zoneMax = $z; $s.zoneMaxAt = $r.Time }
            if ($null -eq $s.zoneMin -or $z -lt $s.zoneMin) { $s.zoneMin = $z }
            $s.zoneN++
            if ($z -ge 90) { $s.z90++ }
            if ($z -ge 95) { $s.z95++ }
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
    # Real CPU temperature, ThinkPad fan, package power. When the CPU temperature is there, it replaces the
    # ACPI thermal zone, which on many laptops is fake or flat.
    $sens = Import-Period 'sensors' $From $To 'Time'
    $sn = @{ cMax = $null; cMaxAt = ''; cSum = 0.0; cN = 0; allN = 0; tMax = $null; tMaxAt = ''; c90 = 0; c95 = 0; wMax = $null; wSum = 0.0; wN = 0; mhzMax = $null
        fanN = 0; fanMin = $null; fanMax = $null; fanSum = 0.0; fan0 = 0; fan0Hot = 0; fanFullHot = 0; ecMax = $null }
    $sensHour = @{}; $limMax = [ordered]@{}
    $sT = New-Object 'Collections.Generic.List[long]'; $sC = New-Object 'Collections.Generic.List[object]'; $sF = New-Object 'Collections.Generic.List[object]'
    $sH = New-Object 'Collections.Generic.List[bool]'   # row taken during the one-off check's stress test / cool-down
    $fan0Runs = New-Object Collections.Generic.List[object]
    $sIv = 10.0
    if ($sens.Count) {
        foreach ($r in $sens) {
            $t = ConvertTo-Time ([string]$r.Time)
            $sT.Add($(if ($t) { $t.Ticks } else { 0L }))
            $sC.Add((Get-Num $r.CpuC)); $sF.Add((Get-Num $r.FanRpm))
            $sH.Add($(if ($oneoff.Count) { (& $inOneOff ([string]$r.Time)) -in 'stress', 'cool' } else { $false }))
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
                    if ($c -ge 90) { $sn.c90++ }
                    if ($c -ge 95) { $sn.c95++ }
                }
                $hk = ([string]$r.Time).Substring(0, 13)
                if (-not $sensHour.ContainsKey($hk) -or $c -gt $sensHour[$hk]) { $sensHour[$hk] = $c }
            }
            if ($null -ne $w) { $sn.wSum += $w; $sn.wN++; if ($null -eq $sn.wMax -or $w -gt $sn.wMax) { $sn.wMax = $w } }
            if ($null -ne $mhz -and ($null -eq $sn.mhzMax -or $mhz -gt $sn.mhzMax)) { $sn.mhzMax = $mhz }
            if ($null -ne $ec -and $ec -gt 0 -and $ec -lt 128 -and ($null -eq $sn.ecMax -or $ec -gt $sn.ecMax)) { $sn.ecMax = $ec }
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
        # the fan near its top speed and the CPU still at 90+ °C: the cooling itself cannot keep up
        if ($null -ne $sn.fanMax -and $sn.fanMax -ge 1000) {
            for ($i = 0; $i -lt $sens.Count; $i++) {
                if (-not $sH[$i] -and $null -ne $sF[$i] -and $sF[$i] -ge 0.9 * $sn.fanMax -and $null -ne $sC[$i] -and $sC[$i] -ge 90) { $sn.fanFullHot++ }
            }
        }
    }
    $useSensT = $sn.allN -gt 0
    $sdur = { param($n) Format-Dur ($n * $sIv) }
    $smin = { param($n) $n * $sIv / 60 }
    # A samples moment (clock below a share of base under load) gets the CPU temperature of the nearest sensor row
    # within 10 s: 90+ °C means heat, anything cooler means a power or firmware limit.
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
            if ($null -ne $best -and $bd -le 100000000L) { if ($best -ge 90) { $res.hot++ } else { $res.cool++ } } else { $res.none++ }
        }
        $res
    }

    # processes: average share of the whole CPU over the covered time, and while nobody used the laptop
    # disk: MB read + written per process (all file I/O, network files included), and during the slow-disk moments
    $pAll = @{}; $pIdle = @{}; $ioAll = @{}; $ioBad = @{}; $pDet = @{}; $pDetIdle = @{}
    foreach ($p in $procRows) {
        $c = Get-Num $p.Cpu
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
    }
    $fmtMB = { param($mb) if ($mb -ge 1024) { '{0} ГБ' -f (F ($mb / 1024) '0.#') } else { '{0} МБ' -f (F $mb) } }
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
    $sys = Get-Ev @{ LogName = 'System'; Id = 41, 6008, 1001, 4101, 129, 153, 7, 51, 2004, 37, 42, 107, 506, 507, 1; StartTime = $From; EndTime = $To } 3000
    $ev = @{ Unexpected = @(); Bsod = @(); GpuReset = @(); Disk = @(); LowMem = @(); Kpp = @(); Sleep = @() }
    foreach ($x in $sys) {
        $pn = [string]$x.ProviderName
        switch ($x.Id) {
            41 { if ($pn -match 'Kernel-Power') { $ev.Unexpected += $x } }
            6008 { $ev.Unexpected += $x }
            1001 { if ($pn -match 'WER-SystemErrorReporting|BugCheck') { $ev.Bsod += $x } }
            4101 { $ev.GpuReset += $x }
            { $_ -in 129, 153, 7, 51 } { if ($pn -match 'disk|stor|nvme|iaStor|amd_?sata') { $ev.Disk += $x } }
            2004 { $ev.LowMem += $x }
            37 { if ($pn -match 'Kernel-Processor-Power') { $ev.Kpp += $x } }
            { $_ -in 42, 107, 506, 507 } { if ($pn -match 'Kernel-Power') { $ev.Sleep += $x } }
            1 { if ($pn -match 'Power-Troubleshooter') { $ev.Sleep += $x } }
        }
    }
    $whea = Get-Ev @{ LogName = 'System'; ProviderName = 'Microsoft-Windows-WHEA-Logger'; StartTime = $From; EndTime = $To } 200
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
    if ($useSensT) {
        # real CPU temperature from the sensor; the ACPI zone is not used for verdicts then
        $c90min = & $smin $sn.c90
        if ($sn.cMax -ge 95) {
            $flags.Add(('Процесор нагрівався до {0} °C ({1}): вище 95 °C {2}, вище 90 °C {3}. Це межа, біля якої процесор сам скидає частоту, щоб не перегрітися (Ryzen 4000 близько 95 °C, Intel 100 °C).' -f
                (F $sn.cMax), $sn.cMaxAt.Substring(11, 5), (& $sdur $sn.c95), (& $sdur $sn.c90)))
            $tags.Add(('перегрів {0}°C' -f [math]::Round($sn.cMax)))
            if ($c90min -ge 10) { $tags.Add('гарячий') }
        } elseif ($c90min -ge 10) {
            $flags.Add(('Процесор довго був гарячим: вище 90 °C {0}, максимум {1} °C ({2}).' -f (& $sdur $sn.c90), (F $sn.cMax), $sn.cMaxAt.Substring(11, 5)))
            $tags.Add('гарячий')
        } elseif ($sn.cN) { $oks.Add(('Температура процесора за датчиком до {0} °C ({1}), у середньому {2} °C{3}.' -f (F $sn.cMax), $sn.cMaxAt.Substring(11, 5), (F ($sn.cSum / $sn.cN)), $(if ($null -ne $sn.tMax) { ' (без стрес-тесту разової перевірки)' } else { '' }))) }
    } elseif ($zoneFlat) {
        $flags.Add(('Справжньої температури процесора не видно: термозона ACPI весь час показує {0} °C, це не датчик процесора. Щоб її бачити, встановіть датчики: вкладка «Фоновий моніторинг» → «Температура процесора й вентилятор».' -f (F $s.zoneMax)))
    } elseif ($null -ne $s.zoneMax) {
        if ($s.z95 -gt 0) { $flags.Add(('Процесор нагрівався до {0} °C, вище 95 °C {1}.' -f (F $s.zoneMax), (& $dur $s.z95))); $tags.Add('перегрів') }
        elseif ((& $min $s.z90) -ge 10) { $flags.Add(('Процесор довго був гарячим: вище 90 °C {0}, максимум {1} °C.' -f (& $dur $s.z90), (F $s.zoneMax))); $tags.Add('гарячий') }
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
            $flags.Add(('Охолодження не встигає навіть на повних обертах вентилятора: {0} процесор тримався на 90+ °C, коли вентилятор крутився на {1}+ об/хв. Найчастіша причина: пил у радіаторі або висохла термопаста.' -f
                (& $sdur $sn.fanFullHot), (F ([math]::Floor(0.9 * $sn.fanMax / 100) * 100))))
            $tags.Add('охолодження')
        }
    }
    $thrDone = $false
    if ($useSensT -and $thrT.Count) {
        # why the clock dropped: heat (90+ °C at that moment) or a power / firmware limit
        $th = & $classify $thrT
        $share = if ($s.loadN) { $s.throttleN / $s.loadN * 100 } else { 0 }
        if (($s.loadN -ge (300 / $iv) -and $share -ge 20) -or (& $min $th.hot) -ge 2) {
            $parts = @()
            if ($th.hot) { $parts += 'через перегрів (процесор мав 90+ °C) {0}' -f (& $dur $th.hot) }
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
            if ($sv.hot -gt 0 -and $sv.hot -ge $sv.cool) { $why = 'процесор мав тоді 90+ °C, тобто це перегрів' }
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
    if ($ev.Disk.Count) { $flags.Add(('Помилки диска або контролера в журналі: {0}.' -f $ev.Disk.Count)); if (-not $tags.Contains('диск')) { $tags.Add('диск') } }
    if ($null -ne $s.ssdMax) {
        if ($s.ssdMax -ge 70) { $flags.Add(('SSD нагрівався до {0} °C: при 70+ °C він сам сповільнюється.' -f (F $s.ssdMax))); $tags.Add('SSD гарячий') }
        else { $oks.Add(('SSD до {0} °C.' -f (F $s.ssdMax))) }
    }
    if ($s.memLowN -ge (60 / $iv)) {
        $flags.Add(('Не вистачало памʼяті: вільно менше 500 МБ {0}, мінімум {1} МБ. Найбільше займали тоді: {2}.' -f (& $dur $s.memLowN), (F $s.memMin),
            ((@($memMinTop -split ' ' | Where-Object { $_ } | ForEach-Object { $kv = $_ -split ':'; '{0} {1}' -f $kv[0], (& $fmtMB (Get-Num $kv[1])) })) -join ', ')))
        $tags.Add('памʼять')
    }
    if ($ev.LowMem.Count) { $flags.Add(('Windows попереджала про нестачу памʼяті (подія 2004): {0}.' -f $ev.LowMem.Count)) }
    $crash = @()
    if ($ev.Unexpected.Count) { $crash += 'аварійних вимкнень {0}' -f $ev.Unexpected.Count }
    if ($ev.Bsod.Count) { $crash += 'синіх екранів {0}' -f $ev.Bsod.Count }
    if ($whea.Count) { $crash += 'апаратних помилок WHEA {0}' -f $whea.Count }
    if ($ev.GpuReset.Count) { $crash += 'перезапусків відеодрайвера {0}' -f $ev.GpuReset.Count }
    if ($wer.Count) {
        $lkNames = @{ '117' = 'відеодрайвер'; '141' = 'відеоядро'; '144' = 'USB 3'; '193' = 'графіка Windows' }
        $lkCodes = @($wer | Group-Object { ([string]$_.Properties[5].Value).ToLower() } | Sort-Object Count -Descending | ForEach-Object { '{0}{1} ×{2}' -f $_.Name, $(if ($lkNames[$_.Name]) { ' ' + $lkNames[$_.Name] } else { '' }), $_.Count })
        $crash += 'драйвер переставав відповідати й Windows його перезапускала (LiveKernelEvent) {0}: {1}' -f $wer.Count, ($lkCodes -join ', ')
    }
    if ($crash.Count) { $flags.Add('Збої: ' + ($crash -join ', ') + '.'); $tags.Add('збої') }
    else { $oks.Add('Аварійних вимкнень, синіх екранів і апаратних помилок не було.') }
    if ($s.idleN -ge (300 / $iv)) {
        $idleAvg = $s.idleCpuSum / $s.idleN
        $topIdle = @($pIdle.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 4 | ForEach-Object { '{0} {1}%{2}' -f $_.Key, (F ($_.Value / $s.idleN) '0.#'), (& $detText $pDetIdle $_.Key $s.idleN) })
        if ($idleAvg -ge 10) {
            $flags.Add(('Коли ноутбуком не користувалися, процесор був зайнятий у середньому на {0}%: {1}.' -f (F $idleAvg), ($topIdle -join ', ')))
            $tags.Add('навантаження в простої')
        } else { $oks.Add(('У простої процесор відпочивав ({0}% у середньому).' -f (F $idleAvg))) }
    }
    if ($suspects.Count -or $pools.Count) {
        $flags.Add(('Підозра на майнер: {0}' -f ((@($suspects) + @($pools) | Sort-Object -Unique) -join '; ')))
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
    $L.Add(('Процесор: у середньому {0}%, потужність до {1} Вт (у середньому {2} Вт).' -f (F ($s.cpuSum / [math]::Max(1, $s.cpuN))), (F $s.pkgMax '0.#'), (F ($s.pkgSum / [math]::Max(1, $s.pkgN)) '0.#')))
    $L.Add(('Памʼять: мінімум вільної {0} ГБ, зайнято до {1}% від доступного обсягу (з файлом підкачки).' -f (F ($s.memMin / 1024) '0.0'), (F $s.commitMax)))
    $L.Add(('Диск: максимальна затримка {0} мс; зайнятий на 95%+ {1}.' -f (F $s.diskLatMax), (& $dur $s.diskBusyN)))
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
    foreach ($g in @($oneoff | Where-Object { [string]::CompareOrdinal($_.End, $fromS) -ge 0 -and [string]::CompareOrdinal($_.Start, $toS) -le 0 } | Group-Object Run)) {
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
            if ($sn.c90) { $hot = '; вище 90 °C {0}' -f (& $sdur $sn.c90); if ($sn.c95) { $hot += ', вище 95 °C {0}' -f (& $sdur $sn.c95) } }
            if ($sn.cN) { $L.Add(('Процесор: до {0} °C ({1}), у середньому {2} °C{3}.' -f (F $sn.cMax), $sn.cMaxAt.Substring(11, 5), (F ($sn.cSum / $sn.cN)), $hot)) }
            if ($null -ne $sn.tMax) { $L.Add(('Процесор під час стрес-тесту разової перевірки: до {0} °C ({1}); у висновках вище не враховано.' -f (F $sn.tMax), $sn.tMaxAt.Substring(11, 5))) }
        } else { $L.Add('Процесор: температуру датчик не віддав.') }
        if ($sn.wN) { $L.Add(('Потужність процесора: до {0} Вт, у середньому {1} Вт.' -f (F $sn.wMax '0.#'), (F ($sn.wSum / $sn.wN) '0.#'))) }
        if ($null -ne $sn.mhzMax) { $L.Add(('Найвища частота ядра: {0} МГц.' -f (F $sn.mhzMax))) }
        if ($sn.fanN) {
            $still = ''
            if ($sn.fan0) { $still = '; стояв {0}% часу' -f (F ($sn.fan0 / $sn.fanN * 100)); if ($sn.fan0Hot) { $still += ', з них {0}, коли процесор мав 70+ °C' -f (& $sdur $sn.fan0Hot) } }
            $L.Add(('Вентилятор: від {0} до {1} об/хв, у середньому {2}{3}.' -f (F $sn.fanMin), (F $sn.fanMax), (F ($sn.fanSum / $sn.fanN)), $still))
        } else { $L.Add('Вентилятор: обертів не видно (це не ThinkPad або контролер не відповів).') }
        if ($null -ne $sn.ecMax) { $L.Add(('Датчик контролера плати (EC): до {0} °C.' -f (F $sn.ecMax))) }
        if ($limMax.Count) { $L.Add('Ліміти процесора, найбільші значення: ' + ((@($limMax.Keys | ForEach-Object { '{0} {1}' -f $_, (F $limMax[$_] '0.#') })) -join ', ') + '.') }
        $L.Add(('Записів датчиків: {0}, разом {1}.' -f $sens.Count, (Format-Dur ($sens.Count * $sIv))))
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
    if ($ioAll.Count) {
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
    if ($hangList.Count) {
        $L.Add('')
        $L.Add('ВІКНА, ЩО НЕ ВІДПОВІДАЛИ')
        foreach ($x in @($hangList | Select-Object -First 30)) { $L.Add(('  {0}  {1,7}  {2}  |  {3}' -f $x.Start.ToString('dd.MM HH:mm:ss', $Inv), (Format-Dur $x.Sec), $x.Name, (Get-Context $x.Start))) }
    }
    if ($sleepStalls -or $quiet.Count) {
        $L.Add('')
        $L.Add(('Сон, режим очікування, вимкнення: {0} {1}, разом {2}.' -f $quiet.Count, (Get-Plural $quiet.Count 'раз' 'рази' 'разів'), (Format-Dur $sleepSec)))
    }
    $evList = @($ev.Unexpected) + @($ev.Bsod) + @($whea) + @($ev.GpuReset) + @($ev.Disk) + @($ev.LowMem) + @($wer) + @($appEv) | Where-Object { $_ } | Sort-Object TimeCreated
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
            if ($msg.Length -gt 160) { $msg = $msg.Substring(0, 160) + '…' }
            $L.Add(('  {0}  {1} {2}  {3}' -f $x.TimeCreated.ToString('dd.MM HH:mm:ss', $Inv), ($x.ProviderName -replace '^Microsoft-Windows-', ''), $x.Id, $msg))
        }
    }
    $L.Add('')
    $L.Add(('Монітор: інтервал {0} с, звіт {1}. Сирі дані в архіві: samples (показники), procs (процеси), episodes (зависання, сон){2}.' -f $Interval, $(switch ($Reason) { 'manual' { 'на запит' } 'test' { 'тестовий' } default { 'щоденний' } }), ($(if ($sens.Count) { ', sensors (датчики LibreHardwareMonitor) і sensors-inventory (усі датчики, які він бачить)' } else { '' }) + $(if ($oneoff.Count) { ', oneoff (етапи разової перевірки)' } else { '' }))))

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
            foreach ($k in 'samples', 'procs', 'episodes', 'sensors', 'oneoff') {
                $p = Join-Path $DataDir ('{0}-{1}.csv' -f $k, $d.ToString('yyyy-MM-dd', $Inv))
                if (Test-Path -LiteralPath $p) { Copy-Item -LiteralPath $p -Destination $stage }
            }
        }
        $sensInvFile = Join-Path $DataDir 'sensors-inventory.txt'   # not $inv: names are case-insensitive and $Inv is the culture
        if (Test-Path -LiteralPath $sensInvFile) { Copy-Item -LiteralPath $sensInvFile -Destination $stage }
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
    Get-ChildItem -LiteralPath $DataDir -Filter *.csv -ErrorAction SilentlyContinue | Where-Object { $_.LastWriteTime -lt $cut } | Remove-Item -Force -ErrorAction SilentlyContinue
    Get-ChildItem -LiteralPath $SentDir -ErrorAction SilentlyContinue | Where-Object { $_.LastWriteTime -lt $cut.AddDays(-30) } | Remove-Item -Force -ErrorAction SilentlyContinue
    $old = @(Get-ChildItem -LiteralPath $Outbox -Filter *.zip -ErrorAction SilentlyContinue | Sort-Object Name -Descending | Select-Object -Skip 14)
    foreach ($z in $old) { Remove-Item -LiteralPath $z.FullName, ([IO.Path]::ChangeExtension($z.FullName, '.txt')) -Force -ErrorAction SilentlyContinue }
}

function Invoke-Report([string]$Reason) {
    $from = ConvertTo-Time $State.lastReport
    $to = Get-Date
    try {
        [HeatDiag.Watch]::TakeEpisodes() | ForEach-Object { Write-WatchEpisode $_ }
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
    if ($t) { Add-Episode $t ([double]::Parse($p[1], $Inv)) $p[2] $p[3] }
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
# Updates: first check 3 min after the start, then every updateHours. Not in the test modes.
$UpdOn = $HdLoaded -and -not $NoUpdate -and $RunMinutes -le 0 -and $ReportEveryMinutes -le 0
$UpdEvery = 3600 * [math]::Max(1, [double]$Cfg.updateHours)
$LastUpd = $sw.Elapsed.TotalSeconds - $UpdEvery + 180
# Only the real monitor is restarted through its task; any other copy by its own command line.
$UpdTask = if ([IO.Path]::GetFullPath($BaseDir).TrimEnd('\') -eq (Join-Path $env:USERPROFILE 'HeatDiagMonitor')) { 'HeatDiag Monitor' } else { '' }
$UpdConfirmed = $false
$UpdRestart = $false
$Next = $sw.Elapsed.TotalSeconds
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
            if ($el - $Slow.At -ge 60) {
                $Slow.Ssd = Get-SsdTemp
                $Slow.Gpu = Get-GpuInfo
                $Slow.Mode = [HeatDiag.Native]::PowerMode()
                $Slow.At = $el
            }
            $m = Get-Sample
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
                $Slow.Gpu.Int, $Slow.Gpu.Dis, $Slow.Gpu.DisC, $Slow.Gpu.Top))
            $plines = New-Object Collections.Generic.List[object]
            foreach ($kv in $m.Procs.GetEnumerator()) {
                if ($kv.Value.Cpu -ge 0.5 -or $kv.Value.Io -ge 1) {
                    # one row per script/service of the program ("" = the rest), so sums by Name stay as before
                    foreach ($pt in $kv.Value.Parts.GetEnumerator()) { $plines.Add(@($ts, $kv.Key, $pt.Value.Cpu, $pt.Value.Io, $isIdle, $pt.Key)) }
                }
            }
            Add-DataLines 'procs' $ProcCols $now $plines
            $LastSample = $now
            $State.lastSample = $ts
            if (-not $UpdConfirmed -and $HdLoaded) { $UpdConfirmed = $true; Confirm-HdUpdate $PSScriptRoot $UpdStage }
        } catch {
            Write-Log ('sample failed: ' + $_.Exception.Message + ' @ ' + $_.InvocationInfo.ScriptLineNumber)
        }
        foreach ($e in [HeatDiag.Watch]::TakeEpisodes()) { Write-WatchEpisode $e }

        if ($el - $LastNet -ge 300) { $LastNet = $el; try { Test-PoolConnections } catch { } }
        if ($el - $LastCfg -ge 300) { $LastCfg = $el; $Cfg = Read-MonitorConfig $ConfigPath }
        if ($UpdOn -and $Cfg.autoUpdate -ne $false -and $el - $LastUpd -ge $UpdEvery) {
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
        $State.meCpuPct = [math]::Round(($Me.TotalProcessorTime.TotalSeconds - $MeCpu0) / [math]::Max(1, $el - $MeT0) / $NLogical * 100, 3)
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
        Start-Sleep -Milliseconds ([int]($wait * 1000))
    }
} finally {
    [HeatDiag.Watch]::Stop()
    foreach ($e in [HeatDiag.Watch]::TakeEpisodes()) { Write-WatchEpisode $e }
    $State.running = $false
    Save-State
    $Pdh.Dispose(); $PdhGpu.Dispose()
    Write-Log $(if ($UpdRestart) { 'stopped for the update: the helper starts the new version' } else { 'stopped' })
    try { $Mutex.ReleaseMutex() } catch { }
}
