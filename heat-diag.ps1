#requires -Version 5.1
<#
.SYNOPSIS
    Laptop overheating / freeze diagnostics. Read-only: changes nothing on the system.

.DESCRIPTION
    1. Snapshot: hardware, BIOS, drivers, power plan, storage health, battery,
       displays, startup items, services, scheduled tasks, security software,
       event logs (throttling, crashes, hardware errors, hangs).
    2. Sampling every -IntervalSec, in three phases:
       observe (-Minutes)       usual work, then the laptop left alone: what loads it;
       stress (-StressMinutes)  all CPU threads at full load plus a check of part
                                of the RAM: does the cooling hold the clock;
       cool (-CoolMinutes)      how fast it recovers.
       Each sample: CPU load, real clock and performance limits, CPU package
       power (RAPL), ACPI thermal zones, SSD temperature (smartctl), DPC/interrupt
       time, memory, disk, GPU, battery drain and per-process CPU/IO. Samples
       that arrive late reveal system stalls (freezes).
    3. Activation and security: how Windows / Office are activated (KMS, KMS38,
       digital license, Ohook), activator leftovers (MAS, KMSAuto, KMSpico,
       KMS_VL_ALL, AAct), miner and malware indicators (processes, command lines,
       autoruns, services, tasks, WMI persistence, Defender exclusions and
       history, hosts file, network connections, signatures).
    4. powercfg /energy, /srumutil, /sleepstudy, /batteryreport, then a
       Microsoft Defender quick scan (skip with -NoScan).
    Output: reports\<PC>_<time>\ next to the script, plus a .zip of it.

    The only thing it changes is load: the stress phase heats the laptop on
    purpose (skip it with -NoStress). Press Q to end the current phase early.

.EXAMPLE
    .\heat-diag.ps1                                 # 15 min observe, 8 min stress, 3 min cool-down, Defender quick scan
.EXAMPLE
    .\heat-diag.ps1 -Minutes 240 -IntervalSec 15 -NoStress   # half a workday, to catch a freeze
#>
[CmdletBinding()]
param(
    [double]$Minutes = 15,
    [double]$StressMinutes = 8,
    [double]$CoolMinutes = 3,
    [switch]$NoStress,
    [int]$IntervalSec = 5,
    [int]$EventDays = 30,
    [string]$OutDir,
    [switch]$SkipEnergy,
    [switch]$NoElevate,
    [switch]$NoPause,
    [switch]$ForceWmi,
    [switch]$NoScan,
    [string]$StatusFile,    # progress as JSON for ui.ps1; "<file>.skip" / "<file>.stop" end a phase / the run
    [int]$UiPid             # the window that started this run (hidden console): if it is gone, stop instead of running unwatched
)

$ErrorActionPreference = 'Continue'
$ProgressPreference = 'SilentlyContinue'
$Inv = [Globalization.CultureInfo]::InvariantCulture
if ($IntervalSec -lt 1) { $IntervalSec = 1 }
if ($OutDir) { $OutDir = $OutDir.TrimEnd('\') }

# ------------------------------------------------------------------ elevation
$IsAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole(
    [Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $IsAdmin -and -not $NoElevate) {
    $argv = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', ('"{0}"' -f $PSCommandPath), '-NoElevate',
        '-Minutes', $Minutes.ToString($Inv), '-StressMinutes', $StressMinutes.ToString($Inv), '-CoolMinutes', $CoolMinutes.ToString($Inv),
        '-IntervalSec', $IntervalSec, '-EventDays', $EventDays)
    if ($NoStress)   { $argv += '-NoStress' }
    if ($OutDir)     { $argv += @('-OutDir', ('"{0}"' -f $OutDir)) }
    if ($SkipEnergy) { $argv += '-SkipEnergy' }
    if ($NoPause)    { $argv += '-NoPause' }
    if ($ForceWmi)   { $argv += '-ForceWmi' }
    if ($NoScan)     { $argv += '-NoScan' }
    if ($StatusFile) { $argv += @('-StatusFile', ('"{0}"' -f $StatusFile)) }
    try {
        Start-Process -FilePath 'powershell.exe' -Verb RunAs -ArgumentList $argv -ErrorAction Stop | Out-Null
        Write-Host 'Продовжую у вікні з правами адміністратора.'
        exit 0
    } catch {
        Write-Warning 'Немає прав адміністратора: продовжую з неповними даними (без звітів енергоспоживання й SRUM, без SMART дисків).'
    }
}

# ------------------------------------------------------------------ output folder
$Stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
if (-not $OutDir) {
    $base = if ($PSScriptRoot) { $PSScriptRoot } else { [Environment]::GetFolderPath('Desktop') }
    $OutDir = Join-Path $base 'reports'
}
$Run = Join-Path $OutDir ('{0}_{1}' -f $env:COMPUTERNAME, $Stamp)
try { New-Item -ItemType Directory -Path $Run -Force -ErrorAction Stop | Out-Null }
catch {
    $Run = Join-Path $env:TEMP ('heat-diag_{0}_{1}' -f $env:COMPUTERNAME, $Stamp)
    New-Item -ItemType Directory -Path $Run -Force | Out-Null
}
$Transcript = $false
try { Start-Transcript -Path (Join-Path $Run 'console.log') -ErrorAction Stop | Out-Null; $Transcript = $true } catch { }

Write-Host ''
if ($NoStress) { $StressMinutes = 0; $CoolMinutes = 0 }
if ($StressMinutes -le 0) { $StressMinutes = 0; $CoolMinutes = 0 }
if ($CoolMinutes -lt 0) { $CoolMinutes = 0 }
Write-Host 'Діагностика нагріву й зависань ноутбука (налаштувань не змінює)' -ForegroundColor Green
Write-Host ('Папка  : {0}' -f $Run)
$PlanText = if ($StressMinutes -gt 0) { '{0} хв спостереження, {1} хв стрес-тесту процесора й памʼяті, {2} хв охолодження' -f $Minutes, $StressMinutes, $CoolMinutes } else { '{0} хв спостереження' -f $Minutes }
Write-Host ('План   : 2-3 хв перевірок, {0}, 2 хв звітів, потім швидка перевірка Defender (5-15 хв)' -f $PlanText)
Write-Host '         Тримайте ноутбук на зарядці.'
Write-Host ''

# ------------------------------------------------------------------ helpers
$Notes = New-Object System.Collections.Generic.List[string]
$StopAll = $false
# Decoding of unexpected shutdowns and disk errors, shared with the monitor (mailer.ps1 is in every copy).
$SharedOk = $false
$SharedPath = Join-Path $PSScriptRoot 'mailer.ps1'
if (Test-Path -LiteralPath $SharedPath) { try { . $SharedPath; $SharedOk = [bool](Get-Command Get-ShutdownInfo -ErrorAction SilentlyContinue) } catch { } }

# Progress for ui.ps1: written to a temp file and moved over, so the window never reads half a file.
$Status = @{ stage = 'snapshot'; step = ''; phaseSec = 0; phaseTotal = 0; sample = ''; extra = ''; run = $Run; zip = ''; findings = @(); security = @(); steps = @() }
# Phase times for the background monitor, so its daily report does not take this run's own load (stress test,
# Defender scan) for a problem. Written only into the monitor's data folder, and only if that folder exists.
$OneOffDir = Join-Path $env:USERPROFILE 'HeatDiagMonitor\data'
$OneOff = @{ Stage = 'snapshot'; Start = Get-Date; Run = (Get-Date).ToString('yyyyMMdd-HHmmss'); RunStart = Get-Date }
function Save-OneOffPhase([datetime]$End) {
    if (-not (Test-Path -LiteralPath $OneOffDir) -or -not ('HeatDiag.SafeFile' -as [type])) { return }
    $f = Join-Path $OneOffDir ('oneoff-{0}.csv' -f $End.ToString('yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture))
    $line = '{0},{1},{2},{3}' -f $OneOff.Start.ToString('yyyy-MM-dd HH:mm:ss', [Globalization.CultureInfo]::InvariantCulture), $End.ToString('yyyy-MM-dd HH:mm:ss', [Globalization.CultureInfo]::InvariantCulture), $OneOff.Stage, $OneOff.Run
    try { [HeatDiag.SafeFile]::Append($f, "Start,End,Phase,Run`r`n", $line + "`r`n") } catch { }
}
# While this check runs, the monitor holds back its urgent letters and its weekly cooling test: Start,End,Run rows in
# oneoff-active.csv, End being the planned end at first and the real end when the check finishes.
function Save-OneOffActive([datetime]$End) {
    if (-not (Test-Path -LiteralPath $OneOffDir) -or -not ('HeatDiag.SafeFile' -as [type])) { return }
    $line = '{0},{1},{2}' -f $OneOff.RunStart.ToString('yyyy-MM-dd HH:mm:ss', [Globalization.CultureInfo]::InvariantCulture), $End.ToString('yyyy-MM-dd HH:mm:ss', [Globalization.CultureInfo]::InvariantCulture), $OneOff.Run
    try { [HeatDiag.SafeFile]::Append((Join-Path $OneOffDir 'oneoff-active.csv'), "Start,End,Run`r`n", $line + "`r`n") } catch { }
}
function Write-Status([hashtable]$Patch) {
    if ($Patch.ContainsKey('stage') -and [string]$Patch.stage -ne $OneOff.Stage) {
        $now = Get-Date
        Save-OneOffPhase $now
        if ([string]$Patch.stage -eq 'done') { Save-OneOffActive $now }
        $OneOff.Stage = [string]$Patch.stage; $OneOff.Start = $now
    }
    if (-not $StatusFile) { return }
    foreach ($k in $Patch.Keys) { $Status[$k] = $Patch[$k] }
    $Status.updated = (Get-Date).ToString('s')
    try {
        $tmp = $StatusFile + '.tmp'
        [IO.File]::WriteAllText($tmp, ($Status | ConvertTo-Json -Depth 4 -Compress), (New-Object Text.UTF8Encoding $false))
        Move-Item -LiteralPath $tmp -Destination $StatusFile -Force -ErrorAction Stop
    } catch { }
}

function Step([string]$Text) {
    Write-Host ('[{0}] {1}' -f (Get-Date -Format 'HH:mm:ss'), $Text) -ForegroundColor Cyan
    Write-Status @{ step = $Text.Trim() }
}

# Number -> invariant string ("12.5"), so CSVs read the same on any locale.
function Num($Value, [int]$Digits = 1) {
    if ($null -eq $Value -or ($Value -is [string] -and $Value -eq '')) { return '' }
    $d = [double]$Value
    if ([double]::IsNaN($d) -or [double]::IsInfinity($d)) { return '' }
    ([math]::Round($d, $Digits)).ToString($Inv)
}

function Format-When($Date, [string]$Pattern = 'yyyy-MM-dd HH:mm') {
    if ($Date -is [datetime]) { return $Date.ToString($Pattern) }
    ''
}

function Short($Text, [int]$Max = 300) {
    if (-not $Text) { return '' }
    $t = ([string]$Text -replace '\s+', ' ').Trim()
    if ($t.Length -gt $Max) { return $t.Substring(0, $Max) + '...' }
    $t
}

function Invoke-Safe([string]$What, [scriptblock]$Block) {
    $ErrorActionPreference = 'Stop'
    try { & $Block } catch { $Notes.Add(('{0}: {1}' -f $What, $_.Exception.Message)) }
}

function Invoke-Native([string]$Exe, [string[]]$ArgList, [string]$SaveAs) {
    $ErrorActionPreference = 'Continue'
    $out = @()
    try { $out = @(& $Exe @ArgList 2>&1 | ForEach-Object { "$_" }) }
    catch { $Notes.Add(('{0} {1}: {2}' -f $Exe, ($ArgList -join ' '), $_.Exception.Message)) }
    if ($SaveAs) { $out | Out-File -FilePath (Join-Path $Run $SaveAs) -Encoding UTF8 -Width 500 }
    $out
}

function Save-Csv($Data, [string]$Name) {
    $arr = @($Data | Where-Object { $null -ne $_ })
    if ($arr.Count) { $arr | Export-Csv -Path (Join-Path $Run $Name) -NoTypeInformation -Encoding UTF8 }
}

function Save-Text([string]$Name, $Lines) {
    $Lines | Out-File -FilePath (Join-Path $Run $Name) -Encoding UTF8 -Width 500
}

# ------------------------------------------------------------------ 1. system
Step 'Відомості про систему'
$cs   = Invoke-Safe 'Win32_ComputerSystem' { Get-CimInstance Win32_ComputerSystem }
$csp  = Invoke-Safe 'Win32_ComputerSystemProduct' { Get-CimInstance Win32_ComputerSystemProduct }
$bios = Invoke-Safe 'Win32_BIOS' { Get-CimInstance Win32_BIOS }
$os   = Invoke-Safe 'Win32_OperatingSystem' { Get-CimInstance Win32_OperatingSystem }
$cpus = @(Invoke-Safe 'Win32_Processor' { Get-CimInstance Win32_Processor })
$rams = @(Invoke-Safe 'Win32_PhysicalMemory' { Get-CimInstance Win32_PhysicalMemory })
# Driver inventory straight from the registry: Win32_PnPSignedDriver / Win32_VideoController
# can take close to a minute each on hybrid-GPU laptops.
$Drivers = @(Invoke-Safe 'Список драйверів' {
    foreach ($cls in Get-ChildItem 'HKLM:\SYSTEM\CurrentControlSet\Control\Class' -ErrorAction SilentlyContinue) {
        $clsName = (Get-ItemProperty -Path $cls.PSPath -Name Class -ErrorAction SilentlyContinue).Class
        foreach ($inst in Get-ChildItem $cls.PSPath -ErrorAction SilentlyContinue | Where-Object { $_.PSChildName -match '^\d{4}$' }) {
            $p = Get-ItemProperty -Path $inst.PSPath -ErrorAction SilentlyContinue
            if (-not $p.DriverDesc) { continue }
            [pscustomobject]@{ DeviceClass = $clsName; DeviceName = $p.DriverDesc; Manufacturer = $p.ProviderName; DriverVersion = $p.DriverVersion; DriverDate = $p.DriverDate; InfName = $p.InfPath }
        }
    }
} | Sort-Object DeviceClass, DeviceName, DriverVersion -Unique)
$gpus = @($Drivers | Where-Object { $_.DeviceClass -eq 'Display' })
$cv   = Invoke-Safe 'CurrentVersion' { Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' }
$hib  = Invoke-Safe 'HiberbootEnabled' { (Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager\Power').HiberbootEnabled }
$NLogical = [Environment]::ProcessorCount
$RamGB = if ($cs) { [math]::Round($cs.TotalPhysicalMemory / 1GB, 1) } else { 0 }
$IsIntel = [bool]($cpus | Where-Object { $_.Manufacturer -match 'Intel' })
$Uptime = if ($os) { (Get-Date) - $os.LastBootUpTime } else { $null }
$UptimeText = if ($Uptime) { '{0} дн {1} год {2} хв' -f $Uptime.Days, $Uptime.Hours, $Uptime.Minutes } else { '' }
$FastStartup = if ($hib -eq 1) { 'увімкнено («Завершити роботу» не перезапускає ядро Windows, це робить лише «Перезавантажити»)' } elseif ($null -ne $hib) { 'вимкнено' } else { 'н/д' }

# Smart App Control (Windows 11): 0 off, 1 on, 2 evaluation. When on, Windows blocks unsigned programs and libraries.
$SacState = $null
try { $SacState = (Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Control\CI\Policy' -ErrorAction Stop).VerifiedAndReputablePolicyState } catch { }
$SacText = switch ("$SacState") { '0' { 'вимкнено' } '1' { 'увімкнено (блокує непідписані програми)' } '2' { 'режим оцінювання' } default { 'невідомо' } }
$Sys = [ordered]@{
    'Компʼютер'    = $env:COMPUTERNAME
    'Модель'       = ('{0} {1} ({2})' -f $cs.Manufacturer, $csp.Version, $cs.Model).Trim()
    'BIOS'         = ('{0}, від {1}' -f $bios.SMBIOSBIOSVersion, (Format-When $bios.ReleaseDate 'yyyy-MM-dd'))
    'Процесор'     = ($cpus | ForEach-Object { '{0} - ядер {1}, потоків {2}, базова частота {3} МГц' -f ([string]$_.Name).Trim(), $_.NumberOfCores, $_.NumberOfLogicalProcessors, $_.MaxClockSpeed }) -join '; '
    'Памʼять'      = ('{0} ГБ: {1}' -f $RamGB, (($rams | ForEach-Object { '{0} ГБ {1} МГц [{2}]' -f [math]::Round($_.Capacity / 1GB), $_.ConfiguredClockSpeed, $_.DeviceLocator }) -join ', '))
    'Відеоядро'    = ($gpus | ForEach-Object { '{0} (драйвер {1}, {2})' -f $_.DeviceName, $_.DriverVersion, $_.DriverDate }) -join '; '
    'Windows'      = ('{0} {1} (збірка {2}.{3})' -f $os.Caption, $cv.DisplayVersion, $os.BuildNumber, $cv.UBR)
    'Windows встановлено' = Format-When $os.InstallDate 'yyyy-MM-dd'
    'Останнє ввімкнення' = Format-When $os.LastBootUpTime
    'Без перезапуску' = $UptimeText
    'Швидкий запуск' = $FastStartup
    'Права адміністратора' = $(if ($IsAdmin) { 'так' } else { 'ні' })
    'Smart App Control' = $SacText
    'Параметри'    = 'Minutes={0} IntervalSec={1} EventDays={2}' -f $Minutes, $IntervalSec, $EventDays
}
$SysLines = @($Sys.GetEnumerator() | ForEach-Object { '{0,-21}: {1}' -f $_.Key, $_.Value })
if ($SacState -eq 1) { $Notes.Add('Smart App Control увімкнено: Windows не дає запускати непідписані програми. smartctl і бібліотека датчиків LibreHardwareMonitor не підписані, тож SMART-деталей і справжньої температури може не бути.') }
Save-Text 'system.txt' $SysLines

# ------------------------------------------------------------------ 2. power settings
Step 'Налаштування живлення'
$null = Invoke-Native 'powercfg' @('/list') 'power_plans.txt'
$null = Invoke-Native 'powercfg' @('/qh', 'SCHEME_CURRENT', 'SUB_PROCESSOR') 'power_processor_settings.txt'
$null = Invoke-Native 'powercfg' @('/a') 'power_sleep_states.txt'
if ($IsAdmin) { $null = Invoke-Native 'powercfg' @('/requests') 'power_requests.txt' }
$ActiveScheme = ((Invoke-Native 'powercfg' @('/getactivescheme')) -join ' ').Trim()

# AC/DC index of one processor setting; the last two hex numbers of the output are AC then DC.
function Get-PowerIndex([string]$Setting) {
    $txt = (Invoke-Native 'powercfg' @('/qh', 'SCHEME_CURRENT', 'SUB_PROCESSOR', $Setting)) -join "`n"
    $m = [regex]::Matches($txt, '0x([0-9a-fA-F]{8})')
    if ($m.Count -ge 2) {
        [pscustomobject]@{
            AC = [Convert]::ToInt32($m[$m.Count - 2].Groups[1].Value, 16)
            DC = [Convert]::ToInt32($m[$m.Count - 1].Groups[1].Value, 16)
        }
    }
}
$Pw = [ordered]@{}
foreach ($s in 'PROCTHROTTLEMIN', 'PROCTHROTTLEMAX', 'PERFBOOSTMODE', 'SYSCOOLPOL', 'PERFEPP') { $Pw[$s] = Get-PowerIndex $s }
$BoostNames = @{ 0 = 'вимкнено'; 1 = 'увімкнено'; 2 = 'агресивний'; 3 = 'ефективний'; 4 = 'ефективний агресивний'; 5 = 'агресивний до гарантованої частоти'; 6 = 'ефективний агресивний до гарантованої частоти' }
$CoolNames = @{ 0 = 'пасивна (спершу знижує частоту процесора)'; 1 = 'активна (спершу вентилятор)' }
$Overlay = Invoke-Safe 'Режим живлення (реєстр)' { Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Control\Power\User\PowerSchemes' }
$OverlayNames = @{
    '961cc777-2547-4f9d-8174-7d86181b8a7a' = 'найкраща енергоефективність'
    '00000000-0000-0000-0000-000000000000' = 'збалансований'
    'ded574b5-45a0-4f42-8737-46345c09c238' = 'найкраща продуктивність'
}
function Get-OverlayName($Guid) {
    if (-not $Guid) { return 'н/д' }
    $k = ([string]$Guid).ToLower()
    if ($OverlayNames.ContainsKey($k)) { return $OverlayNames[$k] }
    $k
}
function Format-AcDc($V, $Map, [string]$Unit = '') {
    if (-not $V) { return 'н/д' }
    $parts = foreach ($x in $V.AC, $V.DC) { if ($Map -and $Map.ContainsKey($x)) { $Map[$x] } else { "$x$Unit" } }
    'від мережі {0} | від батареї {1}' -f $parts[0], $parts[1]
}
$PowerLines = @(
    "Схема живлення         : $ActiveScheme"
    "Режим живлення         : від мережі $(Get-OverlayName $Overlay.ActiveOverlayAcPowerScheme) | від батареї $(Get-OverlayName $Overlay.ActiveOverlayDcPowerScheme)"
    "Мін. стан процесора    : $(Format-AcDc $Pw.PROCTHROTTLEMIN $null '%')"
    "Макс. стан процесора   : $(Format-AcDc $Pw.PROCTHROTTLEMAX $null '%')"
    "Режим турбо            : $(Format-AcDc $Pw.PERFBOOSTMODE $BoostNames)"
    "Політика охолодження   : $(Format-AcDc $Pw.SYSCOOLPOL $CoolNames)"
    "Енергія/продуктивність : $(Format-AcDc $Pw.PERFEPP $null '%')  (0 = максимум продуктивності, 100 = максимум економії)"
)
Save-Text 'power.txt' $PowerLines

# ------------------------------------------------------------------ 3. storage
Step 'Диски'
$Disks = @(Invoke-Safe 'Get-PhysicalDisk' {
    Get-PhysicalDisk -ErrorAction Stop | Select-Object DeviceId, FriendlyName, MediaType, BusType, HealthStatus, OperationalStatus, @{ n = 'SizeGB'; e = { [int]($_.Size / 1GB) } }
})
$DiskRel = @(Invoke-Safe 'Get-StorageReliabilityCounter' {
    Get-PhysicalDisk -ErrorAction Stop | Get-StorageReliabilityCounter -ErrorAction Stop |
        Select-Object DeviceId, Temperature, TemperatureMax, Wear, ReadErrorsTotal, ReadErrorsUncorrected, WriteErrorsTotal, WriteErrorsUncorrected, PowerOnHours, StartStopCycleCount
})
$Vols = @(Invoke-Safe 'Get-Volume' {
    Get-Volume -ErrorAction Stop | Where-Object { $_.DriveLetter } |
        Select-Object DriveLetter, FileSystemLabel, FileSystem, DriveType, HealthStatus, @{ n = 'SizeGB'; e = { [int]($_.Size / 1GB) } }, @{ n = 'FreeGB'; e = { [int]($_.SizeRemaining / 1GB) } }
})
$PageFile = @(Invoke-Safe 'Win32_PageFileUsage' { Get-CimInstance Win32_PageFileUsage | Select-Object Name, AllocatedBaseSize, CurrentUsage, PeakUsage })

# smartctl (smartmontools 7.5, GPL-2.0, tools\smartctl.exe) reads the drive's own health log:
# the numbers CrystalDiskInfo shows. NVMe drives answer even without admin rights.
$SmartExe = if ($PSScriptRoot) { Join-Path $PSScriptRoot 'tools\smartctl.exe' } else { '' }
$Smart = New-Object System.Collections.Generic.List[object]
$SmartTempDevs = New-Object System.Collections.Generic.List[object]   # internal drives whose temperature is sampled
if ($SmartExe -and (Test-Path -LiteralPath $SmartExe)) {
    Invoke-Safe 'smartctl' {
        $ErrorActionPreference = 'Continue'   # PS 5.1 turns native stderr into terminating errors under Stop
        $scan = (& $SmartExe --scan-open -j 2>$null) -join "`n" | ConvertFrom-Json -ErrorAction Stop
        $n = 0
        foreach ($dev in @($scan.devices)) {
            if (-not $dev.name -or $dev.open_error) { continue }
            $n++
            $raw = (& $SmartExe -x -j -d $dev.type $dev.name 2>$null) -join "`n"
            [IO.File]::WriteAllText((Join-Path $Run ('smart_{0}.json' -f $n)), $raw)
            try { $o = $raw | ConvertFrom-Json -ErrorAction Stop }
            catch { $Notes.Add(('smartctl {0}: {1}' -f $dev.name, $_.Exception.Message)); continue }
            $h = $o.nvme_smart_health_information_log
            $attr = @{}
            foreach ($a in @($o.ata_smart_attributes.table)) { if ($a) { $attr[[int]$a.id] = [double]$a.raw.value } }
            $media = ''
            if ($h) { $media = 'SSD' } elseif ($null -ne $o.rotation_rate) { $media = if ([double]$o.rotation_rate -gt 0) { 'HDD' } else { 'SSD' } }
            elseif ($SharedOk) { $media = Get-DriveMedia ([string]$dev.name) ([string]$o.model_name) (Get-DiskInventory) }
            $used = $o.endurance_used.current_percent
            if ($null -eq $used -and $h) { $used = $h.percentage_used }
            $written = $null
            if ($h -and $null -ne $h.data_units_written) { $written = [double]$h.data_units_written * 512000 / 1e12 }
            $Smart.Add([pscustomobject]@{
                Device          = ('{0} ({1})' -f $dev.name, $dev.type)
                Model           = $o.model_name
                Protocol        = $o.device.protocol
                Media           = $media
                Passed          = $o.smart_status.passed
                TempC           = $o.temperature.current
                TempWarnC       = $o.temperature.op_limit_max
                PowerOnHours    = $o.power_on_time.hours
                PowerCycles     = $o.power_cycle_count
                UsedPct         = $used
                SparePct        = $o.spare_available.current_percent
                SpareThreshPct  = $o.spare_available.threshold_percent
                CriticalWarning = $h.critical_warning
                MediaErrors     = $h.media_errors
                ErrLogEntries   = $h.num_err_log_entries
                UnsafeShutdowns = $h.unsafe_shutdowns
                WarnTempMin     = $h.warning_temp_time
                CritTempMin     = $h.critical_comp_time
                WrittenTB       = Num $written 1
                Reallocated     = $attr[5]
                Pending         = $attr[197]
                Uncorrectable   = $attr[198]
                ReadFailures    = $attr[187]
                CrcErrors       = $attr[199]
                Messages        = (@($o.smartctl.messages) | Where-Object { $_ } | ForEach-Object { $_.string }) -join ' | '
            })
            if ($media -ne 'HDD' -and ("$($o.device.protocol)" -eq 'NVMe' -or "$($dev.type)" -eq 'ata')) { $SmartTempDevs.Add($dev) }
        }
        if (-not $n) { $Notes.Add('smartctl не зміг відкрити жоден диск' + $(if (-not $IsAdmin) { ' (немає прав адміністратора)' } else { '' })) }
    }
} else { $Notes.Add('tools\smartctl.exe немає поруч зі скриптом: без даних SMART') }
Save-Csv $Smart 'smart_summary.csv'
Save-Csv $Disks 'disks.csv'
Save-Csv $DiskRel 'disk_health.csv'
Save-Csv $Vols 'volumes.csv'
Save-Csv $PageFile 'pagefile.csv'

# ------------------------------------------------------------------ 4. battery, thermal zones, displays
Step 'Батарея, температурні зони, монітори'
$HasBattery = [bool](Invoke-Safe 'Win32_Battery' { Get-CimInstance Win32_Battery })
$BattDesign = $null; $BattFull = $null; $BattCycles = $null
if ($HasBattery) {
    $null = Invoke-Native 'powercfg' @('/batteryreport', '/output', (Join-Path $Run 'battery-report.html'))
    $BattDesign = Invoke-Safe 'BatteryStaticData' { (Get-CimInstance -Namespace root\wmi -ClassName BatteryStaticData | Select-Object -First 1).DesignedCapacity }
    $BattFull   = Invoke-Safe 'BatteryFullChargedCapacity' { (Get-CimInstance -Namespace root\wmi -ClassName BatteryFullChargedCapacity | Select-Object -First 1).FullChargedCapacity }
    $BattCycles = Invoke-Safe 'BatteryCycleCount' { (Get-CimInstance -Namespace root\wmi -ClassName BatteryCycleCount | Select-Object -First 1).CycleCount }
    if ($SharedOk -and -not ($BattDesign -and $BattFull)) {   # WMI does not give the factory capacity everywhere
        $bh = @(Get-BatteryHealth)[0]
        if ($bh) { $BattDesign = $bh.DesignWh * 1000; $BattFull = $bh.FullWh * 1000; if (-not $BattCycles) { $BattCycles = $bh.Cycles } }
    }
}

function ConvertFrom-DeciKelvin($V) { if ($V -and $V -gt 0) { Num ($V / 10 - 273.15) 1 } else { '' } }
$TzStatic = @(Invoke-Safe 'MSAcpi_ThermalZoneTemperature' {
    Get-CimInstance -Namespace root\wmi -ClassName MSAcpi_ThermalZoneTemperature | ForEach-Object {
        [pscustomobject]@{
            Zone          = $_.InstanceName
            CurrentC      = ConvertFrom-DeciKelvin $_.CurrentTemperature
            PassiveTripC  = ConvertFrom-DeciKelvin $_.PassiveTripPoint
            CriticalTripC = ConvertFrom-DeciKelvin $_.CriticalTripPoint
            ActiveTripsC  = (@($_.ActiveTripPoint) | Where-Object { $_ -gt 0 } | ForEach-Object { ConvertFrom-DeciKelvin $_ }) -join ' '
        }
    }
})
Save-Csv $TzStatic 'thermal_zones.csv'

$Displays = @(Invoke-Safe 'WmiMonitor' {
    $names = @{}
    foreach ($mon in Get-CimInstance -Namespace root\wmi -ClassName WmiMonitorID) {
        $names[$mon.InstanceName] = (@($mon.UserFriendlyName) | Where-Object { $_ -ne 0 } | ForEach-Object { [char]$_ }) -join ''
    }
    foreach ($c in Get-CimInstance -Namespace root\wmi -ClassName WmiMonitorConnectionParams) {
        $v = [int64]$c.VideoOutputTechnology
        $kind = switch ($v) {
            2147483648 { 'вбудований' }
            11 { 'вбудований (eDP)' }
            6  { 'вбудований (LVDS)' }
            13 { 'вбудований (UDI)' }
            10 { 'DisplayPort / USB-C' }
            5  { 'HDMI' }
            4  { 'DVI' }
            0  { 'VGA' }
            15 { 'Miracast' }
            16 { 'док-станція / DisplayLink' }
            17 { 'віртуальний' }
            default { "тип $v" }
        }
        [pscustomobject]@{ Monitor = $names[$c.InstanceName]; Connection = $kind; Active = $c.Active }
    }
})
Save-Csv $Displays 'displays.csv'

# ------------------------------------------------------------------ 5. software
Step 'Процеси, служби, автозапуск, завдання планувальника, встановлені програми'
$VerCache = @{}
function Get-Company([string]$Path) {
    if (-not $Path) { return '' }
    if (-not $VerCache.ContainsKey($Path)) {
        $c = ''
        try { $c = [Diagnostics.FileVersionInfo]::GetVersionInfo($Path).CompanyName } catch { }
        $VerCache[$Path] = [string]$c
    }
    $VerCache[$Path]
}

$ProcSnap = @(Invoke-Safe 'Win32_Process' {
    Get-CimInstance Win32_Process -Property ProcessId, ParentProcessId, Name, ExecutablePath, CreationDate, KernelModeTime, UserModeTime, WorkingSetSize, PrivatePageCount, HandleCount, ThreadCount |
        ForEach-Object {
            [pscustomobject]@{
                Name         = $_.Name
                Pid          = $_.ProcessId
                ParentPid    = $_.ParentProcessId
                CpuSecTotal  = [int](([double]$_.KernelModeTime + [double]$_.UserModeTime) / 1e7)
                WorkingSetMB = [int]($_.WorkingSetSize / 1MB)
                PrivateMB    = [int]($_.PrivatePageCount / 1MB)
                Handles      = $_.HandleCount
                Threads      = $_.ThreadCount
                Started      = Format-When $_.CreationDate 'yyyy-MM-dd HH:mm:ss'
                Company      = Get-Company $_.ExecutablePath
                Path         = $_.ExecutablePath
            }
        } | Sort-Object CpuSecTotal -Descending
})
Save-Csv $ProcSnap 'processes_at_start.csv'
$InfoByName = @{}   # "chrome" -> "Google LLC | C:\...\chrome.exe"
foreach ($p in $ProcSnap) {
    $k = ([string]$p.Name -replace '\.exe$', '').ToLower()
    if ($p.Path -and -not $InfoByName.ContainsKey($k)) { $InfoByName[$k] = ('{0} | {1}' -f $p.Company, $p.Path).Trim(' |') }
}

$Services = @(Invoke-Safe 'Win32_Service' { Get-CimInstance Win32_Service | Select-Object Name, DisplayName, State, StartMode, ProcessId, PathName | Sort-Object State, Name })
Save-Csv $Services 'services.csv'
$SvcByPid = @{}
foreach ($s in $Services) {
    if ($s.State -ne 'Running' -or -not $s.ProcessId) { continue }
    $k = [int]$s.ProcessId
    if ($SvcByPid.ContainsKey($k)) { $SvcByPid[$k] += $s.Name } else { $SvcByPid[$k] = @($s.Name) }
}

$Startup = @(Invoke-Safe 'Win32_StartupCommand' { Get-CimInstance Win32_StartupCommand | Select-Object Name, Command, Location, User })
Save-Csv $Startup 'startup.csv'

$Tasks = @(Invoke-Safe 'Get-ScheduledTask' {
    Get-ScheduledTask -ErrorAction Stop | Where-Object { $_.TaskPath -notlike '\Microsoft\*' } | ForEach-Object {
        $t = $_
        $i = $null
        try { $i = $t | Get-ScheduledTaskInfo -ErrorAction Stop } catch { }
        $trig = foreach ($tr in @($t.Triggers)) {
            if (-not $tr) { continue }
            $n = $tr.CimClass.CimClassName -replace '^MSFT_Task', '' -replace 'Trigger$', ''
            if ($tr.Repetition -and $tr.Repetition.Interval) { $n += ' кожні ' + $tr.Repetition.Interval }
            $n
        }
        $last = ''; $next = ''; $res = ''
        if ($i) { $last = Format-When $i.LastRunTime; $next = Format-When $i.NextRunTime; $res = '0x{0:X}' -f $i.LastTaskResult }
        [pscustomobject]@{
            Task       = $t.TaskPath + $t.TaskName
            State      = [string]$t.State
            Author     = $t.Author
            Triggers   = @($trig) -join ', '
            Actions    = (@($t.Actions) | ForEach-Object { ('{0} {1}' -f $_.Execute, $_.Arguments).Trim() }) -join ' | '
            LastRun    = $last
            NextRun    = $next
            LastResult = $res
        }
    }
})
Save-Csv $Tasks 'scheduled_tasks.csv'

$Apps = @(Invoke-Safe 'Встановлені програми' {
    $keys = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*',
            'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*',
            'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*'
    Get-ItemProperty -Path $keys -ErrorAction SilentlyContinue |
        Where-Object { $_.DisplayName -and $_.SystemComponent -ne 1 } |
        Select-Object DisplayName, DisplayVersion, Publisher, InstallDate |
        Sort-Object DisplayName -Unique
})
Save-Csv $Apps 'installed_programs.csv'

$Mp = Invoke-Safe 'Get-MpComputerStatus' {
    Get-MpComputerStatus -ErrorAction Stop | Select-Object AMRunningMode, AntivirusEnabled, RealTimeProtectionEnabled, IsTamperProtected, QuickScanAge, FullScanAge, QuickScanEndTime, FullScanEndTime, AntivirusSignatureAge
}
$MpPref = Invoke-Safe 'Get-MpPreference' {
    Get-MpPreference -ErrorAction Stop | Select-Object ScanAvgCPULoadFactor, EnableLowCpuPriority, ScanOnlyIfIdleEnabled, DisableCpuThrottleOnIdleScans, ScanScheduleDay, ScanScheduleTime, ScanScheduleQuickScanTime
}
$Av = @(Invoke-Safe 'SecurityCenter2' { Get-CimInstance -Namespace root\SecurityCenter2 -ClassName AntiVirusProduct | Select-Object displayName, productState, pathToSignedReportingExe })
Save-Text 'security.txt' @(
    '--- Зареєстровані антивіруси (SecurityCenter2) ---'
    ($Av | Format-Table -AutoSize | Out-String -Width 300)
    '--- Стан Microsoft Defender ---'
    ($Mp | Format-List | Out-String -Width 300)
    '--- Налаштування перевірок Microsoft Defender ---'
    ($MpPref | Format-List | Out-String -Width 300)
)

Step 'Драйвери й пристрої'
Save-Csv $Drivers 'drivers.csv'
# Devices with a problem code. pnputil labels are localized, so take the value after the
# instance ID line ("XXX\...") and the line right after it (device description).
$pnpOut = @(Invoke-Native 'pnputil' @('/enum-devices', '/problem') 'problem_devices.txt')
$BadDevices = @(for ($i = 0; $i -lt $pnpOut.Count; $i++) {
    if ($pnpOut[$i] -match '^\S[^:]*:\s+[\w&.-]+\\\S+') {
        $desc = if ($i + 1 -lt $pnpOut.Count) { ($pnpOut[$i + 1] -replace '^[^:]*:\s*', '').Trim() } else { '' }
        [pscustomobject]@{ Name = $desc; Instance = ($pnpOut[$i] -replace '^[^:]*:\s*', '').Trim() }
    }
})
$ThermalDrivers = @($Drivers | Where-Object { $_.DeviceName -match 'Dynamic Tuning|DPTF|Innovation Platform|Thermal|Platform Framework|Power Management|PMF|Management Engine Interface|PPM Provisioning|MicroPEP|(Lenovo|HP|Hewlett|ASUS|Acer).*(Power|Thermal|Fan|System Control)|System Control Interface|ATK Package|Quick Access' })

# ------------------------------------------------------------------ 6. event logs
Step "Журнали подій (останні $EventDays дн.)"
$Since = (Get-Date).AddDays(-$EventDays)
function Get-Events([hashtable]$Filter, [int]$Max = 2000) {
    try { Get-WinEvent -FilterHashtable $Filter -MaxEvents $Max -ErrorAction Stop } catch { }
}
$EvKpp     = @(Get-Events @{ LogName = 'System'; ProviderName = 'Microsoft-Windows-Kernel-Processor-Power'; StartTime = $Since })
$EvWhea    = @(Get-Events @{ LogName = 'System'; ProviderName = 'Microsoft-Windows-WHEA-Logger'; StartTime = $Since })
$WheaGroups = @(); $WheaCount = $EvWhea.Count
if ($SharedOk) { $WheaGroups = @(Get-WheaGroups $EvWhea | Where-Object { $_ }); $WheaCount = [int]($WheaGroups | Measure-Object Count -Sum).Sum }
# Errors of the graphics driver. A driver that fails writes them by the thousand, also under the numbers of the disk
# events (153, 13): they are read apart, so that they do not push the shutdowns and disk errors out of the list below.
$EvGpu     = @(foreach ($p in 'nvlddmkm', 'amdkmdag', 'amdwddmg', 'amdkmdap', 'igfx', 'igfxn', 'igfxnd') { Get-Events @{ LogName = 'System'; ProviderName = $p; Level = 1, 2, 3; StartTime = $Since } 5000 })
$EvSys     = @(Get-Events @{ LogName = 'System'; Id = 41, 6008, 1074, 1001, 4101, 2004; StartTime = $Since } 3000) +
    @(Get-Events @{ LogName = 'System'; ProviderName = 'Microsoft-Windows-Kernel-General'; Id = 12, 13; StartTime = $Since } 1000) +
    @(Get-Events @{ LogName = 'System'; Id = 129, 153, 7, 11, 51; StartTime = $Since } 8000 | Where-Object { $_.ProviderName -notmatch '^(nvlddmkm|amd(kmdag|wddmg|kmdap)|igfxn?d?)$' })
# Only the real crash/hang records: other providers use the same ids for unrelated text (".NET Runtime" 1000 is
# Windows' own telemetry, several lines long). Apart as well: one program can crash a thousand times a day.
$EvApp     = @(Get-Events @{ LogName = 'Application'; ProviderName = 'Application Error'; Id = 1000; StartTime = $Since } 5000) +
    @(Get-Events @{ LogName = 'Application'; ProviderName = 'Application Hang'; Id = 1002; StartTime = $Since })
$EvWer     = @(Get-Events @{ LogName = 'Application'; ProviderName = 'Windows Error Reporting'; Id = 1001; StartTime = $Since } 500)
$EvThermal = @(Get-Events @{ LogName = 'Microsoft-Windows-Kernel-Power/Thermal-Operational'; StartTime = $Since })
$EvPerf    = @(Get-Events @{ LogName = 'Microsoft-Windows-Diagnostics-Performance/Operational'; StartTime = $Since } 500)
# Windows Memory Diagnostic writes its result at the first logon after the test (any date, not only the last N days).
$EvMemDiag = @(Get-Events @{ LogName = 'System'; ProviderName = 'Microsoft-Windows-MemoryDiagnostics-Results' } 5)

# the newest 300 driver errors and crashes are enough here; the totals are in the files with "grouped"
$KeyEvents = @($EvKpp + $EvWhea + $EvSys + @($EvApp | Where-Object { $_.Id -eq 1000 } | Select-Object -First 300) + @($EvApp | Where-Object { $_.Id -eq 1002 }) + @($EvGpu | Select-Object -First 300) + $EvWer + $EvThermal + $EvPerf) | Where-Object { $_ } | Sort-Object TimeCreated | ForEach-Object {
    [pscustomobject]@{
        Time     = Format-When $_.TimeCreated 'yyyy-MM-dd HH:mm:ss'
        Log      = $_.LogName
        Provider = $_.ProviderName
        Id       = $_.Id
        Level    = $_.LevelDisplayName
        Data     = Short ((@($_.Properties) | ForEach-Object { $_.Value }) -join ' ; ') 300
        Message  = Short $_.Message 400
    }
}
Save-Csv $KeyEvents 'events_key.csv'

function Group-EventList($Events) {
    @($Events) | Where-Object { $_ } | Group-Object { '{0}|{1}' -f $_.ProviderName, $_.Id } | ForEach-Object {
        $g = @($_.Group | Sort-Object TimeCreated)
        [pscustomobject]@{
            Log      = $g[0].LogName
            Provider = $g[0].ProviderName
            Id       = $g[0].Id
            Level    = $g[0].LevelDisplayName
            Count    = $_.Count
            First    = Format-When $g[0].TimeCreated
            Last     = Format-When $g[-1].TimeCreated
            Sample   = Short $g[-1].Message 300
        }
    } | Sort-Object Count -Descending
}
# one service that fails all the time writes thousands a day: with a small limit the list would hold that day only
$SysWarn = @(Get-Events @{ LogName = 'System'; Level = 1, 2, 3; StartTime = $Since } 20000)
$AppErr  = @(Get-Events @{ LogName = 'Application'; Level = 1, 2; StartTime = $Since } 20000)
foreach ($x in @('System', $SysWarn), @('Application', $AppErr)) { if (@($x[1]).Count -ge 20000) { $Notes.Add(('Журнал {0}: помилок понад 20000, у списку лише новіші за {1}' -f $x[0], (Format-When $x[1][-1].TimeCreated))) } }
Save-Csv (Group-EventList $SysWarn) 'events_system_grouped.csv'
Save-Csv (Group-EventList $AppErr) 'events_application_grouped.csv'
Save-Csv (Group-EventList ($EvThermal + $EvPerf)) 'events_thermal_perf_grouped.csv'

# ------------------------------------------------------------------ 6b. activation, activators, malware / miner indicators
Step 'Активація, сліди активаторів, ознаки шкідливого ПЗ і майнерів'
$Sec = New-Object System.Collections.Generic.List[object]
$SecKeys = @{}
# Number of the list of security checks, written to summary.txt. The comparison with an earlier run must not call
# something "new" only because the older version did not look for it: name the new categories in $SecNewIn.
$SecRev = 3
$SecNewIn = @{
    2 = @('Заборона запуску', 'Закрита папка', 'Блокування антивіруса', 'Прихована програма', 'Чужий доступ', 'Обмеження Windows', 'Не встановилося')
    3 = @('Енергія програм', 'Розширення браузера')
}
# Severity: high = looks malicious / miner, activator = traces of a piracy activator,
# review = unusual, check by hand, info = context.
function Add-Sec([string]$Severity, [string]$Category, [string]$Item, [string]$Detail) {
    $k = '{0}|{1}' -f $Category, $Item
    if ($SecKeys.ContainsKey($k)) { return }
    $SecKeys[$k] = 1
    $Sec.Add([pscustomobject]@{ Severity = $Severity; Category = $Category; Item = $Item; Detail = (Short $Detail 600) })
}
$ActRx = '(^|[^a-z])kms|autokms|kmspico|autopico|aact|secoh-qad|sppextcomobj(hook|patcher)|activation-renewal|activation-run_once|ratiborus|hwidgen|re-?loader|removewat|chew-?wga|massgrave|tsforge|activated\.win'
$MinerRx = 'xmrig|xmr-stak|nbminer|t-rex|phoenixminer|lolminer|gminer|nanominer|cpuminer|minerd|ccminer|srbminer|teamredminer|ethminer|nicehash|excavator|claymore|wildrig|winring0|coinminer'
$MinerCmdRx = 'stratum\+(tcp|ssl|tls)|--donate-level|--cpu-max-threads|--max-cpu-usage|randomx|\brx/0\b|--algo[ =]|\s-a\s+(rx|cn|kawpow|ethash|etchash|autolykos)|--coin[ =]'
$PoolRx = 'xmr|monero|nanopool|minexmr|supportxmr|2miners|hashvault|c3pool|moneroocean|herominers|f2pool|nicehash|ethermine|unmineable|minergate|kryptex|zpool|zergpool|crypto-pool|dwarfpool'
$ScriptHostRx = '^(powershell|pwsh|cmd|wscript|cscript|mshta|rundll32|regsvr32|bitsadmin|certutil|forfiles)(\.exe)?$'
$RiskyArgRx = '-enc|-e\s+[a-z0-9+/=]{20}|frombase64|downloadstring|downloadfile|invoke-webrequest|\biwr\b|\birm\b|\biex\b|invoke-expression|https?://|-w(indowstyle)?\s+h|\bhidden\b|\\appdata\\|\\temp\\|\\programdata\\|\\users\\public\\|javascript:|vbscript:'
$UserWritableRx = '\\AppData\\|\\Temp\\|^[A-Z]:\\ProgramData\\|\\Users\\Public\\|\\Downloads\\|\\Desktop\\|^[A-Z]:\\[^\\]+$|\\\$Recycle'
$UserSids = @(Get-ChildItem 'Registry::HKEY_USERS' -ErrorAction SilentlyContinue | Where-Object { $_.PSChildName -match '^S-1-5-21-[\d-]+$' } | ForEach-Object { $_.PSChildName })
$UserDirs = @(Get-ChildItem "$env:SystemDrive\Users" -Directory -Force -ErrorAction SilentlyContinue | Where-Object { $_.Name -notmatch '^(All Users|Default User|Public)$' })

# "Proxyware": free VPNs and "earn money" apps that sell this laptop's internet connection to strangers as a
# residential proxy (Bright Data/Luminati SDK in Bright VPN and Hola, EarnApp, Honeygain, Pawns, PacketStream...).
$ProxyRx = 'bright ?vpn|bright ?data|brightdata|luminati|brd[-_ ]?sdk|lum[-_]sdk|earnapp|honeygain|pawns\.app|pawnsapp|iproyal pawns|packetstream|peer2profit|repocket|traffmonetizer|proxyrack|bitping|speedshare|hola ?vpn|hola_svc|hola better internet|salad technologies'
$ProxyText = 'продає інтернет-канал цього ноутбука іншим людям як «домашній проксі»: через вашу IP-адресу ходить чужий трафік, ноутбук витрачає мережу й процесор. Якщо її не ставили свідомо, видаліть: Параметри → Програми.'
function Get-RiskClass([string]$Text) {
    if ($Text -match $MinerRx -or $Text -match 'stratum\+') { return 'high' }
    if ($Text -match $ActRx) { return 'activator' }
    'review'
}

foreach ($a in $Apps) {
    if ("$($a.DisplayName) $($a.Publisher)" -match $ProxyRx) { Add-Sec 'high' 'Продаж інтернет-каналу' ([string]$a.DisplayName) ('Встановлена програма {0} {1} ({2}) {3}' -f $a.DisplayName, $a.DisplayVersion, $a.Publisher, $ProxyText) }
}
$ProxyDirs = @($env:ProgramFiles, ${env:ProgramFiles(x86)}, $env:ProgramData) + @($UserDirs | ForEach-Object { Join-Path $_.FullName 'AppData\Local\Programs' })
foreach ($pf in $ProxyDirs) {
    if (-not $pf -or -not (Test-Path -LiteralPath $pf)) { continue }
    foreach ($f in @(Get-ChildItem -LiteralPath $pf -Recurse -Depth 4 -File -ErrorAction SilentlyContinue | Where-Object { $_.Name -match '^(brd_sdk|lum_sdk|luminati|net_updater\d*\.exe)' } | Select-Object -First 5)) {
        Add-Sec 'high' 'Продаж інтернет-каналу' $f.FullName ('Бібліотека Bright Data/Luminati (проксі-SDK) у {0}: програма з нею {1}' -f $f.DirectoryName, $ProxyText)
    }
}
$SigCache = @{}
function Get-Sig([string]$Path) {
    if (-not $Path) { return $null }
    if ($SigCache.ContainsKey($Path)) { return $SigCache[$Path] }
    $r = [pscustomobject]@{ Status = 'Missing'; Signer = '' }
    if (Test-Path -LiteralPath $Path -PathType Leaf) {
        try {
            $s = Get-AuthenticodeSignature -LiteralPath $Path -ErrorAction Stop
            $r.Status = [string]$s.Status
            if ($s.SignerCertificate) { $r.Signer = $s.SignerCertificate.GetNameInfo([Security.Cryptography.X509Certificates.X509NameType]::SimpleName, $false) }
        } catch { $r.Status = 'Error' }
    }
    $SigCache[$Path] = $r
    $r
}

# The state of a signature in words.
function Get-SigText([string]$Status) {
    switch ($Status) {
        'Valid' { 'з дійсним підписом' }
        'NotSigned' { 'без підпису' }
        'Missing' { 'файлу вже немає' }
        'HashMismatch' { 'підпис не збігається: файл змінили після підписання' }
        'NotTrusted' { 'підписана, але підпису Windows не довіряє' }
        'Error' { 'підпис прочитати не вдалося' }
        default { "підпис не підтверджено: $Status" }
    }
}

# Executable from a command line: quoted path, path up to .exe, or a bare name from System32.
function Get-ExePath([string]$Command) {
    if (-not $Command) { return $null }
    $c = [Environment]::ExpandEnvironmentVariables($Command.Trim())
    if ($c -match '^"([^"]+)"') { $p = $Matches[1] }
    elseif ($c -match '^(.+?\.(exe|com|bat|cmd|dll|scr|ps1|vbs|js|msc|cpl))(?=\s|,|$)') { $p = $Matches[1] }
    else { $p = ($c -split '\s+')[0] }
    $p = $p -replace '^\\\?\?\\', '' -replace '^\\SystemRoot\\', ($env:windir + '\')
    if ($p -match '^(system32|syswow64)\\') { $p = Join-Path $env:windir $p }
    if ($p -notmatch '\\') {
        foreach ($cand in (Join-Path "$env:windir\System32" $p), (Join-Path "$env:windir\System32" "$p.exe"), (Join-Path $env:windir $p)) {
            if (Test-Path -LiteralPath $cand -PathType Leaf) { return $cand }
        }
    }
    $p
}

# An entry whose file is not there: harmless, usually left by a removed program. Without administrator rights the files
# of other users are not visible, and that is not the same.
function Get-LeftoverText([string]$Exe, [string]$Full) {
    if (-not $IsAdmin -and $Exe -match '^[A-Z]:\\Users\\' -and -not $Exe.StartsWith($env:USERPROFILE + '\', [StringComparison]::OrdinalIgnoreCase)) { return "файл іншого користувача, без прав адміністратора його не видно: $Full" }
    "запис лишився від видаленої програми, самого файлу вже немає: $Full"
}
# Signatures cost ~0.1 s each: checked for autoruns (-NeedSig) and for anything in user folders.
function Test-Command([string]$Category, [string]$Item, [string]$Command, [string]$Arguments = '', [switch]$NeedSig) {
    $full = ('{0} {1}' -f $Command, $Arguments).Trim()
    $exe = Get-ExePath $Command
    $leaf = if ($exe) { Split-Path $exe -Leaf } else { '' }
    $sig = if ($NeedSig -or $exe -match $UserWritableRx) { Get-Sig $exe } else { $null }
    if ("$Item $full" -match $MinerRx -or $full -match $MinerCmdRx) { Add-Sec 'high' $Category $Item "схоже на майнер: $full" }
    elseif ("$Item $full" -match $ActRx) { Add-Sec 'activator' $Category $Item $full }
    elseif ($leaf -match $ScriptHostRx -and $full -match $RiskyArgRx) { Add-Sec 'review' $Category $Item "інтерпретатор скриптів із підозрілими параметрами: $full" }
    elseif ($exe -and $exe -match $UserWritableRx -and $sig -and $sig.Status -eq 'Missing') { Add-Sec 'info' $Category $Item (Get-LeftoverText $exe $full) }
    elseif ($exe -and $exe -match $UserWritableRx -and $sig -and $sig.Status -ne 'Valid') { Add-Sec 'review' $Category $Item ('програма в папці користувача, {0}: {1}' -f (Get-SigText $sig.Status), $full) }
    [pscustomobject]@{
        Exe       = $exe
        Signature = if ($sig) { $sig.Status } else { '' }
        Signer    = if ($sig) { $sig.Signer } else { '' }
    }
}

# --- activation state
$WinAppId = '55c92734-d682-4d71-983e-d6ec3f16059f'
$GenericKeys = @{ '3V66T' = 'загальний ключ Pro'; '8HVX7' = 'загальний ключ Home' }
$LicStatus = @{ 0 = 'без ліцензії'; 1 = 'ліцензовано'; 2 = 'пробний період (OOB)'; 3 = 'пробний період (OOT)'; 4 = 'неоригінальна, пробний період'; 5 = 'сповіщення (не активовано)'; 6 = 'подовжений пробний період' }
$Lic = @(Invoke-Safe 'SoftwareLicensingProduct' {
    Get-CimInstance SoftwareLicensingProduct -Filter 'PartialProductKey IS NOT NULL' |
        Select-Object Name, Description, ApplicationID, ProductKeyChannel, PartialProductKey, LicenseStatus, GracePeriodRemaining,
            KeyManagementServiceMachine, KeyManagementServicePort, DiscoveredKeyManagementServiceMachineName
})
$Sls = Invoke-Safe 'SoftwareLicensingService' { Get-CimInstance SoftwareLicensingService }
$SppReg = Invoke-Safe 'Реєстр SPP' { Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\SoftwareProtectionPlatform' }
$OsppReg = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\OfficeSoftwareProtectionPlatform' -ErrorAction SilentlyContinue
$InDomain = [bool]$cs.PartOfDomain
$ActLines = New-Object System.Collections.Generic.List[string]
$ActLines.Add(('У домені       : {0} {1}' -f $(if ($InDomain) { 'так' } else { 'ні' }), $(if ($InDomain) { $cs.Domain } else { '(ключ KMS-клієнта поза доменом означає активатор)' })))
$oa3 = [string]$Sls.OA3xOriginalProductKey
$oa3Desc = if ($Sls.OA3xOriginalProductKeyDescription) { [string]$Sls.OA3xOriginalProductKeyDescription } else { 'немає' }
$ActLines.Add(('Ключ у BIOS    : {0}{1}' -f $oa3Desc, $(if ($oa3.Length -ge 5) { ', закінчується на ' + $oa3.Substring($oa3.Length - 5) } else { '' })))
foreach ($p in $Lic) {
    $kind = if ($p.ApplicationID -eq $WinAppId) { 'Windows' } else { 'Office' }
    $days = [math]::Round([double]$p.GracePeriodRemaining / 1440)
    $kms = @($p.KeyManagementServiceMachine, $p.DiscoveredKeyManagementServiceMachineName) | Where-Object { $_ } | Select-Object -First 1
    $st = $LicStatus[[int]$p.LicenseStatus]
    $ActLines.Add(('{0,-14} : {1} | {2} | ключ ...{3} | {4} | залишилось днів: {5}{6}' -f $kind, $p.Name, $p.Description, $p.PartialProductKey, $st, $days, $(if ($kms) { " | KMS-сервер $kms" } else { '' })))
    $item = "$kind - $($p.Name)"
    if ($p.Description -match 'KMSCLIENT') {
        if ($days -gt 3650) { Add-Sec 'activator' 'Активація' $item ('Ключ KMS-клієнта активовано аж до ~{0} року: це метод KMS38 (MAS).' -f (Get-Date).AddMinutes([double]$p.GracePeriodRemaining).Year) }
        elseif ($InDomain) { Add-Sec 'info' 'Активація' $item "Клієнт KMS у домені (сервер '$kms'): нормально для корпоративного KMS." }
        else { Add-Sec 'activator' 'Активація' $item "Ключ KMS-клієнта на ноутбуці поза доменом (сервер '$kms', залишилось $days дн.): це KMS-активатор (KMSAuto, KMSpico, KMS_VL_ALL, MAS Online KMS...)." }
    } elseif ($kind -eq 'Windows' -and $GenericKeys.ContainsKey([string]$p.PartialProductKey)) {
        Add-Sec 'info' 'Активація' $item ('{0} = цифрова ліцензія. Або законна (OEM, оновлення, куплена), або MAS HWID; ключ у BIOS вище показує, з чим ноутбук продавали.' -f $GenericKeys[[string]$p.PartialProductKey])
    }
    if ([int]$p.LicenseStatus -ne 1) { Add-Sec 'info' 'Активація' "$item - стан" "Не активовано: $st" }
}
foreach ($h in @($SppReg.KeyManagementServiceName, $OsppReg.KeyManagementServiceName) | Where-Object { $_ }) {
    Add-Sec $(if ($InDomain) { 'info' } else { 'activator' }) 'Активація' "KMS-сервер у реєстрі: $h" 'Задано KeyManagementServiceName (так активатори направляють Windows/Office на свій KMS-сервер).'
}
foreach ($l in @(Get-NetTCPConnection -State Listen -LocalPort 1688 -ErrorAction SilentlyContinue)) {
    Add-Sec 'activator' 'Активація' 'Емулятор KMS слухає порт 1688' ('процес {0} {1}' -f $l.OwningProcess, (Get-Process -Id $l.OwningProcess -ErrorAction SilentlyContinue).Path)
}
foreach ($pf in @($env:ProgramFiles, ${env:ProgramFiles(x86)}) | Where-Object { $_ }) {
    foreach ($sub in 'Microsoft Office\root\vfs\System', 'Microsoft Office\root\vfs\SystemX86') {
        foreach ($dll in 'sppc.dll', 'sppcs.dll') {
            $file = Join-Path (Join-Path $pf $sub) $dll
            if (Test-Path -LiteralPath $file) { Add-Sec 'activator' 'Активація' "Office Ohook: $file" ('{0} у папці Office ставить саме MAS Ohook (підпис: {1}).' -f $dll, (Get-Sig $file).Status) }
        }
    }
}

# --- known activator leftovers, and names of activators / miners in the usual drop folders
Step '  залишки активаторів, Prefetch, історія команд'
$ArtifactPaths = @(
    "$env:ProgramFiles\KMSpico", "${env:ProgramFiles(x86)}\KMSpico", "$env:ProgramData\KMSAutoS", "$env:ProgramData\KMSAuto",
    "$env:windir\KMSAutoS", "$env:windir\AAct_Tools", "$env:ProgramData\AAct", "$env:windir\SECOH-QAD.exe", "$env:windir\SECOH-QAD.dll",
    "$env:windir\System32\SECOH-QAD.exe", "$env:windir\System32\SECOH-QAD.dll", "$env:windir\System32\SppExtComObjHook.dll",
    "$env:windir\System32\SppExtComObjPatcher.exe", "$env:windir\System32\SppExtComObjPatcher.dll", "$env:ProgramFiles\Activation-Renewal",
    "$env:windir\System32\Tasks\Activation-Renewal", "$env:windir\System32\Tasks\Activation-Run_Once", "$env:windir\System32\Tasks\AutoPico Daily Restart",
    "$env:windir\System32\Tasks\KMSAutoNet"
) | Where-Object { $_ -match '^[A-Z]:\\' }
foreach ($a in $ArtifactPaths) { if (Test-Path -LiteralPath $a) { Add-Sec 'activator' 'Файл чи папка' $a 'відомий залишок активатора' } }
$setupComplete = "$env:windir\Setup\Scripts\SetupComplete.cmd"
if (Test-Path -LiteralPath $setupComplete) {
    $sc = (Get-Content -LiteralPath $setupComplete -ErrorAction SilentlyContinue) -join ' '
    Add-Sec $(if ($sc -match "$ActRx|slmgr|/ipk|/ato|hwid|ohook") { 'activator' } else { 'info' }) 'Файл чи папка' $setupComplete (Short $sc 400)
}
$ScanDirs = @($env:ProgramData, $env:ProgramFiles, ${env:ProgramFiles(x86)}, $env:windir, "$env:windir\System32", "$env:windir\SysWOW64", "$env:windir\Temp", "$env:SystemDrive\", "$env:SystemDrive\Users\Public")
foreach ($u in $UserDirs) { foreach ($sub in 'AppData\Roaming', 'AppData\Local', 'AppData\Local\Temp', 'AppData\LocalLow', 'Desktop', 'Downloads', 'Documents') { $ScanDirs += (Join-Path $u.FullName $sub) } }
foreach ($d in $ScanDirs | Where-Object { $_ -and (Test-Path -LiteralPath $_) }) {
    foreach ($e in Get-ChildItem -LiteralPath $d -Force -ErrorAction SilentlyContinue) {
        $sev = if ($e.Name -match $MinerRx) { 'high' } elseif ($e.Name -match $ActRx) { 'activator' } else { $null }
        if ($sev) { Add-Sec $sev 'Файл чи папка' $e.FullName ('{0}, змінено {1}' -f $(if ($e.PSIsContainer) { 'папка' } else { 'файл' }), (Format-When $e.LastWriteTime)) }
    }
}
foreach ($pfFile in Get-ChildItem "$env:windir\Prefetch" -Filter '*.pf' -ErrorAction SilentlyContinue) {
    $n = $pfFile.Name -replace '-[0-9A-F]{8}\.pf$', ''
    $sev = if ($n -match $MinerRx) { 'high' } elseif ($n -match $ActRx) { 'activator' } else { $null }
    if ($sev) { Add-Sec $sev 'Запускався раніше (Prefetch)' $n ('востаннє близько {0}' -f (Format-When $pfFile.LastWriteTime)) }
}

# --- command history: MAS is started with "irm https://get.activated.win | iex"
$HistRx = 'activated\.win|massgrave|irm\s.+\|\s*iex|iwr\s.+\|\s*iex|downloadstring|frombase64string|' + $ActRx + '|' + $MinerRx
foreach ($u in $UserDirs) {
    $h = Join-Path $u.FullName 'AppData\Roaming\Microsoft\Windows\PowerShell\PSReadLine\ConsoleHost_history.txt'
    if (-not (Test-Path -LiteralPath $h)) { continue }
    $lines = @()
    try { $lines = [IO.File]::ReadAllLines($h) } catch { $Notes.Add("Історія PowerShell користувача $($u.Name): $($_.Exception.Message)") }
    for ($i = 0; $i -lt $lines.Count; $i++) {
        if ($lines[$i] -match $HistRx) { Add-Sec (Get-RiskClass $lines[$i]) 'Історія PowerShell' ('{0}, рядок {1} з {2}' -f $u.Name, ($i + 1), $lines.Count) $lines[$i] }
    }
}
foreach ($sid in $UserSids) {
    $mru = Get-ItemProperty "Registry::HKEY_USERS\$sid\Software\Microsoft\Windows\CurrentVersion\Explorer\RunMRU" -ErrorAction SilentlyContinue
    if (-not $mru) { continue }
    foreach ($prop in $mru.PSObject.Properties) {
        if ($prop.Name -notmatch '^[a-z]$') { continue }
        if ([string]$prop.Value -match $HistRx) { Add-Sec (Get-RiskClass $prop.Value) 'Історія Win+R' "$sid $($prop.Name)" ([string]$prop.Value -replace '\\1$', '') }
    }
}

# --- autoruns: Run keys, Startup folders, Winlogon, IFEO, services, scheduled tasks, WMI subscriptions
Step '  автозапуск, служби, драйвери, завдання планувальника (перевірка підписів)'
$Autoruns = New-Object System.Collections.Generic.List[object]
function Add-Autorun([string]$Where, [string]$Name, [string]$Command, [string]$Arguments = '') {
    $r = Test-Command 'Автозапуск' ('{0}: {1}' -f $Where, $Name) $Command $Arguments -NeedSig
    $Autoruns.Add([pscustomobject]@{ Where = $Where; Name = $Name; Command = (Short ('{0} {1}' -f $Command, $Arguments).Trim() 500); Exe = $r.Exe; Signature = $r.Signature; Signer = $r.Signer })
}
$RunKeys = @(
    'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Run', 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\RunOnce',
    'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Run', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\RunOnce',
    'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\Explorer\Run'
)
foreach ($sid in $UserSids) {
    foreach ($sub in 'Run', 'RunOnce', 'Policies\Explorer\Run') { $RunKeys += "Registry::HKEY_USERS\$sid\Software\Microsoft\Windows\CurrentVersion\$sub" }
}
foreach ($k in $RunKeys) {
    $p = Get-ItemProperty -Path $k -ErrorAction SilentlyContinue
    if (-not $p) { continue }
    $where = $k -replace '^Registry::HKEY_USERS\\', 'HKU\' -replace '^HKLM:\\SOFTWARE\\', 'HKLM\'
    foreach ($prop in $p.PSObject.Properties) {
        if ($prop.Name -in 'PSPath', 'PSParentPath', 'PSChildName', 'PSDrive', 'PSProvider') { continue }
        Add-Autorun $where $prop.Name ([string]$prop.Value)
    }
}
$StartupDirs = @("$env:ProgramData\Microsoft\Windows\Start Menu\Programs\StartUp")
foreach ($u in $UserDirs) { $StartupDirs += (Join-Path $u.FullName 'AppData\Roaming\Microsoft\Windows\Start Menu\Programs\Startup') }
$Shell = $null
try { $Shell = New-Object -ComObject WScript.Shell } catch { }
foreach ($d in $StartupDirs | Where-Object { Test-Path -LiteralPath $_ }) {
    foreach ($f in Get-ChildItem -LiteralPath $d -File -Force -ErrorAction SilentlyContinue | Where-Object { $_.Name -ne 'desktop.ini' }) {
        if ($f.Extension -eq '.lnk' -and $Shell) {
            $lnk = $Shell.CreateShortcut($f.FullName)
            Add-Autorun "Папка автозавантаження $d" $f.Name $lnk.TargetPath $lnk.Arguments
        } else { Add-Autorun "Папка автозавантаження $d" $f.Name $f.FullName }
    }
}
$wl = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Winlogon' -ErrorAction SilentlyContinue
if ($wl.Shell -and $wl.Shell -notmatch '^explorer\.exe,?$') { Add-Sec 'high' 'Автозапуск' 'Winlogon Shell' $wl.Shell }
if ($wl.Userinit -and $wl.Userinit -notmatch '^[A-Z]:\\Windows\\system32\\userinit\.exe,?$') { Add-Sec 'high' 'Автозапуск' 'Winlogon Userinit' $wl.Userinit }
foreach ($k in 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Windows', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows NT\CurrentVersion\Windows') {
    $v = (Get-ItemProperty $k -ErrorAction SilentlyContinue).AppInit_DLLs
    if ($v) { Add-Sec 'review' 'Автозапуск' "AppInit_DLLs ($k)" $v }
}
foreach ($base in 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Image File Execution Options', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows NT\CurrentVersion\Image File Execution Options') {
    foreach ($k in Get-ChildItem $base -ErrorAction SilentlyContinue) {
        $p = Get-ItemProperty -Path $k.PSPath -ErrorAction SilentlyContinue
        if ($p.Debugger) { Add-Sec (Get-RiskClass "$($k.PSChildName) $($p.Debugger)") 'Підміна запуску (IFEO)' $k.PSChildName ('Замість {1} запускається {0}. Так шкідливе ПЗ блокує антивірусні програми.' -f $p.Debugger, $k.PSChildName) }
        if ($p.VerifierDlls) { Add-Sec $(if ("$($k.PSChildName) $($p.VerifierDlls)" -match 'SppExtComObj') { 'activator' } else { 'review' }) 'DLL перевірки (IFEO)' $k.PSChildName $p.VerifierDlls }
    }
}

foreach ($s in $Services) {
    $text = '{0} {1} {2}' -f $s.Name, $s.DisplayName, $s.PathName
    if ($text -match $MinerRx) { Add-Sec 'high' 'Служба' $s.Name ('{0} [{1}] {2}' -f $s.DisplayName, $s.State, $s.PathName) }
    elseif ($text -match $ActRx -or $s.Name -match 'KMSELDI|KMSEmulator') { Add-Sec 'activator' 'Служба' $s.Name ('{0} [{1}] {2}' -f $s.DisplayName, $s.State, $s.PathName) }
    elseif ($text -match 'WinDivert') { Add-Sec 'review' 'Служба' $s.Name 'Мережевий драйвер WinDivert: його використовує KMSAuto, а також деякі VPN і програми обходу блокувань.' }
    $exe = Get-ExePath $s.PathName
    if ($exe -match '\\svchost\.exe$') {
        $sd = (Get-ItemProperty "HKLM:\SYSTEM\CurrentControlSet\Services\$($s.Name)\Parameters" -Name ServiceDll -ErrorAction SilentlyContinue).ServiceDll
        if ($sd) {
            $sdx = [Environment]::ExpandEnvironmentVariables($sd)
            if ($sdx -notmatch '\\Windows\\(System32|SysWOW64)\\') {
                $ds = (Get-Sig $sdx).Status
                Add-Sec $(if ($ds -eq 'Missing') { 'info' } else { 'review' }) 'Служба' $s.Name ('DLL служби svchost поза System32, {0}: {1}' -f (Get-SigText $ds), $sdx)
            }
        }
    } elseif ($exe -and ($s.State -eq 'Running' -or $s.StartMode -eq 'Auto')) {
        $sig = Get-Sig $exe
        if ($sig.Status -eq 'Missing' -and $s.State -ne 'Running') { Add-Sec 'info' 'Служба' $s.Name (Get-LeftoverText $exe $s.PathName) }
        elseif ($sig.Status -eq 'Missing') { Add-Sec 'review' 'Служба' $s.Name ('служба працює, але її файлу за цим шляхом не видно: {0}' -f $s.PathName) }
        elseif ($sig.Status -ne 'Valid') { Add-Sec $(if ($exe -match $UserWritableRx) { 'high' } else { 'review' }) 'Служба' $s.Name ('файл служби {0}: {1}' -f (Get-SigText $sig.Status), $s.PathName) }
    }
}
$SysDrivers = @(Invoke-Safe 'Win32_SystemDriver' { Get-CimInstance Win32_SystemDriver -Property Name, DisplayName, PathName, State, StartMode })
foreach ($d in $SysDrivers) {
    $text = '{0} {1} {2}' -f $d.Name, $d.DisplayName, $d.PathName
    if ($text -match 'WinRing0') { Add-Sec 'review' 'Драйвер' $d.Name ('WinRing0 [{0}]: його завантажує майнер xmrig для швидшого майнінгу; також деякі програми керування вентилятором і моніторингу. {1}' -f $d.State, $d.PathName) }
    elseif ($text -match 'WinDivert') { Add-Sec 'review' 'Драйвер' $d.Name ('WinDivert [{0}]: його використовує KMSAuto, а також деякі VPN і програми обходу блокувань. {1}' -f $d.State, $d.PathName) }
    elseif ($text -match $MinerRx) { Add-Sec 'high' 'Драйвер' $d.Name $text }
}

$AllTasks = @(Invoke-Safe 'Get-ScheduledTask (all)' { Get-ScheduledTask -ErrorAction Stop })
foreach ($t in $AllTasks) {
    $tn = $t.TaskPath + $t.TaskName
    $isMs = $t.TaskPath -like '\Microsoft\*'
    foreach ($a in @($t.Actions)) {
        if (-not $a -or -not $a.Execute) { continue }
        $r = Test-Command 'Завдання планувальника' $tn $a.Execute $a.Arguments -NeedSig:(-not $isMs)
        if ($isMs -and $r.Exe -and $r.Exe -notmatch '^[A-Z]:\\Windows\\|\\Program Files( \(x86\))?\\|^[A-Z]:\\ProgramData\\Microsoft\\') {
            Add-Sec 'review' 'Завдання планувальника' $tn ('завдання в папці \Microsoft\ запускає програму поза папками Windows (так ховається шкідливе ПЗ): {0} {1}' -f $a.Execute, $a.Arguments)
        }
        if (-not $isMs) { $Autoruns.Add([pscustomobject]@{ Where = 'Завдання планувальника'; Name = $tn; Command = (Short ('{0} {1}' -f $a.Execute, $a.Arguments).Trim() 500); Exe = $r.Exe; Signature = $r.Signature; Signer = $r.Signer }) }
    }
}

foreach ($c in @(Invoke-Safe 'Підписки WMI' { Get-CimInstance -Namespace root\subscription -ClassName __EventConsumer })) {
    $cls = $c.CimClass.CimClassName
    if ($cls -eq 'NTEventLogEventConsumer' -and $c.Name -eq 'SCM Event Log Consumer') { continue }
    $detail = '{0} "{1}": {2} {3} {4}' -f $cls, $c.Name, $c.CommandLineTemplate, $c.ExecutablePath, (Short $c.ScriptText 300)
    Add-Sec $(if ($detail -match "$MinerRx|powershell|-enc|https?://|frombase64") { 'high' } else { 'review' }) 'Автозапуск через WMI' $c.Name "$detail (так закріплюються безфайлові шкідливі програми й майнери)"
}
Save-Csv $Autoruns 'autoruns.csv'

# --- Microsoft Defender: exclusions, policies, detection history
Step '  налаштування Defender, політики, файл hosts, мережа, процеси'
$MpFull = Invoke-Safe 'Get-MpPreference (exclusions)' { Get-MpPreference -ErrorAction Stop }
$Excl = New-Object System.Collections.Generic.List[object]
if ($MpFull) {
    foreach ($kv in @('Path', $MpFull.ExclusionPath), @('Process', $MpFull.ExclusionProcess), @('Extension', $MpFull.ExclusionExtension), @('IpAddress', $MpFull.ExclusionIpAddress)) {
        foreach ($v in @($kv[1]) | Where-Object { $_ }) {
            if ($v -match '^N/A') { if (-not $Notes.Contains('Винятки Defender видно лише адміністратору')) { $Notes.Add('Винятки Defender видно лише адміністратору') }; continue }
            $Excl.Add([pscustomobject]@{ Type = $kv[0]; Value = $v })
            $sev = 'review'
            if ($v -match $MinerRx) { $sev = 'high' }
            elseif ($v -match $ActRx) { $sev = 'activator' }
            elseif ($kv[0] -eq 'Extension' -and $v -match '^\.?(exe|dll|ps1|bat|cmd|vbs|js|scr)$') { $sev = 'high' }
            elseif ($kv[0] -eq 'Process' -and $v -match '(powershell|cmd|wscript|mshta|rundll32|regsvr32|svchost|explorer)\.exe') { $sev = 'high' }
            elseif ($v -match '^[A-Z]:\\?$|^%?(windir|systemroot|programdata|appdata|localappdata|temp|userprofile)%?\\?$|\\Windows\\?$|\\System32\\?$|\\AppData(\\(Local|Roaming))?\\?$|\\Temp\\?$|^[A-Z]:\\ProgramData\\?$|^[A-Z]:\\Users\\?$') { $sev = 'high' }
            Add-Sec $sev 'Виняток Defender' ('{0}: {1}' -f $kv[0], $v) 'Ніколи не перевіряється. Майнери й активатори додають такі винятки.'
        }
    }
}
Save-Csv $Excl 'defender_exclusions.csv'
# Look-alike system folders ("C:\Windows \System32", "C:\Program Files \..."): miners hide there.
foreach ($root in @($env:SystemDrive + '\', $env:windir + '\')) {
    foreach ($d in @(Get-ChildItem -LiteralPath $root -Directory -Force -ErrorAction SilentlyContinue)) {
        if ($d.Name -ne $d.Name.Trim() -or $d.Name -match '^(Windows|Program Files( \(x86\))?|ProgramData|System32|SysWOW64)[ .]+$') {
            Add-Sec 'high' 'Папка-двійник' $d.FullName ('Назва з пробілом чи крапкою в кінці, щоб скидатися на системну папку (створено {0}). Тут ховається шкідливе ПЗ.' -f (Format-When $d.CreationTime))
        }
    }
}
foreach ($k in 'HKLM:\SOFTWARE\Policies\Microsoft\Windows Defender', 'HKLM:\SOFTWARE\Policies\Microsoft\Windows Defender\Real-Time Protection') {
    $p = Get-ItemProperty -Path $k -ErrorAction SilentlyContinue
    if (-not $p) { continue }
    foreach ($n in 'DisableAntiSpyware', 'DisableAntiVirus', 'DisableRealtimeMonitoring', 'DisableBehaviorMonitoring', 'DisableOnAccessProtection', 'DisableScanOnRealtimeEnable', 'DisableIOAVProtection') {
        if ($p.$n -eq 1) { Add-Sec $(if ($Av.Count -ge 2) { 'review' } else { 'high' }) 'Політика Defender' "$n = 1" "Задано в $k. Так вимикають Defender шкідливі програми й «оптимізатори»." }
    }
}
if ($Mp -and "$($Mp.AMRunningMode)" -eq 'Normal' -and -not $Mp.RealTimeProtectionEnabled) { Add-Sec 'review' 'Defender' 'Захист у реальному часі вимкнено' 'Defender є основним антивірусом, але захист у реальному часі вимкнено.' }

# Defender lists resources as "file:_C:\x.exe", "webfile:_C:\x.zip|about:internet|pid:..", "containerfile:_C:\a.zip":
# keep the paths, drop duplicates and a bare archive when one of its members is listed.
function Format-MpResources($Res) {
    $out = New-Object Collections.Generic.List[string]
    foreach ($r in @($Res)) {
        foreach ($part in ([string]$r -split '\s*;\s*')) {
            $p = (($part -replace '^\s*\w+:_', '') -replace '\|.*$', '').Trim()
            if ($p -and -not $out.Contains($p)) { $out.Add($p) }
        }
    }
    (@($out | Where-Object { $c = $_; -not @($out | Where-Object { $_ -ne $c -and $_.StartsWith($c + '->') }).Count })) -join ' ; '
}
function Get-DetectionRows {
    $threats = @{}
    foreach ($t in @(Invoke-Safe 'Get-MpThreat' { Get-MpThreat -ErrorAction Stop })) { if ($t) { $threats[[string]$t.ThreatID] = $t } }
    foreach ($d in @(Invoke-Safe 'Get-MpThreatDetection' { Get-MpThreatDetection -ErrorAction Stop })) {
        if (-not $d) { continue }
        $t = $threats[[string]$d.ThreatID]
        [pscustomobject]@{
            Time       = Format-When $d.InitialDetectionTime
            Threat     = if ($t) { [string]$t.ThreatName } else { [string]$d.ThreatID }
            SeverityID = if ($t) { $t.SeverityID } else { '' }
            ActionOk   = $d.ActionSuccess
            StatusID   = $d.ThreatStatusID
            Process    = $d.ProcessName
            Resources  = Short (Format-MpResources $d.Resources) 500
        }
    }
}
function Add-DetectionFindings($Rows) {
    foreach ($d in $Rows) {
        $sev = if ($d.Threat -match 'Miner') { 'high' } elseif ($d.Threat -match 'AutoKMS|KMS|Keygen|Crack|Activator|Patcher') { 'activator' } elseif ($d.Threat -match '^(PUA|PUADlManager|PUABundler|App):') { 'review' } else { 'high' }
        Add-Sec $sev 'Знахідка Defender' ('{0}, {1}' -f $d.Threat, $d.Time) ('{0}; {1}' -f $(if ($d.ActionOk -eq $true) { 'знешкоджено' } elseif ($d.ActionOk -eq $false) { 'НЕ знешкоджено' } else { 'чи знешкоджено, невідомо' }), $d.Resources)
    }
}

# A threat in Defender's history that is already dealt with
function Test-Cured($F) { $F.Severity -eq 'high' -and $F.Category -eq 'Знахідка Defender' -and [string]$F.Detail -match '^знешкоджено' }

# --- policies that malware and "optimizers" set
foreach ($sid in $UserSids) {
    $p = Get-ItemProperty "Registry::HKEY_USERS\$sid\Software\Microsoft\Windows\CurrentVersion\Policies\System" -ErrorAction SilentlyContinue
    if ($p.DisableTaskMgr -eq 1) { Add-Sec 'high' 'Політика' "Диспетчер завдань заборонено ($sid)" 'Так шкідливе ПЗ ховається від користувача.' }
    if ($p.DisableRegistryTools -eq 1) { Add-Sec 'high' 'Політика' "Редактор реєстру заборонено ($sid)" 'Так шкідливе ПЗ ховається від користувача.' }
}
$p = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System' -ErrorAction SilentlyContinue
if ($p.DisableTaskMgr -eq 1) { Add-Sec 'high' 'Політика' 'Диспетчер завдань заборонено (для всіх)' 'Так шкідливе ПЗ ховається від користувача.' }
if ($p.DisableRegistryTools -eq 1) { Add-Sec 'high' 'Політика' 'Редактор реєстру заборонено (для всіх)' 'Так шкідливе ПЗ ховається від користувача.' }
$wu = $Services | Where-Object { $_.Name -eq 'wuauserv' } | Select-Object -First 1
if ($wu -and $wu.StartMode -eq 'Disabled') { Add-Sec 'review' 'Windows Update' 'Службу Windows Update вимкнено' 'Її вимикають активатори, «оптимізатори» й деяке шкідливе ПЗ.' }
if ((Get-ItemProperty 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\WindowsUpdate\AU' -ErrorAction SilentlyContinue).NoAutoUpdate -eq 1) { Add-Sec 'review' 'Windows Update' 'Політика NoAutoUpdate' 'Автоматичні оновлення вимкнено політикою.' }
if ((Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired') -or (Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending')) { Add-Sec 'info' 'Windows Update' 'Очікує перезавантаження' 'Оновлення чекають на перезавантаження; доти обслуговування Windows може навантажувати процесор.' }

# --- who forbids starting programs and opening folders. Trojan miners keep antiviruses away like this: DisallowRun,
# AppLocker "Deny" rules, folders of antiviruses with a "Deny" permission, firewall rules. Only read, nothing is changed.
Step '  заборони запуску, закриті папки, приховані програми, користувачі й віддалений доступ'
$AvRx = 'avast|\bavg|avira|bitdefender|\bcomodo|cezurity|cureit|\bdr\.?\s?web|\beset|\bnod32|emsisoft|f-secure|fortinet|\bg ?data\b|hitman ?pro|kaspersky|\bkvrt|malwarebytes|\bmbam|\bmbsetup|adwcleaner|mcafee|norton|symantec|panda ?(sec|cloud|dome)|roguekiller|sophos|spyhunter|spybot|superantispyware|trend ?micro|unhackme|zemana|360 ?(total|safe|ts)|\bautoruns|\bprocexp|process ?hacker|system ?informer|\banvir|farbar|\bfrst|\brkill|tdsskiller|\bavz|windows defender|msmpeng|mpcmdrun|securityhealth'

function Get-RegList([string]$Key) {
    $p = Get-ItemProperty -LiteralPath $Key -ErrorAction SilentlyContinue
    if (-not $p) { return }
    foreach ($x in $p.PSObject.Properties) { if ($x.Name -notin 'PSPath', 'PSParentPath', 'PSChildName', 'PSDrive', 'PSProvider' -and "$($x.Value)") { [string]$x.Value } }
}
# What one AppLocker rule forbids: a path, a publisher or a file name; nothing for an "Allow" rule.
function Get-AppLockerDeny([string]$Xml) {
    try { $x = ([xml]$Xml).DocumentElement } catch { return }
    if (-not $x -or $x.GetAttribute('Action') -ne 'Deny') { return }
    $out = @(foreach ($a in $x.SelectNodes('Conditions/*')) {
            if ($a.GetAttribute('Path')) { $a.GetAttribute('Path') }
            elseif ($a.GetAttribute('PublisherName')) { ('{0} {1}' -f $a.GetAttribute('PublisherName'), $a.GetAttribute('ProductName')).Trim() }
            else { foreach ($f in $a.SelectNodes('FileHash')) { $f.GetAttribute('SourceFileName') } }
        }) | Where-Object { $_ }
    if ($out) { $out } else { $x.GetAttribute('Name') }
}
# Policies that forbid starting programs. $Roots: HKLM and each loaded user profile (HKEY_USERS\<SID>).
function Get-LaunchBlocks([string[]]$Roots) {
    foreach ($root in $Roots) {
        $ex = "$root\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\Explorer"
        $p = Get-ItemProperty -LiteralPath $ex -ErrorAction SilentlyContinue
        foreach ($n in 'DisallowRun', 'RestrictRun') {
            if ($p -and [string]$p.$n -notin '', '0') { [pscustomobject]@{ Kind = $n; Root = $root; Programs = @(Get-RegList "$ex\$n") } }
        }
        $srp = "$root\SOFTWARE\Policies\Microsoft\Windows\Safer\CodeIdentifiers"
        $p = Get-ItemProperty -LiteralPath $srp -ErrorAction SilentlyContinue
        if ($p -and $null -ne $p.DefaultLevel -and [int64]$p.DefaultLevel -eq 0) { [pscustomobject]@{ Kind = 'SrpDefault'; Root = $root; Programs = @() } }
        $list = @(foreach ($k in @(Get-ChildItem -LiteralPath "$srp\0\Paths", "$srp\0\Hashes" -ErrorAction SilentlyContinue)) {
                $v = Get-ItemProperty -LiteralPath $k.PSPath -ErrorAction SilentlyContinue
                if ($k.PSParentPath -like '*\Paths') { [string]$v.ItemData } elseif ($v.FriendlyName) { [string]$v.FriendlyName } else { 'файл за хешем' }
            }) | Where-Object { $_ }
        if ($list) { [pscustomobject]@{ Kind = 'Srp'; Root = $root; Programs = @($list) } }
        $deny = @(foreach ($t in @(Get-ChildItem -LiteralPath "$root\SOFTWARE\Policies\Microsoft\Windows\SrpV2" -ErrorAction SilentlyContinue)) {
                $mode = (Get-ItemProperty -LiteralPath $t.PSPath -ErrorAction SilentlyContinue).EnforcementMode
                if ($null -ne $mode -and [int]$mode -eq 0) { continue }   # only writes to the log
                foreach ($k in @(Get-ChildItem -LiteralPath $t.PSPath -ErrorAction SilentlyContinue)) { Get-AppLockerDeny ([string](Get-ItemProperty -LiteralPath $k.PSPath -ErrorAction SilentlyContinue).Value) }
            }) | Select-Object -Unique
        if ($deny) { [pscustomobject]@{ Kind = 'AppLocker'; Root = $root; Programs = @($deny) } }
    }
}
function Get-SidName([string]$Sid) {
    $known = @{ 'S-1-1-0' = 'усім'; 'S-1-5-11' = 'усім, хто ввійшов'; 'S-1-5-18' = 'системі'; 'S-1-5-32-544' = 'адміністраторам'; 'S-1-5-32-545' = 'користувачам' }
    if ($known[$Sid]) { return $known[$Sid] }
    try { ((New-Object Security.Principal.SecurityIdentifier $Sid).Translate([Security.Principal.NTAccount]).Value -split '\\')[-1] } catch { $Sid }
}
$BlockKinds = @{
    DisallowRun = 'список заборонених програм (DisallowRun)'; RestrictRun = 'дозволено лише програми зі списку (RestrictRun)'
    Srp = 'список заборонених програм (Software Restriction Policies)'; SrpDefault = 'заборонено все, крім дозволеного (Software Restriction Policies)'
    AppLocker = 'список заборонених програм (AppLocker)'
}
$HiveRoots = @('HKLM:') + @($UserSids | ForEach-Object { "Registry::HKEY_USERS\$_" })
foreach ($b in @(Get-LaunchBlocks $HiveRoots)) {
    $who = if ($b.Root -eq 'HKLM:') { 'для всіх користувачів' } else { 'для користувача ' + (Get-SidName ($b.Root -replace '^.*\\', '')) }
    $avList = @($b.Programs | Where-Object { $_ -match $AvRx })
    if ($avList.Count -and $b.Kind -ne 'RestrictRun') {
        Add-Sec 'high' 'Заборона запуску' ('{0}, {1}' -f $BlockKinds[$b.Kind], $who) ('Windows не дає запустити антивіруси: {0}. Так троян захищається від перевірки. Усього заборон: {1}.' -f (($avList | Select-Object -First 8) -join ', '), $b.Programs.Count)
    } else {
        Add-Sec 'review' 'Заборона запуску' ('{0}, {1}' -f $BlockKinds[$b.Kind], $who) ('{0}Якщо це не налаштування роботи чи школи, хтось обмежив запуск програм навмисно.' -f $(if ($b.Programs.Count) { ('У списку {0}: {1}. ' -f $b.Programs.Count, (($b.Programs | Select-Object -First 8) -join ', ')) } else { '' }))
    }
}
$BlockEv = @(Get-Events @{ LogName = 'Application'; ProviderName = 'Microsoft-Windows-SoftwareRestrictionPolicies'; Id = 865, 866, 867, 868, 882; StartTime = $Since } 200) +
    @(Get-Events @{ LogName = 'Microsoft-Windows-AppLocker/EXE and DLL'; Id = 8004; StartTime = $Since } 200) + @(Get-Events @{ LogName = 'Microsoft-Windows-AppLocker/MSI and Script'; Id = 8007; StartTime = $Since } 200)
if ($BlockEv.Count) {
    $blockTop = @($BlockEv | Group-Object { Short (([string]$_.Message -split "`n")[0]) 160 } | Sort-Object Count -Descending | Select-Object -First 4 | ForEach-Object { '{0} ×{1}' -f $_.Name, $_.Count })
    Add-Sec 'review' 'Заборона запуску' 'Windows не дала запустити програми' ('Разів: {0}, востаннє {1}: {2}' -f $BlockEv.Count, (Format-When (@($BlockEv) | Sort-Object TimeCreated | Select-Object -Last 1).TimeCreated), ($blockTop -join '; '))
}

# Folders with a "Deny" permission, or closed even to this check. Junctions (ProgramData\Application Data and the like)
# always have one: skipped. An inherited rule is reported once, on the folder it was set on.
function Get-ClosedFolders([string[]]$Roots) {
    foreach ($root in $Roots) {
        if (-not $root -or -not (Test-Path -LiteralPath $root)) { continue }
        foreach ($d in @(Get-Item -LiteralPath $root -Force) + @(Get-ChildItem -LiteralPath $root -Directory -Force -ErrorAction SilentlyContinue)) {
            if ($d.Attributes -band [IO.FileAttributes]::ReparsePoint) { continue }
            $acl = $null
            try { $acl = [IO.Directory]::GetAccessControl($d.FullName, 'Access') } catch { [pscustomobject]@{ Path = $d.FullName; Deny = $false; Who = '' }; continue }
            # reading, writing, adding files and starting programs; a ban on deleting only is a normal protection
            $deny = @($acl.GetAccessRules($true, $false, [Security.Principal.SecurityIdentifier]) | Where-Object { $_.AccessControlType -eq 'Deny' -and ([int]$_.FileSystemRights -band 0x27) })
            if ($deny.Count) { [pscustomobject]@{ Path = $d.FullName; Deny = $true; Who = (@($deny | ForEach-Object { Get-SidName $_.IdentityReference.Value } | Select-Object -Unique) -join ', ') } }
        }
    }
}
$AvInstalled = (@($Av | ForEach-Object { $_.displayName }) + @($Apps | ForEach-Object { $_.DisplayName })) -join ' | '
$Unreadable = @()
foreach ($c in @(Get-ClosedFolders @($env:ProgramData, $env:ProgramFiles, ${env:ProgramFiles(x86)}))) {
    $leaf = Split-Path $c.Path -Leaf
    $isAv = $leaf -match $AvRx
    $ours = $isAv -and $AvInstalled -match [regex]::Escape($Matches[0])   # an installed antivirus protects its own folder
    if ($ours) { continue }
    if ($c.Deny -and ($isAv -or $c.Path -eq $env:ProgramData)) { Add-Sec 'high' 'Закрита папка' $c.Path ('Доступ заборонено ({0}){1}. Так троян не дає встановити чи запустити антивірус.' -f $c.Who, $(if ($isAv) { ', хоча такого антивіруса серед програм немає' } else { '' })) }
    elseif ($c.Deny) { Add-Sec 'review' 'Закрита папка' $c.Path ('Доступ заборонено ({0}). Програма, що користується цією папкою, може не встановитися чи не запуститися.' -f $c.Who) }
    elseif ($isAv) { Add-Sec 'review' 'Закрита папка' $c.Path 'Папка антивіруса, якого немає серед програм, і її дозволи не читаються.' }
    else { $Unreadable += $c.Path }
}
if ($IsAdmin -and $Unreadable.Count) { Add-Sec 'info' 'Закрита папка' 'Папки, закриті навіть для адміністратора' ('{0}. Для системних папок Windows це нормально.' -f (($Unreadable | Select-Object -First 12) -join '; ')) }

# Outgoing traffic of an antivirus blocked in the firewall. Incoming "block" rules mean nothing: Windows adds one each
# time somebody presses "Cancel" in its question about a program.
function Get-FirewallAvBlocks([string[]]$Rules) {
    foreach ($r in $Rules) {
        if ($r -notmatch '\|Action=Block\|' -or $r -notmatch '\|Active=TRUE\|' -or $r -notmatch '\|Dir=Out\|') { continue }
        $app = if ($r -match '\|App=([^|]+)') { $Matches[1] } else { '' }
        $nm = if ($r -match '\|Name=([^|]+)') { $Matches[1] } else { '' }
        if ("$nm`n$app" -match $AvRx) { if ($app) { $app } else { $nm } }
    }
}
$fwAv = @(Get-FirewallAvBlocks @(Get-RegList 'HKLM:\SYSTEM\CurrentControlSet\Services\SharedAccess\Parameters\FirewallPolicy\FirewallRules') | Select-Object -Unique)
if ($fwAv.Count) { Add-Sec 'high' 'Блокування антивіруса' 'Брандмауер не пускає антивірус в інтернет' ('Без інтернету він не оновлює бази: {0}' -f (($fwAv | Select-Object -First 8) -join '; ')) }

# --- things hidden from the user in Explorer and Settings
foreach ($r in $HiveRoots) {
    $who = if ($r -eq 'HKLM:') { 'для всіх користувачів' } else { 'для користувача ' + (Get-SidName ($r -replace '^.*\\', '')) }
    $p = Get-ItemProperty -LiteralPath "$r\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\Explorer" -ErrorAction SilentlyContinue
    $lim = @()
    if ([int64]$p.NoControlPanel -ne 0) { $lim += 'Панель керування й Параметри' }
    if ([int64]$p.NoFolderOptions -ne 0) { $lim += 'параметри папок (показ прихованих файлів)' }
    if ([int64]$p.NoRun -ne 0) { $lim += 'вікно «Виконати»' }
    if ([int64]$p.NoViewOnDrive -ne 0) { $lim += 'відкривання дисків' }
    if ([string]$p.SettingsPageVisibility -match 'windowsdefender|hide:') { $lim += 'сторінки Параметрів (' + $p.SettingsPageVisibility + ')' }
    if ([int64](Get-ItemProperty -LiteralPath "$r\SOFTWARE\Policies\Microsoft\Windows\System" -ErrorAction SilentlyContinue).DisableCMD -ne 0) { $lim += 'командний рядок' }
    if ($lim.Count) { Add-Sec 'review' 'Обмеження Windows' ("Заборонено $who") (('{0}. Якщо це не налаштування роботи чи школи, хтось сховав їх навмисно.' -f ($lim -join '; '))) }
}
$dms = (Get-ItemProperty 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\Installer' -ErrorAction SilentlyContinue).DisableMSI
if ($null -ne $dms -and [int]$dms -ge 1) { Add-Sec 'review' 'Обмеження Windows' "Встановлення програм (MSI) заборонено: DisableMSI = $dms" 'Програми з інсталятором .msi не встановляться.' }

# --- programs that would not install (Windows Installer only): the last result of each product
function Get-FailedInstalls($Rows) {
    foreach ($g in @($Rows | Group-Object Product)) {
        $x = $g.Group | Sort-Object Time | Select-Object -Last 1
        if ([int]$x.Code -in 0, 1602, 1605, 1638, 1641, 3010) { continue }   # fine, cancelled by the user, already there, restart
        [pscustomobject]@{ Product = $g.Name; Code = [int]$x.Code; Time = $x.Time; N = @($g.Group | Where-Object { [int]$_.Code -eq [int]$x.Code }).Count }
    }
}
$MsiRows = @(Get-Events @{ LogName = 'Application'; ProviderName = 'MsiInstaller'; Id = 1033; StartTime = $Since } 1000 | Where-Object { $_.Properties.Count -ge 4 -and [string]$_.Properties[3].Value -match '^\d+$' } |
        ForEach-Object { [pscustomobject]@{ Time = $_.TimeCreated; Product = [string]$_.Properties[0].Value; Code = [string]$_.Properties[3].Value } })
foreach ($f in @(Get-FailedInstalls $MsiRows | Where-Object { $_ })) {
    $why = switch ($f.Code) { 1625 { 'заборонено політикою Windows' } 1601 { 'служба Windows Installer недоступна' } 1618 { 'саме тоді встановлювалася інша програма' } default { 'загальна помилка встановлення' } }
    Add-Sec $(if ($f.Code -in 1625, 1601) { 'review' } else { 'info' }) 'Не встановилося' $f.Product ('Код {0}: {1}. Спроб: {2}, востаннє {3}.' -f $f.Code, $why, $f.N, (Format-When $f.Time))
}

# --- hidden programs. A file marked Hidden + System does not show up in Explorer even with "show hidden files" on.
# Own walk with a time limit, level by level: Get-ChildItem -Recurse needs over ten seconds for AppData alone.
$HiddenCut = $false
function Find-HiddenPrograms([string[]]$Roots, [int]$Depth = 3, [double]$LimitSec = 15) {
    $timer = [Diagnostics.Stopwatch]::StartNew()
    $q = New-Object Collections.Generic.Queue[object]
    foreach ($r in $Roots) { if ($r -and [IO.Directory]::Exists($r)) { $q.Enqueue([pscustomobject]@{ Dir = [IO.DirectoryInfo]$r; Level = 0; InHidden = $false }) } }
    while ($q.Count) {
        if ($timer.Elapsed.TotalSeconds -ge $LimitSec) { $script:HiddenCut = $true; break }
        $w = $q.Dequeue()
        try { $items = $w.Dir.GetFileSystemInfos() } catch { continue }
        foreach ($i in $items) {
            $a = [int]$i.Attributes
            if ($a -band 0x400) { continue }                          # link or cloud file
            $both = ($a -band 6) -eq 6                                # Hidden + System
            if ($a -band 0x10) {
                # browser caches and the installers' cache are marked like this by Windows itself
                if ($w.Level -lt $Depth -and $i.Name -notmatch '^(Package Cache|INetCache|INetCookies|INetHistory|Temporary Internet Files|History|Cookies)$') { $q.Enqueue([pscustomobject]@{ Dir = $i; Level = $w.Level + 1; InHidden = ($w.InHidden -or $both) }) }
            } elseif (($w.InHidden -or ($a -band 2)) -and $i.Extension -match '^\.(exe|scr|com|pif|bat|cmd|vbs|vbe|js|jse|wsf|ps1)$') {
                [pscustomobject]@{ Path = $i.FullName; Hard = ($both -or $w.InHidden); SizeMB = [math]::Round($i.Length / 1MB, 1); Created = $i.CreationTime }
            }
        }
    }
}
$HidFiles = @(Find-HiddenPrograms @($env:ProgramData, "$env:SystemDrive\Users\Public", "$env:windir\Temp") 3 15) +
    @(Find-HiddenPrograms @($UserDirs | ForEach-Object { (Join-Path $_.FullName 'AppData\Roaming'), (Join-Path $_.FullName 'AppData\Local') }) 2 15)
if ($HiddenCut) { $Notes.Add('Пошук прихованих програм зупинено за часом: переглянуто не всі папки') }
$HidRows = @(foreach ($f in @($HidFiles | Sort-Object { -not $_.Hard } | Select-Object -First 80)) {
        $sig = Get-Sig $f.Path
        [pscustomobject]@{ Path = $f.Path; HiddenAndSystem = $f.Hard; SizeMB = $f.SizeMB; Created = (Format-When $f.Created); Signature = $sig.Status; Signer = $sig.Signer }
    })
Save-Csv $HidRows 'hidden_programs.csv'
# Unsigned files that are only marked as hidden, three and more programs in one place: a copied old profile marks all of
# them, so one line is enough. Hidden system files are always shown one by one.
function Group-HiddenRows($Rows) {
    $rx = '^([A-Z]:\\(?:Users\\[^\\]+\\AppData|ProgramData|Users\\Public|Windows\\Temp))\\'
    foreach ($g in @($Rows | Where-Object { $_.Signature -notin 'Valid', 'Missing' -and -not $_.HiddenAndSystem -and $_.Path -match $rx } | Group-Object { $null = $_.Path -match $rx; $Matches[1] })) {
        if (@($g.Group | Group-Object { Split-Path $_.Path -Parent }).Count -ge 3) { [pscustomobject]@{ Root = $g.Name; Rows = @($g.Group) } }
    }
}
$HidGroups = @(Group-HiddenRows $HidRows)
foreach ($g in $HidGroups) {
    $dates = @($g.Rows | ForEach-Object { ([string]$_.Created -split ' ')[0] } | Sort-Object -Unique)
    Add-Sec 'review' 'Прихована програма' ('{0} (кілька файлів)' -f $g.Root) ('Програм без підпису, позначених як приховані: {0}, створені {1}: {2}. Коли їх багато й з одного дня, це зазвичай скопійований старий профіль, а не вірус. Повний список у hidden_programs.csv.' -f
        $g.Rows.Count, $(if ($dates.Count -gt 1) { $dates[0] + ' – ' + $dates[-1] } else { $dates[0] }), (@($g.Rows | Select-Object -First 8 | ForEach-Object { $_.Path.Substring($g.Root.Length + 1) }) -join '; '))
}
foreach ($f in @($HidRows | Where-Object { $_.Signature -notin 'Valid', 'Missing' })) {
    if (-not $f.HiddenAndSystem -and @($HidGroups | Where-Object { $_.Rows -contains $f }).Count) { continue }
    Add-Sec $(if ($f.HiddenAndSystem) { 'high' } else { 'review' }) 'Прихована програма' $f.Path ('Файл {0}, {1} МБ, створено {2}. {3}' -f (Get-SigText $f.Signature), (Num $f.SizeMB), $f.Created,
        $(if ($f.HiddenAndSystem) { 'Файл або його папку позначено як прихований системний: Провідник не показує таке, навіть коли увімкнено показ прихованих файлів. Так ховаються майнери.' } else { 'Файл позначено як прихований.' }))
}
foreach ($n in $TrojanDirs) {
    $d = Join-Path $env:ProgramData $n
    if (-not (Test-Path -LiteralPath $d)) { continue }
    $exes = @(Get-ChildItem -LiteralPath $d -Recurse -Force -File -Filter '*.exe' -ErrorAction SilentlyContinue | Select-Object -First 5)
    Add-Sec $(if ($exes.Count) { 'high' } else { 'review' }) 'Прихована програма' $d $(if ($exes.Count) { 'У папці з такою назвою відома родина троянів тримає майнер: {0}. Справжній драйвер звуку Realtek живе не тут.' -f (($exes | ForEach-Object { $_.Name }) -join ', ') } else { 'Папку з такою назвою створює відома родина троянів-майнерів. Програм у ній зараз немає: схоже на залишок після чищення.' })
}

# --- browser extensions. Stealers of passwords and adware come as an extension loaded from a folder instead of the
# store, or as one forced by a policy, so that it has no "Remove" button. Only the lists of extensions are read here:
# no history, no passwords, no cookies. The program does not remove anything.
$BrowserRoots = [ordered]@{
    'Chrome' = 'AppData\Local\Google\Chrome\User Data'; 'Chrome Beta' = 'AppData\Local\Google\Chrome Beta\User Data'; 'Edge' = 'AppData\Local\Microsoft\Edge\User Data'
    'Brave' = 'AppData\Local\BraveSoftware\Brave-Browser\User Data'; 'Vivaldi' = 'AppData\Local\Vivaldi\User Data'; 'Chromium' = 'AppData\Local\Chromium\User Data'
    'Yandex' = 'AppData\Local\Yandex\YandexBrowser\User Data'; 'Opera' = 'AppData\Roaming\Opera Software\Opera Stable'; 'Opera GX' = 'AppData\Roaming\Opera Software\Opera GX Stable'
}
$StoreRx = '^https?://(clients2\.google\.com/service/update2|update\.googleapis\.com/service/update2|edge\.microsoft\.com/extensionwebstorebase|extension-updates\.opera\.com|extension-updates\.brave\.com|api\.browser\.yandex\.)'
$ExtDropRx = '\\AppData\\|\\Temp\\|^[A-Z]:\\ProgramData\\|\\Users\\Public\\'   # where programs put an extension; a person who loads one keeps it elsewhere
$JsonReader = $null
# ConvertFrom-Json fails on names that differ only in case, and browsers' files have them.
function Read-JsonFile([string]$Path) {
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf -ErrorAction SilentlyContinue)) { return $null }
    if (-not $script:JsonReader) {
        Add-Type -AssemblyName System.Web.Extensions
        $script:JsonReader = New-Object Web.Script.Serialization.JavaScriptSerializer
        $script:JsonReader.MaxJsonLength = [int]::MaxValue; $script:JsonReader.RecursionLimit = 500
    }
    # the browser may be running and writing
    $fs = New-Object IO.FileStream $Path, ([IO.FileMode]::Open), ([IO.FileAccess]::Read), ([IO.FileShare]'ReadWrite, Delete')
    try { $rd = New-Object IO.StreamReader $fs; $script:JsonReader.DeserializeObject($rd.ReadToEnd()) } finally { $fs.Dispose() }
}
function Get-JsonValue($O, [string[]]$Keys) {
    foreach ($k in $Keys) {
        if ($O -isnot [Collections.IDictionary] -or -not $O.ContainsKey($k)) { return $null }
        $O = $O[$k]
    }
    $O
}
# The name in the language of the extension: a manifest often has only "__MSG_appName__".
function Get-ExtensionName($Manifest, [string]$Dir, [string]$Id) {
    $n = [string](Get-JsonValue $Manifest 'name')
    if ($n -match '^__MSG_(.+)__$') {
        $key = $Matches[1]; $n = ''
        foreach ($l in @([string](Get-JsonValue $Manifest 'default_locale'), 'en', 'en_US') | Where-Object { $_ }) {
            try { $m = Read-JsonFile (Join-Path $Dir "_locales\$l\messages.json") } catch { continue }
            if (-not $m) { continue }
            $k = @($m.Keys | Where-Object { $_ -ieq $key })[0]
            if ($k) { $n = [string](Get-JsonValue $m $k, 'message') }
            if ($n) { break }
        }
    }
    if ($n) { Short $n 80 } else { $Id }
}
# What it may do, in words; '' when nothing that matters.
function Get-ExtensionAccess($Manifest) {
    $all = @(@(Get-JsonValue $Manifest 'permissions') + @(Get-JsonValue $Manifest 'host_permissions') | Where-Object { $_ -is [string] })
    foreach ($c in @(Get-JsonValue $Manifest 'content_scripts')) { $all += @(@(Get-JsonValue $c 'matches') | Where-Object { $_ }) }
    $o = @()
    if (@($all | Where-Object { $_ -match '^(<all_urls>|(\*|https?)://\*/\*?)$' }).Count) { $o += 'читає всі сайти' }
    if ($all -contains 'cookies') { $o += 'cookies (входи на сайти)' }
    if (@($all | Where-Object { $_ -in 'webRequest', 'declarativeNetRequest', 'debugger', 'proxy' }).Count) { $o += 'керує мережевими запитами' }
    if ($all -contains 'nativeMessaging') { $o += 'звʼязок із програмою на компʼютері' }
    $o -join ', '
}
function Get-ChromiumProfiles([string]$UserHome) {
    foreach ($b in $BrowserRoots.Keys) {
        $root = Join-Path $UserHome $BrowserRoots[$b]
        if (-not (Test-Path -LiteralPath $root -ErrorAction SilentlyContinue)) { continue }
        foreach ($d in @($root) + @(Get-ChildItem -LiteralPath $root -Directory -Force -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })) {
            if ((Test-Path -LiteralPath (Join-Path $d 'Secure Preferences')) -or (Test-Path -LiteralPath (Join-Path $d 'Preferences'))) { [pscustomobject]@{ Browser = $b; Dir = $d } }
        }
    }
}
# "location" says how it got there: 1 the store or a file, 2 3 6 another program, 4 8 a folder, 7 9 a policy, 5 10 a
# part of the browser. "cws-info" is what the store told the browser: violation 1 malware, 2 against the rules.
function Get-ChromiumExtensions([string]$Dir, [string]$Browser, [string]$User) {
    $seen = @{}
    foreach ($f in 'Secure Preferences', 'Preferences') {
        $set = Get-JsonValue (Read-JsonFile (Join-Path $Dir $f)) 'extensions', 'settings'
        if ($set -isnot [Collections.IDictionary]) { continue }
        foreach ($id in @($set.Keys)) {
            $x = $set[$id]
            $loc = Get-JsonValue $x 'location'
            if ($seen.ContainsKey($id) -or $null -eq $loc -or [int]$loc -in 5, 10) { continue }
            $seen[$id] = 1
            $path = [string](Get-JsonValue $x 'path')
            if (-not $path) { continue }
            if (-not [IO.Path]::IsPathRooted($path)) { $path = Join-Path (Join-Path $Dir 'Extensions') $path }
            $man = Get-JsonValue $x 'manifest'
            if (-not $man) { try { $man = Read-JsonFile (Join-Path $path 'manifest.json') } catch { } }
            $url = [string](Get-JsonValue $man 'update_url')
            $off = Get-JsonValue $x 'disable_reasons'
            $state = Get-JsonValue $x 'state'
            $bad = 0
            foreach ($v in (Get-JsonValue $x 'cws-info', 'violation-type'), (Get-JsonValue $x 'blacklist_state'), (Get-JsonValue $x 'blocklist_state')) { if ($v -is [int] -and $v -gt 0 -and ($bad -eq 0 -or $v -lt $bad)) { $bad = $v } }
            [pscustomobject]@{
                Browser = $Browser; User = $User; Profile = (Split-Path $Dir -Leaf); Name = (Get-ExtensionName $man $path $id); Id = $id
                Version = [string](Get-JsonValue $man 'version')
                Source  = $(switch ([int]$loc) { { $_ -in 4, 8 } { 'folder' } { $_ -in 7, 9 } { 'policy' } { $_ -in 2, 3, 6 } { 'program' } default { 'file' } })
                Store   = [bool]((Get-JsonValue $x 'from_webstore') -eq $true -or $url -match $StoreRx)
                Enabled = -not (($off -is [int] -and $off -ne 0) -or ($off -is [array] -and $off.Count) -or ($state -is [int] -and $state -ne 1))
                Bad     = $bad; Access = (Get-ExtensionAccess $man); Path = $path
            }
        }
    }
}
# Firefox accepts only extensions that Mozilla has signed (signedState 1 and up); others work in special editions.
function Get-FirefoxExtensions([string]$UserHome, [string]$User) {
    foreach ($d in @(Get-ChildItem -LiteralPath (Join-Path $UserHome 'AppData\Roaming\Mozilla\Firefox\Profiles') -Directory -Force -ErrorAction SilentlyContinue)) {
        foreach ($a in @(Get-JsonValue (Read-JsonFile (Join-Path $d.FullName 'extensions.json')) 'addons')) {
            if ((Get-JsonValue $a 'type') -ne 'extension' -or [string](Get-JsonValue $a 'location') -match '^app-(builtin|system)') { continue }
            $sg = Get-JsonValue $a 'signedState'
            $how = [string](Get-JsonValue $a 'installTelemetryInfo', 'source')
            [pscustomobject]@{
                Browser = 'Firefox'; User = $User; Profile = $d.Name; Name = (Short ([string]$(if ($n = Get-JsonValue $a 'defaultLocale', 'name') { $n } else { Get-JsonValue $a 'id' })) 80); Id = [string](Get-JsonValue $a 'id')
                Version = [string](Get-JsonValue $a 'version')
                Source  = $(if ($how -eq 'enterprise-policy') { 'policy' } elseif ($how -match 'temporary') { 'folder' } elseif ((Get-JsonValue $a 'foreignInstall') -eq $true) { 'program' } else { 'file' })
                Store   = [bool]($sg -is [int] -and $sg -ge 1)
                Enabled = [bool](Get-JsonValue $a 'active')
                Bad     = $(if ((Get-JsonValue $a 'blocklistState') -eq 2) { 1 } else { 0 })
                Access  = (Get-ExtensionAccess @{ permissions = @(@(Get-JsonValue $a 'userPermissions', 'permissions') + @(Get-JsonValue $a 'userPermissions', 'origins')) }); Path = [string](Get-JsonValue $a 'path')
            }
        }
    }
}
# $Managed: a work computer in a domain, where policies are normal.
function Get-ExtensionFindings($Rows, [bool]$Managed) {
    foreach ($x in @($Rows | Where-Object { $_ })) {
        $item = '{0} ({1}): {2}{3}' -f $x.Browser, $x.User, $x.Name, $(if ($x.Name -ne $x.Id) { ' [' + $x.Id + ']' } else { '' })
        $can = $(if ($x.Access) { ' Може: {0}.' -f $x.Access } else { '' })
        $sev = ''; $txt = ''
        if ($x.Bad -eq 1) { $sev = $(if ($x.Enabled) { 'high' } else { 'review' }); $txt = 'Магазин розширень позначив його як шкідливе. Видаліть його.' }
        elseif (-not $x.Enabled) { continue }
        elseif ("$($x.Name)" -match $ProxyRx) { [pscustomobject]@{ Severity = 'high'; Category = 'Продаж інтернет-каналу'; Item = $item; Detail = 'Розширення браузера ' + $ProxyText }; continue }
        elseif ($x.Source -eq 'folder') {
            if ($x.Browser -ne 'Firefox' -and -not (Test-Path -LiteralPath $x.Path -ErrorAction SilentlyContinue)) { continue }
            if ($x.Path -match $ExtDropRx) { $sev = 'high'; $txt = 'Завантажено не з магазину, а з папки {0}. Так у браузер ставлять викрадачів паролів і входів. Видаліть його й цю папку.' -f $x.Path }
            else { $sev = 'review'; $txt = 'Завантажено не з магазину, а з папки {0}. Так роблять, коли самі пишуть розширення. Якщо це не ви, видаліть.' -f $x.Path }
        }
        elseif ($x.Source -eq 'policy' -and -not $Managed) { $sev = 'review'; $txt = 'Встановлено примусово, через політику, тож у браузері його не можна видалити. Так буває на робочих компʼютерах; на домашньому так закріплюються рекламні й шкідливі розширення.' }
        elseif ($x.Bad -eq 2) { $sev = 'review'; $txt = 'Магазин зняв його за порушення правил. Краще видаліть.' }
        elseif (-not $x.Store) { $sev = 'review'; $txt = $(if ($x.Source -eq 'program') { 'Його додала інша програма, і воно не з магазину.' } else { 'Воно не з магазину розширень.' }) + ' Якщо ви його не знаєте, видаліть.' }
        if ($sev) { [pscustomobject]@{ Severity = $sev; Category = 'Розширення браузера'; Item = $item; Detail = $txt + $can } }
    }
}
$ExtRows = @()
foreach ($u in $UserDirs) {
    foreach ($p in @(Get-ChromiumProfiles $u.FullName)) { try { $ExtRows += @(Get-ChromiumExtensions $p.Dir $p.Browser $u.Name) } catch { $Notes.Add(('Розширення {0}, профіль {1}: {2}' -f $p.Browser, (Split-Path $p.Dir -Leaf), $_.Exception.Message)) } }
    try { $ExtRows += @(Get-FirefoxExtensions $u.FullName $u.Name) } catch { $Notes.Add('Розширення Firefox: ' + $_.Exception.Message) }
}
$ExtRows = @($ExtRows | Where-Object { $_ })
Save-Csv $ExtRows 'browser_extensions.csv'
foreach ($f in @(Get-ExtensionFindings $ExtRows $InDomain)) { Add-Sec $f.Severity $f.Category $f.Item $f.Detail }
if ($ExtRows.Count) { Add-Sec 'info' 'Розширення браузера' 'Переглянуто' ('{0}. Повний список у browser_extensions.csv.' -f ((@($ExtRows | Group-Object Browser | ForEach-Object { '{0}: {1}, з них увімкнено {2}' -f $_.Name, $_.Count, @($_.Group | Where-Object { $_.Enabled }).Count })) -join '; ')) }
# a browser shortcut changed so that it loads an extension from a folder at every start
function Get-ShortcutExtension([string]$Target, [string]$Arguments) {
    if ($Target -match '\\(chrome|msedge|brave|vivaldi|opera|launcher|browser|chromium)\.exe$' -and $Arguments -match '--load-extension=("[^"]+"|\S+)') { $Matches[1].Trim('"') }
}
if ($Shell) {
    $lnkDirs = @("$env:ProgramData\Microsoft\Windows\Start Menu\Programs", "$env:PUBLIC\Desktop") + @($UserDirs | ForEach-Object { foreach ($s in 'Desktop', 'AppData\Roaming\Microsoft\Windows\Start Menu\Programs', 'AppData\Roaming\Microsoft\Internet Explorer\Quick Launch\User Pinned\TaskBar') { Join-Path $_.FullName $s } })
    foreach ($d in $lnkDirs) {
        foreach ($f in @(Get-ChildItem -LiteralPath $d -File -Force -Filter '*.lnk' -ErrorAction SilentlyContinue)) {
            try { $lnk = $Shell.CreateShortcut($f.FullName); $dir = Get-ShortcutExtension $lnk.TargetPath $lnk.Arguments } catch { continue }
            if ($dir) { Add-Sec $(if ($dir -match $ExtDropRx) { 'high' } else { 'review' }) 'Розширення браузера' ('Ярлик ' + $f.FullName) ('Ярлик змінено: щоразу, коли браузер відкривають через нього, він завантажує розширення з папки {0}. Так роблять викрадачі паролів. Видаліть ярлик і створіть новий.' -f $dir) }
        }
    }
}
# forced by a policy, also when the browser has not put them in yet
if (-not $InDomain) {
    foreach ($pb in @('Chrome', 'Google\Chrome'), @('Edge', 'Microsoft\Edge'), @('Brave', 'BraveSoftware\Brave')) {
        foreach ($hive in @('HKLM:\SOFTWARE') + @($UserSids | ForEach-Object { "Registry::HKEY_USERS\$_\Software" })) {
            foreach ($v in @(Get-RegList "$hive\Policies\$($pb[1])\ExtensionInstallForcelist")) {
                $id = ([string]$v -split ';')[0]; $url = ([string]$v -split ';')[1]
                if (-not $id) { continue }
                $own = $url -and $url -notmatch $StoreRx
                Add-Sec $(if ($own) { 'high' } else { 'review' }) 'Розширення браузера' ('{0}: примусове встановлення {1}' -f $pb[0], $id) ('Політика ставить це розширення сама й не дає видалити{0}. На домашньому компʼютері так роблять рекламні й шкідливі програми.' -f $(if ($own) { ", і бере його не з магазину: $url" } else { '' }))
            }
        }
    }
}

# --- somebody else's access: Windows users, administrators, Remote Desktop, remote control programs
function Get-AccountFindings($Users, [string[]]$AdminSids, [string[]]$HiddenNames, [hashtable]$NewSids) {
    foreach ($u in $Users) {
        if (-not $u.Enabled) { continue }
        $sid = [string]$u.Sid; $isAdm = $AdminSids -contains $sid; $rid = ($sid -split '-')[-1]
        $adm = if ($isAdm) { ' з правами адміністратора' } else { '' }
        if ($rid -eq '500') { [pscustomobject]@{ Severity = 'review'; Item = 'Увімкнено вбудованого адміністратора: ' + $u.Name; Detail = 'Зазвичай він вимкнений. Якщо його вмикали не ви, хтось лишив собі вхід.' } }
        elseif ($rid -eq '501') { [pscustomobject]@{ Severity = 'review'; Item = 'Увімкнено гостя: ' + $u.Name; Detail = 'У Windows 10 і 11 гість завжди вимкнений: його хтось увімкнув.' } }
        # programs that make themselves a hidden user: VMware, NVIDIA, SQL Server...
        elseif ($HiddenNames -contains $u.Name -and $u.Name -notmatch '^(__vmware|UpdatusUser|HomeGroupUser|ASPNET|IUSR|SQL|postgres|WsiAccount|sshd|cyg_server|LogMeIn|CodeMeter)') {
            [pscustomobject]@{ Severity = $(if ($isAdm) { 'high' } else { 'review' }); Item = 'Прихований користувач: ' + $u.Name; Detail = ('Обліковий запис{0} сховано з екрана входу. Трояни створюють таких, щоб заходити на ноутбук здалеку.' -f $adm) }
        }
        elseif ($NewSids.ContainsKey($sid)) { [pscustomobject]@{ Severity = 'review'; Item = 'Новий користувач: ' + $u.Name; Detail = ('Обліковий запис{0}, {1}. Якщо його створювали не ви, вилучіть.' -f $adm, $NewSids[$sid]) } }
    }
}
function Get-AdminSids {
    $name = ((New-Object Security.Principal.SecurityIdentifier 'S-1-5-32-544').Translate([Security.Principal.NTAccount]).Value -split '\\')[-1]
    foreach ($m in @(([ADSI]"WinNT://$env:COMPUTERNAME/$name,group").psbase.Invoke('Members'))) {
        (New-Object Security.Principal.SecurityIdentifier ([byte[]]$m.GetType().InvokeMember('objectSid', 'GetProperty', $null, $m, $null)), 0).Value
    }
}
$WinUsers = @(Invoke-Safe 'Користувачі Windows' { Get-CimInstance Win32_UserAccount -Filter 'LocalAccount=True' -ErrorAction Stop | ForEach-Object { [pscustomobject]@{ Name = $_.Name; Sid = $_.SID; Enabled = -not $_.Disabled } } })
$AdminSids = @(Invoke-Safe 'Група адміністраторів' { Get-AdminSids })
$HiddenUsers = @()
$ul = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Winlogon\SpecialAccounts\UserList' -ErrorAction SilentlyContinue
if ($ul) { $HiddenUsers = @($ul.PSObject.Properties | Where-Object { $_.Name -notmatch '^PS(Path|ParentPath|ChildName|Drive|Provider)$' -and [string]$_.Value -eq '0' } | ForEach-Object { $_.Name }) }
# The Security log says who was added; the first two days after Windows was installed are the owner's own setup.
$NewSids = @{}
$afterSetup = if ($os.InstallDate -is [datetime] -and $os.InstallDate.AddDays(2) -gt $Since) { $os.InstallDate.AddDays(2) } else { $Since }
foreach ($e in @(Get-Events @{ LogName = 'Security'; Id = 4720, 4732; StartTime = $afterSetup } 200 | Sort-Object TimeCreated)) {
    try {
        if ($e.Id -eq 4720) { $NewSids[[string]$e.Properties[2].Value] = 'створено ' + (Format-When $e.TimeCreated) }
        elseif ([string]$e.Properties[4].Value -eq 'S-1-5-32-544' -and -not $NewSids.ContainsKey([string]$e.Properties[1].Value)) { $NewSids[[string]$e.Properties[1].Value] = 'став адміністратором ' + (Format-When $e.TimeCreated) }
    } catch { }
}
foreach ($x in @(Get-AccountFindings $WinUsers $AdminSids $HiddenUsers $NewSids)) { Add-Sec $x.Severity 'Чужий доступ' $x.Item $x.Detail }
$onUsers = @($WinUsers | Where-Object { $_.Enabled })
if ($onUsers.Count) { Add-Sec 'info' 'Користувачі Windows' ((@($onUsers | ForEach-Object { $_.Name + $(if ($AdminSids -contains $_.Sid) { ' (адміністратор)' } else { '' }) })) -join ', ') 'Увімкнені облікові записи. Тут мають бути лише ваші.' }

$tsKey = Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Control\Terminal Server' -ErrorAction SilentlyContinue
$tsPol = Get-ItemProperty 'HKLM:\SOFTWARE\Policies\Microsoft\Windows NT\Terminal Services' -ErrorAction SilentlyContinue
$rdpDeny = if ($null -ne $tsPol.fDenyTSConnections) { $tsPol.fDenyTSConnections } else { $tsKey.fDenyTSConnections }
if ($null -ne $rdpDeny -and [int]$rdpDeny -eq 0) { Add-Sec 'review' 'Чужий доступ' 'Віддалений робочий стіл увімкнено' 'До ноутбука можна зайти з іншого компʼютера. Якщо ви цим не користуєтеся, вимкніть: Параметри → Система → Віддалений робочий стіл.' }
$tsDll = [Environment]::ExpandEnvironmentVariables([string](Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Services\TermService\Parameters' -ErrorAction SilentlyContinue).ServiceDll)
$rdpWrap = Join-Path $env:ProgramFiles 'RDP Wrapper'
if ($tsDll -and $tsDll -notmatch '\\System32\\termsrv\.dll$') { Add-Sec 'high' 'Чужий доступ' 'Службу віддаленого робочого столу підмінено' "$tsDll замість termsrv.dll. Так роблять RDP Wrapper і трояни, щоб хтось заходив на ноутбук непомітно для вас. Якщо ви не ставили це самі, це чужий доступ." }
elseif (Test-Path -LiteralPath $rdpWrap) { Add-Sec 'review' 'Чужий доступ' $rdpWrap 'Папка RDP Wrapper: програма дозволяє заходити на ноутбук здалеку, поки ним користуються. Її ставлять і трояни.' }
$rdpIn = @(Get-Events @{ LogName = 'Microsoft-Windows-TerminalServices-LocalSessionManager/Operational'; Id = 21, 25; StartTime = $Since } 500 | Where-Object { $_.Properties.Count -ge 3 -and [string]$_.Properties[2].Value -match '^[0-9a-fA-F]*[.:][0-9a-fA-F.:%]+$' })
if ($rdpIn.Count) { Add-Sec 'review' 'Чужий доступ' 'На ноутбук заходили через віддалений робочий стіл' ('Разів: {0}, востаннє {1}, з адрес: {2}' -f $rdpIn.Count, (Format-When ($rdpIn | Sort-Object TimeCreated | Select-Object -Last 1).TimeCreated), ((@($rdpIn | ForEach-Object { [string]$_.Properties[2].Value } | Select-Object -Unique | Select-Object -First 5)) -join ', ')) }

$RemoteTools = [ordered]@{
    'AnyDesk' = 'anydesk'; 'TeamViewer' = 'teamviewer'; 'RustDesk' = 'rustdesk'; 'Remote Manipulator System (RMS)' = 'rutserv|rfusclient|rmanservice|remote manipulator'
    'Ammyy Admin' = 'ammyy'; 'AeroAdmin' = 'aeroadmin'; 'Radmin' = 'radmin(?! ?vpn)|rserver3'; 'VNC' = 'ultravnc|uvnc|tightvnc|tvnserver|realvnc|winvnc|vncserver'
    'LiteManager' = 'litemanager|romserver|romfusclient'; 'Supremo' = '\bsupremo'; 'ScreenConnect' = 'screenconnect|connectwise control'; 'Splashtop' = 'splashtop'
    'MeshAgent' = 'mesh ?agent'; 'NetSupport' = 'netsupport'; 'DWAgent' = 'dwagent'; 'Getscreen' = 'getscreen'; 'UltraViewer' = 'ultraviewer'
    'Chrome Remote Desktop' = 'chromoting|chrome remote desktop'; 'Parsec' = '\bparsec'; 'LogMeIn' = 'logmein(?! ?hamachi)'; 'SimpleHelp' = 'simplehelp|simple-help'; 'Atera' = '\batera'
}
# $Entries: one text per installed program, service and running process ("app|...", "service|...", "process|...")
function Get-RemoteTools([string[]]$Entries) {
    foreach ($k in $RemoteTools.Keys) {
        $m = @($Entries | Where-Object { $_ -match $RemoteTools[$k] })
        if (-not $m.Count) { continue }
        $installed = @($m | Where-Object { $_ -like 'app|*' }).Count -gt 0
        # a trojan brings these along without an entry in the list of programs
        [pscustomobject]@{ Name = $k; Installed = $installed; Hidden = (-not $installed -and $k -match 'RMS|MeshAgent|NetSupport|LiteManager'); Where = (($m[0] -split '\|', 2)[1]) }
    }
}
$RemoteFound = @(Get-RemoteTools (@($Apps | ForEach-Object { 'app|' + $_.DisplayName }) + @($Services | ForEach-Object { 'service|{0} {1} {2}' -f $_.Name, $_.DisplayName, $_.PathName }) +
            @(Get-Process -ErrorAction SilentlyContinue | Select-Object -ExpandProperty ProcessName -Unique | ForEach-Object { 'process|' + $_ })))
foreach ($t in $RemoteFound) {
    if ($t.Hidden) { Add-Sec 'high' 'Чужий доступ' ('Програма віддаленого керування {0}' -f $t.Name) ('Її немає в списку встановлених програм, але вона є в системі: {0}. Так її приносять трояни, щоб керувати ноутбуком здалеку.' -f $t.Where) }
    else { Add-Sec 'review' 'Чужий доступ' ('Програма віддаленого керування {0}' -f $t.Name) 'Дає керувати ноутбуком здалеку. Якщо її ставили не ви й не той, кому ви довіряєте, видаліть.' }
}

# --- hosts file, network adapters, DNS cache
$HostsLines = @(Get-Content -LiteralPath "$env:windir\System32\drivers\etc\hosts" -ErrorAction SilentlyContinue | ForEach-Object { ($_ -replace '#.*$', '').Trim() } | Where-Object { $_ })
Save-Text 'hosts.txt' $HostsLines
if ($HostsLines.Count) {
    $hAv = @($HostsLines | Where-Object { $_ -match 'kaspersky|eset|malwarebytes|avast|avg\.com|bitdefender|norton|drweb|virustotal|wdcp|smartscreen|defender|update\.microsoft' })
    $hMs = @($HostsLines | Where-Object { $_ -match 'microsoft|windows|msft|live\.com|activation|licensing' })
    if ($hAv.Count) { Add-Sec 'high' 'Файл hosts' 'блокує сайти антивірусів чи оновлень' (($hAv | Select-Object -First 6) -join '; ') }
    if ($hMs.Count) { Add-Sec 'review' 'Файл hosts' 'блокує сервери Microsoft' ('рядків: {0}, наприклад {1}. Так роблять активатори й програми «для приватності».' -f $hMs.Count, (($hMs | Select-Object -First 4) -join '; ')) }
    if (-not $hAv.Count -and -not $hMs.Count) { Add-Sec 'info' 'Файл hosts' ('власних рядків: {0}' -f $HostsLines.Count) (($HostsLines | Select-Object -First 6) -join '; ') }
}
foreach ($a in @(Invoke-Safe 'Get-NetAdapter' { Get-NetAdapter -IncludeHidden -ErrorAction Stop })) {
    if ($a.InterfaceDescription -match 'TAP-Win') { Add-Sec 'review' 'Мережа' $a.InterfaceDescription 'Адаптер TAP: його використовує емулятор KMS у KMSAuto, а також VPN на основі OpenVPN.' }
}
foreach ($e in @(Get-DnsClientCache -ErrorAction SilentlyContinue | ForEach-Object { $_.Entry } | Sort-Object -Unique)) {
    if ($e -match $PoolRx) { Add-Sec 'high' 'Кеш DNS' $e 'нещодавно зверталися до адреси майнінг-пулу' }
    elseif ($e -match '(^|\.)kms|activated\.win|massgrave|ratiborus|kmspico') { Add-Sec 'activator' 'Кеш DNS' $e 'нещодавно зверталися до адреси, повʼязаної з активацією' }
}

# --- running processes (run again after sampling: some miners start only when the PC is idle)
$SysProcDirs = @{
    'svchost.exe' = 'System32|SysWOW64'; 'csrss.exe' = 'System32'; 'lsass.exe' = 'System32'; 'services.exe' = 'System32'; 'smss.exe' = 'System32'
    'wininit.exe' = 'System32'; 'winlogon.exe' = 'System32'; 'dwm.exe' = 'System32'; 'taskhostw.exe' = 'System32'; 'sihost.exe' = 'System32'
    'conhost.exe' = 'System32'; 'spoolsv.exe' = 'System32'; 'audiodg.exe' = 'System32'; 'dllhost.exe' = 'System32|SysWOW64'
    'rundll32.exe' = 'System32|SysWOW64'; 'runtimebroker.exe' = 'System32'; 'ctfmon.exe' = 'System32|SysWOW64'; 'fontdrvhost.exe' = 'System32'
    'searchindexer.exe' = 'System32'; 'wmiprvse.exe' = 'System32\\wbem|SysWOW64\\wbem'; 'explorer.exe' = ''
}
function Test-Processes {
    foreach ($p in @(Get-CimInstance Win32_Process -Property ProcessId, Name, ExecutablePath, CommandLine -ErrorAction SilentlyContinue)) {
        if ($p.ProcessId -eq $PID) { continue }
        $name = [string]$p.Name; $path = [string]$p.ExecutablePath -replace '^\\\\\?\\', ''; $cmd = [string]$p.CommandLine   # "\\?\C:\Windows\..." is the same folder
        $item = '{0} (pid {1})' -f $name, $p.ProcessId
        if ("$name $path $cmd" -match $MinerRx -or $cmd -match $MinerCmdRx) { Add-Sec 'high' 'Процес' $item "схоже на майнер: $cmd" }
        elseif ("$name $path" -match $ActRx) { Add-Sec 'activator' 'Процес' $item "$path $cmd" }
        $exp = $SysProcDirs[$name.ToLower()]
        if ($null -ne $exp -and $path) {
            $dir = Split-Path $path -Parent
            $ok = $false
            if ($dir.StartsWith($env:windir, [StringComparison]::OrdinalIgnoreCase)) {
                $rel = $dir.Substring($env:windir.Length).TrimStart('\')
                $ok = if ($exp -eq '') { $rel -eq '' } else { $rel -match "^($exp)$" }
            }
            if (-not $ok) { Add-Sec 'high' 'Процес' $item "системна назва процесу, але запущено з незвичної папки: $path" }
        }
        if ($name -ieq 'MsMpEng.exe' -and $path -and $path -notmatch 'Windows Defender') { Add-Sec 'high' 'Процес' $item "підроблений процес Defender: $path" }
        if ($path -and $path -match $UserWritableRx) {
            $sig = Get-Sig $path
            if ($sig.Status -ne 'Valid') { Add-Sec 'review' 'Процес' $item ('запущено з папки користувача, {0}: {1}' -f $(if ($sig.Status -eq 'Missing') { 'а самого файлу за цим шляхом не видно' } else { 'файл ' + (Get-SigText $sig.Status) }), $cmd) }
        }
        if (($name -replace '\.exe$', '') -match $ScriptHostRx -and $cmd -match $RiskyArgRx) { Add-Sec 'review' 'Процес' $item "інтерпретатор скриптів із підозрілими параметрами: $cmd" }
    }
}
Test-Processes

# --- network connections: snapshot now, every minute while sampling, and at the end
$NetSeen = @{}
function Update-NetSeen {
    $names = @{}
    foreach ($p in Get-Process -ErrorAction SilentlyContinue) { $names[$p.Id] = $p.ProcessName }
    $now = Format-When (Get-Date) 'HH:mm:ss'
    foreach ($c in @(Get-NetTCPConnection -State Established -ErrorAction SilentlyContinue)) {
        $k = '{0}|{1}|{2}' -f $c.OwningProcess, $c.RemoteAddress, $c.RemotePort
        if ($NetSeen.ContainsKey($k)) { $NetSeen[$k].LastSeen = $now; $NetSeen[$k].Times++ }
        else { $NetSeen[$k] = [pscustomobject]@{ Process = $names[[int]$c.OwningProcess]; Pid = $c.OwningProcess; RemoteAddress = $c.RemoteAddress; RemotePort = $c.RemotePort; FirstSeen = $now; LastSeen = $now; Times = 1 } }
    }
}
Update-NetSeen

# --- Lenovo BIOS settings (thermal mode etc.), read-only
if ($cs.Manufacturer -match 'LENOVO') {
    $LenovoBios = @(Invoke-Safe 'Lenovo_BiosSetting' { Get-CimInstance -Namespace root\wmi -ClassName Lenovo_BiosSetting | ForEach-Object { $_.CurrentSetting } | Where-Object { $_ } })
    if ($LenovoBios.Count) { Save-Text 'lenovo_bios_settings.txt' $LenovoBios }
}
# HP business laptops: only the settings about heat, fan and power (the class also lists passwords' state)
$HpBios = @()
if ($cs.Manufacturer -match '^(HP|Hewlett)') {
    $HpBios = @(try { Get-CimInstance -Namespace 'root\HP\InstrumentedBIOS' -ClassName HPBIOS_BIOSSetting -OperationTimeoutSec 20 -ErrorAction Stop |
                Where-Object { $_.Name -match 'Fan|Thermal|Cool|Turbo|Speed|Performance|Battery Health' -and $_.Name -notmatch 'Password' } | ForEach-Object { '{0} = {1}' -f $_.Name, $(if ($_.CurrentValue) { $_.CurrentValue } else { $_.Value }) } } catch { })
    if ($HpBios.Count) { Save-Text 'hp_bios_settings.txt' $HpBios }
}

# ------------------------------------------------------------------ 7. sampler
# PDH with English counter names (PdhAddEnglishCounter) works on any Windows display
# language and without admin rights. WMI is the fallback if PDH is unavailable.
# C# helper shared with monitor.ps1: PDH sampler, idle time, power throttling opt-out, stress test, freeze watch.
$PdhSource = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'HeatDiag.cs'))

$C = [ordered]@{
    CpuTime   = '\Processor Information(_Total)\% Processor Time'
    CpuUtil   = '\Processor Information(_Total)\% Processor Utility'
    CpuPerf   = '\Processor Information(_Total)\% Processor Performance'
    CpuBase   = '\Processor Information(_Total)\Processor Frequency'
    CpuActual = '\Processor Information(_Total)\Actual Frequency'
    CpuLimit  = '\Processor Information(_Total)\% Performance Limit'
    CpuFlags  = '\Processor Information(_Total)\Performance Limit Flags'
    CpuDpc    = '\Processor Information(_Total)\% DPC Time'
    CpuInt    = '\Processor Information(_Total)\% Interrupt Time'
    CoreTime  = '\Processor Information(*)\% Processor Time'
    RunQueue  = '\System\Processor Queue Length'
    TzHp      = '\Thermal Zone Information(*)\High Precision Temperature'
    TzTemp    = '\Thermal Zone Information(*)\Temperature'
    TzPassive = '\Thermal Zone Information(*)\% Passive Limit'
    TzReason  = '\Thermal Zone Information(*)\Throttle Reasons'
    Energy    = '\Energy Meter(*)\Power'
    PowerM    = '\Power Meter(*)\Power'
    MemAvail  = '\Memory\Available MBytes'
    MemCommit = '\Memory\% Committed Bytes In Use'
    MemPages  = '\Memory\Pages/sec'
    MemReads  = '\Memory\Page Reads/sec'
    DiskIdle  = '\PhysicalDisk(_Total)\% Idle Time'
    DiskLat   = '\PhysicalDisk(_Total)\Avg. Disk sec/Transfer'
    DiskQueue = '\PhysicalDisk(_Total)\Current Disk Queue Length'
    DiskBytes = '\PhysicalDisk(_Total)\Disk Bytes/sec'
    Gpu       = '\GPU Engine(*)\Utilization Percentage'
    ProcId    = '\Process(*)\ID Process'
    ProcCpu   = '\Process(*)\% Processor Time'
    ProcIo    = '\Process(*)\IO Data Bytes/sec'
    ProcWr    = '\Process(*)\IO Write Bytes/sec'
}

$NativeOk = $false
try {
    if (-not ('HeatDiag.PdhSampler' -as [type])) { Add-Type -TypeDefinition $PdhSource -ErrorAction Stop }
    $NativeOk = $true
    Save-OneOffActive ((Get-Date).AddMinutes($Minutes + $StressMinutes + $CoolMinutes + 30))
} catch { $Notes.Add('Не вдалося скомпілювати допоміжний код (заміри PDH, час бездіяльності): ' + $_.Exception.Message) }
# Real CPU temperature and the fan through LibreHardwareMonitor, only if the PawnIO driver is already installed (the
# monitor tab installs it). This check never installs drivers itself. Without the driver the maker's own interface
# is still asked: with admin rights many Legion, HP, Asus and Acer laptops give the fan speed and a CPU temperature.
$Lhm = $null; $LhmFull = $false; $Maker = $null   # $Maker: what the laptop itself answered, also when that is nothing
$LhmDir = Join-Path $PSScriptRoot 'tools\lhm'
if ((Test-Path -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\PawnIO') -and (Test-Path -LiteralPath (Join-Path $LhmDir 'LibreHardwareMonitorLib.dll')) -and (Test-Path -LiteralPath (Join-Path $PSScriptRoot 'lhm.ps1'))) {
    try { . (Join-Path $PSScriptRoot 'lhm.ps1'); $Lhm = Initialize-Lhm $LhmDir; $LhmFull = $true }
    catch { $Notes.Add('LibreHardwareMonitor не запустився: ' + $_.Exception.Message) }
}
if (-not $Lhm -and $NativeOk -and (Test-Path -LiteralPath (Join-Path $PSScriptRoot 'lhm.ps1'))) {
    try {
        . (Join-Path $PSScriptRoot 'lhm.ps1'); $only = Initialize-MakerOnly
        if ($only) { $Maker = $only.Maker; Save-Text 'laptop_sensors.txt' (Get-LhmInventory $only); if ($Maker.Sources.Count) { $Lhm = $only } }
    } catch { }
} elseif ($Lhm -and $Lhm.Maker) { $Maker = $Lhm.Maker; try { Save-Text 'laptop_sensors.txt' (Get-LhmInventory $Lhm) } catch { } }
$GpuKinds = @{ integrated = $false; discrete = $false }
$GpuList = @()
if ($NativeOk) {
    try { [void][HeatDiag.Gpus]::Refresh(); $GpuList = @([HeatDiag.Gpus]::Describe()) } catch { }
    foreach ($x in $GpuList) { $GpuKinds[($x -split ':')[0]] = $true }
}
if ($NativeOk) {
    # Run at full speed even with the console minimized (ui.ps1 starts it that way), and keep the sampler on time.
    if (-not [HeatDiag.Native]::NoPowerThrottling()) { $Notes.Add('Не вдалося вимкнути для цього процесу енергозбереження Windows (EcoQoS): стрес-тест може навантажити процесор не повністю') }
    try { [Threading.Thread]::CurrentThread.Priority = [Threading.ThreadPriority]::AboveNormal } catch { }
}
$Pdh = $null
$Mode = 'WMI'
if ($NativeOk -and -not $ForceWmi) {
    try {
        $Pdh = New-Object HeatDiag.PdhSampler
        $missing = @($C.Keys | Where-Object { -not $Pdh.Add($C[$_]) })
        if ($missing -contains 'CpuTime' -or $missing -contains 'ProcCpu') { throw ('немає основних лічильників: ' + ($missing -join ', ')) }
        if ($missing.Count) { $Notes.Add('Ці лічильники PDH тут недоступні: ' + ($missing -join ', ')) }
        $null = $Pdh.Collect()
        $Mode = 'PDH'
    } catch {
        $Notes.Add('Заміри PDH недоступні, працюю через WMI: ' + $_.Exception.Message)
        if ($Pdh) { $Pdh.Dispose() }
        $Pdh = $null
    }
}

function Read-Series([string]$Key) {
    if ($Pdh -and $Pdh.Has($C[$Key])) { return $Pdh.Read($C[$Key]) }
    $null
}
function Get-SeriesValue($Series, [int]$Index) {
    if ($Series -and $Index -lt $Series.Values.Length) {
        $v = $Series.Values[$Index]
        if (-not [double]::IsNaN($v)) { return $v }
    }
    $null
}
function Read-Total([string]$Key) { Get-SeriesValue (Read-Series $Key) 0 }

function Add-ThermalMetrics($M, $Zones) {
    if (-not $Zones.Count) { return }
    $temps = @(); $pass = @(); $reason = 0; $detail = @()
    foreach ($k in $Zones.Keys) {
        $z = $Zones[$k]
        if ($null -ne $z.T) { $temps += $z.T }
        if ($null -ne $z.P) { $pass += $z.P }
        if ($null -ne $z.R) { $reason = $reason -bor [int]$z.R }
        $detail += '{0}={1}C/{2}%' -f ($k -replace '^\\?_TZ\.', ''), (Num $z.T 1), (Num $z.P 0)
    }
    if ($temps.Count) { $M.TzMaxC = ($temps | Measure-Object -Maximum).Maximum }
    if ($pass.Count) { $M.TzPassiveMin = ($pass | Measure-Object -Minimum).Minimum }
    $M.TzThrottle = $reason
    $M.TzDetail = $detail -join ' '
}

# GPU Engine instances look like pid_1234_luid_0x0_0xABC_phys_0_eng_0_engtype_3D.
# Busy % of an engine = sum over processes; report the busiest engine.
function Measure-Gpu($Names, $Values) {
    $eng = @{}; $byPid = @{}
    for ($i = 0; $i -lt $Names.Count; $i++) {
        $v = [double]$Values[$i]
        # > 1000 %: a counter glitch (Windows sometimes returns values like 3e12), not real load
        if ([double]::IsNaN($v) -or $v -le 0 -or $v -gt 1000) { continue }
        if ($Names[$i] -match '^pid_(\d+)_luid_(.+?)_phys_(\d+)_eng_(\d+)_engtype_(.*)$') {
            $k = '{0}|{1}|{2}|{3}' -f $Matches[2], $Matches[3], $Matches[4], $Matches[5]
            $eng[$k] = [double]$eng[$k] + $v
            $byPid[$Matches[1]] = [double]$byPid[$Matches[1]] + $v
        }
    }
    $r = @{ Max = 0.0; Engine = ''; TopPid = $null; TopPidPct = 0.0 }
    foreach ($k in $eng.Keys) { if ($eng[$k] -gt $r.Max) { $r.Max = [math]::Min(100.0, [double]$eng[$k]); $r.Engine = ($k -split '\|')[3] } }
    foreach ($k in $byPid.Keys) { if ($byPid[$k] -gt $r.TopPidPct) { $r.TopPidPct = $byPid[$k]; $r.TopPid = [int]$k } }
    $r
}

function Get-PdhMetrics {
    $null = $Pdh.Collect()
    $m = @{}
    $m.CpuPct     = Read-Total 'CpuTime'
    $m.UtilPct    = Read-Total 'CpuUtil'
    $m.PerfPct    = Read-Total 'CpuPerf'
    $base         = Read-Total 'CpuBase'
    $actual       = Read-Total 'CpuActual'
    if ($actual -gt 0) { $m.FreqMHz = $actual }
    elseif ($base -and $null -ne $m.PerfPct) { $m.FreqMHz = $base * $m.PerfPct / 100 }
    $m.LimitPct   = Read-Total 'CpuLimit'
    $m.LimitFlags = Read-Total 'CpuFlags'
    $m.DpcPct     = Read-Total 'CpuDpc'
    $m.IntPct     = Read-Total 'CpuInt'
    $m.RunQueue   = Read-Total 'RunQueue'

    $s = Read-Series 'CoreTime'
    if ($s) {
        $mx = $null
        for ($i = 0; $i -lt $s.Names.Length; $i++) {
            $v = $s.Values[$i]
            if ($s.Names[$i] -notmatch '_Total' -and -not [double]::IsNaN($v) -and ($null -eq $mx -or $v -gt $mx)) { $mx = $v }
        }
        $m.CoreMaxPct = $mx
    }

    $zones = [ordered]@{}
    $hp = Read-Series 'TzHp'
    $useHp = $hp -and $hp.Names.Length
    $src = if ($useHp) { $hp } else { Read-Series 'TzTemp' }
    if ($src) {
        for ($i = 0; $i -lt $src.Names.Length; $i++) {
            $v = Get-SeriesValue $src $i
            $t = $null
            if ($v -gt 0) { $t = if ($useHp) { $v / 10 - 273.15 } else { $v - 273.15 } }
            $zones[$src.Names[$i]] = @{ T = $t; P = $null; R = $null }
        }
    }
    foreach ($pair in @(@('TzPassive', 'P'), @('TzReason', 'R'))) {
        $s = Read-Series $pair[0]
        if (-not $s) { continue }
        for ($i = 0; $i -lt $s.Names.Length; $i++) {
            $n = $s.Names[$i]
            if (-not $zones.Contains($n)) { $zones[$n] = @{ T = $null; P = $null; R = $null } }
            $zones[$n][$pair[1]] = Get-SeriesValue $s $i
        }
    }
    Add-ThermalMetrics $m $zones

    $e = Read-Series 'Energy'
    if ($e) {
        for ($i = 0; $i -lt $e.Names.Length; $i++) {
            $v = Get-SeriesValue $e $i
            if ($null -eq $v) { continue }
            $n = ([string]$e.Names[$i]).ToLower()
            if ($n -match '_pkg$') { $m.PkgW = [double]$m.PkgW + $v / 1000 }
            elseif ($n -match '_pp0$') { $m.CoresW = [double]$m.CoresW + $v / 1000 }
            elseif ($n -match '_pp1$') { $m.GfxW = [double]$m.GfxW + $v / 1000 }
        }
    }
    $pm = Read-Series 'PowerM'
    if ($pm) {
        for ($i = 0; $i -lt $pm.Names.Length; $i++) {
            $v = Get-SeriesValue $pm $i
            if ($pm.Names[$i] -ne '_Total' -and $v -gt 0) { $m.PlatformW = [double]$m.PlatformW + $v / 1000 }
        }
    }

    $m.MemAvailMB   = Read-Total 'MemAvail'
    $m.CommitPct    = Read-Total 'MemCommit'
    $m.PagesSec     = Read-Total 'MemPages'
    $m.PageReadsSec = Read-Total 'MemReads'
    $m.DiskIdlePct  = Read-Total 'DiskIdle'
    $lat = Read-Total 'DiskLat'
    if ($null -ne $lat) { $m.DiskLatMs = $lat * 1000 }
    $m.DiskQueue = Read-Total 'DiskQueue'
    $db = Read-Total 'DiskBytes'
    if ($null -ne $db) { $m.DiskMBs = $db / 1MB }

    $g = Read-Series 'Gpu'
    if ($g -and $g.Names.Length) { $m.Gpu = Measure-Gpu $g.Names $g.Values }
    if ($g) { try { $m.Gpus = [HeatDiag.Gpus]::Measure($g.Names, $g.Values, $true) } catch { } }

    $ids = Read-Series 'ProcId'; $cpu = Read-Series 'ProcCpu'; $io = Read-Series 'ProcIo'; $wr = Read-Series 'ProcWr'
    $list = New-Object System.Collections.Generic.List[object]
    if ($cpu) {
        $nIds = if ($ids) { $ids.Names.Length } else { 0 }
        $nIo = if ($io) { $io.Names.Length } else { 0 }
        $nWr = if ($wr) { $wr.Names.Length } else { 0 }
        for ($i = 0; $i -lt $cpu.Names.Length; $i++) {
            $n = $cpu.Names[$i]
            if ($n -eq '_Total' -or $n -eq 'Idle') { continue }
            $c = $cpu.Values[$i]
            if ([double]::IsNaN($c)) { $c = 0 }
            $o = 0
            if ($i -lt $nIo -and $io.Names[$i] -eq $n -and -not [double]::IsNaN($io.Values[$i])) { $o = $io.Values[$i] }
            $w = 0
            if ($i -lt $nWr -and $wr.Names[$i] -eq $n -and -not [double]::IsNaN($wr.Values[$i])) { $w = $wr.Values[$i] }
            if ($c -lt 0.1 -and $o -lt 100KB) { continue }
            $procId = -1
            if ($i -lt $nIds -and $ids.Names[$i] -eq $n -and -not [double]::IsNaN($ids.Values[$i])) { $procId = [int]$ids.Values[$i] }
            $list.Add([pscustomobject]@{ Pid = $procId; Name = $n; Cpu = $c / $NLogical; IoMBs = $o / 1MB; WrMBs = $w / 1MB })
        }
    }
    $m.Procs = $list
    $m
}

$WmiPrev = @{}
$WmiPrevTicks = 0.0
function Get-WmiMetrics {
    $m = @{}
    $pi = Get-CimInstance Win32_PerfFormattedData_Counters_ProcessorInformation -Filter "Name='_Total'" -ErrorAction SilentlyContinue
    if ($pi) {
        $m.CpuPct = $pi.PercentProcessorTime; $m.UtilPct = $pi.PercentProcessorUtility; $m.PerfPct = $pi.PercentProcessorPerformance
        $m.LimitPct = $pi.PercentPerformanceLimit; $m.LimitFlags = $pi.PerformanceLimitFlags
        $m.DpcPct = $pi.PercentDPCTime; $m.IntPct = $pi.PercentInterruptTime
        if ($pi.ActualFrequency -gt 0) { $m.FreqMHz = $pi.ActualFrequency }
        elseif ($pi.ProcessorFrequency) { $m.FreqMHz = $pi.ProcessorFrequency * $pi.PercentProcessorPerformance / 100 }
    } else {
        $wp = @(Get-CimInstance Win32_Processor -ErrorAction SilentlyContinue)
        $m.CpuPct = ($wp | Measure-Object LoadPercentage -Average).Average
        $m.FreqMHz = ($wp | Measure-Object CurrentClockSpeed -Average).Average
    }

    $zones = [ordered]@{}
    foreach ($z in @(Get-CimInstance Win32_PerfFormattedData_Counters_ThermalZoneInformation -ErrorAction SilentlyContinue)) {
        $t = $null
        if ($z.HighPrecisionTemperature -gt 0) { $t = $z.HighPrecisionTemperature / 10 - 273.15 }
        elseif ($z.Temperature -gt 0) { $t = $z.Temperature - 273.15 }
        $zones[$z.Name] = @{ T = $t; P = $z.PercentPassiveLimit; R = $z.ThrottleReasons }
    }
    Add-ThermalMetrics $m $zones

    $o = Get-CimInstance Win32_OperatingSystem -Property FreePhysicalMemory, TotalVirtualMemorySize, FreeVirtualMemory -ErrorAction SilentlyContinue
    if ($o) {
        $m.MemAvailMB = $o.FreePhysicalMemory / 1024
        if ($o.TotalVirtualMemorySize) { $m.CommitPct = ($o.TotalVirtualMemorySize - $o.FreeVirtualMemory) / $o.TotalVirtualMemorySize * 100 }
    }

    $g = @(Get-CimInstance Win32_PerfFormattedData_GPUPerformanceCounters_GPUEngine -Property Name, UtilizationPercentage -ErrorAction SilentlyContinue)
    if ($g.Count) {
        $gn = [string[]]@($g | ForEach-Object { $_.Name }); $gv = [double[]]@($g | ForEach-Object { [double]$_.UtilizationPercentage })
        $m.Gpu = Measure-Gpu $gn $gv
        if ($NativeOk) { try { $m.Gpus = [HeatDiag.Gpus]::Measure($gn, $gv, $true) } catch { } }
    }

    # Win32_Process sees CPU time of every process (protected ones too) without admin rights.
    $ticks = [double](Get-Date).Ticks
    $cur = @{}
    foreach ($p in Get-CimInstance Win32_Process -Property ProcessId, Name, KernelModeTime, UserModeTime, ReadTransferCount, WriteTransferCount -ErrorAction SilentlyContinue) {
        if ($p.ProcessId -eq 0) { continue }
        $cur[[int]$p.ProcessId] = @{
            Name = ([string]$p.Name -replace '\.exe$', '')
            T    = [double]$p.KernelModeTime + [double]$p.UserModeTime
            Io   = [double]$p.ReadTransferCount + [double]$p.WriteTransferCount
            Wr   = [double]$p.WriteTransferCount
        }
    }
    $list = New-Object System.Collections.Generic.List[object]
    $dt = $ticks - $script:WmiPrevTicks
    if ($script:WmiPrevTicks -gt 0 -and $dt -gt 0) {
        foreach ($k in $cur.Keys) {
            $a = $cur[$k]; $b = $script:WmiPrev[$k]
            if (-not $b -or $b.Name -ne $a.Name) { continue }
            $c = ($a.T - $b.T) / $dt * 100 / $NLogical
            $io = ($a.Io - $b.Io) / ($dt / 1e7) / 1MB
            $wrs = ($a.Wr - $b.Wr) / ($dt / 1e7) / 1MB
            if ($c -lt 0.03 -and $io -lt 0.1) { continue }
            $list.Add([pscustomobject]@{ Pid = $k; Name = $a.Name; Cpu = [math]::Max(0, $c); IoMBs = [math]::Max(0, $io); WrMBs = [math]::Max(0, $wrs) })
        }
    }
    $script:WmiPrev = $cur
    $script:WmiPrevTicks = $ticks
    $m.Procs = $list
    $m
}

function Get-BatteryNow {
    $r = @{ Power = ''; Pct = $null; DischargeW = $null }
    $b = Get-CimInstance -Namespace root\wmi -ClassName BatteryStatus -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($b) {
        $r.Power = if ($b.PowerOnline) { 'AC' } else { 'battery' }
        if ($b.DischargeRate -gt 0 -and $b.DischargeRate -lt 500000) { $r.DischargeW = $b.DischargeRate / 1000 }
    }
    $w = Get-CimInstance Win32_Battery -Property EstimatedChargeRemaining -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($w) { $r.Pct = $w.EstimatedChargeRemaining }
    $r
}

# Power source for display ("AC" / "battery" stay as they are in the CSV files).
function Format-PowerSrc($P) { switch ([string]$P) { 'AC' { 'від мережі' } 'battery' { 'від батареї' } '' { '' } default { [string]$P } } }

function Test-StopKey {
    if ($UiPid -gt 0 -and -not $script:StopAll -and -not (Get-Process -Id $UiPid -ErrorAction SilentlyContinue)) {
        $script:StopAll = $true
        $Notes.Add('Вікно закрили під час перевірки: решту етапів пропущено.')
        return $true
    }
    if ($StatusFile) {
        foreach ($kind in 'stop', 'skip') {
            $f = '{0}.{1}' -f $StatusFile, $kind
            if (Test-Path -LiteralPath $f) {
                Remove-Item -LiteralPath $f -Force -ErrorAction SilentlyContinue
                if ($kind -eq 'stop') { $script:StopAll = $true }
                return $true
            }
        }
    }
    try {
        while ([Console]::KeyAvailable) { if ([Console]::ReadKey($true).Key -eq 'Q') { return $true } }
    } catch { }
    $false
}

# Temperature of the internal SSD(s) via smartctl (~20 ms a drive); switched off if a call is slow.
$SsdTrack = $SmartTempDevs.Count -gt 0
function Get-SsdTemp {
    if (-not $script:SsdTrack) { return $null }
    $ErrorActionPreference = 'Continue'
    $max = $null
    $t = [Diagnostics.Stopwatch]::StartNew()
    foreach ($d in $SmartTempDevs) {
        try {
            $o = (& $SmartExe -A -j -d $d.type $d.name 2>$null) -join "`n" | ConvertFrom-Json -ErrorAction Stop
            $c = $o.temperature.current
            if ($null -ne $c -and ($null -eq $max -or $c -gt $max)) { $max = $c }
        } catch { }
    }
    if ($t.ElapsedMilliseconds -gt 2000) {
        $script:SsdTrack = $false
        $Notes.Add(('Температуру SSD більше не читаю: smartctl відповідав {0} мс' -f $t.ElapsedMilliseconds))
    }
    $max
}

# ------------------------------------------------------------------ 8. sampling: observe, stress test, cool-down
$Effective = $IntervalSec
if ($Mode -eq 'WMI' -and $Effective -lt 10) { $Effective = 10; $Notes.Add('Режим WMI: інтервал збільшено до 10 с, щоб заміри не навантажували систему') }
$SamplesCsv = Join-Path $Run 'samples.csv'
$ProcCsv = Join-Path $Run 'samples_processes.csv'
$Rows = New-Object System.Collections.Generic.List[object]
$Agg = @{}
$AggPid = @{}
$TotalWeight = 0.0
$AggIdle = @{}          # per-process CPU while nobody touched the laptop for >= $IdleThreshold s
$IdleWeight = 0.0
$IdleThreshold = 120

$PhaseNames = @{ observe = 'спостереження'; stress = 'стрес-тест'; cool = 'охолодження' }
$Phases = @([pscustomobject]@{ Name = 'observe'; Sec = $Minutes * 60 })
if ($StressMinutes -gt 0) {
    if ($NativeOk) {
        $Phases += [pscustomobject]@{ Name = 'stress'; Sec = $StressMinutes * 60 }
        if ($CoolMinutes -gt 0) { $Phases += [pscustomobject]@{ Name = 'cool'; Sec = $CoolMinutes * 60 } }
    } else { $Notes.Add('Стрес-тест пропущено: допоміжний код не скомпілювався') }
}
$PhaseInfo = @{}        # name -> start, end, planned and actual seconds, ended early with Q
$StressCfg = $null
$MemTest = $null

Write-Host ('Заміри кожні {0} с ({1}), етапів: {2}. Ноутбук тим часом не засинатиме. Q завершує поточний етап достроково.' -f $Effective, $Mode, $Phases.Count) -ForegroundColor Cyan
Write-Host '  час       етап     проц%   част. МГц     Вт  зона C  SSD C  диск%  вільно, МБ  простій  головні процеси (% усього процесора) / стрес-тест' -ForegroundColor DarkGray
if ($Mode -eq 'WMI') { $null = Get-WmiMetrics }
if ($NativeOk) { [HeatDiag.Native]::KeepAwake($true) }
Start-Sleep -Seconds 1
$SampleStart = Get-Date
$sw = [Diagnostics.Stopwatch]::StartNew()
$last = 0.0
$lastNet = 0.0
$Phase = ''
$PhaseIdx = -1
$PhaseEnd = 0.0
$PhaseStartSec = 0.0
$StressPrevUnits = 0.0
$StressPrevSec = 0.0
$StressRefRates = New-Object System.Collections.Generic.List[double]
try {
while ($true) {
    if ($sw.Elapsed.TotalSeconds + 0.5 -ge $PhaseEnd) {
        if ($Phase) {
            $PhaseInfo[$Phase].End = Get-Date
            $PhaseInfo[$Phase].Sec = $sw.Elapsed.TotalSeconds - $PhaseStartSec
        }
        if ($Phase -eq 'stress') {
            [HeatDiag.Stress]::Stop()
            $MemTest = [pscustomobject]@{
                AllocMB = [HeatDiag.Stress]::MemAllocatedMB; CheckedMB = [HeatDiag.Stress]::MemCheckedMB
                Passes = [HeatDiag.Stress]::MemPasses; Errors = [HeatDiag.Stress]::MemErrors
                FirstErrors = [HeatDiag.Stress]::MemFirstErrors; Note = [HeatDiag.Stress]::MemNote
            }
            [GC]::Collect()
        }
        $PhaseIdx++
        if ($StopAll) { $PhaseIdx = $Phases.Count }
        if ($PhaseIdx -ge $Phases.Count) { break }
        $Phase = $Phases[$PhaseIdx].Name
        $PhaseStartSec = $sw.Elapsed.TotalSeconds
        $PhaseEnd = $PhaseStartSec + $Phases[$PhaseIdx].Sec
        $PhaseInfo[$Phase] = @{ Start = Get-Date; End = $null; Planned = $Phases[$PhaseIdx].Sec; Sec = 0.0; Skipped = $false }
        Write-Status @{ stage = $Phase; phaseSec = 0; phaseTotal = [int]$Phases[$PhaseIdx].Sec; sample = ''; extra = ''; live = $null }
        $label = 'Етап {0} з {1}' -f ($PhaseIdx + 1), $Phases.Count
        if ($Phase -eq 'observe') {
            Step ('{0}: спостереження {1} хв' -f $label, $Minutes)
            Write-Host '  Кілька хвилин працюйте як зазвичай, потім залиште ноутбук у спокої (кришку не закривайте) до кінця етапу:' -ForegroundColor Green
            Write-Host '  деякі майнери вмикаються лише тоді, коли компʼютер ніхто не чіпає.' -ForegroundColor Green
        } elseif ($Phase -eq 'stress') {
            $bat = Get-BatteryNow
            $availMB = 0
            $osm = Get-CimInstance Win32_OperatingSystem -Property FreePhysicalMemory -ErrorAction SilentlyContinue
            if ($osm) { $availMB = $osm.FreePhysicalMemory / 1024 }
            $memMB = [int]([math]::Min(4096, [math]::Floor($availMB * 0.35 / 64) * 64))
            if ($memMB -lt 256) { $memMB = 0 }
            $StressCfg = [pscustomobject]@{ Threads = $NLogical; MemMB = $memMB; Power = $bat.Power; AvailMB = [int]$availMB }
            Step ('{0}: стрес-тест {1} хв: усі потоки процесора ({2}) на повну + перевірка {3} МБ памʼяті' -f $label, $StressMinutes, $NLogical, $memMB)
            Write-Host '  Вентилятор шумітиме, ноутбук нагріється: так і має бути. Не користуйтеся ним до кінця тесту.' -ForegroundColor Green
            Write-Host '  Q зупиняє тест достроково (наприклад, якщо ноутбук вимикається або пахне гарячим).' -ForegroundColor Green
            if ($bat.Power -eq 'battery') { Write-Host '  ВІД БАТАРЕЇ: підключіть зарядку зараз, інакше тест покаже обмеження живлення батареї, а не охолодження.' -ForegroundColor Yellow }
            [HeatDiag.Stress]::Start($NLogical, $memMB)
            $StressPrevUnits = 0.0
            $StressPrevSec = $sw.Elapsed.TotalSeconds
        } else {
            Step ('{0}: охолодження {1} хв, не чіпайте ноутбук' -f $label, $CoolMinutes)
        }
    }
    $next = $last + $Effective
    $skip = $false
    while ($sw.Elapsed.TotalSeconds -lt $next) {
        Start-Sleep -Milliseconds 200
        if (Test-StopKey) { $skip = $true; break }
    }
    if ($skip) {
        $PhaseInfo[$Phase].Skipped = $true
        Write-Host ('  Етап «{0}» завершено достроково' -f $PhaseNames[$Phase]) -ForegroundColor Yellow
        $PhaseEnd = 0.0
        continue
    }
    $t0 = $sw.Elapsed.TotalSeconds
    $gap = $t0 - $last
    $last = $t0

    $m = if ($Mode -eq 'PDH') { Get-PdhMetrics } else { Get-WmiMetrics }
    $bat = Get-BatteryNow
    $collectMs = ($sw.Elapsed.TotalSeconds - $t0) * 1000
    $ssdC = Get-SsdTemp
    $work = $null
    $memErr = $null
    if ($Phase -eq 'stress') {
        $u = [HeatDiag.Stress]::CpuUnits()
        $nowSec = $sw.Elapsed.TotalSeconds
        if ($nowSec -gt $StressPrevSec) { $work = ($u - $StressPrevUnits) / ($nowSec - $StressPrevSec) }
        $StressPrevUnits = $u
        $StressPrevSec = $nowSec
        if ($null -ne $work -and ($t0 - $PhaseStartSec) -le 30) { $StressRefRates.Add($work) }
        $memErr = [HeatDiag.Stress]::MemErrors
    }

    $top = @($m.Procs | Sort-Object Cpu -Descending | Select-Object -First 5)
    $topIo = @($m.Procs | Where-Object { $_.IoMBs -ge 0.5 } | Sort-Object IoMBs -Descending | Select-Object -First 3)
    $busy = $null
    if ($null -ne $m.DiskIdlePct) { $busy = [math]::Max(0, 100 - $m.DiskIdlePct) }
    $gpuTop = ''
    if ($m.Gpu -and $m.Gpu.TopPid) {
        $gp = $m.Gpu.TopPid
        $gn = ($m.Procs | Where-Object { $_.Pid -eq $gp } | Select-Object -First 1).Name
        if (-not $gn) { $gn = (Get-Process -Id $gp -ErrorAction SilentlyContinue).ProcessName }
        $gpuTop = '{0}({1})={2}' -f $gn, $gp, (Num $m.Gpu.TopPidPct 0)
    }
    $idle = if ($NativeOk) { [HeatDiag.Native]::IdleSeconds() } else { -1 }
    $lh = $null
    if ($Lhm) { try { $lh = Read-LhmSample $Lhm } catch { } }
    if ($lh -and $null -eq $m.PkgW -and $null -ne $lh.PkgW) { $m.PkgW = $lh.PkgW }
    # Per adapter: integrated and discrete separately; the discrete one also reports its temperature.
    $gI = @($m.Gpus | Where-Object { $_ -and $_.Kind -eq 'integrated' })
    $gD = @($m.Gpus | Where-Object { $_ -and $_.Kind -eq 'discrete' })
    $gDt = @($gD | Where-Object { -not [double]::IsNaN($_.TempC) } | ForEach-Object { $_.TempC })
    $row = [pscustomobject]@{
        Time         = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
        Phase        = $Phase
        PhaseSec     = Num ($t0 - $PhaseStartSec) 0
        IdleSec      = if ($idle -ge 0) { Num $idle 0 } else { '' }
        GapSec       = Num $gap 1
        CollectMs    = [int]$collectMs
        Power        = $bat.Power
        BattPct      = Num $bat.Pct 0
        DischargeW   = Num $bat.DischargeW 1
        CpuPct       = Num $m.CpuPct 1
        UtilPct      = Num $m.UtilPct 1
        CoreMaxPct   = Num $m.CoreMaxPct 0
        RunQueue     = Num $m.RunQueue 0
        PerfPct      = Num $m.PerfPct 0
        FreqMHz      = Num $m.FreqMHz 0
        PerfLimitPct = Num $m.LimitPct 0
        LimitFlags   = Num $m.LimitFlags 0
        DpcPct       = Num $m.DpcPct 1
        IntPct       = Num $m.IntPct 1
        PkgW         = Num $m.PkgW 1
        CoresW       = Num $m.CoresW 1
        GfxW         = Num $m.GfxW 1
        PlatformW    = Num $m.PlatformW 1
        TzMaxC       = Num $m.TzMaxC 1
        TzPassiveMin = Num $m.TzPassiveMin 0
        TzThrottle   = Num $m.TzThrottle 0
        SsdC         = Num $ssdC 0
        StressWork   = Num $work 2
        MemErrors    = Num $memErr 0
        MemAvailMB   = Num $m.MemAvailMB 0
        CommitPct    = Num $m.CommitPct 0
        PagesSec     = Num $m.PagesSec 0
        PageReadsSec = Num $m.PageReadsSec 0
        DiskBusyPct  = Num $busy 0
        DiskLatMs    = Num $m.DiskLatMs 1
        DiskQueue    = Num $m.DiskQueue 0
        DiskMBs      = Num $m.DiskMBs 1
        GpuMaxPct    = if ($m.Gpu) { Num $m.Gpu.Max 0 } else { '' }
        GpuEngine    = if ($m.Gpu) { $m.Gpu.Engine } else { '' }
        GpuTop       = $gpuTop
        GpuIntPct    = if ($gI.Count) { Num (($gI | Measure-Object Pct -Maximum).Maximum) 0 } else { '' }
        GpuDisPct    = if ($gD.Count) { Num (($gD | Measure-Object Pct -Maximum).Maximum) 0 } else { '' }
        GpuDisC      = if ($gDt.Count) { Num (($gDt | Measure-Object -Maximum).Maximum) 0 } else { '' }
        CpuC         = if ($lh) { Num $lh.CpuC 1 } else { '' }
        FanRpm       = if ($lh -and $null -ne $lh.FanRpm) { [string]$lh.FanRpm } else { '' }
        EcC          = if ($lh -and $null -ne $lh.EcC) { [string]$lh.EcC } else { '' }
        TopCpu       = ($top | ForEach-Object { '{0}({1})={2}' -f $_.Name, $_.Pid, (Num $_.Cpu 1) }) -join ' '
        TopIo        = ($topIo | ForEach-Object { '{0}({1})={2}MB/s' -f $_.Name, $_.Pid, (Num $_.IoMBs 1) }) -join ' '
        TzDetail     = $m.TzDetail
        CoreMaxC     = if ($lh) { Num $lh.CoreMaxC 1 } else { '' }
        CoreMinC     = if ($lh) { Num $lh.CoreMinC 1 } else { '' }
        CoreAvgC     = if ($lh) { Num $lh.CoreAvgC 1 } else { '' }
        EcTemps      = if ($lh) { [string]$lh.EcTemps } else { '' }
        Fan2Rpm      = if ($lh -and $null -ne $lh.Fan2Rpm) { [string]$lh.Fan2Rpm } else { '' }
    }
    $row | Export-Csv -Path $SamplesCsv -NoTypeInformation -Encoding UTF8 -Append
    $Rows.Add($row)

    $heavy = @($m.Procs | Where-Object { $_.Cpu -ge 2 -or $_.IoMBs -ge 1 -or $_.WrMBs -ge 0.05 })
    if ($heavy.Count) {
        $heavy | ForEach-Object { [pscustomobject]@{ Time = $row.Time; Phase = $Phase; Name = $_.Name; Pid = $_.Pid; CpuPct = Num $_.Cpu 1; IoMBs = Num $_.IoMBs 2; WrMBs = Num $_.WrMBs 2 } } |
            Export-Csv -Path $ProcCsv -NoTypeInformation -Encoding UTF8 -Append
    }

    # Process averages and the idle comparison describe normal use: observe phase only.
    if ($Phase -eq 'observe') {
    $TotalWeight += $gap
    foreach ($p in $m.Procs) {
        $a = $Agg[$p.Name]
        if (-not $a) { $a = @{ CpuSum = 0.0; CpuMax = 0.0; IoSum = 0.0; WrSum = 0.0; Pids = @{} }; $Agg[$p.Name] = $a }
        $a.CpuSum += $p.Cpu * $gap
        $a.IoSum += $p.IoMBs * $gap
        $a.WrSum += [double]$p.WrMBs * $gap
        if ($p.Cpu -gt $a.CpuMax) { $a.CpuMax = $p.Cpu }
        $a.Pids[$p.Pid] = 1
        $k = '{0}|{1}' -f $p.Pid, $p.Name
        $ap = $AggPid[$k]
        if (-not $ap) { $ap = @{ Pid = $p.Pid; Name = $p.Name; CpuSum = 0.0 }; $AggPid[$k] = $ap }
        $ap.CpuSum += $p.Cpu * $gap
    }
    if ($idle -ge $IdleThreshold) {
        $IdleWeight += $gap
        foreach ($p in $m.Procs) { $AggIdle[$p.Name] = [double]$AggIdle[$p.Name] + $p.Cpu * $gap }
    }
    }
    if ($sw.Elapsed.TotalSeconds - $lastNet -ge 60) { Update-NetSeen; $lastNet = $sw.Elapsed.TotalSeconds }

    $workPct = $null
    $ramMB = $null
    if ($Phase -eq 'stress') {
        $ref = if ($StressRefRates.Count) { ($StressRefRates | Measure-Object -Average).Average } else { 0 }
        if ($ref -gt 0 -and $null -ne $work) { $workPct = $work / $ref * 100 }
        $pct = if ($null -ne $workPct) { '{0}%' -f (Num $workPct 0) } else { '?' }
        $ramMB = [HeatDiag.Stress]::MemCheckedMB
        $topText = 'робота {0} від перших 30 с; памʼяті перевірено {1} МБ, помилок {2}' -f $pct, $ramMB, $memErr
    } else {
        $topText = ($top | Select-Object -First 3 | ForEach-Object { '{0} {1}' -f $_.Name, (Num $_.Cpu 0) }) -join ', '
    }
    $color = if ($memErr -gt 0) { 'Red' } elseif (($row.TzMaxC -ne '' -and [double]$row.TzMaxC -ge 85) -or $gap -gt $Effective * 2 + 2) { 'Yellow' } else { 'Gray' }
    Write-Status @{
        live     = @{ cpu = $row.CpuPct; mhz = $row.FreqMHz; w = $row.PkgW; zone = $row.TzMaxC; ssd = $row.SsdC; freeMB = $row.MemAvailMB; idle = $row.IdleSec
                      work = (Num $workPct 0); ramMB = (Num $ramMB 0); ramErr = (Num $memErr 0); ramBlk = $(if ($StressCfg) { Num $StressCfg.MemMB 0 } else { '' })
                      cpuC = $row.CpuC; fan = $row.FanRpm; gpuI = $row.GpuIntPct; gpuD = $row.GpuDisPct; gpuDC = $row.GpuDisC; hasI = [bool]$GpuKinds.integrated; hasD = [bool]$GpuKinds.discrete }
        phaseSec = [int]($t0 - $PhaseStartSec)
        sample   = 'процесор {0}% | {1} МГц | {2} Вт | зона {3} °C | SSD {4} °C | вільно {5} МБ' -f $row.CpuPct, $row.FreqMHz, $(if ($row.PkgW) { $row.PkgW } else { '?' }), $(if ($row.TzMaxC) { $row.TzMaxC } else { '?' }), $(if ($row.SsdC) { $row.SsdC } else { '?' }), $row.MemAvailMB
        extra    = $topText
    }
    $phaseText = @{ observe = 'спостер'; stress = 'СТРЕС'; cool = 'охолодж' }[$Phase]
    Write-Host ('  {0}  {1,-7} {2,5}  {3,9}  {4,5}  {5,6}  {6,5}  {7,5}  {8,11}  {9,6}  {10}' -f (Get-Date -Format 'HH:mm:ss'), $phaseText, $row.CpuPct, $row.FreqMHz, $row.PkgW, $row.TzMaxC, $row.SsdC, $row.DiskBusyPct, $row.MemAvailMB, $row.IdleSec, $topText) -ForegroundColor $color
}
} finally {
    if ($NativeOk -and [HeatDiag.Stress]::Running) { [HeatDiag.Stress]::Stop() }
}
$SampleEnd = Get-Date
if ($Pdh) { $Pdh.Dispose() }
if ($NativeOk) { [HeatDiag.Native]::KeepAwake($false) }
foreach ($k in $PhaseInfo.Keys) {
    if ($PhaseInfo[$k].Skipped) { $Notes.Add(('Етап «{0}» завершено достроково: пройшло {1} с з {2}' -f $PhaseNames[$k], [int]$PhaseInfo[$k].Sec, [int]$PhaseInfo[$k].Planned)) }
}
# From here on $Rows = the observe phase (normal use); $AllRows also holds the stress test and cool-down.
$AllRows = $Rows.ToArray()   # not @($Rows): PS 5.1 throws "Argument types do not match" on a List[object] of these rows
$Rows = @($AllRows | Where-Object { $_.Phase -eq 'observe' })
if ($PhaseInfo['observe']) { $SampleStart = $PhaseInfo['observe'].Start; if ($PhaseInfo['observe'].End) { $SampleEnd = $PhaseInfo['observe'].End } }

Write-Status @{ stage = 'reports'; phaseSec = 0; phaseTotal = 0; sample = ''; extra = ''; live = $null }
Step 'Повторна перевірка процесів і зʼєднань (деякі майнери стартують лише в простої)'
Test-Processes
Update-NetSeen
$Net = @($NetSeen.Values | Sort-Object Process, RemoteAddress)
Save-Csv $Net 'network_connections.csv'
$MinerPorts = 3333, 3334, 3335, 3336, 4444, 5555, 6666, 7777, 8888, 9999, 10128, 10343, 13333, 14433, 14444, 15555, 17777, 18081, 20535, 45560, 45700
foreach ($c in $Net) {
    if ($MinerPorts -contains [int]$c.RemotePort -and -not ($SharedOk -and (Test-LocalAddress $c.RemoteAddress)) -and $c.Process -notmatch '^(chrome|msedge|firefox|opera|brave|teams|ms-teams|zoom|slack|telegram|outlook|onedrive|svchost)$') {
        Add-Sec 'review' 'Мережа' ('{0} -> {1}:{2}' -f $c.Process, $c.RemoteAddress, $c.RemotePort) ('порт, типовий для майнінг-пулів; помічено разів: {0}, {1}-{2}' -f $c.Times, $c.FirstSeen, $c.LastSeen)
    }
}

# --- what used the energy in the last days. Windows keeps it per program (SRUM), "powercfg /srumutil" writes it out.
# This shows a program that is not running now: a miner that hides from the check or was removed the day before.
# Energy is in mJ, TimeStamp is the end of an interval in UTC. Rows "EMI_..." are meters of the processor, not programs.
function Get-SrumName([string]$Id) {
    if ($Id -match '^\\Device\\') { return ($Id -split '\\')[-1] }
    if ($Id -match '^(?:[0-9A-Z]{6,}\.)?(.+?)_\d[\d.]*_') { return $Matches[1] }   # a Store app: "B9ECED6F.ArmouryCrate_6.7.6.0_x64__..."
    $Id
}
function Get-SrumEnergy([string]$Path, [double]$LimitSec = 40) {
    $timer = [Diagnostics.Stopwatch]::StartNew()
    $apps = @{}; $spans = @{}; $pkgE = 0.0; $pkgMs = 0.0; $total = 0.0; $from = ''; $to = ''; $cut = $false; $n = 0
    $rd = New-Object IO.StreamReader $Path
    try {
        $h = @(([string]$rd.ReadLine()).Trim([char]0xFEFF, ' ') -split '\s*,\s*')
        $iA = [array]::IndexOf($h, 'AppId'); $iT = [array]::IndexOf($h, 'TimeStamp'); $iM = [array]::IndexOf($h, 'TimeInMSec'); $iE = [array]::IndexOf($h, 'TotalEnergyConsumption')
        if ($iA -ne 0 -or $iT -lt 0 -or $iM -lt 0 -or $iE -lt 0) { return $null }
        while ($null -ne ($line = $rd.ReadLine())) {
            if ((++$n % 500) -eq 0 -and $timer.Elapsed.TotalSeconds -ge $LimitSec) { $cut = $true; break }
            $p = $line.Split(',')
            $x = $p.Length - $h.Count                       # a comma inside the name of the program
            if ($x -lt 0) { continue }
            $id = if ($x) { ($p[0..$x] -join ',').Trim() } else { $p[0].Trim() }
            $t = $p[$iT + $x].Trim()
            if ($t.Length -lt 16) { continue }
            try { $ms = [double]$p[$iM + $x]; $e = [double]$p[$iE + $x] } catch { continue }
            if (-not $spans.ContainsKey($t) -or $spans[$t] -lt $ms) { $spans[$t] = $ms }
            if ($id.StartsWith('EMI_')) { if ($id -match '^EMI_RAPL_Package\d+_PKG$') { $pkgE += $e; $pkgMs += $ms }; continue }
            if (-not $from -or [string]::CompareOrdinal($t, $from) -lt 0) { $from = $t }
            if ([string]::CompareOrdinal($t, $to) -gt 0) { $to = $t }
            $total += $e
            $a = $apps[$id]
            if (-not $a) { $a = @{ E = 0.0; T = @{}; Last = '' }; $apps[$id] = $a }
            $a.E += $e
            $a.T[$t] = [double]$a.T[$t] + $ms
            if ($e -gt 0 -and [string]::CompareOrdinal($t, $a.Last) -gt 0) { $a.Last = $t }
        }
    } finally { $rd.Dispose() }
    if ($total -le 0) { return $null }
    $local = { param($s) if ($s) { try { [datetime]::SpecifyKind([datetime]::ParseExact($s.Substring(0, 16), 'yyyy-MM-ddTHH:mm', [Globalization.CultureInfo]::InvariantCulture), 'Utc').ToLocalTime() } catch { } } }
    $rows = @(foreach ($id in $apps.Keys) {
            $a = $apps[$id]
            # a program has a row for the screen on and off, the mains and the battery: together not more than the interval
            $ms = 0.0
            foreach ($t in $a.T.Keys) { $ms += [math]::Min($a.T[$t], $spans[$t]) }
            [pscustomobject]@{
                Name = Get-SrumName $id; SharePct = $a.E / $total * 100; Wh = $a.E / 3.6e6; Hours = $ms / 3.6e6
                AvgW = $(if ($ms -gt 0) { $a.E / $ms } else { 0 }); Last = (& $local $a.Last); Id = $id
            }
        })
    [pscustomobject]@{
        From = (& $local $from); To = (& $local $to); PkgW = $(if ($pkgMs -gt 0) { $pkgE / $pkgMs } else { $null })
        PkgHours = $pkgMs / 3.6e6; Cut = $cut; Apps = @($rows | Sort-Object SharePct -Descending)
    }
}
# "\Device\HarddiskVolume3\Users\..." -> "C:\Users\...": the drive that has this file, else the system one.
function Resolve-DevicePath([string]$Id, [string[]]$Drives) {
    if ($Id -notmatch '^\\Device\\HarddiskVolume\d+(\\.+)$') { return '' }
    $rest = $Matches[1]
    foreach ($d in $Drives) { if (Test-Path -LiteralPath ($d + $rest) -PathType Leaf -ErrorAction SilentlyContinue) { return $d + $rest } }
    $Drives[0] + $rest
}
# Folders one well-known family of trojan miners makes in ProgramData; the sound driver of Realtek does not live there.
$TrojanDirs = 'RealtekHD', 'ReaItekHD', 'WindowsTask', 'Windows Tasks Service'
# Programs that should not be in that list: known miners, that family, and names of Windows' own processes outside the
# Windows folder. One finding per kind: these programs work in groups.
function Get-EnergyFindings($Apps, [string[]]$Drives) {
    $dirRx = '^[A-Z]:\\ProgramData\\(' + (($TrojanDirs | ForEach-Object { [regex]::Escape($_) }) -join '|') + ')\\'
    $hits = @(foreach ($a in $Apps) {
            if ($a.Id -notmatch '^\\Device\\') { continue }
            $p = Resolve-DevicePath $a.Id $Drives
            if (-not $p -or $p -match '^[A-Z]:\\(\$WINDOWS\.~BT|Windows\.old)\\') { continue }
            $kind = ''
            if ($p -match $MinerRx -or $p -match $dirRx) { $kind = 'miner' }
            elseif ($SysProcDirs.ContainsKey($a.Name.ToLower())) {
                $exp = $SysProcDirs[$a.Name.ToLower()]
                $rel = if ($p -match '^[A-Z]:\\Windows\\(.*?)\\?[^\\]+$') { $Matches[1] } else { $null }
                if ($null -eq $rel -or $(if ($exp -eq '') { $rel -ne '' } else { $rel -notmatch "^($exp)$" })) { $kind = 'fake' }
            }
            if ($kind) { [pscustomobject]@{ Kind = $kind; Path = $p; App = $a } }
        })
    foreach ($g in @($hits | Group-Object Kind)) {
        $as = @($g.Group | ForEach-Object { $_.App })
        [pscustomobject]@{
            Kind     = $g.Name
            Folders  = @($g.Group | ForEach-Object { Split-Path $_.Path -Parent } | Sort-Object -Unique)
            Names    = @($as | Sort-Object SharePct -Descending | ForEach-Object { $_.Name } | Select-Object -Unique)
            Files    = @($g.Group | Where-Object { Test-Path -LiteralPath $_.Path -PathType Leaf -ErrorAction SilentlyContinue } | ForEach-Object { $_.Path })
            SharePct = ($as | Measure-Object SharePct -Sum).Sum
            Hours    = ($as | Measure-Object Hours -Maximum).Maximum
            Wh       = ($as | Measure-Object Wh -Sum).Sum
            Last     = @($as | Where-Object { $_.Last } | Sort-Object Last)[-1].Last
        }
    }
}
# The same finding in words: for the list of security findings and for the conclusions.
function Get-EnergyFindingText($F, [double]$Days) {
    $w = if ($F.Hours -gt 0) { $F.Wh / $F.Hours } else { 0 }
    $t = 'За {0} дн. це {1}% енергії всіх програм, {2} год роботи, у середньому {3} Вт; востаннє працювало {4}. Програми: {5}.' -f (Num $Days 0), (Num $F.SharePct 0), (Num $F.Hours 0), (Num $w 0), (Format-When $F.Last), (@($F.Names | Select-Object -First 6) -join ', ')
    $t + $(if (@($F.Files).Count) { ' Файли досі на диску.' } else { ' Самих файлів уже немає: схоже, це прибрали.' })
}

# ------------------------------------------------------------------ 9. powercfg reports
if ($IsAdmin -and -not $SkipEnergy -and -not $StopAll) {
    Step 'powercfg /energy: 60 с запису, не чіпайте ноутбук'
    $null = Invoke-Native 'powercfg' @('/energy', '/duration', '60', '/output', (Join-Path $Run 'energy-report.html'))
}
if ($IsAdmin) {
    Step 'Історія енергоспоживання програм (SRUM) і звіт про сон'
    $null = Invoke-Native 'powercfg' @('/srumutil', '/output', (Join-Path $Run 'srum-energy.csv'), '/csv')
    $null = Invoke-Native 'powercfg' @('/sleepstudy', '/output', (Join-Path $Run 'sleepstudy.html'))
}
$Srum = $null; $EnergyBad = @(); $SrumDays = 0
$srumFile = Join-Path $Run 'srum-energy.csv'
if (Test-Path -LiteralPath $srumFile) {
    try {
        $Srum = Get-SrumEnergy $srumFile
        if ($Srum) {
            $SrumDays = [math]::Max(1, [math]::Round(($Srum.To - $Srum.From).TotalDays))
            $srumDrives = @($env:SystemDrive) + @($Vols | Where-Object { "$($_.DriveType)" -eq 'Fixed' -and "$($_.DriveLetter):" -ne $env:SystemDrive } | ForEach-Object { "$($_.DriveLetter):" })
            Save-Csv @($Srum.Apps | Select-Object Name, @{ n = 'SharePct'; e = { Num $_.SharePct 2 } }, @{ n = 'EnergyWh'; e = { Num $_.Wh 3 } }, @{ n = 'Hours'; e = { Num $_.Hours 1 } }, @{ n = 'AvgW'; e = { Num $_.AvgW 2 } }, @{ n = 'LastUsed'; e = { Format-When $_.Last } }, @{ n = 'Path'; e = { $_.Id } }) 'energy_by_program.csv'
            $EnergyBad = @(Get-EnergyFindings $Srum.Apps $srumDrives)
            foreach ($f in $EnergyBad) {
                Add-Sec $(if (@($f.Files).Count) { 'high' } else { 'review' }) 'Енергія програм' ('{0}: {1}' -f $(if ($f.Kind -eq 'miner') { 'Майнер' } else { 'Назва системної програми в чужій папці' }), ($f.Folders -join ', ')) (Get-EnergyFindingText $f $SrumDays)
            }
            # something unsigned from a user folder that used a large part
            foreach ($a in @($Srum.Apps | Where-Object { $_.SharePct -ge 10 -and $_.Id -match '^\\Device\\' })) {
                $p = Resolve-DevicePath $a.Id $srumDrives
                if ($p -notmatch $UserWritableRx -or @($EnergyBad | Where-Object { $_.Folders -contains (Split-Path $p -Parent) }).Count) { continue }
                $sig = Get-Sig $p
                if ($sig.Status -ne 'Valid' -and $sig.Status -ne 'Missing') { Add-Sec 'review' 'Енергія програм' $p ('За {0} дн. витратила {1}% енергії всіх програм, {2} год роботи. Програма {3}. Якщо ви її не знаєте, перевірте.' -f $SrumDays, (Num $a.SharePct 0), (Num $a.Hours 0), (Get-SigText $sig.Status)) }
            }
            if ($Srum.Cut) { $Notes.Add('Історію енергії програм (srum-energy.csv) прочитано не до кінця: файл завеликий') }
        } else { $Notes.Add('Історія енергії програм (srum-energy.csv) порожня або має невідомий вигляд') }
    } catch { $Notes.Add('Історія енергії програм: ' + $_.Exception.Message) }
}

# ------------------------------------------------------------------ 9b. Microsoft Defender quick scan
$ScanInfo = 'не запускалась'
if ($NoScan) { $ScanInfo = 'пропущено (-NoScan)' }
elseif ($StopAll) { $ScanInfo = 'пропущено: перевірку зупинили' }
elseif (-not $Mp -or "$($Mp.AMRunningMode)" -notmatch 'Normal|EDR') { $ScanInfo = 'пропущено: Defender не є основним антивірусом' }
else {
    Write-Status @{ stage = 'scan' }
    Step 'Оновлення баз Microsoft Defender'
    Invoke-Safe 'Update-MpSignature' { Update-MpSignature -ErrorAction Stop }
    Step 'Швидка перевірка Microsoft Defender (5-15 хв). Знайдене Defender обробляє за своїми налаштуваннями (зазвичай переносить у карантин).'
    $scanStart = Get-Date
    $scanErrors = $Notes.Count
    Invoke-Safe 'Start-MpScan' { Start-MpScan -ScanType QuickScan -ErrorAction Stop }
    $ScanInfo = if ($Notes.Count -gt $scanErrors) { 'не вдалася: ' + $Notes[$Notes.Count - 1] } else { 'швидка перевірка {0}-{1}' -f (Format-When $scanStart 'HH:mm'), (Get-Date -Format 'HH:mm') }
}
$Detections = @(Get-DetectionRows)
Save-Csv $Detections 'defender_detections.csv'
Add-DetectionFindings $Detections

# ------------------------------------------------------------------ 10. summary
Write-Status @{ stage = 'summary' }
Step 'Складаю підсумок'
function Get-Stat($Values) {
    $v = @($Values | Where-Object { $null -ne $_ -and "$_" -ne '' } | ForEach-Object { [double]$_ })
    if (-not $v.Count) { return $null }
    $s = $v | Measure-Object -Average -Maximum -Minimum
    [pscustomobject]@{ Avg = $s.Average; Max = $s.Maximum; Min = $s.Minimum; N = $v.Count }
}
function Get-Column([string]$Name) { $Rows | ForEach-Object { $_.$Name } }
function S($Stat, [string]$Prop, [int]$Digits = 0) { if ($Stat) { Num $Stat.$Prop $Digits } else { 'н/д' } }
function Get-RowCount([scriptblock]$Cond) { @($Rows | Where-Object $Cond).Count }
function Get-LastTime($Events) { Format-When (@($Events) | Sort-Object TimeCreated | Select-Object -Last 1).TimeCreated }

$N = $Rows.Count
$sCpu = Get-Stat (Get-Column 'CpuPct');       $sCore = Get-Stat (Get-Column 'CoreMaxPct')
$sPerf = Get-Stat (Get-Column 'PerfPct');     $sFreq = Get-Stat (Get-Column 'FreqMHz')
$sLim = Get-Stat (Get-Column 'PerfLimitPct'); $sDpc = Get-Stat (Get-Column 'DpcPct'); $sInt = Get-Stat (Get-Column 'IntPct')
$sPkg = Get-Stat (Get-Column 'PkgW');         $sCores = Get-Stat (Get-Column 'CoresW'); $sGfx = Get-Stat (Get-Column 'GfxW')
$sTz = Get-Stat (Get-Column 'TzMaxC');        $sPas = Get-Stat (Get-Column 'TzPassiveMin')
$sMem = Get-Stat (Get-Column 'MemAvailMB');   $sCommit = Get-Stat (Get-Column 'CommitPct'); $sReads = Get-Stat (Get-Column 'PageReadsSec')
$sDisk = Get-Stat (Get-Column 'DiskBusyPct'); $sLat = Get-Stat (Get-Column 'DiskLatMs')
$sCpuC = Get-Stat (Get-Column 'CpuC'); $sFan = Get-Stat (Get-Column 'FanRpm')
$CpuText = ([string]@($cpus)[0].Name).Trim()
$Lim = if ($SharedOk) { Get-CpuLimits $CpuText $(if ($Lhm) { $Lhm.TjMax } else { $null }) } else { [pscustomobject]@{ Max = 95; Hot = 95; Warm = 90 } }
$sFan2 = Get-Stat (Get-Column 'Fan2Rpm')
$nHot95 = @($Rows | Where-Object { $_.CpuC -ne '' -and $null -ne $_.CpuC -and [double]$_.CpuC -ge $Lim.Hot }).Count
$nFanStopHot = @($Rows | Where-Object { "$($_.FanRpm)" -eq '0' -and "$($_.CpuC)" -ne '' -and [double]$_.CpuC -ge 70 }).Count
$sGpuI = Get-Stat (Get-Column 'GpuIntPct'); $sGpuD = Get-Stat (Get-Column 'GpuDisPct'); $sGpuDC = Get-Stat (Get-Column 'GpuDisC')
$sGpu = Get-Stat (Get-Column 'GpuMaxPct');    $sDis = Get-Stat (Get-Column 'DischargeW'); $sRq = Get-Stat (Get-Column 'RunQueue')
$sGap = Get-Stat (Get-Column 'GapSec');       $sColl = Get-Stat (Get-Column 'CollectMs')

$nBusy     = Get-RowCount { $_.CpuPct -ne '' -and [double]$_.CpuPct -ge 80 }
$nSlowBusy = Get-RowCount { $_.CpuPct -ne '' -and $_.PerfPct -ne '' -and [double]$_.CpuPct -ge 40 -and [double]$_.PerfPct -lt 60 }
$nLowClk   = Get-RowCount { $_.CpuPct -ne '' -and $_.FreqMHz -ne '' -and [double]$_.CpuPct -ge 25 -and [double]$_.FreqMHz -gt 0 -and [double]$_.FreqMHz -lt 1000 }
$nLimited  = Get-RowCount { $_.PerfLimitPct -ne '' -and [double]$_.PerfLimitPct -lt 100 }
$nPassive  = Get-RowCount { $_.TzPassiveMin -ne '' -and [double]$_.TzPassiveMin -lt 100 }
$nReason   = Get-RowCount { $_.TzThrottle -ne '' -and [double]$_.TzThrottle -gt 0 }
$nDiskSat  = Get-RowCount { $_.DiskBusyPct -ne '' -and [double]$_.DiskBusyPct -ge 90 }
$StallLimit = $Effective * 2 + 2
$Stalls = @($Rows | Where-Object { [double]$_.GapSec -gt $StallLimit })
$SlowColl = @($Rows | Where-Object { $_.CollectMs -gt 2000 })
$PowerStates = (@($Rows | ForEach-Object { Format-PowerSrc $_.Power } | Where-Object { $_ } | Sort-Object -Unique)) -join ' + '
if (-not $PowerStates) { $PowerStates = 'невідомо' }

$kpp37   = @($EvKpp | Where-Object { $_.Id -eq 37 })
$kp41    = @($EvSys | Where-Object { $_.Id -eq 41 -and $_.ProviderName -eq 'Microsoft-Windows-Kernel-Power' })
$ev6008  = @($EvSys | Where-Object { $_.Id -eq 6008 })
$bugchk  = @($EvSys | Where-Object { $_.Id -eq 1001 -and $_.ProviderName -match 'WER-SystemErrorReporting' })
$tdr     = @($EvSys | Where-Object { $_.Id -eq 4101 })
# by provider: Kernel-Boot 153 and Hyper-V 129 are not disk events
$stor    = @($EvSys | Where-Object { $_.Id -in 7, 11, 51, 129, 153 -and $_.ProviderName -match 'disk|stor|nvme|iaStor|ahci|amd_?sata|Ntfs' })
$lowmem  = @($EvSys | Where-Object { $_.Id -eq 2004 })
$boots   = @($EvSys | Where-Object { $_.Id -eq 12 -and $_.ProviderName -eq 'Microsoft-Windows-Kernel-General' })
# unexpected shutdowns in plain words; disk errors with the disk they are about (model, bus)
$Shutdowns = @(); $DiskGroups = @()
if ($SharedOk) {
    try { $Shutdowns = Get-Crashes $kp41 $ev6008; $Shutdowns = @($Shutdowns) } catch { $Notes.Add('Розбір аварійних вимкнень не вдався: ' + $_.Exception.Message) }
    try {
        $DiskNow = Get-DiskInventory; $DiskHist = Get-DiskHistory $Since.AddDays(-30)
        Save-Csv $DiskHist 'disks_history.csv'
        if ($stor.Count) { $DiskGroups = Get-DiskErrorGroups $stor $DiskNow $DiskHist; $DiskGroups = @($DiskGroups) }
    } catch { $Notes.Add('Розбір помилок дисків не вдався: ' + $_.Exception.Message) }
}
$hangs   = @($EvApp | Where-Object { $_.Id -eq 1002 -and $_.ProviderName -eq 'Application Hang' })
$crashes = @($EvApp | Where-Object { $_.Id -eq 1000 -and $_.ProviderName -eq 'Application Error' })
# Program name of a crash/hang record (Properties[0]), on one line and short enough for the summary.
function Get-AppEvName($E) {
    $n = ([string]$E.Properties[0].Value -replace '\s+', ' ').Trim()
    if (-not $n) { $n = '?' }
    if ($n.Length -gt 40) { $n = $n.Substring(0, 39) + '…' }
    $n
}
# Windows Error Reporting re-sends a queued report (same Report Id, same dump file) many times a day until the upload
# works, so the raw event count means nothing: count each report once and date it by its dump (NAME-yyyyMMdd-HHmm.dmp).
function Get-LiveKernelReports($Events) {
    $seen = @{}
    foreach ($e in $Events) {
        if (-not $e.Properties -or $e.Properties.Count -lt 16 -or [string]$e.Properties[2].Value -ne 'LiveKernelEvent') { continue }
        $m = [regex]::Match([string]$e.Properties[15].Value, '([^\\\s]+-(\d{8}-\d{4})\.dmp)')
        $rid = if ($e.Properties.Count -gt 19) { [string]$e.Properties[19].Value } else { '' }
        $key = if ($m.Success) { $m.Groups[1].Value } elseif ($rid) { $rid } else { [string]$e.RecordId }
        if ($seen.ContainsKey($key)) { $seen[$key].Sent++; continue }
        $when = $e.TimeCreated
        if ($m.Success) { try { $when = [datetime]::ParseExact($m.Groups[2].Value, 'yyyyMMdd-HHmm', [Globalization.CultureInfo]::InvariantCulture) } catch { } }
        $seen[$key] = [pscustomobject]@{ Key = $key; Code = ([string]$e.Properties[5].Value).ToLower(); When = $when; Sent = 1 }
    }
    @($seen.Values)
}
function Get-LkeText($Reports) {
    (@($Reports) | Group-Object Code | Sort-Object Count -Descending | ForEach-Object {
        $what = switch ($_.Name) { '117' { 'тайм-аут відеодрайвера' } '141' { 'відеоядро не відповідало' } '144' { 'контролер USB 3' } '193' { 'графічне ядро Windows' } default { '' } }
        '{0} x{1}{2}' -f $_.Name, $_.Count, $(if ($what) { " ($what)" } else { '' })
    }) -join ', '
}
# Errors of the graphics driver, one row per driver.
function Get-DriverErrorGroups($Events) {
    foreach ($g in @(@($Events) | Where-Object { $_ } | Group-Object ProviderName | Sort-Object Count -Descending)) {
        $ev = @($g.Group | Sort-Object TimeCreated)
        [pscustomobject]@{
            Driver = $g.Name
            Maker  = $(if ($g.Name -match '^nv') { 'NVIDIA' } elseif ($g.Name -match '^amd') { 'AMD' } else { 'Intel' })
            Count  = $ev.Count
            Days   = @($ev | Group-Object { $_.TimeCreated.Date }).Count
            Last   = $ev[-1].TimeCreated
            Ids    = (@($ev | Group-Object Id | Sort-Object Count -Descending | Select-Object -First 4 | ForEach-Object { '{0} ×{1}' -f $_.Name, $_.Count }) -join ', ')
        }
    }
}
function Format-DriverErrors($G, [int]$Days) { '{0} ({1}): {2} за {3} дн. (днів із помилками: {4}), востаннє {5}; події {6}' -f $G.Maker, $G.Driver, $G.Count, $Days, $G.Days, (Format-When $G.Last), $G.Ids }
# Programs that crash again and again. $Services: Win32_Service, to say which service it is.
function Get-RepeatCrashes($Events, $Services, [int]$Min = 10) {
    foreach ($g in @(@($Events) | Where-Object { $_ } | Group-Object { Get-AppEvName $_ } | Where-Object { $_.Count -ge $Min } | Sort-Object Count -Descending)) {
        $ev = @($g.Group | Sort-Object TimeCreated)
        $path = if ($ev[-1].Properties.Count -gt 10) { [string]$ev[-1].Properties[10].Value } else { '' }
        $svc = @($Services | Where-Object { $_ -and $g.Name -match '\.' -and ([string]$_.PathName).IndexOf('\' + $g.Name, [StringComparison]::OrdinalIgnoreCase) -ge 0 })[0]
        [pscustomobject]@{
            Name    = $g.Name
            Count   = $ev.Count
            Days    = @($ev | Group-Object { $_.TimeCreated.Date }).Count
            DayMax  = [int](@($ev | Group-Object { $_.TimeCreated.Date } | Measure-Object Count -Maximum)[0].Maximum)
            Last    = $ev[-1].TimeCreated
            Path    = $path
            Service = $(if ($svc) { [string]$svc.DisplayName } else { '' })
        }
    }
}
$GpuErrors = @(Get-DriverErrorGroups $EvGpu)
$CrashLoops = @(Get-RepeatCrashes $crashes $Services)
$liveKeAll  = @(Get-LiveKernelReports $EvWer)
$liveKe     = @($liveKeAll | Where-Object { $_.When -ge $Since })
$liveKeOld  = @($liveKeAll | Where-Object { $_.When -lt $Since })
$liveKeSent = @($EvWer | Where-Object { $_.Properties -and $_.Properties.Count -gt 2 -and [string]$_.Properties[2].Value -eq 'LiveKernelEvent' }).Count
$hangTop = ($hangs | Group-Object { Get-AppEvName $_ } | Sort-Object Count -Descending | Select-Object -First 5 | ForEach-Object { '{0} x{1}' -f $_.Name, $_.Count }) -join ', '
$crashTop = ($crashes | Group-Object { Get-AppEvName $_ } | Sort-Object Count -Descending | Select-Object -First 5 | ForEach-Object { '{0} x{1}' -f $_.Name, $_.Count }) -join ', '
$thermTop = ($EvThermal | Group-Object Id | Sort-Object Count -Descending | ForEach-Object { 'id {0} x{1}' -f $_.Name, $_.Count }) -join ', '

# Load while the user was active vs. while nobody touched the laptop.
$ActiveRows = @($Rows | Where-Object { $_.IdleSec -ne '' -and [double]$_.IdleSec -lt 60 })
$IdleRows = @($Rows | Where-Object { $_.IdleSec -ne '' -and [double]$_.IdleSec -ge $IdleThreshold })
$sCpuActive = Get-Stat ($ActiveRows | ForEach-Object { $_.CpuPct }); $sCpuIdle = Get-Stat ($IdleRows | ForEach-Object { $_.CpuPct })
$sPkgActive = Get-Stat ($ActiveRows | ForEach-Object { $_.PkgW });   $sPkgIdle = Get-Stat ($IdleRows | ForEach-Object { $_.PkgW })
$IdleTop = @()
if ($IdleWeight -gt 0) {
    $IdleTop = @($AggIdle.GetEnumerator() | ForEach-Object { [pscustomobject]@{ Name = $_.Key; AvgCpu = $_.Value / $IdleWeight } } | Sort-Object AvgCpu -Descending | Select-Object -First 8)
}
$IdleTopText = ($IdleTop | ForEach-Object { '{0} {1}%' -f $_.Name, (Num $_.AvgCpu 1) }) -join ', '
$IsAmd = [bool]($cpus | Where-Object { $_.Manufacturer -match 'AMD' })
$IsT14sAmd = $IsAmd -and (([string]$csp.Version -match 'T14s Gen 1') -or ([string]$cs.Model -match '^20U[HJ]'))

$TopAgg = @()
if ($TotalWeight -gt 0) {
    $TopAgg = @($Agg.GetEnumerator() | ForEach-Object {
        [pscustomobject]@{
            Name      = $_.Key
            AvgCpu    = $_.Value.CpuSum / $TotalWeight
            MaxCpu    = $_.Value.CpuMax
            AvgIoMBs  = $_.Value.IoSum / $TotalWeight
            AvgWrMBs  = $_.Value.WrSum / $TotalWeight
            WrMB      = $_.Value.WrSum   # MB (binary) written in the observation
            Instances = $_.Value.Pids.Count
            Info      = $InfoByName[([string]$_.Key).ToLower()]
        }
    } | Sort-Object AvgCpu -Descending)
}
Save-Csv ($TopAgg | Select-Object Name, @{ n = 'AvgCpuPct'; e = { Num $_.AvgCpu 2 } }, @{ n = 'MaxCpuPct'; e = { Num $_.MaxCpu 1 } }, @{ n = 'AvgIoMBs'; e = { Num $_.AvgIoMBs 2 } }, @{ n = 'AvgWrMBs'; e = { Num $_.AvgWrMBs 3 } }, Instances, Info) 'processes_summary.csv'
$TopPid = @()
if ($TotalWeight -gt 0) {
    $TopPid = @($AggPid.Values | ForEach-Object { [pscustomobject]@{ Pid = $_.Pid; Name = $_.Name; AvgCpu = $_.CpuSum / $TotalWeight } } | Sort-Object AvgCpu -Descending | Select-Object -First 10)
}

$Flags = New-Object System.Collections.Generic.List[string]
function Flag([string]$Text) { $Flags.Add('[!] ' + $Text) }
function Info([string]$Text) { $Flags.Add('[i] ' + $Text) }
function Get-ColStat($R, [string]$Name) { Get-Stat (@($R) | ForEach-Object { $_.$Name }) }

# --- a slow clock under load: heat or a power limit. Cleaning helps only against heat, so the two must not be mixed up.
# Power modes that hold the processor back on purpose, in the words the user sees. $Plan: "powercfg /getactivescheme".
function Get-QuietModes([string]$Plan, $OverlayAc, $OverlayDc, [string]$Power, $MakerMode) {
    if ($Power -eq 'battery') { 'робота від батареї' }
    $name = if ($Plan -match '\((.+)\)\s*\*?\s*$') { $Matches[1].Trim() } else { '' }
    if ($Plan -match 'a1841308-3541-4fab-bc81-f71556f20b4a' -or $name -match 'silent|quiet|whisper|power ?sav|energy ?sav|battery|\beco|тих(а|ий|о)|економ|ощадж|экономия|энергосбер') {
        'схема живлення «{0}»' -f $(if ($name) { $name } else { 'Економія енергії' })
    }
    if ([string]$(if ($Power -eq 'battery') { $OverlayDc } else { $OverlayAc }) -eq '961cc777-2547-4f9d-8174-7d86181b8a7a') { 'режим живлення Windows «Найкраща енергоефективність»' }
    if ($null -ne $MakerMode -and [int]$MakerMode -eq 1) { 'тихий режим ноутбука (Fn+Q)' }
}
# 'heat': the processor is near its own limit or was slowed down to cool off; 'power': it is far from the limit all the
# time, so only a power budget holds it; '': the temperature is not known, or the power went down during the load while
# the processor was cool (the end of the short boost, or a hot case: this can not be told apart).
# $W0, $W1: watts at the start and at the end of the load.
function Get-ThrottleCause($Temp, $Lim, $PassiveMin, $W0, $W1, [bool]$Quiet) {
    if ($null -ne $PassiveMin -and $PassiveMin -lt 100) { return 'heat' }
    if ($null -eq $Temp) { return '' }
    if ($Temp -ge $Lim.Warm) { return 'heat' }
    if ($Temp -gt $Lim.Warm - 20) { return '' }
    if ($Quiet -or $null -eq $W0 -or $null -eq $W1 -or $W1 -ge 0.75 * $W0) { return 'power' }
    ''
}
# What to say after "the clock is low": for 'power' that it is not heat, what holds it, and what to do about it.
function Get-PowerLimitText($Temp, $Watts, [string[]]$Quiet, [string]$ModeHelp) {
    $q = @($Quiet | Where-Object { $_ })
    $t = 'Це не перегрів: процесор мав щонайбільше {0} °C. Його стримує обмеження потужності{1}' -f (Num $Temp 0), $(if ($null -ne $Watts) { ' ({0} Вт)' -f (Num $Watts 0) } else { '' })
    $t += if ($q.Count) { ', бо зараз увімкнено: {0}.' -f ($q -join ', ') } else { ': так буває через тихий чи ощадливий режим у програмі виробника, слабку або не рідну зарядку.' }
    $t += ' Чистка й термопаста тут не допоможуть.'
    $t + $(if ($q.Count -eq 1 -and $q[0] -eq 'робота від батареї') { ' Підʼєднайте зарядку й повторіть перевірку.' }
        else { ' Увімкніть режим продуктивності й повторіть перевірку.' + $(if ($ModeHelp) { ' Де це: {0}.' -f $ModeHelp } else { '' }) })
}
$ModeHelp = ''
if ($SharedOk) { try { $ModeHelp = [string](Get-LaptopHelp (Get-LaptopId)).Modes } catch { } }
$MakerMode = if ($Maker) { $Maker.Mode } else { $null }
$StressCause = ''   # why the clock was low in the stress test

# --- stress test: does the cooling hold the clock under full load, does the RAM hold its data when hot
$StressLines = New-Object System.Collections.Generic.List[string]
$StressRows = @($AllRows | Where-Object { $_.Phase -eq 'stress' })
$CoolRows = @($AllRows | Where-Object { $_.Phase -eq 'cool' })
if ($StressRows.Count -ge 4) {
    $si = $PhaseInfo['stress']
    $dur = [double]$StressRows[-1].PhaseSec
    $early = @($StressRows | Where-Object { [double]$_.PhaseSec -le 30 })
    if (-not $early.Count) { $early = @($StressRows[0]) }
    $lateFrom = [math]::Max(35, $dur - [math]::Min(180, $dur * 0.4))
    $late = @($StressRows | Where-Object { [double]$_.PhaseSec -ge $lateFrom })
    if (-not $late.Count) { $late = @($StressRows[-1]) }
    $eW = Get-ColStat $early 'StressWork'; $lW = Get-ColStat $late 'StressWork'
    $eF = Get-ColStat $early 'FreqMHz';    $lF = Get-ColStat $late 'FreqMHz'
    $eP = Get-ColStat $early 'PerfPct';    $lP = Get-ColStat $late 'PerfPct'
    $eK = Get-ColStat $early 'PkgW';       $lK = Get-ColStat $late 'PkgW'
    $eT = Get-ColStat $early 'TzMaxC';     $lT = Get-ColStat $late 'TzMaxC'
    $lC = Get-ColStat $late 'CpuPct'
    $limS = Get-ColStat $StressRows 'PerfLimitPct'
    $tzAll = Get-ColStat $AllRows 'TzMaxC'
    $tzReal = [bool]($tzAll -and ($tzAll.Max - $tzAll.Min) -ge 3)
    $limFlags = (@($StressRows | ForEach-Object { $_.LimitFlags } | Where-Object { $_ -ne '' -and $_ -ne '0' } | Sort-Object -Unique)) -join ', '
    $stallS = @($StressRows | Where-Object { [double]$_.GapSec -gt $StallLimit })
    $drop = $null
    if ($eW -and $lW -and $eW.Avg -gt 0) { $drop = (1 - $lW.Avg / $eW.Avg) * 100 }
    $mins = [math]::Round($dur / 60, 1)

    $StressLines.Add(('Тривав {0} хв з {1}, потоків процесора: {2}, живлення: {3}{4}' -f $mins, (Format-When $si.Start 'HH:mm:ss'), $StressCfg.Threads, (Format-PowerSrc $StressCfg.Power), $(if ($si.Skipped) { ', завершено достроково' } else { '' })))
    $StressLines.Add(('                     перші 30 с   останні {0} хв' -f [math]::Max(0.1, [math]::Round(($dur - $lateFrom) / 60, 1))))
    $StressLines.Add(('Швидкість роботи   : {0,10}   {1,10}   (відносна)' -f '100%', $(if ($null -ne $drop) { '{0}%' -f (Num (100 - $drop) 0) } else { 'н/д' })))
    $StressLines.Add(('Частота, МГц       : {0,10}   {1,10}' -f (S $eF Avg), (S $lF Avg)))
    $StressLines.Add(('% від базової      : {0,10}   {1,10}' -f (S $eP Avg), (S $lP Avg)))
    $StressLines.Add(('Потужність, Вт     : {0,10}   {1,10}' -f (S $eK Avg 1), (S $lK Avg 1)))
    $StressLines.Add(('Зона ACPI макс., °C: {0,10}   {1,10}{2}' -f (S $eT Max 1), (S $lT Max 1), $(if (-not $tzReal) { '   (зона стоїть на місці: це не справжній датчик процесора)' } else { '' })))
    $StressLines.Add(('Навантаження, %    : {0,10}   {1,10}' -f (S (Get-ColStat $early 'CpuPct') Avg), (S $lC Avg)))
    $StressLines.Add(('Обмеження продуктивності: мінімум {0}%, прапорці обмежень: {1}; зависань: {2}' -f (S $limS Min), $(if ($limFlags) { $limFlags } else { 'немає' }), $stallS.Count))
    $StressLines.Add('По хвилинах:')
    $StressLines.Add('   хв  роб.%  част. МГц  баз.%     Вт  зона°C  SSD°C  обмеж%')
    $ref = if ($eW) { $eW.Avg } else { 0 }
    foreach ($g in @($StressRows | Group-Object { [int][math]::Floor([double]$_.PhaseSec / 60) })) {
        $gw = Get-ColStat $g.Group 'StressWork'
        $wp = if ($gw -and $ref -gt 0) { Num ($gw.Avg / $ref * 100) 0 } else { '' }
        $StressLines.Add(('  {0,3}  {1,5}  {2,9}  {3,5}  {4,5}  {5,6}  {6,5}  {7,6}' -f ([int]$g.Name + 1), $wp, (S (Get-ColStat $g.Group 'FreqMHz') Avg), (S (Get-ColStat $g.Group 'PerfPct') Avg), (S (Get-ColStat $g.Group 'PkgW') Avg 1), (S (Get-ColStat $g.Group 'TzMaxC') Max 1), (S (Get-ColStat $g.Group 'SsdC') Max), (S (Get-ColStat $g.Group 'PerfLimitPct') Min)))
    }
    if ($CoolRows.Count) {
        $endRows = @($CoolRows | Select-Object -Last 3)
        $StressLines.Add(('Охолодження {0} хв: зона {1} °C наприкінці навантаження, {2} °C через 1 хв, {3} °C у кінці; наприкінці {4} Вт, навантаження {5}%' -f [math]::Round([double]$CoolRows[-1].PhaseSec / 60, 1), (S $lT Max 1), (S (Get-ColStat @($CoolRows | Where-Object { [double]$_.PhaseSec -le 60 }) 'TzMaxC') Min 1), (S (Get-ColStat $endRows 'TzMaxC') Min 1), (S (Get-ColStat $endRows 'PkgW') Avg 1), (S (Get-ColStat $endRows 'CpuPct') Avg)))
    }
    $kppS = @(Get-Events @{ LogName = 'System'; ProviderName = 'Microsoft-Windows-Kernel-Processor-Power'; Id = 37; StartTime = $si.Start } 100)
    $thS = @(Get-Events @{ LogName = 'Microsoft-Windows-Kernel-Power/Thermal-Operational'; StartTime = $si.Start } 100)
    $StressLines.Add(('Подій від початку тесту: обмеження частоти прошивкою (Kernel-Processor-Power 37) {0}, у тепловому журналі {1}' -f $kppS.Count, $thS.Count))

    $stC = Get-ColStat $StressRows 'CpuC'
    $stTemp = if ($stC) { $stC.Max } elseif ($tzReal -and $lT) { (Get-ColStat $StressRows 'TzMaxC').Max } else { $null }
    $stPas = Get-ColStat $StressRows 'TzPassiveMin'
    $stQuiet = @(Get-QuietModes $ActiveScheme $Overlay.ActiveOverlayAcPowerScheme $Overlay.ActiveOverlayDcPowerScheme $StressCfg.Power $MakerMode)
    $StressCause = Get-ThrottleCause $stTemp $Lim $(if ($stPas) { $stPas.Min } else { $null }) $(if ($eK) { $eK.Avg } else { $null }) $(if ($lK) { $lK.Avg } else { $null }) ([bool]$stQuiet.Count)
    $powerText = if ($StressCause -eq 'power') { Get-PowerLimitText $stTemp $(if ($lK) { $lK.Avg } else { $null }) $stQuiet $ModeHelp } else { '' }
    $loadOk = -not ($lC -and $lC.Avg -lt 85)
    if ($dur -lt 120) {
        Info ('Стрес-тест тривав лише {0} хв: замало, щоб судити про тротлінг (треба щонайменше 2 хв, типово 8).' -f $mins)
    } elseif (-not $loadOk) {
        Flag ('Під час стрес-тесту процесор був завантажений лише на {0}%, тож його частота мало про що говорить. Щось стримувало тест: енергозбереження Windows, інша важка програма чи обмеження живлення.' -f (S $lC Avg))
    } else {
        if ($lP) {
            $txt = 'після {0} хв повного навантаження процесор працював на {1} МГц, це {2}% від базової частоти (перші 30 с: {3} МГц, {4}%)' -f $mins, (S $lF Avg), (S $lP Avg), (S $eF Avg), (S $eP Avg)
            if ($lP.Avg -lt 95 -and $powerText) { Flag ('Стрес-тест: ' + $txt + '. ' + $powerText) }
            elseif ($lP.Avg -lt 75) { Flag ('Стрес-тест: ' + $txt + '. Сильний тротлінг: ноутбук не тримає навіть базову частоту. Звичні причини: пил у радіаторі, висохла термопаста, слабкий вентилятор; або обмеження живлення (слабка зарядка, режим економії батареї).') }
            elseif ($lP.Avg -lt 95) { Flag ('Стрес-тест: ' + $txt + '. Помірний тротлінг: під тривалим навантаженням частота нижча за базову.') }
            else { Info ('Стрес-тест: ' + $txt + '. Охолодження тримає базову частоту або вищу.') }
        }
        if ($null -ne $drop) {
            if ($drop -ge 45 -and $powerText) { Info ('Стрес-тест: швидкість роботи впала на {0}% від перших 30 с, хоча процесор не гарячий: закінчився короткий розгін, далі діє обмеження потужності.' -f (Num $drop 0)) }
            elseif ($drop -ge 45) { Flag ('Стрес-тест: швидкість роботи впала на {0}% від перших 30 с. Справний ноутбук втрачає до ~25-30%, коли закінчується короткий розгін; таке падіння означає тротлінг.' -f (Num $drop 0)) }
            elseif ($drop -ge 5) { Info ('Стрес-тест: швидкість роботи впала на {0}% від перших 30 с (до ~25-30% це нормальний кінець короткого розгону).' -f (Num $drop 0)) }
            else { Info 'Стрес-тест: швидкість роботи трималась рівно від перших 30 с до кінця.' }
        }
    }
    if ($eK -and $lK) {
        $pkgText = 'Стрес-тест: потужність процесора {0} Вт у перші 30 с, {1} Вт наприкінці.' -f (S $eK Avg 1), (S $lK Avg 1)
        if ($IsT14sAmd) { $pkgText += ' Для порівняння: справний T14s Gen 1 AMD споживає ~25 Вт короткочасно, далі ~18 Вт (огляд Notebookcheck, 4750U).' }
        Info $pkgText
    }
    if ($tzReal -and $lT -and $lT.Max -ge $Lim.Hot) { Flag ('Стрес-тест: температурна зона досягла {0} °C.' -f (S $lT Max 1)) }
    if ($stallS.Count) { Flag ('Під час стрес-тесту система зависала (разів: {0}; заміри запізнювались понад {1} с): під навантаженням і в нагріві вона зависає.' -f $stallS.Count, $StallLimit) }
    if ($kppS.Count) { Flag ('Під час стрес-тесту прошивка обмежувала частоту процесора (Kernel-Processor-Power 37, разів: {0}).' -f $kppS.Count) }
    if ($StressCfg.Power -eq 'battery') { Info 'Стрес-тест ішов від батареї: обмеження живлення там нижчі, ніж від зарядки, тож частота мало що каже про охолодження. Повторіть його на зарядці.' }
}
elseif ($PhaseInfo['stress']) { Info 'Стрес-тест був закороткий, щоб робити висновки (менше 4 замірів).' }

# --- maintenance (dust, thermal paste, fan) from the stress test: heat per watt against the quiet part of the
# observation, the spread between cores, the fan (Get-CoolingAdvice in mailer.ps1, the same as the daily report)
$MaintLines = New-Object System.Collections.Generic.List[string]
$CoolingOk = $false   # the test showed that the cooling is fine: no general "clean it, it is old" advice then
if ($StressRows.Count -ge 4 -and (Get-Command Get-CoolingAdvice -ErrorAction SilentlyContinue)) {
    try {
        $obsAll = @($AllRows | Where-Object { $_.Phase -eq 'observe' -and $_.CpuPct -ne '' })
        $obs = @($obsAll | Where-Object { [double]$_.CpuPct -le 10 })
        if (-not $obs.Count -and $obsAll.Count) { $obs = @($obsAll | Sort-Object { [double]$_.CpuPct } | Select-Object -First ([math]::Max(3, [int]($obsAll.Count * 0.2)))) }
        $endSec = [double]$StressRows[-1].PhaseSec
        $lateM = @($StressRows | Where-Object { [double]$_.PhaseSec -ge $endSec - 120 })
        $useSens = @($lateM | Where-Object { $_.CpuC -ne '' }).Count -and @($obs | Where-Object { $_.CpuC -ne '' }).Count
        $tcol = if ($useSens) { 'CpuC' } elseif ($tzReal) { 'TzMaxC' } else { '' }
        $mt = @{ Time = Get-Date; Mode = ''; Src = $(if ($useSens) { 'sensor' } else { 'zone' }); C = $null; CIdle = $null; Spread = $null; Fan = $null }
        if ($tcol) { $mt.C = (Get-ColStat $lateM $tcol).Avg; $mt.CIdle = (Get-ColStat $obs $tcol).Avg }
        $mt.W = (Get-ColStat $lateM 'PkgW').Avg; $mt.WIdle = (Get-ColStat $obs 'PkgW').Avg
        $sp = @($lateM | Where-Object { $_.CoreMaxC -ne '' -and $_.CoreMinC -ne '' } | ForEach-Object { [double]$_.CoreMaxC - [double]$_.CoreMinC })
        if ($sp.Count) { $mt.Spread = ($sp | Measure-Object -Average).Average }
        $fs = Get-ColStat $lateM 'FanRpm'
        if ($fs) { $mt.Fan = $fs.Avg }
        $adv = Get-CoolingAdvice @($mt)
        foreach ($x in $adv.Lines) { $MaintLines.Add($x) }
        if ($StressCause -eq 'power' -and $loadOk -and $lP -and $lP.Avg -lt 95) {
            # held back by a power limit: the cooling was tried on a part of the heat only, and in a quiet mode the fan is slow
            $CoolingOk = $true
            $MaintLines.Add(('Перегріву немає: під повним навантаженням процесор мав щонайбільше {0} °C. Але охолодження перевірено лише на {1} Вт, бо процесор стримувало обмеження потужності. Чистити зараз немає потреби; щоб знати напевно, повторіть перевірку в режимі продуктивності.' -f (Num $stTemp 0), (S $lK Avg)))
        } elseif ($adv.Actions.Count) {
            $MaintLines.Add('Що зробити:')
            foreach ($x in $adv.Actions) { $MaintLines.Add('  → ' + $x) }
            Flag ('Обслуговування: ' + ($adv.Actions -join ' ') + ' Чому — у розділі «Обслуговування».')
        } elseif ($adv.Ok) { $CoolingOk = $true; $MaintLines.Add('Охолодження в нормі: чистити чи міняти термопасту зараз не потрібно.') }
    } catch { $Notes.Add('Порада щодо обслуговування: ' + $_.Exception.Message) }
}

if ($MemTest) {
    $gb = Num ($MemTest.CheckedMB / 1024) 1
    $StressLines.Add(('Перевірка памʼяті: ділянка {0} МБ, прочитано {1} ГБ, повних проходів {2}, помилок {3} {4}' -f $MemTest.AllocMB, $gb, $MemTest.Passes, $MemTest.Errors, $MemTest.FirstErrors))
    if ($MemTest.Errors -gt 0) { Flag ('Перевірка памʼяті під час стрес-тесту знайшла ПОМИЛКИ: {0} на {1} ГБ прочитаного. Несправна чи нестабільна памʼять спричиняє зависання й збої{3}. Перші помилки: {2}' -f $MemTest.Errors, $gb, $MemTest.FirstErrors, $(if ($IsT14sAmd) { '; на T14s памʼять напаяна на плату, тож це ремонт плати' } else { '' })) }
    elseif ($MemTest.CheckedMB -gt 0) { Info ('Перевірка памʼяті під час стрес-тесту: прочитано {0} ГБ (ділянка {1} МБ, повних проходів {2}), помилок немає. Це лише частина памʼяті; повна перевірка: засіб перевірки памʼяті Windows (mdsched.exe) або MemTest86+ з флешки.' -f $gb, $MemTest.AllocMB, $MemTest.Passes) }
    if ($MemTest.Note) { $Notes.Add('Перевірка памʼяті: ' + $MemTest.Note) }
}

# --- drives: SMART (smartctl) and SSD temperature during the run
$CritBits = [ordered]@{ 1 = 'резерв вільних блоків нижче порогу'; 2 = 'температура понад межу'; 4 = 'надійність знизилась'; 8 = 'перейшов у режим лише читання'; 16 = 'збій резервного живлення' }
foreach ($s in $Smart) {
    $nm = if ($s.Model) { $s.Model } else { $s.Device }
    if ($s.Passed -eq $false) { Flag ('SMART: {0} повідомляє про НЕСПРАВНІСТЬ. Негайно скопіюйте з нього дані.' -f $nm) }
    if ([int]$s.CriticalWarning -gt 0) { Flag ('Критичне попередження SMART на {0}: {1}.' -f $nm, (($CritBits.Keys | Where-Object { [int]$s.CriticalWarning -band $_ } | ForEach-Object { $CritBits[[object]$_] }) -join ', ')) }   # [object]: an int would index by position
    if ($s.MediaErrors -gt 0) { Flag ('{0}: помилок носія {1} (дані, які диск не зміг прочитати).' -f $nm, $s.MediaErrors) }
    if ($s.UsedPct -ge 80) { Flag ('{0} вичерпав {1}% свого ресурсу запису.' -f $nm, $s.UsedPct) }
    if ($null -ne $s.SparePct -and $null -ne $s.SpareThreshPct -and $s.SparePct -le $s.SpareThreshPct + 10) { Flag ('{0}: резервних блоків {1}% (межа {2}%).' -f $nm, $s.SparePct, $s.SpareThreshPct) }
    if ($s.CritTempMin -gt 0) { Flag ('{0} за весь час провів {1} хв понад КРИТИЧНУ температуру.' -f $nm, $s.CritTempMin) }
    if ($s.Media -eq 'HDD' -and $s.TempC -ge $HddHotC) { Flag ('{0}: {1} °C. Жорсткі диски розраховані на температуру до {2} °C: від перегріву вони псуються.' -f $nm, $s.TempC, $HddHotC) }
    if ($s.WarnTempMin -ge 10) { Flag ('{0} за весь час провів {1} хв понад робочу межу температури ({2} °C): він перегрівається й сам себе гальмує, а це схоже на зависання.' -f $nm, $s.WarnTempMin, $s.TempWarnC) }
    elseif ($s.WarnTempMin -gt 0) { Info ('{0} за весь час провів {1} хв понад робочу межу температури.' -f $nm, $s.WarnTempMin) }
    if ($s.Reallocated -gt 0 -or $s.Pending -gt 0 -or $s.Uncorrectable -gt 0 -or $s.ReadFailures -gt 0) { Flag ('{0}: перепризначених секторів {1}, нестабільних {2}, невиправних {3}, невдалих читань {4}. Диски з такими помилками відмовляють значно частіше: скопіюйте важливі файли на інший диск чи в хмару.' -f $nm, [double]$s.Reallocated, [double]$s.Pending, [double]$s.Uncorrectable, [double]$s.ReadFailures) }
    if ($s.CrcErrors -gt 0) { Info ('{0}: помилок CRC інтерфейсу {1} (кабель чи розʼєм).' -f $nm, $s.CrcErrors) }
}
$sSsd = Get-ColStat $AllRows 'SsdC'
$ssdWarn = (@($Smart | Where-Object { $_.TempWarnC -gt 0 }) | Measure-Object TempWarnC -Minimum).Minimum
if ($sSsd) {
    if ($ssdWarn -and $sSsd.Max -ge $ssdWarn) { Flag ('SSD нагрівся до {0} °C під час перевірки, на рівні чи вище своєї робочої межі {1} °C: він сам себе гальмує, а це схоже на зависання.' -f (S $sSsd Max), $ssdWarn) }
    elseif ($sSsd.Max -ge 70) { Info ('SSD нагрівся до {0} °C під час перевірки.' -f (S $sSsd Max)) }
}
if ($EvMemDiag.Count) {
    $md = $EvMemDiag[0]
    if ($md.Id -in 1102, 1202 -or $md.Level -in 1, 2) { Flag ('Засіб перевірки памʼяті Windows знайшов апаратні помилки памʼяті ({0}).' -f (Format-When $md.TimeCreated)) }
    elseif ($md.Id -in 1101, 1201) { Info ('Засіб перевірки памʼяті Windows ({0}) помилок не знайшов.' -f (Format-When $md.TimeCreated)) }
    else { Info ('Засіб перевірки памʼяті Windows ({0}): {1}' -f (Format-When $md.TimeCreated), (Short $md.Message 200)) }
}
if ("$($bios.SMBIOSBIOSVersion)" -match '^R1C') { Info ('BIOS {0} (ThinkPad T14s / X13 Gen 1 AMD). Порівняйте з найновішою на сторінці Lenovo ds544980 (не ds544146, та для Intel); оновлюйте лише пакетом Lenovo і на зарядці.' -f $bios.SMBIOSBIOSVersion) }

if ($kpp37.Count) { Flag ('За {1} дн. прошивка обмежувала частоту процесора (Kernel-Processor-Power 37, разів: {0}), востаннє {2}. Так буває при перегріві або обмеженні живлення (слабка чи не рідна зарядка, зношена батарея).' -f $kpp37.Count, $EventDays, (Get-LastTime $kpp37)) }
# the hottest the processor was in these samples: its sensor, or an ACPI zone that really moves
function Get-RowsTemp($R, $Zone) {
    $c = Get-ColStat $R 'CpuC'
    if ($c) { return $c.Max }
    if ($Zone -and ($Zone.Max - $Zone.Min) -ge 3) { $z = Get-ColStat $R 'TzMaxC'; if ($z) { return $z.Max } }
    $null
}
if ($nSlowBusy) {
    $sbT = Get-RowsTemp @($Rows | Where-Object { $_.CpuPct -ne '' -and $_.PerfPct -ne '' -and [double]$_.CpuPct -ge 40 -and [double]$_.PerfPct -lt 60 }) $sTz
    $sbWhy = switch (Get-ThrottleCause $sbT $Lim $(if ($sPas) { $sPas.Min } else { $null }) $null $null $false) {
        'heat' { 'тротлінг від перегріву' + $(if ($null -ne $sbT) { ' (процесор мав до {0} °C)' -f (Num $sbT 0) } else { '' }) }
        'power' { 'процесор тоді мав щонайбільше {0} °C, тож це не перегрів, а обмеження потужності (режим живлення, зарядка чи батарея)' -f (Num $sbT 0) }
        default { 'тротлінг (перегрів, PROCHOT чи обмеження живлення)' }
    }
    Flag ('Під навантаженням (від 40%) процесор працював нижче 60% базової частоти в {0} з {1} замірів: {2}.' -f $nSlowBusy, $N, $sbWhy)
}
if ($nLowClk) {
    $lcT = Get-RowsTemp @($Rows | Where-Object { $_.CpuPct -ne '' -and $_.FreqMHz -ne '' -and [double]$_.CpuPct -ge 25 -and [double]$_.FreqMHz -gt 0 -and [double]$_.FreqMHz -lt 1000 }) $sTz
    $lcCool = (Get-ThrottleCause $lcT $Lim $(if ($sPas) { $sPas.Min } else { $null }) $null $null $false) -eq 'power'
    Flag ('Частота процесора під навантаженням падала нижче 1000 МГц у {0} замірах (мінімум {1} МГц): {2}, на такій швидкості система ніби зависає.' -f $nLowClk, (S $sFreq Min), $(if ($lcCool) { 'це не перегрів (щонайбільше {0} °C), а обмеження потужності' -f (Num $lcT 0) } else { 'жорсткий тротлінг' }))
}
if ($nLimited) { Flag ('Windows повідомляла про обмеження продуктивності процесора (<100%) у {0} замірах (мінімум {1}%). Див. LimitFlags у samples.csv.' -f $nLimited, (S $sLim Min)) }
if ($nPassive) { Flag ('Пасивне охолодження ACPI гальмувало процесор (обмеження зони <100%) у {0} замірах (мінімум {1}%).' -f $nPassive, (S $sPas Min)) }
if ($nReason) { Flag ('Температурна зона повідомляла причини тротлінгу в {0} замірах.' -f $nReason) }
if ($sTz -and $sTz.Max -ge $Lim.Warm) { Flag ('Температурна зона досягла {0} °C.' -f (S $sTz Max 1)) }
elseif ($sTz -and $sTz.Max -ge $Lim.Warm - 10) { Info ('Температурна зона досягла {0} °C.' -f (S $sTz Max 1)) }
if ($sTz -and ($sTz.Max - $sTz.Min) -lt 1 -and $sTz.Max -lt 50) { if (-not $sCpuC) { Info ('Температурна зона ACPI весь час показує {0} °C: найімовірніше, це не справжній датчик процесора. Судіть за частотою, потужністю й подіями або встановіть датчики (вкладка «Фоновий моніторинг»), щоб бачити справжню температуру.' -f (S $sTz Max 1)) } }
if (-not $sTz) { Info 'Температурних зон ACPI на цьому ноутбуці немає.' }
if ($sCpu -and $sCpu.Avg -ge 25) { Flag ('Середнє навантаження процесора {0}%: щось постійно його вантажить, див. головні процеси.' -f (S $sCpu Avg)) }
foreach ($f in $EnergyBad) {
    Flag ('{0} ({1}). {2} {3}' -f $(if ($f.Kind -eq 'miner') { 'На ноутбуці працював майнер' } else { 'Працювало щось підозріле: програма з назвою системної, але не з папки Windows' }), ($f.Folders -join ', '), (Get-EnergyFindingText $f $SrumDays),
        $(if (@($f.Files).Count) { 'Що робити — у розділі «Що робити далі».' } else { 'Якщо ви ще не змінювали паролів, зробіть це з іншого пристрою.' }))
}
if ($Srum) {
    # one program in several versions (each has its own folder) is one program here
    $badNames = @($EnergyBad | ForEach-Object { $_.Names })
    $top = @($Srum.Apps | Where-Object { $_.Name -notmatch '^(Unknown|System|System Interrupts|Registry)$' -and $badNames -notcontains $_.Name } | Group-Object Name | ForEach-Object { [pscustomobject]@{ Name = $_.Name; SharePct = ($_.Group | Measure-Object SharePct -Sum).Sum } } |
            Where-Object { $_.SharePct -ge 3 } | Sort-Object SharePct -Descending | Select-Object -First 5)
    if ($top.Count) { Info ('Найбільше енергії за {0} дн. витратили: {1}. Повний список — у розділі «Енергія програм».' -f $SrumDays, (($top | ForEach-Object { '{0} {1}%' -f $_.Name, (Num $_.SharePct 0) }) -join ', ')) }
}
if ($sRq -and $sRq.Avg -ge $NLogical) { Flag ('Черга процесора в середньому {0} (не менше {1} логічних ядер): потоки чекають на процесор.' -f (S $sRq Avg 1), $NLogical) }
if ($sDpc -and $sInt -and (($sDpc.Avg + $sInt.Avg) -ge 3 -or $sDpc.Max -ge 10 -or $sInt.Max -ge 10)) { Flag ('Багато часу на DPC і переривання (у середньому {0}%/{1}%, максимум {2}%/{3}%): якийсь драйвер працює неправильно (часто мережа, звук, ACPI, диск чи відео).' -f (S $sDpc Avg 1), (S $sInt Avg 1), (S $sDpc Max 1), (S $sInt Max 1)) }
if ($nDiskSat -ge [math]::Max(3, $N * 0.1)) { Flag ('Диск був зайнятий на 90%+ у {0} з {1} замірів.' -f $nDiskSat, $N) }
if ($sLat -and $sLat.Avg -ge 20) { Flag ('Середня затримка диска {0} мс (максимум {1} мс): повільний або несправний диск.' -f (S $sLat Avg 1), (S $sLat Max 0)) }
$hdd = @($Disks | Where-Object { "$($_.MediaType)" -eq 'HDD' })
$hddNames = @(if ($hdd.Count) { $hdd | ForEach-Object { [string]$_.FriendlyName } } else { $Smart | Where-Object { $_.Media -eq 'HDD' } | ForEach-Object { [string]$_.Model } })
if ($hddNames.Count) { Flag ('Є механічний жорсткий диск: {0}. Якщо на ньому стоїть Windows, сам HDD уже пояснює зависання й довге вмикання; заміна на SSD прискорить ноутбук найпомітніше.' -f ($hddNames -join ', ')) }
foreach ($d in $Disks) { if ($d.HealthStatus -and "$($d.HealthStatus)" -ne 'Healthy') { Flag ('Стан диска {0}: {1}' -f $d.FriendlyName, $d.HealthStatus) } }
foreach ($r in $DiskRel) {
    if ($r.Wear -ge 80) { Flag ('Диск {0} зношений на {1}%.' -f $r.DeviceId, $r.Wear) }
    if ($r.Temperature -ge 70) { Flag ('Температура диска {0}: {1} °C (максимум {2} °C).' -f $r.DeviceId, $r.Temperature, $r.TemperatureMax) }
    if ($r.ReadErrorsUncorrected -gt 0 -or $r.WriteErrorsUncorrected -gt 0) { Flag ('Диск {0} має невиправлені помилки читання/запису ({1}/{2}).' -f $r.DeviceId, $r.ReadErrorsUncorrected, $r.WriteErrorsUncorrected) }
}
$sysVol = $Vols | Where-Object { "$($_.DriveLetter)" -eq $env:SystemDrive.TrimEnd(':') } | Select-Object -First 1
$lowSpace = { param($v) if ($SharedOk) { Test-LowSpace ([double]$v.FreeGB) ([double]$v.SizeGB) } else { $v.FreeGB -lt 10 -or $v.FreeGB / $v.SizeGB -lt 0.1 } }
if ($sysVol -and $sysVol.SizeGB -gt 0 -and (& $lowSpace $sysVol)) { Flag ('Системний диск {0}: майже заповнений: вільно {1} ГБ з {2} ГБ. Коли диск, з якого працює Windows, майже повний, вона гальмує й може зависати: їй ніде тримати файл підкачки, тимчасові файли й оновлення. Звільніть місце: «Параметри» → «Система» → «Памʼять».' -f $sysVol.DriveLetter, $sysVol.FreeGB, $sysVol.SizeGB) }
foreach ($v in @($Vols | Where-Object { $_ -ne $sysVol -and "$($_.DriveType)" -eq 'Fixed' -and $_.SizeGB -ge 1 })) {
    if (& $lowSpace $v) { Info ('Диск {0}: майже заповнений: вільно {1} ГБ з {2} ГБ. На швидкість Windows це не впливає, але нові файли туди скоро не влізуть.' -f $v.DriveLetter, $v.FreeGB, $v.SizeGB) }
}
if ($sMem -and $sMem.Min -lt 500) { Flag ('Вільна памʼять падала до {0} МБ.' -f (S $sMem Min)) }
if ($sCommit -and $sCommit.Max -ge 90) { Flag ('Виділена памʼять доходила до {0}% від межі.' -f (S $sCommit Max)) }
if ($sReads -and $sReads.Avg -ge 50) { Flag ('Багато підкачки: у середньому {0} читань сторінок з диска за секунду (максимум {1}): бракує памʼяті.' -f (S $sReads Avg), (S $sReads Max)) }
if ($RamGB -gt 0 -and $RamGB -le 8) { Info ('Лише {0} ГБ памʼяті.' -f $RamGB) }
if ($Stalls.Count) { Flag ('Система зависала (разів: {0}): заміри запізнювались (проміжок понад {1} с, максимум {2} с; див. GapSec у samples.csv).' -f $Stalls.Count, $StallLimit, (S $sGap Max 0)) }
if ($sGpu -and $sGpu.Avg -ge 30) { Info ('Відеоядро зайняте: у середньому {0}%, максимум {1}% (найзавантаженіший блок).' -f (S $sGpu Avg), (S $sGpu Max)) }
if ($sGpuI -and $sGpuI.Avg -ge 30) { Info ('Вбудоване відеоядро зайняте: у середньому {0}%, максимум {1}% (воно ділить із процесором кристал, живлення й тепло).' -f (S $sGpuI Avg), (S $sGpuI Max)) }
if ($sGpuD -and $sGpuD.Avg -ge 10) { Info ('Дискретне відеоядро працювало: у середньому {0}%, максимум {1}%. Воно додає свого тепла й швидше садить батарею.' -f (S $sGpuD Avg), (S $sGpuD Max)) }
if ($sGpuDC -and $sGpuDC.Max -ge 87) { Flag ('Дискретне відеоядро нагрілося до {0} °C.' -f (S $sGpuDC Max)) }
if ($sCpuC -and $sCpuC.Max -ge $Lim.Hot) { Flag ('Температура процесора (датчик) доходила до {0} °C, {2} °C і вище в {1} замірах: процесор на тепловій межі (біля {3} °C він сам скидає частоту).' -f (S $sCpuC Max 1), $nHot95, $Lim.Hot, $Lim.Max) }
if ($nFanStopHot -ge 2) { Flag ('Вентилятор показував 0 об/хв, коли процесор мав 70 °C і більше (замірів: {0}): вентилятор, можливо, не працює або заклинив.' -f $nFanStopHot) }
if ($sDis -and $sDis.Avg -ge 20) { Flag ('Велике споживання від батареї: у середньому {0} Вт.' -f (S $sDis Avg 1)) }

if ($Pw.PROCTHROTTLEMIN -and ($Pw.PROCTHROTTLEMIN.AC -ge 50 -or $Pw.PROCTHROTTLEMIN.DC -ge 50)) { Flag ('Мінімальний стан процесора {0}: процесор ніколи не знижує частоту, звідси постійне зайве тепло. Типове значення 5%.' -f (Format-AcDc $Pw.PROCTHROTTLEMIN $null '%')) }
if ($Pw.PROCTHROTTLEMAX -and $Pw.PROCTHROTTLEMAX.AC -lt 100) {
    if ($IsAmd) { Info ('Максимальний стан процесора від мережі {0}%: на AMD будь-що нижче 100% вимикає турбо, тож процесор не піднімається вище базової частоти.' -f $Pw.PROCTHROTTLEMAX.AC) }
    else { Info ('Максимальний стан процесора від мережі {0}%: на сучасних Intel це лише трохи зрізає найвищу частоту, турбо лишається.' -f $Pw.PROCTHROTTLEMAX.AC) }
}
if ($Pw.PERFBOOSTMODE -and $Pw.PERFBOOSTMODE.AC -in 2, 4, 5, 6 -and -not ($Pw.PROCTHROTTLEMAX -and $Pw.PROCTHROTTLEMAX.AC -lt 100 -and $IsAmd)) {
    if ($IsAmd) { Info ('Режим турбо від мережі: {0}. Максимальний стан процесора 99% вимикає турбо на AMD і зазвичай помітно зменшує нагрів (добрий тест).' -f $BoostNames[$Pw.PERFBOOSTMODE.AC]) }
    else { Info ('Режим турбо від мережі: {0}. Щоб перевірити без турбо, вимкніть «Режим підвищення продуктивності процесора» (Processor performance boost mode); на сучасних Intel максимальний стан 99% турбо не вимикає.' -f $BoostNames[$Pw.PERFBOOSTMODE.AC]) }
}
if ($Pw.SYSCOOLPOL -and $Pw.SYSCOOLPOL.AC -eq 0) { Info 'Політика охолодження від мережі пасивна: процесор гальмується раніше, ніж розкрутиться вентилятор.' }
if ($Overlay -and ([string]$Overlay.ActiveOverlayAcPowerScheme).ToLower() -eq 'ded574b5-45a0-4f42-8737-46345c09c238') { Info 'Режим живлення від мережі «Найкраща продуктивність»: тепла більше, ніж у збалансованому.' }
if ($Uptime -and $Uptime.TotalDays -ge 7) { Info ('Без перезапуску {0}. Коли ввімкнено швидкий запуск, «Завершити роботу» не перезапускає Windows; «Перезавантажити» прибирає витоки памʼяті й завислі драйвери.' -f $UptimeText) }
if ($BattDesign -and $BattFull) {
    $wear = 1 - $BattFull / $BattDesign
    $btxt = 'Батарея тримає {0}% заводської ємності ({1} з {2} мВт·год{3}).' -f [int]((1 - $wear) * 100), $BattFull, $BattDesign, $(if ($BattCycles) { ", циклів $BattCycles" } else { '' })
    if ($wear -ge 0.4) { Flag $btxt } else { Info $btxt }
}
if ($Shutdowns.Count) {
    if ($Shutdowns.Count -gt 1) { Flag ('Аварійних вимкнень за {0} дн.: {1}; останні нижче, усі в розділі журналів подій.' -f $EventDays, $Shutdowns.Count) }
    foreach ($c in @($Shutdowns | Select-Object -Last 3)) { Flag ('Аварійне вимкнення. ' + $c.Text) }
} elseif ($kp41.Count) { Flag ('Аварійні вимкнення (Kernel-Power 41): {0}, востаннє {1}. Сюди потрапляє і вимкнення кнопкою під час зависання, і вимкнення від перегріву.' -f $kp41.Count, (Get-LastTime $kp41)) }
if ($bugchk.Count) { Flag ('Сині екрани (BugCheck): {0}, востаннє {1}.' -f $bugchk.Count, (Get-LastTime $bugchk)) }
if ($SharedOk) {
    foreach ($g in $WheaGroups) {
        $wt = 'Залізо повідомило про збій (WHEA) — ' + (Format-WheaGroup $g) + '. ' + (Get-WheaAdvice $g.Kind $g.Fatal)
        if (Test-WheaSerious $g) { Flag $wt } else { Info $wt }
    }
} elseif ($EvWhea.Count) { Flag ('Апаратні помилки WHEA: {0}, востаннє {1}.' -f $EvWhea.Count, (Get-LastTime $EvWhea)) }
if ($tdr.Count) { Flag ('Перезапуски відеодрайвера (4101): {0}, востаннє {1}.' -f $tdr.Count, (Get-LastTime $tdr)) }
foreach ($g in $GpuErrors) {
    $gt = 'Помилки відеодрайвера ' + (Format-DriverErrors $g $EventDays) + '.'
    if ($g.Count -lt 10) { Info $gt; continue }
    # a miner loads the graphics chip day and night
    $mn = @($EnergyBad | Where-Object { $_.Kind -eq 'miner' -and $_.Last })[0]
    if ($mn -and $g.Last -le $mn.Last.AddHours(1)) { $gt += ' Останні помилки були, поки працював майнер, тож, можливо, їх спричиняв він. Простежте, чи зʼявляться нові.' }
    Flag ($gt + ' Через них екран блимає чи гасне, ігри вилітають, а ноутбук зависає. Встановіть свіжий відеодрайвер начисто (в установнику «чиста установка») і вимкніть розгін відеоядра, якщо він є. Якщо помилки не зникнуть, перевірте саму відеокарту: так буває від перегріву чи несправності.')
}
foreach ($c in @($CrashLoops | Select-Object -First 3)) {
    $ct = 'Програма {0}{1} аварійно завершилась {2} разів за {3} дн. (за один день до {4}), востаннє {5}.' -f $c.Name, $(if ($c.Service) { ' (служба «{0}»)' -f $c.Service } else { '' }), $c.Count, $EventDays, $c.DayMax, (Format-When $c.Last)
    if ($c.Path -match '^[A-Z]:\\' -and -not (Test-Path -LiteralPath $c.Path -ErrorAction SilentlyContinue)) { Info ($ct + ' Цієї програми вже немає.') }
    elseif ($c.Count -ge 50 -or $c.DayMax -ge 20) { Flag ($ct + ' Вона раз у раз падає й запускається знову, а це зайве навантаження. Оновіть її або видаліть, якщо вона вам не потрібна.') }
    else { Info ($ct + ' Оновіть або перевстановіть її, якщо це заважає.') }
}
if ($liveKe.Count) {
    $lkVideo = @($liveKe | Where-Object { $_.Code -in '117', '141' }).Count
    $lkText = 'Звіти про зависання драйверів (LiveKernelEvent: драйвер перестав відповідати, і Windows його перезапустила): {0} за {1} дн., востаннє {2}: {3}.' -f $liveKe.Count, $EventDays, (($liveKe | Sort-Object When | Select-Object -Last 1).When).ToString('yyyy-MM-dd HH:mm'), (Get-LkeText $liveKe)
    if ($lkVideo -ge 3) { Flag ($lkText + ' Відеоядро не відповідало кілька разів: оновіть відеодрайвер; так буває і від перегріву відеоядра.') } else { Info $lkText }
}
if ($liveKeOld.Count -and $liveKeSent -ge 20) { Info ('Windows раз у раз повторно надсилає старі звіти про зависання драйверів, давніші за цей період (звітів: {0}, спроб у журналі: {1}): це не нові проблеми. Очищення диска («Очистити системні файли») прибирає цю чергу.' -f $liveKeOld.Count, $liveKeSent) }
if ($DiskGroups.Count) {
    foreach ($g in $DiskGroups) {
        if ($g.Removable) { Info ('Збої знімного накопичувача: {0}. Це не внутрішній диск ноутбука: ноутбуку такі збої не шкодять, але програма, запущена з нього, може зависнути.' -f (Format-DiskErrorGroup $g)) }
        else { Flag ('Збої диска: {0}.' -f (Format-DiskErrorGroup $g)) }
    }
} elseif ($stor.Count) { Flag ('Збої дисків (тайм-аути, перезапуски, погані блоки): {0}, востаннє {1}.' -f $stor.Count, (Get-LastTime $stor)) }
if ($lowmem.Count) { Flag ('Попередження про брак памʼяті (Resource-Exhaustion 2004): {0}.' -f $lowmem.Count) }
if ($hangs.Count) { Info ('Зависання програм: {0} ({1}).' -f $hangs.Count, $hangTop) }
$DevProblems = if ($SharedOk) { Get-DeviceProblems } else { $null }
if ($null -ne $DevProblems) { foreach ($d in $DevProblems) { Flag ('Пристрій «{0}»: {1} (код {2} у диспетчері пристроїв). {3}' -f $d.Name, $d.Problem, $d.Code, (Get-DeviceAdvice $d.Code)) } }
elseif ($BadDevices.Count) { Flag ('Пристрої з проблемою драйвера: {0} (коди в problem_devices.txt).' -f (($BadDevices | ForEach-Object { $_.Name }) -join '; ')) }
if ($Av.Count -ge 2) { Info ('Зареєстровано кілька антивірусів: {0}.' -f (($Av | ForEach-Object { $_.displayName }) -join ', ')) }
$ext = @($Displays | Where-Object { $_.Connection -notmatch '^вбудований' })
if ($ext.Count) { Info ('Зовнішні монітори: {0}.' -f (($ext | ForEach-Object { '{0} через {1}' -f $_.Monitor, $_.Connection }) -join ', ')) }
if ($IsIntel -and -not @($ThermalDrivers | Where-Object { $_.DeviceName -match 'Dynamic Tuning|DPTF|Innovation Platform' }).Count) { Info 'Драйвера Intel Dynamic Tuning (DPTF/IPF) не знайдено. На багатьох ноутбуках з Intel він керує нагрівом і тротлінгом; його дає виробник ноутбука.' }
if ($IsAmd -and -not @($Drivers | Where-Object { $_.DeviceName -match 'PPM Provisioning' }).Count) { Info 'Немає драйвера «AMD PPM Provisioning File»: найімовірніше, не встановлено драйвери чипсета й живлення AMD від виробника ноутбука, і керування живленням Ryzen працює із загальними налаштуваннями.' }
if ($IdleRows.Count -ge 3 -and $ActiveRows.Count -ge 3 -and $sCpuIdle.Avg -ge 15 -and $sCpuIdle.Avg -ge $sCpuActive.Avg + 10) {
    Flag ('Навантаження процесора зростає, коли ноутбук ніхто не чіпає: у простої в середньому {0}%, під час роботи {1}%. Так поводяться приховані майнери, але й обслуговування Windows (перевірка Defender, індексування, оновлення). Найбільше в простої: {2}' -f (S $sCpuIdle Avg), (S $sCpuActive Avg), $IdleTopText)
}
if ($IdleRows.Count -lt 3) { Info ('Ноутбук лишався без дій (від {0} с без миші й клавіатури) лише в {1} замірах: щоб порівняти простій і роботу, його треба довше не чіпати.' -f $IdleThreshold, $IdleRows.Count) }
# --- security: what to look at besides the threats (the window shows those by themselves), the comparison with the
# earlier checks of this laptop, and what to do next
$RemoteItem = 'Програма віддаленого керування '
foreach ($g in @($Sec | Where-Object { $_.Severity -eq 'review' -and $_.Category -in 'Заборона запуску', 'Закрита папка', 'Обмеження Windows', 'Чужий доступ' -and -not $_.Item.StartsWith($RemoteItem) } | Group-Object Category)) {
    $items = Short ((@($g.Group | ForEach-Object { $_.Item })) -join '; ') 400
    if ($g.Name -eq 'Чужий доступ') { Flag ('Перевірте, чи це ваше: {0}. Якщо це зробили не ви й не людина, якій ви довіряєте, приберіть.' -f $items) }
    else { Flag ('{0}: {1}. Якщо це не налаштування роботи чи школи, хтось зробив так навмисно.' -f $g.Name, $items) }
}
$remote = @($Sec | Where-Object { $_.Severity -eq 'review' -and $_.Item.StartsWith($RemoteItem) } | ForEach-Object { $_.Item.Substring($RemoteItem.Length) })
if ($remote.Count) { Info ('Ноутбуком можна керувати здалеку через: {0}. Якщо це ставили не ви й не людина, якій ви довіряєте, видаліть.' -f ($remote -join ', ')) }
$cured = @($Sec | Where-Object { Test-Cured $_ })
if ($cured.Count) { Info ('Defender уже знешкодив загроз: {0} ({1}). Якщо якусь із цих програм ви встигли запустити, змініть паролі з іншого пристрою.' -f $cured.Count, (Short ((@($cured | ForEach-Object { ($_.Item -split ', ')[0] } | Select-Object -Unique)) -join '; ') 200)) }
# The same finding in two runs: without the process number and the random tail of a per-user service.
function Get-SecKey($F) { (('{0}|{1}' -f $F.Category, $F.Item) -replace '\s*\(pid \d+\)', '') -replace '_[0-9a-f]{5,8}$', '' }
function Get-SecIndex($Rows) {
    $h = @{}
    foreach ($x in @($Rows)) { if ($x -and $x.Severity -in 'high', 'activator', 'review') { $k = Get-SecKey $x; if (-not $h.ContainsKey($k)) { $h[$k] = $x } } }
    $h
}
# Finished earlier runs on this laptop, newest first. A new version is often unpacked next to the old one: $Dirs has
# the reports folders of both.
function Get-SecHistory([string[]]$Dirs, [string]$Pc, [string]$Skip, [int]$Max = 10) {
    $rx = '^' + [regex]::Escape($Pc) + '_(\d{8}-\d{6})$'
    $runs = @(foreach ($d in @($Dirs | Where-Object { $_ } | Select-Object -Unique)) {
            foreach ($r in @(Get-ChildItem -LiteralPath $d -Directory -ErrorAction SilentlyContinue)) { if ($r.FullName -ne $Skip -and $r.Name -match $rx) { [pscustomobject]@{ Path = $r.FullName; Stamp = $Matches[1] } } }
        })
    foreach ($r in @($runs | Sort-Object Stamp -Descending | Select-Object -First $Max)) {
        try {
            $t = [IO.File]::ReadAllText((Join-Path $r.Path 'summary.txt'))
            if ($t -notmatch 'Права адміністратора\s*:\s*(так|ні)') { continue }
            $adm = $Matches[1] -eq 'так'
            $rev = if ($t -match 'Перелік перевірок безпеки: (\d+)') { [int]$Matches[1] } else { 1 }
            $csv = Join-Path $r.Path 'security_findings.csv'
            [pscustomobject]@{ Time = [datetime]::ParseExact($r.Stamp, 'yyyyMMdd-HHmmss', [Globalization.CultureInfo]::InvariantCulture); Admin = $adm; Rev = $rev; Rows = $(if (Test-Path -LiteralPath $csv) { @(Import-Csv -LiteralPath $csv) } else { @() }) }
        } catch { }
    }
}
# $History: Get-SecHistory of the runs with the same rights. Gone and Same leave out old traces (Defender's history, DNS
# cache, Prefetch, typed commands): they go away with time, not because somebody cleaned the laptop.
function Compare-SecRuns($Now, $History) {
    $hist = @($History | Where-Object { $_ })
    if (-not $hist.Count) { return $null }
    $traces = 'Знахідка Defender', 'Енергія програм', 'Кеш DNS', 'Запускався раніше (Prefetch)', 'Історія PowerShell', 'Історія Win+R'
    $cur = Get-SecIndex $Now; $prev = Get-SecIndex $hist[0].Rows
    $older = @{}
    foreach ($h in @($hist | Select-Object -Skip 1)) { foreach ($k in (Get-SecIndex $h.Rows).Keys) { $older[$k] = 1 } }
    $fresh = @(foreach ($k in $SecNewIn.Keys) { if ($k -gt $hist[0].Rev) { $SecNewIn[$k] } })
    $res = [pscustomobject]@{ Time = $hist[0].Time; Gone = @(); Back = @(); New = @(); Unchecked = @(); Same = @() }
    # Before list 3 an entry without its file was called "unsigned" and every file of a hidden old profile had its own
    # row: those rows did not go anywhere, they are only told in another way now.
    $retold = { param($r) $hist[0].Rev -lt 3 -and ([string]$r.Detail -match '\(Missing\)' -or ($r.Category -eq 'Прихована програма' -and @($cur.Values | Where-Object { $_.Item -like '*(кілька файлів)' -and ([string]$r.Item).StartsWith(([string]$_.Item -replace ' \(кілька файлів\)$', '\'), [StringComparison]::OrdinalIgnoreCase) }).Count)) }
    foreach ($k in $prev.Keys) { if (-not $cur.ContainsKey($k) -and $prev[$k].Category -notin $traces -and -not (& $retold $prev[$k])) { $res.Gone += $prev[$k] } }
    foreach ($k in $cur.Keys) {
        $x = $cur[$k]
        if ($prev.ContainsKey($k)) { if ($x.Category -notin $traces) { $res.Same += $x } }
        elseif ($older.ContainsKey($k) -and $x.Category -notin $traces) { $res.Back += $x }
        elseif ($x.Category -in $fresh) { $res.Unchecked += $x }
        elseif ($hist[0].Rev -lt 3 -and $x.Item -like '*(кілька файлів)') { $res.Same += $x }
        else { $res.New += $x }
    }
    $res
}
# What to do when signs of malware were found. $Findings: the high ones. This program itself removes nothing.
function Get-CleanSteps($Findings) {
    $bad = @($Findings | Where-Object { $_ -and $_.Severity -eq 'high' -and $_.Category -ne 'Продаж інтернет-каналу' -and -not (Test-Cured $_) })
    if (-not $bad.Count) { return }
    $cats = @($bad | ForEach-Object { $_.Category })
    'Поки ноутбук не вичищено, не вводьте на ньому паролів і даних карток.'
    'Збережіть роботу й запустіть автономну перевірку Defender: Безпека Windows → Захист від вірусів і загроз → Параметри сканування → «Перевірка Microsoft Defender в автономному режимі». Ноутбук перезапуститься й перевірить диск ще до запуску Windows, приблизно 15 хвилин. Якщо такого пункту немає, бо стоїть інший антивірус, запустіть повну перевірку ним.'
    if (@($cats | Where-Object { $_ -in 'Заборона запуску', 'Закрита папка', 'Блокування антивіруса', 'Політика', 'Підміна запуску (IFEO)' }).Count) { 'Антивірус може не встановлюватися чи одразу закриватися: його блокують (див. знахідки). Автономна перевірка працює, коли троян ще не запущено, тому починайте з неї.' }
    if (@($cats | Where-Object { $_ -eq 'Розширення браузера' }).Count) { 'Видаліть підозрілі розширення: у браузері відкрийте chrome://extensions (в Edge — edge://extensions). Поки цього не зроблено, не вводьте паролів у цьому браузері.' }
    if (@($cats | Where-Object { $_ -eq 'Чужий доступ' }).Count) { 'Є ознаки, що на ноутбук може заходити хтось інший. Відключіть його від інтернету, доки не приберете чужих користувачів і програми віддаленого керування.' }
    'З іншого пристрою, наприклад телефона, змініть паролі: спершу пошту, потім банк, соцмережі та ігри. Вийдіть у них з усіх сеансів і ввімкніть двоетапний вхід: троян міг забрати паролі, збережені в браузері.'
    'Після чищення запустіть цю перевірку ще раз. Розділ «Порівняння з попередньою перевіркою» покаже, що зникло, а що повернулося.'
    'Якщо щось повернулося, надійніше зберегти свої файли й перевстановити Windows з нуля.'
    'Якщо чистите з майстром або ШІ, дайте архів звіту. Нехай спершу покаже, що саме хоче видалити, і створить точку відновлення. Ця програма сама нічого не видаляє.'
}
function Format-SecItems($Items, [int]$Max = 5) {
    $a = @($Items | Sort-Object { @{ high = 0; activator = 1; review = 2; info = 3 }[[string]$_.Severity] }, Category, Item)
    ((@($a | Select-Object -First $Max | ForEach-Object { '{0}: {1}' -f $_.Category, $_.Item })) -join '; ') + $(if ($a.Count -gt $Max) { ' та ще {0}' -f ($a.Count - $Max) } else { '' })
}
$SecHistDirs = @($OutDir)
if ((Split-Path $OutDir -Leaf) -eq 'reports') {
    $up = Split-Path (Split-Path $OutDir -Parent) -Parent
    if ($up) { $SecHistDirs += @(Get-ChildItem -LiteralPath $up -Directory -Filter '*heat-diag*' -ErrorAction SilentlyContinue | ForEach-Object { Join-Path $_.FullName 'reports' }) }
}
$SecDiff = Compare-SecRuns $Sec @(Get-SecHistory $SecHistDirs $env:COMPUTERNAME $Run | Where-Object { $_.Admin -eq [bool]$IsAdmin })
$CleanSteps = @(Get-CleanSteps $Sec)
if ($SecDiff) {
    $dt = Format-When $SecDiff.Time
    $bad = { param($Items) @($Items | Where-Object { $_.Severity -in 'high', 'activator' }) }
    $dGone = @(& $bad $SecDiff.Gone); $dBack = @(& $bad $SecDiff.Back); $dNew = @(& $bad $SecDiff.New)
    if ($dBack.Count) { Flag ('Повернулося після чищення: {0}. У минулій перевірці ({1}) цього вже не було: щось відновлює його само.' -f (Format-SecItems $dBack), $dt) }
    if ($dNew.Count) { Flag ('Нове від минулої перевірки ({0}): {1}.' -f $dt, (Format-SecItems $dNew)) }
    if ($dGone.Count) { Info ('Зникло від минулої перевірки ({0}): {1}.' -f $dt, (Format-SecItems $dGone)) }
}
if (-not $Flags.Count) { Info 'За цю перевірку нічого помітного. Повторіть її, коли ноутбук гарячий, або запустіть з -Minutes 240, щоб упіймати зависання.' }

$L = New-Object System.Collections.Generic.List[string]
$L.Add('ДІАГНОСТИКА НАГРІВУ Й ЗАВИСАНЬ - ' + $env:COMPUTERNAME + ' - ' + (Get-Date -Format 'yyyy-MM-dd HH:mm'))
$L.Add('')
foreach ($x in $SysLines) { $L.Add($x) }
$L.Add('')
$L.Add('=== Налаштування живлення ===')
foreach ($x in $PowerLines) { $L.Add($x) }
$L.Add('')
$L.Add('=== Активація ===')
foreach ($x in $ActLines) { $L.Add($x) }
$L.Add('')
$SevOrder = @{ 'high' = 0; 'activator' = 1; 'review' = 2; 'info' = 3 }
$SecSorted = @($Sec | Sort-Object { $SevOrder[$_.Severity] }, Category, Item)
Save-Csv $SecSorted 'security_findings.csv'
$nHigh = @($Sec | Where-Object { $_.Severity -eq 'high' }).Count
$nAct = @($Sec | Where-Object { $_.Severity -eq 'activator' }).Count
$L.Add('=== Активатори, шкідливе ПЗ, майнери (HIGH = схоже на шкідливе, ACTIVATOR = сліди активатора, REVIEW = незвичне, перевірте вручну, INFO = довідка) ===')
$L.Add(('Перевірка Defender: {0}; знахідок в історії Defender: {1}' -f $ScanInfo, $Detections.Count))
if (-not $nHigh -and -not $nAct) { $L.Add('Ці перевірки не знайшли слідів активаторів, шкідливого ПЗ чи майнерів (вони не замінюють повної антивірусної перевірки).') }
foreach ($x in $SecSorted) { $L.Add(('[{0}] {1} | {2} | {3}' -f $x.Severity.ToUpper(), $x.Category, $x.Item, $x.Detail)) }
$L.Add(('Перелік перевірок безпеки: {0}' -f $SecRev))   # read back by Get-SecHistory
$L.Add('')
if ($CleanSteps.Count) {
    $L.Add('=== Що робити далі: є ознаки шкідливого ПЗ ===')
    for ($i = 0; $i -lt $CleanSteps.Count; $i++) { $L.Add(('{0}. {1}' -f ($i + 1), $CleanSteps[$i])) }
    $L.Add('')
}
if ($SecDiff) {
    $L.Add(('=== Порівняння з попередньою перевіркою ({0}) ===' -f (Format-When $SecDiff.Time)))
    foreach ($p in @('Зникло', $SecDiff.Gone), @('Повернулося (раніше було, минулого разу ні)', $SecDiff.Back), @('Нове', $SecDiff.New), @('Минула версія програми цього не перевіряла', $SecDiff.Unchecked)) {
        $L.Add(('{0}: {1}{2}' -f $p[0], @($p[1]).Count, $(if (@($p[1]).Count) { ' - ' + (Format-SecItems $p[1] 15) } else { '' })))
    }
    $L.Add(('Без змін: {0}' -f @($SecDiff.Same).Count))
    $L.Add('')
}
$lnvBios = @($LenovoBios | Where-Object { $_ -match 'Thermal|Power|Perform|Fan|Cool|Speed|Turbo|Boost' })
if ($lnvBios.Count) {
    $L.Add('=== Налаштування BIOS Lenovo щодо живлення й охолодження ===')
    foreach ($x in $lnvBios) { $L.Add($x) }
    $L.Add('')
}
if ($HpBios.Count) {
    $L.Add('=== Налаштування BIOS HP щодо живлення й охолодження ===')
    foreach ($x in $HpBios) { $L.Add($x) }
    $L.Add('')
}
$L.Add('=== Висновки (евристика; [!] = варто уваги, [i] = довідка) ===')
foreach ($x in $Flags) { $L.Add($x) }
$L.Add('')
if ($StressLines.Count) {
    $L.Add('=== Стрес-тест: усі потоки процесора на повну + перевірка памʼяті ===')
    foreach ($x in $StressLines) { $L.Add($x) }
    $L.Add('')
}
if ($MaintLines.Count) {
    $L.Add('=== Обслуговування: пил, термопаста, вентилятор (за стрес-тестом) ===')
    foreach ($x in $MaintLines) { $L.Add($x) }
    $L.Add('')
}
if ($SharedOk) {
    $lap = Get-LaptopLines (Get-LaptopId) $CpuText (Get-WindowsKind) -CoolingOk:$CoolingOk
    if (@($lap).Count) {
        $L.Add('=== Корисне для цього ноутбука ===')
        foreach ($x in $lap) { $L.Add($x) }
        $L.Add('')
    }
}
$L.Add(('=== Спостереження (звичайна робота, потім простій): замірів: {0}, {1} - {2}, кожні {3} с, режим {4}, живлення: {5} ===' -f $N, (Format-When $SampleStart 'HH:mm:ss'), (Format-When $SampleEnd 'HH:mm:ss'), $Effective, $Mode, $PowerStates))
$L.Add(('Навантаження     : у середньому {0}%  максимум {1}%  (80%+ у {2} замірах); найзавантаженіше ядро до {3}%; черга в середньому {4}' -f (S $sCpu Avg), (S $sCpu Max), $nBusy, (S $sCore Max), (S $sRq Avg 1)))
$L.Add(('Частота          : у середньому {0} МГц  мінімум {1}  максимум {2}; від базової в середньому {3}%  мінімум {4}%' -f (S $sFreq Avg), (S $sFreq Min), (S $sFreq Max), (S $sPerf Avg), (S $sPerf Min)))
$L.Add(('Обмеження        : мінімум {0}% (100 = без обмежень); обмежено в {1} замірах' -f (S $sLim Min), $nLimited))
$L.Add(('Потужність RAPL  : процесор у середньому {0} Вт  максимум {1} Вт; ядра в середньому {2} Вт; вбудоване відео {3} Вт' -f (S $sPkg Avg 1), (S $sPkg Max 1), (S $sCores Avg 1), (S $sGfx Avg 1)))
$L.Add(('Темп. зони ACPI  : максимум {0} °C  мінімум {1} °C; пасивне обмеження мінімум {2}% (замірів <100%: {3})' -f (S $sTz Max 1), (S $sTz Min 1), (S $sPas Min), $nPassive))
if ($sCpuC) { $L.Add(('Датчик процесора : максимум {0} °C  у середньому {1} °C; {3} °C і вище в {2} замірах ({4})' -f (S $sCpuC Max 1), (S $sCpuC Avg 1), $nHot95, $Lim.Hot, $(if ($LhmFull) { 'LibreHardwareMonitor' } else { 'за даними прошивки ноутбука' }))) }
elseif ($LhmFull) { $L.Add($(if ($IsAdmin) { 'Датчик процесора : температура не читається (драйвер PawnIO не відповідає?)' } else { 'Датчик процесора : температура не читається: без прав адміністратора драйвер PawnIO недоступний' })) }
else { $L.Add('Датчик процесора : не використано (драйвер PawnIO не встановлено; його ставить вкладка «Фоновий моніторинг»)') }
if ($sFan) { $L.Add(('Вентилятор       : мінімум {0} об/хв  у середньому {1}  максимум {2}; стояв при 70+ °C у {3} замірах{4}' -f (S $sFan Min), (S $sFan Avg), (S $sFan Max), $nFanStopHot, $(if ($sFan2 -and $sFan2.Max -gt 0) { '; другий вентилятор {0}–{1} об/хв' -f (S $sFan2 Min), (S $sFan2 Max) } elseif ($sFan2) { '; лічильник другого весь час 0: його немає або він не крутиться' } else { '' }))) }
elseif ($Lhm -and $Lhm.Maker -and $Lhm.Maker.Silent) { $L.Add('Вентилятор       : лічильник обертів є, але весь час показує 0: або модель їх не повідомляє, або вентилятор справді не крутиться (перевірте на слух)') }
elseif ($Maker -and $Maker.Key) { $L.Add('Вентилятор       : обертів не видно: ' + $(if ($IsAdmin) { 'ця модель їх не віддає (що вона відповіла, записано в laptop_sensors.txt)' } else { 'без прав адміністратора ноутбук їх не показує' })) }
if ($Maker -and $null -ne $Maker.Mode) { $L.Add(('Режим (Fn+Q)     : {0}' -f $(switch ($Maker.Mode) { 1 { 'тихий: процесор навмисно сповільнений, вентилятор тихіший' } 2 { 'збалансований' } 3 { 'продуктивність' } 224 { 'екстремальний' } 255 { 'власний' } default { 'невідомий, код ' + $_ } }))) }
$L.Add(('DPC/переривання  : у середньому {0}% / {1}%   максимум {2}% / {3}%' -f (S $sDpc Avg 1), (S $sInt Avg 1), (S $sDpc Max 1), (S $sInt Max 1)))
$L.Add(('Памʼять          : вільно мінімум {0} МБ  у середньому {1} МБ; виділено до {2}%; читань підкачки в середньому {3}/с  максимум {4}/с' -f (S $sMem Min), (S $sMem Avg), (S $sCommit Max), (S $sReads Avg), (S $sReads Max)))
$L.Add(('Диск             : зайнятий у середньому {0}% (90%+ у {1} замірах); затримка в середньому {2} мс  максимум {3} мс' -f (S $sDisk Avg), $nDiskSat, (S $sLat Avg 1), (S $sLat Max 1)))
$L.Add(('Відеоядро        : найзавантаженіший блок у середньому {0}%  максимум {1}%' -f (S $sGpu Avg), (S $sGpu Max)))
$L.Add(('Відеоадаптери    : {0}' -f $(if ($GpuList.Count) { ($GpuList -replace '^integrated:', 'вбудоване:' -replace '^discrete:', 'дискретне:') -join '; ' } else { 'н/д' })))
$L.Add(('Вбудоване відео  : у середньому {0}%  максимум {1}%' -f (S $sGpuI Avg), (S $sGpuI Max)))
if ($GpuKinds.discrete) { $L.Add(('Дискретне відео  : у середньому {0}%  максимум {1}%; температура до {2} °C (видно лише, коли воно працює)' -f (S $sGpuD Avg), (S $sGpuD Max), (S $sGpuDC Max))) }
if ($sDis) { $L.Add(('Розряд батареї   : у середньому {0} Вт  максимум {1} Вт (лише під час роботи від батареї)' -f (S $sDis Avg 1), (S $sDis Max 1))) }
$L.Add(('Зависання        : проміжків > {1} с: {0} (найдовший {2} с); замір триває в середньому {3} мс, довших за 2 с: {4}' -f $Stalls.Count, $StallLimit, (S $sGap Max 1), (S $sColl Avg), $SlowColl.Count))
$L.Add(('Активність       : робота (бездіяльність <60 с): замірів {0}, процесор у середньому {1}%, {2} Вт | простій (від {3} с): замірів {4}, процесор у середньому {5}%, {6} Вт' -f $ActiveRows.Count, (S $sCpuActive Avg), (S $sPkgActive Avg 1), $IdleThreshold, $IdleRows.Count, (S $sCpuIdle Avg), (S $sPkgIdle Avg 1)))
if ($IdleTopText) { $L.Add(('Найбільше в простої: {0}' -f $IdleTopText)) }
$L.Add('')
$L.Add('Частота й потужність за навантаженням (тротлінг видно як низьку частоту при високому навантаженні):')
foreach ($bk in @(0, 25), @(25, 50), @(50, 75), @(75, 101)) {
    $rs = @($Rows | Where-Object { $_.CpuPct -ne '' -and [double]$_.CpuPct -ge $bk[0] -and [double]$_.CpuPct -lt $bk[1] })
    if (-not $rs.Count) { continue }
    $f = Get-Stat ($rs | ForEach-Object { $_.FreqMHz }); $pk = Get-Stat ($rs | ForEach-Object { $_.PkgW }); $tz = Get-Stat ($rs | ForEach-Object { $_.TzMaxC })
    $L.Add(('  навантаження {0,3}-{1,3}%: замірів {2,4} | частота в середньому {3,5} МГц  мінімум {4,5} | потужність {5,5} Вт | зона до {6,5} °C' -f $bk[0], [math]::Min(100, $bk[1]), $rs.Count, (S $f Avg), (S $f Min), (S $pk Avg 1), (S $tz Max 1)))
}
$L.Add('')
$L.Add('=== Процеси за середнім навантаженням процесора (% усього процесора, усі копії разом) ===')
foreach ($p in ($TopAgg | Select-Object -First 15)) {
    $snapPath = ($ProcSnap | Where-Object { ([string]$_.Name -replace '\.exe$', '') -ieq $p.Name -and $_.Path } | Select-Object -First 1).Path
    $sigMark = ''
    if ($snapPath) { $sg = Get-Sig $snapPath; if ($sg.Status -notin 'Valid', 'Missing') { $sigMark = ' [' + (Get-SigText $sg.Status) + ']' } }
    $L.Add(('{0,7}%  макс {1,6}%  диск/мережа {2,6} МБ/с  x{3,-3} {4,-28} {5}{6}' -f (Num $p.AvgCpu 2), (Num $p.MaxCpu 1), (Num $p.AvgIoMBs 2), $p.Instances, $p.Name, $p.Info, $sigMark))
}
$L.Add('')
if ($Srum) {
    $L.Add(('=== Енергія програм за {0} дн. (історія Windows, {1} - {2}): також ті, що зараз не працюють ===' -f $SrumDays, (Format-When $Srum.From), (Format-When $Srum.To)))
    if ($null -ne $Srum.PkgW) { $L.Add(('Процесор у середньому споживав {0} Вт за {1} год роботи.' -f (Num $Srum.PkgW 1), (Num $Srum.PkgHours 0))) }
    foreach ($a in @($Srum.Apps | Select-Object -First 12)) {
        $L.Add(('{0,6}%  {1,6} год  {2,6} Вт  востаннє {3}  {4,-28} {5}' -f (Num $a.SharePct 1), (Num $a.Hours 1), (Num $a.AvgW 2), $(if ($a.Last) { Format-When $a.Last } else { 'н/д             ' }), $a.Name, $(if ($a.Id -ne $a.Name) { $a.Id -replace '^\\Device\\HarddiskVolume\d+', '' } else { '' })))
    }
    $L.Add('')
}
$L.Add('=== Хто писав на диск під час спостереження (лічильники Windows: разом із pipes і частиною мережі, тож це оцінка) ===')
$wrTop = @($TopAgg | Where-Object { $_.WrMB -ge 1 } | Sort-Object WrMB -Descending | Select-Object -First 8)
foreach ($p in $wrTop) {
    $wb = $p.WrMB * 1MB
    $L.Add(('{0,9}  у середньому {1,6} МБ/с запису, {2,6} МБ/с читання й запису разом  {3,-28} {4}' -f $(if ($wb -ge 1e9) { '{0} ГБ' -f (Num ($wb / 1e9) 1) } else { '{0} МБ' -f (Num ($wb / 1e6) 0) }), (Num $p.AvgWrMBs 2), (Num $p.AvgIoMBs 2), $p.Name, $p.Info))
}
if (-not $wrTop.Count) { $L.Add('  Жодна програма не записала й 1 МБ.') }
$L.Add('')
$L.Add('=== Процеси за обміном з диском і мережею (читання й запис разом) ===')
foreach ($p in ($TopAgg | Sort-Object AvgIoMBs -Descending | Select-Object -First 5)) {
    $L.Add(('{0,7} МБ/с  процесор {1,6}%  {2,-28} {3}' -f (Num $p.AvgIoMBs 2), (Num $p.AvgCpu 2), $p.Name, $p.Info))
}
$L.Add('')
$L.Add('=== Найважчі окремі процеси (служби всередині svchost) ===')
foreach ($p in $TopPid) {
    $svc = if ($SvcByPid.ContainsKey([int]$p.Pid)) { $SvcByPid[[int]$p.Pid] -join ',' } else { '' }
    $L.Add(('{0,7}%  {1,-24} pid {2,-6} {3}' -f (Num $p.AvgCpu 2), $p.Name, $p.Pid, $svc))
}
$L.Add('')
$L.Add("=== Журнали подій за останні $EventDays дн. ===")
$L.Add(('Обмеження частоти прошивкою (Kernel-Processor-Power 37): {0}  востаннє {1}' -f $kpp37.Count, (Get-LastTime $kpp37)))
$L.Add(('Тепловий журнал (Kernel-Power/Thermal-Operational)     : {0}  {1}' -f $EvThermal.Count, $thermTop))
$L.Add(('Аварійні вимкнення (Kernel-Power 41) / 6008            : {0} / {1}  востаннє {2}' -f $kp41.Count, $ev6008.Count, (Get-LastTime $kp41)))
foreach ($c in $Shutdowns) { $L.Add(('  {0}  {1}' -f (Format-When $c.Boot), $c.Text)) }
$L.Add(('Сині екрани (BugCheck)                                 : {0}' -f $bugchk.Count))
$L.Add(('Апаратні помилки WHEA                                  : {0}' -f $WheaCount))
foreach ($g in $WheaGroups) { $L.Add('  ' + (Format-WheaGroup $g)) }
$L.Add(('Перезапуски відеодрайвера 4101 / LiveKernelEvent       : {0} / {1} нових{2}' -f $tdr.Count, $liveKe.Count, $(if ($liveKe.Count) { ' (' + (Get-LkeText $liveKe) + ')' } else { '' })))
$L.Add(('Помилки відеодрайвера                                  : {0}' -f $(if ($GpuErrors.Count) { ($GpuErrors | Measure-Object Count -Sum).Sum } else { 0 })))
foreach ($g in $GpuErrors) { $L.Add('  ' + (Format-DriverErrors $g $EventDays)) }
if ($liveKeOld.Count) { $L.Add(('  старі звіти, які Windows надсилає повторно           : звітів {0}, спроб {1}' -f $liveKeOld.Count, $liveKeSent)) }
$L.Add(('Збої дисків (тайм-аути, перезапуски, погані блоки)     : {0}' -f $stor.Count))
foreach ($g in $DiskGroups) { $L.Add('  ' + (Format-DiskErrorGroup $g)) }
$L.Add(('Попередження про брак памʼяті                          : {0}' -f $lowmem.Count))
$L.Add(('Зависання програм (1002)                               : {0}  {1}' -f $hangs.Count, $hangTop))
$L.Add(('Аварійні завершення програм (1000)                     : {0}  {1}' -f $crashes.Count, $crashTop))
$L.Add(('Запусків Windows за період                             : {0}' -f $boots.Count))
$L.Add(('Перевірка памʼяті Windows, останній результат          : {0}' -f $(if ($EvMemDiag.Count) { '{0} id {1} {2}' -f (Format-When $EvMemDiag[0].TimeCreated), $EvMemDiag[0].Id, (Short $EvMemDiag[0].Message 150) } else { 'не запускалась' })))
$L.Add('')
$L.Add('=== Диски ===')
foreach ($d in $Disks) {
    $r = $DiskRel | Where-Object { "$($_.DeviceId)" -eq "$($d.DeviceId)" } | Select-Object -First 1
    $rel = ''
    if ($r) {
        if ($r.Temperature) { $rel += ' | температура {0} °C' -f $r.Temperature; if ($r.TemperatureMax -gt 0 -and $r.TemperatureMax -lt 150) { $rel += ' (максимум {0})' -f $r.TemperatureMax } }
        if ($null -ne $r.Wear -and "$($r.Wear)" -ne '') { $rel += ' | знос {0}%' -f $r.Wear }
        if ($r.PowerOnHours) { $rel += ' | працював {0} год' -f $r.PowerOnHours }
    }
    $L.Add(('{0} | {1} {2} {3} ГБ | {4}{5}' -f $d.FriendlyName, $d.MediaType, $d.BusType, $d.SizeGB, $d.HealthStatus, $rel))
}
# One line of the summary: only what the drive has really said.
function Get-SmartLine($D) {
    $has = { param($v) $null -ne $v -and "$v" -ne '' }
    $o = @(
        if (& $has $D.Model) { '{0}{1}' -f $D.Model, $(if ($D.Media) { ' (' + $D.Media + ')' } else { '' }) }
        if (& $has $D.Passed) { 'перевірку SMART пройдено: {0}' -f $(if ($D.Passed -eq $true) { 'так' } else { 'НІ' }) }
        if (& $has $D.TempC) { 'температура {0} °C{1}' -f $D.TempC, $(if (& $has $D.TempWarnC) { " (межа $($D.TempWarnC))" } else { '' }) }
        if (& $has $D.UsedPct) { 'ресурс використано {0}%' -f $D.UsedPct }
        if (& $has $D.SparePct) { 'резерв {0}%' -f $D.SparePct }
        $w = @(foreach ($x in @('працював {0} год', $D.PowerOnHours), @('увімкнень {0}', $D.PowerCycles), @('аварійних вимкнень {0}', $D.UnsafeShutdowns)) { if (& $has $x[1]) { $x[0] -f $x[1] } })
        if ($w.Count) { $w -join ', ' }
        $w = @(foreach ($x in @('помилок носія {0}', $D.MediaErrors), @('записів у журналі помилок {0}', $D.ErrLogEntries)) { if (& $has $x[1]) { $x[0] -f $x[1] } })
        if ($w.Count) { $w -join ', ' }
        $w = @(foreach ($x in @('понад робочу межу температури {0} хв', $D.WarnTempMin), @('понад критичну {0} хв', $D.CritTempMin)) { if (& $has $x[1]) { $x[0] -f $x[1] } })
        if ($w.Count) { $w -join ', ' }
        if (& $has $D.WrittenTB) { 'записано {0} ТБ' -f $D.WrittenTB }
        if (& $has $D.Reallocated) { 'перепризначених {0}, нестабільних {1}, невиправних {2}, CRC {3}' -f $D.Reallocated, $D.Pending, $D.Uncorrectable, $D.CrcErrors }
    )
    if (-not $o.Count) { return 'SMART {0} | диск не віддав своїх даних{1}' -f $D.Device, $(if ($D.Messages) { ': ' + (Short $D.Messages 200) } else { '' }) }
    'SMART {0} | {1}' -f $D.Device, ($o -join ' | ')
}
foreach ($s in $Smart) { $L.Add((Get-SmartLine $s)) }
if ($sSsd) { $L.Add(('Температура SSD під час перевірки: у середньому {0} °C, максимум {1} °C' -f (S $sSsd Avg), (S $sSsd Max))) }
foreach ($v in $Vols) { $L.Add(('{0}: вільно {1} ГБ з {2} ГБ ({3})' -f $v.DriveLetter, $v.FreeGB, $v.SizeGB, $v.FileSystem)) }
$L.Add('')
$L.Add('=== Драйвери керування нагрівом і живленням ===')
if ($ThermalDrivers.Count) { foreach ($d in $ThermalDrivers) { $L.Add(('{0} | {1} | {2}' -f $d.DeviceName, $d.DriverVersion, $d.DriverDate)) } } else { $L.Add('не знайдено') }
$L.Add('')
$L.Add('=== Монітори ===')
foreach ($d in $Displays) { $L.Add(('{0} | {1} | увімкнений: {2}' -f $d.Monitor, $d.Connection, $(if ($d.Active) { 'так' } else { 'ні' }))) }
$L.Add('')
$L.Add('=== Примітки до збору даних ===')
foreach ($x in $Notes) { $L.Add($x) }
Save-Text 'summary.txt' $L

Write-Host ''
Write-Host '================ ВИСНОВКИ ================' -ForegroundColor Green
if ($CleanSteps.Count) {
    Write-Host 'Є ознаки шкідливого ПЗ. Що робити далі:' -ForegroundColor Red
    for ($i = 0; $i -lt $CleanSteps.Count; $i++) { Write-Host ('{0}. {1}' -f ($i + 1), $CleanSteps[$i]) }
    Write-Host ''
}
foreach ($x in $Flags) { Write-Host $x -ForegroundColor $(if ($x.StartsWith('[!]')) { 'Yellow' } else { 'Gray' }) }
Write-Host ''
Write-Host '========= АКТИВАЦІЯ / ШКІДЛИВЕ ПЗ / МАЙНЕРИ =========' -ForegroundColor Green
foreach ($x in $ActLines) { Write-Host $x }
Write-Host ('Перевірка Defender: {0}' -f $ScanInfo)
foreach ($x in @($SecSorted | Where-Object { $_.Severity -in 'high', 'activator' })) { Write-Host ('[{0}] {1} | {2} | {3}' -f $x.Severity.ToUpper(), $x.Category, $x.Item, $x.Detail) -ForegroundColor $(if ($x.Severity -eq 'high') { 'Red' } else { 'Yellow' }) }
$nReview = @($Sec | Where-Object { $_.Severity -eq 'review' }).Count
if (-not $nHigh -and -not $nAct) { Write-Host 'Ці перевірки не знайшли слідів активаторів, шкідливого ПЗ чи майнерів.' -ForegroundColor Green }
if ($nReview) { Write-Host ('Ще пунктів для ручної перевірки: {0}, вони в summary.txt' -f $nReview) }
Write-Host ''

# ------------------------------------------------------------------ 11. pack
if ($Transcript) { try { Stop-Transcript | Out-Null } catch { } }
# what the files and columns mean, for a person or an AI given the archive
$DataReadme = Join-Path $PSScriptRoot 'lib\DATA-README.md'
if (Test-Path -LiteralPath $DataReadme) { try { Copy-Item -LiteralPath $DataReadme -Destination (Join-Path $Run 'README.md') -Force -ErrorAction Stop } catch { } }
$Zip = $Run + '.zip'
try {
    Compress-Archive -Path (Join-Path $Run '*') -DestinationPath $Zip -Force -ErrorAction Stop
    Write-Host ('Готово. Надішліть цей файл: {0}' -f $Zip) -ForegroundColor Green
} catch {
    Write-Host ('Готово. Архів не створився ({0}); надішліть папку: {1}' -f $_.Exception.Message, $Run) -ForegroundColor Yellow
}
Write-Host ('Підсумок: {0}' -f (Join-Path $Run 'summary.txt'))
Write-Status @{
    stage    = 'done'
    step     = ''
    zip      = $(if (Test-Path -LiteralPath $Zip) { $Zip } else { '' })
    findings = @($Flags)
    steps    = @($CleanSteps)
    security = @($SecSorted | Where-Object { $_.Severity -in 'high', 'activator' } | ForEach-Object { '[{0}] {1} | {2} | {3}' -f $_.Severity.ToUpper(), $_.Category, $_.Item, $_.Detail })
}
if (-not $NoPause) {
    try { Invoke-Item -Path (Split-Path $Run -Parent) } catch { }
    try { [void](Read-Host 'Натисніть Enter, щоб закрити') } catch { }
}
