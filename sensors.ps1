# Background sensor logger (elevated). Installed by sensors-setup.ps1 into C:\Program Files\HeatDiag and started
# at logon by the task "HeatDiag Sensors". Every 10 s it appends CPU temperature, package power, top core clock,
# the hottest/coolest core and fan speed (where the laptop gives it) to <UserBase>\data\sensors-yyyy-MM-dd.csv, which monitor.ps1 reads
# for the daily report; every minute the peak of each temperature sensor goes to temps-yyyy-MM-dd.csv.
# Stops on <UserBase>\sensors-stop.flag, or when <UserBase> is gone (monitoring was switched off).
param(
    [Parameter(Mandatory = $true)][string]$UserBase,
    [int]$IntervalSec = 10,
    [double]$RunMinutes = 0,
    [switch]$NoUpdate,                       # no automatic updates (also off with -RunMinutes)
    [string]$TaskName = 'HeatDiag Sensors'   # the update helper restarts the logger through this task
)
$ErrorActionPreference = 'Continue'
# Add-Type compiles through %TEMP%, a folder the user can write to: an elevated process must not load what is
# built there. Use a temp folder inside the install folder instead (admin-only under Program Files).
try {
    $own = Join-Path $PSScriptRoot 'tmp'
    New-Item -ItemType Directory -Force -Path $own | Out-Null
    $env:TMP = $own; $env:TEMP = $own
} catch { }
$Inv = [Globalization.CultureInfo]::InvariantCulture
$DataDir = Join-Path $UserBase 'data'
$StatePath = Join-Path $UserBase 'sensors-state.json'
$LogPath = Join-Path $UserBase 'sensors.log'
$StopFlag = Join-Path $UserBase 'sensors-stop.flag'
$Cols = 'Time', 'CpuC', 'PkgW', 'CpuMHz', 'FanRpm', 'EcC', 'Limits', 'CoreMaxC', 'CoreMinC', 'CoreAvgC', 'EcTemps', 'Fan2Rpm'
# temps-yyyy-MM-dd.csv: every temperature sensor and the fan, the highest value of each minute (long format: the
# sensors differ from laptop to laptop)
$TempCols = 'Time', 'Sensor', 'Max'

# This process is elevated but writes into a folder the user owns: refuse links there, so nothing can redirect
# an elevated write to a system file. Test-PlainPath rejects junctions/symlinks on the way; HeatDiagSafeFile checks
# the opened handle itself (no second hard link, final path = the path asked for) before writing a byte.
Add-Type -TypeDefinition @"
using System; using System.IO; using System.Text; using System.Runtime.InteropServices; using Microsoft.Win32.SafeHandles;
public static class HeatDiagSafeFile {
    [StructLayout(LayoutKind.Sequential)]
    struct Info { public uint Attr, C1, C2, A1, A2, W1, W2, Vol, SizeHigh, SizeLow, Links, IdxHigh, IdxLow; }
    [DllImport("kernel32.dll", SetLastError = true)] static extern bool GetFileInformationByHandle(SafeFileHandle h, out Info i);
    [DllImport("kernel32.dll", SetLastError = true, CharSet = CharSet.Unicode)] static extern uint GetFinalPathNameByHandleW(SafeFileHandle h, StringBuilder buf, uint len, uint flags);
    static FileStream Open(string path) {
        var fs = new FileStream(path, FileMode.OpenOrCreate, FileAccess.Write, FileShare.Read);
        try {
            Info i;
            if (!GetFileInformationByHandle(fs.SafeFileHandle, out i)) throw new IOException("no file information: " + path);
            if (i.Links > 1) throw new IOException("refused, the file has another hard link: " + path);
            var sb = new StringBuilder(1024);
            uint n = GetFinalPathNameByHandleW(fs.SafeFileHandle, sb, 1024, 0);
            if (n == 0 || n >= 1024) throw new IOException("no final path: " + path);
            string fin = sb.ToString();
            if (fin.StartsWith(@"\\?\")) fin = fin.Substring(4);
            if (!string.Equals(Path.GetFullPath(fin), Path.GetFullPath(path), StringComparison.OrdinalIgnoreCase)) throw new IOException("refused, " + path + " leads to " + fin);
            return fs;
        } catch { fs.Dispose(); throw; }
    }
    static void Put(FileStream fs, string text, bool bom) {
        var enc = new UTF8Encoding(false);
        if (bom && fs.Length == 0) { var pre = new UTF8Encoding(true).GetPreamble(); fs.Write(pre, 0, pre.Length); }
        var b = enc.GetBytes(text); fs.Write(b, 0, b.Length);
    }
    // Appends text; a new (empty) file gets the BOM and the header first.
    public static void Append(string path, string header, string text, bool bom) {
        using (var fs = Open(path)) {
            bool fresh = fs.Length == 0;
            fs.Seek(0, SeekOrigin.End);
            if (fresh && !string.IsNullOrEmpty(header)) Put(fs, header, bom); else if (fresh) Put(fs, "", bom);
            Put(fs, text, false);
        }
    }
    public static void Replace(string path, string text, bool bom) {
        using (var fs = Open(path)) { fs.SetLength(0); Put(fs, text, bom); }
    }
}
"@
function Test-PlainPath([string]$Path) {
    $p = $Path
    while ($p -and $p.Length -gt 3) {
        if (Test-Path -LiteralPath $p) {
            if (([IO.File]::GetAttributes($p) -band [IO.FileAttributes]::ReparsePoint) -ne 0) { return $false }
        }
        $p = Split-Path $p -Parent
    }
    $true
}
function Write-Log([string]$Text) {
    try {
        if (-not (Test-PlainPath $LogPath)) { return }
        if ((Test-Path -LiteralPath $LogPath) -and (Get-Item -LiteralPath $LogPath).Length -gt 256KB) { Remove-Item -LiteralPath $LogPath -Force }
        [HeatDiagSafeFile]::Append($LogPath, '', ('{0} {1}{2}' -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss', $Inv), $Text, "`r`n"), $false)
    } catch { }
}
function ConvertTo-Field($V) {
    if ($null -eq $V) { return '' }
    if ($V -is [double] -or $V -is [int] -or $V -is [long]) { return ([double]$V).ToString('0.##', $Inv) }
    $s = [string]$V
    if ($s -match '[",\r\n]') { return '"' + $s.Replace('"', '""') + '"' }
    $s
}
# A day file begun by an older version has fewer columns (new ones are only ever appended): give it the new header
# once, so its old rows read with the new columns empty.
$HeaderDone = @{}
function Update-CsvHeader([string]$Path, [string]$Head) {
    if ($script:HeaderDone[$Path]) { return }
    $script:HeaderDone[$Path] = $true
    if (-not (Test-Path -LiteralPath $Path)) { return }
    try {
        $text = [IO.File]::ReadAllText($Path)
        $nl = $text.IndexOf("`r`n")
        if ($nl -lt 0) { return }
        $first = $text.Substring(0, $nl).TrimStart([char]0xFEFF)
        if ($first -ne $Head -and $Head.StartsWith($first + ',')) { [HeatDiagSafeFile]::Replace($Path, $Head + $text.Substring($nl), $true) }
    } catch { Write-Log ('header update failed: ' + $_.Exception.Message) }
}

# The highest value of each sensor within the current minute; written out when the minute changes.
$Peak = [ordered]@{}
$PeakMin = ''
function Add-TempPeaks($All, [datetime]$Now) {
    $m = $Now.ToString('yyyy-MM-dd HH:mm', $Inv)
    if ($script:PeakMin -and $m -ne $script:PeakMin) { Save-TempPeaks }
    $script:PeakMin = $m
    foreach ($k in @($All.Keys)) {
        $v = [double]$All[$k]
        if (-not $script:Peak.Contains($k) -or $v -gt $script:Peak[$k]) { $script:Peak[$k] = $v }
    }
}
function Save-TempPeaks {
    if (-not $script:Peak.Count -or -not $script:PeakMin) { return }
    try {
        $path = Join-Path $DataDir ('temps-{0}.csv' -f $script:PeakMin.Substring(0, 10))
        if (Test-PlainPath $path) {
            $t = $script:PeakMin + ':00'
            $sb = New-Object Text.StringBuilder
            foreach ($k in $script:Peak.Keys) { [void]$sb.Append($t).Append(',').Append((ConvertTo-Field ([string]$k))).Append(',').Append((ConvertTo-Field $script:Peak[$k])).Append("`r`n") }
            [HeatDiagSafeFile]::Append($path, (($TempCols -join ',') + "`r`n"), $sb.ToString(), $true)
        }
    } catch { Write-Log ('temps file failed: ' + $_.Exception.Message) }
    $script:Peak.Clear()
}

function Save-State([hashtable]$S) {
    try {
        if (-not (Test-PlainPath $StatePath)) { return }
        [HeatDiagSafeFile]::Replace($StatePath, (([pscustomobject]$S) | ConvertTo-Json), $false)
    } catch { }
}

if (-not (Test-Path -LiteralPath $UserBase)) { exit 2 }
$mutex = New-Object Threading.Mutex($false, 'Global\HeatDiagSensors')
if (-not $mutex.WaitOne(0)) { exit 0 }
Remove-Item -LiteralPath $StopFlag -Force -ErrorAction SilentlyContinue

# Low impact: below-normal priority and Windows efficiency mode, as the monitor itself.
try { [Diagnostics.Process]::GetCurrentProcess().PriorityClass = 'BelowNormal' } catch { }
try {
    if (-not ('HeatDiag.Native' -as [type])) { Add-Type -TypeDefinition ([IO.File]::ReadAllText((Join-Path $PSScriptRoot 'HeatDiag.cs'))) -ErrorAction Stop }
    [void][HeatDiag.Native]::EcoMode()
} catch { }

. (Join-Path $PSScriptRoot 'lhm.ps1')
# Automatic updates of this folder from signed GitHub releases (update.ps1). The staging folder is inside the
# install folder, so only administrators can touch what gets installed.
$HdLoaded = $false
$UpdPath = Join-Path $PSScriptRoot 'update.ps1'
if (Test-Path -LiteralPath $UpdPath) { try { . $UpdPath; $HdLoaded = $true } catch { } }
$UpdStage = Join-Path $PSScriptRoot 'update'
$UpdOn = $HdLoaded -and -not $NoUpdate -and $RunMinutes -le 0
$UpdConfirmed = $false
$UpdRestart = $false
# The user's monitor settings may switch updates off or change how often (read-only here).
function Get-UpdSettings {
    $s = @{ On = $true; Hours = 6.0 }
    try {
        $c = [IO.File]::ReadAllText((Join-Path $UserBase 'config.json')) | ConvertFrom-Json
        if ($c.autoUpdate -eq $false) { $s.On = $false }
        if ([double]$c.updateHours -ge 1) { $s.Hours = [double]$c.updateHours }
    } catch { }
    $s
}
$State = @{ pid = $PID; started = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss', $Inv); lastSample = ''; interval = $IntervalSec
    cpuC = $null; fanRpm = $null; fan2Rpm = $null; pawnIo = $false; thinkPad = $false; model = ''; error = ''
    maker = ''; fanSource = ''; fanSilent = $false   # fanSource: what gives the fan speed; fanSilent: it has only ever said 0
    tjMax = $null                                    # the CPU's own temperature limit, when it reports one (Intel)
    appVersion = $(if ($HdLoaded) { Get-HdVersion $PSScriptRoot } else { '0.0' }); lastUpdateCheck = ''; lastUpdateError = '' }
$FanSeen = ''
try { if (Test-Path -LiteralPath $StatePath) { $FanSeen = [string](([IO.File]::ReadAllText($StatePath) | ConvertFrom-Json).fanSource) } } catch { }
try {
    $L = Initialize-Lhm (Join-Path $PSScriptRoot 'lhm') $FanSeen
} catch {
    $State.error = 'LibreHardwareMonitor did not start: ' + $_.Exception.Message
    Write-Log $State.error
    Save-State $State
    exit 1
}
$State.pawnIo = $L.PawnIo; $State.thinkPad = [bool]$L.EcType; $State.model = $L.Model
if ($L.Maker) { $State.maker = $L.Maker.Key; $State.fanSource = $FanSeen }
Write-Log ('started: pid {0}, every {1} s, {2}, PawnIO {3}, ThinkPad EC {4}' -f $PID, $IntervalSec, $L.Model, $L.PawnIo, [bool]$L.EcType)
if ($L.Maker) { foreach ($x in $L.Maker.Notes) { Write-Log ('maker interface: ' + $x) } }
try {
    New-Item -ItemType Directory -Force -Path $DataDir | Out-Null
    $invPath = Join-Path $DataDir 'sensors-inventory.txt'
    if (Test-PlainPath $invPath) { [HeatDiagSafeFile]::Replace($invPath, (((Get-LhmInventory $L) -join "`r`n") + "`r`n"), $true) }
} catch { Write-Log ('inventory failed: ' + $_.Exception.Message) }

$sw = [Diagnostics.Stopwatch]::StartNew()
$next = 0.0
$noTemp = 0
$lastUpd = -1e9
$firstUpd = 240    # first check 4 min after the start (the monitor checks at 3)
try {
    while ($true) {
        if (Test-Path -LiteralPath $StopFlag) { Remove-Item -LiteralPath $StopFlag -Force -ErrorAction SilentlyContinue; Write-Log 'stop requested'; break }
        if (-not (Test-Path -LiteralPath $UserBase)) { break }
        if ($RunMinutes -gt 0 -and $sw.Elapsed.TotalMinutes -ge $RunMinutes) { break }
        try {
            $now = Get-Date
            $r = Read-LhmSample $L
            $path = Join-Path $DataDir ('sensors-{0}.csv' -f $now.ToString('yyyy-MM-dd', $Inv))
            if (Test-PlainPath $path) {
                Update-CsvHeader $path ($Cols -join ',')
                $line = (@($now.ToString('yyyy-MM-dd HH:mm:ss', $Inv), $r.CpuC, $r.PkgW, $r.CpuMHz, $r.FanRpm, $r.EcC, $r.Limits, $r.CoreMaxC, $r.CoreMinC, $r.CoreAvgC, $r.EcTemps, $r.Fan2Rpm) | ForEach-Object { ConvertTo-Field $_ }) -join ','
                [HeatDiagSafeFile]::Append($path, (($Cols -join ',') + "`r`n"), ($line + "`r`n"), $true)
            } else { $State.error = 'refused to write: the data folder is a link' }
            if ($r.All) { Add-TempPeaks $r.All $now }
            $State.lastSample = $now.ToString('yyyy-MM-dd HH:mm:ss', $Inv)
            $State.cpuC = $r.CpuC; $State.tjMax = $L.TjMax
            if ($L.Maker) {
                if ($null -ne $r.FanRpm -or -not $L.Maker.EverySec) { $State.fanRpm = $r.FanRpm; $State.fan2Rpm = $r.Fan2Rpm }   # a slow interface is asked once a minute: keep the last answer
                $State.fanSilent = [bool]$L.Maker.Silent
                if ($L.Maker.Active) { $State.fanSource = $L.Maker.Active.Kind }
            } else { $State.fanRpm = $r.FanRpm; if ($null -ne $r.FanRpm) { $State.fanSource = 'ec' } }
            if ($null -eq $r.CpuC) {
                $noTemp++
                if ($noTemp -eq 3) { $State.error = $(if ($L.PawnIo) { 'no CPU temperature from LibreHardwareMonitor' } else { 'no CPU temperature: the PawnIO driver is not installed' }); Write-Log $State.error }
            } elseif ($State.error -like 'no CPU temperature*') { $State.error = ''; $noTemp = 0 }
            Save-State $State
            if (-not $UpdConfirmed -and $HdLoaded) { $UpdConfirmed = $true; Confirm-HdUpdate $PSScriptRoot $UpdStage }
        } catch { Write-Log ('sample failed: ' + $_.Exception.Message) }
        $el = $sw.Elapsed.TotalSeconds
        if ($UpdOn -and $el -ge $firstUpd) {
            $us = Get-UpdSettings
            if ($us.On -and $el - $lastUpd -ge 3600 * $us.Hours) {
                $lastUpd = $el
                $State.lastUpdateCheck = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss', $Inv); $State.lastUpdateError = ''
                try {
                    if (Invoke-HdUpdate -Kind sensors -Dest $PSScriptRoot -Stage $UpdStage -TaskName $TaskName -Log { param($t) Write-Log $t }) { $UpdRestart = $true; break }
                } catch { $State.lastUpdateError = $_.Exception.Message; Write-Log ('update check failed: ' + $_.Exception.Message) }
                $next = $sw.Elapsed.TotalSeconds
            }
        }
        $next += $IntervalSec
        $wait = [int](($next - $sw.Elapsed.TotalSeconds) * 1000)
        if ($wait -lt 0) { $next = $sw.Elapsed.TotalSeconds; $wait = 0 }
        Start-Sleep -Milliseconds $wait
    }
} finally {
    Save-TempPeaks
    Close-Lhm $L
    $State.lastSample = ''
    Save-State $State
    Write-Log $(if ($UpdRestart) { 'stopped for the update: the helper starts the new version' } else { 'stopped' })
    $mutex.ReleaseMutex()
}
