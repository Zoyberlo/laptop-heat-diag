# Sensors through LibreHardwareMonitorLib (MPL-2.0, tools\lhm) and the PawnIO driver:
# real CPU temperature (AMD Tctl/Tdie, Intel package), per-core temperatures, package power, core clocks, and on
# ThinkPads the fan speed and the temperature sensors of the embedded controller (read-only).
# Needs admin rights: the PawnIO device opens only for elevated processes.
# Dot-sourced by sensors.ps1 (the background logger) and heat-diag.ps1 (the one-off check). Functions only.

function Initialize-Lhm([string]$LibDir) {
    if (-not ('HeatDiagLhmResolve' -as [type])) {
        Add-Type -TypeDefinition @'
using System; using System.IO; using System.Reflection;
public static class HeatDiagLhmResolve {
    static string dir;
    // The library was built against newer System.Memory etc. than .NET Framework binds to by default:
    // hand out whatever version sits next to it.
    public static void Init(string d) {
        if (dir != null) return;
        dir = d;
        AppDomain.CurrentDomain.AssemblyResolve += (s, e) => {
            string p = Path.Combine(dir, new AssemblyName(e.Name).Name + ".dll");
            return File.Exists(p) ? Assembly.LoadFrom(p) : null;
        };
    }
}
'@
    }
    try { Get-ChildItem -LiteralPath $LibDir -File -ErrorAction SilentlyContinue | Unblock-File -ErrorAction SilentlyContinue } catch { }
    [HeatDiagLhmResolve]::Init($LibDir)
    $asm = [Reflection.Assembly]::LoadFrom((Join-Path $LibDir 'LibreHardwareMonitorLib.dll'))
    $pawn = $false
    try { $pawn = [bool]$asm.GetType('LibreHardwareMonitor.PawnIo.PawnIo').GetProperty('IsInstalled').GetValue($null) } catch { }

    # CPU only: the motherboard, storage and GPU parts are slow, and polling a discrete GPU wakes it up.
    $c = New-Object LibreHardwareMonitor.Hardware.Computer
    $c.IsCpuEnabled = $true
    $c.Open()

    $prod = Get-CimInstance Win32_ComputerSystemProduct -ErrorAction SilentlyContinue
    $isTp = ([string]$prod.Vendor -match 'LENOVO') -and ([string]$prod.Version -match 'ThinkPad')
    $ecType = $null
    if ($isTp) { $ecType = $asm.GetType('LibreHardwareMonitor.Hardware.Motherboard.Lpc.EC.WindowsEmbeddedControllerIO') }
    [pscustomobject]@{
        Computer = $c
        Cpu      = @($c.Hardware | Where-Object { [string]$_.HardwareType -eq 'Cpu' })
        PawnIo   = $pawn
        ThinkPad = $isTp
        Model    = ('{0} {1}' -f $prod.Vendor, $prod.Version).Trim()
        EcType   = $ecType
        EcFails  = 0
        EcxFails = 0                      # the once-a-minute read of all EC temperature sensors
        EcxAt    = [datetime]::MinValue
        Version  = $asm.GetName().Version.ToString()
    }
}

# One reading. Every value may be $null (sensor not there, driver missing, EC busy).
function Read-LhmSample($L) {
    $r = @{ CpuC = $null; PkgW = $null; CpuMHz = $null; FanRpm = $null; EcC = $null; Limits = '' }
    $temps = @{}
    $limits = New-Object Collections.Generic.List[string]
    foreach ($hw in $L.Cpu) {
        try { $hw.Update() } catch { continue }
        foreach ($s in $hw.Sensors) {
            if ($null -eq $s.Value) { continue }
            $v = [double]$s.Value
            if ([double]::IsNaN($v)) { continue }
            $type = [string]$s.SensorType
            $name = [string]$s.Name
            if ($type -eq 'Temperature') { $temps[$name] = $v }
            elseif ($type -eq 'Power' -and $name -match '^(Package|CPU Package)$') { $r.PkgW = [math]::Round($v, 1) }
            elseif ($type -eq 'Clock' -and $name -match '^(Core|P-Core|E-Core) #\d+$' -and ($null -eq $r.CpuMHz -or $v -gt $r.CpuMHz)) { $r.CpuMHz = [math]::Round($v) }
            if ($name -match 'STAPM|PPT|TDC|EDC|THM|PROCHOT|Limit' -and $type -ne 'Load') { $limits.Add(('{0}={1}' -f ($name -replace '[;=,]', ' '), $v.ToString('0.#', [Globalization.CultureInfo]::InvariantCulture))) }
        }
    }
    foreach ($n in 'Core (Tctl/Tdie)', 'Core (Tctl)', 'Core (Tdie)', 'CPU Package', 'Core Max') {
        if ($temps.ContainsKey($n) -and $temps[$n] -gt 0) { $r.CpuC = [math]::Round($temps[$n], 1); break }
    }
    if ($null -eq $r.CpuC -and $temps.Count) {
        $m = ($temps.Values | Where-Object { $_ -gt 0 -and $_ -lt 125 } | Measure-Object -Maximum).Maximum
        if ($m) { $r.CpuC = [math]::Round($m, 1) }
    }
    $r.Limits = $limits -join ';'

    # ThinkPad embedded controller: fan speed at 0x84 (low byte) / 0x85 (high byte), temperature sensor 0 at 0x78
    # (the same registers the Linux thinkpad_acpi driver reads). Only reads, never writes.
    if ($L.EcType -and $L.EcFails -lt 10) {
        try {
            $ec = [Activator]::CreateInstance($L.EcType)
            try {
                $buf = New-Object byte[] 3
                $ec.Read([uint16[]](0x84, 0x85, 0x78), $buf)
                $rpm = [int]$buf[0] + 256 * [int]$buf[1]
                if ($rpm -lt 12000) { $r.FanRpm = $rpm }
                if ($buf[2] -gt 0 -and $buf[2] -lt 128) { $r.EcC = [int]$buf[2] }
            } finally { $ec.Dispose() }
            $L.EcFails = 0
        } catch { $L.EcFails++ }
    }

    # More detail, in its own try so a failure here never costs the readings above: per-core temperatures (the
    # hottest core and the spread between cores), every CPU temperature sensor for the per-minute file, and on a
    # ThinkPad once a minute all EC temperature sensors: 0x78-0x7F and 0xC0-0xC7, as thinkpad_acpi reads them. Read-only.
    $r.CoreMaxC = $null; $r.CoreMinC = $null; $r.CoreAvgC = $null; $r.EcTemps = ''; $r.All = [ordered]@{}
    try {
        $cs = Get-CoreStats $temps
        if ($cs) { $r.CoreMaxC = $cs.Max; $r.CoreMinC = $cs.Min; $r.CoreAvgC = $cs.Avg }
        foreach ($k in @($temps.Keys | Sort-Object)) {
            if ($k -notmatch 'Distance to TjMax|^Core (Max|Average)$' -and $temps[$k] -gt 0 -and $temps[$k] -lt 125) { $r.All[$k] = [math]::Round($temps[$k], 1) }
        }
        if ($null -ne $r.FanRpm) { $r.All['Fan (EC), rpm'] = $r.FanRpm }
        if ($L.EcType -and $L.EcxFails -lt 10 -and ((Get-Date) - $L.EcxAt).TotalSeconds -ge 55) {
            $L.EcxAt = Get-Date
            try {
                $regs = [uint16[]]((0x78..0x7F) + (0xC0..0xC7))
                $buf = New-Object byte[] $regs.Length
                $ec = [Activator]::CreateInstance($L.EcType)
                try { $ec.Read($regs, $buf) } finally { $ec.Dispose() }
                $parts = New-Object Collections.Generic.List[string]
                for ($i = 0; $i -lt $regs.Length; $i++) {
                    $v = [int]$buf[$i]
                    if ($v -gt 0 -and $v -lt 128) { $n = '{0:X2}' -f [int]$regs[$i]; $parts.Add(('{0}={1}' -f $n, $v)); $r.All[('EC 0x' + $n)] = $v }   # 0x80 and up: no sensor
                }
                $r.EcTemps = $parts -join ';'
                $L.EcxFails = 0
            } catch { $L.EcxFails++ }
        }
    } catch { }
    $r
}

# Per-core temperatures of the main cores: the P-cores of a hybrid Intel, otherwise every "Core #N". E-cores run
# cooler by design, so mixing them in would look like uneven contact. $null with fewer than 2 such cores (most AMD
# laptops report one temperature for the whole chip).
function Get-CoreStats($Temps) {
    $pick = { param($rx) @($Temps.Keys | Where-Object { $_ -match $rx } | ForEach-Object { [double]$Temps[$_] } | Where-Object { $_ -gt 0 -and $_ -lt 125 }) }
    $p = & $pick '^(P-Core|Core) #\d+$'
    if ($p.Count -lt 2) { $p = & $pick '^E-Core #\d+$' }
    if ($p.Count -lt 2) { return $null }
    $m = $p | Measure-Object -Maximum -Minimum -Average
    @{ Max = [math]::Round($m.Maximum, 1); Min = [math]::Round($m.Minimum, 1); Avg = [math]::Round($m.Average, 1) }
}

# Every sensor LHM sees, for the report archive (shows what this laptop offers).
function Get-LhmInventory($L) {
    $o = New-Object Collections.Generic.List[string]
    $o.Add(('model: {0}; ThinkPad EC: {1}; PawnIO: {2}; LibreHardwareMonitorLib {3}' -f $L.Model, [bool]$L.EcType, $L.PawnIo, $L.Version))
    foreach ($hw in $L.Cpu) {
        try { $hw.Update() } catch { }
        $o.Add(('[{0}] {1}' -f $hw.HardwareType, $hw.Name))
        foreach ($s in $hw.Sensors) { $o.Add(('  {0,-12} {1,-32} {2}' -f $s.SensorType, $s.Name, $(if ($null -ne $s.Value) { ([double]$s.Value).ToString('0.##', [Globalization.CultureInfo]::InvariantCulture) } else { '-' }))) }
    }
    $o
}

function Close-Lhm($L) { try { $L.Computer.Close() } catch { } }
