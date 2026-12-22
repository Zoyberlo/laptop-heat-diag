# Sensors through LibreHardwareMonitorLib (MPL-2.0, tools\lhm) and the PawnIO driver:
# real CPU temperature (AMD Tctl/Tdie, Intel package), per-core temperatures, package power, core clocks, and on
# ThinkPads the fan speed and the temperature sensors of the embedded controller (read-only). On other Lenovo, HP,
# Asus and Acer laptops the fans come from the maker's own interface, where the model has one (also read-only).
# Needs admin rights: the PawnIO device and the makers' WMI classes open only for elevated processes.
# Dot-sourced by sensors.ps1 (the background logger) and heat-diag.ps1 (the one-off check). Functions only.

# ---------------------------------------------------------------- the maker's own interface
# Fans and temperatures that the laptop's firmware gives to its maker's programs. Only calls that read; nothing here
# can set a fan, a mode or a BIOS option.
#   Lenovo Legion, LOQ, IdeaPad Gaming  root\wmi: LENOVO_OTHER_METHOD, LENOVO_FAN_METHOD, LENOVO_GAMEZONE_DATA (LenovoLegionToolkit)
#   HP ProBook, EliteBook, ZBook        root\HP\InstrumentedBIOS: HPBIOS_BIOSNumericSensor (Linux hp-wmi-sensors); on some
#                                       HP_BIOSNumericSensor, the name in HP's own paper (seen on a ZBook Power G9)
#   HP Omen, Victus and others          root\wmi: hpqBIntM, command 0x20008, types 0x2D (gaming models, their newer BIOS)
#                                       and 0x11 (older and home models) (Linux hp-wmi, OmenHwCtl)
#   Asus                                the ATKACPI driver, or root\wmi AsusAtkWmi_WMNB: DSTS (G-Helper, Linux asus-wmi)
#   Acer                                root\wmi: AcerGamingFunction.GetGamingSysInfo (Linux acer-wmi)
# Which models answer is known only for some, so every source is tried once at the start and what it said goes into
# sensors-inventory.txt. ThinkPads keep their embedded controller (below).
function Get-MakerKey([string]$Vendor) {
    switch -regex ($Vendor) { 'LENOVO' { return 'lenovo' } '^(HP\b|Hewlett)' { return 'hp' } 'ASUS' { return 'asus' } '^(Acer|Gateway|Packard Bell)' { return 'acer' } }
    ''
}
function Get-MakerObject([string]$Class, [string]$Ns = 'root\wmi') { Get-CimInstance -Namespace $Ns -ClassName $Class -OperationTimeoutSec 8 -ErrorAction Stop }
# One "get" method: gives back its one output, whatever the firmware calls it. Numbers go in as the type the class
# declares, by name (-In) or into the first input (-First).
function Invoke-MakerMethod($Obj, [string]$Method, $In = @{}, $First = $null) {
    if ($Method -notmatch '^(Get|Fan_Get)|^DSTS$') { throw "$Method is not a reading method" }
    $def = $Obj.CimClass.CimClassMethods | Where-Object { $_.Name -eq $Method } | Select-Object -First 1
    if (-not $def) { throw "no method $Method" }
    $isOut = { param($p) [bool]($p.Qualifiers | Where-Object { $_.Name -eq 'Out' }) }
    $vals = @{}
    foreach ($p in $def.Parameters) {
        if (& $isOut $p) { continue }
        $v = if ($null -ne $First) { $First } else { $In[$p.Name] }
        if ($null -eq $v) { continue }
        $vals[$p.Name] = $(switch ([string]$p.CimType) { 'UInt64' { [uint64]$v } 'UInt32' { [uint32]$v } 'SInt64' { [long]$v } 'SInt32' { [int]$v } 'UInt16' { [uint16]$v } 'UInt8' { [byte]$v } default { $v } })
    }
    $r = Invoke-CimMethod -InputObject $Obj -MethodName $Method -Arguments $vals -OperationTimeoutSec 8 -ErrorAction Stop
    $o = $def.Parameters | Where-Object { & $isOut $_ } | Select-Object -First 1
    if (-not $o) { throw "$Method gives nothing back" }
    $r.($o.Name)
}
# HP: one BIOS query (signature "SECU"). Only the two fan speed queries are let through.
function Invoke-HpBios($Obj, [int]$Type, [byte[]]$Data, [int]$OutSize) {
    if ($Type -notin 0x11, 0x2D) { throw 'only the fan speed queries are allowed' }
    $in = New-CimInstance -Namespace 'root\wmi' -ClassName 'hpqBDataIn' -ClientOnly -ErrorAction Stop -Property @{
        Sign = [byte[]](0x53, 0x45, 0x43, 0x55); Command = [uint32]0x20008; CommandType = [uint32]$Type; Size = [uint32]$Data.Length; hpqBData = $Data }
    $o = (Invoke-CimMethod -InputObject $Obj -MethodName ('hpqBIOSInt' + $OutSize) -Arguments @{ InData = [CimInstance]$in } -OperationTimeoutSec 8 -ErrorAction Stop).OutData
    if ([int]$o.rwReturnCode -ne 0) { throw ('the BIOS answered with code {0}' -f $o.rwReturnCode) }
    , [byte[]]$o.Data
}
function Get-AsusStatus([uint32]$Id) { [HeatDiag.AsusAcpi]::Status($Id) }

# ---- answers into numbers
function ConvertTo-MakerRpm($V) { if ($null -eq $V) { return $null }; $n = [double]$V; if ($n -ge 0 -and $n -le 12000) { [int]$n } else { $null } }
function ConvertTo-MakerTemp($V) { if ($null -eq $V) { return $null }; $n = [double]$V; if ($n -ge 1 -and $n -lt 128) { [math]::Round($n, 1) } else { $null } }
# Asus: hundreds of RPM in the low 16 bits; bit 16 = the device is there. A zero without that bit is "no such fan".
function ConvertFrom-AsusFan([long]$Raw) {
    $v = $Raw -band 0xFFFF
    if ($v -gt 120 -or ($v -eq 0 -and -not ($Raw -band 0x10000))) { return $null }
    [int]$v * 100
}
# Acer: the low byte is the status (0 = done), the reading is in the next 16 bits.
function ConvertFrom-AcerReading($Raw) {
    if ($null -eq $Raw) { return $null }
    $u = [uint64]$Raw
    if (($u -band 0xFF) -ne 0) { return $null }
    [int](($u -shr 8) -band 0xFFFF)
}
# HP business sensor: the reading times 10^UnitModifier; units 2 C, 3 F, 4 K, 19 RPM. HP files fans as "air flow" (12).
function ConvertFrom-HpSensor($S) {
    $v = [double]$S.CurrentReading * [math]::Pow(10, [int]$S.UnitModifier)
    $u = [int]$S.BaseUnits; $t = [int]$S.SensorType; $n = ([string]$S.Name).Trim()
    if ([int]$S.OperationalStatus -in 12, 13) { return $null }   # no contact, lost communication
    if ($u -eq 19 -or ($t -in 5, 12 -and $n -match 'fan')) { return @{ Kind = 'fan'; Name = $n; V = $v } }
    if ($t -eq 2) { return @{ Kind = 'temp'; Name = $n; V = $(switch ($u) { 3 { ($v - 32) * 5 / 9 } 4 { $v - 273.15 } default { $v } }) } }
    $null
}

function Get-MakerMaybe([scriptblock]$Do) { try { & $Do } catch { $null } }

# One reading of one source: Fan, Fan2 (RPM) and T, temperatures by name (only with $Temps: they cost extra calls).
# Throws when the source does not answer at all.
function Read-MakerSource($S, [bool]$Temps) {
    $r = @{ Fan = $null; Fan2 = $null; T = [ordered]@{} }
    $o = $S.Obj
    switch ($S.Kind) {
        'lenovo-feature' {
            $r.Fan = Invoke-MakerMethod $o 'GetFeatureValue' @{ IDs = 0x04030001 }
            $r.Fan2 = Get-MakerMaybe { Invoke-MakerMethod $o 'GetFeatureValue' @{ IDs = 0x04030002 } }
            if ($Temps) {
                $r.T['CPU'] = Get-MakerMaybe { Invoke-MakerMethod $o 'GetFeatureValue' @{ IDs = 0x05040000 } }
                $r.T['GPU'] = Get-MakerMaybe { Invoke-MakerMethod $o 'GetFeatureValue' @{ IDs = 0x05050000 } }
            }
        }
        'lenovo-fan' {
            $r.Fan = Invoke-MakerMethod $o 'Fan_GetCurrentFanSpeed' @{ FanID = 0 }
            $r.Fan2 = Get-MakerMaybe { Invoke-MakerMethod $o 'Fan_GetCurrentFanSpeed' @{ FanID = 1 } }
            if ($Temps) {
                $r.T['CPU'] = Get-MakerMaybe { Invoke-MakerMethod $o 'Fan_GetCurrentSensorTemperature' @{ SensorID = 3 } }
                $r.T['GPU'] = Get-MakerMaybe { Invoke-MakerMethod $o 'Fan_GetCurrentSensorTemperature' @{ SensorID = 4 } }
            }
        }
        'lenovo-gamezone' {
            $r.Fan = Invoke-MakerMethod $o 'GetFan1Speed'
            $r.Fan2 = Get-MakerMaybe { Invoke-MakerMethod $o 'GetFan2Speed' }
            if ($Temps) {
                $r.T['CPU'] = Get-MakerMaybe { Invoke-MakerMethod $o 'GetCPUTemp' }
                $r.T['GPU'] = Get-MakerMaybe { Invoke-MakerMethod $o 'GetGPUTemp' }
            }
        }
        'hp-sensors' {
            $fans = @(); $seen = @{}
            foreach ($x in @(Get-MakerObject $o 'root\HP\InstrumentedBIOS')) {   # $o: the class name
                $v = ConvertFrom-HpSensor $x
                if (-not $v) { continue }
                if ($v.Kind -eq 'fan') { $fans += $v } elseif ($Temps -and -not $seen[$v.Name]) { $seen[$v.Name] = $true; $r.T[$v.Name] = $v.V }
            }
            $fans = @($fans | Where-Object { $_.Name -match 'CPU' }) + @($fans | Where-Object { $_.Name -notmatch 'CPU' })
            if ($fans.Count) { $r.Fan = $fans[0].V }
            if ($fans.Count -gt 1) { $r.Fan2 = $fans[1].V }
        }
        'hp-bios-11' {   # the speed in RPM, high byte first
            $b = Invoke-HpBios $o 0x11 ([byte[]](, 0)) 4
            $r.Fan = 256 * [int]$b[2] + [int]$b[3]
            $r.Fan2 = Get-MakerMaybe { $c = Invoke-HpBios $o 0x11 ([byte[]](, 1)) 4; 256 * [int]$c[2] + [int]$c[3] }
        }
        'hp-bios-2d' {   # hundreds of RPM, a byte for each fan
            $b = Invoke-HpBios $o 0x2D ([byte[]](0, 0, 0, 0)) 128
            $r.Fan = 100 * [int]$b[0]; $r.Fan2 = 100 * [int]$b[1]
        }
        { $_ -in 'asus-acpi', 'asus-wmi' } {
            $get = if ($S.Kind -eq 'asus-acpi') { { param($id) Get-AsusStatus $id } } else { { param($id) Invoke-MakerMethod $o 'DSTS' -First $id } }
            $raw = & $get 0x00110013
            if ($null -eq $raw -or [long]$raw -lt 0) { throw 'no answer' }
            $r.Fan = ConvertFrom-AsusFan $raw
            $r.Fan2 = Get-MakerMaybe { ConvertFrom-AsusFan (& $get 0x00110014) }
        }
        'acer-gaming' {
            $ask = { param($cmd) Invoke-MakerMethod $o 'GetGamingSysInfo' @{ gmInput = $cmd } }
            $r.Fan = ConvertFrom-AcerReading (& $ask 0x0201)
            $r.Fan2 = Get-MakerMaybe { ConvertFrom-AcerReading (& $ask 0x0601) }
            if ($Temps) {
                $r.T['CPU'] = Get-MakerMaybe { ConvertFrom-AcerReading (& $ask 0x0101) }
                $r.T['GPU'] = Get-MakerMaybe { ConvertFrom-AcerReading (& $ask 0x0A01) }
                $r.T['System'] = Get-MakerMaybe { ConvertFrom-AcerReading (& $ask 0x0301) }
            }
        }
    }
    $r.Fan = ConvertTo-MakerRpm $r.Fan; $r.Fan2 = ConvertTo-MakerRpm $r.Fan2
    foreach ($k in @($r.T.Keys)) { $t = ConvertTo-MakerTemp $r.T[$k]; if ($null -eq $t) { $r.T.Remove($k) } else { $r.T[$k] = $t } }
    $r
}

function New-MakerSource([string]$Kind) {
    $cls = @{ 'lenovo-feature' = 'LENOVO_OTHER_METHOD'; 'lenovo-fan' = 'LENOVO_FAN_METHOD'; 'lenovo-gamezone' = 'LENOVO_GAMEZONE_DATA'
        'hp-bios-11' = 'hpqBIntM'; 'hp-bios-2d' = 'hpqBIntM'; 'asus-wmi' = 'AsusAtkWmi_WMNB'; 'acer-gaming' = 'AcerGamingFunction' }[$Kind]
    $obj = $null
    if ($cls) { $obj = @(Get-MakerObject $cls)[0]; if (-not $obj) { throw "no $cls" } }
    if ($Kind -eq 'hp-sensors') {
        foreach ($c in 'HPBIOS_BIOSNumericSensor', 'HP_BIOSNumericSensor') { if (@(Get-MakerMaybe { Get-MakerObject $c 'root\HP\InstrumentedBIOS' } | Where-Object { $_ }).Count) { $obj = $c; break } }
        if (-not $obj) { throw 'no BIOS sensors (or no admin rights)' }
    }
    [pscustomobject]@{ Kind = $Kind; Obj = $obj }
}

# Finds what this laptop answers. $Seen: the source that gave a turning fan in an earlier run (sensors-state.json).
function Initialize-MakerSensors([string]$Vendor, [string]$Model, [string]$Seen = '') {
    $m = [pscustomobject]@{ Key = (Get-MakerKey $Vendor); Sources = (New-Object Collections.Generic.List[object]); Active = $null; Silent = $false
        Mode = $null; Fails = 0; Slow = 0; EverySec = 0; At = [datetime]::MinValue; TempsAt = [datetime]::MinValue; Notes = (New-Object Collections.Generic.List[string]) }
    $kinds = @(switch ($m.Key) {
            'lenovo' { 'lenovo-feature', 'lenovo-fan', 'lenovo-gamezone' }
            'hp' { 'hp-sensors'; if ($Model -match 'OMEN|Victus|Pavilion Gaming') { 'hp-bios-2d' }; 'hp-bios-11' }   # on six Omens of 2021-2026 0x2D agreed with the controller
            'asus' { 'asus-acpi', 'asus-wmi' }
            'acer' { 'acer-gaming' }
        })
    foreach ($k in $kinds) {
        $sw = [Diagnostics.Stopwatch]::StartNew()
        try {
            $s = New-MakerSource $k
            $v = Read-MakerSource $s $true
            $m.Notes.Add(('{0}: fan {1}, fan 2 {2}{3} ({4} ms)' -f $k, $(if ($null -ne $v.Fan) { $v.Fan } else { 'none' }), $(if ($null -ne $v.Fan2) { $v.Fan2 } else { 'none' }),
                    (-join @($v.T.Keys | ForEach-Object { ', {0} {1} C' -f $_, $v.T[$_] })), $sw.ElapsedMilliseconds))
            if ($null -ne $v.Fan -or $null -ne $v.Fan2 -or $v.T.Count) { $m.Sources.Add($s); if ($k -eq $Seen) { $m.Active = $s } }
        } catch { $m.Notes.Add(('{0}: {1}' -f $k, $_.Exception.Message.Trim())) }
    }
    if ($m.Key -eq 'lenovo') {   # the Fn+Q mode: 1 quiet, 2 balanced, 3 performance, 224 extreme, 255 custom (Linux lenovo-wmi-gamezone)
        $m.Mode = Get-MakerMaybe { [int](Invoke-MakerMethod (@(Get-MakerObject 'LENOVO_GAMEZONE_DATA')[0]) 'GetSmartFanMode') }
        if ($null -ne $m.Mode) { $m.Notes.Add(('mode (Fn+Q): {0}' -f $m.Mode)) }
    }
    if ($m.Key -eq 'asus') { $v = Get-AsusDriverVersion; $m.Notes.Add(('ASUS System Control Interface driver: {0}' -f $(if ($v) { $v } else { 'not found' }))) }
    $m
}
# From 3.1.41 on this driver is said to answer only programs running as SYSTEM (G-Helper users); WMI is then the way in.
function Get-AsusDriverVersion {
    foreach ($k in @(Get-ChildItem -LiteralPath 'HKLM:\SYSTEM\CurrentControlSet\Control\Class\{4d36e97d-e325-11ce-bfc1-08002be10318}' -ErrorAction SilentlyContinue)) {
        $p = Get-ItemProperty -LiteralPath $k.PSPath -ErrorAction SilentlyContinue
        if ([string]$p.DriverDesc -match 'ASUS System Control Interface') { return [string]$p.DriverVersion }
    }
    ''
}

# One reading of the maker's interface. A source that has only ever said 0 is not believed: a model without this
# reading answers 0 too, and that must not turn into "the fan has stopped". Until one gives a turning fan, all are
# asked and Silent tells that they answer zeros; from then on only that one, and its 0 means a standing fan.
function Read-MakerSample($M, [bool]$NeedCpu) {
    $out = @{ Fan = $null; Fan2 = $null; CpuC = $null; T = $null }
    if (-not $M -or -not $M.Sources.Count -or $M.Fails -ge 10) { return $out }
    $now = Get-Date
    if ($M.EverySec -and ($now - $M.At).TotalSeconds -lt $M.EverySec) { return $out }
    $M.At = $now
    $minute = ($now - $M.TempsAt).TotalSeconds -ge 55
    $sw = [Diagnostics.Stopwatch]::StartNew()
    $best = $null; $zero = $false
    foreach ($s in @(if ($M.Active) { $M.Active } else { $M.Sources })) {
        $v = Get-MakerMaybe { Read-MakerSource $s ($minute -or $NeedCpu) }
        if (-not $v) { continue }
        if (-not $best) { $best = $v } else { foreach ($k in $v.T.Keys) { if (-not $best.T.Contains($k)) { $best.T[$k] = $v.T[$k] } } }
        if (-not $M.Active) {
            if ($v.Fan -gt 0 -or $v.Fan2 -gt 0) { $M.Active = $s; $v.T = $best.T; $best = $v; break }
            if ($null -ne $v.Fan -or $null -ne $v.Fan2) { $zero = $true }
        }
    }
    if (-not $best) { $M.Fails++; return $out }
    $M.Fails = 0
    $M.Silent = -not $M.Active -and $zero
    if ($M.Active) { $out.Fan = $best.Fan; $out.Fan2 = $best.Fan2 }
    if ($best.T.Count) {
        $c = @($best.T.Keys | Where-Object { $_ -match '^CPU' })
        if ($c.Count) { $out.CpuC = $best.T[$c[0]] }
        if ($minute) { $out.T = $best.T; $M.TempsAt = $now }
    }
    if ($sw.ElapsedMilliseconds -gt 800) { $M.Slow++; if ($M.Slow -ge 3) { $M.EverySec = 60 } } elseif (-not $M.EverySec) { $M.Slow = 0 }
    $out
}

# $FanSeen: the maker's source that gave a turning fan in an earlier run.
function Initialize-Lhm([string]$LibDir, [string]$FanSeen = '') {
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
    New-LhmState $prod @{
        Computer = $c
        Cpu      = @($c.Hardware | Where-Object { [string]$_.HardwareType -eq 'Cpu' })
        PawnIo   = $pawn
        ThinkPad = $isTp
        EcType   = $ecType
        Version  = $asm.GetName().Version.ToString()
        Maker    = $(if (-not $isTp) { Initialize-MakerSensors ([string]$prod.Vendor) (Get-ProductText $prod) $FanSeen } else { $null })
    }
}
# "HP HP ProBook 450 G8", "LENOVO Legion 5 16IRX9 83DG": Lenovo keeps the name in Version and the type in Name.
function Get-ProductText($Prod) { ('{0} {1} {2}' -f $Prod.Vendor, $(if ([string]$Prod.Vendor -match 'LENOVO') { $Prod.Version } else { '' }), $Prod.Name).Trim() -replace '\s+', ' ' }
function New-LhmState($Prod, [hashtable]$Set) {
    $s = [ordered]@{ Computer = $null; Cpu = @(); PawnIo = $false; ThinkPad = $false; Model = (Get-ProductText $Prod); EcType = $null
        EcFails = 0; EcxFails = 0         # EcxFails, EcxAt: the once-a-minute read of all EC temperature sensors
        EcxAt = [datetime]::MinValue; Version = ''; Maker = $null; TjMax = $null }
    foreach ($k in $Set.Keys) { $s[$k] = $Set[$k] }
    [pscustomobject]$s
}
# Only the maker's interface, without LibreHardwareMonitor and its driver (the one-off check on a laptop where the
# sensors are not installed). $null on a ThinkPad; Maker.Sources is empty when it answers nothing, Maker.Notes say why.
function Initialize-MakerOnly {
    $prod = Get-CimInstance Win32_ComputerSystemProduct -ErrorAction SilentlyContinue
    if (([string]$prod.Vendor -match 'LENOVO') -and ([string]$prod.Version -match 'ThinkPad')) { return $null }
    New-LhmState $prod @{ Maker = (Initialize-MakerSensors ([string]$prod.Vendor) (Get-ProductText $prod)) }
}

# One reading. Every value may be $null (sensor not there, driver missing, EC busy).
function Read-LhmSample($L) {
    $r = @{ CpuC = $null; PkgW = $null; CpuMHz = $null; FanRpm = $null; Fan2Rpm = $null; EcC = $null; Limits = '' }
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
    # The limit the chip itself reports (Intel): a core's temperature plus its distance to that limit.
    if ($null -eq $L.TjMax) {
        foreach ($k in @($temps.Keys)) {
            if ($k -match '^(.+) Distance to TjMax$' -and $temps.ContainsKey($Matches[1])) {
                $t = [math]::Round($temps[$k] + $temps[$Matches[1]])
                if ($t -ge 80 -and $t -le 120) { $L.TjMax = [int]$t; break }
            }
        }
    }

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
        if ($L.Maker) {
            $mk = Read-MakerSample $L.Maker ($null -eq $r.CpuC)
            $r.FanRpm = $mk.Fan; $r.Fan2Rpm = $mk.Fan2
            if ($null -ne $mk.Fan) { $r.All['Fan 1, rpm'] = $mk.Fan }
            if ($null -ne $mk.Fan2) { $r.All['Fan 2, rpm'] = $mk.Fan2 }
            if ($null -eq $r.CpuC -and $null -ne $mk.CpuC) { $r.CpuC = $mk.CpuC }   # no driver or an unknown CPU: the firmware's own figure
            if ($mk.T) {
                foreach ($k in $mk.T.Keys) { $r.All[('{0} ({1})' -f $k, $L.Maker.Key)] = $mk.T[$k] }
                $r.EcTemps = (@($mk.T.Keys | ForEach-Object { '{0}={1}' -f ($_ -replace '[;=,]', ' '), $mk.T[$_].ToString([Globalization.CultureInfo]::InvariantCulture) }) -join ';')
            }
        }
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
    # What answers depends on the board and its BIOS, not on the name of the model. No serial numbers.
    $b = Get-ItemProperty -LiteralPath 'HKLM:\HARDWARE\DESCRIPTION\System\BIOS' -ErrorAction SilentlyContinue
    $o.Add(('board: {0}; BIOS: {1} ({2})' -f $b.BaseBoardProduct, $b.BIOSVersion, $b.BIOSReleaseDate))
    if ($L.Maker) {
        $o.Add(('[maker''s interface] {0}' -f $(if ($L.Maker.Key) { $L.Maker.Key } else { 'not a brand this program knows' })))
        foreach ($x in $L.Maker.Notes) { $o.Add('  ' + $x) }
    }
    foreach ($hw in $L.Cpu) {
        try { $hw.Update() } catch { }
        $o.Add(('[{0}] {1}' -f $hw.HardwareType, $hw.Name))
        foreach ($s in $hw.Sensors) { $o.Add(('  {0,-12} {1,-32} {2}' -f $s.SensorType, $s.Name, $(if ($null -ne $s.Value) { ([double]$s.Value).ToString('0.##', [Globalization.CultureInfo]::InvariantCulture) } else { '-' }))) }
    }
    $o
}

function Close-Lhm($L) { try { $L.Computer.Close() } catch { } }
