#requires -Version 5.1
# Different makes of laptops, on fake answers of their firmware (there is no HP, Asus or Acer to try on here):
#   lhm.ps1     the maker's interface: Lenovo Legion, HP business, HP Omen, Asus, Acer. Which source is believed, what
#               a constant 0 means, that nothing but reading calls gets through.
#   mailer.ps1  links and advice for a brand, the CPU's temperature limit, its year, Windows 10.
#   monitor.ps1 a whole daily report of a laptop that is not a ThinkPad, from files written here.
# The Legion's numbers are real ones (Legion 5 16IRX9, 2026-12-22): GetFeatureValue gives 3600 and 3900 rpm, while
# its LENOVO_GAMEZONE_DATA answers 0 rpm all the time.
$ErrorActionPreference = 'Stop'
$Root = Split-Path -Parent $PSScriptRoot
. (Join-Path $Root 'mailer.ps1')

$fail = 0
function Check([string]$Name, [bool]$Ok, [string]$Got = '') {
    if ($Ok) { Write-Host "ok   $Name" } else { Write-Host "FAIL $Name  $Got" -ForegroundColor Red; $script:fail++ }
}

$lhmText = [IO.File]::ReadAllText((Join-Path $Root 'lhm.ps1'))
$lhmAst = [Management.Automation.Language.Parser]::ParseInput($lhmText, [ref]$null, [ref]$null)
foreach ($fd in $lhmAst.FindAll({ param($a) $a -is [Management.Automation.Language.FunctionDefinitionAst] }, $false)) { . ([scriptblock]::Create($fd.Extent.Text)) }

# ---------------------------------------------------------------- a fake firmware
# $Fw: class name -> object with methods (typed parameters, as a real class declares them) and answers.
$Fw = @{}; $Acpi = $null; $Calls = New-Object Collections.Generic.List[string]
function New-P([string]$Name, [string]$Type, [string]$Dir) { [pscustomobject]@{ Name = $Name; CimType = $Type; Qualifiers = @([pscustomobject]@{ Name = $Dir }) } }
function New-FwClass([hashtable]$Methods, [scriptblock]$Answer) {
    $list = @($Methods.Keys | ForEach-Object { [pscustomobject]@{ Name = $_; Parameters = $Methods[$_] } })
    [pscustomobject]@{ CimClass = [pscustomobject]@{ CimClassMethods = $list }; Answer = $Answer }
}
function Get-MakerObject([string]$Class, [string]$Ns = 'root\wmi') { if ($Fw.ContainsKey($Class)) { $Fw[$Class] } else { throw 'Invalid class' } }
function Get-AsusStatus([uint32]$Id) { $Calls.Add('ATKACPI'); if ($Acpi) { & $Acpi $Id } else { -1 } }
function Invoke-CimMethod {
    [CmdletBinding()] param($InputObject, [string]$MethodName, $Arguments, [int]$OperationTimeoutSec)
    $Calls.Add($MethodName)
    & $InputObject.Answer $MethodName $Arguments
}
$Fan = @{ A = 3600; B = 3900; C = 88 }   # what the fake laptop's fans and CPU do now

# ---- Lenovo Legion
$data = @(New-P 'Data' 'UInt32' 'out')
$Fw['LENOVO_OTHER_METHOD'] = New-FwClass @{ GetFeatureValue = @((New-P 'IDs' 'UInt32' 'in'), (New-P 'value' 'UInt32' 'out')); SetFeatureValue = @(, (New-P 'IDs' 'UInt32' 'in')) } {
    param($m, $a) if ($a.IDs -isnot [uint32]) { throw 'type' }
    [pscustomobject]@{ value = [uint32]$(switch ($a.IDs) { 0x04030001 { $Fan.A } 0x04030002 { $Fan.B } 0x05040000 { $Fan.C } 0x05050000 { 49 } }) }
}
$Fw['LENOVO_GAMEZONE_DATA'] = New-FwClass @{ GetFan1Speed = $data; GetFan2Speed = $data; GetCPUTemp = $data; GetGPUTemp = $data } { param($m, $a) [pscustomobject]@{ Data = [uint32]$(switch ($m) { 'GetCPUTemp' { 94 } 'GetGPUTemp' { 49 } default { 0 } }) } }
$m = Initialize-MakerSensors 'LENOVO' 'LENOVO Legion 5 16IRX9 83DG'
Check 'Legion: both sources found, the missing class noted' ($m.Sources.Count -eq 2 -and ($m.Notes -join '|') -match 'lenovo-feature: fan 3600, fan 2 3900, CPU 88 C, GPU 49 C' -and ($m.Notes -join '|') -match 'lenovo-fan: Invalid class') ($m.Notes -join ' | ')
$s = Read-MakerSample $m $false
Check 'Legion: the source with a turning fan is taken' ($m.Active.Kind -eq 'lenovo-feature' -and $s.Fan -eq 3600 -and $s.Fan2 -eq 3900 -and $s.T['CPU'] -eq 88) ($s | Out-String)
$Calls.Clear(); $s = Read-MakerSample $m $false
Check 'Legion: afterwards only that source, temperatures once a minute' ($Calls.Count -eq 2 -and $null -eq $s.T -and $s.Fan -eq 3600) ($Calls -join ',')
$Fan.A = 0; $Fan.B = 0
$s = Read-MakerSample $m $false
Check 'a source that has shown a turning fan: its 0 is a standing fan' ($s.Fan -eq 0 -and $s.Fan2 -eq 0 -and -not $m.Silent) ($s | Out-String)

$m = Initialize-MakerSensors 'LENOVO' 'LENOVO Legion 5'
$s = Read-MakerSample $m $true
Check 'only zeros so far: no fan speed, marked silent, the CPU temperature still there' ($null -eq $s.Fan -and $m.Silent -and $s.CpuC -eq 88) ($s | Out-String)
$Fan.A = 2100
$s = Read-MakerSample $m $false
Check 'the fan starts: believed from now on' ($s.Fan -eq 2100 -and -not $m.Silent -and $m.Active.Kind -eq 'lenovo-feature') ($s | Out-String)
$Fan.A = 0
$m = Initialize-MakerSensors 'LENOVO' 'LENOVO Legion 5' 'lenovo-feature'
$s = Read-MakerSample $m $false
Check 'known from an earlier run: 0 believed at once' ($s.Fan -eq 0 -and -not $m.Silent) ($s | Out-String)
$Calls.Clear(); $m = Initialize-MakerSensors 'LENOVO' 'LENOVO Legion 5'
Check 'no Fn+Q mode in this firmware: nothing is said about it' ($null -eq $m.Mode -and ($m.Notes -join '|') -notmatch 'mode') ($m.Notes -join ' | ')
$keep = $Fw['LENOVO_GAMEZONE_DATA']
$Fw['LENOVO_GAMEZONE_DATA'] = New-FwClass @{ GetSmartFanMode = $data } { param($m, $a) [pscustomobject]@{ Data = [uint32]1 } }
$m = Initialize-MakerSensors 'LENOVO' 'LENOVO Legion 5'
Check 'the Fn+Q mode is read' ($m.Mode -eq 1 -and ($m.Notes -join '|') -match 'mode \(Fn\+Q\): 1') ($m.Notes -join ' | ')
$Fw['LENOVO_GAMEZONE_DATA'] = $keep
# a 2021 Legion: only the older class, and its output goes by another name
$other = $Fw['LENOVO_OTHER_METHOD']; $Fw.Remove('LENOVO_OTHER_METHOD')
$Fw['LENOVO_FAN_METHOD'] = New-FwClass @{ Fan_GetCurrentFanSpeed = @((New-P 'FanID' 'UInt8' 'in'), (New-P 'Speed' 'SInt32' 'out')) } { param($m, $a) if ($a.FanID -isnot [byte]) { throw 'type' }; [pscustomobject]@{ Speed = 2300 + 100 * $a.FanID; ReturnValue = $true } }
$m = Initialize-MakerSensors 'LENOVO' 'LENOVO Legion R9000K 2021H'
$s = Read-MakerSample $m $false
Check 'Legion of 2021: LENOVO_FAN_METHOD, whatever its output is called' ($m.Active.Kind -eq 'lenovo-fan' -and $s.Fan -eq 2300 -and $s.Fan2 -eq 2400) (($s | Out-String) + ($m.Notes -join ' | '))
$Fw.Remove('LENOVO_FAN_METHOD'); $Fw['LENOVO_OTHER_METHOD'] = $other
$m = Initialize-MakerSensors 'LENOVO' 'LENOVO Legion 5' 'lenovo-feature'
$Fw['LENOVO_OTHER_METHOD'].Answer = { throw 'gone' }
1..12 | ForEach-Object { $s = Read-MakerSample $m $false }
$Calls.Clear(); $s = Read-MakerSample $m $false
Check 'ten failures in a row: no more questions' ($Calls.Count -eq 0 -and $null -eq $s.Fan) ($Calls -join ',')

# ---- nothing but reading
$why = ''; try { [void](Invoke-MakerMethod $Fw['LENOVO_OTHER_METHOD'] 'SetFeatureValue' @{ IDs = 1 }) } catch { $why = $_.Exception.Message }
Check 'a setting method is refused' ($why -match 'not a reading method') $why
$why = ''; try { [void](Invoke-HpBios $null 0x2E ([byte[]](0, 0)) 4) } catch { $why = $_.Exception.Message }
Check 'an HP query other than the fan speeds is refused' ($why -match 'only the fan speed') $why
Check 'lhm.ps1 names no setting method' ($lhmText -notmatch "'(Set|Fan_Set)[A-Z_]\w+'|0x53564544|DEVS\b") 'Set... found'

# ---- HP business: numeric sensors
$Fw = @{}
$hp = { param($n, $t, $u, $mod, $v, $st = 2) [pscustomobject]@{ Name = $n; SensorType = $t; BaseUnits = $u; UnitModifier = $mod; CurrentReading = $v; OperationalStatus = $st } }
$Fw['HPBIOS_BIOSNumericSensor'] = @((& $hp 'Rear Chassis Fan' 12 19 0 2900), (& $hp 'CPU Fan Speed' 12 19 0 3200), (& $hp 'CPU Temperature' 2 2 0 71), (& $hp 'Chassis Temperature' 2 3 0 104), (& $hp 'Battery' 2 2 -1 312), (& $hp 'Dead' 2 2 0 200 12))
$m = Initialize-MakerSensors 'HP' 'HP HP ProBook 450 G8'
$s = Read-MakerSample $m $true
Check 'HP business: the CPU fan first, units converted, a dead sensor left out' ($s.Fan -eq 3200 -and $s.Fan2 -eq 2900 -and $s.CpuC -eq 71 -and $s.T['Chassis Temperature'] -eq 40 -and $s.T['Battery'] -eq 31.2 -and -not $s.T.Contains('Dead')) (($s | Out-String) + ($s.T | Out-String))

$Fw['HP_BIOSNumericSensor'] = @((& $hp 'CPU Fan' 12 19 0 0), (& $hp 'GPU Fan' 12 19 0 0), (& $hp 'CPU Temperature' 2 2 0 64)); $Fw.Remove('HPBIOS_BIOSNumericSensor')
$m = Initialize-MakerSensors 'HP' 'HP HP ZBook Power G9'
$s = Read-MakerSample $m $true
Check 'HP business under the other class name; fans that only say 0 are not believed' ($s.CpuC -eq 64 -and $null -eq $s.Fan -and $m.Silent) (($s | Out-String) + ($m.Notes -join ' | '))
$Fw = @{}
$m = Initialize-MakerSensors 'HP' 'HP HP 250 G7'
Check 'HP without any of it: said why' ($m.Sources.Count -eq 0 -and ($m.Notes -join '|') -match 'hp-sensors: no BIOS sensors') ($m.Notes -join ' | ')
$st = New-LhmState ([pscustomobject]@{ Vendor = 'HP'; Name = 'HP 250 G7'; Version = '' }) @{ Maker = $m }
$t = (Get-LhmInventory $st) -join '|'
Check 'the file for the archive: the board, its BIOS and every answer, also with nothing found' ($t -match 'board: .*; BIOS: ' -and $t -match 'hp-sensors: no BIOS sensors' -and $t -match 'hp-bios-11: ') $t

# ---- HP Omen / Victus and others: BIOS queries
$Fw = @{}; $HpRc = 0
$Fw['hpqBIntM'] = [pscustomobject]@{ Answer = {
        param($m, $a) $q = $a.InData
        if ([string]$q.CimClass.CimClassName -ne 'hpqBDataIn' -and [string]$q.CimSystemProperties.ClassName -ne 'hpqBDataIn') { throw 'class' }
        $d = New-Object byte[] 128
        if ($q.CommandType -eq 0x11) { $r = $(if ($q.hpqBData[0] -eq 0) { 4096 + 256 } else { 2560 }); $d[2] = [byte][math]::Floor($r / 256); $d[3] = [byte]($r % 256) }
        elseif ($q.CommandType -eq 0x2D) { $d[0] = 45; $d[1] = 47 }
        [pscustomobject]@{ OutData = [pscustomobject]@{ rwReturnCode = $(if ($q.CommandType -eq 0x11) { $HpRc } else { 0 }); Data = $d } }
    } }
$m = Initialize-MakerSensors 'HP' 'HP HP Pavilion 15'
$s = Read-MakerSample $m $false
Check 'HP, query 0x11: high byte first' ($s.Fan -eq 4352 -and $s.Fan2 -eq 2560 -and $m.Active.Kind -eq 'hp-bios-11') (($s | Out-String) + ($m.Notes -join ' | '))
Check 'HP: 0x2D is not asked on other models' (($m.Notes -join '|') -notmatch 'hp-bios-2d') ($m.Notes -join ' | ')
$m = Initialize-MakerSensors 'HP' 'HP OMEN by HP Laptop 17'
$s = Read-MakerSample $m $false
Check 'HP Omen answering both queries: 0x2D goes first' ($m.Active.Kind -eq 'hp-bios-2d' -and $s.Fan -eq 4500) (($s | Out-String) + ($m.Notes -join ' | '))
$HpRc = 4
$m = Initialize-MakerSensors 'HP' 'HP OMEN by HP Laptop 16'
$s = Read-MakerSample $m $false
Check 'HP Omen: 0x11 refused by the BIOS, 0x2D gives hundreds of rpm' ($s.Fan -eq 4500 -and $s.Fan2 -eq 4700 -and ($m.Notes -join '|') -match 'hp-bios-11: the BIOS answered with code 4') (($s | Out-String) + ($m.Notes -join ' | '))

# ---- Asus
$Fw = @{}
$Acpi = { param($id) switch ($id) { 0x00110013 { 0x1002BL } 0x00110014 { 0L } default { -1 } } }
$m = Initialize-MakerSensors 'ASUSTeK COMPUTER INC.' 'ASUSTeK COMPUTER INC. VivoBook 15'
$s = Read-MakerSample $m $false
Check 'Asus through its driver: hundreds of rpm; a zero without the presence bit is no fan' ($s.Fan -eq 4300 -and $null -eq $s.Fan2) (($s | Out-String) + ($m.Notes -join ' | '))
$Acpi = $null
$Fw['AsusAtkWmi_WMNB'] = New-FwClass @{ DSTS = @((New-P 'Device_ID' 'UInt32' 'in'), (New-P 'device_status' 'UInt32' 'out')) } { param($m, $a) [pscustomobject]@{ device_status = [uint32]$(if ($a.Device_ID -eq 0x00110013) { 0x10019 } else { 0x1001B }) } }
$m = Initialize-MakerSensors 'ASUSTeK COMPUTER INC.' 'ROG Strix G15'
$s = Read-MakerSample $m $false
Check 'Asus through WMI when the driver does not answer' ($s.Fan -eq 2500 -and $s.Fan2 -eq 2700 -and ($m.Notes -join '|') -match 'asus-acpi: no answer.*driver: not found') (($s | Out-String) + ($m.Notes -join ' | '))
Check 'Asus: unsupported and absurd readings' ($null -eq (ConvertFrom-AsusFan 0) -and $null -eq (ConvertFrom-AsusFan 0xFFFE) -and (ConvertFrom-AsusFan 0x10000) -eq 0)

# ---- Acer
$Fw = @{}
$Fw['AcerGamingFunction'] = New-FwClass @{ GetGamingSysInfo = @((New-P 'gmInput' 'UInt32' 'in'), (New-P 'gmOutput' 'UInt64' 'out')) } {
    param($m, $a) [pscustomobject]@{ gmOutput = [uint64]$(switch ($a.gmInput) { 0x0201 { 3500 * 256 } 0x0601 { 1 } 0x0101 { 83 * 256 } 0x0A01 { 60 * 256 } default { 0xE1 } }) }
}
$m = Initialize-MakerSensors 'Acer' 'Acer Nitro AN515-58'
$s = Read-MakerSample $m $true
Check 'Acer: status byte 0 = a reading, anything else = none' ($s.Fan -eq 3500 -and $null -eq $s.Fan2 -and $s.CpuC -eq 83 -and $s.T['GPU'] -eq 60 -and -not $s.T.Contains('System')) (($s | Out-String) + ($m.Notes -join ' | '))
$Fw = @{}
$m = Initialize-MakerSensors 'Acer' 'Acer Aspire A315'
$s = Read-MakerSample $m $true
Check 'a model without the interface: nothing, and it is said why' ($m.Sources.Count -eq 0 -and $null -eq $s.Fan -and ($m.Notes -join '|') -match 'acer-gaming: Invalid class') ($m.Notes -join ' | ')
Check 'another brand: not asked at all' ((Initialize-MakerSensors 'Dell Inc.' 'Latitude 5400').Notes.Count -eq 0)

# ---- the same brands in the logger and in the reports
$vend = 'LENOVO', 'HP', 'Hewlett-Packard', 'ASUSTeK COMPUTER INC.', 'ASUS', 'Acer', 'Dell Inc.', 'HPE', 'Micro-Star International Co., Ltd.', ''
$bad = @($vend | Where-Object { (Get-MakerKey $_) -ne (Get-LaptopKey $_) })
Check 'brands told alike in lhm.ps1 and mailer.ps1' (-not $bad.Count -and (Get-LaptopKey 'HPE') -eq '' -and (Get-LaptopKey 'Hewlett-Packard') -eq 'hp') ($bad -join ',')

# ---------------------------------------------------------------- advice for the brand
$id = { param($v, $n, $ver = '') @{ Vendor = $v; Name = $n; Version = $ver; Bios = 'X.10'; BiosDate = [datetime]'2020-03-01' } }
$h = Get-LaptopHelp (& $id 'LENOVO' '20UHCTO1WW' 'ThinkPad T14s Gen 1')
Check 'T14s Gen 1 AMD: its own driver and BIOS pages' ($h.Drivers -match '20uh-20uj/downloads$' -and $h.Bios -match 'ds544980$' -and $h.Test -match 'F10') ($h | Out-String)
$h = Get-LaptopHelp (& $id 'LENOVO' '83DG' 'Legion 5 16IRX9')
Check 'other Lenovo: the page of its machine type' ($h.Drivers -eq 'https://pcsupport.lenovo.com/us/en/products/83DG' -and $h.Modes -match 'Fn\+Q') ($h | Out-String)
Check 'Lenovo with an odd name: the general page' ((Get-LaptopHelp (& $id 'LENOVO' 'INVALID')).Drivers -eq 'https://pcsupport.lenovo.com/us/en')
foreach ($x in @(@('HP', 'HP ProBook 450 G5', 'support\.hp\.com', 'Esc.*F2'), @('ASUSTeK COMPUTER INC.', 'VivoBook_ASUSLaptop X512', 'www\.asus\.com', 'MyASUS'), @('Acer', 'Aspire A515-54', 'www\.acer\.com', 'Acer Care Center'))) {
    $h = Get-LaptopHelp (& $id $x[0] $x[1])
    $t = (Get-LaptopLines (& $id $x[0] $x[1]) 'Intel(R) Core(TM) i5-8250U CPU @ 1.60GHz' '10' ([datetime]'2026-12-22')) -join "`n"
    Check ('{0}: links, built-in test, modes' -f $h.Brand) ($h.Drivers -match ('^https://' + $x[2]) -and $h.Test -match $x[3] -and $h.Modes -and $t -match 'Режими, які сповільнюють') ($h | Out-String)
    Check ('{0}: age, BIOS, Windows 10; nothing about Lenovo' -f $h.Brand) ($t -match 'з 2017 року, тож ноутбуку може бути до 9 років' -and $t -match 'BIOS: X\.10 від 01\.03\.2020\. Йому 6 років' -and $t -match 'Windows 10: звичайна підтримка' -and $t -notmatch 'Lenovo|ThinkPad') $t
}
$t = (Get-LaptopLines @{ Vendor = 'Dell Inc.'; Name = 'Latitude'; Version = ''; Bios = '1'; BiosDate = [datetime]'2026-01-01' } 'Intel(R) Core(TM) Ultra 7 258V' '11' ([datetime]'2026-12-22')) -join "`n"
Check 'another brand, new laptop: only what is true for it' ($t -match 'офіційного сайту виробника \(Dell Inc\.\)' -and $t -notmatch 'Вік|Йому|Windows 10') $t
$t = Get-LaptopLines @{ Vendor = 'Microsoft Corporation'; Name = 'Virtual Machine'; Version = ''; Bios = 'x'; BiosDate = $null } 'AMD EPYC' ''
Check 'a virtual machine: nothing' (@($t).Count -eq 0) ($t -join ' ')

# ---- CPU year and temperature limit
$years = [ordered]@{ 'Intel(R) Core(TM) i5-8250U CPU @ 1.60GHz' = 2017; 'Intel(R) Core(TM) i5-8265U CPU' = 2018; 'Intel(R) Core(TM) i7-10510U CPU' = 2019; 'Intel(R) Core(TM) i5-1035G1 CPU' = 2019; '11th Gen Intel(R) Core(TM) i5-1135G7' = 2020; '12th Gen Intel(R) Core(TM) i5-1235U' = 2022
    '13th Gen Intel(R) Core(TM) i7-13700H' = 2023; 'Intel(R) Core(TM) i7-14650HX' = 2024; 'Intel(R) Core(TM) Ultra 7 155H' = 2023; 'Intel(R) N100' = 2023; 'Intel(R) Celeron(R) N4020 CPU' = 2019; 'Intel(R) Celeron(R) N4000 CPU @ 1.10GHz' = 2017; 'Intel(R) Celeron(R) N5100' = 2021
    'AMD Ryzen 5 PRO 4650U with Radeon Graphics' = 2020; 'AMD Ryzen 5 3500U with Radeon Vega Mobile Gfx' = 2019; 'AMD Ryzen 7 7840HS w/ Radeon 780M' = 2023; 'AMD Ryzen AI 9 HX 370' = 2024; 'AMD EPYC 7763' = $null
    'AMD Ryzen 5 2500U with Radeon Vega Mobile Gfx' = 2017; 'AMD Ryzen 3 2200U' = 2018; 'AMD Athlon 300U with Radeon Vega Mobile Gfx' = 2019; 'AMD Athlon Silver 3050U' = 2020; 'AMD Ryzen 7 260 w/ Radeon 780M' = 2025; 'AMD A9-9425 RADEON R5' = $null }
$bad = @($years.Keys | Where-Object { (Get-CpuYear $_) -ne $years[$_] } | ForEach-Object { '{0} -> {1}' -f $_, (Get-CpuYear $_) })
Check 'CPU years' (-not $bad.Count) ($bad -join '; ')
$l = Get-CpuLimits 'AMD Ryzen 5 PRO 4650U with Radeon Graphics' $null
Check 'Ryzen 4000: 95 / 90 °C as before' ($l.Max -eq 95 -and $l.Hot -eq 95 -and $l.Warm -eq 90) ($l | Out-String)
$l = Get-CpuLimits 'AMD Ryzen 7 7840HS w/ Radeon 780M'; $l2 = Get-CpuLimits 'AMD Ryzen 5 7530U with Radeon Graphics'
Check 'Ryzen 7040: 100 °C; the 7030 (an older core) 95 °C' ($l.Max -eq 100 -and $l.Hot -eq 97 -and $l2.Max -eq 95) ($l | Out-String)
$l = Get-CpuLimits 'Intel(R) Core(TM) i5-8250U CPU @ 1.60GHz'; $l2 = Get-CpuLimits 'Intel(R) Core(TM) i5-8250U CPU @ 1.60GHz' 90
Check 'Intel: 100 °C, or what the chip itself reported' ($l.Max -eq 100 -and $l.Hot -eq 97 -and $l.Warm -eq 92 -and $l2.Max -eq 90 -and $l2.Hot -eq 87) ($l2 | Out-String)
$l = Get-CpuLimits 'Intel(R) Core(TM) Ultra 7 155H'
Check 'Core Ultra H: 110 °C, called hot from 105' ($l.Max -eq 110 -and $l.Hot -eq 105) ($l | Out-String)
$lims = [ordered]@{ 'Intel(R) Celeron(R) N4000 CPU @ 1.10GHz' = 105; 'Intel(R) Pentium(R) Silver N5030' = 105; 'Intel(R) N100' = 105; 'Intel(R) Core(TM) i3-N305' = 105; 'Intel(R) Celeron(R) CPU 3867U' = 100; '11th Gen Intel(R) Core(TM) i5-1135G7' = 100
    'AMD Ryzen 7 260 w/ Radeon 780M' = 100; 'AMD Ryzen 7 PRO 250' = 100; 'AMD Ryzen 5 2500U with Radeon Vega Mobile Gfx' = 95; 'AMD Ryzen 7 5800H' = 95; 'AMD Ryzen 7 7745HX' = 100; 'AMD A9-9425 RADEON R5, 5 COMPUTE CORES 2C+3G' = 90 }
$bad = @($lims.Keys | Where-Object { (Get-CpuLimits $_).Max -ne $lims[$_] } | ForEach-Object { '{0} -> {1}' -f $_, (Get-CpuLimits $_).Max })
Check 'the limit by the name of the CPU' (-not $bad.Count -and (Get-CpuLimits 'AMD A9-9425').Hot -eq 87 -and (Get-CpuLimits 'Intel(R) N100').Hot -eq 102) ($bad -join '; ')
Check 'Windows 10 older than 1809: said so, newer ones not' ((Get-OldWindowsText 17134) -match '17134.*1809' -and (Get-OldWindowsText 17763) -eq '' -and (Get-OldWindowsText 26200) -eq '')
Check 'a nonsense limit is not taken' ((Get-CpuLimits 'Intel(R) Core(TM) i5-8250U' 7).Max -eq 100)

# ---------------------------------------------------------------- a whole daily report from files: not a ThinkPad
$base = Join-Path ([IO.Path]::GetTempPath()) ('hd-laptops-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
New-Item -ItemType Directory -Path (Join-Path $base 'data') -Force | Out-Null
try {
    $bom = New-Object Text.UTF8Encoding $true; $inv = [Globalization.CultureInfo]::InvariantCulture
    $byDay = @{}; $smp = @{}
    $t0 = (Get-Date).AddMinutes(-30)
    for ($i = 0; $i -lt 120; $i++) {
        $t = $t0.AddSeconds(10 * $i); $d = $t.ToString('yyyy-MM-dd', $inv)
        if (-not $byDay[$d]) { $byDay[$d] = New-Object Collections.Generic.List[string]; $byDay[$d].Add('Time,CpuC,PkgW,CpuMHz,FanRpm,EcC,Limits,CoreMaxC,CoreMinC,CoreAvgC,EcTemps,Fan2Rpm') }
        if (-not $smp[$d]) { $smp[$d] = New-Object Collections.Generic.List[string]; $smp[$d].Add('Time,CpuPct,FreqMHz,PerfPct,ZoneC,PkgW,SsdC,MemFreeMB') }
        $smp[$d].Add(('{0},40,3800,160,60,45,50,8000' -f $t.ToString('yyyy-MM-dd HH:mm:ss', $inv)))
        $byDay[$d].Add(('{0},{1},45,3800,{2},,,,,,{3},{4}' -f $t.ToString('yyyy-MM-dd HH:mm:ss', $inv), $(if ($i -lt 30) { 98 } else { 75 }), (3000 + 10 * $i), $(if ($i % 6 -eq 0) { 'CPU=94;GPU=61' }), 2500))
    }
    foreach ($d in $byDay.Keys) { [IO.File]::WriteAllText((Join-Path $base "data\sensors-$d.csv"), ($byDay[$d] -join "`r`n") + "`r`n", $bom) }
    foreach ($d in $smp.Keys) { [IO.File]::WriteAllText((Join-Path $base "data\samples-$d.csv"), ($smp[$d] -join "`r`n") + "`r`n", $bom) }
    [IO.File]::WriteAllText((Join-Path $base 'config.json'), '{"mailTo":"","weeklyTest":false,"autoUpdate":false}')
    [IO.File]::WriteAllText((Join-Path $base 'sensors-state.json'), '{"cpuC":75,"fanRpm":4000,"thinkPad":false,"maker":"lenovo","fanSource":"lenovo-feature","tjMax":100}')
    [IO.File]::WriteAllText((Join-Path $base 'state.json'), ('{{"lastReport":"{0}"}}' -f $t0.AddMinutes(-1).ToString('yyyy-MM-dd HH:mm:ss', $inv)))
    $o = & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $Root 'monitor.ps1') -BaseDir $base -ReportNow -NoUpdate 2>&1 | Out-String
    $sum = Get-ChildItem -LiteralPath $base -Recurse -Filter '*.zip' | Select-Object -First 1
    $txt = ''
    if ($sum) {
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $za = [IO.Compression.ZipFile]::OpenRead($sum.FullName)
        try { $en = $za.Entries | Where-Object { $_.FullName -eq 'summary.txt' }; $rd = New-Object IO.StreamReader($en.Open(), [Text.Encoding]::UTF8); $txt = $rd.ReadToEnd(); $rd.Dispose() } finally { $za.Dispose() }
    }
    Check 'the report was made' ($txt.Length -gt 500) ($o + ' ' + (Get-Content -LiteralPath (Join-Path $base 'monitor.log') -Tail 8 -ErrorAction SilentlyContinue | Out-String))
    $isAmd = [string](Get-CimInstance Win32_Processor | Select-Object -First 1).Name -match 'AMD'
    Write-Host (($txt -split "`r?`n" | Select-String -Pattern 'Процесор|ентилятор|Датчики|КОРИСНЕ|Вік|BIOS|Режими' | ForEach-Object { '     ' + $_.Line }) -join "`n")
    Check 'both fans' ($txt -match 'Вентилятор: від 3\s?000 до 4\s?190 об/хв.*Другий вентилятор \(зазвичай відеокарти\): від 2\s?500 до 2\s?500 об/хв') $txt
    Check 'the maker''s temperatures by name, no EC addresses' ($txt -match 'Датчики самого ноутбука \([^)]*\), найвищі за період: CPU 94 °C, GPU 61 °C' -and $txt -notmatch '0xCPU|контролера ThinkPad') $txt
    $lim = if ($isAmd) { '95' } else { '100' }
    Check 'the limit of this CPU in the verdict' ($txt -match 'Процесор нагрівався до 98 °C' -and $txt -match "Біля $lim °C цей процесор сам скидає частоту") $txt
} finally { Remove-Item -LiteralPath $base -Recurse -Force -ErrorAction SilentlyContinue }

if ($fail) { Write-Host "$fail check(s) failed" -ForegroundColor Red; exit 1 }
'laptop makes: all checks passed'
