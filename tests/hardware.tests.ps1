#requires -Version 5.1
# Hardware errors (WHEA-Logger), battery wear and devices with an error: decoding in mailer.ps1, and the urgent letter
# and report sections of monitor.ps1 (its functions are taken out of the script by its syntax tree). The WHEA events
# are made up from the field names and value tables of the provider's manifest in Windows 11.
$ErrorActionPreference = 'Stop'
$Root = Split-Path -Parent $PSScriptRoot
. (Join-Path $Root 'mailer.ps1')

$fail = 0
function Check([string]$Name, [bool]$Ok, [string]$Got = '') {
    if ($Ok) { Write-Host "ok   $Name" } else { Write-Host "FAIL $Name  $Got" -ForegroundColor Red; $script:fail++ }
}
function New-Whea([int]$Id, [datetime]$Time, $Fields = @{}, [int]$Level = 3) {
    $data = -join @($Fields.GetEnumerator() | ForEach-Object { '<Data Name="{0}">{1}</Data>' -f $_.Key, [Security.SecurityElement]::Escape([string]$_.Value) })
    $xml = '<Event xmlns="http://schemas.microsoft.com/win/2004/08/events/event"><System><EventID>{0}</EventID></System><EventData>{1}</EventData></Event>' -f $Id, $data
    $o = [pscustomobject]@{ Id = $Id; TimeCreated = $Time; ProviderName = 'Microsoft-Windows-WHEA-Logger'; Level = $Level }
    $o | Add-Member -MemberType ScriptMethod -Name ToXml -Value ([scriptblock]::Create("'" + $xml.Replace("'", "''") + "'"))
    $o
}

$ast = [Management.Automation.Language.Parser]::ParseFile((Join-Path $Root 'monitor.ps1'), [ref]$null, [ref]$null)
foreach ($n in 'Get-Num', 'F', 'ConvertTo-Time', 'Format-Time', 'ConvertTo-CsvField', 'Add-DataLines', 'Import-Period', 'Test-AlertAllowed',
    'Test-WheaAlert', 'Save-DeviceProblems', 'Save-BatteryHealth', 'Get-BatterySection', 'Get-DeviceSection') {
    $fd = $ast.FindAll({ param($a) $a -is [Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq $n }, $true) | Select-Object -First 1
    if (-not $fd) { throw "monitor.ps1 has no function $n" }
    . ([scriptblock]::Create($fd.Extent.Text))
}
foreach ($n in 'DeviceCols', 'BatteryCols', 'WheaMax') {
    $as = $ast.FindAll({ param($a) $a -is [Management.Automation.Language.AssignmentStatementAst] -and $a.Left.Extent.Text -eq ('$' + $n) }, $true) | Select-Object -First 1
    if (-not $as) { throw "monitor.ps1 has no variable $n" }
    . ([scriptblock]::Create($as.Extent.Text))
}
$Inv = [Globalization.CultureInfo]::InvariantCulture; $Uk = [Globalization.CultureInfo]::GetCultureInfo('uk-UA'); $TimeFmt = 'yyyy-MM-dd HH:mm:ss'
$Utf8Bom = New-Object Text.UTF8Encoding $true
$HeaderOk = New-Object 'Collections.Generic.HashSet[string]'
$DataDir = Join-Path ([IO.Path]::GetTempPath()) ('hd-hardware-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
New-Item -ItemType Directory -Path $DataDir | Out-Null
$BatteryPath = Join-Path $DataDir 'battery.csv'
function Write-Log([string]$Text) { Write-Host ('     log: ' + $Text) }
$now = Get-Date
$t0 = $now.AddHours(-2)
try {
    # ---- decoding
    Check 'numbers: hex, decimal, none' ((ConvertTo-EventNumber '0x8086') -eq 32902 -and (ConvertTo-EventNumber '9') -eq 9 -and $null -eq (ConvertTo-EventNumber '') -and $null -eq (ConvertTo-EventNumber 'x'))
    $i = Get-WheaInfo (New-Whea 18 $t0 @{ ApicId = '5'; ErrorType = '9'; MciStat = '0xbea0000000000108' })
    Check '18: fatal, CPU cache, core 5' ($i.Fatal -and $i.Kind -eq 'cpu' -and $i.What -eq 'процесор (кеш)' -and $i.Core -eq 5) ($i | Out-String)
    $i = Get-WheaInfo (New-Whea 19 $t0 @{ ApicId = '4294967295'; ErrorType = '256' })
    Check '19: corrected, unknown type, no core' (-not $i.Fatal -and $i.What -eq 'процесор' -and $null -eq $i.Core) ($i | Out-String)
    Check '19 type 11: the memory controller is memory' ((Get-WheaInfo (New-Whea 19 $t0 @{ ErrorType = '11' })).Kind -eq 'memory')
    Check '20: AMD northbridge, ECC is memory, watchdog is not' ((Get-WheaInfo (New-Whea 20 $t0 @{ ErrorType = '0' })).Kind -eq 'memory' -and (Get-WheaInfo (New-Whea 20 $t0 @{ ErrorType = '7' })).Kind -eq 'cpu')
    Check '47 and 48: memory' ((Get-WheaInfo (New-Whea 47 $t0)).Kind -eq 'memory' -and (Get-WheaInfo (New-Whea 48 $t0)).Fatal)
    Check '3: informational, not an error' ($null -eq (Get-WheaInfo (New-Whea 3 $t0 @{} 4)) -and $null -eq (Get-WheaInfo (New-Whea 3 $t0 @{} 2)))
    Check 'unknown id: by its level' ((Get-WheaInfo (New-Whea 77 $t0 @{} 2)).Fatal -and $null -eq (Get-WheaInfo (New-Whea 78 $t0 @{} 4)))
    $PciNames['VEN_144D&DEV_A80C'] = 'Тестовий SSD'; $PciNames['VEN_8086&DEV_A13D'] = 'Порт PCIe'
    $i = Get-WheaInfo (New-Whea 17 $t0 @{ VendorID = '0x8086'; DeviceID = '0xa13d'; PrimaryDeviceName = 'PCI\VEN_8086&DEV_A13D&SUBSYS_0&REV_00'; SecondaryDeviceName = 'PCI\VEN_144D&DEV_A80C&SUBSYS_0&REV_00' })
    Check '17: the device behind the port' ($i.Kind -eq 'pcie' -and $i.What -eq 'шина PCIe, Тестовий SSD') $i.What
    Check '17: older event without names: the port' ((Get-WheaInfo (New-Whea 17 $t0 @{ VendorID = '32902'; DeviceID = '41277' })).What -eq 'шина PCIe, Порт PCIe')
    Check '17: no device at all' ((Get-WheaInfo (New-Whea 17 $t0)).What -eq 'шина PCIe')
    $pci = Get-ChildItem -Path $PciEnumRoot -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($pci) { $nm = Get-PciDeviceName ('PCI\' + $pci.PSChildName); Check 'a real PCI device has a name' ($nm -and $nm -notmatch '^VEN_|^@') $nm } else { Write-Host 'skip real PCI name: no PCI devices here' }

    # ---- a phone at home is not a mining pool
    $home0 = '192.168.1.20', '10.0.0.5', '172.16.0.1', '172.31.255.1', '127.0.0.1', '169.254.1.1', '100.101.1.1', '::1', 'fe80::1%12', 'fd00::1', '::ffff:192.168.1.7'
    $inet = '8.8.8.8', '172.32.0.1', '172.15.0.1', '192.169.1.1', '100.128.0.1', '11.0.0.1', '2001:4860:4860::8888', '::ffff:8.8.8.8', '', 'pid'
    $wrong = @($home0 | Where-Object { -not (Test-LocalAddress $_) }) + @($inet | Where-Object { Test-LocalAddress $_ })
    Check 'home network addresses told from the internet' (-not $wrong.Count) ($wrong -join ', ')

    # ---- groups
    $evs = @(New-Whea 19 $t0 @{ ApicId = '2'; ErrorType = '9' }) + @(1..120 | ForEach-Object { New-Whea 17 $t0.AddSeconds($_) @{ VendorID = '0x8086'; DeviceID = '0xa13d' } }) +
        @(New-Whea 18 $t0.AddMinutes(9) @{ ApicId = '5'; ErrorType = '9' }), (New-Whea 18 $t0.AddMinutes(5) @{ ApicId = '3'; ErrorType = '9' }) + @(New-Whea 3 $t0 @{} 4)
    $g = Get-WheaGroups $evs; $g = @($g)
    Check 'groups: fatal first, PCIe last' ($g.Count -eq 3 -and $g[0].Fatal -and $g[0].Count -eq 2 -and $g[1].Kind -eq 'cpu' -and $g[2].Kind -eq 'pcie' -and $g[2].Count -eq 120) (($g | ForEach-Object { $_.Key + ' ' + $_.Count }) -join '; ')
    Check 'groups: last time and three recent events' ($g[0].Last -eq $t0.AddMinutes(9) -and @($g[2].Recent).Count -eq 3)
    $txt = Format-WheaGroup $g[0]; Write-Host ('     ' + $txt)
    Check 'text: what, cores, count' ($txt -match '^критична помилка: процесор \(кеш\), ядра APIC 3, 5; разів: 2, востаннє ') $txt
    Check 'serious: all but a few PCIe ones' ((Test-WheaSerious $g[0]) -and (Test-WheaSerious $g[1]) -and (Test-WheaSerious $g[2]))
    $few = Get-WheaGroups @(New-Whea 17 $t0); $few = @($few)
    Check 'a few corrected PCIe errors are not' (-not (Test-WheaSerious $few[0]))
    $none = Get-WheaGroups @(); Check 'no events: no groups' (@($none | Where-Object { $_ }).Count -eq 0)
    foreach ($k in 'cpu', 'memory', 'pcie', 'other') { foreach ($f in $true, $false) { if (-not (Get-WheaAdvice $k $f)) { Check "advice $k $f" $false } } }

    # ---- the urgent letter
    $script:Events = @(); $script:Sent = @(); $script:Asked = @()
    function Get-Ev([hashtable]$Filter, [int]$Max) { $script:Asked += $Filter.StartTime; @($script:Events | Where-Object { $_.TimeCreated -ge $Filter.StartTime }) }
    function Send-Alert([string]$Kind, [string]$What, [string[]]$Lines, [datetime]$At) { $script:Sent += , @($Kind, $What, ($Lines -join "`n")); $State.alertLast[$Kind] = Format-Time (Get-Date); $true }
    $Cfg = @{ alerts = $true }
    $PrevLastSample = $now.AddHours(-3)
    $State = @{ alertLast = @{}; alertDay = ''; alertDayN = 0; lastWheaCheck = ''; whea = @{} }
    Test-WheaAlert
    Check 'no errors: no letter, looked from the last sample' (-not $Sent.Count -and $Asked[0] -eq $PrevLastSample -and $State.lastWheaCheck)
    $State.lastWheaCheck = Format-Time $now.AddHours(-3)
    $script:Events = @(New-Whea 17 $t0 @{ VendorID = '0x8086'; DeviceID = '0xa13d' })
    Test-WheaAlert
    Check 'corrected PCIe: no letter' (-not $Sent.Count)
    $State.lastWheaCheck = Format-Time $now.AddHours(-3)
    $script:Events += New-Whea 18 $t0 @{ ApicId = '5'; ErrorType = '9' }
    Test-WheaAlert
    Check 'fatal CPU error: a letter' ($Sent.Count -eq 1 -and $Sent[0][0] -eq 'whea' -and $Sent[0][1] -eq 'апаратна помилка (процесор)' -and $Sent[0][2] -match 'процесор \(кеш\)' -and $Sent[0][2] -match 'оновити BIOS') (($Sent | ForEach-Object { $_ -join ' / ' }) -join "`n")
    if ($Sent.Count) { Write-Host ('     ' + ($Sent[0][2] -replace "`n", "`n     ")) }
    $State.lastWheaCheck = Format-Time $now.AddHours(-3); $State.alertLast = @{}
    Test-WheaAlert
    Check 'the same trouble within 7 days: no second letter' ($Sent.Count -eq 1)
    # a new trouble within 6 hours of the last letter waits, and is not lost
    $State.lastWheaCheck = Format-Time $now.AddHours(-3); $State.alertLast = @{ whea = Format-Time $now.AddHours(-1) }
    $script:Events += New-Whea 47 $t0
    Test-WheaAlert
    Check 'held back by the limit: looked at again later' ($Sent.Count -eq 1 -and $State.lastWheaCheck -eq (Format-Time $now.AddHours(-3))) $State.lastWheaCheck
    $State.alertLast = @{ whea = Format-Time $now.AddHours(-7) }
    Test-WheaAlert
    Check 'then sent, only the new one' ($Sent.Count -eq 2 -and $Sent[1][1] -eq 'апаратна помилка (памʼять)' -and $Sent[1][2] -notmatch 'процесор \(кеш\)') ([string]$Sent.Count)
    $Cfg.alerts = $false; $State.whea = @{}; $State.lastWheaCheck = Format-Time $now.AddHours(-3)
    Test-WheaAlert
    Check 'letters switched off: none, and the moment moves on' ($Sent.Count -eq 2 -and $State.lastWheaCheck -ne (Format-Time $now.AddHours(-3)))

    # ---- battery
    $b = @(ConvertFrom-BatteryXml ([xml]'<BatteryReport xmlns="http://schemas.microsoft.com/battery/2012"><Batteries><Battery><Id>L19M3P71</Id><Manufacturer>LGC </Manufacturer><DesignCapacity>57000</DesignCapacity><FullChargeCapacity>39900</FullChargeCapacity><CycleCount>0</CycleCount></Battery><Battery><Id>X</Id><DesignCapacity>0</DesignCapacity><FullChargeCapacity>0</FullChargeCapacity></Battery></Batteries></BatteryReport>'))
    Check 'battery report: capacity in %, useless battery left out' ($b.Count -eq 1 -and $b[0].Name -eq 'LGC L19M3P71' -and $b[0].HealthPct -eq 70 -and $b[0].DesignWh -eq 57 -and $null -eq $b[0].Cycles) ($b | Out-String)
    Check 'no battery: nothing' (@(ConvertFrom-BatteryXml ([xml]'<BatteryReport><Batteries /></BatteryReport>')).Count -eq 0)
    function Get-BatteryHealth { [pscustomobject]@{ Name = 'LGC, X'; DesignWh = 57.0; FullWh = 39.9; HealthPct = 70.0; Cycles = 210 } }
    $State = @{ lastBattery = '' }
    Save-BatteryHealth; Save-BatteryHealth
    $rs = @(Import-Csv -LiteralPath $BatteryPath)
    Check 'battery.csv: one row a day' ($rs.Count -eq 1 -and $rs[0].Battery -eq 'LGC, X' -and $rs[0].HealthPct -eq '70' -and $rs[0].Cycles -eq '210') ($rs | Out-String)
    $From = $now.AddDays(-1); $To = Get-Date
    function Write-Battery($Rows) { [IO.File]::WriteAllText($BatteryPath, ($BatteryCols -join ',') + "`r`n" + ((@($Rows | ForEach-Object { '{0},B1,57,{1},{2},210' -f (Format-Time $now.AddDays(-$_[0])), ([double]($_[1] * 0.57)).ToString($Inv), $_[1] })) -join "`r`n") + "`r`n", $Utf8Bom) }
    Write-Battery @(@(60, 83), @(30, 82), @(0, 81))
    $r = Get-BatterySection $From $To
    Check 'healthy: a line, the trend, no flag' (($r.Lines -join ' ') -match 'тримає 81% заводської ємності' -and ($r.Lines -join ' ') -match 'За 60 дн\. спостереження: мінус 2% \(було 83%\)' -and -not $r.Flags.Count -and $r.Oks.Count -eq 1) (($r.Lines + $r.Flags) -join ' | ')
    Write-Battery @(@(3, 61), @(0, 58))
    $r = Get-BatterySection $From $To
    Check 'worn out: a flag, and in the subject the first time' ($r.Flags.Count -eq 1 -and $r.Tag -eq 'батарея зношена' -and ($r.Lines -join ' ') -notmatch 'спостереження') (($r.Lines + $r.Flags) -join ' | ')
    Write-Battery @(@(3, 58), @(0, 58))
    $r = Get-BatterySection $From $To
    Check 'worn out for days: a flag, not in the subject' ($r.Flags.Count -eq 1 -and -not $r.Tag)
    Write-Battery @(@(30, 90), @(0, 78))
    Check 'falls fast: a flag' (((Get-BatterySection $From $To).Flags -join ' ') -match 'швидко втрачає ємність: мінус 12% за 30 дн')
    Write-Battery @(@(20, 90), @(9, 78))
    Check 'battery taken out days ago: nothing' (-not (Get-BatterySection $From $To).Lines.Count)
    Remove-Item -LiteralPath $BatteryPath
    Check 'no battery: nothing in the report' (-not (Get-BatterySection $From $To).Lines.Count)

    # ---- devices: the real list from Windows, then made-up ones
    Add-Type -TypeDefinition ([IO.File]::ReadAllText((Join-Path $Root 'HeatDiag.cs')))
    $real = Get-DeviceProblems
    Check 'Windows gives its device list' ($null -ne $real -and [HeatDiag.Devices]::Scanned -gt 10) ([string][HeatDiag.Devices]::Scanned)
    foreach ($d in $real) { Write-Host ('     device: {0} | {1} | {2}' -f $d.Code, $d.Name, $d.HardwareId) }
    function Get-DeviceProblems { , $script:Fake }
    $script:Fake = New-Object Collections.Generic.List[object]
    Save-DeviceProblems
    $r = Get-DeviceSection $From (Get-Date)
    Check 'all devices fine: said so, no file' ($r.Oks.Count -eq 1 -and -not $r.Lines.Count -and -not @(Get-ChildItem $DataDir -Filter 'devices-*.csv').Count)
    $script:Fake.Add([pscustomobject]@{ Name = 'Wi-Fi 6 "AX200"'; Class = 'Net'; Code = 10; Problem = (Get-DeviceCodeText 10); HardwareId = 'PCI\VEN_8086&DEV_2723' })
    Save-DeviceProblems
    $r = Get-DeviceSection $From (Get-Date).AddSeconds(1)
    Check 'a device with an error: flag, new in the subject' ($r.Flags.Count -eq 1 -and $r.Flags[0] -match 'Wi-Fi 6 "AX200"».*не запускається \(код 10.*помилка є з ' -and $r.Tag -eq 'помилка пристрою' -and -not $r.Oks.Count) (($r.Lines + $r.Flags) -join ' | ')
    if ($r.Flags.Count) { Write-Host ('     ' + $r.Flags[0]) }
    $DevNow = New-Object Collections.Generic.List[object]
    $r = Get-DeviceSection $From (Get-Date).AddSeconds(1)
    Check 'the error is gone: said so' ($r.Lines.Count -eq 1 -and $r.Lines[0] -match 'зараз її немає') ($r.Lines -join ' | ')
    $r = Get-DeviceSection (Get-Date).AddMinutes(1) (Get-Date).AddMinutes(2)
    Check 'over before this period: not mentioned' (-not $r.Lines.Count)
} finally { Remove-Item -LiteralPath $DataDir -Recurse -Force -ErrorAction SilentlyContinue }

if ($fail) { Write-Host "$fail check(s) failed" -ForegroundColor Red; exit 1 }
Write-Host 'all hardware checks passed'
