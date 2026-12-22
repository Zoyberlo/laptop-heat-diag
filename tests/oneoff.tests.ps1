#requires -Version 5.1
# Conclusions of the one-off check (heat-diag.ps1), on made-up data: a slow clock from heat or from a power limit, the
# energy history of programs, errors of the graphics driver, programs that crash again and again, browser extensions,
# entries whose file is gone, lines without empty fields. Files are made in a temporary folder, removed at the end.
$ErrorActionPreference = 'Stop'
$Root = Split-Path -Parent $PSScriptRoot
. (Join-Path $Root 'mailer.ps1')
$fail = 0
function Check([string]$Name, [bool]$Ok, [string]$Got = '') {
    if ($Ok) { Write-Host "ok   $Name" } else { Write-Host "FAIL $Name  $Got" -ForegroundColor Red; $script:fail++ }
}
$src = Join-Path $Root 'heat-diag.ps1'
$ast = [Management.Automation.Language.Parser]::ParseFile($src, [ref]$null, [ref]$null)
foreach ($n in 'Num', 'Format-When', 'Short', 'Get-Stat', 'Get-ColStat', 'Get-RowsTemp', 'Get-QuietModes', 'Get-ThrottleCause', 'Get-PowerLimitText', 'Get-SrumName', 'Get-SrumEnergy', 'Resolve-DevicePath',
    'Get-EnergyFindings', 'Get-EnergyFindingText', 'Get-AppEvName', 'Get-DriverErrorGroups', 'Format-DriverErrors', 'Get-RepeatCrashes', 'Get-SigText', 'Get-LeftoverText', 'Group-HiddenRows', 'Get-SmartLine',
    'Read-JsonFile', 'Get-JsonValue', 'Get-ExtensionName', 'Get-ExtensionAccess', 'Get-ChromiumProfiles', 'Get-ChromiumExtensions', 'Get-FirefoxExtensions', 'Get-ExtensionFindings', 'Get-ShortcutExtension',
    'Get-SecKey', 'Get-SecIndex', 'Compare-SecRuns', 'Get-CleanSteps', 'Test-Cured') {
    $fd = $ast.FindAll({ param($a) $a -is [Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq $n }, $true) | Select-Object -First 1
    if (-not $fd) { throw "heat-diag.ps1 has no function $n" }
    . ([scriptblock]::Create($fd.Extent.Text))
}
foreach ($n in 'MinerRx', 'ProxyRx', 'ProxyText', 'SysProcDirs', 'TrojanDirs', 'BrowserRoots', 'StoreRx', 'ExtDropRx', 'JsonReader', 'SecRev', 'SecNewIn') {
    $as = $ast.FindAll({ param($a) $a -is [Management.Automation.Language.AssignmentStatementAst] -and $a.Left.Extent.Text -eq ('$' + $n) }, $true) | Select-Object -First 1
    if (-not $as) { throw "heat-diag.ps1 does not set `$$n" }
    . ([scriptblock]::Create($as.Extent.Text))
}
$Inv = [Globalization.CultureInfo]::InvariantCulture
$tmp = Join-Path ([IO.Path]::GetTempPath()) ('hd-oneoff-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
New-Item -ItemType Directory -Path $tmp | Out-Null
try {
    # ---------------------------------------------------------------- heat or a power limit
    $lim = Get-CpuLimits 'Intel(R) Core(TM) i7-12700H' 100
    Check 'slow and cool, the power is flat: a power limit' ((Get-ThrottleCause 59 $lim $null 15.5 15.2 $false) -eq 'power')
    Check 'slow at the limit of temperature: heat' ((Get-ThrottleCause 96 $lim $null 45 30 $false) -eq 'heat')
    Check 'the firmware slowed it down to cool off: heat, even in a quiet mode' ((Get-ThrottleCause 60 $lim 70 15 15 $true) -eq 'heat')
    Check 'warm, but not at the limit: not known' ((Get-ThrottleCause 80 $lim $null 20 20 $false) -eq '')
    Check 'cool, but the power went down during the test: not known' ((Get-ThrottleCause 65 $lim $null 40 18 $false) -eq '')
    Check 'the same in a quiet mode: a power limit' ((Get-ThrottleCause 65 $lim $null 40 18 $true) -eq 'power')
    Check 'no temperature: not known' ((Get-ThrottleCause $null $lim $null 15 15 $false) -eq '')
    $g = 'Power Scheme GUID: 64a64f24-65b9-4b56-befd-5ec1eaced9b3  '
    $zero = '00000000-0000-0000-0000-000000000000'; $eff = '961cc777-2547-4f9d-8174-7d86181b8a7a'
    Check 'quiet modes: the Silent plan of the maker' ((@(Get-QuietModes ($g + '(Silent)') $zero $zero 'AC' $null) -join '|') -eq 'схема живлення «Silent»')
    foreach ($n in 'Balanced', 'Збалансований', 'High performance', 'Performance', 'Turbo', 'Висока продуктивність', 'Ultimate Performance') { Check "not a quiet plan: $n" (@(Get-QuietModes ($g + "($n)") $zero $eff 'AC' 2).Count -eq 0) }
    foreach ($n in 'Quiet', 'Whisper Mode', 'Power saver', 'Економія енергії', 'Тихий') { Check "a quiet plan: $n" (@(Get-QuietModes ($g + "($n)") $zero $zero 'AC' $null).Count -eq 1) }
    $q = @(Get-QuietModes ($g + '(Balanced)') $zero $eff 'battery' 1)
    Check 'quiet modes: battery, the Windows mode for the battery, Fn+Q' ($q.Count -eq 3 -and $q[0] -eq 'робота від батареї' -and $q[1] -match 'енергоефективність' -and $q[2] -match 'Fn\+Q') ($q -join '|')
    $t = Get-PowerLimitText 60.6 15.2 @('схема живлення «Silent»') 'Fn+F5'
    Check 'the text: not heat, why, what to do, no cleaning' ($t -match '^Це не перегрів' -and $t -match '61 °C' -and $t -match '15 Вт' -and $t -match '«Silent»' -and $t -match 'не допоможуть' -and $t -match 'режим продуктивності' -and $t -match 'Де це: Fn\+F5\.$') $t
    $t = Get-PowerLimitText 60 15 @() ''
    Check 'the text without a known quiet mode names the usual reasons' ($t -match 'зарядк' -and $t -notmatch 'Де це') $t
    $t = Get-PowerLimitText 60 15 @('робота від батареї') 'x'
    Check 'on battery: plug the charger in' ($t -match 'Підʼєднайте зарядку' -and $t -notmatch 'режим продуктивності') $t
    $zone = [pscustomobject]@{ Max = 28.0; Min = 27.9; Avg = 28 }
    Check 'the temperature of the samples: the sensor first, a dead zone never' ((Get-RowsTemp @([pscustomobject]@{ CpuC = '57'; TzMaxC = '28' }, [pscustomobject]@{ CpuC = '59'; TzMaxC = '28' }) $zone) -eq 59 -and $null -eq (Get-RowsTemp @([pscustomobject]@{ CpuC = ''; TzMaxC = '28' }) $zone))
    $id = @{ Vendor = 'ASUSTeK'; Name = 'ASUS TUF Gaming F15'; Version = ''; Bios = '1'; BiosDate = $null }
    $a = (Get-LaptopLines $id 'Intel(R) Core(TM) i7-12700H' '11' ([datetime]'2026-12-22')) -join "`n"
    $b = (Get-LaptopLines $id 'Intel(R) Core(TM) i7-12700H' '11' ([datetime]'2026-12-22') -CoolingOk) -join "`n"
    Check 'an old laptop: clean it, unless a test shows that the cooling is fine' ($a -match 'почніть із цього' -and $b -notmatch 'почніть із цього' -and $b -match 'немає потреби') $b

    # ---------------------------------------------------------------- energy history (SRUM)
    $csv = Join-Path $tmp 'srum.csv'
    $dev = '\Device\HarddiskVolume3'
    $row = { param($App, $Time, $Ms, $E, $Bat = 'FALSE') '{0}, S-1-5-21-1, {1}, {2}, TRUE, {3}, b0, 0, 0, {4}' -f $App, $Time, $Bat, $Ms, $E }
    [IO.File]::WriteAllLines($csv, @(
            'AppId, UserId, TimeStamp, OnBattery, ScreenOn, TimeInMSec, MeasuredBitmap, EnergyLoss, CPUEnergyConsumption, TotalEnergyConsumption'
            (& $row 'EMI_RAPL_Package0_PKG' '2026-12-20T10:00:00.0000' 3600000 108000000)
            (& $row 'EMI_RAPL_Package0_PP0' '2026-12-20T10:00:00.0000' 3600000 90000000)
            (& $row 'EMI_RAPL_Package0_PKG' '2026-12-20T11:00:00.0000' 3600000 36000000)
            (& $row "$dev\ProgramData\WindowsTask\MicrosoftHost.exe" '2026-12-20T10:00:00.0000' 3600000 54000000)
            (& $row "$dev\ProgramData\ReaItekHD\taskhostw.exe" '2026-12-20T10:00:00.0000' 3600000 6000000)
            (& $row "$dev\ProgramData\WindowsTask\MicrosoftHost.exe" '2026-12-20T11:00:00.0000' 3600000 0)
            (& $row "$dev\Windows\System32\taskhostw.exe" '2026-12-20T10:00:00.0000' 3600000 1000000)
            (& $row "$dev\Windows\explorer.exe" '2026-12-20T10:00:00.0000' 3600000 1000000)
            (& $row "$dev\Program Files\Game, the\game.exe" '2026-12-20T11:00:00.0000' 1800000 10000000)
            (& $row "$dev\Program Files\Game, the\game.exe" '2026-12-20T11:00:00.0000' 3000000 14000000 'TRUE')
            (& $row 'B9ECED6F.ArmouryCrate_6.7.6.0_x64__qmba6cd70vzyy' '2026-12-20T11:00:00.0000' 3600000 14000000)
            'a broken line'))
    $s = Get-SrumEnergy $csv
    $mh = $s.Apps[0]
    Check 'energy: the meters of the processor are not programs' ($s.Apps.Count -eq 6 -and -not @($s.Apps | Where-Object { $_.Id -like 'EMI*' }).Count) "$($s.Apps.Count)"
    Check 'energy: the average power of the processor' ([math]::Abs($s.PkgW - 20) -lt 0.01 -and $s.PkgHours -eq 2) "$($s.PkgW)"
    Check 'energy: the largest first, its share, power, hours' ($mh.Name -eq 'MicrosoftHost.exe' -and [math]::Abs($mh.SharePct - 54) -lt 0.01 -and [math]::Abs($mh.Wh - 15) -lt 0.01 -and $mh.Hours -eq 2) "$($mh.Name) $($mh.SharePct) $($mh.Wh) $($mh.Hours)"
    Check 'energy: last used is the last interval with energy, in local time' ($mh.Last -eq ([datetime]::SpecifyKind([datetime]'2026-12-20T10:00:00', 'Utc')).ToLocalTime()) "$($mh.Last)"
    $gm = @($s.Apps | Where-Object { $_.Name -eq 'game.exe' })
    Check 'energy: a comma in the name; mains and battery together are not longer than the interval' ($gm.Count -eq 1 -and $gm[0].Hours -eq 1 -and $gm[0].SharePct -eq 24) "$($gm[0].Hours) $($gm[0].SharePct)"
    Check 'energy: the name of a Store app' (@($s.Apps | Where-Object { $_.Name -eq 'ArmouryCrate' }).Count -eq 1) (($s.Apps | ForEach-Object { $_.Name }) -join ', ')
    [IO.File]::WriteAllText((Join-Path $tmp 'other.csv'), "Something, else`r`n1, 2`r`n"); [IO.File]::WriteAllText((Join-Path $tmp 'empty.csv'), '')
    Check 'energy: an unknown or empty file gives nothing' ($null -eq (Get-SrumEnergy (Join-Path $tmp 'other.csv')) -and $null -eq (Get-SrumEnergy (Join-Path $tmp 'empty.csv')))
    $drv = Join-Path $tmp 'drive'
    $f = @(Get-EnergyFindings $s.Apps @('Q:'))
    Check 'energy: the miner found by its folders, one finding for the family' ($f.Count -eq 1 -and $f[0].Kind -eq 'miner' -and $f[0].Folders.Count -eq 2 -and [math]::Abs($f[0].SharePct - 60) -lt 0.01 -and $f[0].Files.Count -eq 0) "$($f.Count)"
    $t = Get-EnergyFindingText $f[0] 5
    Check 'energy: the finding in words, the files are gone' ($t -match '60% енергії' -and $t -match 'MicrosoftHost\.exe, taskhostw\.exe' -and $t -match 'Самих файлів уже немає') $t
    New-Item -ItemType Directory -Path (Join-Path $drv 'ProgramData\WindowsTask') -Force | Out-Null; [IO.File]::WriteAllText((Join-Path $drv 'ProgramData\WindowsTask\MicrosoftHost.exe'), 'x')
    Check 'a device path: the drive that has the file, else the first one' ((Resolve-DevicePath "$dev\ProgramData\WindowsTask\MicrosoftHost.exe" @('Q:', $drv)) -eq "$drv\ProgramData\WindowsTask\MicrosoftHost.exe" -and (Resolve-DevicePath "$dev\x\y.exe" @('Q:', $drv)) -eq 'Q:\x\y.exe' -and (Resolve-DevicePath 'System' @('Q:')) -eq '')
    $app = { param($P) [pscustomobject]@{ Id = $dev + $P; Name = ($P -split '\\')[-1]; SharePct = 5; Hours = 1; Wh = 1; Last = [datetime]'2026-12-20' } }
    Check 'the name of a Windows process outside Windows is suspicious' ((@(Get-EnergyFindings @(& $app '\Users\a\AppData\Roaming\svchost.exe') @('Q:'))[0]).Kind -eq 'fake')
    Check 'the real ones and an old Windows are not' (@(Get-EnergyFindings @((& $app '\Windows\System32\svchost.exe'), (& $app '\Windows\SysWOW64\svchost.exe'), (& $app '\Windows\System32\wbem\WmiPrvSE.exe'), (& $app '\Windows.old\Windows\System32\svchost.exe'), (& $app '\Program Files\Realtek\Audio\HDA\RtkNGUI64.exe')) @('Q:')).Count -eq 0)

    # ---------------------------------------------------------------- graphics driver errors, crashes
    $ev = { param($Prov, $Id, $Time, $Props = @()) [pscustomobject]@{ ProviderName = $Prov; Id = $Id; TimeCreated = [datetime]$Time; Properties = @($Props | ForEach-Object { [pscustomobject]@{ Value = $_ } }) } }
    $evs = @(1..30 | ForEach-Object { & $ev 'nvlddmkm' 153 "2026-12-20 10:$($_):00" }) + @(1..5 | ForEach-Object { & $ev 'nvlddmkm' 13 "2026-12-21 10:0$($_):00" }) + @(& $ev 'amdkmdag' 1 '2026-12-19 10:00')
    $g = @(Get-DriverErrorGroups $evs)
    Check 'driver errors: one row per driver, count, days, last, numbers' ($g.Count -eq 2 -and $g[0].Maker -eq 'NVIDIA' -and $g[0].Count -eq 35 -and $g[0].Days -eq 2 -and $g[0].Last -eq [datetime]'2026-12-21 10:05' -and $g[0].Ids -eq '153 ×30, 13 ×5' -and $g[1].Maker -eq 'AMD') "$($g[0].Ids)"
    $t = Format-DriverErrors $g[0] 30
    Check 'driver errors: in words' ($t -match '^NVIDIA \(nvlddmkm\): 35 за 30 дн\. \(днів із помилками: 2\), востаннє 2026-12-21 10:05') $t
    Check 'no driver errors: nothing' (@(Get-DriverErrorGroups @()).Count -eq 0)
    $cp = { param($Name, $Time) & $ev 'Application Error' 1000 $Time @($Name, '1', '2', 'm', '3', '4', 'c0000005', '0', '1', '2', "C:\Program Files\X\$Name", 'm', 'r') }
    $cr = @(1..59 | ForEach-Object { & $cp 'FanService.exe' ('2026-12-22 10:{0:00}:00' -f $_) }) + @(1..4 | ForEach-Object { & $cp 'rare.exe' "2026-12-1$_ 10:00" }) + @(1..12 | ForEach-Object { & $cp 'often.exe' ('2026-12-{0:00} 10:00' -f $_) })
    $c = @(Get-RepeatCrashes $cr @([pscustomobject]@{ PathName = '"C:\Program Files\X\FanService.exe" -run'; DisplayName = 'Fan Service' }, [pscustomobject]@{ PathName = 'C:\Windows\system32\svchost.exe -k x'; DisplayName = 'Other' }))
    Check 'crashes: a program that crashes all the time, with its service and file' ($c.Count -eq 2 -and $c[0].Name -eq 'FanService.exe' -and $c[0].Count -eq 59 -and $c[0].DayMax -eq 59 -and $c[0].Service -eq 'Fan Service' -and $c[0].Path -eq 'C:\Program Files\X\FanService.exe') "$($c.Count) $($c[0].Service)"
    Check 'crashes: now and then is not all the time' ($c[1].Name -eq 'often.exe' -and $c[1].DayMax -eq 1 -and $c[1].Service -eq '')
    Check 'no crashes: nothing' (@(Get-RepeatCrashes @() @()).Count -eq 0)

    # ---------------------------------------------------------------- browser extensions
    $u = Join-Path $tmp 'Users\ann'
    $prof = Join-Path $u 'AppData\Local\Google\Chrome\User Data\Default'
    New-Item -ItemType Directory -Force -Path (Join-Path $prof 'Extensions\good\1.0_0\_locales\uk'), (Join-Path $u 'Dev\my'), (Join-Path $u 'AppData\Local\Temp\evil'), (Join-Path $u 'AppData\Roaming\Mozilla\Firefox\Profiles\x.default') | Out-Null
    $save = { param($P, $O) [IO.File]::WriteAllText($P, $(if ($O -is [string]) { $O } else { ConvertTo-Json $O -Depth 12 }), (New-Object Text.UTF8Encoding $false)) }
    & $save (Join-Path $prof 'Extensions\good\1.0_0\_locales\uk\messages.json') '{"appname":{"message":"Добре розширення"}}'
    & $save (Join-Path $u 'Dev\my\manifest.json') @{ name = 'Моє'; version = '1' }
    & $save (Join-Path $u 'AppData\Local\Temp\evil\manifest.json') @{ name = 'Docs'; version = '3'; permissions = @('cookies', 'webRequest'); host_permissions = @('<all_urls>') }
    $store = 'https://clients2.google.com/service/update2/crx'
    # two names that differ only in case: ConvertFrom-Json refuses such a file, and browsers do write them
    $json = ConvertTo-Json -Depth 12 @{ extensions = @{ settings = @{
                good   = @{ location = 1; from_webstore = $true; path = 'good\1.0_0'; disable_reasons = @(); manifest = @{ name = '__MSG_appName__'; default_locale = 'uk'; version = '1.0'; update_url = $store } }
                off    = @{ location = 4; path = (Join-Path $u 'AppData\Local\Temp\evil'); disable_reasons = @(1) }
                part   = @{ location = 5; path = 'C:\x'; manifest = @{ name = 'part of the browser' } }
                stub   = @{ state = 0; disable_reasons = @(8192) }
                evil   = @{ location = 4; path = (Join-Path $u 'AppData\Local\Temp\evil') }
                mine   = @{ location = 4; path = (Join-Path $u 'Dev\my') }
                gone   = @{ location = 4; path = (Join-Path $u 'Dev\no-such') }
                side   = @{ location = 3; from_webstore = $false; path = 'side\1'; manifest = @{ name = 'Side one'; version = '1'; update_url = 'https://example.com/u.xml' } }
                forced = @{ location = 7; from_webstore = $true; path = 'forced\1'; manifest = @{ name = 'Forced one'; version = '1'; update_url = $store } }
                bad    = @{ location = 1; from_webstore = $true; path = 'bad\1'; manifest = @{ name = 'Bad one'; version = '1'; update_url = $store }; 'cws-info' = @{ 'violation-type' = 1 } }
                rules  = @{ location = 1; from_webstore = $true; path = 'rules\1'; manifest = @{ name = 'Rules one'; version = '1'; update_url = $store }; 'cws-info' = @{ 'violation-type' = 2 } }
                proxy  = @{ location = 1; from_webstore = $true; path = 'proxy\1'; manifest = @{ name = 'Hola VPN'; version = '1'; update_url = $store } }
            } } }
    & $save (Join-Path $prof 'Secure Preferences') ($json.TrimEnd().TrimEnd('}') + ', "Abc": 1, "abc": 2 }')
    & $save (Join-Path $prof 'Preferences') '{"extensions":{"ui":{"developer_mode":true}}}'
    $p = @(Get-ChromiumProfiles $u)
    Check 'extensions: the profile is found' ($p.Count -eq 1 -and $p[0].Browser -eq 'Chrome' -and $p[0].Dir -eq $prof) "$($p.Count)"
    try { $x = @(Get-ChromiumExtensions $prof 'Chrome' 'ann'); $err = '' } catch { $x = @(); $err = $_.Exception.Message }
    $by = @{}; foreach ($r in $x) { $by[$r.Id] = $r }
    $by.mine.Path = $PSScriptRoot   # everything made by this test is under Temp, and that is what the next checks are about
    Check 'extensions: parts of the browser are left out' ($x.Count -eq 10 -and -not $by.part -and -not $by.stub) "$($x.Count) $err"
    Check 'extensions: the name from the language file' ($by.good.Name -eq 'Добре розширення' -and $by.good.Store -and $by.good.Enabled -and $by.good.Source -eq 'file') "$($by.good.Name)"
    Check 'extensions: a switched off one' (-not $by.off.Enabled -and $by.evil.Enabled)
    Check 'extensions: what it may do' ($by.evil.Access -match 'всі сайти' -and $by.evil.Access -match 'cookies' -and $by.evil.Access -match 'запитами') $by.evil.Access
    $fi = @{}; foreach ($r in @(Get-ExtensionFindings $x $false)) { $fi[($r.Item -replace '.*\[(.+)\]$', '$1')] = $r }
    Check 'extensions: loaded from Temp is a threat' ($fi.evil.Severity -eq 'high' -and $fi.evil.Detail -match 'не з магазину' -and $fi.evil.Item -match '^Chrome \(ann\): Docs') "$($fi.evil.Severity)"
    Check 'extensions: from an own folder, forced, from a foreign address, against the rules: to look at' ($fi.mine.Severity -eq 'review' -and $fi.forced.Severity -eq 'review' -and $fi.side.Severity -eq 'review' -and $fi.rules.Severity -eq 'review')
    Check 'extensions: what the store calls malware' ($fi.bad.Severity -eq 'high' -and $fi.bad.Detail -match 'шкідливе')
    Check 'extensions: a proxy that sells the connection' ($fi.proxy.Category -eq 'Продаж інтернет-каналу' -and $fi.proxy.Severity -eq 'high')
    Check 'extensions: a good, a switched off and a removed one: nothing' ($fi.Count -eq 7 -and -not $fi.good -and -not $fi.off -and -not $fi.gone) (@($fi.Keys) -join ', ')
    Check 'extensions: a policy is normal on a managed computer' (-not @(Get-ExtensionFindings @($by.forced) $true).Count)
    & $save (Join-Path $u 'AppData\Roaming\Mozilla\Firefox\Profiles\x.default\extensions.json') @{ addons = @(
            @{ id = 'a@x'; type = 'extension'; location = 'app-profile'; signedState = 2; active = $true; version = '1'; defaultLocale = @{ name = 'Signed' }; userPermissions = @{ permissions = @('cookies'); origins = @('<all_urls>') } }
            @{ id = 'b@x'; type = 'extension'; location = 'app-profile'; signedState = 0; active = $true; version = '1'; defaultLocale = @{ name = 'Unsigned' } }
            @{ id = 'c@x'; type = 'theme'; location = 'app-profile'; active = $true }
            @{ id = 'd@x'; type = 'extension'; location = 'app-builtin-addons'; active = $true }) }
    $x = @(Get-FirefoxExtensions $u 'ann')
    $r = @(Get-ExtensionFindings $x $false)
    Check 'extensions: Firefox, only the one without a signature' ($x.Count -eq 2 -and $x[0].Access -match 'cookies' -and $r.Count -eq 1 -and $r[0].Item -match 'Unsigned' -and $r[0].Severity -eq 'review') "$($x.Count) $($r.Count)"
    Check 'extensions: no browsers, no error' (@(Get-ChromiumProfiles (Join-Path $tmp 'nobody')).Count -eq 0 -and @(Get-FirefoxExtensions (Join-Path $tmp 'nobody') 'x').Count -eq 0)
    Check 'a shortcut that loads an extension' ((Get-ShortcutExtension 'C:\Program Files\Google\Chrome\Application\chrome.exe' '--load-extension="C:\Users\a b\AppData\x" --flag') -eq 'C:\Users\a b\AppData\x' -and -not (Get-ShortcutExtension 'C:\x\chrome.exe' '--profile-directory=Default') -and -not (Get-ShortcutExtension 'C:\x\notepad.exe' '--load-extension=C:\x'))
    $hi = { param($Cat) [pscustomobject]@{ Severity = 'high'; Category = $Cat; Item = 'x'; Detail = 'y' } }
    Check 'the steps tell how to remove an extension' (((Get-CleanSteps @(& $hi 'Розширення браузера')) -join ' ') -match 'chrome://extensions' -and ((Get-CleanSteps @(& $hi 'Процес')) -join ' ') -notmatch 'chrome://extensions')

    # ---------------------------------------------------------------- entries without a file, empty fields
    $IsAdmin = $true
    Check 'a missing file is not called "unsigned"' ((Get-SigText 'Missing') -eq 'файлу вже немає' -and (Get-SigText 'NotSigned') -eq 'без підпису' -and (Get-LeftoverText 'C:\Users\zz\a.exe' 'cmd') -match 'від видаленої програми')
    $IsAdmin = $false
    Check 'without administrator rights the file of another user is only not visible' ((Get-LeftoverText 'C:\Users\zz-nobody\a.exe' 'cmd') -match 'не видно' -and (Get-LeftoverText (Join-Path $env:USERPROFILE 'a.exe') 'cmd') -match 'видаленої')
    $hr = { param($P, $Hard = $false, $Sig = 'NotSigned') [pscustomobject]@{ Path = $P; HiddenAndSystem = $Hard; Signature = $Sig; Created = '2024-01-09 00:53'; SizeMB = 1 } }
    $old = @('A\a.exe', 'B\b.exe', 'C\D\c.js', 'C\D\d.js' | ForEach-Object { & $hr "C:\Users\old\AppData\Local\$_" })
    $h = @(Group-HiddenRows ($old + @((& $hr 'C:\ProgramData\Setup\svchost.exe' $true), (& $hr 'C:\Users\old\AppData\Local\E\signed.exe' $false 'Valid'), (& $hr 'C:\ProgramData\one.exe'))))
    Check 'hidden files of an old profile are one line; a hidden system file is never in it' ($h.Count -eq 1 -and $h[0].Root -eq 'C:\Users\old\AppData' -and $h[0].Rows.Count -eq 4) "$($h.Count) $($h[0].Rows.Count)"
    Check 'several hidden files in one folder stay apart' (@(Group-HiddenRows @('x\a.exe', 'x\b.exe', 'x\c.exe' | ForEach-Object { & $hr "C:\ProgramData\$_" })).Count -eq 0)
    $f = { param($Sev, $Cat, $Item, $Detail = '') [pscustomobject]@{ Severity = $Sev; Category = $Cat; Item = $Item; Detail = $Detail } }
    $was = [pscustomobject]@{ Time = [datetime]'2026-12-22'; Admin = $true; Rev = 2; Rows = @((& $f 'review' 'Автозапуск' 'Run: gone' 'програма без підпису (Missing) у папці користувача'), (& $f 'review' 'Прихована програма' 'C:\Users\old\AppData\Local\A\a.exe'), (& $f 'review' 'Служба' 'x' 'файл служби без дійсного підпису (NotSigned)')) }
    $d = Compare-SecRuns @((& $f 'review' 'Прихована програма' 'C:\Users\old\AppData (кілька файлів)'), (& $f 'review' 'Розширення браузера' 'Chrome (a): x'), (& $f 'review' 'Енергія програм' 'Майнер: C:\x')) @($was)
    Check 'comparison with an older version: what is only told in another way is neither gone nor new' ($d.Gone.Count -eq 1 -and $d.Gone[0].Item -eq 'x' -and $d.New.Count -eq 0 -and $d.Unchecked.Count -eq 2) "gone $($d.Gone.Count), new $($d.New.Count), unchecked $($d.Unchecked.Count)"
    $was.Rev = 3; $was.Rows = @(& $f 'review' 'Енергія програм' 'Майнер: C:\x')
    Check 'comparison: the energy history empties by itself, that is not "gone"' ((Compare-SecRuns @() @($was)).Gone.Count -eq 0)
    $empty = [pscustomobject]@{ Device = '/dev/sda (nvme)'; Model = $null; Media = 'SSD'; Passed = $null; TempC = $null; TempWarnC = $null; UsedPct = $null; SparePct = $null; PowerOnHours = $null; PowerCycles = $null; UnsafeShutdowns = $null; MediaErrors = $null; ErrLogEntries = $null; WarnTempMin = $null; CritTempMin = $null; WrittenTB = ''; Reallocated = $null; Pending = $null; Uncorrectable = $null; CrcErrors = $null; Messages = 'Read failed' }
    Check 'a drive that said nothing: one short line with the reason' ((Get-SmartLine $empty) -eq 'SMART /dev/sda (nvme) | диск не віддав своїх даних: Read failed') (Get-SmartLine $empty)
    $full = $empty.PSObject.Copy(); $full.Model = 'X1'; $full.Passed = $true; $full.TempC = 40; $full.UsedPct = 0; $full.PowerOnHours = 10; $full.MediaErrors = 0
    Check 'a drive that said a part: only that part, zero is a value' ((Get-SmartLine $full) -eq 'SMART /dev/sda (nvme) | X1 (SSD) | перевірку SMART пройдено: так | температура 40 °C | ресурс використано 0% | працював 10 год | помилок носія 0') (Get-SmartLine $full)
    $full.Passed = $false
    Check 'a drive that failed its own check' ((Get-SmartLine $full) -match 'пройдено: НІ')
} finally { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue }
if ($fail) { Write-Host "$fail check(s) failed" -ForegroundColor Red; exit 1 }
'one-off conclusions: all checks passed'
