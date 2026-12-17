#requires -Version 5.1
# Decoding of unexpected shutdowns (Kernel-Power 41 + EventLog 6008) and disk errors, on the values of a real
# laptop: KP41 at 09:17:36 with no blue screen, the previous session ending at 08:52:51, event 51 on Harddisk1
# while the only internal disk is disk 0.
$ErrorActionPreference = 'Stop'
$Root = Split-Path -Parent $PSScriptRoot
. (Join-Path $Root 'mailer.ps1')

$fail = 0
function Check([string]$Name, [bool]$Ok, [string]$Got = '') {
    if ($Ok) { Write-Host "ok   $Name" } else { Write-Host "FAIL $Name  $Got" -ForegroundColor Red; $script:fail++ }
}

function New-FakeEvent([int]$Id, [datetime]$Time, [string]$Provider, $Names, $Values, [string]$Message = '') {
    $ns = 'http://schemas.microsoft.com/win/2004/08/events/event'
    $data = for ($i = 0; $i -lt @($Values).Count; $i++) {
        $v = $Values[$i]
        $txt = if ($v -is [byte[]]) { -join ($v | ForEach-Object { $_.ToString('X2') }) } else { [Security.SecurityElement]::Escape([string]$v) }
        if ($Names) { '<Data Name="{0}">{1}</Data>' -f $Names[$i], $txt } else { '<Data>{0}</Data>' -f $txt }
    }
    $xml = '<Event xmlns="{0}"><System><EventID>{1}</EventID></System><EventData>{2}</EventData></Event>' -f $ns, $Id, (-join $data)
    $props = @($Values | ForEach-Object { [pscustomobject]@{ Value = $_ } })
    $o = [pscustomobject]@{ Id = $Id; TimeCreated = $Time; ProviderName = $Provider; Properties = $props; Message = $Message }
    $o | Add-Member -MemberType ScriptMethod -Name ToXml -Value ([scriptblock]::Create("'" + $xml.Replace("'", "''") + "'"))
    $o
}

$kpNames = 'BugcheckCode', 'BugcheckParameter1', 'BugcheckParameter2', 'BugcheckParameter3', 'BugcheckParameter4', 'SleepInProgress',
    'PowerButtonTimestamp', 'BootAppStatus', 'Checkpoint', 'ConnectedStandbyInProgress', 'SystemSleepTransitionsToOn', 'CsEntryScenarioInstanceId',
    'BugcheckInfoFromEFI', 'CheckpointStatus', 'CsEntryScenarioInstanceIdV2', 'LongPowerButtonPressDetected', 'LidReliability',
    'InputSuppressionState', 'PowerButtonSuppressionState', 'LidState', 'WHEABootErrorCount'
$kpVals = '0;0;0;0;0;0;0;0;16;false;3;17;false;0;17;false;false;0;0;1;0' -split ';'
$boot = [datetime]'2026-12-17 09:17:36'
$kp = New-FakeEvent 41 $boot 'Microsoft-Windows-Kernel-Power' $kpNames $kpVals

# 6008 as Windows writes it: localized time and date (with direction marks), then a local SYSTEMTIME and a UTC one
$bytes = [byte[]](234, 7, 12, 0, 4, 0, 17, 0, 8, 0, 52, 0, 51, 0, 147, 2, 234, 7, 12, 0, 4, 0, 17, 0, 6, 0, 52, 0, 51, 0, 147, 2)
$e6008 = New-FakeEvent 6008 ([datetime]'2026-12-17 09:17:49') 'EventLog' $null @('8:52:51', ([string][char]0x200E + '17.' + [char]0x200E + '12.' + [char]0x200E + '2026'), '', '', '332735', '', '', $bytes)

$f = Get-EventFields $kp
Check 'fields by name' ($f.Count -eq 21 -and $f.Checkpoint -eq '16' -and $f.LidState -eq '1' -and $f.SystemSleepTransitionsToOn -eq '3') ($f | Out-String)

$t = Get-6008Time $e6008
Check '6008 time from SYSTEMTIME' ($t -eq [datetime]'2026-12-17 08:52:51') ([string]$t)
$noBytes = New-FakeEvent 6008 ([datetime]'2026-12-17 09:17:49') 'EventLog' $null @('8:52:51', ([string][char]0x200E + '12/17/2026'), '', '')
$t2 = Get-6008Time $noBytes
Check '6008 time from text, marks removed' ($null -ne $t2 -and $t2.Hour -eq 8 -and $t2.Minute -eq 52 -and $t2.Second -eq 51) ([string]$t2)

$i = Get-ShutdownInfo $kp @($e6008)
Check 'no blue screen' ($i.Bugcheck -eq 0 -and $i.Text -match 'синього екрана не було') $i.Text
Check 'power button not used' (-not $i.PowerButton -and -not $i.LongPress -and $i.Text -match 'натискання кнопки живлення Windows не зафіксувала') $i.Text
Check 'not while going to sleep' ($i.SleepState -eq 0 -and $i.Text -match 'не під час переходу в сон') $i.Text
Check 'previous session end 08:52:51' ($i.LastAlive -eq [datetime]'2026-12-17 08:52:51' -and $i.Text -match 'обірвався 17\.12 о 08:52:51' -and $i.Text -match '25 хв потому') $i.Text
Write-Host ('     ' + $i.Text)

# without its 6008 event (a 6008 from another boot is not taken)
$i0 = Get-ShutdownInfo $kp @(New-FakeEvent 6008 ([datetime]'2026-12-10 10:00:00') 'EventLog' $null @('9:00:00', '10.12.2026', '', '', '1', '', '', $bytes))
Check 'other boot 6008 ignored' ($null -eq $i0.LastAlive -and $i0.Text -match 'Windows не записала') $i0.Text

# a blue screen while going to sleep, with the power button held
$v2 = $kpVals.Clone(); $v2[0] = '308'; $v2[5] = '3'; $v2[6] = '134095006000000000'; $v2[15] = 'true'
$i2 = Get-ShutdownInfo (New-FakeEvent 41 $boot 'Microsoft-Windows-Kernel-Power' $kpNames $v2) @()
Check 'bugcheck 0x134... named' ($i2.Bugcheck -eq 308 -and $i2.Text -match 'код 0x134') $i2.Text
Check 'long press' ($i2.LongPress -and $i2.Text -match 'тримали довго') $i2.Text
Check 'sleep S3' ($i2.Text -match 'переходу в сон \(S3\)') $i2.Text
$v3 = $kpVals.Clone(); $v3[0] = '292'
$i3 = Get-ShutdownInfo (New-FakeEvent 41 $boot 'Microsoft-Windows-Kernel-Power' $kpNames $v3) @()
Check 'WHEA bugcheck explained' ($i3.Text -match 'WHEA_UNCORRECTABLE_ERROR' -and $i3.Text -match 'апаратна') $i3.Text

# disk events
$now = @([pscustomobject]@{ Number = 0; Model = 'UMIS RPETJ512MGE2QDQ'; Bus = 'NVMe'; Media = 'SSD'; SizeGB = 477 })
$e51 = New-FakeEvent 51 ([datetime]'2026-12-17 09:55:54') 'disk' $null @('\Device\Harddisk1\DR2', '3', '1') 'An error was detected on device \Device\Harddisk1\DR2 during a paging operation.'
$lab = Get-DiskEventLabel $e51 $now
Check 'unknown disk 1 = removable' ($lab -match '^диск 1, зараз не підключений' -and $lab -match 'флешка' -and $lab -match 'UMIS') $lab
Write-Host ('     ' + $lab)
$known = @([pscustomobject]@{ Number = 1; Model = 'SanDisk Ultra'; Bus = 'USB'; Media = 'SSD'; SizeGB = 29; Last = [datetime]'2026-12-17 09:50:00'; Gone = $false }, [pscustomobject]@{ Number = 1; Model = 'Kingston DT'; Bus = 'USB'; Media = 'SSD'; SizeGB = 16; Last = [datetime]'2026-12-17 10:30:00'; Gone = $false })
$lab2 = Get-DiskEventLabel $e51 $now $known
Check 'known USB stick named' ($lab2 -match 'USB-накопичувач' -and $lab2 -match 'SanDisk Ultra' -and $lab2 -match 'відʼєднаний') $lab2
$e0 = New-FakeEvent 153 ([datetime]'2026-12-17 10:00:00') 'stornvme' $null @('\Device\RaidPort0', '1') 'The IO operation at logical block address 0x1 for Disk 0 (PDO name: \Device\00000030) was retried.'
$lab3 = Get-DiskEventLabel (New-FakeEvent 7 ([datetime]'2026-12-17 10:00:00') 'disk' $null @('\Device\Harddisk0\DR0')) $now
Check 'internal SSD named' ($lab3 -match 'внутрішній SSD UMIS' -and $lab3 -match 'NVMe') $lab3
Check 'RaidPort' ((Get-DiskEventLabel $e0 $now) -match 'RaidPort0') (Get-DiskEventLabel $e0 $now)
$inv = Get-DiskInventory
$hist = Get-DiskHistory (Get-Date).AddDays(-40)
$n1006 = @(Get-WinEvent -FilterHashtable @{ LogName = 'Microsoft-Windows-Partition/Diagnostic'; Id = 1006; StartTime = (Get-Date).AddDays(-40) } -MaxEvents 500 -ErrorAction SilentlyContinue).Count
Check 'disk history readable' (@($hist).Count -ge 1 -or $n1006 -eq 0) ("$(@($hist).Count) of $n1006")
Write-Host ('     history: ' + ((@($hist | Sort-Object Last | Select-Object -Last 3 | ForEach-Object { '{0}={1}/{2}' -f $_.Number, $_.Model, $_.Bus })) -join '; '))
Check 'disk inventory of this PC' (@($inv).Count -ge 1 -and @($inv)[0].Model) (@($inv) | Out-String)

# monitor.ps1: the last minute of its own data before a shutdown (function taken out of the script by its syntax tree)
$ast = [Management.Automation.Language.Parser]::ParseFile((Join-Path $Root 'monitor.ps1'), [ref]$null, [ref]$null)
foreach ($n in 'Get-Num', 'F', 'ConvertTo-Time', 'Format-Time', 'Import-Period', 'Get-CrashContext') {
    $fd = $ast.FindAll({ param($a) $a -is [Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq $n }, $true) | Select-Object -First 1
    if (-not $fd) { throw "monitor.ps1 has no function $n" }
    . ([scriptblock]::Create($fd.Extent.Text))
}
$Inv = [Globalization.CultureInfo]::InvariantCulture; $Uk = [Globalization.CultureInfo]::GetCultureInfo('uk-UA'); $TimeFmt = 'yyyy-MM-dd HH:mm:ss'; $zoneFlat = $true
$DataDir = Join-Path ([IO.Path]::GetTempPath()) ('hd-ev-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
New-Item -ItemType Directory -Path $DataDir | Out-Null
try {
    $s = @('Time,CpuPct,FreqMHz,ZoneC,PkgW,Power,BattPct,App,Top')
    $se = @('Time,CpuC,PkgW,CpuMHz,FanRpm,EcC,Limits')
    $t0 = [datetime]'2026-12-17 08:50:00'
    for ($k = 0; $k -le 17; $k++) {
        $tt = $t0.AddSeconds(10 * $k).ToString('yyyy-MM-dd HH:mm:ss', $Inv)
        $s += '{0},{1},{2},27.8,{3},battery,{4},WINWORD,MsMpEng:{5} WINWORD:3' -f $tt, (20 + $k), (1400 + 10 * $k), (9 + $k % 3), (12 - [int]($k / 6)), (10 + $k)
        $se += '{0},{1},{2},2900,{3},,' -f $tt, (80 + [int]($k / 3)), (9 + $k % 3), $(if ($k -ge 12) { 0 } else { 3900 })
    }
    [IO.File]::WriteAllLines((Join-Path $DataDir 'samples-2026-12-17.csv'), $s)
    [IO.File]::WriteAllLines((Join-Path $DataDir 'sensors-2026-12-17.csv'), $se)
    $ctx = Get-CrashContext ([pscustomobject]@{ Boot = $boot; LastAlive = [datetime]'2026-12-17 08:52:51' })
    Write-Host ('     ' + $ctx)
    Check 'context: last minute, up to the last sample' ($ctx -match 'до 08:52:50' -and $ctx -match 'процесор 31–37%') $ctx
    Check 'context: CPU sensor, fan, watts' ($ctx -match 'температура процесора 84–86 °C' -and $ctx -match 'вентилятор 0–3' -and $ctx -match 'Вт') $ctx
    Check 'context: flat ACPI zone left out' ($ctx -notmatch 'термозона') $ctx
    Check 'context: battery and top process' ($ctx -match 'від батареї, заряд 9%' -and $ctx -match 'MsMpEng 24%' -and $ctx -match 'WINWORD') $ctx
    $ctx2 = Get-CrashContext ([pscustomobject]@{ Boot = [datetime]'2026-12-17 11:00:00'; LastAlive = [datetime]'2026-12-17 10:40:00' })
    Check 'context: monitor not running then' ($ctx2 -match 'не працював' -and $ctx2 -match '08:52:50') $ctx2
    $ctx3 = Get-CrashContext ([pscustomobject]@{ Boot = [datetime]'2026-12-16 11:00:00'; LastAlive = $null })
    Check 'context: no data at all' ($ctx3 -match 'не працював') $ctx3
} finally { Remove-Item -LiteralPath $DataDir -Recurse -Force -ErrorAction SilentlyContinue }
if ($fail) { Write-Host "$fail check(s) failed" -ForegroundColor Red; exit 1 }
Write-Host 'all event checks passed'
