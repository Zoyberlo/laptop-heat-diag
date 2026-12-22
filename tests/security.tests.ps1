#requires -Version 5.1
# Security checks on made-up traces of a trojan miner (there is no infected laptop to try on):
#   heat-diag.ps1  policies that forbid antiviruses, closed folders, hidden programs, hidden users, remote control
#                  programs, the comparison with earlier runs, the steps after a finding.
#   monitor.ps1    a program that stops working while Task Manager is open.
# Registry keys are made under a test key in HKCU, files in a temporary folder; both are removed at the end.
$ErrorActionPreference = 'Stop'
$Root = Split-Path -Parent $PSScriptRoot
$fail = 0
function Check([string]$Name, [bool]$Ok, [string]$Got = '') {
    if ($Ok) { Write-Host "ok   $Name" } else { Write-Host "FAIL $Name  $Got" -ForegroundColor Red; $script:fail++ }
}
function Import-FromScript([string]$File, [string[]]$Functions, [string[]]$Variables) {
    $ast = [Management.Automation.Language.Parser]::ParseFile((Join-Path $Root $File), [ref]$null, [ref]$null)
    foreach ($n in $Functions) {
        $fd = $ast.FindAll({ param($a) $a -is [Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq $n }, $true) | Select-Object -First 1
        if (-not $fd) { throw "$File has no function $n" }
        $fd.Extent.Text
    }
    foreach ($n in $Variables) {
        $as = $ast.FindAll({ param($a) $a -is [Management.Automation.Language.AssignmentStatementAst] -and $a.Left.Extent.Text -eq ('$' + $n) }, $false) | Select-Object -First 1
        if (-not $as) { throw "$File does not set `$$n" }
        $as.Extent.Text
    }
}
foreach ($t in Import-FromScript 'heat-diag.ps1' @('Format-When', 'Short', 'Get-RegList', 'Get-AppLockerDeny', 'Get-LaunchBlocks', 'Get-SidName', 'Get-ClosedFolders', 'Get-FirewallAvBlocks',
        'Get-FailedInstalls', 'Find-HiddenPrograms', 'Get-AccountFindings', 'Get-RemoteTools', 'Get-SecKey', 'Get-SecIndex', 'Get-SecHistory', 'Compare-SecRuns', 'Get-CleanSteps', 'Format-SecItems', 'Test-Cured') @('AvRx', 'RemoteTools', 'SecRev', 'SecNewIn')) { . ([scriptblock]::Create($t)) }
foreach ($t in Import-FromScript 'monitor.ps1' @('ConvertTo-Time', 'Get-Plural', 'New-HideWatch', 'Get-HideShare', 'Get-HideMean', 'Get-HideCandidate', 'Step-HideWatch', 'Get-HideSection') @()) { . ([scriptblock]::Create($t)) }
$Inv = [Globalization.CultureInfo]::InvariantCulture; $TimeFmt = 'yyyy-MM-dd HH:mm:ss'

$id = [guid]::NewGuid().ToString('N').Substring(0, 8)
$tmp = Join-Path ([IO.Path]::GetTempPath()) "hd-sec-$id"
$reg = "HKCU:\Software\HeatDiagTest-$id"
New-Item -ItemType Directory -Path $tmp | Out-Null
$closed = Join-Path $tmp 'pd\ESET'
try {
    # ---------------------------------------------------------------- names of antiviruses
    foreach ($n in 'avast_free_setup.exe', 'AVG', 'KVRT.exe', 'cureit.exe', 'Dr.Web', 'DrWeb', 'ESET', 'eset_nod32.exe', 'Malwarebytes', 'mbsetup.exe', 'Kaspersky Lab', '360TotalSecurity', 'autoruns64.exe', 'AVZ', 'Norton') { Check "antivirus name: $n" ($n -match $AvRx) }
    foreach ($n in 'Preset Manager', 'Reset', 'AppData', 'Steam', 'Lenovo', 'Average', 'WindowsApps', 'Realtek', 'Common Files', 'Package Cache', 'Navigator') { Check "not an antivirus: $n" ($n -notmatch $AvRx) ([string]$Matches[0]) }

    # ---------------------------------------------------------------- policies that forbid starting programs
    function Set-Reg([string]$Sub, [hashtable]$Values) { $k = Join-Path $reg $Sub; New-Item -Path $k -Force | Out-Null; foreach ($v in $Values.Keys) { New-ItemProperty -LiteralPath $k -Name $v -Value $Values[$v] -Force | Out-Null } }
    New-Item -Path $reg -Force | Out-Null
    Check 'no policies: nothing found' (@(Get-LaunchBlocks @($reg)).Count -eq 0)
    $ex = 'SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\Explorer'
    Set-Reg "$ex\DisallowRun" @{ '1' = 'eset_installer.exe'; '2' = 'KVRT.exe' }
    Set-Reg $ex @{ NoDriveTypeAutoRun = 145 }
    # (New-Item -Force on an existing key empties it: the list is written again after its parent)
    Set-Reg "$ex\DisallowRun" @{ '1' = 'eset_installer.exe'; '2' = 'KVRT.exe' }
    Check 'a list without the switch forbids nothing' (@(Get-LaunchBlocks @($reg)).Count -eq 0)
    New-ItemProperty -LiteralPath (Join-Path $reg $ex) -Name DisallowRun -Value 1 -Force | Out-Null
    $b = @(Get-LaunchBlocks @($reg))
    Check 'DisallowRun found with both programs' ($b.Count -eq 1 -and $b[0].Kind -eq 'DisallowRun' -and (($b[0].Programs | Sort-Object) -join ',') -eq 'eset_installer.exe,KVRT.exe') ($b | Out-String)
    $srp = 'SOFTWARE\Policies\Microsoft\Windows\Safer\CodeIdentifiers'
    Set-Reg $srp @{ authenticodeenabled = 0 }
    Check 'SRP key without rules (every Windows has it) is fine' (@(Get-LaunchBlocks @($reg)).Count -eq 1)
    Set-Reg "$srp\0\Paths\{11111111-1111-1111-1111-111111111111}" @{ ItemData = 'C:\Program Files\AVAST Software' }
    Set-Reg "$srp\262144\Paths\{22222222-2222-2222-2222-222222222222}" @{ ItemData = 'C:\Windows' }
    $b = @(Get-LaunchBlocks @($reg) | Where-Object { $_.Kind -eq 'Srp' })
    Check 'SRP: only the forbidden path' ($b.Count -eq 1 -and ($b[0].Programs -join ',') -eq 'C:\Program Files\AVAST Software') ($b | Out-String)
    New-ItemProperty -LiteralPath (Join-Path $reg $srp) -Name DefaultLevel -Value 0 -Force | Out-Null
    Check 'SRP: everything forbidden by default' (@(Get-LaunchBlocks @($reg) | Where-Object { $_.Kind -eq 'SrpDefault' }).Count -eq 1)
    $rule = { param($Action, $Cond) '<FilePublisherRule Id="x" Name="rule name" Description="" UserOrGroupSid="S-1-1-0" Action="{0}"><Conditions>{1}</Conditions></FilePublisherRule>' -f $Action, $Cond }
    $pub = '<FilePublisherCondition PublisherName="O=KASPERSKY LAB" ProductName="*" BinaryName="*"><BinaryVersionRange LowSection="*" HighSection="*" /></FilePublisherCondition>'
    $al = 'SOFTWARE\Policies\Microsoft\Windows\SrpV2'
    Set-Reg "$al\Exe\a" @{ Value = (& $rule 'Deny' $pub) }
    Set-Reg "$al\Exe\b" @{ Value = (& $rule 'Allow' '<FilePathCondition Path="*" />') }
    Set-Reg "$al\Exe\c" @{ Value = (& $rule 'Deny' '<FilePathCondition Path="%OSDRIVE%\ProgramData\Doctor Web\*" />') }
    $b = @(Get-LaunchBlocks @($reg) | Where-Object { $_.Kind -eq 'AppLocker' })
    Check 'AppLocker: denied publisher and path, not the allowed one' ($b.Count -eq 1 -and $b[0].Programs.Count -eq 2 -and ($b[0].Programs -join '|') -match 'KASPERSKY' -and ($b[0].Programs -join '|') -match 'Doctor Web') ($b | Out-String)
    New-ItemProperty -LiteralPath (Join-Path $reg "$al\Exe") -Name EnforcementMode -Value 0 -Force | Out-Null
    Check 'AppLocker in audit mode forbids nothing' (@(Get-LaunchBlocks @($reg) | Where-Object { $_.Kind -eq 'AppLocker' }).Count -eq 0)
    Check 'AppLocker: broken text is skipped' (@(Get-AppLockerDeny '<oops').Count -eq 0 -and @(Get-AppLockerDeny '').Count -eq 0)

    # ---------------------------------------------------------------- closed folders
    New-Item -ItemType Directory -Force -Path $closed, (Join-Path $tmp 'pd\Normal'), (Join-Path $tmp 'pd\NoDelete') | Out-Null
    $everyone = New-Object Security.Principal.SecurityIdentifier 'S-1-1-0'
    $deny = { param($Path, $Rights) $a = [IO.Directory]::GetAccessControl($Path, 'Access'); $a.AddAccessRule((New-Object Security.AccessControl.FileSystemAccessRule $everyone, $Rights, 'Deny')); [IO.Directory]::SetAccessControl($Path, $a) }
    & $deny (Join-Path $tmp 'pd\NoDelete') 'Delete'
    & $deny $closed 'ListDirectory, CreateFiles'
    $c = @(Get-ClosedFolders @((Join-Path $tmp 'pd'), (Join-Path $tmp 'none'), ''))
    Check 'only the folder closed for reading and writing' ($c.Count -eq 1 -and $c[0].Path -eq $closed -and $c[0].Deny -and $c[0].Who -eq 'усім') ($c | Out-String)
    & $deny (Join-Path $tmp 'pd') 'CreateFiles'
    Check 'a rule on the parent is reported there' (@(Get-ClosedFolders @((Join-Path $tmp 'pd')) | Where-Object { $_.Path -eq (Join-Path $tmp 'pd') }).Count -eq 1)

    # ---------------------------------------------------------------- firewall
    $fw = 'v2.30|Action=Block|Active=TRUE|Dir=Out|App=C:\Program Files\ESET\ekrn.exe|Name=x|', 'v2.30|Action=Block|Active=TRUE|Dir=In|App=C:\Program Files\ESET\ekrn.exe|Name=x|',
        'v2.30|Action=Block|Active=FALSE|Dir=Out|App=C:\AVG\a.exe|Name=x|', 'v2.30|Action=Allow|Active=TRUE|Dir=Out|App=C:\AVG\a.exe|Name=x|', 'v2.30|Action=Block|Active=TRUE|Dir=Out|App=C:\Games\g.exe|Name=g|'
    Check 'firewall: only an active outgoing block of an antivirus' ((@(Get-FirewallAvBlocks $fw) -join ',') -eq 'C:\Program Files\ESET\ekrn.exe') (@(Get-FirewallAvBlocks $fw) -join ',')

    # ---------------------------------------------------------------- failed installs
    $t0 = Get-Date
    $rows = @(@('Good', 0, 1), @('Fixed', 1603, 1), @('Fixed', 0, 2), @('Bad', 1603, 1), @('Bad', 1603, 2), @('Cancelled', 1602, 1), @('Policy', 1625, 1)) | ForEach-Object { [pscustomobject]@{ Product = $_[0]; Code = [string]$_[1]; Time = $t0.AddMinutes($_[2]) } }
    $f = @(Get-FailedInstalls $rows)
    Check 'installs: failed and not repaired later' ((($f | ForEach-Object { '{0}{1}x{2}' -f $_.Product, $_.Code, $_.N } | Sort-Object) -join ',') -eq 'Bad1603x2,Policy1625x1') ($f | Out-String)

    # ---------------------------------------------------------------- hidden programs
    $h = Join-Path $tmp 'hid'
    New-Item -ItemType Directory -Force -Path "$h\Sys\deep", "$h\Package Cache\x", "$h\a\b\c\d", "$h\plain" | Out-Null
    foreach ($p in 'plain\visible.exe', 'plain\hidden.exe', 'plain\both.exe', 'plain\hidden.txt', 'Sys\deep\inside.exe', 'Package Cache\x\setup.exe', 'a\b\c\three.exe', 'a\b\c\d\four.exe') { [IO.File]::WriteAllText("$h\$p", 'not a program') }
    $set = { param($Path, $Attr) (Get-Item -LiteralPath $Path -Force).Attributes = $Attr }
    & $set "$h\plain\hidden.exe" 'Hidden'; & $set "$h\plain\both.exe" 'Hidden, System'; & $set "$h\plain\hidden.txt" 'Hidden, System'; & $set "$h\a\b\c\three.exe" 'Hidden'; & $set "$h\a\b\c\d\four.exe" 'Hidden'
    & $set "$h\Package Cache\x\setup.exe" 'Hidden, System'; & $set "$h\Sys" 'Hidden, System, Directory'
    $x = @(Find-HiddenPrograms @($h, '', "$h\none") 3 30)
    $names = ($x | ForEach-Object { '{0}:{1}' -f (Split-Path $_.Path -Leaf), $_.Hard } | Sort-Object) -join ','
    Check 'hidden programs, also inside a hidden folder, down to the third level' ($names -eq 'both.exe:True,hidden.exe:False,inside.exe:True,three.exe:False') $names
    $HiddenCut = $false
    $null = @(Find-HiddenPrograms @($h) 3 0)
    Check 'the search says when it ran out of time' $HiddenCut

    # ---------------------------------------------------------------- users and remote control
    $pre = 'S-1-5-21-1-2-3-'
    $u = { param($Name, $Rid, $On) [pscustomobject]@{ Name = $Name; Sid = $pre + $Rid; Enabled = $On } }
    $users = (& $u 'Administrator' 500 $false), (& $u 'Guest' 501 $true), (& $u 'Lenovo' 1001 $true), (& $u 'John' 1002 $true), (& $u 'UpdatusUser' 1003 $true), (& $u 'Old' 1004 $false), (& $u 'Helper' 1005 $true)
    $a = @(Get-AccountFindings $users @(($pre + 1001), ($pre + 1002)) @('John', 'UpdatusUser', 'Old') @{ ($pre + 1005) = 'створено 2026-12-20 10:00' })
    $got = ($a | ForEach-Object { '{0}:{1}' -f $_.Severity, ($_.Item -replace '^.*: ', '') }) -join ','
    Check 'users: guest, a hidden administrator, a new one; not the owner, a disabled or a driver''s user' ($got -eq 'review:Guest,high:John,review:Helper') $got
    Check 'the built-in administrator when enabled' (@(Get-AccountFindings @(& $u 'Administrator' 500 $true) @() @() @{}).Count -eq 1)
    $r = @(Get-RemoteTools @('app|AnyDesk', 'service|AnyDesk AnyDesk Service "C:\Program Files (x86)\AnyDesk\AnyDesk.exe"', 'service|RManService TektonIT C:\ProgramData\x\rutserv.exe', 'process|explorer', 'app|Radmin VPN', 'app|LogMeIn Hamachi'))
    $got = ($r | ForEach-Object { '{0}:{1}' -f $_.Name, $_.Hidden }) -join ','
    Check 'remote control: AnyDesk installed, RMS brought along, VPNs left out' ($got -eq 'AnyDesk:False,Remote Manipulator System (RMS):True') $got

    # ---------------------------------------------------------------- before and after
    $s = { param($Sev, $Cat, $Item) [pscustomobject]@{ Severity = $Sev; Category = $Cat; Item = $Item; Detail = '' } }
    $pc = 'PC-1'; $dir = Join-Path $tmp 'reports'
    $save = {
        param($Stamp, $Rows, $Rev, $Adm)
        $d = Join-Path $dir "${pc}_$Stamp"; New-Item -ItemType Directory -Force -Path $d | Out-Null
        $t = "Права адміністратора : $Adm`r`n" + $(if ($Rev) { "Перелік перевірок безпеки: $Rev`r`n" })
        [IO.File]::WriteAllText("$d\summary.txt", $t, (New-Object Text.UTF8Encoding $true))
        if ($Rows) { $Rows | Export-Csv "$d\security_findings.csv" -NoTypeInformation -Encoding UTF8 }
    }
    Check 'the first run has nothing to compare with' ($null -eq (Compare-SecRuns @() @(Get-SecHistory @($dir) $pc '')))
    & $save '20261201-100000' @((& $s 'high' 'Процес' 'xmrig.exe (pid 11)'), (& $s 'high' 'Служба' 'EvilSvc_1a2b3c')) 0 'так'
    & $save '20261205-100000' @((& $s 'high' 'Служба' 'EvilSvc_1a2b3c'), (& $s 'review' 'Мережа' 'TAP-Windows'), (& $s 'high' 'Кеш DNS' 'pool.example')) 0 'так'
    & $save '20261206-100000' @() 2 'ні'
    New-Item -ItemType Directory -Force -Path (Join-Path $dir "${pc}_20261207-100000"), (Join-Path $dir 'OTHER_20261208-100000') | Out-Null   # unfinished, another laptop
    $hist = @(Get-SecHistory @($dir, $dir, (Join-Path $tmp 'none')) $pc '')
    Check 'earlier runs: finished ones of this laptop, newest first' ((($hist | ForEach-Object { '{0:dd}:{1}:{2}' -f $_.Time, $_.Rev, $_.Admin }) -join ',') -eq '06:2:False,05:1:True,01:1:True') (($hist | ForEach-Object { '{0:dd}:{1}:{2}' -f $_.Time, $_.Rev, $_.Admin }) -join ',')
    $hist = @($hist | Where-Object { $_.Admin })
    $now = @((& $s 'high' 'Процес' 'xmrig.exe (pid 99)'), (& $s 'review' 'Мережа' 'TAP-Windows'), (& $s 'high' 'Прихована програма' 'C:\ProgramData\x.exe'), (& $s 'high' 'Автозапуск' 'new'), (& $s 'info' 'Файл hosts' 'x'))
    $d = Compare-SecRuns $now $hist
    $j = { param($Items) (@($Items | ForEach-Object { $_.Item }) | Sort-Object) -join ',' }
    Check 'gone: the service, not the DNS cache' ((& $j $d.Gone) -eq 'EvilSvc_1a2b3c') (& $j $d.Gone)
    Check 'came back: the miner of the first run' ((& $j $d.Back) -eq 'xmrig.exe (pid 99)') (& $j $d.Back)
    Check 'new' ((& $j $d.New) -eq 'new') (& $j $d.New)
    Check 'a check the older version did not have is not "new"' ((& $j $d.Unchecked) -eq 'C:\ProgramData\x.exe') (& $j $d.Unchecked)
    Check 'unchanged' ((& $j $d.Same) -eq 'TAP-Windows') (& $j $d.Same)
    Check 'the same service with another random tail is the same' ((Get-SecKey (& $s 'high' 'Служба' 'EvilSvc_9f8e7d')) -eq (Get-SecKey (& $s 'high' 'Служба' 'EvilSvc_1a2b3c')))
    Check 'a list for the text, the worst first' ((Format-SecItems $now 2) -eq 'Автозапуск: new; Прихована програма: C:\ProgramData\x.exe та ще 3') (Format-SecItems $now 2)
    Check 'every new category is really used by the check' (-not @($SecNewIn[$SecRev] | Where-Object { -not [IO.File]::ReadAllText((Join-Path $Root 'heat-diag.ps1')).Contains(" '$_' ") }).Count)

    # ---------------------------------------------------------------- what to do next
    Check 'no steps without a threat' (@(Get-CleanSteps @((& $s 'review' 'Процес' 'x'), (& $s 'activator' 'Служба' 'kms'), (& $s 'high' 'Продаж інтернет-каналу' 'Bright VPN'))).Count -eq 0)
    $cured = & $s 'high' 'Знахідка Defender' 'Trojan:Win32/X, 2026-12-20 21:45'; $cured.Detail = 'знешкоджено; C:\a.zip'
    $alive = & $s 'high' 'Знахідка Defender' 'Trojan:Win32/Y, 2026-12-20 21:45'; $alive.Detail = 'НЕ знешкоджено; C:\b.exe'
    Check 'no steps for what Defender has already removed, steps for what it has not' (@(Get-CleanSteps @($cured)).Count -eq 0 -and @(Get-CleanSteps @($cured, $alive)).Count -gt 0)
    $st = @(Get-CleanSteps @(& $s 'high' 'Процес' 'x'))
    Check 'steps: offline scan, passwords from another device, check again' ($st.Count -eq 6 -and ($st -join ' ') -match 'автономн' -and ($st -join ' ') -match 'З іншого пристрою' -and ($st -join ' ') -match 'ще раз')
    Check 'steps when antiviruses are blocked and somebody has access' (@(Get-CleanSteps @((& $s 'high' 'Заборона запуску' 'x'), (& $s 'high' 'Чужий доступ' 'y'))).Count -eq 8)

    # ---------------------------------------------------------------- monitor: a program that hides from Task Manager
    # $Plan: letters, one per 10 s sample: b = busy, q = quiet; a capital letter: Task Manager is open
    function Invoke-Plan([string]$Plan, [int]$Idle = 5, [string]$App = 'chrome', [string]$Metric = 'Cpu') {
        $w = New-HideWatch; $t = [datetime]'2026-12-22 12:00:00'; $script:fast = 0
        foreach ($ch in $Plan.ToCharArray()) {
            $busy = "$ch" -eq 'b'   # -eq: any case
            $procs = @{ chrome = 3.0; java = 30.0 }; if ($busy -and $Metric -eq 'Cpu') { $procs['svchost'] = 30.0 }   # java: somebody's steady work
            $gpu = $Metric -eq 'Gpu' -and $busy
            Step-HideWatch $w ([pscustomobject]@{ Time = $t; Gpu = $(if ($gpu) { 60 } else { 2 }); GpuApp = $(if ($gpu) { 'svchost' } else { '' }); App = $App; Idle = $Idle; Procs = $procs; Open = [char]::IsUpper($ch) })
            if ($w.Fast) { $script:fast++ }
            $t = $t.AddSeconds(10)
        }
    }
    $e = @(Invoke-Plan 'bbbbbbQQQQQbbbb')
    Check 'stops with Task Manager open, goes on after it' ($e.Count -eq 1 -and $e[0].What -eq 'svchost: CPU 30->0->30' -and $e[0].Seconds -eq 50) ($e | Out-String)
    Check 'no quicker graphics readings for a processor load' ($fast -eq 0)
    $e = @(Invoke-Plan ('bbbbbbQQQQQ' + 'q' * 20))
    Check 'stopped and did not come back' ($e.Count -eq 1 -and $e[0].What -eq 'svchost: CPU 30->0->0') ($e | Out-String)
    Check 'a load that goes on is no reason' (@(Invoke-Plan 'bbbbbbBBBBBbbbbbb').Count -eq 0)
    Check 'a quiet laptop' (@(Invoke-Plan ('qqqqqqQQQQQ' + 'q' * 20)).Count -eq 0)
    Check 'the program in front (a game under another window)' (@(Invoke-Plan 'bbbbbbQQQQQbbbb' 5 'svchost').Count -eq 0)
    Check 'the load of an idle laptop, dropped when the user came back' (@(Invoke-Plan 'bbbbbbQQQQQbbbb' 400).Count -eq 0)
    Check 'Task Manager opened for a moment' (@(Invoke-Plan 'bbbbbbQQbbbbbb').Count -eq 0)
    Check 'twice in a row gives two' (@(Invoke-Plan 'bbbbbbQQQQQbbbbbbbbbQQQQQbbbb').Count -eq 2)
    $e = @(Invoke-Plan 'bbbbbbQQQQQbbbb' 5 'chrome' 'Gpu')
    Check 'the same on the graphics card' ($e.Count -eq 1 -and $e[0].What -eq 'svchost: GPU 60->0->60') ($e | Out-String)
    Check 'graphics readings every sample meanwhile, then as usual' ($fast -ge 7 -and $fast -le 9) $fast

    # ---------------------------------------------------------------- the table of processes, when the counters are broken
    if (-not ('HeatDiag.ProcTable' -as [type])) { Add-Type -TypeDefinition ([IO.File]::ReadAllText((Join-Path $Root 'HeatDiag.cs'))) }
    $pt = New-Object HeatDiag.ProcTable
    $me = [Diagnostics.Process]::GetCurrentProcess()
    Check 'process table: read' ($pt.Collect())
    $c0 = $me.TotalProcessorTime.TotalSeconds; $sw = [Diagnostics.Stopwatch]::StartNew()
    while ($sw.ElapsedMilliseconds -lt 1500) { $null = [math]::Sqrt(2) }
    $null = $pt.Collect(); $me.Refresh()
    $want = 100 * ($me.TotalProcessorTime.TotalSeconds - $c0) / $sw.Elapsed.TotalSeconds
    $ids = $pt.Read('ProcId'); $i = [array]::IndexOf($ids.Values, [double]$PID)
    $cpu = $pt.Read('ProcCpu'); $mem = $pt.Read('ProcMem')
    Check 'process table: this process by number and name' ($i -ge 0 -and $ids.Names[$i] -eq $me.ProcessName -and $cpu.Names[$i] -eq $me.ProcessName) "$i"
    Check 'process table: its load is that of Windows' ([math]::Abs($cpu.Values[$i] - $want) -lt 15 -and $want -gt 30) ('{0:0} and {1:0}' -f $cpu.Values[$i], $want)
    Check 'process table: private memory in bytes' ($mem.Values[$i] -gt 10MB -and $mem.Values[$i] -le $me.WorkingSet64 * 1.2) ('{0:0} MB' -f ($mem.Values[$i] / 1MB))
    $listed = @(Get-Process | Select-Object -ExpandProperty ProcessName -Unique); $names = @($ids.Names | Select-Object -Unique)
    Check 'process table: the same programs as Get-Process, of every user' (@($listed | Where-Object { $names -notcontains $_ }).Count -le 3 -and $names -contains 'Idle' -and $names -contains 'csrss') ((@($listed | Where-Object { $names -notcontains $_ }) | Select-Object -First 6) -join ',')
    Check 'process table: an unknown key is empty' ($pt.Read('x').Names.Length -eq 0)

    $ep = { param($Day, $What) [pscustomobject]@{ Start = "2026-12-$Day 12:00:00"; Seconds = '50'; Kind = 'hide'; Process = $What } }
    $from = [datetime]'2026-12-22'
    $x = Get-HideSection @((& $ep 20 'svchost: CPU 60->6->58'), (& $ep 22 'svchost: CPU 62->5->60')) $from
    Check 'report: twice with a return is a suspicion' ($x.Suspect -and $x.Flags.Count -eq 1 -and $x.Flags[0] -match '^Схоже на майнер' -and $x.Flags[0] -match 'з 62% до 5%' -and $x.Flags[0] -match '2 рази') ($x.Flags -join '; ')
    $x = Get-HideSection @(& $ep 22 'svchost: GPU 62->5->60') $from
    Check 'report: once is worth a look' (-not $x.Suspect -and $x.Flags.Count -eq 1 -and $x.Flags[0] -match 'збіг' -and $x.Flags[0] -match 'відеоядра') ($x.Flags -join '; ')
    Check 'report: once without a return is nothing' ((Get-HideSection @(& $ep 22 'svchost: CPU 62->5->4') $from).Flags.Count -eq 0)
    Check 'report: nothing new since the last one' ((Get-HideSection @((& $ep 18 'svchost: CPU 60->6->58'), (& $ep 19 'svchost: CPU 62->5->60')) $from).Flags.Count -eq 0)
    Check 'report: no such episodes' ((Get-HideSection @() $from).Flags.Count -eq 0)
} finally {
    if (Test-Path -LiteralPath $reg) { Remove-Item -LiteralPath $reg -Recurse -Force }
    # the "Deny" rules first, or the folders could not be removed
    foreach ($p in (Join-Path $tmp 'pd'), $closed, (Join-Path $tmp 'pd\NoDelete')) {
        if (-not [IO.Directory]::Exists($p)) { continue }
        $a = [IO.Directory]::GetAccessControl($p, 'Access'); $a.RemoveAccessRuleAll((New-Object Security.AccessControl.FileSystemAccessRule (New-Object Security.Principal.SecurityIdentifier 'S-1-1-0'), 'Read', 'Deny')); [IO.Directory]::SetAccessControl($p, $a)
    }
    Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
}
if ($fail) { "$fail check(s) failed"; exit 1 }
'security checks passed'
