# Tests for update.ps1 with a throw-away key and releases served from file:// URLs:
# install + rollback, install + confirmation, replayed/older version, forged signature, foreign key,
# swapped zip, zip-slip entry, a git working tree, and the Program Files layout of the sensor copy.
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
. (Join-Path $root 'update.ps1')
Add-Type -AssemblyName System.IO.Compression

$T = Join-Path ([IO.Path]::GetTempPath()) ('hd-update-tests-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
New-Item -ItemType Directory -Path $T -Force | Out-Null
$Rel = Join-Path $T 'rel'
$HdBase = ([Uri](Join-Path $Rel '.')).AbsoluteUri.TrimEnd('/')    # file:///.../rel
$key = New-Object Security.Cryptography.RSACng 3072
$HdKey = $key.ToXmlString($false)
$fails = 0
function Check([string]$Name, [bool]$Ok, [string]$Info = '') {
    if ($Ok) { Write-Host ('ok   ' + $Name) } else { Write-Host ('FAIL ' + $Name + $(if ($Info) { ': ' + $Info } else { '' })); $script:fails++ }
}
function Read-Text([string]$P) { if (Test-Path -LiteralPath $P) { ([IO.File]::ReadAllText($P)).Trim() } else { '<missing>' } }

# A release: files (relative path -> text), zipped under laptop-heat-diag/, update.json signed with $Signer.
function New-Release([string]$Ver, [hashtable]$Files, $Signer = $key, [string[]]$ExtraEntries = @(), [switch]$SwapZip) {
    $zipName = 'laptop-heat-diag-' + $Ver + '.zip'
    $dir = Join-Path $Rel ('download\v' + $Ver)
    New-Item -ItemType Directory -Force -Path $dir, (Join-Path $Rel 'latest\download') | Out-Null
    $ms = New-Object IO.MemoryStream
    $za = New-Object IO.Compression.ZipArchive ($ms, [IO.Compression.ZipArchiveMode]::Create, $true)
    $all = @{} + $Files; $all['version.txt'] = $Ver
    foreach ($k in $all.Keys) {
        $e = $za.CreateEntry('laptop-heat-diag/' + $k.Replace('\', '/'))
        $w = New-Object IO.StreamWriter ($e.Open()); $w.Write($all[$k]); $w.Dispose()
    }
    foreach ($x in $ExtraEntries) { $e = $za.CreateEntry($x); $w = New-Object IO.StreamWriter ($e.Open()); $w.Write('evil'); $w.Dispose() }
    $za.Dispose()
    $bytes = $ms.ToArray()
    $man = [ordered]@{ app = 'laptop-heat-diag'; version = $Ver; zip = $zipName; sha256 = (Get-HdSha256 $bytes); size = $bytes.Length; date = (Get-Date).ToString('s') }
    $json = [Text.Encoding]::UTF8.GetBytes((([pscustomobject]$man) | ConvertTo-Json -Compress))
    if ($SwapZip) { $bytes[$bytes.Length - 30] = $bytes[$bytes.Length - 30] -bxor 0xFF }
    [IO.File]::WriteAllBytes((Join-Path $dir $zipName), $bytes)
    $sig = $Signer.SignData($json, [Security.Cryptography.HashAlgorithmName]::SHA256, [Security.Cryptography.RSASignaturePadding]::Pkcs1)
    [IO.File]::WriteAllBytes((Join-Path $Rel 'latest\download\update.json'), $json)
    [IO.File]::WriteAllText((Join-Path $Rel 'latest\download\update.json.sig'), [Convert]::ToBase64String($sig))
}
function Get-Files([string]$Tag) {
    @{ 'monitor.ps1' = "monitor $Tag"; 'mailer.ps1' = "mailer $Tag"; 'HeatDiag.cs' = "cs $Tag"; 'update.ps1' = [IO.File]::ReadAllText((Join-Path $root 'update.ps1'))
       'tools\smartctl.exe' = 'smartctl same'; 'third_party\smartmontools-COPYING.txt' = 'gpl'; 'run.cmd' = "run $Tag"; 'ui.ps1' = "ui $Tag"
       'sensors.ps1' = "sensors $Tag"; 'lhm.ps1' = "lhm $Tag"; 'tools\lhm\LibreHardwareMonitorLib.dll' = "dll $Tag"
       'third_party\LibreHardwareMonitor-LICENSE.txt' = 'mpl'; 'third_party\PawnIO-LICENSE.txt' = 'gpl2' }
}
function Invoke-Helper([string]$Stage, [int]$Wait) {
    $p = Start-Process -FilePath (Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe') -Wait -PassThru -WindowStyle Hidden -ArgumentList (
        '-NoProfile -ExecutionPolicy Bypass -File "{0}" -HdFinish -HdStage "{1}" -HdOldPid 0 -HdWaitSec {2} -HdNoRestart' -f (Join-Path $Stage 'helper.ps1'), $Stage, $Wait)
    $p.ExitCode
}
function Get-History([string]$Stage) { $h = Join-Path $Stage 'history.csv'; if (Test-Path -LiteralPath $h) { @(Import-Csv -LiteralPath $h | ForEach-Object { $_.Event }) } else { @() } }

try {
    # installed copies at version 1.0: the monitor app folder and the unpacked program folder
    $App = Join-Path $T 'app'; $Prog = Join-Path $T 'program'; $Stage = Join-Path $T 'stage'
    foreach ($d in $App, $Prog) { New-Item -ItemType Directory -Force -Path (Join-Path $d 'tools'), (Join-Path $d 'third_party') | Out-Null }
    $v1 = Get-Files '1.0'
    foreach ($k in 'monitor.ps1', 'mailer.ps1', 'HeatDiag.cs', 'tools\smartctl.exe', 'third_party\smartmontools-COPYING.txt') { [IO.File]::WriteAllText((Join-Path $App $k), $v1[$k]) }
    [IO.File]::WriteAllText((Join-Path $App 'update.ps1'), $v1['update.ps1'])
    foreach ($k in 'run.cmd', 'ui.ps1') { [IO.File]::WriteAllText((Join-Path $Prog $k), $v1[$k]) }
    [IO.File]::WriteAllText((Join-Path $App 'version.txt'), '1.0'); [IO.File]::WriteAllText((Join-Path $Prog 'version.txt'), '1.0')
    [IO.File]::WriteAllText((Join-Path $Prog 'reports.txt'), 'user data')

    # 1. 2.0 installs, the helper gets no confirmation and rolls back
    $v2 = Get-Files '2.0'; $v2['extra-new.txt'] = 'added in 2.0'
    New-Release '2.0' $v2
    $r = Invoke-HdUpdate -Kind monitor -Dest $App -Stage $Stage -ProgramDir $Prog -NoHelper
    Check 'newer release installs' ($r -eq $true -and (Read-Text (Join-Path $App 'monitor.ps1')) -eq 'monitor 2.0' -and (Get-HdVersion $App) -eq '2.0')
    Check 'program folder updated, user files kept' ((Read-Text (Join-Path $Prog 'ui.ps1')) -eq 'ui 2.0' -and (Read-Text (Join-Path $Prog 'reports.txt')) -eq 'user data' -and (Test-Path (Join-Path $Prog 'extra-new.txt')))
    Check 'app copy gets only its own files' (-not (Test-Path (Join-Path $App 'ui.ps1')) -and -not (Test-Path (Join-Path $App 'extra-new.txt')))
    Check 'pending.json written' (Test-Path (Join-Path $Stage 'pending.json'))
    $code = Invoke-Helper $Stage 4
    Check 'helper rolls back without confirmation (exit 2)' ($code -eq 2) "exit $code"
    Check 'rollback restores the app copy' ((Read-Text (Join-Path $App 'monitor.ps1')) -eq 'monitor 1.0' -and (Get-HdVersion $App) -eq '1.0')
    Check 'rollback restores the program folder and removes added files' ((Read-Text (Join-Path $Prog 'ui.ps1')) -eq 'ui 1.0' -and -not (Test-Path (Join-Path $Prog 'extra-new.txt')) -and (Read-Text (Join-Path $Prog 'reports.txt')) -eq 'user data')
    Check 'bad version marked' (Test-Path (Join-Path $Stage 'bad-2.0'))
    Check 'history: installed, rolledback' ((Get-History $Stage) -join ',' -eq 'installed,rolledback') ((Get-History $Stage) -join ',')
    Check 'bad version is not retried' ((Invoke-HdUpdate -Kind monitor -Dest $App -Stage $Stage -ProgramDir $Prog -NoHelper) -eq $false -and (Get-HdVersion $App) -eq '1.0')

    # 2. 2.1 installs and the new version confirms
    $v21 = Get-Files '2.1'; $v21['lib\shared.ps1'] = 'lib 2.1'
    New-Release '2.1' $v21
    $r = Invoke-HdUpdate -Kind monitor -Dest $App -Stage $Stage -ProgramDir $Prog -NoHelper
    Confirm-HdUpdate $App $Stage
    $code = Invoke-Helper $Stage 20
    Check 'confirmed update is kept (exit 0)' ($r -eq $true -and $code -eq 0 -and (Get-HdVersion $App) -eq '2.1' -and (Read-Text (Join-Path $Prog 'ui.ps1')) -eq 'ui 2.1') "exit $code"
    Check 'pending cleared, history ok' (-not (Test-Path (Join-Path $Stage 'pending.json')) -and (Get-History $Stage)[-1] -eq 'ok')
    Check 'files under lib\ reach the monitor copy' ((Read-Text (Join-Path $App 'lib\shared.ps1')) -eq 'lib 2.1')

    # 3. same or older version: nothing to do
    Check 'same version is not reinstalled' ((Invoke-HdUpdate -Kind monitor -Dest $App -Stage $Stage -ProgramDir $Prog -NoHelper) -eq $false)
    New-Release '2.0.9' (Get-Files '2.0.9')
    Check 'older signed release is not installed' ((Invoke-HdUpdate -Kind monitor -Dest $App -Stage $Stage -ProgramDir $Prog -NoHelper) -eq $false -and (Get-HdVersion $App) -eq '2.1')

    # 4. forged releases are rejected and change nothing
    function Test-Rejected([string]$Name) {
        $before = Read-Text (Join-Path $App 'monitor.ps1')
        $msg = ''
        try { [void](Invoke-HdUpdate -Kind monitor -Dest $App -Stage $Stage -ProgramDir $Prog -NoHelper) } catch { $msg = $_.Exception.Message }
        Check $Name ($msg -like 'rejected:*' -and (Read-Text (Join-Path $App 'monitor.ps1')) -eq $before -and (Get-HdVersion $App) -eq '2.1') $msg
    }
    New-Release '3.0' (Get-Files '3.0')
    $j = Join-Path $Rel 'latest\download\update.json'
    [IO.File]::WriteAllText($j, ([IO.File]::ReadAllText($j)).Replace('"3.0"', '"3.1"'))
    Test-Rejected 'edited update.json is rejected'
    $other = New-Object Security.Cryptography.RSACng 3072
    New-Release '3.0' (Get-Files '3.0') $other
    Test-Rejected 'release signed by another key is rejected'
    New-Release '3.0' (Get-Files '3.0') -SwapZip
    Test-Rejected 'swapped zip is rejected'
    New-Release '3.0' (Get-Files '3.0') -ExtraEntries @('laptop-heat-diag/../escaped.txt')
    Test-Rejected 'zip-slip entry is rejected'
    Check 'zip-slip wrote nothing outside' (-not (Test-Path (Join-Path $Stage 'escaped.txt')) -and -not (Test-Path (Join-Path $T 'escaped.txt')))
    New-Release '3.0' (Get-Files '3.0') -ExtraEntries @('other-root/x.txt')
    Test-Rejected 'entry outside laptop-heat-diag/ is rejected'
    Check 'history records rejections' (@(Get-History $Stage | Where-Object { $_ -eq 'rejected' }).Count -ge 5)

    # 5. a git working tree is never updated
    $Git = Join-Path $T 'gitcopy'; New-Item -ItemType Directory -Force -Path (Join-Path $Git '.git') | Out-Null
    New-Release '4.0' (Get-Files '4.0')
    Check 'git working tree is skipped' ((Invoke-HdUpdate -Kind monitor -Dest $Git -Stage (Join-Path $T 'stage-git') -NoHelper) -eq $false -and -not (Test-Path (Join-Path $Git 'monitor.ps1')))

    # 6. sensor copy: Program Files layout (lhm\*.dll, licenses at the root, no PawnIO setup)
    $Sens = Join-Path $T 'sensors'; New-Item -ItemType Directory -Force -Path $Sens | Out-Null
    $r = Invoke-HdUpdate -Kind sensors -Dest $Sens -Stage (Join-Path $T 'stage-sens') -NoHelper
    Check 'sensor copy uses the Program Files layout' ($r -eq $true -and (Read-Text (Join-Path $Sens 'lhm\LibreHardwareMonitorLib.dll')) -eq 'dll 4.0' -and
        (Test-Path (Join-Path $Sens 'PawnIO-LICENSE.txt')) -and (Read-Text (Join-Path $Sens 'sensors.ps1')) -eq 'sensors 4.0' -and
        -not (Test-Path (Join-Path $Sens 'monitor.ps1')) -and -not (Test-Path (Join-Path $Sens 'ui.ps1')) -and (Get-HdVersion $Sens) -eq '4.0')

    # 7. a busy program folder does not hold back the monitor's own update
    New-Release '5.0' (Get-Files '5.0')
    $lock = [IO.File]::Open((Join-Path $Prog 'ui.ps1'), 'Open', 'ReadWrite', 'None')
    try { $r = Invoke-HdUpdate -Kind monitor -Dest $App -Stage $Stage -ProgramDir $Prog -NoHelper } finally { $lock.Dispose() }
    Check 'locked program folder: monitor copy still updates' ($r -eq $true -and (Get-HdVersion $App) -eq '5.0' -and (Read-Text (Join-Path $App 'monitor.ps1')) -eq 'monitor 5.0')
    Check 'locked program folder is left whole at the old version' ((Read-Text (Join-Path $Prog 'ui.ps1')) -eq 'ui 2.1' -and (Get-HdVersion $Prog) -eq '2.1' -and (Read-Text (Join-Path $Prog 'run.cmd')) -eq 'run 2.1')
    $pj = [IO.File]::ReadAllText((Join-Path $Stage 'pending.json')) | ConvertFrom-Json
    Check 'pending lists only the updated copy' (@($pj.targets).Count -eq 1 -and @($pj.targets)[0].kind -eq 'monitor')
} finally {
    Remove-Item -LiteralPath $T -Recurse -Force -ErrorAction SilentlyContinue
}
if ($fails) { Write-Host "$fails test(s) failed"; exit 1 }
'update tests passed'
