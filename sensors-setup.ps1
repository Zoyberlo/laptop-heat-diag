# Installs or removes the elevated sensor logger. Run elevated (ui.ps1 starts it with one UAC prompt).
#   install: PawnIO driver (only if missing; signature checked), sensors.ps1 + lhm.ps1 + HeatDiag.cs + tools\lhm
#            into C:\Program Files\HeatDiag (admin-only writable, because an elevated logon task must never run
#            a file a normal user can change), the logon task "HeatDiag Sensors", then starts it and waits for
#            the first reading.
#   -Remove: stops the logger, deletes the task and the folder; uninstalls PawnIO only if this setup installed it.
# Writes "OK <details>" or "ERR <message>" to -ResultFile.
param(
    [Parameter(Mandatory = $true)][string]$UserBase,
    [string]$ResultFile,
    [switch]$Remove,
    [string]$User,
    [string]$TaskName = 'HeatDiag Sensors',
    [string]$InstallDir = (Join-Path $env:ProgramFiles 'HeatDiag')
)
$ErrorActionPreference = 'Stop'
$Src = $PSScriptRoot
$Marker = Join-Path $InstallDir 'pawnio-installed-by-heatdiag.txt'
$PawnKey = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\PawnIO'

function Write-Result([string]$Text) {
    if ($ResultFile) { try { [IO.File]::WriteAllText($ResultFile, $Text, (New-Object Text.UTF8Encoding $false)) } catch { } }
    Write-Output $Text
}
function Test-Admin { ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator) }
function Test-PawnIo { Test-Path -LiteralPath $PawnKey }
function Test-PawnSetup([string]$Exe) {
    $sig = Get-AuthenticodeSignature -LiteralPath $Exe
    if ($sig.Status -ne 'Valid' -or [string]$sig.SignerCertificate.Subject -notmatch 'CN=namazso\.eu') { throw ('PawnIO setup signature is not valid ({0}, {1})' -f $sig.Status, $sig.SignerCertificate.Subject) }
}
function Stop-Logger {
    New-Item -ItemType File -Path (Join-Path $UserBase 'sensors-stop.flag') -Force -ErrorAction SilentlyContinue | Out-Null
    $me = Join-Path $InstallDir 'sensors.ps1'
    for ($i = 0; $i -lt 30; $i++) {
        $p = @(Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" | Where-Object { $_.CommandLine -and $_.CommandLine.Contains($me) })
        if (-not $p.Count) { break }
        if ($i -eq 20) { $p | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue } }
        Start-Sleep -Milliseconds 500
    }
    Remove-Item -LiteralPath (Join-Path $UserBase 'sensors-stop.flag') -Force -ErrorAction SilentlyContinue
}

try {
    if (-not (Test-Admin)) { throw 'needs administrator rights' }
    if (-not $User) {
        # The task belongs to the user whose monitor folder this is (the folder sits in that user's profile).
        $owner = (Get-Acl -LiteralPath (Split-Path $UserBase -Parent)).Owner
        $User = if ($owner -and $owner -notmatch '^(BUILTIN|NT AUTHORITY)\\') { $owner } else { '{0}\{1}' -f $env:USERDOMAIN, $env:USERNAME }
    }

    if ($Remove) {
        try { Stop-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue } catch { }
        Stop-Logger
        Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false -ErrorAction SilentlyContinue
        $note = ''
        if ((Test-Path -LiteralPath $Marker) -and (Test-PawnIo)) {
            $exe = Join-Path $InstallDir 'PawnIO_setup.exe'
            if (Test-Path -LiteralPath $exe) {
                Test-PawnSetup $exe
                $p = Start-Process -FilePath $exe -ArgumentList '-uninstall', '-silent' -Wait -PassThru -WindowStyle Hidden
                $note = if (Test-PawnIo) { '; PawnIO left installed (uninstall exit code {0})' -f $p.ExitCode } else { '; PawnIO uninstalled' }
            }
        } elseif (Test-PawnIo) { $note = '; PawnIO was there before, left installed' }
        if (Test-Path -LiteralPath $InstallDir) { Remove-Item -LiteralPath $InstallDir -Recurse -Force }
        Remove-Item -LiteralPath (Join-Path $UserBase 'sensors-state.json') -Force -ErrorAction SilentlyContinue
        Write-Result ('OK removed' + $note)
        exit 0
    }

    foreach ($f in 'sensors.ps1', 'lhm.ps1', 'HeatDiag.cs', 'tools\lhm\LibreHardwareMonitorLib.dll', 'tools\pawnio\PawnIO_setup.exe') {
        if (-not (Test-Path -LiteralPath (Join-Path $Src $f))) { throw "missing $f next to sensors-setup.ps1" }
    }
    if (-not (Test-Path -LiteralPath $UserBase)) { New-Item -ItemType Directory -Force -Path $UserBase | Out-Null }
    try { Get-ChildItem -LiteralPath $Src -Recurse -File -ErrorAction SilentlyContinue | Unblock-File -ErrorAction SilentlyContinue } catch { }

    # 1. PawnIO driver
    $installedPawn = $false
    if (-not (Test-PawnIo)) {
        $exe = Join-Path $Src 'tools\pawnio\PawnIO_setup.exe'
        Test-PawnSetup $exe
        $p = Start-Process -FilePath $exe -ArgumentList '-install', '-silent' -Wait -PassThru -WindowStyle Hidden
        if (-not (Test-PawnIo)) { throw ('PawnIO driver did not install (exit code {0})' -f $p.ExitCode) }
        $installedPawn = $true
    }

    # 2. program files (admin-only folder)
    if (Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue) { try { Stop-ScheduledTask -TaskName $TaskName } catch { } }
    Stop-Logger
    New-Item -ItemType Directory -Force -Path (Join-Path $InstallDir 'lhm') | Out-Null
    foreach ($f in 'sensors.ps1', 'lhm.ps1', 'HeatDiag.cs') { Copy-Item -LiteralPath (Join-Path $Src $f) -Destination $InstallDir -Force }
    # automatic updates: update.ps1 and the release number (a copy without version.txt counts as 0.0 and updates)
    foreach ($f in 'update.ps1', 'version.txt') {
        $p = Join-Path $Src $f
        if (Test-Path -LiteralPath $p) { Copy-Item -LiteralPath $p -Destination $InstallDir -Force }
        else { Remove-Item -LiteralPath (Join-Path $InstallDir $f) -Force -ErrorAction SilentlyContinue }
    }
    Copy-Item -Path (Join-Path $Src 'tools\lhm\*.dll') -Destination (Join-Path $InstallDir 'lhm') -Force
    Copy-Item -LiteralPath (Join-Path $Src 'tools\pawnio\PawnIO_setup.exe') -Destination $InstallDir -Force
    foreach ($f in 'third_party\LibreHardwareMonitor-LICENSE.txt', 'third_party\PawnIO-LICENSE.txt') {
        $p = Join-Path $Src $f
        if (Test-Path -LiteralPath $p) { Copy-Item -LiteralPath $p -Destination $InstallDir -Force }
    }
    try { Get-ChildItem -LiteralPath $InstallDir -Recurse -File -ErrorAction SilentlyContinue | Unblock-File -ErrorAction SilentlyContinue } catch { }
    if ($installedPawn) { [IO.File]::WriteAllText($Marker, (Get-Date).ToString('s')) }

    # 3. logon task: elevated, hidden, for this user only
    $conhost = Join-Path $env:WINDIR 'System32\conhost.exe'
    $ps = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $taskArgs = '--headless "{0}" -NoProfile -ExecutionPolicy Bypass -File "{1}" -UserBase "{2}"' -f $ps, (Join-Path $InstallDir 'sensors.ps1'), $UserBase
    $action = New-ScheduledTaskAction -Execute $conhost -Argument $taskArgs
    $trigger = New-ScheduledTaskTrigger -AtLogOn -User $User
    $settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable -MultipleInstances IgnoreNew `
        -ExecutionTimeLimit ([TimeSpan]::Zero) -RestartCount 3 -RestartInterval (New-TimeSpan -Minutes 1)
    $principal = New-ScheduledTaskPrincipal -UserId $User -LogonType Interactive -RunLevel Highest
    Register-ScheduledTask -TaskName $TaskName -Action $action -Trigger $trigger -Settings $settings -Principal $principal -Force `
        -Description 'laptop-heat-diag: CPU temperature and fan speed every 10 s (LibreHardwareMonitor + PawnIO) for the daily report.' | Out-Null

    # 4. start and wait for the first reading
    Remove-Item -LiteralPath (Join-Path $UserBase 'sensors-state.json') -Force -ErrorAction SilentlyContinue
    Start-ScheduledTask -TaskName $TaskName
    $st = $null
    for ($i = 0; $i -lt 60; $i++) {
        Start-Sleep -Milliseconds 500
        try { $st = Get-Content -LiteralPath (Join-Path $UserBase 'sensors-state.json') -Raw -ErrorAction Stop | ConvertFrom-Json } catch { $st = $null }
        if ($st -and ($st.lastSample -or $st.error)) { break }
    }
    if (-not $st -or -not $st.lastSample) {
        $log = Join-Path $UserBase 'sensors.log'
        $tail = if (Test-Path -LiteralPath $log) { (Get-Content -LiteralPath $log -Tail 2) -join ' ' } else { 'no log' }
        throw ('the logger did not report a reading: {0} {1}' -f $(if ($st) { $st.error } else { '' }), $tail)
    }
    Write-Result ('OK cpu {0} C, fan {1}, PawnIO {2}{3}' -f $st.cpuC, $(if ($null -ne $st.fanRpm) { [string]$st.fanRpm + ' rpm' } else { 'n/a' }), $(if ($installedPawn) { 'installed now' } else { 'was installed' }), $(if ($st.error) { '; ' + $st.error } else { '' }))
    exit 0
} catch {
    Write-Result ('ERR ' + $_.Exception.Message)
    exit 1
}
