#requires -Version 5.1
# Auto-update from signed GitHub releases.
#
# Dot-sourced by monitor.ps1 (as the user: %USERPROFILE%\HeatDiagMonitor\app and the unpacked program folder)
# and by sensors.ps1 (elevated: C:\Program Files\HeatDiag). Started with -HdFinish it is the restart helper:
# it waits for the old process to exit, starts the updated one and, if that does not confirm a good start
# within -HdWaitSec seconds, puts the previous files back, marks the version as bad and starts the old one.
#
# Trust: update.json is signed (RSA-3072, SHA-256, PKCS#1 v1.5) with a key that exists only on the
# developer's PC; the public half is below. The zip must match the size and SHA-256 that update.json names.
# A version is installed only if it is newer than version.txt, so an old signed release cannot be replayed.
# Parameters carry an Hd prefix: this file is dot-sourced, and they become variables of the caller.
param(
    [switch]$HdFinish,
    [string]$HdStage,
    [int]$HdOldPid = 0,
    [int]$HdWaitSec = 180,
    [switch]$HdNoRestart        # tests: start nothing, only wait / roll back
)

$HdApp = 'laptop-heat-diag'
$HdBase = 'https://github.com/Zoyberlo/laptop-heat-diag/releases'
$HdKey = '<RSAKeyValue><Modulus>obzz725dEiV2BNSyvAMf0ycE/t+qZj5pikcwkdkRf7UDyUSHuK+bDIZxTYR5aIJrRBSko3+QimYT4hpcFWJ28DdzK8yr60JXtiX8MrpmM6WENMGuAhuZ5E5TF4RqxiVMp121hlWgsZDCAMXH96i2k2YzUIVRdVTS2gPMLZVbHYTF1nahBWZmPF/EUIDE1VAra2IhxrAWQ8eop+TVWaD6jGeubNM3XtFZzTmhhaTD6RV97zkpf2tTdcNhcqMaHo/siosqL0hoAeBTbVCAIPJngpVoiekAwTZsMZ2BmRmHhx3JlEmbImvOP+YMFU4OvqJ1zd9dQ5PS8kXYlorxtf9yYSnZJTZF51DUrgoL2bX4eqrfEfrn13eMBXqhib7Bn/UbLP6n6rKHAW4iifLEk3+1fH0Qa48d571f0+zY73ucMx/lS/iNsCT+9Q0O/zk2hMltzO3fCoof8ODG6BoVg8jwv4va6ab1pbZRtqGoLWlFDfprXOpC5mmLvQWwBBuapPVt</Modulus><Exponent>AQAB</Exponent></RSAKeyValue>'
$HdSelf = $PSCommandPath

function Get-HdVersion([string]$Dir) {
    $p = Join-Path $Dir 'version.txt'
    try {
        if (Test-Path -LiteralPath $p) {
            $v = ([IO.File]::ReadAllText($p)).Trim()
            if ($v -match '^\d+(\.\d+){1,3}$') { return $v }
        }
    } catch { }
    '0.0'
}

function Test-HdNewer([string]$New, [string]$Old) {
    try { return ([version]$New) -gt ([version]$Old) } catch { return $false }
}

# Whole body in memory, with a size cap. [Net.WebRequest] also takes file:// (tests).
function Get-HdBytes([string]$Url, [long]$MaxBytes, [int]$TimeoutSec = 30) {
    try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch { }
    $rq = [Net.WebRequest]::Create($Url)
    $rq.Timeout = $TimeoutSec * 1000
    if ($rq -is [Net.HttpWebRequest]) {
        $rq.ReadWriteTimeout = $TimeoutSec * 1000
        $rq.UserAgent = 'laptop-heat-diag-updater'
        $rq.AllowAutoRedirect = $true
    }
    $rs = $rq.GetResponse()
    try {
        $st = $rs.GetResponseStream()
        $ms = New-Object IO.MemoryStream
        $buf = New-Object byte[] 65536
        while (($n = $st.Read($buf, 0, $buf.Length)) -gt 0) {
            $ms.Write($buf, 0, $n)
            if ($ms.Length -gt $MaxBytes) { throw ('download is larger than {0} bytes: {1}' -f $MaxBytes, $Url) }
        }
        return , $ms.ToArray()
    } finally { $rs.Close() }
}

function Test-HdSignature([byte[]]$Data, [byte[]]$Sig, [string]$KeyXml = $HdKey) {
    $rsa = New-Object Security.Cryptography.RSACng
    try {
        $rsa.FromXmlString($KeyXml)
        if ($rsa.KeySize -lt 3072) { return $false }
        return $rsa.VerifyData($Data, $Sig, [Security.Cryptography.HashAlgorithmName]::SHA256, [Security.Cryptography.RSASignaturePadding]::Pkcs1)
    } catch { return $false } finally { $rsa.Dispose() }
}

function Get-HdSha256([byte[]]$Data) {
    $sha = [Security.Cryptography.SHA256]::Create()
    try { return -join ($sha.ComputeHash($Data) | ForEach-Object { $_.ToString('x2') }) } finally { $sha.Dispose() }
}

# update.json is trusted only after its signature checks out. Throws 'rejected: ...' for a forged or
# malformed release (worth recording) and plain errors for network trouble.
function Read-HdManifest([byte[]]$Json, [byte[]]$SigText) {
    try { $sig = [Convert]::FromBase64String(([Text.Encoding]::ASCII.GetString($SigText)).Trim()) } catch { throw 'rejected: update.json.sig is not base64' }
    if (-not (Test-HdSignature $Json $sig)) { throw 'rejected: update.json signature does not match the built-in key' }
    $m = [Text.Encoding]::UTF8.GetString($Json) | ConvertFrom-Json
    if ($m.app -ne $HdApp) { throw 'rejected: update.json is for another program' }
    if ([string]$m.version -notmatch '^\d+(\.\d+){1,3}$') { throw 'rejected: bad version in update.json' }
    if ([string]$m.zip -notmatch '^[A-Za-z0-9._-]+\.zip$') { throw 'rejected: bad zip name in update.json' }
    if ([string]$m.sha256 -notmatch '^[0-9a-fA-F]{64}$') { throw 'rejected: bad sha256 in update.json' }
    if (-not ([long]$m.size -gt 0)) { throw 'rejected: bad size in update.json' }
    $m
}

function Get-HdRelease([int]$TimeoutSec = 20) {
    $j = Get-HdBytes ($HdBase + '/latest/download/update.json') 65536 $TimeoutSec
    $s = Get-HdBytes ($HdBase + '/latest/download/update.json.sig') 8192 $TimeoutSec
    Read-HdManifest $j $s
}

# Downloads and checks the zip, then unpacks it into <Stage>\new (only entries under laptop-heat-diag/).
function Save-HdRelease($Rel, [string]$Stage) {
    $zip = Get-HdBytes ('{0}/download/v{1}/{2}' -f $HdBase, $Rel.version, $Rel.zip) 64MB 180
    if ($zip.Length -ne [long]$Rel.size) { throw ('rejected: the zip has {0} bytes, update.json says {1}' -f $zip.Length, $Rel.size) }
    if ((Get-HdSha256 $zip) -ne ([string]$Rel.sha256).ToLowerInvariant()) { throw 'rejected: the zip does not match the SHA-256 in update.json' }
    $new = Join-Path $Stage 'new'
    if (Test-Path -LiteralPath $new) { Remove-Item -LiteralPath $new -Recurse -Force }
    New-Item -ItemType Directory -Path $new -Force | Out-Null
    Add-Type -AssemblyName System.IO.Compression
    $ms = New-Object IO.MemoryStream (, $zip)
    $za = New-Object IO.Compression.ZipArchive ($ms, [IO.Compression.ZipArchiveMode]::Read)
    try {
        foreach ($e in $za.Entries) {
            $n = $e.FullName.Replace('\', '/')
            if ($n.EndsWith('/')) { continue }
            if (-not $n.StartsWith($HdApp + '/')) { throw ('rejected: unexpected zip entry ' + $n) }
            $rp = $n.Substring($HdApp.Length + 1)   # not $rel: PowerShell names ignore case, that is the parameter
            if (-not $rp -or $rp.StartsWith('/') -or $rp -match '(^|/)\.{1,2}(/|$)' -or $rp -match '[:*?"<>|]' -or $rp.Contains('//')) { throw ('rejected: unsafe zip entry ' + $n) }
            $dst = Join-Path $new ($rp.Replace('/', '\'))
            New-Item -ItemType Directory -Force -Path (Split-Path -Parent $dst) | Out-Null
            $in = $e.Open(); $out = [IO.File]::Create($dst)
            try { $in.CopyTo($out) } finally { $out.Dispose(); $in.Dispose() }
        }
    } finally { $za.Dispose(); $ms.Dispose() }
    if ((Get-HdVersion $new) -ne [string]$Rel.version) { throw 'rejected: version.txt in the zip does not match update.json' }
    $new
}

# Release path -> installed path, for each kind of installed copy. version.txt goes last:
# a copy counts as updated only once everything else is in place.
function Get-HdMap([string]$Kind, [string]$NewDir) {
    $map = [ordered]@{}
    switch ($Kind) {
        'monitor' {
            foreach ($f in 'monitor.ps1', 'mailer.ps1', 'HeatDiag.cs', 'update.ps1', 'tools\smartctl.exe', 'third_party\smartmontools-COPYING.txt') { $map[$f] = $f }
            # shared code the monitor may need later goes under lib\: this list then needs no change
            $lib = Join-Path $NewDir 'lib'
            if (Test-Path -LiteralPath $lib) { foreach ($d in Get-ChildItem -LiteralPath $lib -Recurse -File) { $r = 'lib\' + $d.FullName.Substring($lib.Length).TrimStart('\'); $map[$r] = $r } }
        }
        'sensors' {
            # layout of C:\Program Files\HeatDiag, see sensors-setup.ps1
            foreach ($f in 'sensors.ps1', 'lhm.ps1', 'HeatDiag.cs', 'update.ps1') { $map[$f] = $f }
            $lhm = Join-Path $NewDir 'tools\lhm'
            if (Test-Path -LiteralPath $lhm) { foreach ($d in Get-ChildItem -LiteralPath $lhm -Filter *.dll -File) { $map['tools\lhm\' + $d.Name] = 'lhm\' + $d.Name } }
            foreach ($f in 'LibreHardwareMonitor-LICENSE.txt', 'PawnIO-LICENSE.txt') { $map['third_party\' + $f] = $f }
        }
        'program' {
            foreach ($f in Get-ChildItem -LiteralPath $NewDir -Recurse -File) { $r = $f.FullName.Substring($NewDir.Length).TrimStart('\'); $map[$r] = $r }
        }
        default { throw ('unknown copy kind ' + $Kind) }
    }
    if ($map.Contains('version.txt')) { $map.Remove('version.txt') }
    $map['version.txt'] = 'version.txt'
    $map
}

function Get-HdFileHash([string]$Path) { try { (Get-FileHash -LiteralPath $Path -Algorithm SHA256 -ErrorAction Stop).Hash } catch { '' } }

# Copies the mapped files over Dest. What it replaces goes to Backup, the files it adds are listed in
# Backup\~added.txt. Identical files are not touched (a running smartctl.exe stays locked otherwise).
function Install-HdFiles([string]$NewDir, $Map, [string]$Dest, [string]$Backup) {
    if (Test-Path -LiteralPath $Backup) { Remove-Item -LiteralPath $Backup -Recurse -Force }
    New-Item -ItemType Directory -Path $Backup -Force | Out-Null
    $added = Join-Path $Backup '~added.txt'
    [IO.File]::WriteAllText($added, '')
    try {
        foreach ($k in @($Map.Keys)) {
            $src = Join-Path $NewDir $k
            if (-not (Test-Path -LiteralPath $src -PathType Leaf)) { continue }
            $dst = Join-Path $Dest $Map[$k]
            if (Test-Path -LiteralPath $dst -PathType Leaf) {
                if ((Get-HdFileHash $dst) -eq (Get-HdFileHash $src)) { continue }
                $bak = Join-Path $Backup $Map[$k]
                New-Item -ItemType Directory -Force -Path (Split-Path -Parent $bak) | Out-Null
                Copy-Item -LiteralPath $dst -Destination $bak -Force -ErrorAction Stop
            } else {
                [IO.File]::AppendAllText($added, $Map[$k] + "`r`n")
            }
            New-Item -ItemType Directory -Force -Path (Split-Path -Parent $dst) | Out-Null
            Copy-Item -LiteralPath $src -Destination $dst -Force -ErrorAction Stop
        }
    } catch {
        $err = $_.Exception.Message
        Restore-HdFiles $Dest $Backup
        throw ('could not copy the new files into {0}: {1}' -f $Dest, $err)
    }
}

function Restore-HdFiles([string]$Dest, [string]$Backup) {
    if (-not (Test-Path -LiteralPath $Backup)) { return }
    $added = Join-Path $Backup '~added.txt'
    foreach ($f in Get-ChildItem -LiteralPath $Backup -Recurse -File) {
        if ($f.FullName -eq $added) { continue }
        $r = $f.FullName.Substring($Backup.Length).TrimStart('\')
        Copy-Item -LiteralPath $f.FullName -Destination (Join-Path $Dest $r) -Force -ErrorAction SilentlyContinue
    }
    if (Test-Path -LiteralPath $added) {
        foreach ($r in [IO.File]::ReadAllLines($added)) { if ($r) { Remove-Item -LiteralPath (Join-Path $Dest $r) -Force -ErrorAction SilentlyContinue } }
    }
}

# <Stage>\history.csv: installed / ok / rolledback / rejected / failed. The daily report shows it.
function Add-HdHistory([string]$Stage, [string]$Event, [string]$From, [string]$To, [string]$Detail) {
    try {
        $p = Join-Path $Stage 'history.csv'
        $d = ([string]$Detail -replace '[\r\n]+', ' ').Replace('"', "'")
        $line = '{0},{1},{2},{3},"{4}"' -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss', [Globalization.CultureInfo]::InvariantCulture), $Event, $From, $To, $d
        if (-not (Test-Path -LiteralPath $p)) { $line = "Time,Event,From,To,Detail`r`n" + $line }
        [IO.File]::AppendAllText($p, $line + "`r`n")
    } catch { }
}

function Read-HdPending([string]$Stage) {
    $p = Join-Path $Stage 'pending.json'
    if (-not (Test-Path -LiteralPath $p)) { return $null }
    try { return ([IO.File]::ReadAllText($p) | ConvertFrom-Json) } catch { return $null }
}

# Called by the running program after its first good loop: tells the helper that this version starts.
function Confirm-HdUpdate([string]$Dest, [string]$Stage) {
    $p = Read-HdPending $Stage
    if (-not $p) { return }
    $v = Get-HdVersion $Dest
    if ([string]$p.version -eq $v) {
        try { [IO.File]::WriteAllText((Join-Path $Stage ('ok-' + $v)), (Get-Date).ToString('s')) } catch { }
    }
}

# Checks GitHub and, when there is a newer release, puts it in place. Returns $true when the new files are
# in place and the helper has been started: the caller must then exit (the helper starts the new version).
function Invoke-HdUpdate {
    param(
        [Parameter(Mandatory = $true)][ValidateSet('monitor', 'sensors')][string]$Kind,
        [Parameter(Mandatory = $true)][string]$Dest,
        [Parameter(Mandatory = $true)][string]$Stage,
        [string]$ProgramDir,
        [string]$TaskName,
        [scriptblock]$Log = { param($t) },
        [switch]$NoHelper       # tests: install and write pending.json, but start nothing
    )
    if (Test-Path -LiteralPath (Join-Path $Dest '.git')) { & $Log 'update: skipped, this copy is a git working tree'; return $false }
    New-Item -ItemType Directory -Force -Path $Stage | Out-Null
    $cur = Get-HdVersion $Dest

    # A previous update whose helper did not finish (shutdown in between): settle it.
    $p = Read-HdPending $Stage
    if ($p) {
        $age = (Get-Date) - (Get-Item -LiteralPath (Join-Path $Stage 'pending.json')).LastWriteTime
        if ($age.TotalMinutes -lt 15) { return $false }   # the helper may still be at work
        if ([string]$p.version -eq $cur) { Add-HdHistory $Stage 'ok' $p.from $p.version 'confirmed later' }
        Remove-Item -LiteralPath (Join-Path $Stage 'pending.json') -Force -ErrorAction SilentlyContinue
    }

    try { $rel = Get-HdRelease }
    catch {
        $m = $_.Exception.Message
        if ($m -like 'rejected:*') { Add-HdHistory $Stage 'rejected' $cur '' $m }
        throw
    }
    if (-not (Test-HdNewer ([string]$rel.version) $cur)) { return $false }
    $ver = [string]$rel.version
    if (Test-Path -LiteralPath (Join-Path $Stage ('bad-' + $ver))) { return $false }
    & $Log ('update: {0} -> {1}, downloading' -f $cur, $ver)
    try { $new = Save-HdRelease $rel $Stage }
    catch {
        $m = $_.Exception.Message
        if ($m -like 'rejected:*') { Add-HdHistory $Stage 'rejected' $cur $ver $m }
        throw
    }

    # The helper is the version that runs now: it must be able to roll back if the new one is broken.
    Copy-Item -LiteralPath $HdSelf -Destination (Join-Path $Stage 'helper.ps1') -Force -ErrorAction Stop

    $targets = New-Object Collections.Generic.List[object]
    $targets.Add([pscustomobject]@{ kind = $Kind; dest = $Dest; backup = (Join-Path $Stage 'prev') })
    if ($ProgramDir -and (Test-Path -LiteralPath (Join-Path $ProgramDir 'run.cmd')) -and -not (Test-Path -LiteralPath (Join-Path $ProgramDir '.git')) -and
        ([IO.Path]::GetFullPath($ProgramDir).TrimEnd('\') -ne [IO.Path]::GetFullPath($Dest).TrimEnd('\'))) {
        $targets.Add([pscustomobject]@{ kind = 'program'; dest = $ProgramDir; backup = (Join-Path $Stage 'prev-program') })
    }
    # The running program's own copy must update; the program folder is a bonus (it may be read-only or busy).
    $placed = New-Object Collections.Generic.List[object]
    foreach ($t in $targets) {
        try { Install-HdFiles $new (Get-HdMap $t.kind $new) $t.dest $t.backup; $placed.Add($t) }
        catch {
            $m = $_.Exception.Message
            if ($t.kind -eq $Kind) {
                foreach ($x in $placed) { Restore-HdFiles $x.dest $x.backup }
                Add-HdHistory $Stage 'failed' $cur $ver $m
                throw
            }
            Add-HdHistory $Stage 'failed' $cur $ver ('program folder left as it was: ' + $m)
            & $Log ('update: program folder left as it was: ' + $m)
        }
    }
    $targets = $placed

    $cmd = ''
    try { $cmd = [string](Get-CimInstance Win32_Process -Filter "ProcessId=$PID" -Property CommandLine -ErrorAction Stop).CommandLine } catch { }
    $pend = [pscustomobject]@{ version = $ver; from = $cur; kind = $Kind; task = $TaskName; cmd = $cmd; at = (Get-Date).ToString('s'); targets = $targets.ToArray() }
    [IO.File]::WriteAllText((Join-Path $Stage 'pending.json'), ($pend | ConvertTo-Json -Depth 4))
    Remove-Item -LiteralPath (Join-Path $Stage ('ok-' + $ver)) -Force -ErrorAction SilentlyContinue
    Add-HdHistory $Stage 'installed' $cur $ver ('files of ' + (($targets | ForEach-Object { $_.kind }) -join ' + '))
    & $Log ('update: {0} in place, restarting' -f $ver)
    if ($NoHelper) { return $true }
    $ps = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $conhost = Join-Path $env:WINDIR 'System32\conhost.exe'
    Start-Process -FilePath $conhost -WindowStyle Hidden -ArgumentList ('--headless "{0}" -NoProfile -ExecutionPolicy Bypass -File "{1}" -HdFinish -HdStage "{2}" -HdOldPid {3}' -f $ps, (Join-Path $Stage 'helper.ps1'), $Stage, $PID) | Out-Null
    $true
}

function Start-HdTarget($P) {
    if ($P.task) {
        try {
            $svc = New-Object -ComObject Schedule.Service
            $svc.Connect()
            $t = $svc.GetFolder('\').GetTask([string]$P.task)
            for ($i = 0; $i -lt 60 -and $t.State -eq 4; $i++) { Start-Sleep -Seconds 1; $t = $svc.GetFolder('\').GetTask([string]$P.task) }   # 4 = running: the old instance is still ending
            [void]$t.Run($null)
            return 'task'
        } catch { }
    }
    if ($P.cmd) {
        Start-Process -FilePath (Join-Path $env:WINDIR 'System32\conhost.exe') -ArgumentList ('--headless ' + [string]$P.cmd) -WindowStyle Hidden | Out-Null
        return 'command line'
    }
    'nothing to start'
}

function Stop-HdTarget($P) {
    if ($P.task) { try { $svc = New-Object -ComObject Schedule.Service; $svc.Connect(); $svc.GetFolder('\').GetTask([string]$P.task).Stop(0) } catch { } }
    if ($P.cmd) {
        foreach ($x in @(Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" -ErrorAction SilentlyContinue | Where-Object { $_.CommandLine -eq [string]$P.cmd -and $_.ProcessId -ne $PID })) {
            Stop-Process -Id $x.ProcessId -Force -ErrorAction SilentlyContinue
        }
    }
}

# ------------------------------------------------------------------ restart helper
if ($HdFinish) {
    $p = Read-HdPending $HdStage
    if (-not $p) { exit 1 }
    $hlog = Join-Path $HdStage 'helper.log'
    function Write-HdLog([string]$t) { try { [IO.File]::AppendAllText($hlog, ('{0} {1}{2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $t, "`r`n")) } catch { } }
    Write-HdLog ('helper: {0} -> {1}, waiting for pid {2}' -f $p.from, $p.version, $HdOldPid)
    if ($HdOldPid -gt 0) {
        try { Wait-Process -Id $HdOldPid -Timeout 120 -ErrorAction Stop } catch { }
        if (Get-Process -Id $HdOldPid -ErrorAction SilentlyContinue) { Write-HdLog 'old process still running after 120 s: stopping it'; Stop-Process -Id $HdOldPid -Force -ErrorAction SilentlyContinue; Start-Sleep -Seconds 2 }
    }
    if (-not $HdNoRestart) { Write-HdLog ('started the new version by ' + (Start-HdTarget $p)) }
    $ok = Join-Path $HdStage ('ok-' + $p.version)
    $deadline = (Get-Date).AddSeconds($HdWaitSec)
    while ((Get-Date) -lt $deadline -and -not (Test-Path -LiteralPath $ok)) { Start-Sleep -Seconds 2 }
    if (Test-Path -LiteralPath $ok) {
        Add-HdHistory $HdStage 'ok' $p.from $p.version ''
        Write-HdLog 'the new version confirmed a good start'
        Remove-Item -LiteralPath $ok, (Join-Path $HdStage 'pending.json') -Force -ErrorAction SilentlyContinue
        Remove-Item -LiteralPath (Join-Path $HdStage 'new') -Recurse -Force -ErrorAction SilentlyContinue
        exit 0
    }
    Write-HdLog ('no confirmation within {0} s: rolling back to {1}' -f $HdWaitSec, $p.from)
    if (-not $HdNoRestart) { Stop-HdTarget $p; Start-Sleep -Seconds 2 }
    foreach ($t in @($p.targets)) { Restore-HdFiles ([string]$t.dest) ([string]$t.backup) }
    try { [IO.File]::WriteAllText((Join-Path $HdStage ('bad-' + $p.version)), (Get-Date).ToString('s')) } catch { }
    Add-HdHistory $HdStage 'rolledback' $p.version $p.from ('the new version did not start within {0} s' -f $HdWaitSec)
    Remove-Item -LiteralPath (Join-Path $HdStage 'pending.json') -Force -ErrorAction SilentlyContinue
    if (-not $HdNoRestart) { Write-HdLog ('started the previous version by ' + (Start-HdTarget $p)) }
    exit 2
}
