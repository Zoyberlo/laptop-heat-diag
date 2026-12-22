#requires -Version 5.1
# Shared by ui.ps1 and monitor.ps1 (dot-sourced): monitor settings, the Gmail app password
# (encrypted with DPAPI for the current Windows user: only this user on this PC can read it)
# and sending a letter with attachments over SMTP.

Add-Type -AssemblyName System.Security
$MailEntropy = [Text.Encoding]::UTF8.GetBytes('heat-diag-monitor/v1')
$MailerDir = $PSScriptRoot

# The program is public: no address is built in. A local copy can carry defaults.local.json next to this file
# ({"mailTo": "...", "smtpUser": "..."}) to pre-fill the window; it is never in the repository or in a release.
function Get-MonitorDefaults {
    $d = [ordered]@{
        mailTo      = ''
        smtpUser    = ''
        smtpHost    = 'smtp.gmail.com'
        smtpPort    = 587
        smtpSsl     = $true
        reportHour  = 17
        intervalSec = 10
        autoUpdate  = $true     # update.ps1: signed releases from GitHub
        updateHours = 6
        programDir  = ''        # the unpacked program folder (run.cmd, ui.ps1): updated together with the monitor
        alerts      = $true     # urgent letters at once: unexpected shutdown, CPU at its temperature limit, fan stopped while hot, full freeze, heavy disk writes, SSD trouble, C: almost full
        weeklyTest  = $true     # a 3-minute cooling test once a week while nobody uses the laptop
    }
    $local = Join-Path $MailerDir 'defaults.local.json'
    if (Test-Path -LiteralPath $local) {
        try {
            $j = [IO.File]::ReadAllText($local) | ConvertFrom-Json
            foreach ($k in 'mailTo', 'smtpUser') { if ($j.$k) { $d[$k] = [string]$j.$k } }
            if (-not $d.smtpUser) { $d.smtpUser = $d.mailTo }
        } catch { }
    }
    $d
}

function Read-MonitorConfig([string]$Path) {
    $cfg = Get-MonitorDefaults
    if (Test-Path -LiteralPath $Path) {
        try {
            $j = [IO.File]::ReadAllText($Path) | ConvertFrom-Json
            foreach ($p in $j.PSObject.Properties) { $cfg[$p.Name] = $p.Value }
        } catch { }
    }
    $cfg
}

function Save-MonitorConfig([string]$Path, $Config) {
    $tmp = $Path + '.tmp'
    [IO.File]::WriteAllText($tmp, (([pscustomobject]$Config) | ConvertTo-Json), (New-Object Text.UTF8Encoding $false))
    Move-Item -LiteralPath $tmp -Destination $Path -Force
}

function Save-MailSecret([string]$Path, [string]$Plain) {
    $b = [Text.Encoding]::UTF8.GetBytes($Plain)
    $e = [Security.Cryptography.ProtectedData]::Protect($b, $MailEntropy, [Security.Cryptography.DataProtectionScope]::CurrentUser)
    [IO.File]::WriteAllBytes($Path, $e)
}

function Read-MailSecret([string]$Path) {
    if (-not (Test-Path -LiteralPath $Path)) { return $null }
    $e = [IO.File]::ReadAllBytes($Path)
    $b = [Security.Cryptography.ProtectedData]::Unprotect($e, $MailEntropy, [Security.Cryptography.DataProtectionScope]::CurrentUser)
    [Text.Encoding]::UTF8.GetString($b)
}

# Throws on failure; the message carries the server's own answer (e.g. "535-5.7.8 Username and Password not accepted").
# .NET SmtpClient is not used for the dialogue: when Gmail rejects the login it reports only "connection closed".
# MailMessage still builds the MIME text (UTF-8 subject, attachments): written to a temp pickup folder, no network.
function Send-HeatMail {
    param($Config, [string]$Password, [string]$Subject, [string]$Body, [string[]]$Attachments = @())
    $from = [string]$Config.smtpUser
    $rcpts = @([string]$Config.mailTo -split '[,;\s]+' | Where-Object { $_ })
    $dir = Join-Path ([IO.Path]::GetTempPath()) ('heat-diag-mail-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
    New-Item -ItemType Directory -Path $dir -Force | Out-Null
    try {
        $msg = New-Object Net.Mail.MailMessage
        $pick = New-Object Net.Mail.SmtpClient
        try {
            $msg.From = New-Object Net.Mail.MailAddress $from, ('heat-diag ' + $env:COMPUTERNAME)
            foreach ($to in $rcpts) { $msg.To.Add($to) }
            $msg.Subject = $Subject
            $msg.SubjectEncoding = [Text.Encoding]::UTF8
            $msg.Body = $Body
            $msg.BodyEncoding = [Text.Encoding]::UTF8
            foreach ($a in $Attachments) { if ($a) { $msg.Attachments.Add((New-Object Net.Mail.Attachment $a)) } }
            $pick.DeliveryMethod = [Net.Mail.SmtpDeliveryMethod]::SpecifiedPickupDirectory
            $pick.PickupDirectoryLocation = $dir
            $pick.Send($msg)
        } finally { $msg.Dispose(); $pick.Dispose() }
        $eml = Get-ChildItem -LiteralPath $dir -Filter *.eml | Select-Object -First 1
        $lines = [IO.File]::ReadAllText($eml.FullName) -split "`r`n"
    } catch {
        $e = $_.Exception
        while ($e.InnerException -and $e -is [Management.Automation.MethodInvocationException]) { $e = $e.InnerException }
        throw ('could not build the letter: ' + $e.Message)
    } finally { Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction SilentlyContinue }
    $k = 0
    while ($k -lt $lines.Count -and $lines[$k] -match '^X-(Sender|Receiver): ') { $k++ }   # pickup-folder headers
    $sb = New-Object Text.StringBuilder
    for ($j = $k; $j -lt $lines.Count; $j++) {
        $l = $lines[$j]
        if ($l.StartsWith('.')) { $l = '.' + $l }   # SMTP dot-stuffing
        [void]$sb.Append($l).Append("`r`n")
    }
    $data = $sb.ToString().TrimEnd("`r", "`n") + "`r`n.`r`n"
    $port = [int]$Config.smtpPort
    $a = @{ Server = [string]$Config.smtpHost; Tls = [bool]$Config.smtpSsl; User = $from; Password = ($Password -replace '\s', ''); From = $from; Rcpts = $rcpts; Data = $data }
    try { Invoke-SmtpDialog @a -Port $port -Implicit ($port -eq 465) }
    catch {
        $first = [string]$_
        # Port 587 blocked or broken on this network: Gmail also takes mail on 465 (TLS from the first byte).
        if ($a.Tls -and $port -eq 587 -and $first -match '^(no connection|TLS: |greeting: |EHLO: |STARTTLS: )') {
            try { Invoke-SmtpDialog @a -Port 465 -Implicit $true; return }
            catch { throw ('port 587: {0}; port 465: {1}' -f $first, $_) }
        }
        throw $first
    }
}

function Invoke-SmtpDialog {
    param([string]$Server, [int]$Port, [bool]$Tls, [bool]$Implicit, [string]$User, [string]$Password, [string]$From, [string[]]$Rcpts, [string]$Data)
    $client = New-Object Net.Sockets.TcpClient
    try {
        try { $ok = $client.ConnectAsync($Server, $Port).Wait(20000) } catch { $ok = $false; $why = $_.Exception.InnerException.InnerException.Message }
        if (-not $ok -or -not $client.Connected) { throw ('no connection to {0}:{1} {2}' -f $Server, $Port, $why) }
        $client.ReceiveTimeout = 60000; $client.SendTimeout = 120000
        $stream = $client.GetStream()
        $enc = New-Object Text.UTF8Encoding $false
        $io = $stream
        if ($Implicit) {
            $io = New-Object Net.Security.SslStream($stream, $false)
            try { $io.AuthenticateAsClient($Server, $null, [Security.Authentication.SslProtocols]::Tls12, $true) }
            catch { throw ('TLS: ' + $_.Exception.InnerException.Message) }
        }
        $script:SmtpR = New-Object IO.StreamReader($io, $enc)
        $script:SmtpW = New-Object IO.StreamWriter($io, $enc); $SmtpW.NewLine = "`r`n"; $SmtpW.AutoFlush = $true
        function Get-Reply {
            $all = @()
            do {
                try { $l = $script:SmtpR.ReadLine() } catch { $l = $null }
                if ($null -eq $l) { throw ('the server closed the connection' + $(if ($all.Count) { ' after: ' + ($all -join ' ') } else { '' })) }
                $all += $l
            } while ($l.Length -ge 4 -and $l[3] -eq '-')
            @{ Code = [int]$all[-1].Substring(0, 3); Text = ($all -join ' ') }
        }
        function Send-Cmd([string]$Cmd, [int[]]$Want, [string]$Step) {
            try {
                if ($Cmd) { $script:SmtpW.WriteLine($Cmd) }
                $r = Get-Reply
            } catch { throw ('{0}: {1}' -f $Step, ($_.Exception.Message -replace '^Exception calling .*?: "(.*)"$', '$1')) }
            if ($Want -notcontains $r.Code) { throw ('{0}: {1}' -f $Step, $r.Text) }
            $r
        }
        $helo = ([Net.Dns]::GetHostName() -replace '[^A-Za-z0-9-]', '-')
        [void](Send-Cmd '' 220 'greeting')
        $caps = Send-Cmd ('EHLO ' + $helo) 250 'EHLO'
        if ($Tls -and -not $Implicit) {
            if ($caps.Text -notmatch 'STARTTLS') { throw 'STARTTLS: the server does not offer it' }
            [void](Send-Cmd 'STARTTLS' 220 'STARTTLS')
            $ssl = New-Object Net.Security.SslStream($stream, $false)
            try { $ssl.AuthenticateAsClient($Server, $null, [Security.Authentication.SslProtocols]::Tls12, $true) }
            catch { throw ('TLS: ' + $_.Exception.InnerException.Message) }
            $script:SmtpR = New-Object IO.StreamReader($ssl, $enc)
            $script:SmtpW = New-Object IO.StreamWriter($ssl, $enc); $SmtpW.NewLine = "`r`n"; $SmtpW.AutoFlush = $true
            $caps = Send-Cmd ('EHLO ' + $helo) 250 'EHLO'
        }
        if ($Password) {
            $tok = [Convert]::ToBase64String($enc.GetBytes([char]0 + $User + [char]0 + $Password))
            [void](Send-Cmd ('AUTH PLAIN ' + $tok) 235 'login')
        }
        [void](Send-Cmd ('MAIL FROM:<{0}>' -f $From) 250 'MAIL FROM')
        foreach ($r in $Rcpts) { [void](Send-Cmd ('RCPT TO:<{0}>' -f $r) 250, 251 ('RCPT TO ' + $r)) }
        [void](Send-Cmd 'DATA' 354 'DATA')
        $script:SmtpW.Write($Data)
        [void](Send-Cmd '' 250 'sending the letter')
        try { $script:SmtpW.WriteLine('QUIT') } catch { }
    } finally { $client.Close() }
}

# Can this network reach the mail server? Three probes run in parallel, about 5 s at worst:
#   Smtp587 = TCP + the SMTP greeting (220); Smtp465 = TCP + TLS handshake;
#   Https = TLS handshake to www.google.com:443, to tell "mail ports blocked" from "no internet at all".
# Pure .NET async calls polled from this thread, so it also works inside a background runspace.
function Test-SendPaths {
    param($Config, [int]$TimeoutMs = 5000)
    $smtpHost = 'smtp.gmail.com'
    if ($Config -and $Config.smtpHost) { $smtpHost = [string]$Config.smtpHost }
    $probes = @(
        @{ Key = 'Smtp587'; Host = $smtpHost; Port = 587; Kind = 'banner' },
        @{ Key = 'Smtp465'; Host = $smtpHost; Port = 465; Kind = 'tls' },
        @{ Key = 'Https'; Host = 'www.google.com'; Port = 443; Kind = 'tls' }
    )
    $inner = { param($e) while ($e.InnerException) { $e = $e.InnerException }; $e.Message }
    $sw = [Diagnostics.Stopwatch]::StartNew()
    foreach ($p in $probes) {
        $p.Ok = $false; $p.Done = $false; $p.Why = 'timeout'; $p.Step = 'connect'; $p.Ssl = $null
        $p.Client = New-Object Net.Sockets.TcpClient
        try { $p.Task = $p.Client.ConnectAsync($p.Host, $p.Port) }
        catch { $p.Done = $true; $p.Why = 'no connection: ' + (& $inner $_.Exception) }
    }
    try {
        while ($sw.ElapsedMilliseconds -lt $TimeoutMs) {
            $pending = 0
            foreach ($p in $probes) {
                if ($p.Done) { continue }
                $t = $p.Task
                if (-not $t.IsCompleted) { $pending++; continue }
                if ($t.IsFaulted -or $t.IsCanceled) {
                    $p.Done = $true
                    $what = @{ connect = 'no connection'; banner = 'no greeting'; tls = 'TLS' }[$p.Step]
                    $p.Why = $what + ': ' + $(if ($t.Exception) { & $inner $t.Exception } else { 'cancelled' })
                    continue
                }
                try {
                    switch ($p.Step) {
                        'connect' {
                            $ns = $p.Client.GetStream()
                            if ($p.Kind -eq 'banner') {
                                $p.Buf = New-Object byte[] 512
                                $p.Task = $ns.ReadAsync($p.Buf, 0, $p.Buf.Length); $p.Step = 'banner'
                            } else {
                                $p.Ssl = New-Object Net.Security.SslStream($ns, $false)
                                $p.Task = $p.Ssl.AuthenticateAsClientAsync($p.Host, $null, [Security.Authentication.SslProtocols]::Tls12, $false); $p.Step = 'tls'
                            }
                            $pending++
                        }
                        'banner' {
                            $p.Done = $true
                            $n = [int]$p.Task.Result
                            $txt = [Text.Encoding]::ASCII.GetString($p.Buf, 0, $n).Trim()
                            if ($txt -match '^220') { $p.Ok = $true; $p.Why = 'ok' }
                            elseif ($n -eq 0) { $p.Why = 'no greeting: the server closed the connection' }
                            else { $p.Why = 'no greeting: ' + ($txt -split "`n")[0] }
                        }
                        'tls' {
                            $p.Done = $true
                            $p.Ok = [bool]$p.Ssl.IsAuthenticated
                            $p.Why = $(if ($p.Ok) { 'ok' } else { 'TLS: not authenticated' })
                        }
                    }
                } catch { $p.Done = $true; $p.Why = $p.Step + ': ' + (& $inner $_.Exception) }
            }
            if (-not $pending) { break }
            Start-Sleep -Milliseconds 20
        }
    } finally {
        foreach ($p in $probes) {
            try { if ($p.Ssl) { $p.Ssl.Dispose() } } catch { }
            try { $p.Client.Close() } catch { }
        }
    }
    $ms = $sw.ElapsedMilliseconds
    $r = [ordered]@{}
    foreach ($p in $probes) { $r[$p.Key] = [bool]$p.Ok }
    $r.Detail = (($probes | ForEach-Object { '{0}:{1} {2}' -f $_.Host, $_.Port, $_.Why }) -join '; ') + ('; {0} ms' -f $ms)
    $r.ElapsedMs = $ms
    [pscustomobject]$r
}

# ------------------------------------------------------------------ shared: Windows events (monitor.ps1 and heat-diag.ps1)
# Kept in this file because every installed copy of the monitor already has it (update.ps1 copies a fixed list).

# Named fields of an event (<Data Name="...">): decoding must not depend on the field order of a Windows build.
function Get-EventFields($Event) {
    $h = @{}
    try {
        $x = [xml]$Event.ToXml()
        foreach ($d in @($x.Event.EventData.Data)) {
            if ($d -is [Xml.XmlElement] -and $d.GetAttribute('Name')) { $h[$d.GetAttribute('Name')] = $d.InnerText }
        }
    } catch { }
    $h
}

# Event 6008 "the previous system shutdown at 8:52:51 on 17.12.2026 was unexpected": the time the previous session
# ended. Its binary data starts with that moment as a local SYSTEMTIME; the text fields are localized (and carry
# invisible direction marks), so they are only the fallback.
function Get-6008Time($Event) {
    foreach ($p in @($Event.Properties)) {
        $b = $p.Value
        if ($b -is [byte[]] -and $b.Length -ge 16) {
            try {
                return New-Object DateTime ([BitConverter]::ToUInt16($b, 0)), ([BitConverter]::ToUInt16($b, 2)), ([BitConverter]::ToUInt16($b, 6)),
                    ([BitConverter]::ToUInt16($b, 8)), ([BitConverter]::ToUInt16($b, 10)), ([BitConverter]::ToUInt16($b, 12))
            } catch { }
        }
    }
    $pr = @($Event.Properties)
    if ($pr.Count -ge 2) {
        $s = (([string]$pr[1].Value + ' ' + [string]$pr[0].Value) -replace '[\u200E\u200F\u202A-\u202E]', '').Trim()
        $t = [datetime]::MinValue
        foreach ($c in [Globalization.CultureInfo]::CurrentCulture, [Globalization.CultureInfo]::InvariantCulture) {
            if ([datetime]::TryParse($s, $c, [Globalization.DateTimeStyles]::AllowWhiteSpaces, [ref]$t)) { return $t }
        }
    }
    $null
}

$BugcheckNames = @{
    0x0A = 'IRQL_NOT_LESS_OR_EQUAL'; 0x19 = 'BAD_POOL_HEADER'; 0x1A = 'MEMORY_MANAGEMENT'; 0x1E = 'KMODE_EXCEPTION_NOT_HANDLED'
    0x3B = 'SYSTEM_SERVICE_EXCEPTION'; 0x50 = 'PAGE_FAULT_IN_NONPAGED_AREA'; 0x77 = 'KERNEL_STACK_INPAGE_ERROR'; 0x7A = 'KERNEL_DATA_INPAGE_ERROR'
    0x7E = 'SYSTEM_THREAD_EXCEPTION_NOT_HANDLED'; 0x9F = 'DRIVER_POWER_STATE_FAILURE'; 0xA0 = 'INTERNAL_POWER_ERROR'; 0xC2 = 'BAD_POOL_CALLER'
    0xD1 = 'DRIVER_IRQL_NOT_LESS_OR_EQUAL'; 0xEF = 'CRITICAL_PROCESS_DIED'; 0xF4 = 'CRITICAL_OBJECT_TERMINATION'; 0x101 = 'CLOCK_WATCHDOG_TIMEOUT'
    0x109 = 'CRITICAL_STRUCTURE_CORRUPTION'; 0x116 = 'VIDEO_TDR_FAILURE'; 0x117 = 'VIDEO_TDR_TIMEOUT_DETECTED'; 0x119 = 'VIDEO_SCHEDULER_INTERNAL_ERROR'
    0x124 = 'WHEA_UNCORRECTABLE_ERROR'; 0x133 = 'DPC_WATCHDOG_VIOLATION'; 0x139 = 'KERNEL_SECURITY_CHECK_FAILURE'; 0x154 = 'UNEXPECTED_STORE_EXCEPTION'
    0x1D3 = 'DRIVER_PNP_WATCHDOG'
}
$BugcheckHints = @{
    0x124 = 'апаратна помилка: процесор, памʼять, живлення або перегрів'; 0x101 = 'ядро процесора перестало відповідати'
    0x116 = 'відеодрайвер'; 0x117 = 'відеодрайвер'; 0x119 = 'відеодрайвер'; 0x7A = 'диск не віддав дані'; 0x77 = 'диск не віддав дані'
    0x9F = 'драйвер під час сну чи пробудження'; 0xA0 = 'керування живленням'; 0x133 = 'драйвер завис'; 0x1A = 'памʼять або драйвер'
    0x50 = 'памʼять або драйвер'; 0xEF = 'системний процес завершився'; 0x154 = 'памʼять або диск'
}

# Kernel-Power 41 ("rebooted without cleanly shutting down") in plain words, with the end time of the previous
# session from the 6008 event written at the same boot.
function Get-ShutdownInfo($Ev41, $Events6008) {
    $f = Get-EventFields $Ev41
    $num = { param($k) $v = 0L; if ($f.ContainsKey($k) -and [long]::TryParse(([string]$f[$k]).Trim(), [ref]$v)) { $v } else { 0L } }
    $yes = { param($k) ([string]$f[$k]).Trim() -eq 'true' }
    $boot = [datetime]$Ev41.TimeCreated
    $last = $null
    foreach ($e in @($Events6008 | Where-Object { $_ -and $_.TimeCreated -ge $boot.AddMinutes(-2) -and $_.TimeCreated -le $boot.AddMinutes(20) } | Sort-Object TimeCreated)) {
        $last = Get-6008Time $e
        if ($last) { break }
    }
    $bc = & $num 'BugcheckCode'
    $pbt = & $num 'PowerButtonTimestamp'
    $pbAt = $null
    if ($pbt -gt 116444736000000000 -and $pbt -lt 3e18) { try { $pbAt = [DateTime]::FromFileTime($pbt) } catch { } }
    $info = [pscustomobject]@{
        Boot = $boot; LastAlive = $last; Bugcheck = [int]$bc; BugcheckName = [string]$BugcheckNames[[int]$bc]
        PowerButton = ($pbt -ne 0); PowerButtonAt = $pbAt; LongPress = (& $yes 'LongPowerButtonPressDetected')
        SleepState = [int](& $num 'SleepInProgress'); Standby = (& $yes 'ConnectedStandbyInProgress'); Whea = [int](& $num 'WHEABootErrorCount')
        Fields = $f.Count; Text = ''
    }
    $parts = New-Object Collections.Generic.List[string]
    if ($info.Bugcheck -ne 0) {
        $hint = $BugcheckHints[$info.Bugcheck]
        $parts.Add(('був синій екран: код 0x{0:X}{1}{2}' -f $info.Bugcheck, $(if ($info.BugcheckName) { ' ' + $info.BugcheckName } else { '' }), $(if ($hint) { ' (' + $hint + ')' } else { '' })))
    } else { $parts.Add('синього екрана не було') }
    if ($info.LongPress) { $parts.Add('кнопку живлення тримали довго, тобто ноутбук вимкнули примусово') }
    elseif ($info.PowerButton) { $parts.Add(('перед цим натискали кнопку живлення{0}' -f $(if ($pbAt) { ' (' + $pbAt.ToString('HH:mm:ss') + ')' } else { '' }))) }
    else { $parts.Add('натискання кнопки живлення Windows не зафіксувала') }
    if ($info.SleepState -gt 0) { $parts.Add(('це сталося під час переходу в сон (S{0})' -f $info.SleepState)) }
    elseif ($info.Standby) { $parts.Add('це сталося в сучасному режимі очікування') }
    else { $parts.Add('не під час переходу в сон') }
    if ($info.Whea -gt 0) { $parts.Add(('під час запуску Windows побачила апаратні помилки (WHEA): {0}' -f $info.Whea)) }
    $when = if ($last) {
        $gap = $boot - $last
        $gapText = if ($gap.TotalMinutes -ge 1) { if ($gap.TotalHours -ge 1) { '{0} год {1} хв' -f [math]::Floor($gap.TotalHours), $gap.Minutes } else { '{0} хв' -f [math]::Round($gap.TotalMinutes) } } else { 'одразу' }
        'Попередній сеанс обірвався {0} о {1}; знову ввімкнули о {2} ({3} потому)' -f $last.ToString('dd.MM'), $last.ToString('HH:mm:ss'), $boot.ToString('HH:mm'), $gapText
    } else { 'Запуск о {0} після аварійного вимкнення; коли саме обірвався попередній сеанс, Windows не записала' -f $boot.ToString('dd.MM HH:mm') }
    $likely = if ($info.Bugcheck -ne 0) { '' }
        elseif ($info.LongPress -or $info.PowerButton) { ' Найімовірніше, ноутбук завис і його вимкнули кнопкою.' }
        elseif ($info.SleepState -gt 0 -or $info.Standby) { ' Так буває, коли драйвер не дає ноутбуку заснути чи прокинутись.' }
        else { ' Так буває, коли ноутбук зависає й його вимикають довгим натисканням кнопки (Windows цього часто не бачить), коли раптово зникає живлення (розряджена батарея) або коли спрацьовує аварійний захист від перегріву.' }
    if (-not $f.Count) { $parts.Clear(); $parts.Add('подробиць подія не містить') }
    $info.Text = $when + ': ' + ($parts -join ', ') + '.' + $likely
    $info
}

function Get-BusName([int]$Bus) {
    switch ($Bus) { 1 { 'SCSI' } 3 { 'ATA' } 7 { 'USB' } 8 { 'RAID' } 10 { 'SAS' } 11 { 'SATA' } 12 { 'SD' } 13 { 'MMC' } 15 { 'віртуальний' } 17 { 'NVMe' } default { 'шина ' + $Bus } }
}

# Physical disks now: number (\Device\HarddiskN), model, bus, SSD/HDD, size.
function Get-DiskInventory {
    $out = New-Object Collections.Generic.List[object]
    try {
        foreach ($d in @(Get-CimInstance -Namespace 'root/Microsoft/Windows/Storage' -ClassName MSFT_PhysicalDisk -ErrorAction Stop)) {
            $media = switch ([int]$d.MediaType) { 3 { 'HDD' } 4 { 'SSD' } default { '' } }
            $num = -1; if (-not [int]::TryParse([string]$d.DeviceId, [ref]$num)) { continue }
            $out.Add([pscustomobject]@{ Number = $num; Model = ([string]$d.FriendlyName).Trim(); Bus = (Get-BusName ([int]$d.BusType)); Media = $media; SizeGB = [math]::Round([double]$d.Size / 1GB); Last = $null; Gone = $false })
        }
    } catch { }
    if (-not $out.Count) {
        try {
            foreach ($d in @(Get-CimInstance Win32_DiskDrive -ErrorAction Stop)) {
                $bus = if ([string]$d.InterfaceType -eq 'USB' -or [string]$d.PNPDeviceID -like 'USBSTOR*') { 'USB' } elseif ([string]$d.PNPDeviceID -match 'NVME') { 'NVMe' } else { [string]$d.InterfaceType }
                $out.Add([pscustomobject]@{ Number = [int]$d.Index; Model = ([string]$d.Model).Trim(); Bus = $bus; Media = ''; SizeGB = [math]::Round([double]$d.Size / 1GB); Last = $null; Gone = $false })
            }
        } catch { }
    }
    , $out.ToArray()
}

# Disks Windows saw arrive or leave (Partition/Diagnostic 1006, readable without admin rights): which model had
# which number at a given moment, also for a USB stick pulled out long ago and while the monitor was not running.
function Get-DiskHistory([datetime]$Since) {
    $out = New-Object Collections.Generic.List[object]
    try {
        foreach ($e in @(Get-WinEvent -FilterHashtable @{ LogName = 'Microsoft-Windows-Partition/Diagnostic'; Id = 1006; StartTime = $Since } -MaxEvents 500 -ErrorAction Stop)) {
            $h = Get-EventFields $e
            $num = -1; if (-not [int]::TryParse([string]$h.DiskNumber, [ref]$num)) { continue }
            $mf = ([string]$h.Manufacturer).Trim(); $mo = ([string]$h.Model).Trim()
            if ($mf -eq 'NULL') { $mf = '' }
            $model = if ($mf -and $mo -notlike "$mf*") { "$mf $mo" } elseif ($mo) { $mo } else { $mf }
            if (-not $model) { continue }
            $cap = 0.0; [void][double]::TryParse([string]$h.Capacity, [ref]$cap)
            $bus = 0; [void][int]::TryParse([string]$h.BusType, [ref]$bus)
            $media = switch ([string]$h.IncursSeekPenalty) { 'true' { 'HDD' } 'false' { 'SSD' } default { '' } }
            $out.Add([pscustomobject]@{ Number = $num; Model = $model; Bus = (Get-BusName $bus); Media = $media; SizeGB = [math]::Round($cap / 1GB); Last = $e.TimeCreated; Gone = ($cap -le 0) })
        }
    } catch { }
    , $out.ToArray()
}

function Get-DiskLabel($Disk) {
    if (-not $Disk) { return '' }
    $kind = switch ([string]$Disk.Bus) {
        'USB' { 'USB-накопичувач (флешка чи зовнішній диск)' }
        { $_ -in 'SD', 'MMC' } { 'картка памʼяті' }
        { $_ -in 'NVMe', 'SATA', 'ATA', 'RAID', 'SAS', 'SCSI' } { if ($Disk.Media -eq 'HDD') { 'внутрішній жорсткий диск' } else { 'внутрішній SSD' } }
        default { 'диск' }
    }
    '{0} {1} ({2}{3})' -f $kind, $Disk.Model, $Disk.Bus, $(if ($Disk.SizeGB -gt 0) { ', {0} ГБ' -f $Disk.SizeGB } else { '' })
}

# Which disk an event 7/11/51/129/153 is about ("\Device\Harddisk1\DR2" -> disk 1), in words. $Now: disks connected
# now; $Known: Get-DiskHistory (the last arrival of that number before the event names it best).
function Get-DiskEventLabel($Event, $Now, $Known = @()) {
    $txt = (@($Event.Properties | ForEach-Object { [string]$_.Value }) -join ' ') + ' ' + [string]$Event.Message
    $m = [regex]::Match($txt, 'Harddisk(\d+)')
    if ($m.Success) {
        $n = [int]$m.Groups[1].Value
        $at = [datetime]$Event.TimeCreated
        $cur = @($Now | Where-Object { $_.Number -eq $n })[0]
        $k = @($Known | Where-Object { $_.Number -eq $n -and $_.Last -and $_.Last -le $at.AddSeconds(5) -and -not $_.Gone } | Sort-Object Last)
        if ($k.Count) {
            $d = $k[-1]
            $still = $cur -and $cur.Model -eq $d.Model
            return ('диск {0}: {1}{2}' -f $n, (Get-DiskLabel $d), $(if ($still) { '' } else { ', зараз відʼєднаний' }))
        }
        if ($cur) { return ('диск {0}: {1}' -f $n, (Get-DiskLabel $cur)) }
        $inner = (@($Now | Where-Object { $_.Bus -ne 'USB' } | ForEach-Object { 'диск {0} {1}' -f $_.Number, $_.Model })) -join ', '
        return ('диск {0}, зараз не підключений: найімовірніше флешка чи зовнішній диск{1}' -f $n, $(if ($inner) { ' (внутрішній: ' + $inner + ')' } else { '' }))
    }
    $m = [regex]::Match($txt, 'RaidPort(\d+)')
    if ($m.Success) { return ('контролер дисків RaidPort{0}' -f $m.Groups[1].Value) }
    ''
}
function Get-DiskEventWhat([int]$Id) {
    switch ($Id) { 7 { 'пошкоджений блок' } 11 { 'помилка контролера' } 51 { 'помилка під час роботи з файлом підкачки' } 129 { 'диск не відповідав, Windows скинула його' } 153 { 'операцію довелося повторити' } default { 'помилка' } }
}

# Unexpected shutdowns of a period: one per Kernel-Power 41 (decoded, with the 6008 of the same boot), plus a 6008
# with no 41 next to it. Oldest first.
function Get-Crashes($Kp41, $E6008) {
    $out = New-Object Collections.Generic.List[object]
    foreach ($k in @($Kp41 | Where-Object { $_ } | Sort-Object TimeCreated)) { $out.Add((Get-ShutdownInfo $k $E6008)) }
    foreach ($e in @($E6008 | Where-Object { $_ })) {
        $t = $e.TimeCreated
        if (@($Kp41 | Where-Object { $_ -and $t -ge $_.TimeCreated.AddMinutes(-2) -and $t -le $_.TimeCreated.AddMinutes(20) }).Count) { continue }
        $la = Get-6008Time $e
        $out.Add([pscustomobject]@{ Boot = $t; LastAlive = $la; Bugcheck = 0; BugcheckName = ''; PowerButton = $false; PowerButtonAt = $null; LongPress = $false
            SleepState = 0; Standby = $false; Whea = 0; Fields = 0
            Text = ('Попередній сеанс обірвався {0}; знову ввімкнули о {1}. Подробиць Windows не записала (є лише подія 6008).' -f $(if ($la) { $la.ToString('dd.MM о HH:mm:ss') } else { 'невідомо коли' }), $t.ToString('HH:mm')) })
    }
    , @($out | Sort-Object Boot)
}

# Disk errors grouped by disk: label, count per kind, last time; Removable for a USB stick or memory card.
function Get-DiskErrorGroups($Events, $Now, $Known = @()) {
    $g = [ordered]@{}
    foreach ($e in @($Events | Where-Object { $_ } | Sort-Object TimeCreated)) {
        $lab = Get-DiskEventLabel $e $Now $Known
        if (-not $lab) { $lab = 'диск не вказано' }
        if (-not $g.Contains($lab)) { $g[$lab] = [pscustomobject]@{ Label = $lab; Count = 0; Ids = @{}; Last = $null; Removable = ($lab -match 'USB-накопичувач|картка памʼяті|флешка') } }
        $x = $g[$lab]; $x.Count++; $x.Ids[[int]$e.Id] = [int]$x.Ids[[int]$e.Id] + 1; $x.Last = $e.TimeCreated
    }
    , @($g.Values)
}
function Format-DiskErrorGroup($G) {
    $what = (@($G.Ids.Keys | Sort-Object | ForEach-Object { '{0} (подія {1}){2}' -f (Get-DiskEventWhat $_), $_, $(if ($G.Ids[$_] -gt 1) { ' ×' + $G.Ids[$_] } else { '' }) })) -join ', '
    '{0} — {1}, востаннє {2}' -f $G.Label, $what, $G.Last.ToString('dd.MM HH:mm')
}

# ---- SSD health and free space (monitor and one-off check)
# One drive's health from smartctl -i -A -j: lifetime writes and reads in decimal GB (the unit of an SSD's TBW),
# wear, spare blocks, media errors, critical warning, unsafe shutdowns. NVMe: the drive's health log, in data units
# of 512,000 bytes. SATA: attributes 241/242 when their unit is known, a wear attribute whose normalised value counts
# down from 100, reallocated + uncorrectable sectors as media errors. $null for anything else (a USB stick).
# Hard disks (rotation_rate above 0, or $Media 'HDD' from Get-DriveMedia: without admin rights smartctl does not see the
# rotation rate): no wear; bad sectors = reallocated + reported uncorrectable + the ones waiting for a verdict (197/198).
function ConvertFrom-SmartJson($O, [string]$Dev = '', [string]$Media = '') {
    if (-not $O) { return $null }
    $r = [ordered]@{ Model = ([string]$O.model_name).Trim(); Serial = ([string]$O.serial_number).Trim(); Bus = ''; WrittenGB = $null; ReadGB = $null
        WearPct = $null; SparePct = $null; MediaErrors = $null; CriticalWarning = $null; UnsafeShutdowns = $null; PowerOnHours = $null; TempC = $null; Passed = $null; Dev = $Dev; Media = $Media }
    if ($null -ne $O.rotation_rate) { $r.Media = if ([double]$O.rotation_rate -gt 0) { 'HDD' } else { 'SSD' } }
    if ($O.power_on_time -and $null -ne $O.power_on_time.hours) { $r.PowerOnHours = [double]$O.power_on_time.hours }
    if ($O.temperature -and $null -ne $O.temperature.current) { $r.TempC = [double]$O.temperature.current }
    if ($O.smart_status -and $null -ne $O.smart_status.passed) { $r.Passed = [bool]$O.smart_status.passed }
    $h = $O.nvme_smart_health_information_log
    if ($h) {
        $r.Bus = 'NVMe'; $r.Media = 'SSD'
        if ($null -ne $h.data_units_written) { $r.WrittenGB = [double]$h.data_units_written * 512000 / 1e9 }
        if ($null -ne $h.data_units_read) { $r.ReadGB = [double]$h.data_units_read * 512000 / 1e9 }
        foreach ($k in @(@('WearPct', 'percentage_used'), @('SparePct', 'available_spare'), @('MediaErrors', 'media_errors'), @('CriticalWarning', 'critical_warning'), @('UnsafeShutdowns', 'unsafe_shutdowns'))) {
            if ($null -ne $h.($k[1])) { $r[$k[0]] = [double]$h.($k[1]) }
        }
        if ($null -eq $r.PowerOnHours -and $null -ne $h.power_on_hours) { $r.PowerOnHours = [double]$h.power_on_hours }
    } elseif ($O.ata_smart_attributes) {
        $r.Bus = 'SATA'
        $hdd = $r.Media -eq 'HDD'; $wait = $null
        $bs = if ([double]$O.logical_block_size -gt 0) { [double]$O.logical_block_size } else { 512.0 }
        $unit = { param([string]$Name) if ($Name -match 'LBA') { $bs } elseif ($Name -match '32MiB') { 32MB } elseif ($Name -match 'GiB') { 1GB } elseif ($Name -match 'GB') { 1e9 } else { $null } }
        foreach ($a in @($O.ata_smart_attributes.table)) {
            $raw = [double]$a.raw.value
            switch ([int]$a.id) {
                241 { $u = & $unit ([string]$a.name); if ($u) { $r.WrittenGB = $raw * $u / 1e9 } }
                242 { $u = & $unit ([string]$a.name); if ($u) { $r.ReadGB = $raw * $u / 1e9 } }
                { $hdd -and $_ -in 197, 198 } { $wait = [math]::Max([double]$wait, $raw); break }
                { $hdd -and $_ -in 177, 192, 202, 231, 233 } { break }   # other meanings on a hard disk
                { $_ -in 177, 202, 231, 233 } { if ($null -eq $r.WearPct -and $null -ne $a.value) { $r.WearPct = [double][math]::Max(0, 100 - [int]$a.value) } }
                { $_ -in 5, 187, 198 } { $r.MediaErrors = [double]$r.MediaErrors + $raw }
                { $_ -in 174, 192 } { if ($null -eq $r.UnsafeShutdowns) { $r.UnsafeShutdowns = $raw } }
            }
        }
        if ($null -ne $wait) { $r.MediaErrors = [double]$r.MediaErrors + $wait }
        if ($r.Passed -eq $false) { $r.CriticalWarning = 4.0 }   # the drive's own verdict "failing": as NVMe's "reliability degraded"
        elseif ($null -ne $r.Passed) { $r.CriticalWarning = 0.0 }
    } else { return $null }
    if (-not $r.Serial) { $r.Serial = if ($Dev) { $Dev } else { $r.Model } }
    [pscustomobject]$r
}
# pairs, not an [ordered] table: indexing one of those with an int takes the item at that position, not the key
$SsdWarnBits = @(@(1, 'резерв вільних блоків нижче порогу'), @(2, 'температура поза межами'), @(4, 'надійність знизилась'), @(8, 'диск перейшов у режим лише читання'), @(16, 'збій резервного живлення'))
function Get-SsdWarnText([int]$Bits) {
    $t = @($SsdWarnBits | Where-Object { $Bits -band $_[0] } | ForEach-Object { $_[1] })
    if ($t.Count) { $t -join ', ' } else { 'код ' + $Bits }
}

# Free space of the drive Windows runs from, in GB as Explorer shows them (what this user may still use).
function Get-SystemSpace {
    try {
        $d = New-Object IO.DriveInfo ($env:SystemDrive)
        if ($d.IsReady -and $d.TotalSize -gt 0) { return [pscustomobject]@{ Drive = $env:SystemDrive; FreeGB = $d.AvailableFreeSpace / 1GB; SizeGB = $d.TotalSize / 1GB; Pct = $d.AvailableFreeSpace / $d.TotalSize * 100 } }
    } catch { }
    $null
}
# Little room left: under 10 GB, or under 10% of the drive (but not when that is still 50 GB or more, on a big disk).
function Test-LowSpace([double]$FreeGB, [double]$SizeGB) { $FreeGB -lt 10 -or ($SizeGB -gt 0 -and $FreeGB / $SizeGB -lt 0.1 -and $FreeGB -lt 50) }

# ------------------------------------------------------------------ shared: hardware errors, battery, devices
# WHEA-Logger events ("A fatal / corrected hardware error has occurred") in plain words. The event ids, their field
# names and the value tables come from the provider's own manifest in Windows 11. Fatal: the machine could not recover
# (it froze or restarted, and Windows wrote the event at the next start). Fixed: the hardware corrected it itself.
# Id 3 is informational and is no error.
$WheaFatalIds = 1, 16, 18, 20, 22, 24, 26, 29, 40, 42, 44, 46, 48
$WheaFixedIds = 2, 17, 19, 21, 23, 25, 27, 28, 41, 43, 45, 47, 49
$WheaCpuTypes = @{   # ErrorType of 18 and 19; 11 is the memory controller, see below
    2 = 'памʼять мікрокоду'; 5 = 'внутрішній таймер: ядро не відповіло вчасно'; 6 = 'внутрішня помилка'; 7 = 'кеш'
    8 = 'TLB, таблиця адрес памʼяті'; 9 = 'кеш'; 10 = 'внутрішня шина'; 12 = 'внутрішня помилка парності'
}
$PciEnumRoot = 'HKLM:\SYSTEM\CurrentControlSet\Enum\PCI'
$PciNames = @{}

# "0x8086" or "32902" -> number; $null when there is none
function ConvertTo-EventNumber($V) {
    $s = ([string]$V).Trim()
    $n = 0L
    if ($s -match '^0x([0-9a-fA-F]{1,16})$') {
        if ([long]::TryParse($Matches[1], [Globalization.NumberStyles]::HexNumber, [Globalization.CultureInfo]::InvariantCulture, [ref]$n)) { return $n }
    } elseif ([long]::TryParse($s, [ref]$n)) { return $n }
    $null
}

# The name Windows gives a PCI device, found by its vendor and device numbers.
function Get-PciDeviceName([string]$Id) {
    if ($Id -notmatch 'VEN_([0-9A-Fa-f]{4})&DEV_([0-9A-Fa-f]{4})') { return '' }
    $ven = $Matches[1].ToUpper(); $dev = $Matches[2].ToUpper()
    if ($ven -in '0000', 'FFFF') { return '' }
    $short = 'VEN_{0}&DEV_{1}' -f $ven, $dev
    if ($PciNames.ContainsKey($short)) { return $PciNames[$short] }
    $name = ''
    foreach ($k in @(Get-ChildItem -Path $PciEnumRoot -ErrorAction SilentlyContinue | Where-Object { $_.PSChildName -like ($short + '*') })) {
        foreach ($i in @(Get-ChildItem -LiteralPath $k.PSPath -ErrorAction SilentlyContinue)) {
            $p = Get-ItemProperty -LiteralPath $i.PSPath -ErrorAction SilentlyContinue
            foreach ($v in [string]$p.FriendlyName, [string]$p.DeviceDesc) { if (-not $name -and $v) { $name = ($v -replace '^@.*;', '').Trim() } }
            if ($name) { break }
        }
        if ($name) { break }
    }
    $PciNames[$short] = if ($name) { $name } else { $short }
    $PciNames[$short]
}

# One event -> Fatal, Kind (cpu, memory, pcie, other), What (text), Core (APIC id or $null), Key (the same trouble
# again has the same key). $null for an informational event.
function Get-WheaInfo($Event) {
    $id = [int]$Event.Id
    $fatal = $null
    if ($id -in $WheaFatalIds) { $fatal = $true }
    elseif ($id -in $WheaFixedIds) { $fatal = $false }
    elseif ($id -ne 3 -and $Event.Level -in 1, 2) { $fatal = $true }
    elseif ($id -ne 3 -and $Event.Level -eq 3) { $fatal = $false }
    if ($null -eq $fatal) { return $null }
    $f = Get-EventFields $Event
    $kind = 'other'; $what = 'Windows не вказала, який саме вузол'; $core = $null
    $type = ConvertTo-EventNumber $f['ErrorType']
    if ($id -in 18, 19) {
        if ($type -eq 11) { $kind = 'memory'; $what = 'памʼять (про збій повідомив її контролер у процесорі)' }
        else { $kind = 'cpu'; $t = if ($null -ne $type) { $WheaCpuTypes[[int]$type] } else { '' }; $what = 'процесор' + $(if ($t) { ' (' + $t + ')' } else { '' }) }
        $core = ConvertTo-EventNumber $f['ApicId']
        if ($null -ne $core -and ($core -lt 0 -or $core -ge 4294967295)) { $core = $null }
    } elseif ($id -in 20, 21) {   # AMD Northbridge: 0 and 8 are ECC memory errors
        if ($type -in 0, 8) { $kind = 'memory'; $what = 'памʼять (про збій повідомив її контролер у процесорі)' } else { $kind = 'cpu'; $what = 'процесор (північний міст)' }
    } elseif ($id -in 28, 29) { $kind = 'cpu'; $what = 'процесор' }
    elseif ($id -in 22, 23, 46, 47, 48, 49) { $kind = 'memory'; $what = 'памʼять' }
    elseif ($id -in 16, 17, 24, 25, 26, 27, 40, 41, 42, 43, 44, 45) {
        $kind = 'pcie'
        # the device behind the port when Windows names it, otherwise the port itself
        $dev = Get-PciDeviceName ([string]$f['SecondaryDeviceName'])
        if (-not $dev) { $dev = Get-PciDeviceName ([string]$f['PrimaryDeviceName']) }
        if (-not $dev) {
            $v = ConvertTo-EventNumber $(if ($f.ContainsKey('VendorID')) { $f['VendorID'] } else { $f['VendorId'] })
            $d = ConvertTo-EventNumber $(if ($f.ContainsKey('DeviceID')) { $f['DeviceID'] } else { $f['DeviceId'] })
            if ($null -ne $v -and $null -ne $d) { $dev = Get-PciDeviceName ('VEN_{0:X4}&DEV_{1:X4}' -f $v, $d) }
        }
        $what = 'шина PCIe' + $(if ($dev) { ', ' + $dev } else { '' })
    }
    [pscustomobject]@{ Fatal = $fatal; Kind = $kind; What = $what; Core = $core; Key = ('{0}|{1}|{2}' -f $kind, $(if ($fatal) { 'fatal' } else { 'fixed' }), $what) }
}

# Events of the same trouble together, the most serious first. Recent: its last three events.
function Get-WheaGroups($Events) {
    $g = [ordered]@{}
    foreach ($e in @($Events | Where-Object { $_ } | Sort-Object TimeCreated)) {
        $i = Get-WheaInfo $e
        if (-not $i) { continue }
        if (-not $g.Contains($i.Key)) {
            $g[$i.Key] = [pscustomobject]@{ Key = $i.Key; Fatal = $i.Fatal; Kind = $i.Kind; What = $i.What; Count = 0; First = $e.TimeCreated; Last = $null; Cores = @(); Recent = @() }
        }
        $x = $g[$i.Key]
        $x.Count++; $x.Last = $e.TimeCreated
        if ($null -ne $i.Core -and $i.Core -notin $x.Cores) { $x.Cores += $i.Core }
        $x.Recent = @(@($x.Recent) + $e | Select-Object -Last 3)
    }
    @($g.Values | Sort-Object @{ Expression = { -not $_.Fatal } }, @{ Expression = { @('cpu', 'memory', 'other', 'pcie').IndexOf($_.Kind) } }, @{ Expression = { -$_.Count } })
}

function Format-WheaGroup($G) {
    $cores = @($G.Cores | Sort-Object)
    '{0}: {1}{2}; разів: {3}, востаннє {4}' -f $(if ($G.Fatal) { 'критична помилка' } else { 'помилка, яку залізо виправило саме' }), $G.What,
        $(if ($cores.Count -eq 1) { ', ядро APIC ' + $cores[0] } elseif ($cores.Count -gt 1 -and $cores.Count -le 6) { ', ядра APIC ' + ($cores -join ', ') } elseif ($cores.Count) { ', різні ядра' } else { '' }),
        $G.Count, ([datetime]$G.Last).ToString('dd.MM о HH:mm', [Globalization.CultureInfo]::InvariantCulture)
}

# PCIe links correct single errors all the time without harm; anything else is worth attention from the first one.
$WheaPcieMany = 100
function Test-WheaSerious($G) { $G.Fatal -or $G.Kind -ne 'pcie' -or $G.Count -ge $WheaPcieMany }

function Get-WheaAdvice([string]$Kind, [bool]$Fatal) {
    if ($Kind -eq 'cpu') {
        $(if ($Fatal) { 'Процесор знайшов помилку, яку не зміг виправити: після такого ноутбук зависає або перезавантажується.' } else { 'Процесор сам виправив помилку, дані цілі, але справний робить це вкрай рідко.' }) +
            ' Причини: перегрів, нестабільне живлення, розгін чи знижена напруга, застарілий BIOS або сам процесор. Що робити: прибрати розгін і зниження напруги, якщо їх налаштовували, оновити BIOS із сайту виробника, почистити охолодження. Якщо повторюється, ноутбук має подивитися майстер.'
    } elseif ($Kind -eq 'memory') {
        $(if ($Fatal) { 'Памʼять віддала зіпсовані дані: після такого ноутбук зависає, показує синій екран або псує файли.' } else { 'Памʼять помилилася, але цього разу помилку виправлено.' }) +
            ' Що робити: скопіювати важливі файли і перевірити памʼять програмою MemTest86+ з флешки, краще за ніч. Якщо вона знайде помилки, знімну планку міняють, а розпаяну на платі може замінити лише майстер.'
    } elseif ($Kind -eq 'pcie') {
        if ($Fatal) { 'Обірвався звʼязок із пристроєм на платі: це буває SSD, Wi-Fi або відеокарта. Що робити: оновити BIOS і драйвер цього пристрою, перевірити, чи щільно він сидить у розʼємі. Якщо це SSD, спершу скопіювати важливі файли.' }
        else { 'Шина виправляє такі помилки сама, дані цілі, поодинокі нешкідливі. Коли їх сотні, варто оновити BIOS і драйвер цього пристрою, а потім перевірити, чи щільно він сидить у розʼємі.' }
    } else { 'Залізо повідомило про помилку без подробиць. Що робити: оновити BIOS із сайту виробника і подивитися, чи повториться. Якщо поряд є зависання чи раптові вимкнення, ноутбук має подивитися майстер.' }
}

# Battery wear as Windows knows it (powercfg /batteryreport, no admin rights): one object per battery.
function ConvertFrom-BatteryXml([xml]$X) {
    foreach ($b in @($X.BatteryReport.Batteries.Battery | Where-Object { $_ })) {
        $d = ConvertTo-EventNumber $b.DesignCapacity; $f = ConvertTo-EventNumber $b.FullChargeCapacity; $c = ConvertTo-EventNumber $b.CycleCount
        if (-not $d -or -not $f -or $d -lt 1000) { continue }   # some batteries report nothing useful
        [pscustomobject]@{ Name = (([string]$b.Manufacturer).Trim() + ' ' + ([string]$b.Id).Trim()).Trim(); DesignWh = [math]::Round($d / 1000, 1); FullWh = [math]::Round($f / 1000, 1)
            HealthPct = [math]::Round($f / $d * 100, 1); Cycles = $(if ($c) { $c } else { $null }) }   # 0 cycles: the battery does not count them
    }
}
function Get-BatteryHealth {
    $file = Join-Path ([IO.Path]::GetTempPath()) ('hd-battery-' + [guid]::NewGuid().ToString('N') + '.xml')
    try {
        $null = & (Join-Path $env:SystemRoot 'System32\powercfg.exe') /batteryreport /xml /output $file 2>$null
        if (Test-Path -LiteralPath $file) { ConvertFrom-BatteryXml ([xml][IO.File]::ReadAllText($file)) }
    } catch { } finally { Remove-Item -LiteralPath $file -Force -ErrorAction SilentlyContinue }
}
$BatteryWorn = 60   # % of the factory capacity

# Problem codes of Device Manager. Not trouble: 21 and 46 (being removed), 22 (switched off by the user), 45 (not
# connected), 47 (ready to be unplugged).
$DeviceCodeIgnore = 21, 22, 45, 46, 47
$DeviceCodeText = @{
    3 = 'драйвер пошкоджено'; 10 = 'не запускається'; 12 = 'не вистачає ресурсів'; 14 = 'потрібне перезавантаження Windows'; 18 = 'драйвер треба перевстановити'
    19 = 'пошкоджено налаштування пристрою'; 24 = 'не відповідає, або драйвер неповний'; 28 = 'драйвер не встановлено'; 31 = 'драйвер не завантажився'
    32 = 'драйвер вимкнено'; 37 = 'драйвер не запустився'; 38 = 'стара копія драйвера ще працює, потрібне перезавантаження'; 39 = 'драйвер пошкоджено або його немає'
    40 = 'пошкоджено налаштування драйвера'; 41 = 'драйвер є, але пристрою він не знайшов'; 43 = 'сам повідомив про збій'; 48 = 'Windows заблокувала драйвер'; 52 = 'підпис драйвера не підтверджено'
}
$DeviceCodeHardware = 10, 24, 41, 43   # may be the device itself, not only its driver

# Present devices that do not work. HardwareId goes without its last part (a serial number for USB devices).
# $null: Windows gave no device list at all. Returned as one list (assign it first, then use it).
function Get-DeviceProblems {
    if (-not ('HeatDiag.Devices' -as [type])) { return $null }
    $all = @([HeatDiag.Devices]::Problems())
    if (-not [HeatDiag.Devices]::Scanned) { return $null }
    $out = New-Object Collections.Generic.List[object]
    foreach ($d in @($all | Where-Object { $_.Code -notin $DeviceCodeIgnore })) {
        $hw = $d.Id -replace '\\[^\\]*$', ''
        $out.Add([pscustomobject]@{ Name = $(if ($d.Name) { $d.Name } else { $hw }); Class = $d.Class; Code = $d.Code; Problem = (Get-DeviceCodeText $d.Code); HardwareId = $hw })
    }
    , $out
}
function Get-DeviceCodeText([int]$Code) { if ($DeviceCodeText[$Code]) { $DeviceCodeText[$Code] } else { 'помилка драйвера чи пристрою' } }
function Get-DeviceAdvice([int]$Code) {
    if ($Code -in 14, 38) { 'Перезавантажте Windows.' }
    elseif ($Code -in $DeviceCodeHardware) { 'Спершу перевстановіть його драйвер із сайту виробника ноутбука. Якщо не допоможе, несправний може бути сам пристрій.' }
    else { 'Установіть його драйвер із сайту виробника ноутбука.' }
}

# An address of this PC or of the home network (phone, printer, NAS, VPN peer): a mining pool is on the internet, so
# such a connection on a "mining" port is something else (adb to a phone uses 5555, a local web server 8888).
function Test-LocalAddress([string]$Address) {
    $ip = $null
    if (-not [Net.IPAddress]::TryParse(($Address -replace '%.*$', ''), [ref]$ip)) { return $false }
    if ([Net.IPAddress]::IsLoopback($ip)) { return $true }
    $b = $ip.GetAddressBytes()
    if ($b.Length -eq 16) {
        if ($ip.IsIPv4MappedToIPv6) { $b = $b[12..15] } else { return $ip.IsIPv6LinkLocal -or ($b[0] -band 0xFE) -eq 0xFC }
    }
    $b[0] -in 10, 127 -or ($b[0] -eq 192 -and $b[1] -eq 168) -or ($b[0] -eq 172 -and $b[1] -ge 16 -and $b[1] -le 31) -or
        ($b[0] -eq 169 -and $b[1] -eq 254) -or ($b[0] -eq 100 -and $b[1] -ge 64 -and $b[1] -le 127)
}

# Maintenance advice (dust, thermal paste, fan) from full-load tests: the monitor's weekly cooling test or the one-off
# check's stress test. $Tests: oldest first, hashtables with
#   Time [datetime], Mode (Windows power mode), C (CPU °C at the end of the load), CIdle (°C just before it),
#   W, WIdle (CPU watts), CPerW (optional, else from those), Src ('sensor' or 'zone'), Spread (°C between the hottest
#   and the coolest main core under the load), Fan (rpm at the end of the load).
# Heat per watt, (C - CIdle) / (W - WIdle): how many °C the CPU warms up for each watt of load. It is the state of the
# cooling path itself (paste, heatsink, dust, fan), so a rise over the weeks means the cooling got worse, and a high
# value means the heat leaves the chip badly. Trends compare tests in the same power mode only (fan curves differ).
# Returns Lines (what was measured and what it means), Actions (what to do), Ok (measured and nothing to do).
$CoolCpwHigh = 4.0      # °C/W: healthy laptops with a fan keep roughly 1-3.5 under full load
$CoolCpwWorse = 1.15    # +15% heat per watt against the earlier tests in the same mode
$CoolSpreadHigh = 15    # °C between the hottest and coolest main core under an even all-core load
$CoolFanSlower = 0.85   # the fan 15% slower than before while the CPU is not cooler
function Get-CoolingAdvice($Tests) {
    $uk = [Globalization.CultureInfo]::GetCultureInfo('uk-UA')
    $f = { param($v, $fmt = '0.#') ([double]$v).ToString($fmt, $uk) }
    $res = @{ Lines = New-Object Collections.Generic.List[string]; Actions = New-Object Collections.Generic.List[string]; Ok = $false }
    $all = @($Tests | Where-Object { $_ })
    if (-not $all.Count) { $res.Lines.Add('Тестів під повним навантаженням ще не було, тож порадити нічого.'); return $res }
    $cpwOf = {
        param($t)
        if ($null -ne $t.CPerW) { return [double]$t.CPerW }
        if ($null -ne $t.C -and $null -ne $t.CIdle -and $null -ne $t.W -and $null -ne $t.WIdle -and ($t.W - $t.WIdle) -ge 3 -and $t.C -gt $t.CIdle) { return ($t.C - $t.CIdle) / ($t.W - $t.WIdle) }
        $null
    }
    $median = { param($xs) $s = @($xs | Sort-Object); if ($s.Count) { $s[[int][math]::Floor(($s.Count - 1) / 2)] } else { $null } }
    $last = $all[-1]
    $prev = @($all | Select-Object -SkipLast 1 | Where-Object { [string]$_.Mode -eq [string]$last.Mode })
    $dust = $false; $paste = $false; $fan = $false
    $k = & $cpwOf $last
    $measured = $false
    if ($null -ne $k) {
        $measured = $true
        $src = if ($last.Src -eq 'zone') { ' (за термозоною ACPI, без датчика процесора, тож приблизно)' } else { '' }
        $res.Lines.Add(('Нагрів на ват: {0} °C/Вт — процесор {1} → {2} °C, потужність {3} → {4} Вт{5}.' -f (& $f $k '0.0'), (& $f $last.CIdle), (& $f $last.C), (& $f $last.WIdle), (& $f $last.W), $src))
        $pk = @($prev | ForEach-Object { & $cpwOf $_ } | Where-Object { $null -ne $_ })
        if ($pk.Count) {
            $med = & $median $pk
            $ratio = $k / [math]::Max(0.1, $med)
            if ($ratio -ge $CoolCpwWorse) { $dust = $true; $res.Lines.Add(('Це на {0}% більше, ніж у попередніх тестах у тому самому режимі ({1} °C/Вт): охолодження погіршилось. Так буває, коли забивається пилом радіатор чи вентилятор або висихає термопаста.' -f (& $f (($ratio - 1) * 100) '0'), (& $f $med '0.0'))) }
            elseif ($ratio -le 1 / $CoolCpwWorse) { $res.Lines.Add(('Це краще, ніж у попередніх тестах у тому самому режимі ({0} °C/Вт).' -f (& $f $med '0.0'))) }
            else { $res.Lines.Add(('Так само, як у попередніх тестах у тому самому режимі ({0} °C/Вт): охолодження не погіршилось.' -f (& $f $med '0.0'))) }
        }
        if ($k -ge $CoolCpwHigh) { $dust = $true; $res.Lines.Add(('{0} °C на кожен ват — багато: у справних ноутбуків з вентилятором це зазвичай до 3–3,5 °C/Вт. Тепло погано відходить від процесора.' -f (& $f $k '0.0'))) }
    }
    if ($null -ne $last.Spread) {
        $measured = $true
        if ($last.Spread -ge $CoolSpreadHigh) { $paste = $true; $res.Lines.Add(('Під рівним навантаженням найгарячіше ядро на {0} °C гарячіше за найхолодніше: тепло знімається з кристала нерівно. Схоже, термопаста висохла або лягла нерівно.' -f (& $f $last.Spread '0'))) }
        else { $res.Lines.Add(('Різниця між ядрами під навантаженням {0} °C: паста прилягає рівно.' -f (& $f $last.Spread '0'))) }
    }
    if ($null -ne $last.Fan) {
        if ($last.Fan -lt 100 -and $null -ne $last.C -and $last.C -ge 70) { $fan = $true; $res.Lines.Add(('Вентилятор не крутився під навантаженням ({0} °C).' -f (& $f $last.C '0'))) }
        else {
            $pf = @($prev | Where-Object { $null -ne $_.Fan -and $_.Fan -ge 100 })
            if ($pf.Count) {
                $medF = & $median @($pf | ForEach-Object { [double]$_.Fan })
                $medC = & $median @($pf | Where-Object { $null -ne $_.C } | ForEach-Object { [double]$_.C })
                if ($last.Fan -le $medF * $CoolFanSlower -and ($null -eq $medC -or $null -eq $last.C -or $last.C -ge $medC - 2)) {
                    $fan = $true
                    $res.Lines.Add(('Вентилятор тепер крутиться на {0}% повільніше, ніж у попередніх тестах ({1} проти {2} об/хв), хоча процесор не холодніший: пил у вентиляторі або зношений підшипник.' -f (& $f ((1 - $last.Fan / $medF) * 100) '0'), (& $f $last.Fan '0'), (& $f $medF '0')))
                }
            }
        }
    }
    if ($dust -and $paste) { $res.Actions.Add('Почистити радіатор і вентилятор від пилу та замінити термопасту.') }
    elseif ($dust) { $res.Actions.Add('Почистити радіатор і вентилятор від пилу. Якщо ноутбуку кілька років і термопасту не міняли, замінити й її.') }
    elseif ($paste) { $res.Actions.Add('Замінити термопасту.') }
    if ($fan) { $res.Actions.Add('Перевірити вентилятор: почистити від пилу; якщо шумить, тріщить чи гуде, змастити підшипник або замінити вентилятор.') }
    if (-not $measured) { $res.Lines.Add('Даних замало для поради: потрібні температура процесора й потужність під навантаженням. Без датчиків температури (вкладка «Фоновий моніторинг» → «Встановити») їх часто немає.') }
    $res.Ok = $measured -and -not $res.Actions.Count
    $res
}

# ------------------------------------------------------------------ shared: which laptop this is, and what fits it
# Links, the maker's own program, its built-in hardware test, the quiet modes that slow the laptop down, the CPU's
# temperature limit and the age. Used by the window, the daily report and the one-off check.

# Maker, product and BIOS from the registry: no WMI, no admin rights, a few ms. Lenovo keeps the name in Version and
# the machine type in Name ("83DG"); the others keep the name in Name.
function Get-LaptopId {
    $r = @{ Vendor = ''; Name = ''; Version = ''; Bios = ''; BiosDate = $null }
    try {
        $k = Get-ItemProperty -LiteralPath 'HKLM:\HARDWARE\DESCRIPTION\System\BIOS' -ErrorAction Stop
        $r.Vendor = ([string]$k.SystemManufacturer).Trim(); $r.Name = ([string]$k.SystemProductName).Trim(); $r.Version = ([string]$k.SystemVersion).Trim(); $r.Bios = ([string]$k.BIOSVersion).Trim()
        $d = [datetime]::MinValue
        if ([datetime]::TryParseExact([string]$k.BIOSReleaseDate, 'MM/dd/yyyy', [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$d)) { $r.BiosDate = $d }
    } catch { }
    $r
}

function Get-LaptopKey([string]$Vendor) {   # the same brands as Get-MakerKey in lhm.ps1 (the sensor logger has no mailer.ps1)
    switch -regex ($Vendor) { 'LENOVO' { return 'lenovo' } '^(HP\b|Hewlett)' { return 'hp' } 'ASUS' { return 'asus' } '^(Acer|Gateway|Packard Bell)' { return 'acer' } }
    ''
}

# $Id: Get-LaptopId. Key '' = a brand this program has no advice for (Drivers and the texts are empty then).
# Sources: the makers' support pages and user guides (Lenovo: F10 diagnostics, Fn+Q modes; HP: Esc then F2, myHP;
# Asus FAQ 1045651: fan profiles). Keys differ between models, so the texts say "on most models" where that is so.
function Get-LaptopHelp($Id) {
    $h = [ordered]@{ Key = (Get-LaptopKey ([string]$Id.Vendor)); Brand = ''; Drivers = ''; Bios = ''; App = ''; AppUrl = ''; Test = ''; Modes = '' }
    $all = '{0} {1}' -f $Id.Version, $Id.Name
    switch ($h.Key) {
        'lenovo' {
            $h.Brand = 'Lenovo'
            # the page of this machine type (first four characters, "20UH"); never the serial number
            $h.Drivers = if ([string]$Id.Name -match '^([0-9]{2}[0-9A-Z]{2})') { 'https://pcsupport.lenovo.com/us/en/products/' + $Matches[1] } else { 'https://pcsupport.lenovo.com/us/en' }
            if ([string]$Id.Name -match '^20U[HJ]') {
                $h.Drivers = 'https://pcsupport.lenovo.com/us/en/products/laptops-and-netbooks/thinkpad-t-series-laptops/thinkpad-t14s-type-20uh-20uj/downloads'
                $h.Bios = $h.Drivers + '/ds544980'
            }
            if ($all -match 'ThinkPad') {
                $h.App = 'Lenovo Commercial Vantage (Microsoft Store)'
                $h.Test = 'підключіть зарядку, увімкніть ноутбук і одразу натискайте F10: відкриється діагностика Lenovo'
                $h.Modes = 'режим живлення Windows («Параметри» → «Система» → «Живлення»): «Найкраща енергоефективність» тримає процесор повільним і холодним'
            } else {
                $h.App = 'Lenovo Vantage (Microsoft Store)'
                $h.Test = 'програма Lenovo Vantage, розділ перевірки обладнання'
                $h.Modes = if ($all -match 'Legion|LOQ|Gaming') { 'Fn+Q перемикає тихий режим (кнопка живлення світить синім), збалансований (білим) і продуктивність (червоним, лише від зарядки). У тихому ноутбук холодніший, але повільніший' }
                    else { 'Fn+Q перемикає режими роботи; у режимі економії ноутбук холодніший і тихіший, але повільніший' }
            }
        }
        'hp' {
            $h.Brand = 'HP'
            $h.Drivers = 'https://support.hp.com/us-en/drivers'
            $h.App = 'HP Support Assistant'; $h.AppUrl = 'https://support.hp.com/us-en/help/hp-support-assistant'
            $h.Test = 'увімкніть ноутбук і одразу натискайте Esc приблизно раз на секунду, у меню виберіть F2, далі System Tests → Fast Test (близько 5 хв)'
            $h.Modes = if ($all -match 'OMEN|Victus') { 'Omen Gaming Hub, режим продуктивності: у тихому чи збалансованому ноутбук холодніший, але повільніший' }
                else { 'програма myHP (на старіших HP Command Center), тепловий режим: у тихому й прохолодному ноутбук повільніший. Таке налаштування є не на всіх моделях' }
        }
        'asus' {
            $h.Brand = 'Asus'
            $h.Drivers = 'https://www.asus.com/support/download-center/'
            $h.App = if ($all -match 'ROG|TUF') { 'MyASUS і Armoury Crate' } else { 'MyASUS' }
            $h.Test = 'програма MyASUS, розділ діагностики системи'
            $h.Modes = if ($all -match 'ROG|TUF') { 'Armoury Crate, режим роботи (на багатьох моделях також Fn+F5): у тихому (Silent) ноутбук холодніший, але повільніший' }
                else { 'MyASUS → налаштування пристрою → профіль вентилятора (на багатьох моделях також Fn+F): Whisper — тихо й повільніше, Performance — вентилятор дме сильніше' }
        }
        'acer' {
            $h.Brand = 'Acer'
            $h.Drivers = 'https://www.acer.com/us-en/support'
            $h.App = if ($all -match 'Nitro') { 'Acer Care Center і NitroSense' } elseif ($all -match 'Predator|Helios|Triton') { 'Acer Care Center і PredatorSense' } else { 'Acer Care Center (на новіших AcerSense)' }
            $h.Test = 'програма Acer Care Center, розділ перевірки: диск, памʼять, батарея'
            $h.Modes = if ($all -match 'Nitro|Predator|Helios|Triton') { 'NitroSense чи PredatorSense: режим роботи й обертів вентилятора; у тихому ноутбук повільніший' }
                else { 'AcerSense чи Acer Quick Access, режим вентилятора (на деяких моделях також Fn+F): у тихому ноутбук повільніший' }
        }
    }
    [pscustomobject]$h
}

# The year this CPU came out; $null when the name says nothing. A laptop is usually sold in the next 1-2 years.
function Get-CpuYear([string]$Name) {
    $n = $Name -replace '\((R|TM)\)', ''
    if ($n -match 'i[57]-8[2356]50U|Ryzen [57] 2[57]00U') { return 2017 }   # the first of their series, out before the others
    if ($n -match 'Ultra \d (\d)\d\d') { return @{ '1' = 2023; '2' = 2024; '3' = 2026 }[$Matches[1]] }
    if ($n -match 'i[3579]-(\d{4,5})') {
        $d = $Matches[1]
        $gen = if ($d.Length -eq 5 -or $d[0] -eq '1') { [int]$d.Substring(0, 2) } else { [int]$d.Substring(0, 1) }
        return @{ 4 = 2013; 5 = 2015; 6 = 2015; 7 = 2016; 8 = 2018; 9 = 2019; 10 = 2019; 11 = 2020; 12 = 2022; 13 = 2023; 14 = 2024 }[$gen]
    }
    if ($n -match 'Core [3579] [12]\d\d[UH]') { return 2024 }
    if ($n -match '\bN(\d{4})\b') { return $(if ($Matches[1] -match '^(4500|4505|5100|5105|6000|6005)$') { 2021 } elseif ($Matches[1] -match '^(4000|4100|5000)$') { 2017 } elseif ($Matches[1] -match '^(4020|4120|5030)$') { 2019 } elseif ($Matches[1] -match '^(3350|3450|4200)$') { 2016 } else { $null }) }
    if ($n -match '\bN(\d{2,3})\b') { return 2023 }
    if ($n -match 'Ryzen AI') { return 2024 }
    if ($n -match 'Ryzen \d (?:PRO )?(\d)\d{3}') { return @{ '2' = 2018; '3' = 2019; '4' = 2020; '5' = 2021; '6' = 2022; '7' = 2023; '8' = 2024; '9' = 2025 }[$Matches[1]] }
    if ($n -match 'Ryzen \d (?:PRO )?[12]\d\d\b') { return 2025 }
    if ($n -match 'Athlon.* 3[01]50[UGC]') { return 2020 }
    if ($n -match 'Athlon.* 300U') { return 2019 }
    $null
}

# Where this CPU slows itself down. $TjMax: the limit the chip reported to the sensor logger (Intel; LibreHardwareMonitor
# gives "distance to TjMax"). Without it: Intel 100 °C, the N series (N4000-N6005, N100, i3-N305) 105 °C, Core Ultra H
# 110 °C (Intel's own pages for the N4000, N100, 155H and 255H); AMD 95 °C, as laptop firmware holds the Ryzen 2000-7035
# whatever the chip allows (AMD's pages: 95 °C for some, 105 °C for the 4500U and 5800H), 100 °C for the 7040/8040/7045,
# 200, 9000 and AI 300 series (AMD), 90 °C for the A4/A6/A9-9000. Hot: the program calls it overheating; a chip at its
# limit reads a little under it, so 3 °C less. Warm: 5 °C lower.
function Get-CpuLimits([string]$CpuName, $TjMax = $null) {
    $n = $CpuName -replace '\((R|TM)\)', ''
    if ($n -match 'AMD|Ryzen|Athlon') {
        $max = if ($n -match 'Ryzen AI|Ryzen \d (?:PRO )?([78]\d4\d|9\d{3}|2\d\d\b)') { 100 } elseif ($n -match '\bA\d{1,2}-9\d{3}') { 90 } else { 95 }
        $hot = if ($max -eq 95) { 95 } else { $max - 3 }
    } else {
        $max = if ($null -ne $TjMax -and $TjMax -ge 80 -and $TjMax -le 115) { [int]$TjMax } elseif ($n -match 'Ultra \d [12]\d\dH\b') { 110 } elseif ($n -match '\bN\d{2,4}\b') { 105 } else { 100 }
        $hot = [math]::Min($max - 3, 105)
    }
    [pscustomobject]@{ Max = $max; Hot = $hot; Warm = $hot - 5 }
}

# Windows 10 or 11 for people at home ("" on a server): the build says it, the product name in the registry does not.
function Get-WindowsKind {
    try { if ([string](Get-ItemProperty -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' -ErrorAction Stop).InstallationType -ne 'Client') { return '' } } catch { return '' }
    if ([Environment]::OSVersion.Version.Build -ge 22000) { '11' } else { '10' }
}

# Too old a Windows 10 for this program: "conhost --headless", which runs everything here without a window, came with
# 1809 (build 17763). "" when it is new enough.
function Get-OldWindowsText([int]$Build) {
    if ($Build -ge 17763) { return '' }
    'На цьому ноутбуці дуже стара Windows (збірка {0}). Програмі потрібна Windows 10 версії 1809 або новіша: у старішій вона не може працювати у фоні.' -f $Build + "`r`n`r`n" + 'Оновіть Windows («Параметри» → «Оновлення та захист» → «Центр оновлення Windows») і запустіть програму ще раз.'
}

# What fits this laptop, in words: age, BIOS, where the drivers are, the built-in test, the quiet modes, Windows 10.
# Nothing at all for a virtual machine. $CoolingOk: a test has just shown that the cooling is fine.
function Get-LaptopLines($Id, [string]$CpuName, [string]$Windows, [datetime]$Now = (Get-Date), [switch]$CoolingOk) {
    if (('{0} {1}' -f $Id.Vendor, $Id.Name) -match 'Virtual|VMware|QEMU|Xen|innotek') { return , @() }
    $o = New-Object Collections.Generic.List[string]
    $h = Get-LaptopHelp $Id
    $yrs = { param([int]$n) if ($n % 10 -eq 1 -and $n % 100 -ne 11) { "$n рік" } elseif ($n % 10 -in 2, 3, 4 -and $n % 100 -notin 12, 13, 14) { "$n роки" } else { "$n років" } }
    $y = Get-CpuYear $CpuName
    if ($y) {
        $age = $Now.Year - $y
        if ($age -ge 3) {
            $t = 'Вік: такий процесор випускають з {0} року, тож ноутбуку може бути до {1} років.' -f $y, $age
            $t += if ($CoolingOk) { ' Термопаста за 3–4 роки зазвичай висихає, але перевірка перегріву не показала, тож чистити зараз немає потреби.' }
                else { ' Термопаста за 3–4 роки зазвичай висихає, а в радіаторі збирається пил: якщо ноутбук не чистили, почніть із цього.' }
            if ($age -ge 4) { $t += ' Батарея в такому віці теж часто зношена.' }
            $o.Add($t)
        }
    }
    if ($Id.BiosDate) {
        $by = [int][math]::Floor(($Now - $Id.BiosDate).TotalDays / 365.25)
        $o.Add(('BIOS: {0} від {1}.{2}' -f $Id.Bios, $Id.BiosDate.ToString('dd.MM.yyyy', [Globalization.CultureInfo]::InvariantCulture),
                $(if ($by -ge 2) { ' Йому {0}: перевірте на сайті виробника, чи є новіший. Оновлення BIOS часто поліпшують роботу вентилятора й нагрів. Ставте лише пакет виробника саме для цієї моделі, із зарядкою в розетці.' -f (& $yrs $by) } else { '' })))
    }
    if ($h.Key) {
        $o.Add(('Драйвери й BIOS {0}: {1}{2}' -f $h.Brand, $h.Drivers, $(if ($h.App) { ' або програма {0}{1}.' -f $h.App, $(if ($h.AppUrl) { ' ({0})' -f $h.AppUrl } else { '' }) } else { '' })))
        $o.Add(('Перевірка заліза від виробника: {0}.' -f $h.Test))
        $o.Add(('Режими, які сповільнюють ноутбук: {0}.' -f $h.Modes))
    } elseif ($Id.Vendor) { $o.Add(('Драйвери й BIOS беріть лише з офіційного сайту виробника ({0}).' -f $Id.Vendor)) }
    if ($Windows -eq '10') { $o.Add('Windows 10: звичайна підтримка закінчилася 14 жовтня 2025 року, тож без додаткової програми ESU виправлень безпеки немає. Чи підходить ноутбук для Windows 11, покаже безкоштовна програма Microsoft «Перевірка справності ПК» (PC Health Check).') }
    , $o.ToArray()
}

# SSD or hard disk, for a drive as smartctl names it: /dev/sda is Windows disk 0, /dev/sdb disk 1; other names (Intel
# RST) are found by the model. $Inventory: Get-DiskInventory. '' when Windows does not say.
function Get-DriveMedia([string]$Dev, [string]$Model, $Inventory) {
    $x = $null
    if ($Dev -match '^/dev/sd([a-z])$') { $num = [int][char]$Matches[1] - [int][char]'a'; $x = @($Inventory | Where-Object { $_.Number -eq $num })[0] }
    if (-not $x -and $Model) { $x = @($Inventory | Where-Object { $_.Model -and ($_.Model -like "*$Model*" -or $Model -like "*$($_.Model)*") })[0] }
    if ($x) { [string]$x.Media } else { '' }
}
$HddHotC = 60   # hard disks are built for up to 60 °C; an SSD slows itself down at about 70 °C
