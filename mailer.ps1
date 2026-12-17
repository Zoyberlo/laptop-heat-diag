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