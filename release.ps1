#requires -Version 5.1
<#
.SYNOPSIS
    Publishes a signed release that the laptops install by themselves (see update.ps1).
.DESCRIPTION
    Runs on the developer's PC only: the signing key never leaves it.
    1. Checks: clean working tree on main, pushed to GitHub, CI green for this exact commit.
    2. Builds the zip from the commit (git archive, without the files marked export-ignore) plus version.txt.
    3. Writes update.json (version, zip name, size, SHA-256) and signs it: update.json.sig.
    4. Verifies the result with the key built into update.ps1, the same way a laptop does.
    5. Tags the commit and creates the GitHub release with the three files.
    6. Downloads "latest" back from GitHub and checks it again.
.EXAMPLE
    .\release.ps1 -Wait
    Waits for CI of the pushed commit, then publishes.
.EXAMPLE
    .\release.ps1 -Transfer A:\Projects\laptop-heat-diag-transfer.zip
    Publishes nothing: downloads the latest release, verifies it and adds defaults.local.json, for a manual transfer.
.EXAMPLE
    .\release.ps1 -DryRun
    Builds and verifies a release from HEAD, publishes nothing.
.EXAMPLE
    .\release.ps1 -NewKey
    Creates the signing key (once) and puts its public half into update.ps1.
#>
param(
    [switch]$NewKey,
    [switch]$Wait,                  # wait for CI of HEAD to finish instead of failing
    [string]$Notes,                 # release notes; default: commit subjects since the previous release
    [string]$LocalPackage,          # with a real release: also write a transfer archive (the release zip plus defaults.local.json)
    [string]$Transfer,              # only that, from the latest published release (nothing is built or published)
    [switch]$DryRun,                # build and verify, publish nothing (no CI / push checks)
    [string]$KeyPath = 'A:\Projects\.keys\heat-diag-update.key'
)
$ErrorActionPreference = 'Stop'
$Root = $PSScriptRoot
$Repo = 'Zoyberlo/laptop-heat-diag'
$App = 'laptop-heat-diag'
$Entropy = [Text.Encoding]::UTF8.GetBytes('laptop-heat-diag/release-key/v1')
Add-Type -AssemblyName System.Security, System.IO.Compression, System.IO.Compression.FileSystem

function Invoke-Git { $o = & git -C $Root @args; if ($LASTEXITCODE -ne 0) { throw ('git {0} failed' -f ($args -join ' ')) }; $o }

# The archive carried to a laptop by hand must be a published release byte for byte: its version.txt is what
# the laptop compares later releases with. defaults.local.json (mail addresses) is added, never published.
function Write-Transfer([string]$Zip, [string]$Path) {
    $local = Join-Path $Root 'defaults.local.json'
    Copy-Item -LiteralPath $Zip -Destination $Path -Force
    if (Test-Path -LiteralPath $local) {
        $z = [IO.Compression.ZipFile]::Open($Path, 'Update')
        try { [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($z, $local, $App + '/defaults.local.json', 'Optimal') } finally { $z.Dispose() }
        "transfer archive: $Path (with defaults.local.json)"
    } else { "transfer archive: $Path (no defaults.local.json next to release.ps1)" }
}
if ($Transfer) {
    $dl = Join-Path ([IO.Path]::GetTempPath()) ('heat-diag-transfer-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
    New-Item -ItemType Directory -Force -Path $dl | Out-Null
    try {
        gh release download --repo $Repo --dir $dl --pattern 'update.json*' --pattern '*.zip' | Out-Host
        if ($LASTEXITCODE -ne 0) { throw 'gh release download failed' }
        & (Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe') -NoProfile -ExecutionPolicy Bypass -File (Join-Path $Root 'tests\verify-release.ps1') -Dir $dl | Out-Host
        if ($LASTEXITCODE -ne 0) { throw 'the latest release does not verify' }
        $zip = @(Get-ChildItem -LiteralPath $dl -Filter '*.zip')[0]
        Write-Transfer $zip.FullName $Transfer
    } finally { Remove-Item -LiteralPath $dl -Recurse -Force -ErrorAction SilentlyContinue }
    exit 0
}
if ($LocalPackage -and $DryRun) { throw 'a dry run has no published version to carry: use -Transfer after a release' }

# ------------------------------------------------------------------ key
if ($NewKey) {
    if (Test-Path -LiteralPath $KeyPath) { throw "$KeyPath exists. A new key would lock out every installed copy: they only accept the key in their update.ps1." }
    $rsa = New-Object Security.Cryptography.RSACng 3072
    New-Item -ItemType Directory -Force -Path (Split-Path -Parent $KeyPath) | Out-Null
    $enc = [Security.Cryptography.ProtectedData]::Protect([Text.Encoding]::UTF8.GetBytes($rsa.ToXmlString($true)), $Entropy, 'CurrentUser')
    [IO.File]::WriteAllBytes($KeyPath, $enc)
    $u = Join-Path $Root 'update.ps1'
    $t = [IO.File]::ReadAllText($u)
    $t = [regex]::Replace($t, '<RSAKeyValue>.*?</RSAKeyValue>', $rsa.ToXmlString($false))
    [IO.File]::WriteAllText($u, $t, (New-Object Text.UTF8Encoding $false))
    "Key written to $KeyPath (readable only by this Windows user). update.ps1 now carries its public half: commit it."
    exit 0
}
if (-not (Test-Path -LiteralPath $KeyPath)) { throw "no signing key at $KeyPath (create one with -NewKey)" }
$Signer = New-Object Security.Cryptography.RSACng
$Signer.FromXmlString([Text.Encoding]::UTF8.GetString([Security.Cryptography.ProtectedData]::Unprotect([IO.File]::ReadAllBytes($KeyPath), $Entropy, 'CurrentUser')))

# ------------------------------------------------------------------ checks
$head = (Invoke-Git rev-parse HEAD).Trim()
if (-not $DryRun) {
    if (Invoke-Git status --porcelain) { throw 'the working tree has uncommitted changes: commit or stash them first' }
    $branch = (Invoke-Git rev-parse --abbrev-ref HEAD).Trim()
    if ($branch -ne 'main') { throw "releases are made from main, not $branch" }
    Invoke-Git fetch origin main --quiet | Out-Null
    if ((Invoke-Git rev-parse origin/main).Trim() -ne $head) { throw 'HEAD is not what GitHub has on main: push first (CI must run on this commit)' }
    # (PowerShell 5.1: ConvertFrom-Json passes a JSON array on as one object, so assign before @())
    # (and a single PSCustomObject has no .Count there: wrap every call in @())
    function Get-CiRun { $j = gh run list --repo $Repo --commit $head --workflow ci.yml --json databaseId,status,conclusion --limit 1 | ConvertFrom-Json; $j }
    $run = @(Get-CiRun)
    for ($i = 0; $i -lt 12 -and -not $run.Count -and $Wait; $i++) { Start-Sleep -Seconds 5; $run = @(Get-CiRun) }   # a fresh push takes a moment to show up
    if (-not $run.Count) { throw 'no CI run for this commit yet: wait a moment after the push, or use -Wait' }
    if ($run[0].status -ne 'completed') {
        if (-not $Wait) { throw 'CI is still running for this commit: run again with -Wait' }
        gh run watch $run[0].databaseId --repo $Repo --exit-status --interval 20 | Out-Host
        $run = @(Get-CiRun)
    }
    if ($run[0].conclusion -ne 'success') { throw ('CI for this commit ended with "{0}": fix it before releasing' -f $run[0].conclusion) }
    "CI passed for $($head.Substring(0, 7))"
}

# ------------------------------------------------------------------ version: yyyy.M.d.N
$day = (Get-Date).ToString('yyyy.M.d')
$n = 0
foreach ($tg in @(Invoke-Git tag -l "v$day.*")) { if ($tg -match '\.(\d+)$' -and [int]$Matches[1] -gt $n) { $n = [int]$Matches[1] } }
$Ver = '{0}.{1}' -f $day, ($n + 1)
$last = @(Invoke-Git tag -l 'v*' | Where-Object { $_ -match '^v\d+(\.\d+){1,3}$' } | Sort-Object { [version]$_.Substring(1) } | Select-Object -Last 1)
if ($last.Count -and ([version]$Ver) -le ([version]$last[0].Substring(1))) { throw "version $Ver is not above the last release $($last[0])" }
"version $Ver"

# ------------------------------------------------------------------ build
$work = Join-Path ([IO.Path]::GetTempPath()) ('heat-diag-release-' + $Ver)
if (Test-Path -LiteralPath $work) { Remove-Item -LiteralPath $work -Recurse -Force }
$assets = Join-Path $work 'assets'
$tree = Join-Path $work $App
New-Item -ItemType Directory -Force -Path $assets, $tree | Out-Null
$raw = Join-Path $work 'raw.zip'
Invoke-Git archive --format=zip -o $raw $head | Out-Null
[IO.Compression.ZipFile]::ExtractToDirectory($raw, $tree)
[IO.File]::WriteAllText((Join-Path $tree 'version.txt'), $Ver)
$zipName = '{0}-{1}.zip' -f $App, $Ver
$zipPath = Join-Path $assets $zipName
$fs = [IO.File]::Create($zipPath)
$za = New-Object IO.Compression.ZipArchive ($fs, [IO.Compression.ZipArchiveMode]::Create)
try {
    foreach ($f in @(Get-ChildItem -LiteralPath $tree -Recurse -File | Sort-Object FullName)) {
        $name = $App + '/' + $f.FullName.Substring($tree.Length + 1).Replace('\', '/')
        [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($za, $f.FullName, $name, [IO.Compression.CompressionLevel]::Optimal)
    }
} finally { $za.Dispose(); $fs.Dispose() }
$zipBytes = [IO.File]::ReadAllBytes($zipPath)
$sha = [Security.Cryptography.SHA256]::Create()
$hash = -join ($sha.ComputeHash($zipBytes) | ForEach-Object { $_.ToString('x2') })
$man = [ordered]@{ app = $App; version = $Ver; zip = $zipName; sha256 = $hash; size = $zipBytes.Length; commit = $head; date = (Get-Date).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ') }
$json = (New-Object Text.UTF8Encoding $false).GetBytes((([pscustomobject]$man) | ConvertTo-Json -Compress))
[IO.File]::WriteAllBytes((Join-Path $assets 'update.json'), $json)
$sig = $Signer.SignData($json, [Security.Cryptography.HashAlgorithmName]::SHA256, [Security.Cryptography.RSASignaturePadding]::Pkcs1)
[IO.File]::WriteAllText((Join-Path $assets 'update.json.sig'), [Convert]::ToBase64String($sig))
'{0}: {1:N1} MB, {2} files' -f $zipName, ($zipBytes.Length / 1MB), @(Get-ChildItem -LiteralPath $tree -Recurse -File).Count

# ------------------------------------------------------------------ verify like a laptop
$ps = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
& $ps -NoProfile -ExecutionPolicy Bypass -File (Join-Path $Root 'tests\verify-release.ps1') -Dir $assets | Out-Host
if ($LASTEXITCODE -ne 0) { throw 'the built release does not verify with the key in update.ps1' }

if ($DryRun) { "dry run: nothing published; files in $assets"; exit 0 }

# ------------------------------------------------------------------ publish
if (-not $Notes) {
    $range = if ($last.Count) { '{0}..{1}' -f $last[0], $head } else { $head }
    $Notes = ((Invoke-Git log --pretty=format:'- %s' $range) -join "`n")
    if (-not $Notes) { $Notes = 'Maintenance release.' }
}
# the release page starts with what to download and how to run it (Ukrainian, .github\release-header.md)
$headerPath = Join-Path $Root '.github\release-header.md'
if (Test-Path -LiteralPath $headerPath) { $Notes = ([IO.File]::ReadAllText($headerPath)).Replace('{VER}', $Ver) + $Notes }
Invoke-Git tag -a ('v' + $Ver) -m ('Release ' + $Ver) $head | Out-Null
Invoke-Git push origin ('v' + $Ver) --quiet | Out-Null
$notesFile = Join-Path $work 'notes.md'
[IO.File]::WriteAllText($notesFile, $Notes, (New-Object Text.UTF8Encoding $false))
gh release create ('v' + $Ver) $zipPath (Join-Path $assets 'update.json') (Join-Path $assets 'update.json.sig') --repo $Repo --title $Ver --notes-file $notesFile --verify-tag | Out-Host
if ($LASTEXITCODE -ne 0) { throw 'gh release create failed' }

# what the laptops will see
. (Join-Path $Root 'update.ps1')
$seen = $null
for ($i = 0; $i -lt 12 -and -not $seen; $i++) {
    try { $r = Get-HdRelease; if ([string]$r.version -eq $Ver) { $seen = $r } } catch { }
    if (-not $seen) { Start-Sleep -Seconds 5 }
}
if (-not $seen) { throw 'GitHub does not serve the new release as latest yet: check it in a minute' }
"published: https://github.com/$Repo/releases/tag/v$Ver (latest verifies, laptops pick it up within updateHours)"
if ($LocalPackage) { Write-Transfer $zipPath $LocalPackage }
