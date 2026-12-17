# Checks a published release the way a laptop will: update.json against the key built into update.ps1,
# the zip against update.json, and every zip entry with the same unpacking code. -Dir holds the downloaded assets.
param([Parameter(Mandatory = $true)][string]$Dir)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
. (Join-Path $root 'update.ps1')
$Dir = (Resolve-Path -LiteralPath $Dir).Path
$m = Read-HdManifest ([IO.File]::ReadAllBytes((Join-Path $Dir 'update.json'))) ([IO.File]::ReadAllBytes((Join-Path $Dir 'update.json.sig')))
"update.json: signature ok, version $($m.version), $($m.zip)"
# serve the zip from a file:// layout and unpack it with Save-HdRelease
$t = Join-Path ([IO.Path]::GetTempPath()) ('hd-verify-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
try {
    $dl = Join-Path $t ('rel\download\v' + $m.version)
    New-Item -ItemType Directory -Force -Path $dl | Out-Null
    Copy-Item -LiteralPath (Join-Path $Dir $m.zip) -Destination $dl
    $HdBase = ([Uri](Join-Path $t 'rel\.')).AbsoluteUri.TrimEnd('/')
    $new = Save-HdRelease $m (Join-Path $t 'stage')
    $files = @(Get-ChildItem -LiteralPath $new -Recurse -File)
    foreach ($need in 'monitor.ps1', 'mailer.ps1', 'update.ps1', 'ui.ps1', 'heat-diag.ps1', 'sensors.ps1', 'run.cmd', 'tools\smartctl.exe', 'tools\lhm\LibreHardwareMonitorLib.dll') {
        if (-not (Test-Path -LiteralPath (Join-Path $new $need))) { throw "the release has no $need" }
    }
    foreach ($bad in 'defaults.local.json', 'release.ps1', 'tests', '.github', 'reports') {
        if (Test-Path -LiteralPath (Join-Path $new $bad)) { throw "the release must not contain $bad" }
    }
    "zip: size and SHA-256 match, $($files.Count) files unpacked safely, version.txt = $(Get-HdVersion $new)"
} finally { Remove-Item -LiteralPath $t -Recurse -Force -ErrorAction SilentlyContinue }
'release verified'
