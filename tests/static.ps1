# Static checks: every script parses, files with non-ASCII text carry a UTF-8 BOM (Windows PowerShell 5.1
# reads a BOM-less file as ANSI), no U+2019 apostrophe (PowerShell treats it as a quote), HeatDiag.cs compiles,
# update.ps1 carries a 3072-bit public key and no generated file is committed.
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$fail = New-Object Collections.Generic.List[string]
$rsq = [string][char]0x2019

# (-Include is ignored together with -LiteralPath: filter by extension instead)
$files = @(Get-ChildItem -LiteralPath $root -Recurse -File | Where-Object { $_.Extension -in '.ps1', '.psm1' -and $_.FullName -notmatch '\\(reports|\.git)\\' })
foreach ($f in $files) {
    $rel = $f.FullName.Substring($root.Length + 1)
    $err = $null
    [void][Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$null, [ref]$err)
    foreach ($x in $err) { $fail.Add(('{0}:{1}: parse error: {2}' -f $rel, $x.Extent.StartLineNumber, $x.Message)) }
    $b = [IO.File]::ReadAllBytes($f.FullName)
    $bom = $b.Length -ge 3 -and $b[0] -eq 0xEF -and $b[1] -eq 0xBB -and $b[2] -eq 0xBF
    $text = (New-Object Text.UTF8Encoding $false).GetString($b).TrimStart([char]0xFEFF)
    if (-not $bom -and $text -match '[^\x00-\x7F]') { $fail.Add(('{0}: non-ASCII text without a UTF-8 BOM' -f $rel)) }
    if ($text.Contains($rsq)) { $fail.Add(('{0}: contains U+2019 (use U+02BC)' -f $rel)) }
}
"parsed $($files.Count) scripts"

try {
    Add-Type -TypeDefinition ([IO.File]::ReadAllText((Join-Path $root 'HeatDiag.cs'))) -ErrorAction Stop
    if (-not ('HeatDiag.Native' -as [type])) { $fail.Add('HeatDiag.cs: HeatDiag.Native missing') }
    'HeatDiag.cs compiles'
} catch { $fail.Add('HeatDiag.cs does not compile: ' + $_.Exception.Message) }

$upd = [IO.File]::ReadAllText((Join-Path $root 'update.ps1'))
$m = [regex]::Match($upd, '<Modulus>([A-Za-z0-9+/=]+)</Modulus>')
if (-not $m.Success) { $fail.Add('update.ps1: no public key') }
else {
    $bits = [Convert]::FromBase64String($m.Groups[1].Value).Length * 8
    if ($bits -lt 3072) { $fail.Add(('update.ps1: public key has {0} bits, expected 3072+' -f $bits)) } else { "update key: $bits bits" }
}

foreach ($g in 'version.txt', 'defaults.local.json') { if (Test-Path -LiteralPath (Join-Path $root $g)) { if (Test-Path -LiteralPath (Join-Path $root '.git')) { $tracked = & git -C $root ls-files -- $g; if ($tracked) { $fail.Add("$g is committed: it must stay local") } } } }

if ($fail.Count) { $fail | ForEach-Object { Write-Host ('FAIL ' + $_) }; exit 1 }
'static checks passed'
