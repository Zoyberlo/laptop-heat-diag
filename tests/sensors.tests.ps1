#requires -Version 5.1
# The elevated sensor logger without the driver: its own functions (taken out of sensors.ps1 and lhm.ps1 by their
# syntax trees) on fake readings. Per-core temperatures (P-cores only on a hybrid Intel, nothing from a single AMD
# sensor), the per-minute file of every sensor's peak, and the header upgrade of a day file begun by an older version.
$ErrorActionPreference = 'Stop'
$Root = Split-Path -Parent $PSScriptRoot

$fail = 0
function Check([string]$Name, [bool]$Ok, [string]$Got = '') {
    if ($Ok) { Write-Host "ok   $Name" } else { Write-Host "FAIL $Name  $Got" -ForegroundColor Red; $script:fail++ }
}

$Inv = [Globalization.CultureInfo]::InvariantCulture
$ast = [Management.Automation.Language.Parser]::ParseFile((Join-Path $Root 'sensors.ps1'), [ref]$null, [ref]$null)
# the safe writer is compiled by the script's first Add-Type
$addType = $ast.FindAll({ param($a) $a -is [Management.Automation.Language.CommandAst] -and $a.GetCommandName() -eq 'Add-Type' }, $true) | Select-Object -First 1
if (-not ('HeatDiagSafeFile' -as [type])) { . ([scriptblock]::Create($addType.Extent.Text)) }
foreach ($n in 'Test-PlainPath', 'Write-Log', 'ConvertTo-Field', 'Update-CsvHeader', 'Add-TempPeaks', 'Save-TempPeaks') {
    $fd = $ast.FindAll({ param($a) $a -is [Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq $n }, $true) | Select-Object -First 1
    if (-not $fd) { throw "sensors.ps1 has no function $n" }
    . ([scriptblock]::Create($fd.Extent.Text))
}
foreach ($n in 'Cols', 'TempCols', 'HeaderDone', 'Peak', 'PeakMin') {
    $as = $ast.FindAll({ param($a) $a -is [Management.Automation.Language.AssignmentStatementAst] -and $a.Left.Extent.Text -eq ('$' + $n) }, $false) | Select-Object -First 1
    . ([scriptblock]::Create($as.Extent.Text))
}
$lhmAst = [Management.Automation.Language.Parser]::ParseFile((Join-Path $Root 'lhm.ps1'), [ref]$null, [ref]$null)
$fd = $lhmAst.FindAll({ param($a) $a -is [Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq 'Get-CoreStats' }, $true) | Select-Object -First 1
. ([scriptblock]::Create($fd.Extent.Text))

$UserBase = Join-Path ([IO.Path]::GetTempPath()) ('hd-sensors-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
$DataDir = Join-Path $UserBase 'data'
$LogPath = Join-Path $UserBase 'sensors.log'
New-Item -ItemType Directory -Path $DataDir -Force | Out-Null
try {
    # ---- per-core temperatures
    $intel = @{ 'P-Core #1' = 80.0; 'P-Core #2' = 92.0; 'P-Core #3' = 85.0; 'E-Core #1' = 60.0; 'E-Core #2' = 58.0; 'Core Max' = 92.0; 'CPU Package' = 93.0; 'Distance to TjMax' = 8.0 }
    $cs = Get-CoreStats $intel
    Check 'hybrid Intel: P-cores only' ($cs -and $cs.Max -eq 92 -and $cs.Min -eq 80 -and $cs.Avg -eq 85.7) ($cs | Out-String)
    $cs = Get-CoreStats @{ 'Core #1' = 70.0; 'Core #2' = 74.5; 'Core #3' = 0.0; 'Package' = 75.0 }
    Check 'older Intel: Core #N, a 0 reading left out' ($cs -and $cs.Max -eq 74.5 -and $cs.Min -eq 70) ($cs | Out-String)
    Check 'AMD with one sensor for the chip: no per-core figures' ($null -eq (Get-CoreStats @{ 'Core (Tctl/Tdie)' = 88.0; 'CCD1 (Tdie)' = 86.0 }))

    # ---- day file begun by an older version: the new header once, old rows kept
    $day = Join-Path $DataDir 'sensors-2026-12-20.csv'
    $old = "Time,CpuC,PkgW,CpuMHz,FanRpm,EcC,Limits`r`n2026-12-20 10:00:00,70,12,3000,4000,45,`r`n"
    [IO.File]::WriteAllText($day, $old, (New-Object Text.UTF8Encoding $true))
    Update-CsvHeader $day ($Cols -join ',')
    [HeatDiagSafeFile]::Append($day, (($Cols -join ',') + "`r`n"), "2026-12-20 10:00:10,71,12,3000,4000,45,,92,80,85.7,78=45;79=40,3900`r`n", $true)
    $bytes = [IO.File]::ReadAllBytes($day)
    $rows = @(Import-Csv -LiteralPath $day)
    Check 'header upgraded, BOM kept' ($bytes[0] -eq 0xEF -and [IO.File]::ReadAllLines($day)[0].TrimStart([char]0xFEFF) -eq ($Cols -join ',')) ([IO.File]::ReadAllLines($day)[0])
    Check 'old row kept with empty new columns, new row complete' ($rows.Count -eq 2 -and $rows[0].CpuC -eq '70' -and -not $rows[0].CoreMaxC -and $rows[1].CoreMaxC -eq '92' -and $rows[1].EcTemps -eq '78=45;79=40' -and $rows[1].Fan2Rpm -eq '3900') ($rows | Out-String)
    $before = [IO.File]::ReadAllText($day)
    $HeaderDone = @{}
    Update-CsvHeader $day ($Cols -join ',')
    Check 'current header: file left alone' ([IO.File]::ReadAllText($day) -eq $before)
    $other = Join-Path $DataDir 'sensors-2026-12-19.csv'
    [IO.File]::WriteAllText($other, "Something,Else`r`n1,2`r`n")
    Update-CsvHeader $other ($Cols -join ',')
    Check 'a header that is not an older version of ours: left alone' ([IO.File]::ReadAllLines($other)[0] -eq 'Something,Else')

    # ---- every sensor's peak of each minute
    Add-TempPeaks ([ordered]@{ 'Core (Tctl/Tdie)' = 70.0; 'Fan (EC), rpm' = 3000; 'EC 0x78' = 50 }) ([datetime]'2026-12-20 10:00:05')
    Add-TempPeaks ([ordered]@{ 'Core (Tctl/Tdie)' = 75.5; 'Fan (EC), rpm' = 2900; 'EC 0x78' = 51 }) ([datetime]'2026-12-20 10:00:15')
    Check 'nothing written within the minute' (-not (Test-Path -LiteralPath (Join-Path $DataDir 'temps-2026-12-20.csv')))
    Add-TempPeaks ([ordered]@{ 'Core (Tctl/Tdie)' = 60.0; 'Sensor, with comma' = 40.0 }) ([datetime]'2026-12-20 10:01:05')
    $t = @(Import-Csv -LiteralPath (Join-Path $DataDir 'temps-2026-12-20.csv'))
    Check 'minute closed: the highest of each sensor' ($t.Count -eq 3 -and $t[0].Time -eq '2026-12-20 10:00:00' -and $t[0].Sensor -eq 'Core (Tctl/Tdie)' -and $t[0].Max -eq '75.5' -and $t[1].Max -eq '3000' -and $t[2].Sensor -eq 'EC 0x78' -and $t[2].Max -eq '51') ($t | Out-String)
    Save-TempPeaks   # the logger stopping writes the minute it was in
    $t = @(Import-Csv -LiteralPath (Join-Path $DataDir 'temps-2026-12-20.csv'))
    Check 'on stop: the open minute written, a comma in a name quoted' ($t.Count -eq 5 -and $t[4].Sensor -eq 'Sensor, with comma' -and $t[4].Time -eq '2026-12-20 10:01:00') ($t | Out-String)
    Check 'temps file header' ([IO.File]::ReadAllLines((Join-Path $DataDir 'temps-2026-12-20.csv'))[0].TrimStart([char]0xFEFF) -eq 'Time,Sensor,Max')
} finally { Remove-Item -LiteralPath $UserBase -Recurse -Force -ErrorAction SilentlyContinue }

if ($fail) { Write-Host "$fail check(s) failed" -ForegroundColor Red; exit 1 }
'sensor logger tests passed'
