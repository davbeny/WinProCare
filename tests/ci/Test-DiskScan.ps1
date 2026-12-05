# Compares the 3.0 scanner with the 2.1 one on the system drive of the CI machine. Read only.
$ErrorActionPreference = 'Stop'
if (-not $env:GITHUB_ACTIONS) { throw 'CI only.' }
$root = Split-Path (Split-Path $PSScriptRoot -Parent) -Parent
Import-Module (Join-Path $root 'src\WinProCare.psm1') -Force

$old = (git -C $root show origin/winprocare-2.1:src/DiskScanner.cs) -join "`n"
if ($LASTEXITCODE -ne 0) { throw 'Previous scanner not found.' }
Add-Type -TypeDefinition ($old.TrimStart([char]0xFEFF) -replace 'namespace WinProCare', 'namespace WinProCareOld')

function Measure-Scan($label, $block) {
    $watch = [Diagnostics.Stopwatch]::StartNew()
    $scan = & $block
    $bytes = if ($scan.Root) { $scan.Root.Bytes } else { 0 }
    Write-Host ('{0}: {1:N0} s, {2:N0} files, {3} inaccessible folders, {4}' -f $label, $watch.Elapsed.TotalSeconds, $scan.FileCount, $scan.Inaccessible, (Format-WpcSize $bytes))
    $scan
}

# The first run is cold, later ones benefit from the system cache: the new scanner runs both before and after.
$first = Measure-Scan 'New scanner (cold)' { Invoke-WpcDiskScan -Root 'C:\' }
$null = Measure-Scan 'Old scanner' { [WinProCareOld.DiskScanner]::Scan('C:\', 15, $null) }
$null = Measure-Scan 'New scanner (warm)' { Invoke-WpcDiskScan -Root 'C:\' }
$items = [WinProCare.DiskScanner]::GetItems($first.Root)
$items | Select-Object -First 10 | ForEach-Object { '{0,12}  {1}' -f (Format-WpcSize $_.Bytes), $_.Path }
if (($items | Measure-Object Bytes -Sum).Sum -ne $first.Root.Bytes) { throw 'The explorer entries do not add up to the total.' }
Write-Host ('Peak memory: {0}' -f (Format-WpcSize (Get-Process -Id $PID).PeakWorkingSet64))
