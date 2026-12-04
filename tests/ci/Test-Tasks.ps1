# Meant for a disposable CI machine: the second pass really modifies it.
$ErrorActionPreference = 'Stop'
if (-not $env:GITHUB_ACTIONS) { throw 'CI only.' }
$root = Split-Path (Split-Path $PSScriptRoot -Parent) -Parent
Import-Module (Join-Path $root 'src\WinProCare.psm1') -Force
$out = Join-Path $root 'ci-output'
$bad = 0

function Show-Run($run) {
    foreach ($r in $run.Results) {
        Write-Host ("== {0}: {1} ({2} s) {3}" -f $r.Id, $r.Status, $r.Seconds, $r.Summary)
        $r.Details | Select-Object -First 25 | ForEach-Object { Write-Host "     $_" }
    }
}

foreach ($language in 'fr', 'en') {
    Set-WpcLanguage -Language $language
    $ids = if ($language -eq 'fr') { (Get-WpcTaskCatalog).Id } else { 'HealthCheck', 'CleanTemp' }
    Write-Host "##### Preview ($language)"
    $run = Invoke-WpcRun -TaskId $ids -Preview -ReportDirectory $out
    Show-Run $run
    $bad += @($run.Results | Where-Object { $_.Status -eq 'Failed' }).Count
}

# RestorePoint (unsupported on Server), updates, repair and application upgrades are not applied here.
Write-Host '##### Real run'
$run = Invoke-WpcRun -TaskId 'Services', 'NetworkCheck', 'CleanTemp', 'BrowserCache', 'ErrorReports', 'RecycleBin', 'OptimizeDrives', 'DefenderScan' -ReportDirectory $out
Show-Run $run
$bad += @($run.Results | Where-Object { $_.Status -eq 'Failed' }).Count

Write-Host '##### Command line entry point'
& powershell.exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $root 'WinProCare.ps1') -Cli -Task 'CleanTemp,StartupApps' -Language fr
if ($LASTEXITCODE -ne 0) { Write-Host "CLI exit code $LASTEXITCODE"; $bad++ }

if ($bad -gt 0) { Write-Host "$bad failure(s)"; exit 1 }
