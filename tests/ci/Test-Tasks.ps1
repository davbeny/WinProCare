# Meant for a disposable CI machine: most parts really modify it.
# Each part is a separate CI step, so a task that hangs is identified and does not hide the others.
param([Parameter(Mandatory)][ValidateSet('Preview', 'SafetyNet', 'Real', 'Updates', 'Repair')][string]$Part)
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

switch ($Part) {
    'Preview' {
        foreach ($language in 'fr', 'en') {
            Set-WpcLanguage -Language $language
            $ids = if ($language -eq 'fr') { (Get-WpcTaskCatalog).Id } else { 'HealthCheck', 'CleanTemp' }
            Write-Host "##### Preview ($language)"
            $run = Invoke-WpcRun -TaskId $ids -Preview -ReportDirectory $out
            Show-Run $run
            $bad += @($run.Results | Where-Object { $_.Status -eq 'Failed' }).Count
        }
        Write-Host '##### Command line entry point'
        & powershell.exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $root 'WinProCare.ps1') -Cli -Task 'CleanTemp,StartupApps' -Language fr
        if ($LASTEXITCODE -ne 0) { Write-Host "CLI exit code $LASTEXITCODE"; $bad++ }
    }
    'SafetyNet' {
        # The restore point may be unsupported on Server: either it works, or later changes must be blocked.
        Set-Content (Join-Path $env:TEMP 'wpc-canary.tmp') 'x'
        $run = Invoke-WpcRun -TaskId 'RestorePoint', 'CleanTemp' -ReportDirectory $out
        Show-Run $run
        if (@('Failed', 'Skipped') -contains $run.Results[0].Status -and $run.Results[1].Status -ne 'Skipped') { Write-Host 'Safety net broken'; $bad++ }
    }
    'Real' {
        # Put something in the recycle bin so that emptying it is really exercised.
        Add-Type -AssemblyName Microsoft.VisualBasic
        $trash = Join-Path $env:USERPROFILE 'wpc-trash.txt'
        Set-Content $trash 'x'
        [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile($trash, 'OnlyErrorDialogs', 'SendToRecycleBin')
        foreach ($id in 'Services', 'NetworkCheck', 'CleanTemp', 'BrowserCache', 'ErrorReports', 'RecycleBin', 'OptimizeDrives', 'DefenderScan') {
            $run = Invoke-WpcRun -TaskId $id -ReportDirectory $out
            Show-Run $run
            $bad += @($run.Results | Where-Object { $_.Status -eq 'Failed' }).Count
        }
    }
    default {
        # Application upgrades are never applied here: they require accepting licences.
        $id = if ($Part -eq 'Updates') { 'SecurityUpdates' } else { 'SystemRepair' }
        $run = Invoke-WpcRun -TaskId $id -ReportDirectory $out
        Show-Run $run
        $bad += @($run.Results | Where-Object { $_.Status -eq 'Failed' }).Count
    }
}

if ($bad -gt 0) { Write-Host "$bad failure(s)"; exit 1 }
