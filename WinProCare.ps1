<#
.SYNOPSIS
    WinProCare - maintenance Windows prudente et transparente.
.EXAMPLE
    .\WinProCare.ps1
    Ouvre l'interface graphique (mode simulation coché par défaut).
.EXAMPLE
    .\WinProCare.ps1 -Cli -Analyze
    Analyse le PC et affiche les recommandations, sans rien modifier.
.EXAMPLE
    .\WinProCare.ps1 -Cli -History
    Liste les opérations passées. -Restore <Id> remet les fichiers mis de côté.
.EXAMPLE
    .\WinProCare.ps1 -Cli -Task CleanTemp,BrowserCache
    Simule les tâches choisies. Ajouter -Apply pour les exécuter réellement.
#>
[CmdletBinding()]
param(
    [switch]$Cli,
    [string[]]$Task,
    [switch]$Apply,
    [switch]$Analyze,
    [switch]$History,
    [string]$Restore,
    [ValidateSet('fr', 'en')]
    [string]$Language
)

$ErrorActionPreference = 'Stop'

if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT) {
    Write-Error 'WinProCare requires Windows.'
    exit 2
}

if (-not $Language) {
    $Language = if ((Get-UICulture).TwoLetterISOLanguageName -eq 'fr') { 'fr' } else { 'en' }
}

# Checkpoint-Computer and WPF behave best in Windows PowerShell 5.1, in an STA thread.
$needsRelaunch = ($PSVersionTable.PSEdition -eq 'Core') -or
    ((-not $Cli) -and ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA'))
if ($needsRelaunch) {
    $exe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $argList = @('-NoProfile', '-ExecutionPolicy', 'RemoteSigned', '-STA', '-File', "`"$PSCommandPath`"", '-Language', $Language)
    if ($Cli) { $argList += '-Cli' }
    if ($Apply) { $argList += '-Apply' }
    if ($Task) { $argList += @('-Task', ($Task -join ',')) }
    if ($Analyze) { $argList += '-Analyze' }
    if ($History) { $argList += '-History' }
    if ($Restore) { $argList += @('-Restore', $Restore) }
    $child = Start-Process -FilePath $exe -ArgumentList $argList -Wait -PassThru -NoNewWindow
    exit $child.ExitCode
}

$modulePath = Join-Path $PSScriptRoot 'src\WinProCare.psm1'
Import-Module $modulePath -Force
Set-WpcLanguage -Language $Language

if ($Cli) {
    if ($Analyze) {
        $analysis = Invoke-WpcAnalysis
        $analysis.Recommendations | ForEach-Object { Write-Host "[$($_.Severity)] $($_.Title)`n    $($_.Why)`n    $($_.Risk)  $($_.TaskId -join ',')" }
        Write-Host (Get-WpcString 'ui.home.done' @($analysis.Checked, $analysis.Total))
        $analysis.Unavailable | ForEach-Object { Write-Host "? $_" }
        exit 0
    }
    if ($History) {
        Get-WpcHistory | Select-Object Id, Date, Preview, RestorableFiles | Format-Table -AutoSize
        exit 0
    }
    if ($Restore) {
        $outcome = Restore-WpcQuarantine -Id $Restore
        Write-Host (Get-WpcString 'history.restored' @($outcome.Restored, $outcome.Kept))
        exit 0
    }
    Clear-WpcExpiredQuarantine
    $catalog = @(Get-WpcTaskCatalog)
    # With -File, "a,b" arrives as a single string.
    $ids = @($Task | ForEach-Object { $_ -split ',' } | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    if ($ids.Count -eq 0) {
        $catalog | Select-Object Id, Category, RequiresAdmin, ModifiesSystem | Format-Table -AutoSize
        exit 0
    }
    $unknown = @($ids | Where-Object { $catalog.Id -notcontains $_ })
    if ($unknown.Count -gt 0) {
        Write-Error "Unknown task(s): $($unknown -join ', ')"
        exit 2
    }
    $run = Invoke-WpcRun -TaskId $ids -Preview:(-not $Apply)
    Write-Host "Report: $($run.ReportPath)"
    if (@($run.Results | Where-Object { $_.Status -eq 'Failed' }).Count -gt 0) { exit 1 }
    exit 0
}

. (Join-Path $PSScriptRoot 'src\UI\Show-MainWindow.ps1')
Show-WpcMainWindow -Root $PSScriptRoot -ScriptPath $PSCommandPath -Language $Language
