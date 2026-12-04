# Starts the application, runs the default preview through UI Automation and takes screenshots.
param([ValidateSet('script', 'exe')][string]$Target = 'script')
$ErrorActionPreference = 'Stop'
if (-not $env:GITHUB_ACTIONS) { throw 'CI only.' }
Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes, System.Windows.Forms, System.Drawing
$root = Split-Path (Split-Path $PSScriptRoot -Parent) -Parent
$out = Join-Path $root 'ci-output'
[void][IO.Directory]::CreateDirectory($out)

function Save-Screen($name) {
    try {
        $area = [System.Windows.Forms.Screen]::PrimaryScreen.Bounds
        $bitmap = New-Object System.Drawing.Bitmap($area.Width, $area.Height)
        $graphics = [System.Drawing.Graphics]::FromImage($bitmap)
        $graphics.CopyFromScreen($area.Location, [System.Drawing.Point]::Empty, $area.Size)
        $bitmap.Save((Join-Path $out "$name.png"))
    }
    catch { Write-Host "Screenshot unavailable: $_" }
}

function Find-Element($parent, $property, $value, $seconds) {
    $condition = New-Object System.Windows.Automation.PropertyCondition($property, $value)
    $end = (Get-Date).AddSeconds($seconds)
    do {
        $found = $parent.FindFirst([System.Windows.Automation.TreeScope]::Descendants, $condition)
        if ($found) { return $found }
        Start-Sleep -Milliseconds 500
    } while ((Get-Date) -lt $end)
    return $null
}

$errorFile = Join-Path $out "gui-$Target-stderr.txt"
if ($Target -eq 'exe') { Start-Process (Join-Path $root 'WinProCare.exe') }
else {
    Start-Process powershell.exe -ArgumentList "-NoProfile -ExecutionPolicy Bypass -STA -File `"$root\WinProCare.ps1`" -Language fr" -RedirectStandardError $errorFile
}

$window = $null
try {
    $desktop = [System.Windows.Automation.AutomationElement]::RootElement
    $name = New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::NameProperty, 'WinProCare')
    $type = New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ControlTypeProperty, [System.Windows.Automation.ControlType]::Window)
    $both = New-Object System.Windows.Automation.AndCondition($name, $type)
    $end = (Get-Date).AddSeconds(90)
    while (-not $window -and (Get-Date) -lt $end) {
        $window = $desktop.FindFirst([System.Windows.Automation.TreeScope]::Children, $both)
        Start-Sleep -Milliseconds 500
    }
    if (-not $window) { throw 'The window did not appear.' }
    Write-Host 'Window displayed.'
    Start-Sleep -Seconds 3
    Save-Screen "gui-$Target-start"
    if ($window.Current.IsOffscreen) { throw 'The window is off screen.' }

    $id = [System.Windows.Automation.AutomationElement]::AutomationIdProperty
    $run = Find-Element $window $id 'RunButton' 20
    if (-not $run) { throw 'Run button not found.' }
    $run.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke()
    $report = Find-Element $window $id 'ReportButton' 20
    $end = (Get-Date).AddSeconds(240)
    while (-not $report.Current.IsEnabled -and (Get-Date) -lt $end) { Start-Sleep -Seconds 1 }
    Save-Screen "gui-$Target-end"
    foreach ($field in 'StatusText', 'DiskValue', 'MemoryValue', 'UptimeValue', 'CountText') {
        $element = Find-Element $window $id $field 5
        if ($element) { Write-Host "${field}: $($element.Current.Name)" }
    }
    $log = Find-Element $window $id 'LogBox' 5
    if ($log) { Write-Host $log.GetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern).Current.Value }
    if (-not $report.Current.IsEnabled) { throw 'The preview run did not produce a report.' }
    Write-Host 'Preview run completed from the interface.'
}
finally {
    if (-not $window) { Save-Screen "gui-$Target-failure" }
    else {
        try { $window.GetCurrentPattern([System.Windows.Automation.WindowPattern]::Pattern).Close() } catch { Write-Host "Close failed: $_" }
    }
    Start-Sleep -Seconds 2
    if (Test-Path $errorFile) { Get-Content $errorFile }
}
