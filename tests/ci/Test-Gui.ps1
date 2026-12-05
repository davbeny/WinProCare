# Starts the application, runs the default preview through UI Automation and takes screenshots.
param([ValidateSet('script', 'exe')][string]$Target = 'script', [int]$DiskSeconds = 600)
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
    $bounds = $window.Current.BoundingRectangle
    $screen = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea
    Write-Host "Window $($bounds.Width) x $($bounds.Height) at $($bounds.X),$($bounds.Y); work area $($screen.Width) x $($screen.Height)"
    if ($bounds.X -lt -10 -or $bounds.Y -lt -10 -or $bounds.Right -gt $screen.Width + 10 -or $bounds.Bottom -gt $screen.Height + 10) { throw 'The window does not fit on the screen.' }

    $id = [System.Windows.Automation.AutomationElement]::AutomationIdProperty
    function Get-Text($automationId) { (Find-Element $window $id $automationId 5).Current.Name }
    function Invoke-Button($automationId) {
        $button = Find-Element $window $id $automationId 20
        if (-not $button) { throw "$automationId not found." }
        $button.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke()
    }
    function Select-Tab($automationId) {
        $tab = Find-Element $window $id $automationId 20
        if (-not $tab) { throw "$automationId not found." }
        $tab.GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern).Select()
        Start-Sleep -Seconds 2
    }
    # The window stays responsive: wait until the given button is enabled again.
    function Wait-Idle($automationId, $seconds) {
        Start-Sleep -Seconds 2
        $button = Find-Element $window $id $automationId 20
        $watch = [Diagnostics.Stopwatch]::StartNew()
        $next = 60
        while (-not $button.Current.IsEnabled -and $watch.Elapsed.TotalSeconds -lt $seconds) {
            Start-Sleep -Seconds 1
            # Long work reports where it is, so that slow can be told apart from stuck.
            if ($watch.Elapsed.TotalSeconds -ge $next) { Write-Host "  after $next s: $(Get-Text 'StatusText')"; $next += 60 }
        }
        if (-not $button.Current.IsEnabled) { throw "Work still running after $seconds s." }
        Write-Host ('Done in about {0:N0} s' -f ($watch.Elapsed.TotalSeconds + 2))
    }

    Write-Host '## Home'
    Invoke-Button 'AnalyzeButton'
    Wait-Idle 'AnalyzeButton' 240
    Start-Sleep -Seconds 1
    Save-Screen "gui-$Target-home"
    Write-Host "HomeStatus: $(Get-Text 'HomeStatus')"
    foreach ($field in 'DiskValue', 'MemoryValue', 'UptimeValue') { Write-Host "${field}: $(Get-Text $field)" }
    $texts = $window.FindAll([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ControlTypeProperty, [System.Windows.Automation.ControlType]::Text)))
    foreach ($text in $texts) { Write-Host "  | $($text.Current.Name)" }
    if ((Get-Text 'HomeStatus') -notmatch '\d+ (contr|of)') { throw 'The analysis did not finish.' }

    if ($Target -eq 'script') {
        Write-Host '## Tools'
        Select-Tab 'NavTasks'
        Invoke-Button 'RunButton'
        Wait-Idle 'RunButton' 240
        Save-Screen "gui-$Target-tools"
        Write-Host "StatusText: $(Get-Text 'StatusText')"
        $log = Find-Element $window $id 'LogBox' 5
        Write-Host $log.GetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern).Current.Value
        if (-not (Find-Element $window $id 'ReportButton' 5).Current.IsEnabled) { throw 'The preview run did not produce a report.' }

        Write-Host '## History'
        Select-Tab 'NavHistory'
        Save-Screen "gui-$Target-history"
        if (-not (Find-Element $window ([System.Windows.Automation.AutomationElement]::NameProperty) 'Rapport' 10)) { throw 'No history entry.' }

        Write-Host '## Applications'
        Select-Tab 'NavApps'
        Save-Screen "gui-$Target-programs"
        Write-Host "AppsInfo: $(Get-Text 'AppsInfo')"
        Invoke-Button 'StartupButton'
        Start-Sleep -Seconds 2
        Save-Screen "gui-$Target-startup"
        Write-Host "AppsInfo: $(Get-Text 'AppsInfo')"

        Write-Host '## Duplicates'
        # Two identical files in Documents must be reported.
        $documents = [Environment]::GetFolderPath('MyDocuments')
        $bytes = New-Object byte[] (3MB); (New-Object Random 5).NextBytes($bytes)
        [IO.File]::WriteAllBytes((Join-Path $documents 'wpc-one.bin'), $bytes)
        [IO.File]::WriteAllBytes((Join-Path $documents 'wpc-two.bin'), $bytes)
        Select-Tab 'NavDisk'
        Invoke-Button 'DuplicateButton'
        Wait-Idle 'DuplicateButton' 300
        Start-Sleep -Seconds 2
        Save-Screen "gui-$Target-duplicates"
        Write-Host "StatusText: $(Get-Text 'StatusText')"
        if ((Get-Text 'StatusText') -notmatch '^[1-9]\d* groupe') { throw 'The duplicate pair was not reported.' }

        Write-Host '## Disk'
        Select-Tab 'NavDisk'
        Invoke-Button 'ScanButton'
        Wait-Idle 'ScanButton' $DiskSeconds
        Start-Sleep -Seconds 2
        Save-Screen "gui-$Target-disk"
        Write-Host "StatusText: $(Get-Text 'StatusText')"
        Write-Host "PathText: $(Get-Text 'PathText')"
        $folder = Find-Element $window ([System.Windows.Automation.AutomationElement]::NameProperty) 'Windows' 10
        if (-not $folder) { throw 'The Windows folder is not listed.' }
        $folder.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke()
        Start-Sleep -Seconds 2
        Save-Screen "gui-$Target-disk-windows"
        Write-Host "PathText: $(Get-Text 'PathText')"
        if ((Get-Text 'PathText') -notmatch 'Windows') { throw 'Could not enter the folder.' }
        Invoke-Button 'UpButton'
        Start-Sleep -Seconds 1
        if ((Get-Text 'PathText') -match 'Windows') { throw 'Could not go back up.' }
    }
    Write-Host 'Interface scenario completed.'
}
finally {
    if (-not $window) { Save-Screen "gui-$Target-failure" }
    else {
        try { $window.GetCurrentPattern([System.Windows.Automation.WindowPattern]::Pattern).Close() } catch { Write-Host "Close failed: $_" }
    }
    Start-Sleep -Seconds 2
    if (Test-Path $errorFile) { Get-Content $errorFile }
}
