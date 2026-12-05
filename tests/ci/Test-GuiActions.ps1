# Clicks the buttons that change something, answers the real confirmation boxes and checks the effect.
# Only for a disposable CI machine. Two phases: elevated (as the runner), then without administrator rights.
param([Parameter(Mandatory)][ValidateSet('Elevated', 'Standard')][string]$Phase)
$ErrorActionPreference = 'Stop'
if (-not $env:GITHUB_ACTIONS) { throw 'CI only.' }
Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes, System.Windows.Forms, System.Drawing
Add-Type -Namespace Wpc -Name Native -MemberDefinition @'
[DllImport("user32.dll")] public static extern IntPtr GetParent(IntPtr window);
[DllImport("user32.dll")] public static extern bool PostMessage(IntPtr window, uint message, IntPtr w, IntPtr l);
'@
$root = Split-Path (Split-Path $PSScriptRoot -Parent) -Parent
$out = Join-Path $root 'ci-output'
[void][IO.Directory]::CreateDirectory($out)
Import-Module (Join-Path $root 'src\WinProCare.psm1') -Force
Set-WpcLanguage -Language fr
$module = Get-Module WinProCare
function Text-Of($key) { & $module { param($k) Get-WpcString $k } $key }

$oldFile = Join-Path $env:TEMP 'wpc-ci-old.tmp'
$documents = [Environment]::GetFolderPath('MyDocuments')
$one = Join-Path $documents 'wpc-one.bin'
$two = Join-Path $documents 'wpc-two.bin'
$marker = Join-Path $out 'uninstalled.txt'
$programKey = 'HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall\WpcCiProgram'
$runKey = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run'
$approved = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\StartupApproved\Run'
$script:failures = 0
function Check($condition, $message) {
    if ($condition) { Write-Host "OK   $message" } else { Write-Host "FAIL $message"; $script:failures++ }
}

if ($Phase -eq 'Elevated') {
    $stream = [IO.File]::Create($oldFile); $stream.SetLength(400MB); $stream.Close()
    $past = (Get-Date).AddDays(-30)
    $item = Get-Item $oldFile; $item.CreationTime = $past; $item.LastWriteTime = $past; $item.LastAccessTime = $past
    $bytes = New-Object byte[] (3MB); (New-Object Random 5).NextBytes($bytes)
    [IO.File]::WriteAllBytes($one, $bytes); [IO.File]::WriteAllBytes($two, $bytes)
    [void](New-Item $programKey -Force)
    Set-ItemProperty $programKey DisplayName 'WPC CI Program'
    Set-ItemProperty $programKey UninstallString "`"$env:SystemRoot\System32\cmd.exe`" /c echo done > `"$marker`""
    [void](New-Item $runKey -Force -ErrorAction SilentlyContinue)
    Set-ItemProperty $runKey WpcCiEntry "$env:SystemRoot\System32\cmd.exe /c exit"
}

$arguments = "-NoProfile -ExecutionPolicy Bypass -STA -File `"$root\WinProCare.ps1`" -Language fr"
if ($Phase -eq 'Elevated') { Start-Process powershell.exe -ArgumentList $arguments }
else {
    # Same session, but with a token that has no administrator rights.
    $launcher = Join-Path $out 'standard.cmd'
    Set-Content $launcher "@powershell.exe $arguments 2> `"$out\standard-stderr.txt`"" -Encoding Default
    Start-Process runas.exe -ArgumentList "/trustlevel:0x20000 `"$launcher`""
}

$id = [System.Windows.Automation.AutomationElement]::AutomationIdProperty
$nameProperty = [System.Windows.Automation.AutomationElement]::NameProperty
$typeProperty = [System.Windows.Automation.AutomationElement]::ControlTypeProperty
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
function Save-Screen($screen) {
    try {
        $area = [System.Windows.Forms.Screen]::PrimaryScreen.Bounds
        $bitmap = New-Object System.Drawing.Bitmap($area.Width, $area.Height)
        [System.Drawing.Graphics]::FromImage($bitmap).CopyFromScreen($area.Location, [System.Drawing.Point]::Empty, $area.Size)
        $bitmap.Save((Join-Path $out "actions-$screen.png"))
    }
    catch { Write-Host "Screenshot unavailable: $_" }
}
function Press($element) { $element.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke() }
function Invoke-Button($automationId) {
    $button = Find-Element $window $id $automationId 20
    if (-not $button) { throw "$automationId not found." }
    Press $button
}
function Invoke-Named($text) {
    $button = Find-Element $window $nameProperty $text 20
    if (-not $button) { throw "Button '$text' not found." }
    Press $button
}
function Select-Tab($automationId) {
    (Find-Element $window $id $automationId 20).GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern).Select()
    Start-Sleep -Seconds 2
}
# Answers the confirmation box: 6 is Yes, 7 is No, whatever the language of Windows.
function Answer($button, $label) {
    $found = Find-Element $window $id "$button" 15
    Check ($null -ne $found) "confirmation box shown: $label"
    if ($found) {
        Save-Screen "confirm-$label-$button"
        # The buttons of the Windows message box do not expose the invoke pattern here: send the dialog its command.
        $handle = [IntPtr]$found.Current.NativeWindowHandle
        if ($handle -eq [IntPtr]::Zero) { throw "Button $button has no window handle." }
        [void][Wpc.Native]::PostMessage([Wpc.Native]::GetParent($handle), 0x0111, [IntPtr]$button, $handle)
        Start-Sleep -Seconds 2
        Check ($null -eq (Find-Element $window $id "$button" 1)) "confirmation box closed: $label"
    }
}
function Wait-Idle($automationId, $seconds) {
    Start-Sleep -Seconds 2
    $button = Find-Element $window $id $automationId 20
    $watch = [Diagnostics.Stopwatch]::StartNew()
    while (-not $button.Current.IsEnabled -and $watch.Elapsed.TotalSeconds -lt $seconds) { Start-Sleep -Seconds 1 }
    if (-not $button.Current.IsEnabled) { throw "Work still running after $seconds s." }
}
function Get-Status { (Find-Element $window $id 'StatusText' 5).Current.Name }
function Set-Search($value) {
    (Find-Element $window $id 'SearchBox' 10).GetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern).SetValue($value)
    Start-Sleep -Seconds 2
}
# Rows are "button, then path": returns the button that stands right before the given path.
function Find-CopyButton($path) {
    $all = $window.FindAll([System.Windows.Automation.TreeScope]::Descendants, [System.Windows.Automation.Condition]::TrueCondition)
    $last = $null
    foreach ($element in $all) {
        if ($element.Current.ControlType -eq [System.Windows.Automation.ControlType]::Button -and $element.Current.Name -eq (Text-Of 'ui.disk.trash')) { $last = $element }
        if ($element.Current.Name -eq $path) { return $last }
    }
}

$window = $null
try {
    $both = New-Object System.Windows.Automation.AndCondition(
        (New-Object System.Windows.Automation.PropertyCondition($nameProperty, 'WinProCare')),
        (New-Object System.Windows.Automation.PropertyCondition($typeProperty, [System.Windows.Automation.ControlType]::Window)))
    $end = (Get-Date).AddSeconds(90)
    while (-not $window -and (Get-Date) -lt $end) {
        $window = [System.Windows.Automation.AutomationElement]::RootElement.FindFirst([System.Windows.Automation.TreeScope]::Children, $both)
        Start-Sleep -Milliseconds 500
    }
    if (-not $window) { throw 'The window did not appear.' }
    Start-Sleep -Seconds 3

    if ($Phase -eq 'Elevated') {
        Write-Host '## Grouped cleanup'
        Invoke-Button 'AnalyzeButton'
        Wait-Idle 'AnalyzeButton' 240
        Start-Sleep -Seconds 1
        Invoke-Button 'CleanSelectedButton'
        Answer 7 'cleanup'
        Check (Test-Path $oldFile) 'answering No keeps the old temporary file'
        Invoke-Button 'CleanSelectedButton'
        Answer 6 'cleanup'
        Wait-Idle 'RunButton' 600
        Check (-not (Test-Path $oldFile)) "answering Yes cleans it: $(Get-Status)"
        Save-Screen 'cleaned'

        Write-Host '## Uninstall'
        Select-Tab 'NavApps'
        Set-Search 'WPC CI'
        Invoke-Named (Text-Of 'ui.apps.uninstall')
        Answer 7 'uninstall'
        Check (-not (Test-Path $marker)) 'answering No starts nothing'
        Invoke-Named (Text-Of 'ui.apps.uninstall')
        Answer 6 'uninstall'
        Start-Sleep -Seconds 4
        Check (Test-Path $marker) "answering Yes starts the registered uninstaller: $(Get-Status)"

        Write-Host '## Startup switch'
        Set-Search ''
        Invoke-Button 'StartupButton'
        Start-Sleep -Seconds 3
        Set-Search 'WpcCiEntry'
        Invoke-Named (Text-Of 'ui.apps.disable')
        Start-Sleep -Seconds 3
        Check (((Get-Item $approved).GetValue('WpcCiEntry')[0] % 2) -eq 1) 'disabled the way Task Manager does'
        Invoke-Named (Text-Of 'ui.apps.enable')
        Start-Sleep -Seconds 3
        Check (((Get-Item $approved).GetValue('WpcCiEntry')[0] % 2) -eq 0) 'enabled again'
        Check ($null -ne (Get-Item $runKey).GetValue('WpcCiEntry')) 'the entry itself was never removed'

        Write-Host '## Duplicates'
        Select-Tab 'NavDisk'
        Invoke-Button 'DuplicateButton'
        Wait-Idle 'DuplicateButton' 300
        Start-Sleep -Seconds 2
        Press (Find-CopyButton $two)
        Answer 7 'duplicate'
        Check (Test-Path $two) 'answering No keeps the copy'
        Press (Find-CopyButton $two)
        Answer 6 'duplicate'
        Start-Sleep -Seconds 3
        Check (-not (Test-Path $two)) "answering Yes moves the copy to the recycle bin: $(Get-Status)"
        Press (Find-CopyButton $one)
        Answer 6 'last-copy'
        Start-Sleep -Seconds 3
        Check (Test-Path $one) "the last copy is kept: $(Get-Status)"
    }
    else {
        function Clean-AsUser($label) {
            Select-Tab 'NavHome'
            Invoke-Button 'AnalyzeButton'
            Wait-Idle 'AnalyzeButton' 240
            Start-Sleep -Seconds 1
            Invoke-Button 'CleanSelectedButton'
            Answer 6 $label
            Wait-Idle 'RunButton' 600
            Check (-not (Test-Path $oldFile)) "cleaned without administrator rights: $(Get-Status)"
        }
        function New-OldFile {
            $stream = [IO.File]::Create($oldFile); $stream.SetLength(400MB); $stream.Close()
            $past = (Get-Date).AddDays(-30)
            $item = Get-Item $oldFile; $item.CreationTime = $past; $item.LastWriteTime = $past; $item.LastAccessTime = $past
        }
        Check ($null -ne (Find-Element $window $id 'AnalyzeButton' 10)) 'window ready'
        New-OldFile
        Clean-AsUser 'cleanup-standard'

        Write-Host '## Restore'
        Select-Tab 'NavHistory'
        Start-Sleep -Seconds 3
        Save-Screen 'history-standard'
        $restore = Find-Element $window $nameProperty (Text-Of 'history.restore') 20
        Check ($null -ne $restore -and $restore.Current.IsEnabled) 'restore is offered and enabled'
        Press $restore
        Start-Sleep -Seconds 15
        Check (Test-Path $oldFile) "restore brings the cleaned file back: $(Get-Status)"
        Save-Screen 'restored'

        Write-Host '## Free the space for good'
        $past = (Get-Date).AddDays(-30)
        $item = Get-Item $oldFile; $item.CreationTime = $past; $item.LastWriteTime = $past; $item.LastAccessTime = $past
        Clean-AsUser 'cleanup-again'
        Select-Tab 'NavHistory'
        Start-Sleep -Seconds 3
        Invoke-Named (Text-Of 'history.free')
        Answer 7 'free'
        Check ($null -ne (Find-Element $window $nameProperty (Text-Of 'history.free') 5)) 'answering No keeps the files'
        Invoke-Named (Text-Of 'history.free')
        Answer 6 'free'
        Start-Sleep -Seconds 10
        Check ((Get-Status) -eq (Text-Of 'history.freed')) "space freed: $(Get-Status)"
    }
}
catch {
    Write-Host "FAIL $_"
    Write-Host $_.ScriptStackTrace
    $script:failures++
    Save-Screen "failure-$Phase"
}
finally {
    if ($window) { try { $window.GetCurrentPattern([System.Windows.Automation.WindowPattern]::Pattern).Close() } catch { Write-Host "Close failed: $_" } }
    Start-Sleep -Seconds 3
    # Nothing may stay open: the next phase must find its own window.
    Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" | Where-Object { $_.CommandLine -like '*\WinProCare.ps1*' -and $_.ProcessId -ne $PID } |
        ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
    Get-ChildItem $out -Filter '*stderr.txt' | ForEach-Object { Get-Content $_.FullName }
}
Write-Host "$script:failures failure(s)"
if ($script:failures) { exit 1 }
