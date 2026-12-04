function Invoke-WpcNativeTool {
    param([string]$FileName, [string[]]$ArgumentList)
    $path = Join-Path $env:SystemRoot "System32\$FileName"
    $process = Start-Process -FilePath $path -ArgumentList $ArgumentList -WindowStyle Hidden -PassThru
    $null = $process.Handle # required for ExitCode to be readable in Windows PowerShell
    # Interrupting DISM or SFC is unsafe, so cancellation waits for the tool to finish.
    $process.WaitForExit()
    return $process.ExitCode
}

function Invoke-WpcSystemRepair {
    param([switch]$Preview)
    if ($Preview) { return New-WpcResult Preview (Get-WpcString 'repair.preview') }
    Write-WpcLog 'DISM /Online /Cleanup-Image /RestoreHealth'
    $dism = Invoke-WpcNativeTool 'Dism.exe' @('/Online', '/Cleanup-Image', '/RestoreHealth', '/NoRestart')
    if (Test-WpcCancel) { return New-WpcResult Skipped (Get-WpcString 'run.cancelled') @("DISM: $dism") }
    Write-WpcLog 'sfc /scannow'
    $sfc = Invoke-WpcNativeTool 'sfc.exe' @('/scannow')
    $details = @("DISM: $dism", "SFC: $sfc", (Get-WpcString 'repair.logs' @("$env:SystemRoot\Logs\CBS\CBS.log")))
    if (@(0, 3010) -notcontains $dism -or $sfc -ne 0) { return New-WpcResult Warning (Get-WpcString 'repair.check') $details }
    $summary = Get-WpcString 'repair.done'
    if ($dism -eq 3010) { $summary += ' ' + (Get-WpcString 'run.reboot') }
    return New-WpcResult Success $summary $details
}

# Only restarts essential services configured as Automatic. Disabled services are never re-enabled.
function Invoke-WpcServices {
    param([switch]$Preview)
    $names = 'EventLog', 'Dhcp', 'Dnscache', 'mpssvc', 'WinDefend', 'wscsvc', 'Schedule', 'Winmgmt',
        'CryptSvc', 'ProfSvc', 'Power', 'LanmanWorkstation'
    $details = @(); $problems = 0; $stopped = 0
    foreach ($name in $names) {
        if (Test-WpcCancel) { break }
        $service = Get-CimInstance Win32_Service -Filter "Name='$name'"
        if (-not $service) { $details += Get-WpcString 'service.missing' @($name); continue }
        if ($service.State -eq 'Running') { continue }
        if ($service.StartMode -ne 'Auto') { $details += Get-WpcString 'service.manual' @($service.DisplayName, $service.StartMode); continue }
        $stopped++
        if ($Preview) { $details += Get-WpcString 'service.wouldStart' @($service.DisplayName); continue }
        try {
            Start-Service -Name $name -ErrorAction Stop
            $details += Get-WpcString 'service.started' @($service.DisplayName)
        }
        catch {
            $problems++
            $details += Get-WpcString 'service.failed' @($service.DisplayName, $_.Exception.Message)
        }
    }
    $status = if ($Preview) { 'Preview' } elseif ($problems -gt 0) { 'Warning' } else { 'Success' }
    return New-WpcResult $status (Get-WpcString 'service.summary' @($stopped, $problems)) $details
}

# Lists installed programs from the registry. Win32_Product is avoided: querying it triggers MSI repairs.
function Invoke-WpcPrograms {
    param([switch]$Preview)
    $keys = 'HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*',
        'HKLM:\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*',
        'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*'
    $programs = @(Get-ItemProperty -Path $keys -ErrorAction SilentlyContinue |
            Where-Object { $_.DisplayName -and $_.SystemComponent -ne 1 -and -not $_.ParentKeyName } |
            Sort-Object DisplayName, DisplayVersion -Unique |
            Sort-Object { [long]$_.EstimatedSize } -Descending)
    $details = @($programs | ForEach-Object {
            $size = if ($_.EstimatedSize) { Format-WpcSize ([double]$_.EstimatedSize * 1KB) } else { '?' }
            '{0,10}  {1} {2}' -f $size, $_.DisplayName, $_.DisplayVersion
        })
    return New-WpcResult Success (Get-WpcString 'programs.summary' @($programs.Count)) $details
}
