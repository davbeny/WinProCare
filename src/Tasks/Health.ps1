# Read-only health report. A check that cannot run is listed as unavailable, never as healthy.
function Invoke-WpcHealthCheck {
    param([switch]$Preview)
    $state = @{ Details = @(); Alerts = 0; Unavailable = 0 }
    $checks = [ordered]@{
        disks   = {
            foreach ($disk in Get-PhysicalDisk) {
                $bad = "$($disk.HealthStatus)" -ne 'Healthy'
                @{ Alert = $bad; Text = '{0}: {1}' -f $disk.FriendlyName, $disk.HealthStatus }
            }
        }
        space   = {
            $drive = New-Object IO.DriveInfo("$env:SystemDrive\")
            $percent = [math]::Round(100 * $drive.AvailableFreeSpace / $drive.TotalSize)
            @{ Alert = ($percent -lt 10); Text = Get-WpcString 'health.free' @((Format-WpcSize $drive.AvailableFreeSpace), $percent) }
        }
        reboot  = {
            $pending = (Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending') -or
                (Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired')
            $key = if ($pending) { 'health.rebootYes' } else { 'health.rebootNo' }
            @{ Alert = $pending; Text = Get-WpcString $key }
        }
        devices = {
            $broken = @(Get-CimInstance Win32_PnPEntity -Filter 'ConfigManagerErrorCode <> 0')
            if ($broken.Count -eq 0) { @{ Alert = $false; Text = Get-WpcString 'health.devicesOk' } }
            foreach ($device in $broken) {
                # Code 22 means the device was disabled on purpose.
                $label = if ($device.Name) { $device.Name } else { $device.DeviceID }
                @{ Alert = ($device.ConfigManagerErrorCode -ne 22); Text = '{0} (code {1})' -f $label, $device.ConfigManagerErrorCode }
            }
        }
        events  = {
            $problems = $null
            $events = @(Get-WinEvent -FilterHashtable @{ LogName = 'System'; Level = 1, 2; StartTime = (Get-Date).AddDays(-7) } -MaxEvents 1000 -ErrorAction SilentlyContinue -ErrorVariable problems)
            if ($events.Count -eq 0 -and $problems -and "$($problems[0].FullyQualifiedErrorId)" -notlike 'NoMatchingEventsFound*') { throw $problems[0] }
            @{ Alert = (@($events | Where-Object { $_.Level -eq 1 }).Count -gt 0); Text = Get-WpcString 'health.events' @($events.Count) }
            foreach ($group in ($events | Group-Object ProviderName | Sort-Object Count -Descending | Select-Object -First 6)) {
                @{ Alert = $false; Text = '  {0} x {1}' -f $group.Count, $group.Name }
            }
        }
        defender = {
            $status = Get-MpComputerStatus
            $key = if ($status.RealTimeProtectionEnabled) { 'health.defenderOn' } else { 'health.defenderOff' }
            # Not an alert by itself: another antivirus may be in charge.
            @{ Alert = $false; Text = Get-WpcString $key }
        }
        battery = {
            if (Get-CimInstance Win32_Battery) {
                $design = (Get-CimInstance -Namespace root\wmi -ClassName BatteryStaticData | Measure-Object DesignedCapacity -Sum).Sum
                $full = (Get-CimInstance -Namespace root\wmi -ClassName BatteryFullChargedCapacity | Measure-Object FullChargedCapacity -Sum).Sum
                if (-not $design -or -not $full) { throw 'No capacity data' }
                $percent = [math]::Round(100 * $full / $design)
                @{ Alert = ($percent -lt 60); Text = Get-WpcString 'health.battery' @($percent) }
            }
        }
    }
    foreach ($name in $checks.Keys) {
        if (Test-WpcCancel) { return New-WpcResult Skipped (Get-WpcString 'run.cancelled') $state.Details }
        $state.Details += Get-WpcString "health.title.$name"
        try {
            foreach ($finding in @(& $checks[$name])) {
                $mark = if ($finding.Alert) { '[!]' } else { '   ' }
                if ($finding.Alert) { $state.Alerts++ }
                $state.Details += "$mark $($finding.Text)"
            }
        }
        catch {
            $state.Unavailable++
            $state.Details += '    ' + (Get-WpcString 'health.unavailable' @($_.Exception.Message))
        }
    }
    $status = if ($state.Alerts -gt 0 -or $state.Unavailable -gt 0) { 'Warning' } else { 'Success' }
    return New-WpcResult $status (Get-WpcString 'health.summary' @($state.Alerts, $state.Unavailable)) $state.Details
}

# Inventory only: enabling or disabling is done in Windows Settings, which keeps it reversible.
function Invoke-WpcStartupApps {
    param([switch]$Preview)
    $entries = @(Get-CimInstance Win32_StartupCommand | Sort-Object Name)
    $details = @($entries | ForEach-Object { '{0}  [{1}]  {2}' -f $_.Name, $_.User, $_.Command })
    return New-WpcResult Success (Get-WpcString 'startup.summary' @($entries.Count)) $details
}

function Invoke-WpcNetworkCheck {
    param([switch]$Preview)
    $details = @(); $problems = 0
    $configs = @(Get-CimInstance Win32_NetworkAdapterConfiguration -Filter 'IPEnabled = TRUE')
    foreach ($config in $configs) {
        $details += '{0}: {1}' -f $config.Description, ($config.IPAddress -join ', ')
    }
    try {
        [void][System.Net.Dns]::GetHostEntry('www.microsoft.com')
        $details += Get-WpcString 'network.dnsOk'
    }
    catch {
        $problems++
        $details += Get-WpcString 'network.dnsFail' @($_.Exception.Message)
    }
    if (-not $Preview) {
        $code = Invoke-WpcNativeTool 'ipconfig.exe' @('/flushdns')
        if ($code -ne 0) { $problems++ }
        $details += Get-WpcString 'network.flush' @($code)
    }
    $status = if ($problems -gt 0) { 'Warning' } elseif ($Preview) { 'Preview' } else { 'Success' }
    return New-WpcResult $status (Get-WpcString 'network.summary' @($configs.Count, $problems)) $details
}
