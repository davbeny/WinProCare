# "Analyze my PC": read-only measurements turned into a short list of plain recommendations.

function Get-WpcAnalysisChecks {
    [ordered]@{
        disks    = { @(Get-PhysicalDisk | Where-Object { "$($_.HealthStatus)" -ne 'Healthy' } | ForEach-Object { $_.FriendlyName }) -join ', ' }
        space    = {
            $drive = New-Object IO.DriveInfo("$env:SystemDrive\")
            @{ Free = $drive.AvailableFreeSpace; Total = $drive.TotalSize }
        }
        reboot   = {
            (Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending') -or
            (Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired')
        }
        defender = { [bool](Get-MpComputerStatus -ErrorAction Stop).RealTimeProtectionEnabled }
        temp     = {
            $roots = @($env:TEMP)
            if (Test-WpcAdmin) { $roots += Join-Path $env:SystemRoot 'Temp' }
            $bytes = [long]0
            foreach ($root in ($roots | Select-Object -Unique)) {
                if (Test-WpcSafeTempRoot $root) { $bytes += (Remove-WpcOldFiles -Root $root -Preview).Bytes }
            }
            $bytes
        }
        browser  = { Get-WpcBrowserCacheSize }
        bin      = {
            $items = @((New-Object -ComObject Shell.Application).Namespace(10).Items())
            @{ Count = $items.Count; Bytes = [long](($items | ForEach-Object { [long]$_.Size } | Measure-Object -Sum).Sum) }
        }
        reports  = {
            if (-not (Test-WpcAdmin)) { throw (Get-WpcString 'run.needAdmin') }
            $bytes = [long]0
            foreach ($folder in 'ReportArchive', 'ReportQueue') {
                $bytes += (Remove-WpcOldFiles -Root (Join-Path $env:ProgramData "Microsoft\Windows\WER\$folder") -OlderThan (Get-Date).AddDays(-7) -Preview).Bytes
            }
            $bytes
        }
        startup  = { @(Get-CimInstance Win32_StartupCommand -ErrorAction Stop).Count }
        updates  = { Get-WpcPendingUpdateCount }
    }
}

# Windows Update can take a very long time to answer: give up after a while and say so.
function Get-WpcPendingUpdateCount {
    param([int]$TimeoutSeconds = 90)
    $worker = [powershell]::Create()
    [void]$worker.AddScript({
            param($ModulePath)
            $ErrorActionPreference = 'Stop'
            Import-Module $ModulePath
            $session = New-Object -ComObject Microsoft.Update.Session
            $search = $session.CreateUpdateSearcher().Search("IsInstalled=0 and IsHidden=0 and Type='Software'")
            $count = 0
            foreach ($update in $search.Updates) {
                $categories = @(foreach ($category in $update.Categories) { $category.CategoryID })
                if (Test-WpcSecurityCategory $categories) { $count++ }
            }
            $count
        }).AddArgument((Join-Path (Split-Path $PSScriptRoot -Parent) 'WinProCare.psm1'))
    $handle = $worker.BeginInvoke()
    $watch = [Diagnostics.Stopwatch]::StartNew()
    while (-not $handle.IsCompleted) {
        if ((Test-WpcCancel) -or $watch.Elapsed.TotalSeconds -gt $TimeoutSeconds) {
            [void]$worker.BeginStop($null, $null) # never wait for a stuck search
            throw (Get-WpcString 'analysis.updatesSlow')
        }
        Start-Sleep -Milliseconds 250
    }
    try { return [int]($worker.EndInvoke($handle) | Select-Object -Last 1) }
    finally { $worker.Dispose() }
}

function New-WpcRecommendation {
    param([string]$Id, [int]$Severity, [object[]]$Values, [long]$Gain = 0, [string]$Action = 'None', [string[]]$TaskId = @(), [string]$Uri = '',
        [switch]$Cleanup, [switch]$Selected)
    [pscustomobject]@{
        Id = $Id; Severity = $Severity; Gain = $Gain; Action = $Action; TaskId = @($TaskId); Uri = $Uri
        # Cleanup entries can be applied together. Only low-risk ones are ticked in advance.
        Cleanup = [bool]$Cleanup; Selected = [bool]$Selected
        Title = Get-WpcString "reco.$Id.title" $Values
        Why = Get-WpcString "reco.$Id.why" $Values
        Risk = Get-WpcString "reco.$Id.risk"
    }
}

# Pure function: facts in, recommendations out. A missing fact never produces nor hides a verdict.
function ConvertTo-WpcRecommendation {
    param([Parameter(Mandatory)][hashtable]$Facts)
    $list = @()
    if ($Facts['disks']) { $list += New-WpcRecommendation 'disks' 3 @($Facts.disks) }
    if ($Facts['space']) {
        $percent = [math]::Floor(100 * $Facts.space.Free / $Facts.space.Total)
        if ($percent -lt 20) {
            $severity = if ($percent -lt 10) { 3 } else { 2 }
            $list += New-WpcRecommendation 'space' $severity @((Format-WpcSize $Facts.space.Free), $percent) -Action 'Disk'
        }
    }
    if ($Facts['updates'] -gt 0) { $list += New-WpcRecommendation 'updates' 3 @($Facts.updates) -Action 'Tasks' -TaskId 'SecurityUpdates' }
    if ($Facts.ContainsKey('defender') -and $Facts.defender -eq $false) { $list += New-WpcRecommendation 'defender' 2 @() -Action 'Uri' -Uri 'windowsdefender:' }
    if ($Facts['reboot']) { $list += New-WpcRecommendation 'reboot' 2 @() }
    if ($Facts['temp'] -ge 200MB) { $list += New-WpcRecommendation 'temp' 2 @((Format-WpcSize $Facts.temp)) -Gain $Facts.temp -Action 'Tasks' -TaskId 'CleanTemp' -Cleanup -Selected }
    if ($Facts['browser'] -ge 500MB) { $list += New-WpcRecommendation 'browser' 1 @((Format-WpcSize $Facts.browser)) -Gain $Facts.browser -Action 'Tasks' -TaskId 'BrowserCache' -Cleanup -Selected }
    if ($Facts['bin'] -and $Facts.bin.Bytes -ge 200MB) { $list += New-WpcRecommendation 'bin' 1 @($Facts.bin.Count, (Format-WpcSize $Facts.bin.Bytes)) -Gain $Facts.bin.Bytes -Action 'Tasks' -TaskId 'RecycleBin' -Cleanup }
    if ($Facts['reports'] -ge 100MB) { $list += New-WpcRecommendation 'reports' 1 @((Format-WpcSize $Facts.reports)) -Gain $Facts.reports -Action 'Tasks' -TaskId 'ErrorReports' -Cleanup }
    if ($Facts['startup'] -ge 10) { $list += New-WpcRecommendation 'startup' 1 @($Facts.startup) -Action 'Startup' }
    $list | Sort-Object @{ Expression = 'Severity'; Descending = $true }, @{ Expression = 'Gain'; Descending = $true }
}

function Invoke-WpcAnalysis {
    param($Queue, $Cancel, $Checks)
    $script:Queue = $Queue
    $script:Cancel = $Cancel
    if (-not $Checks) { $Checks = Get-WpcAnalysisChecks }
    $facts = @{}; $unavailable = @(); $index = 0
    foreach ($name in $Checks.Keys) {
        if (Test-WpcCancel) { break }
        $index++
        $title = Get-WpcString "analysis.$name"
        if ($null -ne $Queue) { $Queue.Enqueue([pscustomobject]@{ Type = 'Progress'; Index = $index; Total = $Checks.Count; Text = $title }) }
        Write-WpcLog $title
        try { $facts[$name] = & $Checks[$name] | Select-Object -Last 1 }
        catch { $unavailable += '{0} : {1}' -f $title, $_.Exception.Message }
    }
    $all = @(ConvertTo-WpcRecommendation -Facts $facts)
    [pscustomobject]@{
        Recommendations = @($all | Select-Object -First 5)
        Others = [math]::Max(0, $all.Count - 5)
        Checked = $facts.Count
        Total = $Checks.Count
        Unavailable = @($unavailable)
        Cancelled = Test-WpcCancel
    }
}
