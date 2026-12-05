# WinProCare core: localisation, logging, safety helpers, task engine and report.

$ErrorActionPreference = 'Stop'
$script:Strings = @{}
$script:Queue = $null
$script:Cancel = $null
$script:Quarantine = $null

function Set-WpcLanguage {
    param([ValidateSet('fr', 'en')][string]$Language = 'en')
    $script:Strings = Import-PowerShellDataFile -Path (Join-Path $PSScriptRoot "lang\$Language.psd1")
}

function Get-WpcString {
    param([Parameter(Mandatory)][string]$Key, [object[]]$Values)
    $text = $script:Strings[$Key]
    if ($null -eq $text) { return $Key }
    # Not "if ($Values)": an array holding a single 0 is false in PowerShell.
    if ($null -ne $Values) { return ($text -f $Values) }
    return $text
}

function Write-WpcLog {
    param([string]$Message, [ValidateSet('Info', 'Warning', 'Error')][string]$Level = 'Info')
    $line = '{0:HH:mm:ss} [{1}] {2}' -f (Get-Date), $Level, $Message
    if ($null -ne $script:Queue) {
        $script:Queue.Enqueue([pscustomobject]@{ Type = 'Log'; Text = $line })
    }
    else {
        Write-Host $line
    }
}

function Test-WpcCancel {
    return ($null -ne $script:Cancel -and [bool]$script:Cancel.Requested)
}

function Test-WpcAdmin {
    $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
    $principal = New-Object Security.Principal.WindowsPrincipal($identity)
    return $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Format-WpcSize {
    param([double]$Bytes)
    if ($Bytes -ge 1GB) { return ('{0:N2} GB' -f ($Bytes / 1GB)) }
    if ($Bytes -ge 1MB) { return ('{0:N1} MB' -f ($Bytes / 1MB)) }
    if ($Bytes -ge 1KB) { return ('{0:N1} KB' -f ($Bytes / 1KB)) }
    return ('{0:N0} B' -f $Bytes)
}

function New-WpcResult {
    param(
        [Parameter(Mandatory)][ValidateSet('Success', 'Warning', 'Failed', 'Skipped', 'Preview')][string]$Status,
        [Parameter(Mandatory)][string]$Summary,
        [string[]]$Details = @()
    )
    [pscustomobject]@{ Id = ''; Name = ''; Status = $Status; Summary = $Summary; Details = @($Details); Seconds = 0 }
}

# Walks a tree without ever following junctions or symbolic links.
function Get-WpcTree {
    param([Parameter(Mandatory)][string]$Root)
    $files = New-Object 'System.Collections.Generic.List[System.IO.FileInfo]'
    $directories = New-Object 'System.Collections.Generic.List[System.IO.DirectoryInfo]'
    $rootInfo = New-Object System.IO.DirectoryInfo($Root)
    if ($rootInfo.Exists -and -not ($rootInfo.Attributes -band [IO.FileAttributes]::ReparsePoint)) {
        $stack = New-Object 'System.Collections.Generic.Stack[System.IO.DirectoryInfo]'
        $stack.Push($rootInfo)
        while ($stack.Count -gt 0 -and -not (Test-WpcCancel)) {
            $current = $stack.Pop()
            try { $entries = @($current.EnumerateFileSystemInfos()) }
            catch { continue } # access denied or vanished
            foreach ($entry in $entries) {
                if ($entry.Attributes -band [IO.FileAttributes]::ReparsePoint) { continue }
                if ($entry -is [System.IO.DirectoryInfo]) {
                    $directories.Add($entry)
                    $stack.Push($entry)
                }
                else { $files.Add($entry) }
            }
        }
    }
    [pscustomobject]@{ Files = $files; Directories = $directories }
}

# Refuses to clean anything that does not look like a temporary folder.
function Test-WpcSafeTempRoot {
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path)) { return $false }
    if (-not [IO.Path]::IsPathRooted($Path)) { return $false }
    $full = [IO.Path]::GetFullPath($Path).TrimEnd('\', '/')
    $parts = @($full -split '[\\/]' | Where-Object { $_ })
    if ($parts.Count -lt 3) { return $false }
    $leaf = $parts[-1]
    if ($leaf -match '^(temp|tmp)$') { return $true }
    # Remote Desktop sessions use ...\Temp\<session number>
    return ($leaf -match '^\d+$' -and $parts[-2] -match '^(temp|tmp)$')
}

# Deletes (or only measures, with -Preview) files older than the cutoff.
function Remove-WpcOldFiles {
    param(
        [Parameter(Mandatory)][string]$Root,
        [datetime]$OlderThan = (Get-Date).AddHours(-24),
        [switch]$Preview,
        [string]$Quarantine # when set, files are moved there instead of being deleted
    )
    $count = 0; $bytes = [long]0; $locked = 0
    $tree = Get-WpcTree -Root $Root
    $manifest = $null
    if ($Quarantine -and -not $Preview) {
        [void][IO.Directory]::CreateDirectory((Join-Path $Quarantine 'files'))
        $manifest = New-Object IO.StreamWriter((Join-Path $Quarantine 'manifest.jsonl'), $true)
        $manifest.AutoFlush = $true
    }
    foreach ($file in $tree.Files) {
        if (Test-WpcCancel) { break }
        if ($file.LastWriteTime -ge $OlderThan -or $file.CreationTime -ge $OlderThan) { continue }
        try {
            $length = $file.Length
            if ($manifest) {
                # Written before the move, so that an interrupted run can still be restored.
                $name = [guid]::NewGuid().ToString('N')
                $manifest.WriteLine((@{ f = $name; p = $file.FullName } | ConvertTo-Json -Compress))
                [IO.File]::Move($file.FullName, (Join-Path $Quarantine "files\$name"))
            }
            elseif (-not $Preview) { [IO.File]::Delete($file.FullName) }
            $count++; $bytes += $length
        }
        catch { $locked++ }
    }
    if ($manifest) { $manifest.Dispose() }
    if (-not $Preview) {
        # Deepest first; Directory.Delete without recursion only removes empty folders.
        foreach ($directory in ($tree.Directories | Sort-Object { $_.FullName.Length } -Descending)) {
            if ($directory.CreationTime -ge $OlderThan) { continue }
            try { [IO.Directory]::Delete($directory.FullName) } catch { Write-Verbose "Kept $($directory.FullName)" }
        }
    }
    [pscustomobject]@{ Count = $count; Bytes = $bytes; Locked = $locked }
}

function Get-WpcTaskCatalog {
    $rows = @(
        # Id, category, admin, modifies the system, selected by default. Order is execution order.
        @('RestorePoint', 'Security', $true, $true, $true),
        @('HealthCheck', 'Diagnostic', $false, $false, $true),
        @('SecurityUpdates', 'Security', $true, $true, $false),
        @('DefenderScan', 'Security', $true, $true, $false),
        @('AppUpdates', 'Security', $false, $true, $false),
        @('SystemRepair', 'Maintenance', $true, $true, $false),
        @('Services', 'Maintenance', $true, $true, $false),
        @('NetworkCheck', 'Maintenance', $false, $true, $false),
        @('CleanTemp', 'Cleanup', $false, $true, $true),
        @('BrowserCache', 'Cleanup', $false, $true, $false),
        @('ErrorReports', 'Cleanup', $true, $true, $false),
        @('RecycleBin', 'Cleanup', $false, $true, $false),
        @('OptimizeDrives', 'Performance', $true, $true, $false),
        @('DiskUsage', 'Diagnostic', $false, $false, $false),
        @('Resources', 'Diagnostic', $false, $false, $false),
        @('StartupApps', 'Diagnostic', $false, $false, $false),
        @('Programs', 'Diagnostic', $false, $false, $false)
    )
    foreach ($row in $rows) {
        [pscustomobject]@{
            Id = $row[0]; Category = $row[1]; RequiresAdmin = $row[2]
            ModifiesSystem = $row[3]; Default = $row[4]; Command = "Invoke-Wpc$($row[0])"
        }
    }
}

function Get-WpcProfile {
    param([Parameter(Mandatory)][ValidateSet('Checkup', 'Cleanup', 'Full', 'None')][string]$Name)
    switch ($Name) {
        'Checkup' { 'HealthCheck', 'DiskUsage', 'Resources', 'StartupApps' }
        'Cleanup' { 'CleanTemp', 'BrowserCache' }
        'Full' { 'RestorePoint', 'HealthCheck', 'SecurityUpdates', 'DefenderScan', 'SystemRepair', 'Services', 'CleanTemp', 'OptimizeDrives' }
    }
}

function Invoke-WpcRun {
    param(
        [Parameter(Mandatory)][string[]]$TaskId,
        [switch]$Preview,
        $Queue,
        $Cancel,
        [string]$ReportDirectory = (Join-Path $env:LOCALAPPDATA 'WinProCare\Reports'),
        [string]$DataDirectory = (Join-Path $env:LOCALAPPDATA 'WinProCare')
    )
    $script:Queue = $Queue
    $script:Cancel = $Cancel
    $selected = @(Get-WpcTaskCatalog | Where-Object { $TaskId -contains $_.Id })
    $isAdmin = Test-WpcAdmin
    $runId = '{0:yyyyMMdd_HHmmss_fff}' -f (Get-Date)
    # Reversible cleanup only without administrator rights (see Restore-WpcQuarantine).
    $script:Quarantine = if ($isAdmin -or $Preview) { $null } else { Join-Path $DataDirectory "Quarantine\$runId" }
    $results = New-Object System.Collections.ArrayList
    $blockChanges = $false
    $index = 0

    foreach ($definition in $selected) {
        $index++
        $name = Get-WpcString "task.$($definition.Id).name"
        if ($null -ne $Queue) {
            $Queue.Enqueue([pscustomobject]@{ Type = 'Progress'; Index = $index; Total = $selected.Count; Text = $name })
        }
        Write-WpcLog $name
        $watch = [Diagnostics.Stopwatch]::StartNew()
        try {
            if (Test-WpcCancel) {
                $result = New-WpcResult Skipped (Get-WpcString 'run.cancelled')
            }
            elseif ($blockChanges -and $definition.ModifiesSystem) {
                $result = New-WpcResult Skipped (Get-WpcString 'run.noRestorePoint')
            }
            elseif ($definition.RequiresAdmin -and -not $isAdmin -and -not ($Preview -and $definition.ModifiesSystem)) {
                $result = New-WpcResult Skipped (Get-WpcString 'run.needAdmin')
            }
            else {
                $result = & $definition.Command -Preview:$Preview | Select-Object -Last 1
            }
        }
        catch {
            $result = New-WpcResult Failed $_.Exception.Message
        }
        $watch.Stop()
        $result.Id = $definition.Id
        $result.Name = $name
        $result.Seconds = [math]::Round($watch.Elapsed.TotalSeconds, 1)
        # Never change the system if the requested safety net could not be created.
        if ($definition.Id -eq 'RestorePoint' -and -not $Preview -and @('Failed', 'Skipped') -contains $result.Status) {
            $blockChanges = $true
        }
        $level = switch ($result.Status) { 'Failed' { 'Error' } 'Warning' { 'Warning' } default { 'Info' } }
        Write-WpcLog "$($result.Status): $($result.Summary)" $level
        [void]$results.Add($result)
    }

    $report = Export-WpcReport -Result $results.ToArray() -Directory $ReportDirectory -Preview:$Preview
    Save-WpcHistory -DataDirectory $DataDirectory -Id $runId -Result $results.ToArray() -ReportPath $report -Preview:$Preview
    $script:Quarantine = $null
    [pscustomobject]@{ Id = $runId; Results = $results.ToArray(); ReportPath = $report }
}

function Export-WpcReport {
    param([object[]]$Result, [Parameter(Mandatory)][string]$Directory, [switch]$Preview)
    [void][IO.Directory]::CreateDirectory($Directory)
    $path = Join-Path $Directory ('WinProCare_{0:yyyyMMdd_HHmmss_fff}.html' -f (Get-Date))
    $encode = { param($text) [System.Net.WebUtility]::HtmlEncode([string]$text) }
    $html = New-Object System.Text.StringBuilder
    [void]$html.AppendLine('<!DOCTYPE html><html><head><meta charset="utf-8"><title>WinProCare</title><style>')
    [void]$html.AppendLine('body{font-family:Segoe UI,sans-serif;max-width:960px;margin:32px auto;padding:0 16px;color:#1f2937}section{border:1px solid #d1d5db;border-radius:8px;padding:12px 16px;margin:12px 0}pre{white-space:pre-wrap;background:#f3f4f6;padding:10px;border-radius:6px}.Success{border-left:6px solid #15803d}.Warning{border-left:6px solid #b45309}.Failed{border-left:6px solid #b91c1c}.Skipped{border-left:6px solid #6b7280}.Preview{border-left:6px solid #1d4ed8}')
    [void]$html.AppendLine('</style></head><body><h1>WinProCare</h1>')
    [void]$html.AppendLine("<p>$(& $encode (Get-Date)) - $(& $encode $env:COMPUTERNAME)</p>")
    if ($Preview) { [void]$html.AppendLine("<p><strong>$(& $encode (Get-WpcString 'report.preview'))</strong></p>") }
    foreach ($item in $Result) {
        [void]$html.AppendLine("<section class=`"$($item.Status)`"><h2>$(& $encode $item.Name)</h2>")
        [void]$html.AppendLine("<p><strong>$($item.Status)</strong> ($($item.Seconds) s) - $(& $encode $item.Summary)</p>")
        if ($item.Details.Count -gt 0) {
            [void]$html.AppendLine("<pre>$(& $encode ($item.Details -join [Environment]::NewLine))</pre>")
        }
        [void]$html.AppendLine('</section>')
    }
    [void]$html.AppendLine('</body></html>')
    [IO.File]::WriteAllText($path, $html.ToString(), (New-Object Text.UTF8Encoding($false)))
    return $path
}

foreach ($file in Get-ChildItem -Path (Join-Path $PSScriptRoot 'Core'), (Join-Path $PSScriptRoot 'Tasks') -Filter '*.ps1') {
    . $file.FullName
}

Set-WpcLanguage -Language 'en'

Export-ModuleMember -Function Set-WpcLanguage, Get-WpcString, Format-WpcSize, New-WpcResult, Get-WpcTree,
    Test-WpcSafeTempRoot, Remove-WpcOldFiles, Test-WpcAdmin, Get-WpcTaskCatalog, Invoke-WpcRun,
    Export-WpcReport, Get-WpcProfile, Measure-WpcProcessDelta, Test-WpcSecurityCategory,
    Invoke-WpcAnalysis, ConvertTo-WpcRecommendation, Get-WpcTreemap, Invoke-WpcDiskScan,
    Get-WpcHistory, Restore-WpcQuarantine, Remove-WpcQuarantine, Clear-WpcExpiredQuarantine,
    Get-WpcInstalledProgram, Split-WpcCommandLine, Start-WpcUninstall, Get-WpcStartupEntry, Set-WpcStartupEntry,
    Find-WpcDuplicate, Test-WpcRecyclable, Move-WpcToRecycleBin, Remove-WpcDuplicateCopy
