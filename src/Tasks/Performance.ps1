function Invoke-WpcOptimizeDrives {
    param([switch]$Preview)
    if ($Preview) { return New-WpcResult Preview (Get-WpcString 'drive.preview') }
    $volumes = @(Get-Volume | Where-Object { $_.DriveType -eq 'Fixed' -and $_.DriveLetter -and @('NTFS', 'ReFS') -contains $_.FileSystem })
    $details = @(); $problems = 0
    foreach ($volume in $volumes) {
        if (Test-WpcCancel) { break }
        try {
            # Without an explicit operation, Windows picks TRIM for SSDs and defragmentation for hard disks.
            Optimize-Volume -DriveLetter $volume.DriveLetter -ErrorAction Stop
            $details += Get-WpcString 'drive.ok' @($volume.DriveLetter)
        }
        catch {
            $problems++
            $details += Get-WpcString 'drive.failed' @($volume.DriveLetter, $_.Exception.Message)
        }
    }
    $status = if ($problems -gt 0) { 'Warning' } else { 'Success' }
    return New-WpcResult $status (Get-WpcString 'drive.summary' @($volumes.Count, $problems)) $details
}

# Read-only, single pass over the system drive. Nothing is ever deleted from here.
function Invoke-WpcDiskUsage {
    param([switch]$Preview, [string]$Root = "$env:SystemDrive\", [int]$Top = 15)
    $tree = Get-WpcTree -Root $Root
    if (Test-WpcCancel) { return New-WpcResult Skipped (Get-WpcString 'run.cancelled') }
    $sizes = @{}
    foreach ($file in $tree.Files) { $sizes[$file.DirectoryName] += $file.Length }
    # Children have longer paths than parents, so one descending pass accumulates totals.
    foreach ($directory in ($tree.Directories | Sort-Object { $_.FullName.Length } -Descending)) {
        $sizes[$directory.Parent.FullName] += $sizes[$directory.FullName]
    }
    $folders = $tree.Directories | ForEach-Object { [pscustomobject]@{ Path = $_.FullName; Bytes = [long]$sizes[$_.FullName] } } |
        Sort-Object Bytes -Descending | Select-Object -First $Top
    $files = $tree.Files | Sort-Object Length -Descending | Select-Object -First $Top
    $details = @(Get-WpcString 'disk.folders')
    $details += @($folders | ForEach-Object { '{0,10}  {1}' -f (Format-WpcSize $_.Bytes), $_.Path })
    $details += ''
    $details += Get-WpcString 'disk.files'
    $details += @($files | ForEach-Object { '{0,10}  {1}' -f (Format-WpcSize $_.Length), $_.FullName })
    $drive = New-Object IO.DriveInfo($Root)
    $summary = Get-WpcString 'disk.summary' @((Format-WpcSize $drive.AvailableFreeSpace), (Format-WpcSize $drive.TotalSize))
    return New-WpcResult Success $summary $details
}

function Measure-WpcProcessDelta {
    param([object[]]$Before, [object[]]$After, [double]$Seconds, [int]$Processors)
    $index = @{}
    foreach ($process in $Before) { $index["$($process.ProcessId)|$($process.CreationDate)"] = $process }
    foreach ($process in $After) {
        $old = $index["$($process.ProcessId)|$($process.CreationDate)"]
        if (-not $old -or $process.ProcessId -eq 0) { continue }
        # CPU times are expressed in units of 100 nanoseconds.
        $cpu = (($process.KernelModeTime + $process.UserModeTime) - ($old.KernelModeTime + $old.UserModeTime)) / 1e7
        $io = ($process.ReadTransferCount + $process.WriteTransferCount) - ($old.ReadTransferCount + $old.WriteTransferCount)
        [pscustomobject]@{
            Name = $process.Name; Id = $process.ProcessId
            CpuPercent = [math]::Round(100 * $cpu / ($Seconds * $Processors), 1)
            MemoryBytes = [double]$process.WorkingSetSize
            IoBytesPerSecond = [double]$io / $Seconds
        }
    }
}

function Invoke-WpcResources {
    param([switch]$Preview, [int]$Seconds = 20)
    $watch = [Diagnostics.Stopwatch]::StartNew()
    $before = @(Get-CimInstance Win32_Process)
    while ($watch.Elapsed.TotalSeconds -lt $Seconds) {
        if (Test-WpcCancel) { return New-WpcResult Skipped (Get-WpcString 'run.cancelled') }
        Start-Sleep -Milliseconds 250
    }
    $after = @(Get-CimInstance Win32_Process)
    $data = @(Measure-WpcProcessDelta -Before $before -After $after -Seconds $watch.Elapsed.TotalSeconds -Processors ([Environment]::ProcessorCount))
    $details = @()
    foreach ($metric in 'CpuPercent', 'MemoryBytes', 'IoBytesPerSecond') {
        $details += Get-WpcString "resource.$metric"
        $details += @($data | Sort-Object $metric -Descending | Select-Object -First 8 | ForEach-Object {
                '{0,6}%  {1,10}  {2,10}/s  {3} ({4})' -f $_.CpuPercent, (Format-WpcSize $_.MemoryBytes), (Format-WpcSize $_.IoBytesPerSecond), $_.Name, $_.Id
            })
        $details += ''
    }
    return New-WpcResult Success (Get-WpcString 'resource.summary' @($data.Count, $Seconds)) $details
}
