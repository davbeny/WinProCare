function Invoke-WpcRestorePoint {
    param([switch]$Preview)
    if ($Preview) { return New-WpcResult Preview (Get-WpcString 'restore.preview') }

    $before = @(Get-ComputerRestorePoint -ErrorAction SilentlyContinue)
    $lastBefore = ($before | Measure-Object -Property SequenceNumber -Maximum).Maximum
    Checkpoint-Computer -Description ('WinProCare {0:yyyy-MM-dd HH:mm}' -f (Get-Date)) -RestorePointType MODIFY_SETTINGS -WarningAction SilentlyContinue -ErrorAction Stop
    $after = @(Get-ComputerRestorePoint -ErrorAction SilentlyContinue)
    $newest = $after | Sort-Object SequenceNumber | Select-Object -Last 1

    if ($newest -and $newest.SequenceNumber -gt $lastBefore) {
        return New-WpcResult Success (Get-WpcString 'restore.created')
    }
    # Windows silently skips creation if a point is less than 24 hours old.
    if ($newest) {
        $created = [Management.ManagementDateTimeConverter]::ToDateTime($newest.CreationTime)
        if ($created -gt (Get-Date).AddHours(-24)) {
            return New-WpcResult Warning (Get-WpcString 'restore.recent' @($created))
        }
    }
    return New-WpcResult Failed (Get-WpcString 'restore.failed')
}

function Test-WpcSecurityCategory {
    param([string[]]$CategoryId)
    $wanted = @(
        '0fa1201d-4330-4fa8-8ae9-b877473b6441', # Security Updates
        'e6cf1350-c01b-414d-a61f-263d14d133b4', # Critical Updates
        'e0789628-ce08-4437-be74-2495b842f43b'  # Definition Updates
    )
    foreach ($id in $CategoryId) { if ($wanted -contains $id) { return $true } }
    return $false
}

# Uses the Windows Update Agent built into Windows: no third-party module, no forced reboot.
function Invoke-WpcSecurityUpdates {
    param([switch]$Preview)
    $session = New-Object -ComObject Microsoft.Update.Session
    $search = $session.CreateUpdateSearcher().Search("IsInstalled=0 and IsHidden=0 and Type='Software'")
    $found = @()
    foreach ($update in $search.Updates) {
        $categories = @(foreach ($category in $update.Categories) { $category.CategoryID })
        if (Test-WpcSecurityCategory $categories) { $found += $update }
    }
    if ($found.Count -eq 0) { return New-WpcResult Success (Get-WpcString 'update.none') }
    $titles = @($found | ForEach-Object { $_.Title })
    if ($Preview) { return New-WpcResult Preview (Get-WpcString 'update.found' @($found.Count)) $titles }

    # Updates needing a licence acceptance or user input are left to Windows Update.
    $eligible = @($found | Where-Object { $_.EulaAccepted -and -not $_.InstallationBehavior.CanRequestUserInput })
    $manual = @($found | Where-Object { $eligible -notcontains $_ } | ForEach-Object { Get-WpcString 'update.manual' @($_.Title) })
    if ($eligible.Count -eq 0) { return New-WpcResult Warning (Get-WpcString 'update.manualOnly') $manual }

    $batch = New-Object -ComObject Microsoft.Update.UpdateColl
    foreach ($update in $eligible) { [void]$batch.Add($update) }
    $downloader = $session.CreateUpdateDownloader()
    $downloader.Updates = $batch
    [void]$downloader.Download()

    if (Test-WpcCancel) { return New-WpcResult Skipped (Get-WpcString 'run.cancelled') }

    $ready = New-Object -ComObject Microsoft.Update.UpdateColl
    foreach ($update in $eligible) { if ($update.IsDownloaded) { [void]$ready.Add($update) } }
    if ($ready.Count -eq 0) { return New-WpcResult Failed (Get-WpcString 'update.downloadFailed') $titles }

    $installer = $session.CreateUpdateInstaller()
    $installer.Updates = $ready
    $outcome = $installer.Install()
    $details = @(for ($i = 0; $i -lt $ready.Count; $i++) {
            '{0} (code {1})' -f $ready.Item($i).Title, $outcome.GetUpdateResult($i).ResultCode
        }) + $manual
    $status = 'Success'
    if ($outcome.ResultCode -ne 2 -or $ready.Count -lt $found.Count) { $status = 'Warning' }
    if ($outcome.ResultCode -ge 4) { $status = 'Failed' }
    $summary = Get-WpcString 'update.done' @($ready.Count, $found.Count)
    if ($outcome.RebootRequired) { $summary += ' ' + (Get-WpcString 'run.reboot') }
    return New-WpcResult $status $summary $details
}

function Invoke-WpcDefenderScan {
    param([switch]$Preview)
    if ($Preview) { return New-WpcResult Preview (Get-WpcString 'defender.preview') }
    $state = Get-MpComputerStatus -ErrorAction SilentlyContinue
    if (-not $state -or -not $state.AntivirusEnabled) { return New-WpcResult Skipped (Get-WpcString 'defender.inactive') }

    $notes = @()
    try { Update-MpSignature -ErrorAction Stop }
    catch { $notes += Get-WpcString 'defender.signature' @($_.Exception.Message) }

    $start = Get-Date
    Start-MpScan -ScanType QuickScan -ErrorAction Stop
    $threats = @(Get-MpThreatDetection -ErrorAction SilentlyContinue | Where-Object { $_.InitialDetectionTime -ge $start })
    if ($threats.Count -gt 0) {
        $notes += @($threats | ForEach-Object { $_.Resources -join ', ' })
        return New-WpcResult Warning (Get-WpcString 'defender.threats' @($threats.Count)) $notes
    }
    $status = if ($notes.Count -gt 0) { 'Warning' } else { 'Success' }
    return New-WpcResult $status (Get-WpcString 'defender.clean') $notes
}
