# History page. Dot-sourced inside Show-WpcMainWindow.
$ui.ReportsButton.Content = Get-WpcString 'ui.reports'
$ui.SystemRestoreButton.Content = Get-WpcString 'history.systemRestore'
$ui.HistoryNote.Text = Get-WpcString 'history.note'

$showHistory = {
    $ui.HistoryPanel.Children.Clear()
    $entries = @(Get-WpcHistory)
    if ($entries.Count -eq 0) { [void]$ui.HistoryPanel.Children.Add((New-WpcText (Get-WpcString 'history.empty') 14 '#9CA3AF')) }
    foreach ($entry in $entries) {
        $kind = if ($entry.Preview) { Get-WpcString 'history.preview' } else { Get-WpcString 'history.applied' }
        $accent = if ($entry.Preview) { '#3B82F6' } else { '#34D399' }
        $children = @(New-WpcText ('{0:g}  -  {1}' -f $entry.Date, $kind) 15 '#F9FAFB' 'SemiBold')
        $children += @($entry.Results | ForEach-Object { New-WpcText "$($_.Name) : $($_.Summary)" 12 '#D1D5DB' })
        $row = New-Object Windows.Controls.StackPanel
        $row.Orientation = 'Horizontal'
        $row.Margin = '0,8,0,0'
        if ($entry.RestorableFiles -gt 0) {
            $children += New-WpcText (Get-WpcString 'history.kept' @($entry.RestorableFiles, (Format-WpcSize $entry.RestorableBytes))) 12 '#34D399'
            $restore = New-WpcButton (Get-WpcString 'history.restore') $entry.Id '#2563EB'
            $restore.IsEnabled = -not $isAdmin
            $restore.Add_Click({
                    param($source)
                    try {
                        $outcome = Restore-WpcQuarantine -Id $source.Tag
                        $ui.StatusText.Text = Get-WpcString 'history.restored' @($outcome.Restored, $outcome.Kept)
                    }
                    catch { $ui.StatusText.Text = $_.Exception.Message }
                    & $showHistory
                })
            $free = New-WpcButton (Get-WpcString 'history.free') $entry.Id
            $free.IsEnabled = -not $isAdmin
            $free.Add_Click({
                    param($source)
                    if ([Windows.MessageBox]::Show($window, (Get-WpcString 'history.confirmFree'), 'WinProCare', 'YesNo', 'Warning') -ne 'Yes') { return }
                    try {
                        Remove-WpcQuarantine -Id $source.Tag
                        $ui.StatusText.Text = Get-WpcString 'history.freed'
                    }
                    catch { $ui.StatusText.Text = $_.Exception.Message }
                    & $showHistory
                    & $refreshTiles
                })
            [void]$row.Children.Add($restore)
            [void]$row.Children.Add($free)
            if ($isAdmin) { $children += New-WpcText (Get-WpcString 'history.noAdmin') 12 '#FBBF24' }
        }
        elseif (-not $entry.Preview -and $entry.Report) { $children += New-WpcText (Get-WpcString 'history.notReversible') 12 '#9CA3AF' }
        if ($entry.Report -and (Test-Path -LiteralPath $entry.Report)) {
            $report = New-WpcButton (Get-WpcString 'history.report') $entry.Report
            $report.Add_Click({ param($source) Start-Process -FilePath explorer.exe -ArgumentList "`"$($source.Tag)`"" })
            [void]$row.Children.Add($report)
        }
        if ($row.Children.Count -gt 0) { $children += $row }
        [void]$ui.HistoryPanel.Children.Add((New-WpcCard $children $accent))
    }
}

try { Clear-WpcExpiredQuarantine } catch { Write-Verbose "Quarantine purge failed: $_" }
$ui.ReportsButton.Add_Click({
        $folder = Join-Path $env:LOCALAPPDATA 'WinProCare\Reports'
        [void][IO.Directory]::CreateDirectory($folder)
        Start-Process -FilePath explorer.exe -ArgumentList "`"$folder`""
    })
$ui.SystemRestoreButton.Add_Click({ Start-Process (Join-Path $env:SystemRoot 'System32\rstrui.exe') })
$ui.Tabs.Add_SelectionChanged({
        param($source, $change)
        if ($change.OriginalSource -eq $ui.Tabs -and $ui.Tabs.SelectedItem -eq $ui.NavHistory) { & $showHistory }
    })
