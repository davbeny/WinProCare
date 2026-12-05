# Home page: analysis and recommendations. Dot-sourced inside Show-WpcMainWindow.
$ui.AnalyzeButton.Content = Get-WpcString 'ui.analyze'
[Windows.Automation.AutomationProperties]::SetName($ui.AnalyzeButton, $ui.AnalyzeButton.Content)
$ui.HomeStatus.Text = Get-WpcString 'ui.home.intro'

$showAnalysis = {
    param($analysis)
    $ui.HeroImage.Visibility = 'Collapsed'
    $ui.RecoPanel.Children.Clear()
    $catalog = Get-WpcTaskCatalog
    $accents = @{ 3 = '#EF4444'; 2 = '#F59E0B'; 1 = '#3B82F6' }
    foreach ($reco in $analysis.Recommendations) {
        $accent = $accents[[int]$reco.Severity]
        $children = @(
            (New-WpcText (Get-WpcString "ui.sev.$($reco.Severity)") 11 $accent 'Bold'),
            (New-WpcText $reco.Title 17 '#F9FAFB' 'SemiBold'),
            (New-WpcText $reco.Why 13 '#D1D5DB')
        )
        if ($reco.Gain -gt 0) { $children += New-WpcText (Get-WpcString 'ui.reco.gain' @((Format-WpcSize $reco.Gain))) 13 '#34D399' 'SemiBold' }
        $children += New-WpcText (Get-WpcString 'ui.reco.risk' @($reco.Risk)) 12 '#9CA3AF'
        $row = New-Object Windows.Controls.StackPanel
        $row.Orientation = 'Horizontal'
        $row.Margin = '0,8,0,0'
        if ($reco.Action -eq 'Tasks') {
            $look = New-WpcButton (Get-WpcString 'ui.reco.preview') $reco
            $look.Add_Click({ param($source) & $runTasks $source.Tag.TaskId $true '' })
            [void]$row.Children.Add($look)
            $needsAdmin = -not $isAdmin -and @($catalog | Where-Object { $reco.TaskId -contains $_.Id -and $_.RequiresAdmin }).Count -gt 0
            if ($needsAdmin) {
                $apply = New-WpcButton (Get-WpcString 'ui.elevate') $reco '#92400E'
                $apply.Add_Click({ & $elevate })
            }
            else {
                $apply = New-WpcButton (Get-WpcString 'ui.reco.apply') $reco '#2563EB'
                $apply.Add_Click({ param($source) & $runTasks $source.Tag.TaskId $false (Get-WpcString 'ui.reco.risk' @($source.Tag.Risk)) })
            }
            [void]$row.Children.Add($apply)
        }
        elseif ($reco.Action -eq 'Disk') {
            $go = New-WpcButton (Get-WpcString 'ui.reco.disk') $reco '#2563EB'
            $go.Add_Click({ $ui.Tabs.SelectedItem = $ui.NavDisk; & $startScan })
            [void]$row.Children.Add($go)
        }
        elseif ($reco.Action -eq 'Uri') {
            $open = New-WpcButton (Get-WpcString 'ui.reco.open') $reco.Uri '#2563EB'
            $open.Add_Click({ param($source) Start-Process $source.Tag })
            [void]$row.Children.Add($open)
        }
        if ($row.Children.Count -gt 0) { $children += $row }
        [void]$ui.RecoPanel.Children.Add((New-WpcCard $children $accent))
    }
    if ($analysis.Recommendations.Count -eq 0) {
        [void]$ui.RecoPanel.Children.Add((New-WpcCard @(New-WpcText (Get-WpcString 'ui.home.nothing') 16) '#34D399'))
    }
    if ($analysis.Others -gt 0) { [void]$ui.RecoPanel.Children.Add((New-WpcText (Get-WpcString 'ui.home.others' @($analysis.Others)) 12 '#9CA3AF')) }
    if ($analysis.Unavailable.Count -gt 0) {
        $lines = @(New-WpcText (Get-WpcString 'ui.home.unavailable') 13 '#FBBF24' 'SemiBold')
        $lines += @($analysis.Unavailable | ForEach-Object { New-WpcText $_ 12 '#9CA3AF' })
        [void]$ui.RecoPanel.Children.Add((New-WpcCard $lines '#6B7280'))
    }
    $text = Get-WpcString 'ui.home.done' @($analysis.Checked, $analysis.Total)
    if ($analysis.Cancelled) { $text = Get-WpcString 'ui.home.cancelled' }
    $ui.HomeStatus.Text = $text
    $ui.StatusText.Text = $text
}

$ui.AnalyzeButton.Add_Click({
        $ui.RecoPanel.Children.Clear()
        $ui.HeroImage.Visibility = 'Visible'
        $body = 'param($a, $queue, $cancel) Invoke-WpcAnalysis -Queue $queue -Cancel $cancel'
        & $startWork $body @{} { param($analysis) & $showAnalysis $analysis }
    })
