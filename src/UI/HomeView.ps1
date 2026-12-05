# Home page: analysis and recommendations. Dot-sourced inside Show-WpcMainWindow.
$ui.AnalyzeButton.Content = Get-WpcString 'ui.analyze'
[Windows.Automation.AutomationProperties]::SetName($ui.AnalyzeButton, $ui.AnalyzeButton.Content)
$ui.HomeStatus.Text = Get-WpcString 'ui.home.intro'

$home1 = @{ Boxes = @(); Button = $null }

$updateSelection = {
    $chosen = @($home1.Boxes | Where-Object { $_.IsChecked })
    $total = ($chosen | ForEach-Object { $_.Tag.Gain } | Measure-Object -Sum).Sum
    $home1.Button.Content = Get-WpcString 'ui.home.clean' @((Format-WpcSize ([double]$total)))
    $home1.Button.IsEnabled = $chosen.Count -gt 0
}

$showAnalysis = {
    param($analysis)
    $ui.HeroImage.Visibility = 'Collapsed'
    $ui.RecoPanel.Children.Clear()
    $catalog = Get-WpcTaskCatalog
    $accents = @{ 3 = '#EF4444'; 2 = '#F59E0B'; 1 = '#3B82F6' }
    $home1.Boxes = @()
    $adminTasks = @($catalog | Where-Object { $_.RequiresAdmin } | ForEach-Object { $_.Id })
    $cleanable = @($analysis.Recommendations | Where-Object { $_.Cleanup -and ($isAdmin -or $adminTasks -notcontains $_.TaskId[0]) })
    $urgent = @($analysis.Recommendations | Where-Object { $_.Severity -eq 3 }).Count
    $possible = ($cleanable | Measure-Object Gain -Sum).Sum
    $head = @(New-WpcText (Get-WpcString 'ui.home.headline' @($urgent, (Format-WpcSize ([double]$possible)))) 20 '#F9FAFB' 'Bold')
    if ($cleanable.Count -gt 0) {
        $home1.Button = New-WpcButton '' $null '#2563EB'
        $home1.Button.HorizontalAlignment = 'Left'
        $home1.Button.Margin = '0,10,0,0'
        $home1.Button.FontWeight = 'Bold'
        [Windows.Automation.AutomationProperties]::SetAutomationId($home1.Button, 'CleanSelectedButton')
        $home1.Button.Add_Click({
                $chosen = @($home1.Boxes | Where-Object { $_.IsChecked } | ForEach-Object { $_.Tag })
                $risks = @($chosen | ForEach-Object { "$($_.Title) : $($_.Risk)" }) -join "`n`n"
                & $runTasks @($chosen | ForEach-Object { $_.TaskId }) $false $risks
            })
        $head += New-WpcText (Get-WpcString 'ui.home.choose') 12 '#9CA3AF'
        $head += $home1.Button
    }
    [void]$ui.RecoPanel.Children.Add((New-WpcCard $head '#2563EB'))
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
        if ($reco.Cleanup -and ($isAdmin -or $adminTasks -notcontains $reco.TaskId[0])) {
            $box = New-Object Windows.Controls.CheckBox
            $box.Content = Get-WpcString 'ui.reco.include'
            $box.Foreground = '#F3F4F6'
            $box.VerticalAlignment = 'Center'
            $box.Margin = '0,0,16,0'
            $box.Tag = $reco
            $box.IsChecked = $reco.Selected
            $box.Add_Click({ & $updateSelection })
            $home1.Boxes += $box
            [void]$row.Children.Add($box)
        }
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
        elseif ($reco.Action -eq 'Startup') {
            $manage = New-WpcButton (Get-WpcString 'ui.reco.manage') $reco '#2563EB'
            $manage.Add_Click({ $apps.Mode = 'Startup'; $apps.Items = @(); $ui.AppsList.Items.Clear(); $ui.Tabs.SelectedItem = $ui.NavApps })
            [void]$row.Children.Add($manage)
        }
        elseif ($reco.Action -eq 'Uri') {
            $open = New-WpcButton (Get-WpcString 'ui.reco.open') $reco.Uri '#2563EB'
            $open.Add_Click({ param($source) Start-Process $source.Tag })
            [void]$row.Children.Add($open)
        }
        if ($row.Children.Count -gt 0) { $children += $row }
        [void]$ui.RecoPanel.Children.Add((New-WpcCard $children $accent))
    }
    if ($home1.Boxes.Count -gt 0) { & $updateSelection }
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
