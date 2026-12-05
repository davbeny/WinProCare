# Applications page: installed programs and startup entries. Dot-sourced inside Show-WpcMainWindow.
$apps = @{ Mode = 'Programs'; Items = @() }
$ui.ProgramsButton.Content = Get-WpcString 'ui.apps.programs'
$ui.StartupButton.Content = Get-WpcString 'ui.apps.startup'
$ui.AppsButton.Content = Get-WpcString 'ui.apps.settings'
[Windows.Automation.AutomationProperties]::SetName($ui.SearchBox, (Get-WpcString 'ui.apps.search'))
$ui.SearchHint.Text = Get-WpcString 'ui.apps.search'

$newRow = {
    param([string]$Title, [string]$Detail, $Action)
    $row = New-Object Windows.Controls.DockPanel
    $row.Margin = '4,4,8,4'
    if ($Action) {
        [Windows.Controls.DockPanel]::SetDock($Action, 'Right')
        $Action.VerticalAlignment = 'Center'
        [void]$row.Children.Add($Action)
    }
    $text = New-Object Windows.Controls.StackPanel
    [void]$text.Children.Add((New-WpcText $Title 14 '#F9FAFB' 'SemiBold'))
    $sub = New-WpcText $Detail 12 '#9CA3AF'
    $sub.TextWrapping = 'NoWrap'
    $sub.TextTrimming = 'CharacterEllipsis'
    [void]$text.Children.Add($sub)
    [void]$row.Children.Add($text)
    return $row
}

$showApps = {
    $ui.AppsList.Items.Clear()
    $filter = $ui.SearchBox.Text.Trim()
    $ui.ProgramsButton.Background = if ($apps.Mode -eq 'Programs') { '#2563EB' } else { '#262B38' }
    $ui.StartupButton.Background = if ($apps.Mode -eq 'Startup') { '#2563EB' } else { '#262B38' }
    $shown = @($apps.Items | Where-Object { -not $filter -or $_.Name.IndexOf($filter, [StringComparison]::CurrentCultureIgnoreCase) -ge 0 })
    foreach ($item in $shown) {
        if ($apps.Mode -eq 'Programs') {
            $size = if ($item.SizeBytes) { Format-WpcSize $item.SizeBytes } else { Get-WpcString 'ui.apps.unknownSize' }
            $button = New-WpcButton (Get-WpcString 'ui.apps.uninstall') $item
            $button.Add_Click({
                    param($source)
                    $program = $source.Tag
                    if ([Windows.MessageBox]::Show($window, (Get-WpcString 'ui.apps.confirm' @($program.Name)), 'WinProCare', 'YesNo', 'Warning') -ne 'Yes') { return }
                    try {
                        if (Start-WpcUninstall -Program $program) { $ui.StatusText.Text = Get-WpcString 'ui.apps.started' @($program.Name) }
                        else { Start-Process 'ms-settings:appsfeatures' }
                    }
                    catch { $ui.StatusText.Text = $_.Exception.Message }
                })
            [void]$ui.AppsList.Items.Add((& $newRow "$($item.Name)  $($item.Version)" "$size  -  $($item.Publisher)" $button))
        }
        else {
            $key = if ($item.Enabled) { 'ui.apps.disable' } else { 'ui.apps.enable' }
            $button = New-WpcButton (Get-WpcString $key) $item
            if (-not $item.Enabled) { $button.Background = '#2563EB' }
            if ($item.Machine -and -not $isAdmin) {
                $button.IsEnabled = $false
                $button.Content = Get-WpcString 'ui.adminTag'
            }
            $button.Add_Click({
                    param($source)
                    try {
                        Set-WpcStartupEntry -Entry $source.Tag -Enabled (-not $source.Tag.Enabled)
                        & $loadApps 'Startup'
                    }
                    catch { $ui.StatusText.Text = $_.Exception.Message }
                })
            $state = Get-WpcString $(if ($item.Enabled) { 'ui.apps.on' } else { 'ui.apps.off' })
            [void]$ui.AppsList.Items.Add((& $newRow "$($item.Name)  -  $state" $item.Command $button))
        }
    }
    $key = if ($apps.Mode -eq 'Programs') { 'ui.apps.programsInfo' } else { 'ui.apps.startupInfo' }
    $ui.AppsInfo.Text = Get-WpcString $key @($shown.Count)
}

$loadApps = {
    param([string]$Mode)
    $apps.Mode = $Mode
    try {
        $apps.Items = if ($Mode -eq 'Programs') { @(Get-WpcInstalledProgram) } else { @(Get-WpcStartupEntry | Sort-Object Name) }
    }
    catch { $apps.Items = @(); $ui.StatusText.Text = $_.Exception.Message }
    & $showApps
}

$ui.ProgramsButton.Add_Click({ & $loadApps 'Programs' })
$ui.StartupButton.Add_Click({ & $loadApps 'Startup' })
$ui.AppsButton.Add_Click({ Start-Process $(if ($apps.Mode -eq 'Startup') { 'ms-settings:startupapps' } else { 'ms-settings:appsfeatures' }) })
$ui.SearchBox.Add_TextChanged({
        $ui.SearchHint.Visibility = if ($ui.SearchBox.Text) { 'Collapsed' } else { 'Visible' }
        & $showApps
    })
$ui.Tabs.Add_SelectionChanged({
        param($source, $change)
        # Rows inside the list also raise this event: only react to the tabs themselves.
        if ($change.OriginalSource -eq $ui.Tabs -and $ui.Tabs.SelectedItem -eq $ui.NavApps -and $ui.AppsList.Items.Count -eq 0) { & $loadApps $apps.Mode }
    })
