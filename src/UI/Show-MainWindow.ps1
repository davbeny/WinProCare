function Show-WpcMainWindow {
    param([string]$Root, [string]$ScriptPath, [string]$Language)
    Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase

    [xml]$xaml = Get-Content -LiteralPath (Join-Path $Root 'src\UI\MainWindow.xaml') -Raw -Encoding UTF8
    $window = [Windows.Markup.XamlReader]::Load((New-Object System.Xml.XmlNodeReader $xaml))
    $ui = @{}
    foreach ($name in 'ElevateButton', 'SubtitleText', 'TaskPanel', 'LogBox', 'StatusText', 'Progress', 'PreviewCheck', 'AppsButton', 'ReportButton', 'CancelButton', 'RunButton', 'HeroImage', 'StartupButton', 'HistoryButton', 'DiskTitle', 'DiskValue', 'DiskBar', 'MemoryTitle', 'MemoryValue', 'MemoryBar', 'UptimeTitle', 'UptimeValue', 'CountText', 'ProfilePanel', 'ProfileTitle') {
        $ui[$name] = $window.FindName($name)
    }
    $icon = Join-Path $Root 'assets\wincare.ico'
    if (Test-Path -LiteralPath $icon) { $window.Icon = [Windows.Media.Imaging.BitmapFrame]::Create([Uri]$icon) }

    $loadImage = {
        param([string]$FileName)
        $path = Join-Path $Root "assets\$FileName"
        if (-not (Test-Path -LiteralPath $path)) { return $null }
        # An .ico holds several sizes: keep the largest one.
        $decoder = [Windows.Media.Imaging.BitmapDecoder]::Create([Uri]$path, 'None', 'OnLoad')
        $decoder.Frames | Sort-Object PixelWidth -Descending | Select-Object -First 1
    }
    $ui.HeroImage.Source = & $loadImage 'hero2.png'
    $categoryIcons = @{ Diagnostic = 'wincare.ico'; Security = 'shield.ico'; Performance = 'perf.ico'; Maintenance = 'handy.ico'; Cleanup = 'cleani.ico' }

    $isAdmin = Test-WpcAdmin
    $ui.SubtitleText.Text = Get-WpcString $(if ($isAdmin) { 'ui.admin' } else { 'ui.standard' })
    $ui.ElevateButton.Content = Get-WpcString 'ui.elevate'
    $ui.ElevateButton.Visibility = if ($isAdmin) { 'Collapsed' } else { 'Visible' }
    $ui.PreviewCheck.Content = Get-WpcString 'ui.preview'
    $ui.AppsButton.Content = Get-WpcString 'ui.apps'
    $ui.ReportButton.Content = Get-WpcString 'ui.report'
    $ui.CancelButton.Content = Get-WpcString 'ui.cancel'
    $ui.RunButton.Content = Get-WpcString 'ui.run'
    $ui.StatusText.Text = Get-WpcString 'ui.ready'

    $checks = [ordered]@{}
    foreach ($group in (Get-WpcTaskCatalog | Group-Object Category)) {
        $header = New-Object Windows.Controls.TextBlock
        $header.Text = Get-WpcString "category.$($group.Name)"
        $header.FontSize = 15
        $header.FontWeight = 'Bold'
        $header.Foreground = '#60A5FA'
        $header.VerticalAlignment = 'Center'
        $icon = New-Object Windows.Controls.Image
        $icon.Source = & $loadImage $categoryIcons[$group.Name]
        $icon.Width = 28
        $icon.Height = 28
        $icon.Margin = '0,0,8,0'
        $row = New-Object Windows.Controls.StackPanel
        $row.Orientation = 'Horizontal'
        $row.Margin = '0,10,0,4'
        [void]$row.Children.Add($icon)
        [void]$row.Children.Add($header)
        [void]$ui.TaskPanel.Children.Add($row)
        foreach ($definition in $group.Group) {
            $box = New-Object Windows.Controls.CheckBox
            $box.Style = $window.FindResource('Card')
            $tag = Get-WpcString $(if ($definition.ModifiesSystem) { 'ui.tag.changes' } else { 'ui.tag.readonly' })
            if ($definition.RequiresAdmin) { $tag += " - $(Get-WpcString 'ui.adminTag')" }
            $content = New-Object Windows.Controls.StackPanel
            $lines = @(
                @{ Text = Get-WpcString "task.$($definition.Id).name"; Size = 14; Color = '#F9FAFB'; Weight = 'SemiBold' },
                @{ Text = Get-WpcString "task.$($definition.Id).desc"; Size = 12; Color = '#9CA3AF'; Weight = 'Normal' },
                @{ Text = $tag; Size = 11; Color = $(if ($definition.ModifiesSystem) { '#FBBF24' } else { '#34D399' }); Weight = 'Normal' }
            )
            foreach ($line in $lines) {
                $block = New-Object Windows.Controls.TextBlock
                $block.Text = $line.Text
                $block.FontSize = $line.Size
                $block.Foreground = $line.Color
                $block.FontWeight = $line.Weight
                $block.TextWrapping = 'Wrap'
                [void]$content.Children.Add($block)
            }
            $box.Content = $content
            [Windows.Automation.AutomationProperties]::SetName($box, $lines[0].Text)
            $box.IsChecked = $definition.Default
            [void]$ui.TaskPanel.Children.Add($box)
            $checks[$definition.Id] = $box
        }
    }

    $updateCount = {
        $ui.CountText.Text = Get-WpcString 'ui.selected' @(@($checks.Values | Where-Object { $_.IsChecked }).Count)
    }
    foreach ($box in $checks.Values) {
        $box.Add_Checked({ & $updateCount })
        $box.Add_Unchecked({ & $updateCount })
    }
    & $updateCount

    $ui.ProfileTitle.Text = Get-WpcString 'ui.profiles'
    foreach ($profileName in 'Checkup', 'Cleanup', 'Full', 'None') {
        $button = New-Object Windows.Controls.Button
        $button.Content = Get-WpcString "ui.profile.$profileName"
        $button.Tag = $profileName
        $button.Add_Click({
                param($source)
                $wanted = @(Get-WpcProfile -Name $source.Tag)
                foreach ($id in @($checks.Keys)) { $checks[$id].IsChecked = $wanted -contains $id }
            })
        [void]$ui.ProfilePanel.Children.Add($button)
    }

    $ui.DiskTitle.Text = "$(Get-WpcString 'ui.card.disk') ($env:SystemDrive)"
    $ui.MemoryTitle.Text = Get-WpcString 'ui.card.memory'
    $ui.UptimeTitle.Text = Get-WpcString 'ui.card.uptime'
    $refreshTiles = {
        try {
            $drive = New-Object IO.DriveInfo("$env:SystemDrive\")
            $ui.DiskValue.Text = Get-WpcString 'ui.card.free' @((Format-WpcSize $drive.AvailableFreeSpace), (Format-WpcSize $drive.TotalSize))
            $ui.DiskBar.Value = 100 - (100 * $drive.AvailableFreeSpace / $drive.TotalSize)
            $os = Get-CimInstance Win32_OperatingSystem -ErrorAction Stop
            $used = 100 - (100 * $os.FreePhysicalMemory / $os.TotalVisibleMemorySize)
            $ui.MemoryValue.Text = '{0:N0} %' -f $used
            $ui.MemoryBar.Value = $used
            $up = (Get-Date) - $os.LastBootUpTime
            $ui.UptimeValue.Text = Get-WpcString 'ui.card.days' @($up.Days, $up.Hours)
        }
        catch { Write-Verbose "Tiles unavailable: $_" }
    }
    & $refreshTiles
    $ui.StartupButton.Content = Get-WpcString 'ui.startup'
    $ui.HistoryButton.Content = Get-WpcString 'ui.reports'

    $state = @{ Worker = $null; Handle = $null; Report = $null; Queue = $null; Cancel = $null }
    $timer = New-Object Windows.Threading.DispatcherTimer
    $timer.Interval = [TimeSpan]::FromMilliseconds(200)

    $setBusy = {
        param([bool]$Busy)
        $ui.RunButton.IsEnabled = -not $Busy
        $ui.CancelButton.IsEnabled = $Busy
        $ui.TaskPanel.IsEnabled = -not $Busy
        $ui.PreviewCheck.IsEnabled = -not $Busy
        $ui.ElevateButton.IsEnabled = -not $Busy
        $ui.ProfilePanel.IsEnabled = -not $Busy
    }

    $drain = {
        $message = $null
        while ($state.Queue.TryDequeue([ref]$message)) {
            if ($message.Type -eq 'Log') {
                $ui.LogBox.AppendText($message.Text + [Environment]::NewLine)
                $ui.LogBox.ScrollToEnd()
            }
            else {
                $ui.Progress.Value = 100 * ($message.Index - 1) / $message.Total
                $ui.StatusText.Text = '{0}/{1} - {2}' -f $message.Index, $message.Total, $message.Text
            }
        }
    }

    $timer.Add_Tick({
            & $drain
            if (-not $state.Handle.IsCompleted) { return }
            $timer.Stop()
            try {
                $run = $state.Worker.EndInvoke($state.Handle) | Select-Object -Last 1
                & $drain
                $state.Report = $run.ReportPath
                $ui.ReportButton.IsEnabled = $true
                $ui.Progress.Value = 100
                $failed = @($run.Results | Where-Object { $_.Status -eq 'Failed' }).Count
                $warned = @($run.Results | Where-Object { @('Warning', 'Skipped') -contains $_.Status }).Count
                $ui.StatusText.Text = Get-WpcString 'ui.finished' @($run.Results.Count, $failed, $warned)
            }
            catch {
                $ui.StatusText.Text = $_.Exception.Message
            }
            finally {
                $state.Worker.Runspace.Dispose()
                $state.Worker.Dispose()
                $state.Worker = $null
                & $setBusy $false
                & $refreshTiles
            }
        })

    $ui.RunButton.Add_Click({
            $ids = @($checks.Keys | Where-Object { $checks[$_].IsChecked })
            if ($ids.Count -eq 0) { $ui.StatusText.Text = Get-WpcString 'ui.nothing'; return }
            $preview = [bool]$ui.PreviewCheck.IsChecked
            if (-not $preview) {
                $changes = @(Get-WpcTaskCatalog | Where-Object { $ids -contains $_.Id -and $_.ModifiesSystem } |
                        ForEach-Object { '- ' + (Get-WpcString "task.$($_.Id).name") })
                if ($changes.Count -gt 0) {
                    $text = (Get-WpcString 'ui.confirm') + "`n`n" + ($changes -join "`n")
                    if ([Windows.MessageBox]::Show($window, $text, 'WinProCare', 'YesNo', 'Warning') -ne 'Yes') { return }
                }
            }
            $ui.HeroImage.Visibility = 'Collapsed'
            $ui.LogBox.Clear()
            $ui.Progress.Value = 0
            $ui.ReportButton.IsEnabled = $false
            $state.Queue = New-Object 'System.Collections.Concurrent.ConcurrentQueue[object]'
            $state.Cancel = [hashtable]::Synchronized(@{ Requested = $false })
            # Tasks run in a separate runspace so the window stays responsive.
            $runspace = [runspacefactory]::CreateRunspace()
            $runspace.ApartmentState = 'STA'
            $runspace.Open()
            $worker = [powershell]::Create()
            $worker.Runspace = $runspace
            [void]$worker.AddScript({
                    param($ModulePath, $Language, $Ids, $Preview, $Queue, $Cancel)
                    $ErrorActionPreference = 'Stop'
                    Import-Module $ModulePath
                    Set-WpcLanguage -Language $Language
                    Invoke-WpcRun -TaskId $Ids -Preview:$Preview -Queue $Queue -Cancel $Cancel
                }).AddArgument((Join-Path $Root 'src\WinProCare.psm1')).AddArgument($Language).AddArgument($ids).AddArgument($preview).AddArgument($state.Queue).AddArgument($state.Cancel)
            $state.Worker = $worker
            & $setBusy $true
            $state.Handle = $worker.BeginInvoke()
            $timer.Start()
        })

    $ui.CancelButton.Add_Click({
            $state.Cancel.Requested = $true
            $ui.CancelButton.IsEnabled = $false
            $ui.StatusText.Text = Get-WpcString 'ui.cancelling'
        })
    $ui.ReportButton.Add_Click({ Start-Process -FilePath explorer.exe -ArgumentList "`"$($state.Report)`"" })
    $ui.AppsButton.Add_Click({ Start-Process 'ms-settings:appsfeatures' })
    $ui.StartupButton.Add_Click({ Start-Process 'ms-settings:startupapps' })
    $ui.HistoryButton.Add_Click({
            $folder = Join-Path $env:LOCALAPPDATA 'WinProCare\Reports'
            [void][IO.Directory]::CreateDirectory($folder)
            Start-Process -FilePath explorer.exe -ArgumentList "`"$folder`""
        })
    $ui.ElevateButton.Add_Click({
            $exe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
            try {
                Start-Process -FilePath $exe -Verb RunAs -ArgumentList "-NoProfile -ExecutionPolicy RemoteSigned -STA -File `"$ScriptPath`" -Language $Language"
                $window.Close()
            }
            catch { $ui.StatusText.Text = Get-WpcString 'ui.elevateRefused' }
        })
    $window.Add_Closing({
            param($source, $eventArgs)
            if ($null -ne $state.Worker) {
                $eventArgs.Cancel = $true
                $ui.StatusText.Text = Get-WpcString 'ui.busy'
            }
        })

    [void]$window.ShowDialog()
}
