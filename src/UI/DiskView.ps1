# Disk page: list and treemap of one folder. Read only. Dot-sourced inside Show-WpcMainWindow.
$disk = @{ Node = $null; Items = @(); Seconds = $null }
$ui.ScanButton.Content = Get-WpcString 'ui.disk.scan'
$ui.UpButton.Content = Get-WpcString 'ui.disk.up'
$ui.OpenButton.Content = Get-WpcString 'ui.disk.open'
$ui.DiskInfo.Text = Get-WpcString 'ui.disk.intro'

$itemName = {
    param($item)
    if ($item.IsRest) { return Get-WpcString 'ui.disk.rest' @($item.Files) }
    return $item.Name
}

$drawMap = {
    $ui.MapCanvas.Children.Clear()
    $shown = @($disk.Items | Where-Object { $_.Bytes -gt 0 } | Select-Object -First 30)
    if ($shown.Count -eq 0) { return }
    $folderColors = '#2563EB', '#7C3AED', '#0F766E', '#B45309', '#BE185D', '#4D7C0F'
    foreach ($rect in Get-WpcTreemap -Value @($shown | ForEach-Object { [double]$_.Bytes }) -Width $ui.MapCanvas.ActualWidth -Height $ui.MapCanvas.ActualHeight) {
        $item = $shown[$rect.Index]
        $box = New-Object Windows.Controls.Border
        $box.Width = [math]::Max(0, $rect.Width - 2)
        $box.Height = [math]::Max(0, $rect.Height - 2)
        $box.CornerRadius = 4
        $box.Background = if ($item.IsFolder) { $folderColors[$rect.Index % $folderColors.Count] } else { '#374151' }
        $box.ToolTip = "$(& $itemName $item)`n$(Format-WpcSize $item.Bytes)"
        $box.Tag = $item
        if ($box.Width -gt 70 -and $box.Height -gt 34) {
            $label = New-WpcText "$(& $itemName $item)`n$(Format-WpcSize $item.Bytes)" 12 '#FFFFFF'
            $label.Margin = '6,4'
            $label.TextWrapping = 'NoWrap'
            $label.TextTrimming = 'CharacterEllipsis'
            $box.Child = $label
        }
        if ($item.IsFolder) {
            $box.Cursor = [Windows.Input.Cursors]::Hand
            $box.Add_MouseLeftButtonUp({ param($source) & $showFolder $source.Tag.Node })
        }
        [Windows.Controls.Canvas]::SetLeft($box, $rect.X)
        [Windows.Controls.Canvas]::SetTop($box, $rect.Y)
        [void]$ui.MapCanvas.Children.Add($box)
    }
}

$showFolder = {
    param($node)
    $disk.Node = $node
    $disk.Items = @([WinProCare.DiskScanner]::GetItems($node))
    $ui.PathText.Text = '{0}  -  {1}' -f $node.FullPath, (Format-WpcSize $node.Bytes)
    $ui.UpButton.IsEnabled = $null -ne $node.Parent
    $ui.OpenButton.IsEnabled = $true
    $ui.ItemList.Children.Clear()
    foreach ($item in ($disk.Items | Select-Object -First 100)) {
        $name = & $itemName $item
        $head = New-Object Windows.Controls.DockPanel
        $size = New-WpcText (Format-WpcSize $item.Bytes) 13 '#F9FAFB' 'SemiBold'
        [Windows.Controls.DockPanel]::SetDock($size, 'Right')
        $size.Margin = '8,0,0,0'
        $kind = if ($item.IsFolder) { Get-WpcString 'ui.disk.folder' } else { Get-WpcString 'ui.disk.file' }
        $title = New-WpcText $(if ($item.IsRest) { $name } else { "$name  ($kind)" })
        $title.TextWrapping = 'NoWrap'
        $title.TextTrimming = 'CharacterEllipsis'
        [void]$head.Children.Add($size)
        [void]$head.Children.Add($title)
        $bar = New-Object Windows.Controls.ProgressBar
        $bar.Height = 4
        $bar.Margin = '0,5,0,0'
        $bar.Maximum = [math]::Max(1, [double]$node.Bytes)
        $bar.Value = [double]$item.Bytes
        $bar.Background = '#262B38'
        $bar.BorderThickness = 0
        $bar.Foreground = if ($item.IsFolder) { '#3B82F6' } else { '#9CA3AF' }
        $stack = New-Object Windows.Controls.StackPanel
        $stack.Width = 310
        [void]$stack.Children.Add($head)
        [void]$stack.Children.Add($bar)
        $button = New-WpcButton '' $item '#181C26'
        $button.Content = $stack
        $button.Margin = '0,0,0,6'
        $button.Padding = '10,8'
        [Windows.Automation.AutomationProperties]::SetName($button, $name)
        $button.Add_Click({ param($source) if ($source.Tag.IsFolder) { & $showFolder $source.Tag.Node } })
        $line = New-Object Windows.Controls.DockPanel
        if (-not $item.IsRest -and (Test-WpcRecyclable -Path $item.Path)) {
            $trash = New-WpcButton ([string][char]0x2715) $item
            $trash.ToolTip = Get-WpcString 'ui.disk.trash'
            [Windows.Automation.AutomationProperties]::SetName($trash, "$(Get-WpcString 'ui.disk.trash') $name")
            $trash.Margin = '6,0,0,6'
            $trash.Padding = '10,4'
            $trash.Add_Click({
                    param($source)
                    $item = $source.Tag
                    $text = Get-WpcString 'ui.disk.confirm' @($item.Path, (Format-WpcSize $item.Bytes))
                    if ([Windows.MessageBox]::Show($window, $text, 'WinProCare', 'YesNo', 'Warning') -ne 'Yes') { return }
                    try {
                        Move-WpcToRecycleBin -Path $item.Path
                        [WinProCare.DiskScanner]::Forget($disk.Node, $item)
                        & $showFolder $disk.Node
                        $ui.StatusText.Text = Get-WpcString 'bin.moved' @($item.Path)
                    }
                    catch { $ui.StatusText.Text = $_.Exception.Message }
                })
            [Windows.Controls.DockPanel]::SetDock($trash, 'Right')
            [void]$line.Children.Add($trash)
        }
        [void]$line.Children.Add($button)
        [void]$ui.ItemList.Children.Add($line)
    }
    & $drawMap
}

$startScan = {
    $ui.DuplicateView.Visibility = 'Collapsed'
    $ui.ItemList.Children.Clear()
    $ui.MapCanvas.Children.Clear()
    $ui.UpButton.IsEnabled = $false
    $ui.OpenButton.IsEnabled = $false
    $ui.Progress.IsIndeterminate = $true
    $disk.Seconds = [Diagnostics.Stopwatch]::StartNew()
    $body = 'param($a, $queue, $cancel) Invoke-WpcDiskScan -Cancel $cancel'
    & $startWork $body @{} {
        param($scan)
        if ($scan.Cancelled) { $ui.StatusText.Text = Get-WpcString 'run.cancelled'; return }
        $text = Get-WpcString 'ui.disk.done' @($scan.FileCount, [int]$disk.Seconds.Elapsed.TotalSeconds, $scan.Inaccessible)
        $ui.DiskInfo.Text = "$(Get-WpcString 'ui.disk.intro') $text"
        $ui.StatusText.Text = $text
        & $showFolder $scan.Root
    }
    $ui.Progress.IsIndeterminate = $true
}

$showDuplicates = {
    param($found)
    $ui.DuplicatePanel.Children.Clear()
    $wasted = ($found.Groups | Measure-Object Wasted -Sum).Sum
    $text = Get-WpcString 'dup.summary' @($found.Groups.Count, (Format-WpcSize ([double]$wasted)), $found.Unreadable)
    if ($found.Cancelled) { $text = Get-WpcString 'run.cancelled' }
    $ui.StatusText.Text = $text
    $ui.DiskInfo.Text = "$text $(Get-WpcString 'dup.note')"
    foreach ($group in ($found.Groups | Select-Object -First 100)) {
        $children = @(New-WpcText (Get-WpcString 'dup.group' @($group.Paths.Count, (Format-WpcSize $group.Bytes))) 14 '#F9FAFB' 'SemiBold')
        foreach ($path in $group.Paths) {
            $row = New-Object Windows.Controls.DockPanel
            $row.Margin = '0,6,0,0'
            if (Test-WpcRecyclable -Path $path) {
                $trash = New-WpcButton (Get-WpcString 'ui.disk.trash') @{ Path = $path; Group = $group.Paths }
                $trash.Padding = '10,4'
                $trash.Add_Click({
                        param($source)
                        $copy = $source.Tag
                        if ([Windows.MessageBox]::Show($window, (Get-WpcString 'dup.confirm' @($copy.Path)), 'WinProCare', 'YesNo', 'Warning') -ne 'Yes') { return }
                        try {
                            Remove-WpcDuplicateCopy -Path $copy.Path -Group $copy.Group
                            $source.IsEnabled = $false
                            $ui.StatusText.Text = Get-WpcString 'bin.moved' @($copy.Path)
                        }
                        catch { $ui.StatusText.Text = $_.Exception.Message }
                    })
                [Windows.Controls.DockPanel]::SetDock($trash, 'Right')
                [void]$row.Children.Add($trash)
            }
            $label = New-WpcText $path 12 '#D1D5DB'
            $label.VerticalAlignment = 'Center'
            [void]$row.Children.Add($label)
            $children += $row
        }
        [void]$ui.DuplicatePanel.Children.Add((New-WpcCard $children '#7C3AED'))
    }
}

$ui.DuplicateButton.Content = Get-WpcString 'ui.disk.duplicates'
$ui.DuplicateButton.Add_Click({
        $ui.DuplicatePanel.Children.Clear()
        $ui.DuplicateView.Visibility = 'Visible'
        $body = 'param($a, $queue, $cancel) Find-WpcDuplicate -Queue $queue -Cancel $cancel'
        & $startWork $body @{} { param($found) & $showDuplicates $found }
    })

$ui.ScanButton.Add_Click({ & $startScan })
$ui.UpButton.Add_Click({ if ($disk.Node.Parent) { & $showFolder $disk.Node.Parent } })
$ui.OpenButton.Add_Click({ Start-Process -FilePath explorer.exe -ArgumentList "`"$($disk.Node.FullPath)`"" })
$ui.MapCanvas.Add_SizeChanged({ if ($disk.Node) { & $drawMap } })
