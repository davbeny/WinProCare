function New-WpcText {
    param([string]$Text, [double]$Size = 13, [string]$Color = '#F3F4F6', [string]$Weight = 'Normal')
    $block = New-Object Windows.Controls.TextBlock
    $block.Text = $Text
    $block.FontSize = $Size
    $block.Foreground = $Color
    $block.FontWeight = $Weight
    $block.TextWrapping = 'Wrap'
    return $block
}

function New-WpcButton {
    param([string]$Text, $Tag, [string]$Color)
    $button = New-Object Windows.Controls.Button
    $button.Content = $Text
    $button.Tag = $Tag
    $button.Margin = '0,0,8,0'
    if ($Color) { $button.Background = $Color }
    return $button
}

function New-WpcCard {
    param([object[]]$Child, [string]$Accent = '#262B38')
    $stack = New-Object Windows.Controls.StackPanel
    foreach ($element in $Child) { [void]$stack.Children.Add($element) }
    $border = New-Object Windows.Controls.Border
    $border.Background = '#181C26'
    $border.BorderBrush = $Accent
    $border.BorderThickness = '4,0,0,0'
    $border.CornerRadius = 10
    $border.Padding = '16,12'
    $border.Margin = '0,0,0,10'
    $border.Child = $stack
    return $border
}
