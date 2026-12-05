function Get-WpcWorstRatio {
    param([double[]]$Area, [double]$Side)
    $sum = ($Area | Measure-Object -Sum).Sum
    $range = $Area | Measure-Object -Maximum -Minimum
    [math]::Max(($Side * $Side * $range.Maximum) / ($sum * $sum), ($sum * $sum) / ($Side * $Side * $range.Minimum))
}

# Squarified treemap. Values must be sorted from biggest to smallest; zero values get no rectangle.
function Get-WpcTreemap {
    param([double[]]$Value, [double]$Width, [double]$Height)
    $total = ($Value | Where-Object { $_ -gt 0 } | Measure-Object -Sum).Sum
    if (-not $total -or $Width -le 0 -or $Height -le 0) { return }
    $areas = @($Value | Where-Object { $_ -gt 0 } | ForEach-Object { $_ * $Width * $Height / $total })
    $x = 0.0; $y = 0.0; $w = $Width; $h = $Height; $start = 0
    while ($start -lt $areas.Count) {
        $side = [math]::Min($w, $h)
        $end = $start
        while ($end + 1 -lt $areas.Count -and
            (Get-WpcWorstRatio $areas[$start..($end + 1)] $side) -le (Get-WpcWorstRatio $areas[$start..$end] $side)) { $end++ }
        $sum = ($areas[$start..$end] | Measure-Object -Sum).Sum
        $thickness = $sum / $side
        $offset = 0.0
        foreach ($i in $start..$end) {
            $length = $areas[$i] / $thickness
            if ($w -ge $h) { [pscustomobject]@{ Index = $i; X = $x; Y = $y + $offset; Width = $thickness; Height = $length } }
            else { [pscustomobject]@{ Index = $i; X = $x + $offset; Y = $y; Width = $length; Height = $thickness } }
            $offset += $length
        }
        if ($w -ge $h) { $x += $thickness; $w = [math]::Max(0.001, $w - $thickness) }
        else { $y += $thickness; $h = [math]::Max(0.001, $h - $thickness) }
        $start = $end + 1
    }
}

function Invoke-WpcDiskScan {
    param([string]$Root = "$env:SystemDrive\", [int]$Top = 15, $Cancel)
    if (-not ('WinProCare.DiskScanner' -as [type])) {
        Add-Type -Path (Join-Path (Split-Path $PSScriptRoot -Parent) 'DiskScanner.cs')
    }
    return [WinProCare.DiskScanner]::Scan($Root, $Top, $Cancel)
}
