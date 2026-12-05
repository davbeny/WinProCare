# History of runs, and the quarantine that makes temporary file cleanup reversible.
$script:KeepDays = 7

function Get-WpcDataDirectory { Join-Path $env:LOCALAPPDATA 'WinProCare' }

function Save-WpcHistory {
    param([Parameter(Mandatory)][string]$DataDirectory, [Parameter(Mandatory)][string]$Id,
        [object[]]$Result, [string]$ReportPath, [switch]$Preview)
    $folder = Join-Path $DataDirectory 'History'
    [void][IO.Directory]::CreateDirectory($folder)
    $entry = @{
        Id      = $Id
        Preview = [bool]$Preview
        Report  = $ReportPath
        Results = @($Result | ForEach-Object { @{ Id = $_.Id; Name = $_.Name; Status = $_.Status; Summary = $_.Summary } })
    }
    [IO.File]::WriteAllText((Join-Path $folder "$Id.json"), ($entry | ConvertTo-Json -Depth 5), (New-Object Text.UTF8Encoding($false)))
}

function Test-WpcRunId {
    param([string]$Id)
    return $Id -match '^\d{8}_\d{6}_\d{3}$'
}

function Get-WpcQuarantineInfo {
    param([Parameter(Mandatory)][string]$DataDirectory, [Parameter(Mandatory)][string]$Id)
    $files = Join-Path $DataDirectory "Quarantine\$Id\files"
    $count = 0; $bytes = [long]0
    if (Test-Path -LiteralPath $files) {
        foreach ($file in (New-Object IO.DirectoryInfo($files)).GetFiles()) { $count++; $bytes += $file.Length }
    }
    [pscustomobject]@{ Count = $count; Bytes = $bytes }
}

function Get-WpcHistory {
    param([string]$DataDirectory = (Get-WpcDataDirectory), [int]$First = 50)
    $folder = Join-Path $DataDirectory 'History'
    if (-not (Test-Path -LiteralPath $folder)) { return }
    foreach ($file in (Get-ChildItem -LiteralPath $folder -Filter '*.json' | Sort-Object Name -Descending | Select-Object -First $First)) {
        try { $entry = Get-Content -LiteralPath $file.FullName -Raw -Encoding UTF8 | ConvertFrom-Json }
        catch { continue }
        if (-not (Test-WpcRunId $entry.Id)) { continue }
        $kept = Get-WpcQuarantineInfo -DataDirectory $DataDirectory -Id $entry.Id
        [pscustomobject]@{
            Id = $entry.Id
            Date = [datetime]::ParseExact($entry.Id, 'yyyyMMdd_HHmmss_fff', [Globalization.CultureInfo]::InvariantCulture)
            Preview = [bool]$entry.Preview
            Report = $entry.Report
            Results = @($entry.Results)
            RestorableFiles = $kept.Count
            RestorableBytes = $kept.Bytes
        }
    }
}

function Test-WpcLinkFreePath {
    param([string]$Root, [string]$Path)
    $current = [IO.Path]::GetDirectoryName($Path)
    while ($current -and $current.Length -ge $Root.TrimEnd('\').Length) {
        if (Test-Path -LiteralPath $current) {
            if ((Get-Item -LiteralPath $current -Force).Attributes -band [IO.FileAttributes]::ReparsePoint) { return $false }
        }
        $current = [IO.Path]::GetDirectoryName($current)
    }
    return $true
}

# Puts quarantined files back. Never overwrites, never writes outside the temporary folder.
# Refused with administrator rights: the quarantine is writable by any program of the user.
function Restore-WpcQuarantine {
    param([Parameter(Mandatory)][string]$Id, [string]$DataDirectory = (Get-WpcDataDirectory), [string]$AllowedRoot = $env:TEMP)
    if (-not (Test-WpcRunId $Id)) { throw 'Invalid run identifier.' }
    if (Test-WpcAdmin) { throw (Get-WpcString 'history.noAdmin') }
    $folder = Join-Path $DataDirectory "Quarantine\$Id"
    $manifest = Join-Path $folder 'manifest.jsonl'
    if (-not (Test-Path -LiteralPath $manifest)) { return [pscustomobject]@{ Restored = 0; Kept = 0 } }
    $allowed = [IO.Path]::GetFullPath($AllowedRoot).TrimEnd('\') + '\'
    $restored = 0
    $remaining = New-Object 'System.Collections.Generic.List[string]'
    foreach ($line in [IO.File]::ReadAllLines($manifest)) {
        try {
            $item = $line | ConvertFrom-Json
            if ($item.f -notmatch '^[0-9a-f]{32}$') { continue }
            $source = Join-Path $folder "files\$($item.f)"
            if (-not [IO.File]::Exists($source)) { continue }
            $target = [IO.Path]::GetFullPath($item.p)
            if (-not $target.StartsWith($allowed, [StringComparison]::OrdinalIgnoreCase) -or
                -not (Test-WpcLinkFreePath -Root $allowed -Path $target) -or [IO.File]::Exists($target)) {
                $remaining.Add($line); continue
            }
            [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($target))
            [IO.File]::Move($source, $target)
            $restored++
        }
        catch { $remaining.Add($line) }
    }
    if ($remaining.Count -eq 0) { Remove-WpcQuarantine -Id $Id -DataDirectory $DataDirectory }
    else { [IO.File]::WriteAllLines($manifest, $remaining.ToArray()) }
    [pscustomobject]@{ Restored = $restored; Kept = $remaining.Count }
}

# Permanently deletes the quarantined files of one run: this is when disk space is really freed.
function Remove-WpcQuarantine {
    param([Parameter(Mandatory)][string]$Id, [string]$DataDirectory = (Get-WpcDataDirectory))
    if (-not (Test-WpcRunId $Id)) { throw 'Invalid run identifier.' }
    if (Test-WpcAdmin) { throw (Get-WpcString 'history.noAdmin') }
    $folder = Join-Path $DataDirectory "Quarantine\$Id"
    if (-not (Test-Path -LiteralPath $folder)) { return }
    [void](Remove-WpcOldFiles -Root $folder -OlderThan ([datetime]::MaxValue))
    try { [IO.Directory]::Delete($folder) } catch { Write-Verbose "Kept $folder" }
}

function Clear-WpcExpiredQuarantine {
    param([string]$DataDirectory = (Get-WpcDataDirectory), [datetime]$Now = (Get-Date))
    $root = Join-Path $DataDirectory 'Quarantine'
    if ((Test-WpcAdmin) -or -not (Test-Path -LiteralPath $root)) { return }
    foreach ($folder in Get-ChildItem -LiteralPath $root -Directory) {
        if (-not (Test-WpcRunId $folder.Name)) { continue }
        $date = [datetime]::ParseExact($folder.Name, 'yyyyMMdd_HHmmss_fff', [Globalization.CultureInfo]::InvariantCulture)
        if ($date.AddDays($script:KeepDays) -lt $Now) { Remove-WpcQuarantine -Id $folder.Name -DataDirectory $DataDirectory }
    }
}
