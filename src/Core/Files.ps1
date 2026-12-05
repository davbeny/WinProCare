# Duplicate search and "move to the Recycle Bin", limited to the user's own files.

# Cloud files that are not on the disk must not be opened: reading them would download them.
function Test-WpcLocalFile {
    param([IO.FileInfo]$File)
    return (([int]$File.Attributes -band (0x1000 -bor 0x40000 -bor 0x400000)) -eq 0)
}

function Get-WpcFileHash {
    param([string]$Path, [long]$First = 0)
    $algorithm = [Security.Cryptography.SHA256]::Create()
    $stream = [IO.File]::Open($Path, 'Open', 'Read', 'ReadWrite')
    try {
        if ($First -gt 0 -and $stream.Length -gt $First) {
            $buffer = New-Object byte[] $First
            $read = $stream.Read($buffer, 0, $buffer.Length)
            return [BitConverter]::ToString($algorithm.ComputeHash($buffer, 0, $read))
        }
        return [BitConverter]::ToString($algorithm.ComputeHash($stream))
    }
    finally { $stream.Dispose(); $algorithm.Dispose() }
}

function Get-WpcUserFolder {
    @('MyDocuments', 'MyPictures', 'MyMusic', 'MyVideos', 'DesktopDirectory' | ForEach-Object { [Environment]::GetFolderPath($_) }) +
        (Join-Path "$env:USERPROFILE" 'Downloads') | Where-Object { $_ -and (Test-Path -LiteralPath $_) } | Select-Object -Unique
}

# Same size, then same beginning, then same SHA-256 of the whole content.
function Find-WpcDuplicate {
    param([string[]]$Root = (Get-WpcUserFolder), [long]$MinimumBytes = 1MB, $Queue, $Cancel)
    $script:Queue = $Queue
    $script:Cancel = $Cancel
    $seen = @{}
    $files = foreach ($folder in $Root) {
        foreach ($file in (Get-WpcTree -Root $folder).Files) {
            if ($file.Length -ge $MinimumBytes -and (Test-WpcLocalFile $file) -and -not $seen.ContainsKey($file.FullName)) {
                $seen[$file.FullName] = $true
                $file
            }
        }
    }
    $unreadable = 0
    $candidates = @($files | Group-Object Length | Where-Object { $_.Count -gt 1 })
    $groups = @()
    $index = 0
    foreach ($candidate in $candidates) {
        if (Test-WpcCancel) { break }
        $index++
        if ($null -ne $Queue) { $Queue.Enqueue([pscustomobject]@{ Type = 'Progress'; Index = $index; Total = $candidates.Count; Text = Get-WpcString 'dup.comparing' }) }
        $same = @($candidate.Group)
        foreach ($first in 65536, 0) {
            $byHash = @{}
            foreach ($file in $same) {
                if (Test-WpcCancel) { break }
                try { $hash = Get-WpcFileHash -Path $file.FullName -First $first } catch { $unreadable++; continue }
                if (-not $byHash.ContainsKey($hash)) { $byHash[$hash] = @() }
                $byHash[$hash] += $file
            }
            if ($first -gt 0) { $same = @($byHash.Values | Where-Object { $_.Count -gt 1 } | ForEach-Object { $_ }) }
            else {
                foreach ($set in @($byHash.Values | Where-Object { $_.Count -gt 1 })) {
                    $groups += [pscustomobject]@{
                        Bytes = [long]$candidate.Group[0].Length
                        Wasted = [long]$candidate.Group[0].Length * ($set.Count - 1)
                        Paths = @($set | Sort-Object CreationTime, FullName | ForEach-Object { $_.FullName })
                    }
                }
            }
        }
    }
    [pscustomobject]@{
        Groups = @($groups | Sort-Object Wasted -Descending)
        Unreadable = $unreadable
        Cancelled = Test-WpcCancel
    }
}

# Only files and sub-folders inside the profile; never AppData, nor the main folders themselves.
function Test-WpcRecyclable {
    param([string]$Path, [string]$ProfileRoot = $env:USERPROFILE)
    if ([string]::IsNullOrWhiteSpace($Path) -or [string]::IsNullOrWhiteSpace($ProfileRoot)) { return $false }
    $full = [IO.Path]::GetFullPath($Path).TrimEnd('\')
    $base = [IO.Path]::GetFullPath($ProfileRoot).TrimEnd('\') + '\'
    if (-not $full.StartsWith($base, [StringComparison]::OrdinalIgnoreCase)) { return $false }
    $parts = @($full.Substring($base.Length) -split '\\')
    if ($parts.Count -lt 2 -or $parts[0] -eq 'AppData') { return $false }
    if (-not (Test-Path -LiteralPath $full)) { return $false }
    if ((Get-Item -LiteralPath $full -Force).Attributes -band [IO.FileAttributes]::ReparsePoint) { return $false }
    return (Test-WpcLinkFreePath -Root $base -Path $full)
}

function Move-WpcToRecycleBin {
    param([Parameter(Mandatory)][string]$Path, [string]$ProfileRoot = $env:USERPROFILE, [string]$DataDirectory = (Get-WpcDataDirectory))
    if (-not (Test-WpcRecyclable -Path $Path -ProfileRoot $ProfileRoot)) { throw (Get-WpcString 'bin.refused') }
    if (-not ('WinProCare.Shell' -as [type])) { Add-Type -Path (Join-Path (Split-Path $PSScriptRoot -Parent) 'Shell.cs') }
    $full = [IO.Path]::GetFullPath($Path)
    [WinProCare.Shell]::Recycle($full)
    if (Test-Path -LiteralPath $full) { throw (Get-WpcString 'bin.failed') }
    $result = New-WpcResult Success (Get-WpcString 'bin.moved' @($full))
    $result.Name = Get-WpcString 'ui.nav.disk'
    Save-WpcHistory -DataDirectory $DataDirectory -Id ('{0:yyyyMMdd_HHmmss_fff}' -f (Get-Date)) -Result $result
}

# Removes one copy of a duplicate, only while another identical copy still exists.
function Remove-WpcDuplicateCopy {
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string[]]$Group,
        [string]$ProfileRoot = $env:USERPROFILE, [string]$DataDirectory = (Get-WpcDataDirectory))
    $hash = Get-WpcFileHash -Path $Path
    $other = $Group | Where-Object { $_ -ne $Path -and (Test-Path -LiteralPath $_ -PathType Leaf) -and (Get-WpcFileHash -Path $_) -eq $hash } | Select-Object -First 1
    if (-not $other) { throw (Get-WpcString 'dup.lastCopy') }
    Move-WpcToRecycleBin -Path $Path -ProfileRoot $ProfileRoot -DataDirectory $DataDirectory
}
