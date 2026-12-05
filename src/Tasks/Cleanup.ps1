function Invoke-WpcCleanTemp {
    param([switch]$Preview)
    $roots = @($env:TEMP)
    if (Test-WpcAdmin) { $roots += Join-Path $env:SystemRoot 'Temp' }
    $count = 0; $bytes = [long]0; $locked = 0; $details = @()
    $quarantine = $script:Quarantine
    foreach ($root in ($roots | Select-Object -Unique)) {
        if (-not (Test-WpcSafeTempRoot $root)) { $details += Get-WpcString 'temp.unsafe' @($root); continue }
        $outcome = Remove-WpcOldFiles -Root $root -Preview:$Preview -Quarantine $quarantine
        $count += $outcome.Count; $bytes += $outcome.Bytes; $locked += $outcome.Locked
        $details += '{0}: {1} ({2})' -f $root, $outcome.Count, (Format-WpcSize $outcome.Bytes)
    }
    $key = if ($Preview) { 'temp.preview' } elseif ($quarantine) { 'temp.kept' } else { 'temp.done' }
    $status = if ($Preview) { 'Preview' } else { 'Success' }
    return New-WpcResult $status (Get-WpcString $key @($count, (Format-WpcSize $bytes), $locked)) $details
}

function Get-WpcBrowserList {
    @(
        @{ Name = 'Google Chrome'; Process = 'chrome'; Root = "$env:LOCALAPPDATA\Google\Chrome\User Data"; Profiles = '^(Default|Profile \d+)$'; Caches = 'Cache', 'Code Cache', 'GPUCache' },
        @{ Name = 'Microsoft Edge'; Process = 'msedge'; Root = "$env:LOCALAPPDATA\Microsoft\Edge\User Data"; Profiles = '^(Default|Profile \d+)$'; Caches = 'Cache', 'Code Cache', 'GPUCache' },
        @{ Name = 'Mozilla Firefox'; Process = 'firefox'; Root = "$env:LOCALAPPDATA\Mozilla\Firefox\Profiles"; Profiles = '.'; Caches = @('cache2') }
    )
}

function Get-WpcCachePath {
    param([hashtable]$Browser)
    if (-not (Test-Path -LiteralPath $Browser.Root)) { return }
    $profiles = Get-ChildItem -LiteralPath $Browser.Root -Directory | Where-Object { $_.Name -match $Browser.Profiles }
    foreach ($userProfile in $profiles) {
        foreach ($cache in $Browser.Caches) { Join-Path $userProfile.FullName $cache }
    }
}

function Get-WpcBrowserCacheSize {
    $bytes = [long]0
    foreach ($browser in Get-WpcBrowserList) {
        foreach ($path in Get-WpcCachePath $browser) {
            $bytes += (Remove-WpcOldFiles -Root $path -OlderThan ([datetime]::MaxValue) -Preview).Bytes
        }
    }
    return $bytes
}

# Cache only: cookies, history, passwords and sessions are never touched. Browsers are never killed.
function Invoke-WpcBrowserCache {
    param([switch]$Preview)
    $bytes = [long]0; $details = @(); $running = 0
    foreach ($browser in Get-WpcBrowserList) {
        if (Test-WpcCancel) { break }
        if (-not (Test-Path -LiteralPath $browser.Root)) { continue }
        if (-not $Preview -and (Get-Process -Name $browser.Process -ErrorAction SilentlyContinue)) {
            $running++
            $details += Get-WpcString 'browser.running' @($browser.Name)
            continue
        }
        $total = [long]0
        foreach ($path in Get-WpcCachePath $browser) {
            $total += (Remove-WpcOldFiles -Root $path -OlderThan ([datetime]::MaxValue) -Preview:$Preview).Bytes
        }
        $bytes += $total
        $details += '{0}: {1}' -f $browser.Name, (Format-WpcSize $total)
    }
    $status = if ($Preview) { 'Preview' } elseif ($running -gt 0) { 'Warning' } else { 'Success' }
    $key = if ($Preview) { 'browser.preview' } else { 'browser.done' }
    return New-WpcResult $status (Get-WpcString $key @((Format-WpcSize $bytes))) $details
}

function Invoke-WpcErrorReports {
    param([switch]$Preview)
    $count = 0; $bytes = [long]0
    foreach ($folder in 'ReportArchive', 'ReportQueue') {
        $root = Join-Path $env:ProgramData "Microsoft\Windows\WER\$folder"
        $outcome = Remove-WpcOldFiles -Root $root -OlderThan (Get-Date).AddDays(-7) -Preview:$Preview
        $count += $outcome.Count; $bytes += $outcome.Bytes
    }
    $status = if ($Preview) { 'Preview' } else { 'Success' }
    $key = if ($Preview) { 'wer.preview' } else { 'wer.done' }
    return New-WpcResult $status (Get-WpcString $key @($count, (Format-WpcSize $bytes)))
}

function Invoke-WpcRecycleBin {
    param([switch]$Preview)
    $items = @((New-Object -ComObject Shell.Application).Namespace(10).Items())
    if ($items.Count -eq 0) { return New-WpcResult Success (Get-WpcString 'bin.empty') }
    if ($Preview) { return New-WpcResult Preview (Get-WpcString 'bin.preview' @($items.Count)) @($items | ForEach-Object { $_.Name }) }
    Clear-RecycleBin -Force -ErrorAction Stop
    return New-WpcResult Success (Get-WpcString 'bin.done' @($items.Count))
}
