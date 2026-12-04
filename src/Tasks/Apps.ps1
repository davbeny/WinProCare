function Invoke-WpcWinget {
    param([string[]]$ArgumentList)
    # Native tools write to stderr without failing: judge them on their exit code.
    $ErrorActionPreference = 'Continue'
    $previous = [Console]::OutputEncoding
    try {
        try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch { Write-Verbose 'No console' }
        $lines = @(& winget.exe @ArgumentList 2>&1 | ForEach-Object { "$_".TrimEnd() } |
                Where-Object { $_.Trim().Length -gt 1 -and $_ -notmatch '[▀-▟]' })
        [pscustomobject]@{ ExitCode = $LASTEXITCODE; Lines = $lines }
    }
    finally {
        try { [Console]::OutputEncoding = $previous } catch { Write-Verbose 'No console' }
    }
}

# Licence agreements are never accepted on the user's behalf.
function Invoke-WpcAppUpdates {
    param([switch]$Preview)
    if (-not (Get-Command winget.exe -ErrorAction SilentlyContinue)) {
        return New-WpcResult Skipped (Get-WpcString 'apps.missing')
    }
    $arguments = @('upgrade', '--disable-interactivity')
    if (-not $Preview) { $arguments += @('--all', '--silent') }
    $outcome = Invoke-WpcWinget $arguments
    if ($outcome.ExitCode -ne 0) {
        return New-WpcResult Warning (Get-WpcString 'apps.check' @($outcome.ExitCode)) $outcome.Lines
    }
    if ($Preview) { return New-WpcResult Preview (Get-WpcString 'apps.preview') $outcome.Lines }
    return New-WpcResult Success (Get-WpcString 'apps.done') $outcome.Lines
}
