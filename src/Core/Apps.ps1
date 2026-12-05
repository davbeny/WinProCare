# Installed programs and startup entries.

function Get-WpcInstalledProgram {
    $sources = @(
        @{ Key = 'HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*'; Machine = $true },
        @{ Key = 'HKLM:\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*'; Machine = $true },
        @{ Key = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*'; Machine = $false }
    )
    $programs = foreach ($source in $sources) {
        foreach ($item in Get-ItemProperty -Path $source.Key -ErrorAction SilentlyContinue) {
            if (-not $item.DisplayName -or $item.SystemComponent -eq 1 -or $item.ParentKeyName) { continue }
            [pscustomobject]@{
                Name = "$($item.DisplayName)"; Version = "$($item.DisplayVersion)"; Publisher = "$($item.Publisher)"
                SizeBytes = [long]$item.EstimatedSize * 1KB; Uninstall = "$($item.UninstallString)"; Machine = $source.Machine
            }
        }
    }
    $programs | Sort-Object Name, Version -Unique | Sort-Object @{ Expression = 'SizeBytes'; Descending = $true }, Name
}

# Splits a registered uninstall command into program and arguments. Returns nothing when unsure.
function Split-WpcCommandLine {
    param([string]$CommandLine)
    $text = [Environment]::ExpandEnvironmentVariables("$CommandLine").Trim()
    if ($text -match '(?i)^"?([a-z]:\\[^"]*\\)?msiexec(\.exe)?"?\s+.*?(\{[0-9a-f-]{36}\})') {
        return [pscustomobject]@{ File = Join-Path "$env:SystemRoot" 'System32\msiexec.exe'; Arguments = "/X$($Matches[3])" }
    }
    if ($text -match '^"([^"]+\.exe)"\s*(.*)$' -or $text -match '(?i)^([a-z]:\\.*?\.exe)(?:\s+(.*))?$') {
        return [pscustomobject]@{ File = $Matches[1]; Arguments = "$($Matches[2])" }
    }
}

# Starts the uninstaller registered by the program itself. Returns $false when Windows Settings must be used.
function Start-WpcUninstall {
    param([Parameter(Mandatory)]$Program)
    # A per-user entry is writable by any program: never start it with administrator rights.
    if (-not $Program.Machine -and (Test-WpcAdmin)) { return $false }
    $command = Split-WpcCommandLine $Program.Uninstall
    if (-not $command -or -not [IO.Path]::IsPathRooted($command.File) -or -not (Test-Path -LiteralPath $command.File -PathType Leaf)) { return $false }
    $options = @{ FilePath = $command.File }
    if ($command.Arguments) { $options.ArgumentList = $command.Arguments }
    Start-Process @options
    return $true
}

function Get-WpcStartupSource {
    $approved = 'Software\Microsoft\Windows\CurrentVersion\Explorer\StartupApproved'
    @(
        @{ Kind = 'Registry'; Path = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run'; Approved = "HKCU:\$approved\Run"; Machine = $false },
        @{ Kind = 'Registry'; Path = 'HKLM:\Software\Microsoft\Windows\CurrentVersion\Run'; Approved = "HKLM:\$approved\Run"; Machine = $true },
        @{ Kind = 'Registry'; Path = 'HKLM:\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Run'; Approved = "HKLM:\$approved\Run32"; Machine = $true },
        @{ Kind = 'Folder'; Path = [Environment]::GetFolderPath('Startup'); Approved = "HKCU:\$approved\StartupFolder"; Machine = $false },
        @{ Kind = 'Folder'; Path = [Environment]::GetFolderPath('CommonStartup'); Approved = "HKLM:\$approved\StartupFolder"; Machine = $true }
    )
}

function Get-WpcStartupEntry {
    param([object[]]$Source = (Get-WpcStartupSource))
    foreach ($place in $Source) {
        if (-not $place.Path -or -not (Test-Path -LiteralPath $place.Path)) { continue }
        $found = @()
        if ($place.Kind -eq 'Registry') {
            $key = Get-Item -LiteralPath $place.Path
            $found = @($key.GetValueNames() | Where-Object { $_ } | ForEach-Object { @{ Name = $_; Command = "$($key.GetValue($_))" } })
        }
        else {
            $found = @(Get-ChildItem -LiteralPath $place.Path -File | Where-Object { $_.Name -ne 'desktop.ini' } |
                    ForEach-Object { @{ Name = $_.Name; Command = $_.FullName } })
        }
        foreach ($entry in $found) {
            $enabled = $true
            if (Test-Path -LiteralPath $place.Approved) {
                $state = (Get-Item -LiteralPath $place.Approved).GetValue($entry.Name)
                # Same convention as Task Manager: an odd first byte means disabled.
                if ($state -is [byte[]] -and $state.Length -gt 0) { $enabled = ($state[0] % 2) -eq 0 }
            }
            [pscustomobject]@{ Name = $entry.Name; Command = $entry.Command; Enabled = $enabled; Machine = $place.Machine; Approved = $place.Approved }
        }
    }
}

# Reversible: the entry itself is never removed, only the switch Task Manager uses.
function Set-WpcStartupEntry {
    param([Parameter(Mandatory)]$Entry, [Parameter(Mandatory)][bool]$Enabled, [string]$DataDirectory = (Get-WpcDataDirectory))
    if ($Entry.Machine -and -not (Test-WpcAdmin)) { throw (Get-WpcString 'run.needAdmin') }
    if (-not (Test-Path -LiteralPath $Entry.Approved)) { [void](New-Item -Path $Entry.Approved -Force) }
    $value = New-Object byte[] 12
    if ($Enabled) { $value[0] = 2 }
    else {
        $value[0] = 3
        [BitConverter]::GetBytes([DateTime]::UtcNow.ToFileTimeUtc()).CopyTo($value, 4)
    }
    [void](New-ItemProperty -LiteralPath $Entry.Approved -Name $Entry.Name -Value $value -PropertyType Binary -Force)
    $key = if ($Enabled) { 'startup.enabled' } else { 'startup.disabled' }
    $result = New-WpcResult Success (Get-WpcString $key @($Entry.Name))
    $result.Name = Get-WpcString 'ui.apps.startup'
    Save-WpcHistory -DataDirectory $DataDirectory -Id ('{0:yyyyMMdd_HHmmss_fff}' -f (Get-Date)) -Result $result
}
