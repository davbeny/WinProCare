<#
.SYNOPSIS
    Compile WinProCare.exe avec PS2EXE (à lancer sous Windows).
.DESCRIPTION
    L'exécutable est un lanceur sans console : il doit rester à côté de WinProCare.ps1, src et assets.
.EXAMPLE
    .\Build-Exe.ps1
.EXAMPLE
    .\Build-Exe.ps1 -RequireAdmin
#>
[CmdletBinding()]
param([switch]$RequireAdmin)

$ErrorActionPreference = 'Stop'

if (-not (Get-Module -ListAvailable -Name ps2exe)) {
    throw 'Module ps2exe absent. Installez-le : Install-Module ps2exe -Scope CurrentUser'
}
Import-Module ps2exe

$launcher = Join-Path ([IO.Path]::GetTempPath()) "WinProCare_launcher_$([guid]::NewGuid().ToString('N')).ps1"
$code = @'
Add-Type -AssemblyName System.Windows.Forms
# $PSScriptRoot is empty in a compiled executable: use the executable's own folder.
$folder = Split-Path -Parent ([Diagnostics.Process]::GetCurrentProcess().MainModule.FileName)
$script = Join-Path $folder 'WinProCare.ps1'
if (-not (Test-Path -LiteralPath $script)) {
    [void][System.Windows.Forms.MessageBox]::Show("WinProCare.ps1 introuvable / not found:`n$script", 'WinProCare')
    exit 1
}
$powershell = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
Start-Process -FilePath $powershell -WindowStyle Hidden -ArgumentList "-NoProfile -ExecutionPolicy RemoteSigned -STA -WindowStyle Hidden -File `"$script`""
'@

try {
    [IO.File]::WriteAllText($launcher, $code, (New-Object Text.UTF8Encoding($true)))
    $options = @{
        inputFile  = $launcher
        outputFile = Join-Path $PSScriptRoot 'WinProCare.exe'
        iconFile   = Join-Path $PSScriptRoot 'assets\wincare.ico'
        noConsole  = $true
        STA        = $true
        title      = 'WinProCare'
        product    = 'WinProCare'
        version    = '3.0.0.0'
    }
    if ($RequireAdmin) { $options.requireAdmin = $true }
    Invoke-ps2exe @options
    if (-not (Test-Path -LiteralPath $options.outputFile)) { throw 'La compilation a échoué.' }
    Write-Host "OK : $($options.outputFile)"
}
finally {
    Remove-Item -LiteralPath $launcher -ErrorAction SilentlyContinue
}
