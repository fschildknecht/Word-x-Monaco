<#
.SYNOPSIS
    Registers the Word x Monaco COM add-in.
.DESCRIPTION
    Runs RegAsm /codebase against the built assembly so Word can load it.
    Registers with both the 64-bit and 32-bit .NET Framework so the add-in
    works regardless of Office bitness. Requires administrator rights and
    self-elevates if needed.
#>
[CmdletBinding()]
param(
    [string]$Configuration = "Release"
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$dll  = Join-Path $root "bin\$Configuration\WordxMonaco.dll"

if (-not (Test-Path $dll)) {
    throw "Assembly not found: $dll`nBuild first:  dotnet build -c $Configuration"
}

# Self-elevate to admin (RegAsm writes to HKLM\Software\Classes).
$isAdmin = ([Security.Principal.WindowsPrincipal] [Security.Principal.WindowsIdentity]::GetCurrent()
            ).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $isAdmin) {
    Write-Host "Elevating to administrator ..." -ForegroundColor Yellow
    Start-Process powershell -Verb RunAs -ArgumentList @(
        "-NoProfile", "-ExecutionPolicy", "Bypass",
        "-File", "`"$PSCommandPath`"", "-Configuration", $Configuration)
    return
}

$regasm64 = "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\RegAsm.exe"
$regasm32 = "$env:WINDIR\Microsoft.NET\Framework\v4.0.30319\RegAsm.exe"

foreach ($regasm in @($regasm64, $regasm32)) {
    if (Test-Path $regasm) {
        Write-Host "Registering with $regasm" -ForegroundColor Cyan
        & $regasm /codebase $dll
    }
}

Write-Host ""
Write-Host "Word x Monaco registered. Restart Word to load the add-in." -ForegroundColor Green
Write-Host "Log file: $env:LOCALAPPDATA\WordxMonaco\addin.log" -ForegroundColor DarkGray
