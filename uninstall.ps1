<#
.SYNOPSIS
    Unregisters the Word x Monaco COM add-in.
#>
[CmdletBinding()]
param(
    [string]$Configuration = "Release"
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$dll  = Join-Path $root "bin\$Configuration\WordxMonaco.dll"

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
    if ((Test-Path $regasm) -and (Test-Path $dll)) {
        Write-Host "Unregistering with $regasm" -ForegroundColor Cyan
        & $regasm /unregister $dll
    }
}

# Belt and suspenders: remove the Office add-in key in case it lingers.
$key = "HKCU:\Software\Microsoft\Office\Word\Addins\WordxMonaco.Connect"
if (Test-Path $key) { Remove-Item $key -Recurse -Force }

Write-Host "Word x Monaco unregistered." -ForegroundColor Green
