<#
.SYNOPSIS
    Downloads the Monaco Editor (offline) into web\monaco\.
.DESCRIPTION
    Pulls the monaco-editor npm package tarball, extracts the min/ build
    (everything needed to run Monaco fully offline) into web\monaco\.
    Only needed once, or when web\monaco\ is missing.
#>
[CmdletBinding()]
param(
    [string]$Version = "0.55.1"
)

$ErrorActionPreference = "Stop"
$root      = Split-Path -Parent $MyInvocation.MyCommand.Path
$webDir    = Join-Path $root "web"
$monacoDir = Join-Path $webDir "monaco"

if (Test-Path (Join-Path $monacoDir "vs\loader.js")) {
    Write-Host "Monaco already present at $monacoDir - skipping. (delete the folder to force re-download)" -ForegroundColor Yellow
    return
}

$tmp     = Join-Path $env:TEMP "monaco-$Version"
$tgz     = Join-Path $env:TEMP "monaco-editor-$Version.tgz"
$tarball = "https://registry.npmjs.org/monaco-editor/-/monaco-editor-$Version.tgz"

Write-Host "Downloading Monaco Editor $Version ..." -ForegroundColor Cyan
Invoke-WebRequest -Uri $tarball -OutFile $tgz

Write-Host "Extracting ..." -ForegroundColor Cyan
if (Test-Path $tmp) { Remove-Item $tmp -Recurse -Force }
New-Item -ItemType Directory -Path $tmp | Out-Null
tar -xzf $tgz -C $tmp

# npm tarballs unpack under package/
$pkgMin = Join-Path $tmp "package\min\vs"
if (-not (Test-Path $pkgMin)) { throw "Could not find min\vs in extracted tarball at $pkgMin" }

if (-not (Test-Path $monacoDir)) { New-Item -ItemType Directory -Path $monacoDir | Out-Null }
Copy-Item -Path (Join-Path $tmp "package\min\vs") -Destination $monacoDir -Recurse -Force

Remove-Item $tgz -Force
Remove-Item $tmp -Recurse -Force

Write-Host "Monaco $Version installed to $monacoDir\vs" -ForegroundColor Green
