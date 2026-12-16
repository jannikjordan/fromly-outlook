<#
Builds the Fromly setup program with Inno Setup.

Usage:
  Build-Installer.ps1 -Version <YYYY.MM.N> -Tag <tag> -DllPath <Fromly.dll> -OutDir <dir>
  Build-Installer.ps1 -Help

Writes <OutDir>\Fromly-Setup-<Tag>.exe. Pull requests use -Version 0.0.0 -Tag dev.
Inno Setup 6 (ISCC.exe) must be on PATH or in its default install folder.
#>
param(
    [string]$Version,
    [string]$Tag,
    [string]$DllPath,
    [string]$OutDir,
    [switch]$Help
)

$ErrorActionPreference = 'Stop'

if ($Help -or -not ($Version -and $Tag -and $DllPath -and $OutDir)) {
    $text = (Get-Content -LiteralPath $PSCommandPath -Raw) -split '#>' | Select-Object -First 1
    Write-Output ($text -replace '^<#\s*', '').TrimEnd()
    exit $(if ($Help) { 0 } else { 1 })
}

$iscc = (Get-Command ISCC.exe -ErrorAction SilentlyContinue).Source
if (-not $iscc) {
    # The winget package installs per user, the classic setup per machine.
    $iscc = @("${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe", "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe") |
        Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
}
if (-not $iscc) { throw 'ISCC.exe not found. Install Inno Setup 6.' }
Write-Output "ISCC: $iscc ($((Get-Item $iscc).VersionInfo.ProductVersion))"

$dll = (Resolve-Path -LiteralPath $DllPath).Path
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
$out = (Resolve-Path -LiteralPath $OutDir).Path

& $iscc "/DAppVersion=$Version" "/DTag=$Tag" "/DDllPath=$dll" "/O$out" (Join-Path $PSScriptRoot 'Fromly.iss')
if ($LASTEXITCODE -ne 0) { throw "ISCC failed with exit code $LASTEXITCODE" }
Write-Output "Built $(Join-Path $out "Fromly-Setup-$Tag.exe")"
