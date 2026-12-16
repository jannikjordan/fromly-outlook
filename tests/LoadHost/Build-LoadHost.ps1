<#
Builds the COM load test host (loadhost.cpp) with the Visual Studio C++ toolset.

Usage:
  Build-LoadHost.ps1 -Arch x64|x86 -OutDir <dir>    writes <dir>\loadhost-<Arch>.exe
#>
param(
    [Parameter(Mandatory)][ValidateSet('x64', 'x86')][string]$Arch,
    [Parameter(Mandatory)][string]$OutDir
)

$ErrorActionPreference = 'Stop'

$vswhere = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio\Installer\vswhere.exe'
if (-not (Test-Path -LiteralPath $vswhere)) { throw "vswhere.exe not found at $vswhere." }
$vsPath = & $vswhere -latest -products * -requires Microsoft.VisualStudio.Component.VC.Tools.x86.x64 -property installationPath
if (-not $vsPath) { throw 'No Visual Studio with the C++ x86/x64 build tools found.' }
$devCmd = Join-Path $vsPath 'Common7\Tools\VsDevCmd.bat'

New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
$OutDir = (Resolve-Path -LiteralPath $OutDir).Path
$source = Join-Path $PSScriptRoot 'loadhost.cpp'
$exe = Join-Path $OutDir "loadhost-$Arch.exe"

# cmd /c runs VsDevCmd and cl in one shell so the environment it sets applies to cl.
# Intermediate .obj goes to OutDir too, keeping the source folder clean.
$cmd = "`"$devCmd`" -arch=$Arch -host_arch=x64 -no_logo && cl /nologo /W4 /WX /EHsc /Fo`"$OutDir\\`" /Fe`"$exe`" `"$source`" ole32.lib oleaut32.lib advapi32.lib"
& cmd.exe /c $cmd
if ($LASTEXITCODE -ne 0) { throw "cl failed with exit code $LASTEXITCODE." }
Write-Output $exe
