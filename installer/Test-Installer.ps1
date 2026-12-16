<#
Installs the Fromly setup silently, checks the result, uninstalls it and checks again.

Usage:
  Test-Installer.ps1 -Setup <Fromly-Setup-*.exe> [-BeforeUninstall <scriptblock>]
  Test-Installer.ps1 -Help

-BeforeUninstall runs while Fromly is installed; it receives the install folder as its argument.
Throws on any failure. Outlook must be closed. Touches only the per-user Fromly entries.
#>
param(
    [string]$Setup,
    [scriptblock]$BeforeUninstall,
    [switch]$Help
)

$ErrorActionPreference = 'Stop'

if ($Help -or -not $Setup) {
    $text = (Get-Content -LiteralPath $PSCommandPath -Raw) -split '#>' | Select-Object -First 1
    Write-Output ($text -replace '^<#\s*', '').TrimEnd()
    exit $(if ($Help) { 0 } else { 1 })
}

$ProgId = 'Fromly.Connect'
$ClassId = '{DA7AF085-808F-4F67-A2E9-26DB9DD36609}'
# Must match AppId in Fromly.iss (Inno appends _is1 to the uninstall key name).
$UninstallKey = 'Software\Microsoft\Windows\CurrentVersion\Uninstall\{5B0E3C52-9F1A-4D7E-8B26-3A6C1F4E9D80}_is1'
$InstallDir = Join-Path $env:LOCALAPPDATA 'Programs\Fromly'
$Views = @([Microsoft.Win32.RegistryView]::Registry64, [Microsoft.Win32.RegistryView]::Registry32)

function Assert([bool]$Condition, [string]$Message) {
    if (-not $Condition) { throw "FAIL: $Message" }
    Write-Output "ok: $Message"
}

function Get-Entries {
    $addin = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey("Software\Microsoft\Office\Outlook\Addins\$ProgId")
    $classes = foreach ($view in $Views) {
        $root = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $view)
        $server = $root.OpenSubKey("Software\Classes\CLSID\$ClassId\InprocServer32")
        [pscustomobject]@{ View = $view; CodeBase = $(if ($server) { $server.GetValue('CodeBase') }) }
        $root.Dispose()
    }
    [pscustomobject]@{
        LoadBehavior = $(if ($addin) { $addin.GetValue('LoadBehavior') })
        Classes      = $classes
        Uninstall    = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($UninstallKey)
    }
}

function Wait-Setup([string]$File, [string[]]$ArgumentList) {
    $p = Start-Process -FilePath $File -ArgumentList $ArgumentList -Wait -PassThru
    if ($p.ExitCode -ne 0) { throw "FAIL: $File exited with $($p.ExitCode)" }
}

$SetupPath = (Resolve-Path -LiteralPath $Setup).Path
$log = Join-Path ([IO.Path]::GetTempPath()) 'fromly-setup.log'
# /SUPPRESSMSGBOXES makes an unexpected prompt fail the run instead of hanging it.
$silent = @('/VERYSILENT', '/SUPPRESSMSGBOXES', '/NORESTART')

Wait-Setup $SetupPath ($silent + "/LOG=`"$log`"")
$dll = Join-Path $InstallDir 'Fromly.dll'
$expected = ([Uri]$dll).AbsoluteUri
$e = Get-Entries
Assert (Test-Path -LiteralPath $dll) "DLL installed to $InstallDir"
Assert (Test-Path -LiteralPath (Join-Path $InstallDir 'Install.ps1')) 'Install.ps1 installed'
Assert ($e.LoadBehavior -eq 3) 'add-in key has LoadBehavior 3'
foreach ($c in $e.Classes) { Assert ($c.CodeBase -eq $expected) "CLSID CodeBase points to the install ($($c.View) view)" }
Assert ($null -ne $e.Uninstall) 'uninstall entry exists under HKCU'

if ($BeforeUninstall) { & $BeforeUninstall $InstallDir }

$uninstaller = (($e.Uninstall.GetValue('UninstallString')) -replace '^"|"$', '')
Wait-Setup $uninstaller $silent
# The uninstaller removes its own folder a moment after it exits.
for ($i = 0; $i -lt 20 -and (Test-Path -LiteralPath $InstallDir); $i++) { Start-Sleep -Milliseconds 500 }
$e = Get-Entries
Assert (-not (Test-Path -LiteralPath $InstallDir)) 'install folder removed'
Assert ($null -eq $e.LoadBehavior) 'add-in key removed'
foreach ($c in $e.Classes) { Assert ($null -eq $c.CodeBase) "CLSID removed ($($c.View) view)" }
Assert ($null -eq $e.Uninstall) 'uninstall entry removed'
