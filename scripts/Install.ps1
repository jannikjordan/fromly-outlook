<#
Fromly for Outlook: installs or removes the add-in for the current user (no admin rights).

Usage:
  Install.ps1 install [--dry-run]                 copy the DLL and register it for Classic Outlook
  Install.ps1 uninstall [--dry-run]               unregister and delete the installed files
  Install.ps1 register [--machine] [--dry-run]    register the DLL next to this script, in place (no copy)
  Install.ps1 unregister [--machine] [--dry-run]  remove the registry entries only
  Install.ps1 status [--machine]                  show what is registered
  Install.ps1 --help                              show this help

Close Outlook before install and uninstall. The DLL is taken from the folder of this script.
register and unregister are what the setup program calls. --machine writes the COM class keys
under HKLM instead of HKCU (needs admin; CI only, where an elevated process ignores HKCU classes).
--machine touches only those class keys; the Outlook add-in key stays per user. It refuses to run
outside CI: a machine-wide class must not point at a DLL in a folder one user can change.
#>

$ErrorActionPreference = 'Stop'

$ProgId = 'Fromly.Connect'
$ClassId = '{DA7AF085-808F-4F67-A2E9-26DB9DD36609}'
$DllName = 'Fromly.dll'
$InstallDir = Join-Path $env:LOCALAPPDATA 'Programs\Fromly'
$AddinKey = "Software\Microsoft\Office\Outlook\Addins\$ProgId"
# Category that marks a managed (.NET) COM class, as regasm writes it.
$ManagedCategory = '{62C8FE65-4EBB-45e7-B440-6E39B2CDBF29}'

function Show-Usage {
    $text = (Get-Content -LiteralPath $PSCommandPath -Raw) -split '#>' | Select-Object -First 1
    Write-Output ($text -replace '^<#\s*', '').TrimEnd()
}

function Invoke-Step([string]$Description, [scriptblock]$Action) {
    if ($script:DryRun) {
        Write-Output "[dry-run] $Description"
    } else {
        Write-Output $Description
        & $Action
    }
}

# Software\Classes\CLSID is split into a 32-bit and a 64-bit view; write both so the
# add-in loads in either Outlook bitness.
function Open-ClassRoot([Microsoft.Win32.RegistryHive]$Hive, [Microsoft.Win32.RegistryView]$View) {
    [Microsoft.Win32.RegistryKey]::OpenBaseKey($Hive, $View)
}

$Views = @([Microsoft.Win32.RegistryView]::Registry64, [Microsoft.Win32.RegistryView]::Registry32)

function Register-Class([string]$DllPath, [Microsoft.Win32.RegistryHive]$Hive) {
    $assembly = [Reflection.AssemblyName]::GetAssemblyName($DllPath)
    $codeBase = ([Uri]$DllPath).AbsoluteUri
    $version = $assembly.Version.ToString()
    foreach ($view in $Views) {
        $root = Open-ClassRoot $Hive $view
        try {
            $prog = $root.CreateSubKey("Software\Classes\$ProgId")
            $prog.SetValue('', $ProgId)
            $prog.CreateSubKey('CLSID').SetValue('', $ClassId)

            $clsid = $root.CreateSubKey("Software\Classes\CLSID\$ClassId")
            $clsid.SetValue('', $ProgId)
            $clsid.CreateSubKey('ProgId').SetValue('', $ProgId)
            $clsid.CreateSubKey("Implemented Categories\$ManagedCategory") | Out-Null
            # Older versions leave their own subkeys behind; drop them so only the current one stays.
            $clsid.DeleteSubKeyTree('InprocServer32', $false)
            foreach ($sub in @('InprocServer32', "InprocServer32\$version")) {
                $server = $clsid.CreateSubKey($sub)
                if ($sub -eq 'InprocServer32') {
                    $server.SetValue('', 'mscoree.dll')
                    $server.SetValue('ThreadingModel', 'Both')
                }
                $server.SetValue('Class', $ProgId)
                $server.SetValue('Assembly', $assembly.FullName)
                $server.SetValue('RuntimeVersion', 'v4.0.30319')
                $server.SetValue('CodeBase', $codeBase)
            }
        } finally {
            $root.Dispose()
        }
    }
}

function Register-Addin {
    $key = [Microsoft.Win32.Registry]::CurrentUser.CreateSubKey($AddinKey)
    $key.SetValue('FriendlyName', 'Fromly')
    $key.SetValue('Description', 'Sets a chosen default sender, shared mailboxes included.')
    $key.SetValue('LoadBehavior', 3, [Microsoft.Win32.RegistryValueKind]::DWord)
    $key.Dispose()
}

function Unregister-Addin {
    [Microsoft.Win32.Registry]::CurrentUser.DeleteSubKeyTree($AddinKey, $false)
}

function Unregister-Class([Microsoft.Win32.RegistryHive]$Hive) {
    foreach ($view in $Views) {
        $root = Open-ClassRoot $Hive $view
        try {
            $root.DeleteSubKeyTree("Software\Classes\$ProgId", $false)
            $root.DeleteSubKeyTree("Software\Classes\CLSID\$ClassId", $false)
        } finally {
            $root.Dispose()
        }
    }
}

function Assert-OutlookClosed {
    if (Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue) {
        throw 'Outlook is running. Close it and run this script again.'
    }
}

function Show-Status([Microsoft.Win32.RegistryHive]$Hive) {
    $dll = Join-Path $InstallDir $DllName
    Write-Output ("Installed DLL : " + $(if (Test-Path $dll) { "$dll ($((Get-Item $dll).VersionInfo.FileVersion))" } else { 'none' }))
    $key = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($AddinKey)
    Write-Output ("Add-in key    : " + $(if ($key) { "LoadBehavior=$($key.GetValue('LoadBehavior'))" } else { 'none' }))
    foreach ($view in $Views) {
        $root = Open-ClassRoot $Hive $view
        $server = $root.OpenSubKey("Software\Classes\CLSID\$ClassId\InprocServer32")
        Write-Output ("CLSID $Hive ($view) : " + $(if ($server) { $server.GetValue('CodeBase') } else { 'none' }))
        $root.Dispose()
    }
}

$command = $null
$script:DryRun = $false
$machine = $false
$Hive = [Microsoft.Win32.RegistryHive]::CurrentUser
foreach ($arg in $args) {
    switch ($arg) {
        '--dry-run' { $script:DryRun = $true }
        '--machine' { $machine = $true; $Hive = [Microsoft.Win32.RegistryHive]::LocalMachine }
        { $_ -in '--help', '-h', 'help' } { Show-Usage; exit 0 }
        default { if ($command) { throw "Unexpected argument: $arg" } else { $command = $arg } }
    }
}

if ($machine -and $command -in 'install', 'uninstall') {
    throw "--machine is only valid with register, unregister and status, not $command."
}
# GitHub Actions sets CI=true. status only reads, so it stays available everywhere.
if ($machine -and $command -ne 'status' -and $env:CI -ne 'true') {
    throw '--machine is for CI only. Install per user without it.'
}

switch ($command) {
    'install' {
        $source = Join-Path $PSScriptRoot $DllName
        if (-not (Test-Path $source)) { throw "$DllName not found next to this script." }
        if (-not $script:DryRun) { Assert-OutlookClosed }
        $target = Join-Path $InstallDir $DllName
        Invoke-Step "Copy $DllName to $InstallDir" {
            New-Item -ItemType Directory -Force -Path $InstallDir | Out-Null
            Copy-Item -LiteralPath $source -Destination $target -Force
            # Files from a downloaded zip carry a web mark that stops .NET from loading them.
            Unblock-File -LiteralPath $target
        }
        Invoke-Step "Register COM class $ProgId (32-bit and 64-bit views)" { Register-Class $target $Hive }
        Invoke-Step "Register Outlook add-in (LoadBehavior 3)" { Register-Addin }
        if (-not $script:DryRun) { Write-Output 'Done. Start Outlook: open a new mail and use the Default sender button on the Options tab.' }
    }
    'register' {
        $dll = Join-Path $PSScriptRoot $DllName
        if (-not (Test-Path $dll)) { throw "$DllName not found next to this script." }
        Invoke-Step "Register COM class $ProgId in $Hive (32-bit and 64-bit views)" { Register-Class $dll $Hive }
        if (-not $machine) { Invoke-Step "Register Outlook add-in (LoadBehavior 3)" { Register-Addin } }
    }
    'unregister' {
        if (-not $machine) { Invoke-Step 'Remove Outlook add-in key' { Unregister-Addin } }
        Invoke-Step "Remove COM class $ProgId from $Hive" { Unregister-Class $Hive }
    }
    'uninstall' {
        if (-not $script:DryRun) { Assert-OutlookClosed }
        Invoke-Step 'Remove Outlook add-in key' { Unregister-Addin }
        Invoke-Step "Remove COM class $ProgId" { Unregister-Class $Hive }
        Invoke-Step "Delete $InstallDir" { Remove-Item -LiteralPath $InstallDir -Recurse -Force -ErrorAction SilentlyContinue }
        if (-not $script:DryRun) { Write-Output 'Done. Your settings in %APPDATA%\Fromly were kept.' }
    }
    'status' { Show-Status $Hive }
    default { Show-Usage; exit 1 }
}
