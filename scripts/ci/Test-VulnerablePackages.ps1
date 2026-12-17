<#
Fails when a NuGet package of the solution, direct or transitive, has a known vulnerability, and
also when the advisory data could not be read, so a broken feed never passes as "no findings".
Run after `dotnet restore`.

Usage:
  Test-VulnerablePackages.ps1 [-Solution <path>]
#>
param([string]$Solution = 'Fromly.sln')

$ErrorActionPreference = 'Stop'
$PSNativeCommandUseErrorActionPreference = $true

$report = dotnet list $Solution package --vulnerable --include-transitive --format json | ConvertFrom-Json
$problems = @($report.problems | Where-Object { $_ })
foreach ($p in $problems) { Write-Output "::error::$($p.level): $($p.text)" }
$found = @($report.projects.frameworks | ForEach-Object { $_.topLevelPackages; $_.transitivePackages } | Where-Object { $_ })
foreach ($f in $found) {
    $ids = ($f.vulnerabilities | ForEach-Object { $_.advisoryurl }) -join ', '
    Write-Output "::error::$($f.id) $($f.resolvedVersion) has known vulnerabilities: $ids"
}
if ($problems.Count -or $found.Count) { throw "$($found.Count) vulnerable package(s), $($problems.Count) audit problem(s)." }
Write-Output 'No vulnerable packages.'
