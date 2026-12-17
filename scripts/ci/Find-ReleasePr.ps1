<#
Prints the number of the open release PR (dev -> main of this repository), or nothing. A fork
PR whose branch happens to be called dev does not count.

Usage:
  Find-ReleasePr.ps1 -Repo <owner/name>

Needs GH_TOKEN with pull-requests: read.
#>
param([Parameter(Mandatory)][string]$Repo)

$ErrorActionPreference = 'Stop'
$PSNativeCommandUseErrorActionPreference = $true

gh pr list --repo $Repo --base main --head dev --state open --json number,isCrossRepository `
    --jq '[.[] | select(.isCrossRepository | not)][0].number // empty'
