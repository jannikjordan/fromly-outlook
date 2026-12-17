<#
Deletes a merged pull request's branch, but only while it still points at the merged commit, so a
branch that moved on (or a new PR on the same name) is kept. A branch that is already gone is fine.

Usage:
  Remove-MergedBranch.ps1 -Repo <owner/name> -Branch <name> -Sha <merged head commit> [-DryRun]

Needs GH_TOKEN with contents: write.
#>
param(
    [Parameter(Mandatory)][string]$Repo,
    [Parameter(Mandatory)][string]$Branch,
    [Parameter(Mandatory)][string]$Sha,
    [switch]$DryRun
)

$ErrorActionPreference = 'Stop'

if ($Branch -in 'main', 'dev') { throw "Refusing to delete $Branch." }
$ref = "heads/$([uri]::EscapeDataString($Branch))"
$current = gh api "repos/$Repo/git/ref/$ref" --jq .object.sha 2>$null
if ($LASTEXITCODE -ne 0 -or -not $current) {
    Write-Output "Branch $Branch is already gone."
} elseif ($current -ne $Sha) {
    Write-Output "Branch $Branch moved on to $current, leaving it."
} elseif ($DryRun) {
    Write-Output "dry run: delete branch $Branch at $Sha"
} else {
    gh api -X DELETE "repos/$Repo/git/refs/$ref" | Out-Null
    if ($LASTEXITCODE -ne 0) { throw "Deleting $Branch failed." }
    Write-Output "Deleted branch $Branch."
}
# A failed lookup above must not become the step's exit code.
exit 0
