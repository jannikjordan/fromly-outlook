<#
Keeps one build per pull request: deletes the artifacts of the PR's older workflow runs and
writes a single comment with the download link of the latest installer. With -Closed it
deletes all of the PR's artifacts and says so in the comment.

Usage:
  Update-PrBuild.ps1 -Repo <owner/name> -Pr <number> -Branch <head branch> -RunId <id> [-SetupUrl <url>] [-Sha <commit>] [-DryRun]
  Update-PrBuild.ps1 -Repo <owner/name> -Pr <number> -Branch <head branch> -Closed [-DryRun]

Needs GH_TOKEN with actions: write and pull-requests: write.
#>
param(
    [Parameter(Mandatory)][string]$Repo,
    [Parameter(Mandatory)][int]$Pr,
    [Parameter(Mandatory)][string]$Branch,
    [long]$RunId = 0,
    [string]$SetupUrl = '',
    [string]$Sha = '',
    [switch]$Closed,
    [switch]$DryRun
)

$ErrorActionPreference = 'Stop'
$PSNativeCommandUseErrorActionPreference = $true

# Identifies Fromly's comment among all comments on the PR.
$marker = '<!-- fromly-pr-build -->'

function Invoke-Change([string]$What, [scriptblock]$Action) {
    if ($DryRun) {
        Write-Host "dry run: $What"
    } else {
        Write-Host $What
        & $Action
    }
}

# Runs of this workflow on the PR's branch: pull request runs, and for dev also the runs
# promote.yml dispatches. Matching the workflow by file keeps other workflows' artifacts;
# matching the branch also finds runs from before a force-push. main is never a PR head here,
# and a fork's branch of the same name is skipped.
$runs = gh api --paginate "repos/$Repo/actions/workflows/build.yml/runs?branch=$([uri]::EscapeDataString($Branch))&per_page=100" `
    --jq ".workflow_runs[] | select(.event != `"push`" and .head_repository.full_name == `"$Repo`") | .id"
foreach ($run in $runs) {
    if ([long]$run -eq $RunId) {
        continue
    }
    $artifacts = gh api "repos/$Repo/actions/runs/$run/artifacts?per_page=100" --jq '.artifacts[] | select(.expired | not) | "\(.id) \(.name)"'
    foreach ($line in $artifacts) {
        $id, $name = $line -split ' ', 2
        Invoke-Change "Delete artifact $name of run $run" { gh api -X DELETE "repos/$Repo/actions/artifacts/$id" | Out-Null }
    }
}

$body = if ($Closed) {
    "$marker`n**Installer for testing:** removed, the pull request is closed. Releases are on the Releases page."
} else {
    @(
        $marker
        "**Installer for testing:** [Fromly-Setup-dev.exe]($SetupUrl) (commit $($Sha.Substring(0, [Math]::Min(7, $Sha.Length))))"
        ''
        'Sign in to GitHub to download. Close Outlook before you run it. The link always points to the latest build of this pull request; older builds are deleted, and this one expires after 7 days.'
    ) -join "`n"
}

$existing = gh api --paginate "repos/$Repo/issues/$Pr/comments?per_page=100" `
    --jq ".[] | select(.user.login == `"github-actions[bot]`" and (.body | startswith(`"$marker`"))) | .id" | Select-Object -First 1
$payload = @{ body = $body } | ConvertTo-Json -Compress
if ($existing) {
    Invoke-Change "Update comment $existing on #$Pr" { $payload | gh api -X PATCH "repos/$Repo/issues/comments/$existing" --input - | Out-Null }
} elseif (-not $Closed) {
    Invoke-Change "Add comment on #$Pr" { $payload | gh api -X POST "repos/$Repo/issues/$Pr/comments" --input - | Out-Null }
}
