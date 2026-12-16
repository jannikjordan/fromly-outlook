<#
Writes release notes as Markdown from the conventional commit subjects between a tag and a commit.
feat goes under Features, fix under Fixes, everything else under Other.

Usage:
  New-Changelog.ps1 -Since <tag or ''> -To <sha> -OutFile <path>
#>
param(
    [AllowEmptyString()][string]$Since = '',
    [Parameter(Mandatory)][string]$To,
    [Parameter(Mandatory)][string]$OutFile
)

$ErrorActionPreference = 'Stop'

$range = if ($Since) { "$Since..$To" } else { $To }
$lines = git log --no-merges --format='%h%x1f%s' $range
if ($LASTEXITCODE -ne 0) { throw "git log $range failed." }

$groups = [ordered]@{ Features = @(); Fixes = @(); Other = @() }
foreach ($line in $lines) {
    $hash, $subject = $line -split "`u{1f}", 2
    $heading = 'Other'
    $text = $subject
    if ($subject -match '^(\w+)(\([^)]*\))?!?: (.+)$') {
        $heading = switch ($Matches[1]) { 'feat' { 'Features' } 'fix' { 'Fixes' } default { 'Other' } }
        $text = $Matches[3]
    }
    $groups[$heading] += "- $text ($hash)"
}

$out = foreach ($heading in $groups.Keys) {
    if ($groups[$heading].Count -gt 0) {
        "## $heading"
        ''
        $groups[$heading]
        ''
    }
}
if (-not $out) { $out = 'No changes.' }
Set-Content -LiteralPath $OutFile -Value $out -Encoding utf8
