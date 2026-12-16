<#
Prints the next release tag, vYYYY.MM.N: the highest N among the given tags of the current
UTC month, plus one (1 when there is none). Tags that do not match the pattern are ignored.

Usage:
  Get-NextVersion.ps1 -Tags <string[]> [-Now <DateTime>]
#>
param(
    [AllowEmptyCollection()][string[]]$Tags = @(),
    [datetime]$Now = [datetime]::UtcNow
)

$ErrorActionPreference = 'Stop'

# -Now is used as given (UTC by default); converting would shift dates parsed as local time.
$prefix = 'v{0:yyyy}.{0:MM}.' -f $Now
$highest = 0
foreach ($tag in $Tags) {
    if ($tag -match ('^' + [regex]::Escape($prefix) + '(\d+)$')) {
        $highest = [Math]::Max($highest, [int]$Matches[1])
    }
}
"$prefix$($highest + 1)"
