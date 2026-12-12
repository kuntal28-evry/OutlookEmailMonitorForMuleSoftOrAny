[CmdletBinding()]
param(
    [string]$ProjectRoot,

    [ValidateRange(0, 65535)]
    [int]$Port = 0,

    [switch]$NoBrowser
)

$ErrorActionPreference = "Stop"
if ([string]::IsNullOrWhiteSpace($ProjectRoot)) {
    $ProjectRoot = Split-Path -Parent $PSScriptRoot
}
$ProjectRoot = [System.IO.Path]::GetFullPath($ProjectRoot)

$dashboardModule = Join-Path `
    $ProjectRoot `
    "src\reporting\muleSoftFailureDashboard.ps1"
if (-not (Test-Path -LiteralPath $dashboardModule -PathType Leaf)) {
    throw "The MuleSoft failure dashboard module was not found."
}

. $dashboardModule
Start-MuleSoftFailureDashboardServer `
    -ProjectRoot $ProjectRoot `
    -Port $Port `
    -NoBrowser:$NoBrowser
