[CmdletBinding()]
param(
    [string]$ProjectRoot,

    [ValidateRange(1, 1440)]
    [int]$HeartbeatStaleAfterMinutes = 5
)

if ([string]::IsNullOrWhiteSpace($ProjectRoot)) {
    $launcherPath = $PSCommandPath
    if ([string]::IsNullOrWhiteSpace($launcherPath)) {
        $launcherPath = $MyInvocation.MyCommand.Path
    }
    if ([string]::IsNullOrWhiteSpace($launcherPath)) {
        throw "Unable to determine the dashboard launcher file location."
    }

    $launcherLocation = Resolve-Path `
        -LiteralPath $launcherPath `
        -ErrorAction Stop
    $launcherPath = $launcherLocation.ProviderPath
    $scriptsDirectory = Split-Path -Parent $launcherPath
    if ([string]::IsNullOrWhiteSpace($scriptsDirectory)) {
        throw "Unable to determine the dashboard launcher directory."
    }

    $ProjectRoot = Split-Path -Parent $scriptsDirectory
    if ([string]::IsNullOrWhiteSpace($ProjectRoot)) {
        throw "Unable to determine the project root from the launcher location."
    }
}

$resolvedRoot = [System.IO.Path]::GetFullPath($ProjectRoot)
$dashboardModule = Join-Path $resolvedRoot "src\reporting\dashboard.ps1"
if (-not (Test-Path -LiteralPath $dashboardModule -PathType Leaf)) {
    throw "The operational dashboard module was not found."
}

. $dashboardModule
Show-OperationalDashboard `
    -ProjectRoot $resolvedRoot `
    -HeartbeatStaleAfterMinutes $HeartbeatStaleAfterMinutes
