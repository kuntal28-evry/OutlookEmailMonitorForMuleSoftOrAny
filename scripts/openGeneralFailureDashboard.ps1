[CmdletBinding()]
param(
    [string]$ProjectRoot,

    [ValidateRange(0, 65535)]
    [int]$Port = 0,

    [switch]$NoBrowser,

    [switch]$InitializeOnly,

    [scriptblock]$ScanAction
)

$ErrorActionPreference = "Stop"
if ([string]::IsNullOrWhiteSpace($ProjectRoot)) {
    $ProjectRoot = Split-Path -Parent $PSScriptRoot
}
$ProjectRoot = [System.IO.Path]::GetFullPath($ProjectRoot)

$dependencyModules = @(
    "src\engine\deduplication.ps1",
    "src\reporting\incidentReporting.ps1",
    "src\reporting\failureEmailTracking.ps1"
)
foreach ($relativePath in $dependencyModules) {
    $modulePath = Join-Path $ProjectRoot $relativePath
    if (-not (Test-Path -LiteralPath $modulePath -PathType Leaf)) {
        throw "A required general dashboard module was not found: $relativePath"
    }
    . $modulePath
}

if (-not (Get-Command Get-FailureEmailTrackingPage -ErrorAction SilentlyContinue)) {
    throw "Failure-email tracking did not initialize correctly."
}

if ($InitializeOnly) {
    $records = @(Get-GeneralFailureDashboardRecords -ProjectRoot $ProjectRoot)
    Write-Output ("GENERAL_FAILURE_DASHBOARD_INITIALIZED|{0}" -f $records.Count)
    return
}

Start-GeneralFailureDashboardServer `
    -ProjectRoot $ProjectRoot `
    -Port $Port `
    -NoBrowser:$NoBrowser `
    -ScanAction $ScanAction
