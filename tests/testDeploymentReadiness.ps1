Write-Host "`nStarting Deployment Readiness Tests..." -ForegroundColor Cyan

$projectRoot = Split-Path -Parent $PSScriptRoot
$testRoot = Join-Path ([System.IO.Path]::GetTempPath()) (
    "OutlookEmailMonitor-Deployment-" + [guid]::NewGuid().ToString()
)
$stateDirectory = Join-Path $testRoot "state"
$processedPath = Join-Path $stateDirectory "processedEmails.json"
$notificationPath = Join-Path $stateDirectory "notificationHistory.json"
$passed = 0

try {
    New-Item -ItemType Directory -Path $stateDirectory -Force |
        Out-Null

    [PSCustomObject]@{
        processedEntryIds = @("LEGACY-ENTRY")
        processedIdentifiers = @("InternetMessageId:<preserve@example.test>")
    } |
        ConvertTo-Json -Depth 5 |
        Set-Content -LiteralPath $processedPath -Encoding UTF8

    [PSCustomObject]@{
        notifications = @(
            [PSCustomObject]@{
                identifier = "InternetMessageId:<notification@example.test>"
                status = "Generated"
            }
        )
    } |
        ConvertTo-Json -Depth 5 |
        Set-Content -LiteralPath $notificationPath -Encoding UTF8

    . (Join-Path $projectRoot "src\runtime\execution.ps1")

    $blockedLogRoot = Join-Path $testRoot "blocked-operational-log"
    New-Item -ItemType Directory -Path $blockedLogRoot -Force |
        Out-Null
    New-Item -ItemType File -Path (Join-Path $blockedLogRoot "logs") |
        Out-Null
    $operationalWarnings = @()
    Write-OperationalLog `
        -ProjectRoot $blockedLogRoot `
        -Event "SyntheticWriteFailure" `
        -WarningVariable operationalWarnings
    if (
        $operationalWarnings.Count -ne 1 -or
        $operationalWarnings[0].Message -ne "Operational log write failed."
    ) {
        throw "An operational logging failure was not surfaced safely."
    }
    $passed++
    Write-Host "[PASS] Operational log failures emit a safe warning" `
        -ForegroundColor Green

    $processedBefore = [System.IO.File]::ReadAllText($processedPath)
    $notificationBefore = [System.IO.File]::ReadAllText($notificationPath)

    $firstLock = Acquire-ExecutionLock -ProjectRoot $testRoot
    if (-not (Test-Path -LiteralPath $firstLock.LockPath -PathType Leaf)) {
        throw "The execution lock file was not created."
    }
    $passed++
    Write-Host "[PASS] Single-instance lock acquired" -ForegroundColor Green

    $secondLockRejected = $false
    try {
        Acquire-ExecutionLock -ProjectRoot $testRoot | Out-Null
    }
    catch [System.InvalidOperationException] {
        $secondLockRejected = $true
    }
    if (-not $secondLockRejected) {
        throw "A second monitoring process was not rejected."
    }
    $passed++
    Write-Host "[PASS] Multiple monitoring processes are prevented" `
        -ForegroundColor Green

    $runtimePath = Join-Path $projectRoot "src\runtime\execution.ps1"
    $quotedRuntimePath = $runtimePath.Replace("'", "''")
    $quotedTestRoot = $testRoot.Replace("'", "''")
    $childCommand = @"
. '$quotedRuntimePath'
try {
    Acquire-ExecutionLock -ProjectRoot '$quotedTestRoot' | Out-Null
    exit 0
}
catch [System.InvalidOperationException] {
    exit 17
}
"@
    $childOutput = & powershell.exe `
        -NoProfile `
        -ExecutionPolicy Bypass `
        -Command $childCommand `
        2>&1
    $childExitCode = $LASTEXITCODE
    if ($childExitCode -ne 17) {
        throw "A second PowerShell process was not rejected by the active lock."
    }
    $passed++
    Write-Host "[PASS] Separate PowerShell process is rejected by active lock" `
        -ForegroundColor Green

    Release-ExecutionLock -ProjectRoot $testRoot
    if (Test-Path -LiteralPath $firstLock.LockPath -PathType Leaf) {
        throw "The execution lock was not released normally."
    }
    $passed++
    Write-Host "[PASS] Lock released after normal shutdown" -ForegroundColor Green

    $script:ExecutionMutex = [System.Threading.Mutex]::new($false)
    $script:ExecutionLockPath = $null
    $mutexWarnings = @(
        & {
            Release-ExecutionLock -ProjectRoot $testRoot
        } 3>&1
    )
    if (
        $mutexWarnings.Count -ne 1 -or
        [string]$mutexWarnings[0] -ne "Execution mutex release failed." -or
        $null -ne $script:ExecutionMutex
    ) {
        throw "An execution mutex release failure was not surfaced safely."
    }
    $passed++
    Write-Host "[PASS] Execution mutex release failures emit a safe warning" `
        -ForegroundColor Green

    $staleLockPath = Get-ExecutionLockPath -ProjectRoot $testRoot
    [PSCustomObject]@{
        Pid = 999999
        Machine = $env:COMPUTERNAME
        StartedAtUtc = "2000-01-01T00:00:00Z"
        ProjectRoot = $testRoot
    } |
        ConvertTo-Json -Depth 3 |
        Set-Content -LiteralPath $staleLockPath -Encoding UTF8

    $staleLock = Acquire-ExecutionLock -ProjectRoot $testRoot
    if (-not (Test-Path -LiteralPath $staleLock.LockPath -PathType Leaf)) {
        throw "A stale lock was not replaced safely."
    }
    $passed++
    Write-Host "[PASS] Stale lock replaced safely" -ForegroundColor Green

    Update-ApplicationHeartbeat `
        -ProjectRoot $testRoot `
        -ProcessStatus "Starting"

    $successfulCycle = (Get-Date).ToUniversalTime()
    Update-ApplicationHeartbeat `
        -ProjectRoot $testRoot `
        -ProcessStatus "Running" `
        -LastSuccessfulPollingCycle $successfulCycle

    $heartbeatPath = Join-Path $stateDirectory "health.json"
    $heartbeat = Get-Content -LiteralPath $heartbeatPath -Raw |
        ConvertFrom-Json
    if (
        [string]$heartbeat.ProcessStatus -ne "Running" -or
        [string]::IsNullOrWhiteSpace([string]$heartbeat.LastSuccessfulPollingCycle)
    ) {
        throw "Heartbeat status or last successful cycle was not recorded."
    }
    $passed++
    Write-Host "[PASS] Heartbeat created and updated" -ForegroundColor Green

    Update-ApplicationHeartbeat `
        -ProjectRoot $testRoot `
        -ProcessStatus "Recovering"
    $heartbeat = Get-Content -LiteralPath $heartbeatPath -Raw |
        ConvertFrom-Json
    if (
        [string]$heartbeat.ProcessStatus -ne "Recovering" -or
        [string]$heartbeat.LastSuccessfulPollingCycle -ne
            $successfulCycle.ToUniversalTime().ToString("o")
    ) {
        throw "Heartbeat recovery did not preserve the last successful cycle."
    }
    $passed++
    Write-Host "[PASS] Heartbeat preserves last success during recovery" `
        -ForegroundColor Green

    $expectedHeartbeatProperties = @(
        "TimestampUtc",
        "ProcessId",
        "ProcessStatus",
        "LastSuccessfulPollingCycle"
    )
    $actualHeartbeatProperties = @($heartbeat.PSObject.Properties.Name)
    if (
        @(
            Compare-Object `
                -ReferenceObject $expectedHeartbeatProperties `
                -DifferenceObject $actualHeartbeatProperties
        ).Count -ne 0
    ) {
        throw "Heartbeat contains unexpected fields."
    }
    $heartbeatText = Get-Content -LiteralPath $heartbeatPath -Raw
    foreach ($secretValue in @(
        "CONFIDENTIAL_TEST_BODY",
        "private.sender@example.test",
        "credential",
        "token",
        "password"
    )) {
        if ($heartbeatText.ToLowerInvariant().Contains(
                $secretValue.ToLowerInvariant()
            )) {
            throw "Heartbeat exposed sensitive test content."
        }
    }
    $passed++
    Write-Host "[PASS] Heartbeat contains only safe operational metadata" `
        -ForegroundColor Green

    . (Join-Path $projectRoot "src\main.ps1")
    function Test-OutlookConnection {
        param($Connection)
        return ($null -ne $Connection)
    }
    function Invoke-MonitoringCycle {
        param(
            $Inbox,
            $Namespace,
            $Configuration,
            [string]$ProjectRoot,
            [int]$Limit,
            [datetime]$CycleTimestamp,
            $AlertCache,
            [switch]$ApplyFlagging
        )
        return (New-MonitoringCycleSummary -CycleTimestamp $CycleTimestamp)
    }

    $script:heartbeatCycleObservations = @()
    $heartbeatSummaryAction = {
        param($Summary)
        $cycleHeartbeat = Get-Content -LiteralPath $heartbeatPath -Raw |
            ConvertFrom-Json
        $script:heartbeatCycleObservations += [PSCustomObject]@{
            CycleTimestamp = $Summary.CycleTimestamp.ToUniversalTime().ToString("o")
            HeartbeatCycle = [string]$cycleHeartbeat.LastSuccessfulPollingCycle
            ProcessStatus = [string]$cycleHeartbeat.ProcessStatus
        }
    }
    Start-ContinuousMonitoring `
        -Connection ([PSCustomObject]@{
            Inbox = [PSCustomObject]@{ StoreID = "synthetic-store" }
            Namespace = $null
        }) `
        -Configuration ([PSCustomObject]@{}) `
        -ProjectRoot $testRoot `
        -Limit 1 `
        -PollIntervalSeconds 1 `
        -CycleLimit 3 `
        -SummaryAction $heartbeatSummaryAction `
        -SleepAction { }

    if ($script:heartbeatCycleObservations.Count -ne 3) {
        throw "The heartbeat was not observed on all three synthetic cycles."
    }
    foreach ($observation in $script:heartbeatCycleObservations) {
        if (
            $observation.HeartbeatCycle -ne $observation.CycleTimestamp -or
            $observation.ProcessStatus -ne "Running"
        ) {
            throw "Heartbeat did not reflect a successful polling cycle."
        }
    }
    $successfulCycle = [datetime]$script:heartbeatCycleObservations[-1].CycleTimestamp
    $passed++
    Write-Host "[PASS] Heartbeat updates on each successful polling cycle" `
        -ForegroundColor Green

    Write-OperationalLog `
        -ProjectRoot $testRoot `
        -Event "PollingCycleCompleted" `
        -Status "Completed" `
        -Detail "Synthetic operational cycle"

    Write-OperationalLog `
        -ProjectRoot $testRoot `
        -Event "ApplicationStopped" `
        -Status "Stopped" `
        -Detail "Synthetic shutdown"

    $operationalFiles = @(
        Get-ChildItem -LiteralPath (Join-Path $testRoot "logs") `
            -Filter "operational-*.jsonl" `
            -File
    )
    $operationalContent = (
        $operationalFiles |
            ForEach-Object { Get-Content -LiteralPath $_.FullName -Raw }
    ) -join "`n"

    foreach ($secretValue in @(
        "CONFIDENTIAL_TEST_BODY",
        "private.sender@example.test",
        "credential",
        "token",
        "password"
    )) {
        if ($operationalContent.ToLowerInvariant().Contains(
                $secretValue.ToLowerInvariant()
            )) {
            throw "Operational log exposed sensitive information."
        }
    }
    $passed++
    Write-Host "[PASS] Operational log contains no sensitive test content" `
        -ForegroundColor Green

    Update-ApplicationHeartbeat `
        -ProjectRoot $testRoot `
        -ProcessStatus "Stopped"
    $heartbeat = Get-Content -LiteralPath $heartbeatPath -Raw |
        ConvertFrom-Json
    if (
        [string]$heartbeat.ProcessStatus -ne "Stopped" -or
        [string]$heartbeat.LastSuccessfulPollingCycle -ne
            $successfulCycle.ToUniversalTime().ToString("o")
    ) {
        throw "Graceful shutdown did not preserve the last successful cycle."
    }
    Release-ExecutionLock -ProjectRoot $testRoot
    $passed++
    Write-Host "[PASS] Graceful shutdown updates heartbeat and releases lock" `
        -ForegroundColor Green

    if ([System.IO.File]::ReadAllText($processedPath) -ne $processedBefore) {
        throw "Deployment controls changed processed email state."
    }
    if ([System.IO.File]::ReadAllText($notificationPath) -ne $notificationBefore) {
        throw "Deployment controls changed notification history."
    }
    $passed++
    Write-Host "[PASS] Existing state and notification history preserved" `
        -ForegroundColor Green

    $previewScript = Join-Path $projectRoot "scripts\previewScheduledTask.ps1"
    $previewOutput = & powershell.exe `
        -NoProfile `
        -ExecutionPolicy Bypass `
        -File $previewScript `
        -ProjectRoot $projectRoot `
        -PollIntervalSeconds 30 `
        -Limit 5 `
        2>&1

    $previewText = ($previewOutput | Out-String)
    if (
        $previewText -notmatch "OutlookEmailMonitor-Continuous" -or
        $previewText -notmatch "Interactive logged-on user" -or
        $previewText -notmatch "TASK_SCHEDULER_PREVIEW_ONLY"
    ) {
        throw "Task Scheduler preview did not show the required configuration."
    }
    $passed++
    Write-Host "[PASS] Task Scheduler preview does not register a task" `
        -ForegroundColor Green

    Write-Host "`nDeployment readiness tests passed: $passed" `
        -ForegroundColor Green
}
finally {
    Release-ExecutionLock -ProjectRoot $testRoot
    if (Test-Path -LiteralPath $testRoot) {
        Remove-Item -LiteralPath $testRoot -Recurse -Force
    }
}
