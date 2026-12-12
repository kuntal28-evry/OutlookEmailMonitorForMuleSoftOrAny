$script:ExecutionMutex = $null
$script:ExecutionLockPath = $null


function Get-ExecutionLockPath {
    param([string]$ProjectRoot)
    return Join-Path $ProjectRoot "state\monitor.lock"
}


function Get-ExecutionMutexName {
    param([string]$ProjectRoot)

    $resolvedRoot = [System.IO.Path]::GetFullPath($ProjectRoot)
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $bytes = [System.Text.Encoding]::UTF8.GetBytes($resolvedRoot.ToLowerInvariant())
        $hash = [BitConverter]::ToString($sha.ComputeHash($bytes)).Replace("-", "")
        return "Global\OutlookEmailMonitor-" + $hash.Substring(0, 32)
    }
    finally {
        $sha.Dispose()
    }
}


function Test-LockOwnerRunning {
    param([object]$LockRecord)

    if ($null -eq $LockRecord -or [string]::IsNullOrWhiteSpace([string]$LockRecord.Pid)) {
        return $false
    }

    try {
        $process = Get-Process -Id ([int]$LockRecord.Pid) -ErrorAction Stop
        $lockMachine = [string]$LockRecord.Machine
        if (
            -not [string]::IsNullOrWhiteSpace($lockMachine) -and
            -not [string]::Equals(
                $lockMachine,
                $env:COMPUTERNAME,
                [System.StringComparison]::OrdinalIgnoreCase
            )
        ) {
            return $false
        }
        return $true
    }
    catch {
        return $false
    }
}


function Acquire-ExecutionLock {
    param([Parameter(Mandatory = $true)][string]$ProjectRoot)

    $resolvedRoot = [System.IO.Path]::GetFullPath($ProjectRoot)
    $stateDirectory = Join-Path $resolvedRoot "state"
    if (-not (Test-Path -LiteralPath $stateDirectory -PathType Container)) {
        New-Item -ItemType Directory -Path $stateDirectory -Force |
            Out-Null
    }

    $lockPath = Get-ExecutionLockPath -ProjectRoot $resolvedRoot
    if (Test-Path -LiteralPath $lockPath -PathType Leaf) {
        try {
            $existingLock = Get-Content -LiteralPath $lockPath -Raw -ErrorAction Stop |
                ConvertFrom-Json -ErrorAction Stop
        }
        catch {
            $existingLock = $null
        }

        if (Test-LockOwnerRunning -LockRecord $existingLock) {
            throw [System.InvalidOperationException]::new(
                "OutlookEmailMonitor is already running (active lock detected)."
            )
        }

        Remove-Item -LiteralPath $lockPath -Force -ErrorAction SilentlyContinue
    }

    $mutexName = Get-ExecutionMutexName -ProjectRoot $resolvedRoot
    $mutex = [System.Threading.Mutex]::new($false, $mutexName)
    $acquired = $false

    try {
        $acquired = $mutex.WaitOne(0)
    }
    catch [System.Threading.AbandonedMutexException] {
        $acquired = $true
    }

    if (-not $acquired) {
        $mutex.Dispose()
        throw [System.InvalidOperationException]::new(
            "OutlookEmailMonitor is already running in this Windows session."
        )
    }

    $lockRecord = [PSCustomObject]@{
        Pid = [int]$PID
        Machine = [string]$env:COMPUTERNAME
        StartedAtUtc = (Get-Date).ToUniversalTime().ToString("o")
        ProjectRoot = $resolvedRoot
    }

    $temporaryPath = "$lockPath.tmp"
    $lockRecord |
        ConvertTo-Json -Depth 3 |
        Set-Content -LiteralPath $temporaryPath -Encoding UTF8
    Move-Item -LiteralPath $temporaryPath -Destination $lockPath -Force

    $script:ExecutionMutex = $mutex
    $script:ExecutionLockPath = $lockPath

    return [PSCustomObject]@{
        Mutex = $mutex
        LockPath = $lockPath
    }
}


function Release-ExecutionLock {
    param([string]$ProjectRoot)

    if (
        -not [string]::IsNullOrWhiteSpace($script:ExecutionLockPath) -and
        (Test-Path -LiteralPath $script:ExecutionLockPath -PathType Leaf)
    ) {
        try {
            Remove-Item `
                -LiteralPath $script:ExecutionLockPath `
                -Force `
                -ErrorAction Stop
        }
        catch {
            Write-Warning "Execution lock file could not be removed."
        }
    }

    if ($null -ne $script:ExecutionMutex) {
        try {
            $script:ExecutionMutex.ReleaseMutex()
        }
        catch {
            Write-Warning "Execution mutex release failed."
        }

        $script:ExecutionMutex.Dispose()
        $script:ExecutionMutex = $null
    }

    $script:ExecutionLockPath = $null
}


function Write-OperationalLog {
    param(
        [Parameter(Mandatory = $true)][string]$ProjectRoot,
        [Parameter(Mandatory = $true)][string]$Event,
        [string]$Status = "Info",
        [string]$Detail = ""
    )

    try {
        $logDirectory = Join-Path $ProjectRoot "logs"
        if (-not (Test-Path `
                    -LiteralPath $logDirectory `
                    -PathType Container `
                    -ErrorAction Stop)) {
            New-Item `
                -ItemType Directory `
                -Path $logDirectory `
                -Force `
                -ErrorAction Stop |
                Out-Null
        }

        $record = [PSCustomObject]@{
            TimestampUtc = (Get-Date).ToUniversalTime().ToString("o")
            ProcessId = [int]$PID
            Event = $Event
            Status = $Status
            Detail = $Detail
        }

        $logPath = Join-Path $logDirectory (
            "operational-" + (Get-Date).ToString("yyyy-MM-dd") + ".jsonl"
        )
        ($record | ConvertTo-Json -Depth 4 -Compress) |
            Add-Content `
                -LiteralPath $logPath `
                -Encoding UTF8 `
                -ErrorAction Stop
    }
    catch {
        Write-Warning "Operational log write failed."
    }
}


function Update-ApplicationHeartbeat {
    param(
        [Parameter(Mandatory = $true)][string]$ProjectRoot,
        [Parameter(Mandatory = $true)][ValidateSet(
            "Starting",
            "Running",
            "Recovering",
            "Stopped"
        )][string]$ProcessStatus,
        [Nullable[datetime]]$LastSuccessfulPollingCycle = $null
    )

    $stateDirectory = Join-Path $ProjectRoot "state"
    if (-not (Test-Path -LiteralPath $stateDirectory -PathType Container)) {
        New-Item -ItemType Directory -Path $stateDirectory -Force |
            Out-Null
    }

    $timestamp = (Get-Date).ToUniversalTime().ToString("o")
    $heartbeatPath = Join-Path $stateDirectory "health.json"
    $lastCycle = $null
    if ($null -ne $LastSuccessfulPollingCycle) {
        $lastCycle = $LastSuccessfulPollingCycle.ToUniversalTime().ToString("o")
    }
    elseif (Test-Path -LiteralPath $heartbeatPath -PathType Leaf) {
        $existingHeartbeat = Get-Content -LiteralPath $heartbeatPath -Raw |
            ConvertFrom-Json -ErrorAction Stop
        if (
            $null -ne $existingHeartbeat.LastSuccessfulPollingCycle -and
            -not [string]::IsNullOrWhiteSpace(
                [string]$existingHeartbeat.LastSuccessfulPollingCycle
            )
        ) {
            $lastCycle = [string]$existingHeartbeat.LastSuccessfulPollingCycle
        }
    }

    $heartbeat = [PSCustomObject]@{
        TimestampUtc = $timestamp
        ProcessId = [int]$PID
        ProcessStatus = $ProcessStatus
        LastSuccessfulPollingCycle = $lastCycle
    }

    $temporaryPath = "$heartbeatPath.tmp"

    $heartbeat |
        ConvertTo-Json -Depth 4 |
        Set-Content -LiteralPath $temporaryPath -Encoding UTF8

    Move-Item -LiteralPath $temporaryPath -Destination $heartbeatPath -Force
}
