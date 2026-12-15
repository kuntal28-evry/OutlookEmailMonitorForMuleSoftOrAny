$ErrorActionPreference = "Stop"
$projectRoot = Split-Path -Parent $PSScriptRoot
$testRoot = Join-Path ([System.IO.Path]::GetTempPath()) (
    "OutlookEmailMonitor-GeneralDashboardStartup-" +
    [guid]::NewGuid().ToString("N")
)
$launcherPath = Join-Path $projectRoot "scripts\openGeneralFailureDashboard.ps1"
$script:passed = 0


function Assert-GeneralDashboardStartup {

    param(
        [bool]$Condition,
        [string]$Name
    )

    if (-not $Condition) {
        throw "FAILED: $Name"
    }

    $script:passed++
    Write-Host "PASS: $Name"
}


function Invoke-GeneralDashboardInitialization {

    param(
        [Parameter(Mandatory = $true)]
        [string]$Root
    )

    $moduleDirectories = @(
        "src\engine",
        "src\reporting"
    )
    foreach ($directory in $moduleDirectories) {
        New-Item `
            -ItemType Directory `
            -Path (Join-Path $Root $directory) `
            -Force |
            Out-Null
    }
    foreach ($relativePath in @(
            "src\engine\deduplication.ps1",
            "src\reporting\incidentReporting.ps1",
            "src\reporting\failureEmailTracking.ps1",
            "src\reporting\generalFailureDashboardScan.ps1"
        )) {
        Copy-Item `
            -LiteralPath (Join-Path $projectRoot $relativePath) `
            -Destination (Join-Path $Root $relativePath) `
            -Force
    }

    $command = @"
`$ErrorActionPreference = 'Stop'
& '$($launcherPath.Replace("'", "''"))' -ProjectRoot '$($Root.Replace("'", "''"))' -InitializeOnly
"@
    $encoded = [Convert]::ToBase64String(
        [System.Text.Encoding]::Unicode.GetBytes($command)
    )
    $previousErrorPreference = $ErrorActionPreference
    $ErrorActionPreference = "Continue"
    try {
        $output = @(
            & powershell.exe `
                -NoProfile `
                -ExecutionPolicy Bypass `
                -EncodedCommand $encoded `
                2>&1
        )
    }
    finally {
        $ErrorActionPreference = $previousErrorPreference
    }
    return [PSCustomObject]@{
        ExitCode = $LASTEXITCODE
        Output = ($output | Out-String)
    }
}


try {
    New-Item -ItemType Directory -Path $testRoot -Force | Out-Null

    $missingRoot = Join-Path $testRoot "missing"
    New-Item -ItemType Directory -Path $missingRoot -Force | Out-Null
    $missingResult = Invoke-GeneralDashboardInitialization -Root $missingRoot
    Assert-GeneralDashboardStartup `
        -Condition (
            $missingResult.ExitCode -eq 0 -and
            $missingResult.Output.Contains(
                "GENERAL_FAILURE_DASHBOARD_INITIALIZED|0"
            )
        ) `
        -Name "Launcher initialization safely handles missing failure tracking data"

    $validRoot = Join-Path $testRoot "valid"
    $registerDirectory = Join-Path $validRoot "reports\failure-emails"
    New-Item -ItemType Directory -Path $registerDirectory -Force | Out-Null
    $failureRecord = [PSCustomObject]@{
        SchemaVersion = 1
        ReliableReference = "MAIL-AAAAAAAAAAAAAAAAAAAAAAAA"
        ReceivedTime = "2026-12-12T08:15:16.1234567Z"
        ReceivedTimeStatus = "Available"
        ProcessedAt = "2026-12-12T08:45:16.7654321Z"
        SenderDisplayName = "Synthetic Sender"
        SenderEmailAddress = "[REDACTED]"
        Subject = "Synthetic startup failure"
        Application = "Synthetic App"
        SourceId = "synthetic-source"
        Classification = "FAILURE"
        FailureReason = "Synthetic failure"
        ErrorCode = "500"
        ErrorMessage = "Synthetic service failure"
        MatchedFailureConditions = @("Synthetic failure")
        IncidentId = ""
        NotificationStatus = "Unavailable"
    }
    [System.IO.File]::WriteAllText(
        (Join-Path $registerDirectory "2026-12-12.jsonl"),
        (ConvertTo-Json -InputObject $failureRecord -Compress) +
            [Environment]::NewLine,
        [System.Text.UTF8Encoding]::new($false)
    )

    $validResult = Invoke-GeneralDashboardInitialization -Root $validRoot
    Assert-GeneralDashboardStartup `
        -Condition (
            $validResult.ExitCode -eq 0 -and
            $validResult.Output.Contains(
                "GENERAL_FAILURE_DASHBOARD_INITIALIZED|1"
            )
        ) `
        -Name "Launcher loads tracking dependencies before reading persisted failure records"

    $tcpListener = [System.Net.Sockets.TcpListener]::new(
        [System.Net.IPAddress]::Loopback,
        0
    )
    $tcpListener.Start()
    $port = ([System.Net.IPEndPoint]$tcpListener.LocalEndpoint).Port
    $tcpListener.Stop()
    $serverOutputPath = Join-Path $testRoot "dashboard-server.out.txt"
    $serverErrorPath = Join-Path $testRoot "dashboard-server.err.txt"
    $scanCountPath = Join-Path $testRoot "scan-count.txt"
    $escapedLauncherPath = $launcherPath.Replace("'", "''")
    $escapedValidRoot = $validRoot.Replace("'", "''")
    $escapedScanCountPath = $scanCountPath.Replace("'", "''")
    $serverCommand = @"
`$scanAction = {
    param(`$root, `$now)
    `$count = 0
    if (Test-Path -LiteralPath '$escapedScanCountPath' -PathType Leaf) {
        `$count = [int][System.IO.File]::ReadAllText('$escapedScanCountPath')
    }
    `$count++
    [System.IO.File]::WriteAllText('$escapedScanCountPath', [string]`$count)
    return [PSCustomObject]@{
        Processed = 0
        Failure = 0
        ProcessingErrors = 0
        CycleErrors = 0
        OutOfWindowSkipped = 0
    }
}
& '$escapedLauncherPath' -ProjectRoot '$escapedValidRoot' -Port $port -NoBrowser -ScanAction `$scanAction
"@
    $encodedServerCommand = [Convert]::ToBase64String(
        [System.Text.Encoding]::Unicode.GetBytes($serverCommand)
    )
    $serverArguments = @(
        "-NoProfile",
        "-ExecutionPolicy Bypass",
        "-EncodedCommand $encodedServerCommand"
    )
    $serverProcess = Start-Process `
        -FilePath "powershell.exe" `
        -ArgumentList $serverArguments `
        -PassThru `
        -RedirectStandardOutput $serverOutputPath `
        -RedirectStandardError $serverErrorPath
    $dashboardResponse = $null
    try {
        for ($attempt = 0; $attempt -lt 40 -and $null -eq $dashboardResponse; $attempt++) {
            if ($serverProcess.HasExited) {
                break
            }
            try {
                $dashboardResponse = Invoke-WebRequest `
                    -Uri "http://127.0.0.1:$port/" `
                    -UseBasicParsing `
                    -TimeoutSec 2
            }
            catch {
                Start-Sleep -Milliseconds 250
            }
        }
        $serverOutput = ""
        if (Test-Path -LiteralPath $serverOutputPath -PathType Leaf) {
            $serverOutput = Get-Content -LiteralPath $serverOutputPath -Raw
        }
        $serverErrors = ""
        if (Test-Path -LiteralPath $serverErrorPath -PathType Leaf) {
            $serverErrors = Get-Content -LiteralPath $serverErrorPath -Raw
        }
        Assert-GeneralDashboardStartup `
            -Condition (
                $null -ne $dashboardResponse -and
                $dashboardResponse.StatusCode -eq 200 -and
                $dashboardResponse.Content.Contains("General Failure Dashboard") -and
                $dashboardResponse.Content.Contains("Synthetic startup failure") -and
                $dashboardResponse.Content.Contains("Refresh / Scan Inbox") -and
                $dashboardResponse.Content.Contains("Recent Inbox scan succeeded") -and
                [int][System.IO.File]::ReadAllText($scanCountPath) -eq 1 -and
                $serverOutput.Contains("General failure dashboard: http://127.0.0.1:$port/")
            ) `
            -Name "Dashboard startup scans before serving persisted records and exposes a scan action"

        $actionToken = [string](
            Get-Content `
                -LiteralPath (Join-Path $validRoot "state\generalFailureReviewState.json") `
                -Raw |
                ConvertFrom-Json
        ).ActionToken
        $scanResponse = Invoke-WebRequest `
            -Uri "http://127.0.0.1:$port/scan" `
            -Method Post `
            -UseBasicParsing `
            -Headers @{ Origin = "http://127.0.0.1:$port" } `
            -ContentType "application/json" `
            -Body (ConvertTo-Json -Compress -InputObject @{
                actionToken = $actionToken
            })
        $scanResponseBody = $scanResponse.Content | ConvertFrom-Json
        $refreshedResponse = Invoke-WebRequest `
            -Uri "http://127.0.0.1:$port/" `
            -UseBasicParsing
        Assert-GeneralDashboardStartup `
            -Condition (
                $scanResponse.StatusCode -eq 200 -and
                $scanResponseBody.status -eq "Succeeded" -and
                [int][System.IO.File]::ReadAllText($scanCountPath) -eq 2 -and
                $refreshedResponse.Content.Contains("Last successful scan")
            ) `
            -Name "Manual Refresh / Scan Inbox invokes the scan workflow and refreshes the report"
    }
    finally {
        if (-not $serverProcess.HasExited) {
            Stop-Process -Id $serverProcess.Id -Force
            $serverProcess.WaitForExit()
        }
    }

    $invalidRoot = Join-Path $testRoot "invalid"
    $invalidDirectory = Join-Path $invalidRoot "reports\failure-emails"
    New-Item -ItemType Directory -Path $invalidDirectory -Force | Out-Null
    [System.IO.File]::WriteAllText(
        (Join-Path $invalidDirectory "2026-12-12.jsonl"),
        "{ malformed JSON" + [Environment]::NewLine,
        [System.Text.UTF8Encoding]::new($false)
    )
    $invalidResult = Invoke-GeneralDashboardInitialization -Root $invalidRoot
    Assert-GeneralDashboardStartup `
        -Condition (
            $invalidResult.ExitCode -ne 0 -and
            $invalidResult.Output.Contains(
                "persisted failure register is unavailable or incomplete"
            )
        ) `
        -Name "Invalid persisted tracking data produces a controlled startup error"

    Write-Host "`nGeneral failure dashboard startup tests passed: $script:passed"
}
finally {
    if (Test-Path -LiteralPath $testRoot -PathType Container) {
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
        Remove-Item -LiteralPath $testRoot -Recurse -Force
    }
}
