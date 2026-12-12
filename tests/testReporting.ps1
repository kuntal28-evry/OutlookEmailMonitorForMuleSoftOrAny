Write-Host "`nStarting Reporting Tests..." -ForegroundColor Cyan

$projectRoot = Split-Path -Parent $PSScriptRoot
$testRoot = Join-Path ([System.IO.Path]::GetTempPath()) (
    "OutlookEmailMonitor-Reporting-" + [guid]::NewGuid().ToString()
)
$logsDirectory = Join-Path $testRoot "logs"
$stateDirectory = Join-Path $testRoot "state"
$reportDate = [datetime]"2026-01-10"
$passed = 0

try {
    New-Item -ItemType Directory -Path $logsDirectory -Force |
        Out-Null
    New-Item -ItemType Directory -Path $stateDirectory -Force |
        Out-Null

    . (Join-Path $projectRoot "src\reporting\reporting.ps1")

    $emptySummary = Get-DailyMonitoringSummary `
        -ProjectRoot $testRoot `
        -ReportDate $reportDate
    if (
        $emptySummary.TotalEmailsProcessed -ne 0 -or
        $emptySummary.InvalidJsonlEntries -ne 0 -or
        $emptySummary.DataQualityIssues.Count -eq 0
    ) {
        throw "Empty log folder was not reported safely."
    }
    $passed++
    Write-Host "[PASS] Empty log folder reported safely" -ForegroundColor Green

    $logPath = Join-Path $logsDirectory "monitoring-2026-01-10.jsonl"
    $validEntries = @(
        [PSCustomObject]@{
            TimestampUtc = "2026-01-10T08:00:00Z"
            Sender = "private.sender@example.test"
            Classification = "SUCCESS"
            Reason = "Job completed"
            MatchedConditions = @("Job completed successfully")
            AlertGenerated = $false
            ErrorMessage = ""
        },
        [PSCustomObject]@{
            TimestampUtc = "2026-01-10T09:00:00Z"
            Sender = "private.sender@example.test"
            Classification = "UNKNOWN"
            Reason = "No final status confirmed"
            MatchedConditions = @()
            AlertGenerated = $false
            RecoveryInformation = @("Retry succeeded")
            ErrorMessage = ""
        },
        [PSCustomObject]@{
            TimestampUtc = "2026-01-10T10:00:00Z"
            Sender = "private.sender@example.test"
            Classification = "FAILURE"
            Reason = "A configured failure condition matched."
            MatchedFailures = @("Job execution failed")
            MatchedConditions = @("Job execution failed")
            MatchedRecoveries = @("Retry succeeded")
            AlertGenerated = $true
            ErrorMessage = ""
        },
        [PSCustomObject]@{
            TimestampUtc = "2026-01-10T11:00:00Z"
            Sender = "[redacted]"
            Classification = "FAILURE"
            Reason = "Synthetic processing error"
            MatchedConditions = @()
            AlertGenerated = $false
            ErrorMessage = "Synthetic processing error"
        }
    )

    $lineText = @()
    foreach ($entry in $validEntries) {
        $lineText += ($entry | ConvertTo-Json -Depth 5 -Compress)
    }
    $lineText += "{ invalid json"
    Set-Content -LiteralPath $logPath -Value $lineText -Encoding UTF8

    $notificationHistoryPath =
        Join-Path $stateDirectory "notificationHistory.json"
    [PSCustomObject]@{
        notifications = @(
            [PSCustomObject]@{
                identifier = "InternetMessageId:<private-message@example.test>"
                status = "Generated"
                generatedAt = "2026-01-10T10:05:00Z"
                updatedAt = "2026-01-10T10:05:00Z"
                templateId = "TEMPLATE001"
                reason = "A configured failure condition matched."
            },
            [PSCustomObject]@{
                identifier = "StoreID:private-store|EntryID:private-entry"
                status = "Failed"
                generatedAt = $null
                updatedAt = "2026-01-10T11:05:00Z"
                templateId = "TEMPLATE001"
                reason = "Synthetic processing error"
            },
            [PSCustomObject]@{
                identifier = "InternetMessageId:<suppressed@example.test>"
                status = "Suppressed as duplicate"
                generatedAt = $null
                updatedAt = "2026-01-10T12:05:00Z"
                templateId = "TEMPLATE001"
                reason = "Repeated failure"
            }
        )
    } |
        ConvertTo-Json -Depth 5 |
        Set-Content -LiteralPath $notificationHistoryPath -Encoding UTF8

    $processedStatePath =
        Join-Path $stateDirectory "processedEmails.json"
    [PSCustomObject]@{
        processedEntryIds = @("LEGACY-PRIVATE-ENTRY")
        processedIdentifiers = @("InternetMessageId:<private-state@example.test>")
    } |
        ConvertTo-Json -Depth 5 |
        Set-Content -LiteralPath $processedStatePath -Encoding UTF8

    $sourceHashes = @{}
    foreach ($sourcePath in @(
        $logPath,
        $processedStatePath,
        $notificationHistoryPath
    )) {
        $sourceHashes[$sourcePath] =
            (Get-FileHash -LiteralPath $sourcePath -Algorithm SHA256).Hash
    }

    $summary = Get-DailyMonitoringSummary `
        -ProjectRoot $testRoot `
        -ReportDate $reportDate

    if (
        $summary.TotalEmailsProcessed -ne 4 -or
        $summary.SUCCESSCount -ne 1 -or
        $summary.FAILURECount -ne 2 -or
        $summary.UNKNOWNCount -ne 1 -or
        $summary.AlertsGenerated -ne 1 -or
        $summary.ProcessingErrors -ne 1 -or
        $summary.InvalidJsonlEntries -ne 1
    ) {
        throw "Daily summary did not aggregate the fixture correctly."
    }
    $passed++
    Write-Host "[PASS] Multiple entries, classifications and invalid JSONL counted" `
        -ForegroundColor Green

    $failureReport = Get-FailureReport `
        -ProjectRoot $testRoot `
        -ReportDate $reportDate

    if (
        $failureReport.Failures.Count -ne 2 -or
        $failureReport.Failures[0].MatchedFailureConditions -ne "Job execution failed" -or
        $failureReport.Failures[0].RecoveryInformation -ne "Retry succeeded"
    ) {
        throw "Failure report did not include matched failures or recovery."
    }
    $passed++
    Write-Host "[PASS] FAILURE report includes timestamp, conditions and recovery" `
        -ForegroundColor Green

    $notificationReport = Get-NotificationHistoryReport `
        -ProjectRoot $testRoot `
        -ReportDate $reportDate

    if (
        $notificationReport.Notifications.Count -ne 3 -or
        $notificationReport.Notifications[0].Status -ne "Generated"
    ) {
        throw "Notification history report did not read the actual state schema."
    }
    $passed++
    Write-Host "[PASS] Notification history report read actual state schema" `
        -ForegroundColor Green

    $missingHistoryRoot = Join-Path $testRoot "missing-history"
    New-Item -ItemType Directory -Path $missingHistoryRoot -Force |
        Out-Null
    New-Item -ItemType Directory -Path (Join-Path $missingHistoryRoot "logs") -Force |
        Out-Null

    $missingHistoryReport = Get-NotificationHistoryReport `
        -ProjectRoot $missingHistoryRoot `
        -ReportDate $reportDate
    if (
        $missingHistoryReport.Notifications.Count -ne 0 -or
        $missingHistoryReport.DataQualityIssues.Count -eq 0
    ) {
        throw "Missing notification history was not handled safely."
    }
    $passed++
    Write-Host "[PASS] Missing notification history reported safely" `
        -ForegroundColor Green

    $exportResult = Export-DailyMonitoringReports `
        -ProjectRoot $testRoot `
        -ReportDate $reportDate

    foreach ($exportPath in @(
        $exportResult.JsonPath,
        $exportResult.SummaryCsvPath,
        $exportResult.FailuresCsvPath,
        $exportResult.NotificationsCsvPath
    )) {
        if (-not (Test-Path -LiteralPath $exportPath -PathType Leaf)) {
            throw "Expected report export was not created: $exportPath"
        }
    }
    $passed++
    Write-Host "[PASS] JSON and CSV report exports created" -ForegroundColor Green

    $jsonContent = Get-Content `
        -LiteralPath $exportResult.JsonPath `
        -Raw
    $csvContent = (
        Get-Content -LiteralPath $exportResult.SummaryCsvPath -Raw
    ) + (
        Get-Content -LiteralPath $exportResult.FailuresCsvPath -Raw
    ) + (
        Get-Content -LiteralPath $exportResult.NotificationsCsvPath -Raw
    )

    foreach ($sensitiveValue in @(
        "private.sender@example.test",
        "private-message@example.test",
        "private-store",
        "private-entry",
        "private-state@example.test",
        "CONFIDENTIAL_TEST_BODY"
    )) {
        if (
            $jsonContent.Contains($sensitiveValue) -or
            $csvContent.Contains($sensitiveValue)
        ) {
            throw "Report export exposed sensitive or unnecessary data."
        }
    }
    $passed++
    Write-Host "[PASS] Sender addresses, identifiers and sensitive values redacted" `
        -ForegroundColor Green

    foreach ($sourcePath in $sourceHashes.Keys) {
        $currentHash =
            (Get-FileHash -LiteralPath $sourcePath -Algorithm SHA256).Hash
        if ($sourceHashes[$sourcePath] -ne $currentHash) {
            throw "Reporting modified an existing source file."
        }
    }
    $passed++
    Write-Host "[PASS] Original logs and state files remain unchanged" `
        -ForegroundColor Green

    Write-Host "`nReporting tests passed: $passed" -ForegroundColor Green
}
finally {
    if (Test-Path -LiteralPath $testRoot) {
        Remove-Item -LiteralPath $testRoot -Recurse -Force
    }
}
