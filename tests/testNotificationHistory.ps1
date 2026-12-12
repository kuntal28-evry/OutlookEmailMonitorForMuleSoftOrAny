Write-Host "`nStarting Notification History Tests..." -ForegroundColor Cyan

$projectRoot = Split-Path -Parent $PSScriptRoot
$testRoot = Join-Path ([System.IO.Path]::GetTempPath()) (
    "OutlookEmailMonitor-Notifications-" + [guid]::NewGuid().ToString()
)
$stateDirectory = Join-Path $testRoot "state"
$processedStatePath = Join-Path $stateDirectory "processedEmails.json"
$historyPath = Join-Path $stateDirectory "notificationHistory.json"
$passed = 0

try {
    New-Item -ItemType Directory -Path $stateDirectory -Force |
        Out-Null

    [PSCustomObject]@{
        processedEntryIds = @("LEGACY-ENTRY-001")
        processedIdentifiers = @("InternetMessageId:<legacy@example.test>")
    } |
        ConvertTo-Json -Depth 5 |
        Set-Content -LiteralPath $processedStatePath -Encoding UTF8

    . (Join-Path $projectRoot "src\actions\notification.ps1")

    $history = Get-NotificationHistory -ProjectRoot $testRoot
    if ($history.notifications.Count -ne 0) {
        throw "A missing notification history was not initialized safely."
    }
    $passed++
    Write-Host "[PASS] Missing history is compatible with existing state" `
        -ForegroundColor Green

    $failureEmail = [PSCustomObject]@{
        InternetMessageId = "<notification-test@example.test>"
        StoreID = "store-one"
        EntryID = "entry-one"
        SenderEmailAddress = "synthetic@example.test"
        Subject = "Synthetic failure"
        ReceivedTime = Get-Date
        Body = "Synthetic private body"
    }
    $failureClassification = [PSCustomObject]@{
        Status = "FAILURE"
        Reason = "Synthetic failure reason"
        MatchedFailures = @("Job execution failed")
        MatchedSuccesses = @()
        MatchedRecoveries = @("Retry succeeded")
    }

    $templateDirectory = Join-Path $testRoot "config"
    New-Item -ItemType Directory -Path $templateDirectory -Force |
        Out-Null
    [PSCustomObject]@{
        templates = @(
            [PSCustomObject]@{
                id = "TEMPLATE001"
                enabled = $true
                subject = "[MONITORING ALERT] {Status} - {JobName}"
                body = "Classification: {Status}`nRecovery Information: {RecoveryStatus}"
            }
        )
    } |
        ConvertTo-Json -Depth 5 |
        Set-Content -LiteralPath (Join-Path $templateDirectory "templates.json") `
            -Encoding UTF8

    $attempt = Start-FailureNotification `
        -Email $failureEmail `
        -Classification $failureClassification `
        -ProjectRoot $testRoot
    if ($attempt.Status -ne "Pending") {
        throw "A new failure notification was not marked Pending."
    }
    $passed++
    Write-Host "[PASS] Failure notification starts Pending" -ForegroundColor Green

    $alert = New-FailureAlert `
        -Email $failureEmail `
        -Classification $failureClassification `
        -JobName "CustomerSync" `
        -ProjectRoot $testRoot

    if (
        $alert.Body -notmatch "Classification: FAILURE" -or
        $alert.Body -notmatch "Retry succeeded"
    ) {
        throw "Notification content did not include failure and recovery information."
    }
    $passed++
    Write-Host "[PASS] Notification content includes recovery information" `
        -ForegroundColor Green

    Complete-FailureNotification `
        -Identifier $attempt.Identifier `
        -ProjectRoot $testRoot

    $completedHistory = Get-NotificationHistory -ProjectRoot $testRoot
    $completed = Find-NotificationRecord `
        -Notifications @($completedHistory.notifications) `
        -Identifier $attempt.Identifier
    if ([string]$completed.status -ne "Generated") {
        throw "A logged notification was not marked Generated."
    }
    $passed++
    Write-Host "[PASS] Notification is Generated only after successful completion" `
        -ForegroundColor Green

    $duplicate = Start-FailureNotification `
        -Email $failureEmail `
        -Classification $failureClassification `
        -ProjectRoot $testRoot
    if ([string]$duplicate.Status -ne "Suppressed as duplicate") {
        throw "A repeated failure notification was not suppressed."
    }
    $passed++
    Write-Host "[PASS] Duplicate notification is suppressed" -ForegroundColor Green

    $historyWithSuppression = Get-NotificationHistory -ProjectRoot $testRoot
    $suppressionRecorded = $false
    foreach ($record in @($historyWithSuppression.notifications)) {
        if ([string]$record.status -eq "Suppressed as duplicate") {
            $suppressionRecorded = $true
        }
    }
    if (-not $suppressionRecorded) {
        throw "Duplicate suppression was not recorded in notification history."
    }
    $passed++
    Write-Host "[PASS] Suppressed duplicate status is tracked" -ForegroundColor Green

    $interruptedEmail = [PSCustomObject]@{
        InternetMessageId = "<notification-interrupted@example.test>"
        StoreID = "store-interrupted"
        EntryID = "entry-interrupted"
    }
    $interruptedAttempt = Start-FailureNotification `
        -Email $interruptedEmail `
        -Classification $failureClassification `
        -ProjectRoot $testRoot
    $interruptedRetry = Start-FailureNotification `
        -Email $interruptedEmail `
        -Classification $failureClassification `
        -ProjectRoot $testRoot
    if ([string]$interruptedRetry.Status -ne "Pending") {
        throw "An interrupted Pending notification was not retriable."
    }
    Complete-FailureNotification `
        -Identifier $interruptedRetry.Identifier `
        -ProjectRoot $testRoot
    $interruptedHistory = Get-NotificationHistory -ProjectRoot $testRoot
    $interruptedRecord = Find-NotificationRecord `
        -Notifications @($interruptedHistory.notifications) `
        -Identifier $interruptedAttempt.Identifier
    if ([string]$interruptedRecord.status -ne "Generated") {
        throw "A retried Pending notification was not completed."
    }
    $passed++
    Write-Host "[PASS] Interrupted Pending notification can be retried" `
        -ForegroundColor Green

    $failedEmail = [PSCustomObject]@{
        InternetMessageId = "<notification-failure@example.test>"
        StoreID = "store-two"
        EntryID = "entry-two"
    }
    $failedAttempt = Start-FailureNotification `
        -Email $failedEmail `
        -Classification $failureClassification `
        -ProjectRoot $testRoot

    Fail-FailureNotification `
        -Identifier $failedAttempt.Identifier `
        -ProjectRoot $testRoot

    $failedHistory = Get-NotificationHistory -ProjectRoot $testRoot
    $failedRecord = Find-NotificationRecord `
        -Notifications @($failedHistory.notifications) `
        -Identifier $failedAttempt.Identifier
    if ([string]$failedRecord.status -ne "Failed") {
        throw "A failed notification was not marked Failed."
    }
    $passed++
    Write-Host "[PASS] Notification generation or logging failure remains Failed" `
        -ForegroundColor Green

    $retried = Start-FailureNotification `
        -Email $failedEmail `
        -Classification $failureClassification `
        -ProjectRoot $testRoot
    if ([string]$retried.Status -ne "Pending") {
        throw "A failed notification was not retriable."
    }
    $passed++
    Write-Host "[PASS] Failed notification can be retried" -ForegroundColor Green

    foreach ($status in @("SUCCESS", "UNKNOWN")) {
        $classification = [PSCustomObject]@{
            Status = $status
            Reason = "Synthetic non-failure"
        }
        $suppressed = Start-FailureNotification `
            -Email $failedEmail `
            -Classification $classification `
            -ProjectRoot $testRoot
        if ([string]$suppressed.Status -ne "NOT_APPLICABLE") {
            throw "$status unexpectedly created notification history."
        }
        $passed++
        Write-Host "[PASS] $status notification is suppressed" -ForegroundColor Green
    }

    $missingEmail = [PSCustomObject]@{
        InternetMessageId = ""
        StoreID = ""
        EntryID = ""
    }
    $missingRejected = $false
    try {
        Start-FailureNotification `
            -Email $missingEmail `
            -Classification $failureClassification `
            -ProjectRoot $testRoot |
            Out-Null
    }
    catch [System.ArgumentException] {
        $missingRejected = $true
    }
    if (-not $missingRejected) {
        throw "Missing notification identifiers were not rejected."
    }
    $passed++
    Write-Host "[PASS] Missing reliable identifiers are rejected" -ForegroundColor Green

    if (-not (Test-Path -LiteralPath $processedStatePath)) {
        throw "Existing processed email state was removed."
    }
    $processedJson = Get-Content -LiteralPath $processedStatePath -Raw
    if ($processedJson -notmatch "LEGACY-ENTRY-001") {
        throw "Existing processed email state compatibility was damaged."
    }
    $passed++
    Write-Host "[PASS] Existing processed email state remains unchanged" `
        -ForegroundColor Green

    Write-Host "`nNotification history tests passed: $passed" -ForegroundColor Green
}
finally {
    if (Test-Path -LiteralPath $testRoot) {
        Remove-Item -LiteralPath $testRoot -Recurse -Force
    }
}
