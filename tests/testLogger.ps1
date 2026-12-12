
$projectRoot = Split-Path -Parent $PSScriptRoot

. (Join-Path $projectRoot "src/logging/logger.ps1")

$testLogDirectory = Join-Path ([System.IO.Path]::GetTempPath()) (
    "OutlookEmailMonitor-LoggerTest-" + [guid]::NewGuid().ToString()
)
$testRoot = Join-Path $testLogDirectory "project"

$passed = 0
$failed = 0

function Test-Result {
    param(
        [string]$Name,
        [bool]$Condition
    )

    if ($Condition) {
        Write-Host "[PASS] $Name" -ForegroundColor Green
        $script:passed++
    }
    else {
        Write-Host "[FAIL] $Name" -ForegroundColor Red
        $script:failed++
    }
}

Write-Host "`nStarting Logger Tests..." -ForegroundColor Cyan

try {
    New-Item -ItemType Directory -Path $testRoot -Force |
        Out-Null

    $receivedAt = [datetime]::SpecifyKind(
        [datetime]::new(2026, 12, 11, 21, 11, 10),
        [System.DateTimeKind]::Unspecified
    )
    $expectedReceivedAt = [datetimeoffset]::new(
        $receivedAt,
        [System.TimeZoneInfo]::Local.GetUtcOffset($receivedAt)
    )
    $processedAt = [datetimeoffset]::Now
    $email = [PSCustomObject]@{
        SenderEmailAddress = "test@example.com"
        Subject = "Test failure"
        Body = "CONFIDENTIAL_TEST_BODY"
        ReceivedTime = $receivedAt
        ProcessedAt = $processedAt
    }

    $classification = [PSCustomObject]@{
        Status = "FAILURE"
        Reason = "A configured failure condition matched."
        MatchedFailures = @("Job execution failed")
        MatchedSuccesses = @()
        MatchedRecoveries = @()
    }

# Test 1: Create log
$logFile = Write-MonitoringLog `
    -Email $email `
    -Classification $classification `
    -AlertGenerated $true `
    -ProjectRoot $testRoot

Test-Result `
    -Name "Log file created" `
    -Condition (Test-Path $logFile)

# Read first log entry
$entries = @(Get-Content $logFile | ForEach-Object {
    $_ | ConvertFrom-Json
})

# Test 2: Classification
Test-Result `
    -Name "Classification recorded correctly" `
    -Condition ($entries[0].Classification -eq "FAILURE")

# Test 3: Matched condition
Test-Result `
    -Name "Matched condition recorded" `
    -Condition ($entries[0].MatchedConditions -contains "Job execution failed")

# Test 4: Received and processed timestamps remain distinct.
$loggedReceivedAt = [datetimeoffset]$entries[0].ReceivedTime
$loggedProcessedAt = [datetimeoffset]$entries[0].ProcessedAt
Test-Result `
    -Name "Outlook DateTime ReceivedTime is stored as its local instant, separate from ProcessedAt" `
    -Condition (
        $loggedReceivedAt.Equals($expectedReceivedAt) -and
        $loggedReceivedAt -ne $loggedProcessedAt -and
        $entries[0].ReceivedTime -match "[+-]\d{2}:\d{2}$" -and
        $entries[0].ProcessedAt -match "[+-]\d{2}:\d{2}$" -and
        $entries[0].ReceivedTimeStatus -eq "Available"
    )

# Test 5: Append behavior
Write-MonitoringLog `
    -Email $email `
    -Classification $classification `
    -ProjectRoot $testRoot |
    Out-Null

$lineCount = @(Get-Content $logFile).Count

Test-Result `
    -Name "Existing log entries preserved" `
    -Condition ($lineCount -eq 2)

# Test 6: Email body exclusion
$logContent = Get-Content $logFile -Raw

Test-Result `
    -Name "Email body not stored" `
    -Condition (-not $logContent.Contains("CONFIDENTIAL_TEST_BODY"))

# Test 7: Sender details are redacted
Test-Result `
    -Name "Sender address redacted" `
    -Condition (
        $entries[0].Sender -eq "[redacted]" -and
        -not $logContent.Contains("test@example.com")
    )

# Test 8: Error message recording
Write-MonitoringLog `
    -Email $email `
    -Classification $classification `
    -ErrorMessage "Test processing error" `
    -ProjectRoot $testRoot |
    Out-Null

$entries = @(Get-Content $logFile | ForEach-Object {
    $_ | ConvertFrom-Json
})

Test-Result `
    -Name "Error message recorded" `
    -Condition ($entries[2].ErrorMessage -eq "Test processing error")

Write-Host "`n--------------------------------"
Write-Host "LOGGER TEST SUMMARY"
Write-Host "--------------------------------"
Write-Host "Total tests :" ($passed + $failed)
Write-Host "Passed      :" $passed
Write-Host "Failed      :" $failed

if ($failed -gt 0) {
    throw "Logger tests failed."
}

Write-Host "`nAll logger tests passed!" -ForegroundColor Green
}
finally {
    if (Test-Path -LiteralPath $testLogDirectory) {
        Remove-Item -LiteralPath $testLogDirectory -Recurse -Force
    }
}
