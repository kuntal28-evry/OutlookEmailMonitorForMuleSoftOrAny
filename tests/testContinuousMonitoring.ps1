Write-Host "`nStarting Continuous Monitoring Tests..." -ForegroundColor Cyan

$projectRoot = Split-Path -Parent $PSScriptRoot
$mainPath = Join-Path $projectRoot "src\main.ps1"
$passed = 0

$invalidIntervalOutput = & powershell.exe `
    -NoProfile `
    -ExecutionPolicy Bypass `
    -File $mainPath `
    -PollIntervalSeconds 0 2>&1
$invalidIntervalExitCode = $LASTEXITCODE

if ($invalidIntervalExitCode -eq 0) {
    throw "A zero polling interval was accepted."
}
$passed++
Write-Host "[PASS] Invalid polling interval rejected" -ForegroundColor Green

$invalidLimitOutput = & powershell.exe `
    -NoProfile `
    -ExecutionPolicy Bypass `
    -File $mainPath `
    -Limit 0 2>&1
$invalidLimitExitCode = $LASTEXITCODE

if ($invalidLimitExitCode -eq 0) {
    throw "A zero email limit was accepted."
}
$passed++
Write-Host "[PASS] Invalid email limit rejected" -ForegroundColor Green

. (Join-Path $projectRoot "src\engine\deduplication.ps1")
. (Join-Path $projectRoot "src\actions\flagEmail.ps1")
. (Join-Path $projectRoot "src\actions\notification.ps1")
. $mainPath

$script:knownIdentifiers = @{}
$script:emailReadCount = 0
$script:logCount = 0
$script:alertCount = 0
$script:registerCount = 0
$script:connectionCount = 0
$script:connectionFailuresRemaining = 0
$script:sleepCount = 0
$script:singleBatch = $false

$script:testEmail = [PSCustomObject]@{
    InternetMessageId = "<continuous-test@example.test>"
    StoreID = "test-store"
    EntryID = "test-entry"
    SenderEmailAddress = "sender@example.test"
    Subject = "Synthetic test subject"
    Body = "Synthetic private test body"
}

$script:errorEmail = [PSCustomObject]@{
    InternetMessageId = "<processing-error@example.test>"
    StoreID = "test-store"
    EntryID = "error-entry"
    SenderEmailAddress = "sender@example.test"
    Subject = "Synthetic error subject"
    Body = "Synthetic private error body"
}

function Test-OutlookConnection {
    param($Connection)
    return ($null -ne $Connection)
}

function Update-ApplicationHeartbeat {
    param($ProjectRoot, $ProcessStatus, $LastSuccessfulPollingCycle)
}

function Write-OperationalLog {
    param($ProjectRoot, $Event, $Status, $Detail)
}

function Connect-Outlook {
    $script:connectionCount++
    if ($script:connectionFailuresRemaining -gt 0) {
        $script:connectionFailuresRemaining--
        throw [System.IO.IOException]::new(
            "Synthetic Outlook connection failure."
        )
    }

    return [PSCustomObject]@{
        Inbox = "mock-inbox"
    }
}

function Get-OutlookEmails {
    param($Inbox, [int]$Limit)

    if ($script:singleBatch) {
        return @($script:testEmail)
    }

    $script:emailReadCount++
    if ($script:emailReadCount -eq 1) {
        throw "Synthetic read failure."
    }

    if ($script:emailReadCount -eq 2) {
        return @($script:errorEmail, $script:testEmail)
    }

    return @($script:testEmail)
}

function New-OutlookEmailBatchContext {
    param($Inbox)

    $emails = @(Get-OutlookEmails -Inbox $Inbox -Limit 2147483647)
    return [PSCustomObject]@{
        Emails = $emails
        SnapshotCount = $emails.Count
    }
}

function Get-OutlookEmailBatch {
    param($Context, [int]$Offset, [int]$Limit, [switch]$MetadataOnly)

    $endOffset = [Math]::Min($Context.SnapshotCount, ($Offset + $Limit))
    $emails = @()
    if ($Offset -lt $endOffset) {
        $emails = @($Context.Emails[$Offset..($endOffset - 1)])
    }

    return [PSCustomObject]@{
        Emails = $emails
        NextOffset = $endOffset
        HasMore = ($endOffset -lt $Context.SnapshotCount)
    }
}

function Test-IsEmailProcessed {
    param($Email, [string]$ProjectRoot)
    return $script:knownIdentifiers.ContainsKey($Email.InternetMessageId)
}

function Add-ProcessedEmail {
    param($Email, [string]$ProjectRoot)

    $script:registerCount++
    $script:knownIdentifiers[$Email.InternetMessageId] = $true
    return $true
}

function Start-FailureNotification {
    param($Email, $Classification, [string]$ProjectRoot)

    if ([string]$Classification.Status -ne "FAILURE") {
        return [PSCustomObject]@{
            Status = "NOT_APPLICABLE"
            Identifier = $null
        }
    }

    return [PSCustomObject]@{
        Status = "Pending"
        Identifier = [string]$Email.InternetMessageId
    }
}

function Complete-FailureNotification {
    param([string]$Identifier, [string]$ProjectRoot)
}

function Fail-FailureNotification {
    param([string]$Identifier, [string]$ProjectRoot)
}

function Get-ApplicableRules {
    param($SenderEmail, $Configuration)
    return @([PSCustomObject]@{ enabled = $true })
}

function Get-EmailClassification {
    param($Email, [array]$Rules)

    if ($Email.EntryID -eq "error-entry") {
        throw "Synthetic classification failure."
    }

    return [PSCustomObject]@{
        Status = "FAILURE"
        Reason = "Synthetic test classification."
        MatchedFailures = @("Synthetic failure")
        MatchedSuccesses = @()
        MatchedRecoveries = @()
    }
}

function New-FailureAlert {
    param($Email, $Classification, $JobName, $ProjectRoot)
    $script:alertCount++
    return [PSCustomObject]@{
        Subject = "Synthetic alert subject"
        Body = "Synthetic alert body"
    }
}

function Write-MonitoringLog {
    param($Email, $Classification, $AlertGenerated, $ProjectRoot)
    $script:logCount++
    return "mock-log"
}

function Export-IncidentReport {
    param($IncidentReport, [string]$ProjectRoot)
    return [PSCustomObject]@{
        Action = "Created"
        IncidentReference = $IncidentReport.IncidentReference
    }
}

$script:singleBatch = $true
$oneTimeSummary = Invoke-MonitoringCycle `
    -Inbox "mock-inbox" `
    -Configuration ([PSCustomObject]@{}) `
    -ProjectRoot $projectRoot `
    -Limit 5

if (
    $oneTimeSummary.Processed -ne 1 -or
    $oneTimeSummary.AlertsGenerated -ne 1
) {
    throw "A single monitoring cycle did not preserve one-time processing."
}
$passed++
Write-Host "[PASS] Single-cycle processing" -ForegroundColor Green

$script:knownIdentifiers = @{}
$script:emailReadCount = 0
$script:logCount = 0
$script:alertCount = 0
$script:registerCount = 0
$script:connectionCount = 0
$script:sleepCount = 0
$script:singleBatch = $false

$script:capturedSummaries = @()
$summaryAction = {
    param($Summary)
    $script:capturedSummaries += $Summary
}

$sleepAction = {
    param($Seconds)
    $script:sleepCount++
}

Start-ContinuousMonitoring `
    -Connection ([PSCustomObject]@{ Inbox = "mock-inbox" }) `
    -Configuration ([PSCustomObject]@{}) `
    -ProjectRoot $projectRoot `
    -Limit 5 `
    -PollIntervalSeconds 1 `
    -CycleLimit 3 `
    -SummaryAction $summaryAction `
    -SleepAction $sleepAction

if ($script:capturedSummaries.Count -ne 3) {
    throw "Continuous monitoring did not complete all requested cycles."
}
if ($script:capturedSummaries[0].CycleErrors -ne 1) {
    throw "A polling error was not recorded in its cycle summary."
}
if (
    $script:capturedSummaries[1].ProcessingErrors -ne 1 -or
    $script:capturedSummaries[1].Processed -ne 1
) {
    throw "An email processing error prevented later emails from processing."
}
if ($script:capturedSummaries[2].DuplicatesSkipped -ne 1) {
    throw "A previously processed email was not skipped in the later cycle."
}
if ($null -eq $script:capturedSummaries[2].CycleTimestamp) {
    throw "A polling cycle summary did not include its timestamp."
}
if (
    $script:connectionCount -ne 1 -or
    $script:logCount -ne 1 -or
    $script:alertCount -ne 1 -or
    $script:registerCount -ne 1 -or
    $script:sleepCount -ne 2
) {
    throw "Polling, reconnection, duplicate prevention, or alert/log counts were incorrect."
}

$passed++
Write-Host "[PASS] Polling, recovery, duplicate skip, and single alert/log" `
    -ForegroundColor Green

$script:knownIdentifiers = @{}
$script:emailReadCount = 0
$script:logCount = 0
$script:alertCount = 0
$script:registerCount = 0
$script:connectionCount = 0
$script:connectionFailuresRemaining = 1
$script:sleepCount = 0
$script:singleBatch = $true
$script:capturedSummaries = @()

Start-ContinuousMonitoring `
    -Connection $null `
    -Configuration ([PSCustomObject]@{}) `
    -ProjectRoot $projectRoot `
    -Limit 5 `
    -PollIntervalSeconds 1 `
    -CycleLimit 2 `
    -SummaryAction $summaryAction `
    -SleepAction $sleepAction

if (
    $script:capturedSummaries.Count -ne 2 -or
    $script:capturedSummaries[0].CycleErrors -ne 1 -or
    $script:capturedSummaries[1].Processed -ne 1 -or
    $script:connectionCount -ne 2 -or
    $script:sleepCount -ne 1
) {
    throw "Outlook connection failure did not recover on the next polling interval."
}
$passed++
Write-Host "[PASS] Connection failure retries after polling interval" `
    -ForegroundColor Green

$script:singleBatch = $false
$script:connectionFailuresRemaining = 0

$interruptObserved = $false
try {
    Start-ContinuousMonitoring `
        -Connection ([PSCustomObject]@{ Inbox = "mock-inbox" }) `
        -Configuration ([PSCustomObject]@{}) `
        -ProjectRoot $projectRoot `
        -Limit 5 `
        -PollIntervalSeconds 1 `
        -CycleLimit 2 `
        -SleepAction {
            throw [System.OperationCanceledException]::new(
                "Synthetic cancellation signal."
            )
        }
}
catch [System.OperationCanceledException] {
    if ($_.Exception.Message -eq "Synthetic cancellation signal.") {
        $interruptObserved = $true
    }
}

if (-not $interruptObserved) {
    throw "The continuous loop swallowed the cancellation signal."
}
$passed++
Write-Host "[PASS] Cancellation signal propagates out of the polling loop" `
    -ForegroundColor Green

Write-Host "`nContinuous monitoring tests passed: $passed" `
    -ForegroundColor Green
