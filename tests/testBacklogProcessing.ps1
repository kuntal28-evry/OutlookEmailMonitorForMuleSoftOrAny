Write-Host "`nStarting Inbox Backlog Processing Tests..." -ForegroundColor Cyan

$projectRoot = Split-Path -Parent $PSScriptRoot
. (Join-Path $projectRoot "src\engine\deduplication.ps1")
. (Join-Path $projectRoot "src\main.ps1")

$script:mailbox = @()
$script:processed = @{}
$script:processedOrder = [System.Collections.Generic.List[string]]::new()
$script:loggedRecords = [System.Collections.Generic.List[string]]::new()
$script:classificationFailures = @()
$script:interruptOffset = -1
$script:interruptOnce = $false
$script:addLateAfterEntry = $null
$script:lateEmailAdded = $false

function New-SyntheticBacklogEmail {
    param(
        [string]$EntryID,
        [string]$InternetMessageId = "<$EntryID@example.test>"
    )

    return [PSCustomObject]@{
        EntryID = $EntryID
        StoreID = "synthetic-store"
        InternetMessageId = $InternetMessageId
        SenderEmailAddress = "private-sender@example.test"
        Subject = "Synthetic subject"
        Body = "PRIVATE EMAIL BODY: $EntryID"
        ReceivedTime = [datetime]"2025-01-01T00:00:00"
    }
}

function New-OutlookEmailBatchContext {
    param($Inbox)

    $snapshot = @($script:mailbox)
    return [PSCustomObject]@{
        Emails = $snapshot
        SnapshotCount = $snapshot.Count
    }
}

function Get-OutlookEmailBatch {
    param(
        $Context,
        [int]$Offset,
        [int]$Limit,
        [switch]$MetadataOnly
    )

    if ($script:interruptOnce -and $Offset -eq $script:interruptOffset) {
        $script:interruptOnce = $false
        throw [System.IO.IOException]::new(
            "Synthetic temporary Inbox read interruption."
        )
    }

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

    $identifier = Get-EmailProcessingIdentifier -Email $Email
    return $script:processed.ContainsKey($identifier)
}

function Add-ProcessedEmail {
    param($Email, [string]$ProjectRoot)

    $identifier = Get-EmailProcessingIdentifier -Email $Email
    if ($script:processed.ContainsKey($identifier)) {
        return $false
    }

    $script:processed[$identifier] = $true
    $script:processedOrder.Add($Email.EntryID)

    if (
        $Email.EntryID -eq $script:addLateAfterEntry -and
        -not $script:lateEmailAdded
    ) {
        $script:mailbox += New-SyntheticBacklogEmail `
            -EntryID "arrived-during-cycle"
        $script:lateEmailAdded = $true
    }

    return $true
}

function Get-ApplicableRules {
    param($SenderEmail, $Configuration)
    return @([PSCustomObject]@{ enabled = $true })
}

function Get-EmailClassification {
    param($Email, [array]$Rules)

    if ($script:classificationFailures -contains $Email.EntryID) {
        throw [System.IO.IOException]::new(
            "Synthetic classification failure."
        )
    }

    return [PSCustomObject]@{
        Status = "SUCCESS"
        Reason = "Synthetic configured success."
        MatchedFailures = @()
        MatchedSuccesses = @("Synthetic success condition")
        MatchedRecoveries = @()
        MatchedFinalSuccesses = @()
        MatchedFinalFailures = @()
    }
}

function Write-MonitoringLog {
    param($Email, $Classification, $AlertGenerated, [string]$ProjectRoot)

    $script:loggedRecords.Add(
        "$($Classification.Status)|$($Classification.Reason)"
    )
}

$passed = 0
$configuration = [PSCustomObject]@{}
$inbox = [PSCustomObject]@{ Synthetic = $true }

$script:mailbox = @(
    (New-SyntheticBacklogEmail -EntryID "oldest-1"),
    (New-SyntheticBacklogEmail -EntryID "oldest-2"),
    (New-SyntheticBacklogEmail -EntryID "middle"),
    (New-SyntheticBacklogEmail -EntryID "newest-1"),
    (New-SyntheticBacklogEmail -EntryID "newest-2")
)
$backlogSummary = Invoke-MonitoringCycle `
    -Inbox $inbox `
    -Configuration $configuration `
    -ProjectRoot $projectRoot `
    -Limit 2

if (
    $backlogSummary.EmailsRetrieved -ne 5 -or
    $backlogSummary.Processed -ne 5 -or
    $backlogSummary.ProcessingErrors -ne 0 -or
    ($script:processedOrder -join ",") -ne "oldest-1,oldest-2,middle,newest-1,newest-2"
) {
    throw "Backlog processing did not drain multiple batches in order."
}
$passed++
Write-Host "[PASS] Backlogs larger than the batch limit drain oldest-first" `
    -ForegroundColor Green

$script:processed = @{}
$script:processedOrder.Clear()
$script:mailbox = @(
    (New-SyntheticBacklogEmail -EntryID "duplicate-original"),
    (New-SyntheticBacklogEmail `
        -EntryID "duplicate-copy" `
        -InternetMessageId "<same-email@example.test>")
)
$script:mailbox[0].InternetMessageId = "<same-email@example.test>"
$duplicatesSummary = Invoke-MonitoringCycle `
    -Inbox $inbox `
    -Configuration $configuration `
    -ProjectRoot $projectRoot `
    -Limit 1

if (
    $duplicatesSummary.Processed -ne 1 -or
    $duplicatesSummary.DuplicatesSkipped -ne 1 -or
    $script:processedOrder.Count -ne 1
) {
    throw "A duplicate identifier spanning batches was processed more than once."
}
$passed++
Write-Host "[PASS] Duplicate identifiers across batches are skipped" `
    -ForegroundColor Green

$script:processed = @{}
$script:processedOrder.Clear()
$script:mailbox = @(
    (New-SyntheticBacklogEmail -EntryID "arrival-anchor"),
    (New-SyntheticBacklogEmail -EntryID "arrival-next"),
    (New-SyntheticBacklogEmail -EntryID "arrival-last")
)
$script:addLateAfterEntry = "arrival-anchor"
$script:lateEmailAdded = $false
$arrivalSummary = Invoke-MonitoringCycle `
    -Inbox $inbox `
    -Configuration $configuration `
    -ProjectRoot $projectRoot `
    -Limit 1

if (
    $arrivalSummary.EmailsRetrieved -ne 3 -or
    $arrivalSummary.Processed -ne 3 -or
    $script:processed.ContainsKey(
        (Get-EmailProcessingIdentifier `
            -Email (New-SyntheticBacklogEmail -EntryID "arrived-during-cycle"))
    )
) {
    throw "An email arriving during processing was included in the active snapshot."
}
$nextCycleSummary = Invoke-MonitoringCycle `
    -Inbox $inbox `
    -Configuration $configuration `
    -ProjectRoot $projectRoot `
    -Limit 1
if (
    $nextCycleSummary.Processed -ne 1 -or
    -not $script:processed.ContainsKey(
        (Get-EmailProcessingIdentifier `
            -Email (New-SyntheticBacklogEmail -EntryID "arrived-during-cycle"))
    )
) {
    throw "An email arriving during a cycle was not picked up on the next cycle."
}
$passed++
Write-Host "[PASS] Post-snapshot arrivals are deferred to the next cycle" `
    -ForegroundColor Green

$script:processed = @{}
$script:processedOrder.Clear()
$script:mailbox = @(
    (New-SyntheticBacklogEmail -EntryID "resume-first"),
    (New-SyntheticBacklogEmail -EntryID "resume-retry"),
    (New-SyntheticBacklogEmail -EntryID "resume-last")
)
$script:classificationFailures = @("resume-retry")
$firstAttempt = Invoke-MonitoringCycle `
    -Inbox $inbox `
    -Configuration $configuration `
    -ProjectRoot $projectRoot `
    -Limit 2
$script:classificationFailures = @()
$restartAttempt = Invoke-MonitoringCycle `
    -Inbox $inbox `
    -Configuration $configuration `
    -ProjectRoot $projectRoot `
    -Limit 2

if (
    $firstAttempt.Processed -ne 2 -or
    $firstAttempt.ProcessingErrors -ne 1 -or
    $restartAttempt.Processed -ne 1 -or
    $restartAttempt.DuplicatesSkipped -ne 2 -or
    $script:processedOrder.Count -ne 3
) {
    throw "Restart did not skip committed emails and retry the failed email."
}
$passed++
Write-Host "[PASS] Restart resumes backlog without reprocessing committed emails" `
    -ForegroundColor Green

$script:processed = @{}
$script:processedOrder.Clear()
$script:mailbox = @(
    (New-SyntheticBacklogEmail -EntryID "interruption-1"),
    (New-SyntheticBacklogEmail -EntryID "interruption-2"),
    (New-SyntheticBacklogEmail -EntryID "interruption-3"),
    (New-SyntheticBacklogEmail -EntryID "interruption-4")
)
$script:interruptOffset = 2
$script:interruptOnce = $true
$interruptionObserved = $false
try {
    Invoke-MonitoringCycle `
        -Inbox $inbox `
        -Configuration $configuration `
        -ProjectRoot $projectRoot `
        -Limit 2 |
        Out-Null
}
catch [System.IO.IOException] {
    $interruptionObserved = $true
}
$recoverySummary = Invoke-MonitoringCycle `
    -Inbox $inbox `
    -Configuration $configuration `
    -ProjectRoot $projectRoot `
    -Limit 2

if (
    -not $interruptionObserved -or
    $recoverySummary.Processed -ne 2 -or
    $recoverySummary.DuplicatesSkipped -ne 2 -or
    $script:processedOrder.Count -ne 4
) {
    throw "A batch interruption did not safely resume from existing processed state."
}
$passed++
Write-Host "[PASS] Temporary batch interruption safely retries on the next cycle" `
    -ForegroundColor Green

$script:processed = @{}
$script:processedOrder.Clear()
$script:mailbox = @(
    [PSCustomObject]@{
        EntryID = ""
        StoreID = ""
        InternetMessageId = ""
        SenderEmailAddress = "private-sender@example.test"
        Subject = "Synthetic"
        Body = "PRIVATE EMAIL BODY: no identifier"
        ReceivedTime = [datetime]"2025-01-01T00:00:00"
    }
)
$missingIdentifierSummary = Invoke-MonitoringCycle `
    -Inbox $inbox `
    -Configuration $configuration `
    -ProjectRoot $projectRoot `
    -Limit 1
if (
    $missingIdentifierSummary.ProcessingErrors -ne 1 -or
    $missingIdentifierSummary.Processed -ne 0 -or
    $script:processedOrder.Count -ne 0
) {
    throw "An email without reliable identifiers was registered."
}
$passed++
Write-Host "[PASS] Emails without reliable identifiers are not registered" `
    -ForegroundColor Green

$loggedText = $script:loggedRecords -join "`n"
if (
    $loggedText.Contains("PRIVATE EMAIL BODY") -or
    $loggedText.Contains("private-sender@example.test")
) {
    throw "Synthetic email body or sender leaked into monitoring log output."
}
$passed++
Write-Host "[PASS] Backlog processing logs exclude email bodies and sender addresses" `
    -ForegroundColor Green

Write-Host "`nInbox Backlog Processing tests passed: $passed" `
    -ForegroundColor Green
