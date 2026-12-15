Write-Host "`nStarting Incident Reporting Tests..." -ForegroundColor Cyan

$projectRoot = Split-Path -Parent $PSScriptRoot
$testRoot = Join-Path ([System.IO.Path]::GetTempPath()) (
    "OutlookEmailMonitor-Incidents-" + [guid]::NewGuid().ToString()
)
$script:passed = 0

try {
    New-Item -ItemType Directory -Path $testRoot -Force |
        Out-Null
    New-Item -ItemType Directory -Path (Join-Path $testRoot "state") -Force |
        Out-Null

    . (Join-Path $projectRoot "src\ai\failureAnalysis.ps1")
    . (Join-Path $projectRoot "src\reporting\incidentReporting.ps1")
    . (Join-Path $projectRoot "src\main.ps1")

    function Assert-ExpectedException {
        param(
            [scriptblock]$Action,
            [type]$ExpectedType,
            [string]$Name
        )

        try {
            & $Action
        }
        catch {
            if ($ExpectedType.IsInstanceOfType($_.Exception)) {
                Write-Host "[PASS] $Name" -ForegroundColor Green
                $script:passed++
                return
            }
            throw "$Name raised an unexpected exception type."
        }

        throw "$Name did not raise an exception."
    }

    function New-SyntheticClassification {
        param(
            [string]$Status = "FAILURE",
            [string[]]$MatchedRecoveries = @()
        )

        return [PSCustomObject]@{
            Status = $Status
            Reason = "A configured failure condition matched."
            MatchedFailures = @(
                "Execution failed for private.sender@example.test; api_key=synthetic-secret; Bearer synthetic-private-token"
            )
            MatchedSuccesses = @()
            MatchedRecoveries = $MatchedRecoveries
            EvaluatedAt = [datetime]"2026-12-11T09:30:00Z"
        }
    }

    $script:privateBody = "SYNTHETIC_PRIVATE_EMAIL_BODY_MARKER"
    $script:privateEvidence =
        "SYNTHETIC_PRIVATE_EMAIL_BODY_MARKER bearer synthetic-private-token"
    $aiInterpretation = [PSCustomObject]@{
        SuggestedClassification = "FAILURE"
        Explanation = $script:privateBody
        EvidencePhrases = @($script:privateBody)
        Confidence = 0.81
        HumanReviewRequired = $true
    }
    $catalog = Get-FailureAnalysisInvestigationCatalog
    $aiFailureAnalysis = [PSCustomObject]@{
        AnalysisStatus = "ADVISORY_AVAILABLE"
        FailureSummary = $script:privateBody
        ObservedEvidence = @($script:privateEvidence)
        PossibleRootCauses = @(
            [PSCustomObject]@{
                Category = "NETWORK_OR_DEPENDENCY"
                Suggestion = "Possible network or dependency issue; verify with approved read-only diagnostics."
                SupportingEvidence = @($script:privateEvidence)
                IsConfirmed = $false
            }
        )
        RecommendedInvestigationSteps = @($catalog.CHECK_CONNECTIVITY)
        RecoveryEvidence = @()
        MissingInformation = @("Synthetic missing detail.")
        Confidence = 0.7
        HumanReviewRequired = $true
    }

    $stateFiles = @(
        (Join-Path $testRoot "state\processedEmails.json"),
        (Join-Path $testRoot "state\notificationHistory.json")
    )
    Set-Content `
        -LiteralPath $stateFiles[0] `
        -Value '{"processedEntryIds":["SYNTHETIC-ENTRY"],"processedIdentifiers":["InternetMessageId:<synthetic@example.test>"]}' `
        -Encoding UTF8
    Set-Content `
        -LiteralPath $stateFiles[1] `
        -Value '{"notifications":[{"identifier":"InternetMessageId:<synthetic@example.test>","status":"Generated","generatedAt":"2026-12-11T09:35:00Z","updatedAt":"2026-12-11T09:35:00Z","templateId":"TEMPLATE001","reason":"Synthetic"}]}' `
        -Encoding UTF8
    $stateHashes = @{}
    foreach ($stateFile in $stateFiles) {
        $stateHashes[$stateFile] =
            (Get-FileHash -LiteralPath $stateFile -Algorithm SHA256).Hash
    }

    $classification = New-SyntheticClassification
    foreach ($errorField in @{
            ErrorCode = "CSYNC-ERR-00502"
            ErrorCategory = "Server Error"
            ErrorMessage = "Upstream response unavailable"
            ErrorDescription = "Synthetic dependency timeout"
        }.GetEnumerator()) {
        $classification | Add-Member `
            -MemberType NoteProperty `
            -Name $errorField.Key `
            -Value $errorField.Value
    }
    $incident = New-IncidentReport `
        -IncidentIdentifier "InternetMessageId:<synthetic-failure@example.test>" `
        -Classification $classification `
        -NotificationGenerationStatus "Generated" `
        -AIInterpretation $aiInterpretation `
        -AIFailureAnalysis $aiFailureAnalysis
    if (
        $incident.ConfirmedFacts.DeterministicClassification -ne "FAILURE" -or
        $incident.ConfirmedFacts.MatchedFailureConditions.Count -ne 1 -or
        $incident.AIAdvisories.Interpretation.SuggestedClassification -ne "FAILURE" -or
        $incident.AIAdvisories.FailureAnalysis.PossibleRootCauses[0].IsConfirmed -or
        $incident.ConfirmedFacts.ErrorCode -ne "CSYNC-ERR-00502" -or
        $incident.ConfirmedFacts.ErrorCategory -ne "Server Error" -or
        $incident.ConfirmedFacts.ErrorMessage -ne "Upstream response unavailable" -or
        $incident.ConfirmedFacts.ErrorDescription -ne "Synthetic dependency timeout" -or
        $incident.HumanReviewStatus -ne "Required" -or
        $incident.LifecycleState -ne "Detected"
    ) {
        throw "Failure incident did not keep facts, AI advice and review status distinct."
    }
    $script:passed++
    Write-Host "[PASS] FAILURE incident includes deterministic facts and separate AI advice" `
        -ForegroundColor Green

    foreach ($status in @("SUCCESS", "UNKNOWN")) {
        $excluded = New-IncidentReport `
            -IncidentIdentifier "synthetic-$status" `
            -Classification (New-SyntheticClassification -Status $status)
        if ($null -ne $excluded) {
            throw "$status classification created an incident."
        }
    }
    $script:passed++
    Write-Host "[PASS] SUCCESS and UNKNOWN classifications are excluded" `
        -ForegroundColor Green

    $noAIIncident = New-IncidentReport `
        -IncidentIdentifier "InternetMessageId:<no-ai@example.test>" `
        -Classification (New-SyntheticClassification) `
        -NotificationGenerationStatus "Unavailable"
    if (
        $null -ne $noAIIncident.AIAdvisories.Interpretation -or
        $null -ne $noAIIncident.AIAdvisories.FailureAnalysis -or
        $noAIIncident.UnavailableInformation.Count -lt 3
    ) {
        throw "Missing AI or notification information was not identified."
    }
    $script:passed++
    Write-Host "[PASS] Missing AI analysis and notification data are marked unavailable" `
        -ForegroundColor Green

    $noRecoveryIncident = New-IncidentReport `
        -IncidentIdentifier "InternetMessageId:<no-recovery@example.test>" `
        -Classification (New-SyntheticClassification)
    if (
        $null -ne $noRecoveryIncident.ConfirmedFacts.RecoveryInformation -or
        -not ($noRecoveryIncident.UnavailableInformation -match "recovery outcome")
    ) {
        throw "Missing recovery evidence was not reported safely."
    }
    $script:passed++
    Write-Host "[PASS] Missing recovery evidence is not inferred" `
        -ForegroundColor Green

    $recoveryMentionIncident = New-IncidentReport `
        -IncidentIdentifier "InternetMessageId:<recovery-mention@example.test>" `
        -Classification (
            New-SyntheticClassification -MatchedRecoveries @("Retry mentioned")
        )
    if (
        $recoveryMentionIncident.ConfirmedFacts.RecoveryInformation.Outcome -notmatch
            "not confirmed"
    ) {
        throw "A recovery mention was incorrectly presented as recovery."
    }
    $script:passed++
    Write-Host "[PASS] Recovery mentions do not imply successful recovery" `
        -ForegroundColor Green

    $incidentExport = Export-IncidentReport `
        -IncidentReport $incident `
        -ProjectRoot $testRoot
    if (
        -not (Test-Path -LiteralPath $incidentExport.JsonPath -PathType Leaf) -or
        -not (Test-Path -LiteralPath $incidentExport.SummaryCsvPath -PathType Leaf) -or
        -not (Test-Path -LiteralPath $incidentExport.DailySummaryCsvPath -PathType Leaf)
    ) {
        throw "Incident JSON, CSV, or daily CSV export was not created."
    }
    $exportedJson = Get-Content -LiteralPath $incidentExport.JsonPath -Raw |
        ConvertFrom-Json
    if (
        $exportedJson.IncidentReference -ne $incident.IncidentReference -or
        $exportedJson.ReportGeneratedAtUtc -ne $incident.ReportGeneratedAtUtc -or
        $exportedJson.ConfirmedFacts.ErrorCode -ne "CSYNC-ERR-00502" -or
        $exportedJson.ConfirmedFacts.ErrorCategory -ne "Server Error" -or
        $exportedJson.ConfirmedFacts.ErrorMessage -ne "Upstream response unavailable" -or
        $exportedJson.ConfirmedFacts.ErrorDescription -ne "Synthetic dependency timeout"
    ) {
        throw "Exported JSON incident data does not match the generated report."
    }
    $script:passed++
    Write-Host "[PASS] JSON, incident CSV and daily incident CSV are exported" `
        -ForegroundColor Green

    $sensitiveContent = (
        (Get-Content -LiteralPath $incidentExport.JsonPath -Raw) +
        (Get-Content -LiteralPath $incidentExport.SummaryCsvPath -Raw) +
        (Get-Content -LiteralPath $incidentExport.DailySummaryCsvPath -Raw)
    )
    foreach ($sensitiveValue in @(
        "private.sender@example.test",
        "synthetic-secret",
        "SYNTHETIC_PRIVATE_EMAIL_BODY_MARKER",
        "synthetic-private-token",
        "synthetic-failure@example.test"
    )) {
        if ($sensitiveContent.Contains($sensitiveValue)) {
            throw "Incident report exposed an email address, body, identifier, or token."
        }
    }
    if (
        -not $sensitiveContent.Contains("[REDACTED_EMAIL]") -or
        -not $sensitiveContent.Contains("[REDACTED_CREDENTIAL]") -or
        -not $sensitiveContent.Contains("[REDACTED_TOKEN]")
    ) {
        throw "Sensitive matched-condition data was not redacted."
    }
    $script:passed++
    Write-Host "[PASS] Sender addresses, identifiers, body text and credentials are excluded or redacted" `
        -ForegroundColor Green

    $duplicateExport = Export-IncidentReport `
        -IncidentReport (
            New-IncidentReport `
                -IncidentIdentifier "InternetMessageId:<synthetic-failure@example.test>" `
                -Classification $classification `
                -NotificationGenerationStatus "Generated" `
                -AIInterpretation $aiInterpretation `
                -AIFailureAnalysis $aiFailureAnalysis
        ) `
        -ProjectRoot $testRoot
    $incidentFiles = @(
        Get-ChildItem `
            -LiteralPath (Split-Path -Parent $incidentExport.JsonPath) `
            -Filter "incident-*.json"
    )
    if (
        $duplicateExport.Action -ne "Unchanged" -or
        $incidentFiles.Count -ne 1
    ) {
        throw "Repeated incident export created a duplicate report."
    }
    $script:passed++
    Write-Host "[PASS] Repeated incident export is deduplicated" `
        -ForegroundColor Green

    if ($incident.LifecycleState -ne "Detected") {
        throw "A new incident was automatically marked resolved or closed."
    }
    $lifecycleResult = Set-IncidentLifecycleState `
        -IncidentReference $incident.IncidentReference `
        -LifecycleState "Under Review" `
        -ProjectRoot $testRoot
    foreach ($state in @("Investigating", "Resolved", "Closed")) {
        $lifecycleResult = Set-IncidentLifecycleState `
            -IncidentReference $incident.IncidentReference `
            -LifecycleState $state `
            -ProjectRoot $testRoot
    }
    $latestIncident = Get-IncidentReport `
        -IncidentReference $incident.IncidentReference `
        -ProjectRoot $testRoot
    if (
        $latestIncident.LifecycleState -ne "Closed" -or
        $lifecycleResult.LifecycleState -ne "Closed"
    ) {
        throw "Explicit incident lifecycle updates were not retained."
    }
    $script:passed++
    Write-Host "[PASS] Lifecycle states update explicitly and valid states persist" `
        -ForegroundColor Green

    $invalidLifecycleRejected = $false
    try {
        Set-IncidentLifecycleState `
            -IncidentReference $incident.IncidentReference `
            -LifecycleState "Automatically Resolved" `
            -ProjectRoot $testRoot
    }
    catch {
        $invalidLifecycleRejected = $true
    }
    if (-not $invalidLifecycleRejected) {
        throw "An unsupported lifecycle state was accepted."
    }
    $script:passed++
    Write-Host "[PASS] Invalid lifecycle state is rejected" -ForegroundColor Green

    $secondIncident = New-IncidentReport `
        -IncidentIdentifier "InternetMessageId:<second-failure@example.test>" `
        -Classification (New-SyntheticClassification) `
        -NotificationGenerationStatus "Failed"
    $secondExport = Export-IncidentReport `
        -IncidentReport $secondIncident `
        -ProjectRoot $testRoot
    $dailySummary = Get-IncidentDailySummary `
        -ProjectRoot $testRoot `
        -ReportDate ([datetime]"2026-12-11")
    $dailyCsvRows = @(Import-Csv -LiteralPath $secondExport.DailySummaryCsvPath)
    if (
        $dailySummary.TotalIncidents -ne 2 -or
        $dailySummary.FailureIncidents -ne 2 -or
        $dailyCsvRows.Count -ne 2
    ) {
        throw (
            "Daily incident summary did not aggregate latest versions. " +
            "Total=$($dailySummary.TotalIncidents); " +
            "Failures=$($dailySummary.FailureIncidents); " +
            "CSV=$($dailyCsvRows.Count)"
        )
    }
    $script:passed++
    Write-Host "[PASS] Daily incident summary includes the current incident snapshot" `
        -ForegroundColor Green

    $invalidIncident = New-IncidentReport `
        -IncidentIdentifier "InternetMessageId:<invalid-report@example.test>" `
        -Classification (New-SyntheticClassification)
    $invalidIncident.LifecycleState = "Resolved Automatically"
    Assert-ExpectedException `
        -Action {
            Export-IncidentReport `
                -IncidentReport $invalidIncident `
                -ProjectRoot $testRoot
        } `
        -ExpectedType ([System.IO.InvalidDataException]) `
        -Name "Invalid report data is rejected"

    $reportWithEmailBody = New-IncidentReport `
        -IncidentIdentifier "InternetMessageId:<extra-body@example.test>" `
        -Classification (New-SyntheticClassification)
    Add-Member `
        -InputObject $reportWithEmailBody `
        -MemberType NoteProperty `
        -Name "EmailBody" `
        -Value $script:privateBody
    Assert-ExpectedException `
        -Action {
            Export-IncidentReport `
                -IncidentReport $reportWithEmailBody `
                -ProjectRoot $testRoot
        } `
        -ExpectedType ([System.IO.InvalidDataException]) `
        -Name "Unsupported fields such as email bodies are rejected"

    Assert-ExpectedException `
        -Action {
            New-IncidentReport `
                -IncidentIdentifier " " `
                -Classification (New-SyntheticClassification)
        } `
        -ExpectedType ([System.IO.InvalidDataException]) `
        -Name "Incident generation requires a reliable identifier"

    foreach ($stateFile in $stateFiles) {
        $currentHash =
            (Get-FileHash -LiteralPath $stateFile -Algorithm SHA256).Hash
        if ($stateHashes[$stateFile] -ne $currentHash) {
            throw "Incident reporting modified existing monitoring state."
        }
    }
    $script:passed++
    Write-Host "[PASS] Processed-email and notification state remain unchanged" `
        -ForegroundColor Green

    $script:cycleEmail = [PSCustomObject]@{
        InternetMessageId = "<synthetic-ai-outage@example.test>"
        StoreID = "synthetic-store"
        EntryID = "synthetic-entry"
        SenderEmailAddress = "sensitive@example.test"
        Subject = "Synthetic failure"
        Body = $script:privateBody
    }
    $script:cycleClassification = [PSCustomObject]@{
        Status = "FAILURE"
        Reason = "A configured failure condition matched."
        MatchedFailures = @("Execution Status: FAILED")
        MatchedSuccesses = @()
        MatchedRecoveries = @()
        MatchedFinalSuccesses = @()
        MatchedFinalFailures = @("Execution Status: FAILED")
        EvaluatedAt = [datetime]"2026-12-11T10:00:00Z"
    }

    function Get-OutlookEmails {
        param($Inbox, [int]$Limit)
        return @($script:cycleEmail)
    }
    function New-OutlookEmailBatchContext {
        param($Inbox)
        $emails = @(Get-OutlookEmails -Inbox $Inbox -Limit 2147483647)
        return [PSCustomObject]@{ Emails = $emails; SnapshotCount = $emails.Count }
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
        return $false
    }
    function Get-EmailProcessingIdentifier {
        param($Email)
        return "InternetMessageId:$($Email.InternetMessageId)"
    }
    function Get-ApplicableRules {
        param($SenderEmail, $Configuration)
        return @([PSCustomObject]@{ enabled = $true })
    }
    function Get-EmailClassification {
        param($Email, [array]$Rules)
        return $script:cycleClassification
    }
    function Get-AIFailureAnalysis {
        param($Email, $Classification, $Configuration)
        throw [System.IO.IOException]::new("Synthetic local AI outage.")
    }
    function Start-FailureNotification {
        param($Email, $Classification, [string]$ProjectRoot)
        return [PSCustomObject]@{
            Identifier = "synthetic-notification"
            Status = "Pending"
        }
    }
    function New-FailureAlert {
        param($Email, $Classification, [string]$JobName, [string]$ProjectRoot)
        return [PSCustomObject]@{ Generated = $true }
    }
    function Invoke-EmailFlagging {
        param($Email, $Classification, $Namespace, [switch]$Apply)
        if ($Apply) {
            throw "Incident tests must not apply Outlook flagging."
        }
        return [PSCustomObject]@{ Status = "PREVIEW" }
    }
    function Write-MonitoringLog {
        param($Email, $Classification, $AlertGenerated, [string]$ProjectRoot)
    }
    function Complete-FailureNotification {
        param([string]$Identifier, [string]$ProjectRoot)
    }
    function Add-ProcessedEmail {
        param($Email, [string]$ProjectRoot)
        return $true
    }

    $cycle = Invoke-MonitoringCycle `
        -Inbox "synthetic-inbox" `
        -Configuration ([PSCustomObject]@{}) `
        -AIConfiguration ([PSCustomObject]@{
            Enabled = $true
            Model = "llama3.2:latest"
            TimeoutSeconds = 12
        }) `
        -ProjectRoot $testRoot `
        -Limit 1
    $cycleIncidentReference = Get-IncidentReference `
        -IncidentIdentifier "InternetMessageId:<synthetic-ai-outage@example.test>"
    $cycleIncidentFilesPath = Join-Path `
        (Join-Path $testRoot "reports\incidents") `
        $cycleIncidentReference
    $cycleReportFiles = @(
        Get-ChildItem `
            -LiteralPath $cycleIncidentFilesPath `
            -Filter "incident-*.json" `
    )
    if (
        $cycle.Failure -ne 1 -or
        $cycle.FailureAnalysisFailures -ne 1 -or
        $cycle.IncidentReportsGenerated -ne 1 -or
        $cycle.ProcessingErrors -ne 0 -or
        $cycle.Processed -ne 1 -or
        $cycleReportFiles.Count -ne 1
    ) {
        throw (
            "AI failure prevented incident reporting or normal processing. " +
            "Failure=$($cycle.Failure); AIErrors=$($cycle.FailureAnalysisFailures); " +
            "Reports=$($cycle.IncidentReportsGenerated); " +
            "ReportErrors=$($cycle.IncidentReportFailures); " +
            "ProcessingErrors=$($cycle.ProcessingErrors); " +
            "Processed=$($cycle.Processed); Files=$($cycleReportFiles.Count)"
        )
    }
    $cycleReport = Get-Content `
        -LiteralPath $cycleReportFiles[0].FullName `
        -Raw |
        ConvertFrom-Json
    if (
        $cycleReport.ConfirmedFacts.NotificationGenerationStatus -ne "Generated" -or
        $null -ne $cycleReport.AIAdvisories.FailureAnalysis
    ) {
        throw "Incident report did not preserve notification or missing-AI status."
    }
    $script:passed++
    Write-Host "[PASS] AI failure does not prevent incident report generation" `
        -ForegroundColor Green

    Write-Host "`nIncident reporting tests passed: $script:passed" `
        -ForegroundColor Green
}
finally {
    if (Test-Path -LiteralPath $testRoot) {
        Remove-Item -LiteralPath $testRoot -Recurse -Force
    }
}
