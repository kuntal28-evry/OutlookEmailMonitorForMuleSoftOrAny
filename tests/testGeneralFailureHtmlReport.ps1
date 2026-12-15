$ErrorActionPreference = "Stop"
$projectRoot = Split-Path -Parent $PSScriptRoot
$testRoot = Join-Path ([System.IO.Path]::GetTempPath()) (
    "OutlookEmailMonitor-GeneralFailureHtml-" +
    [guid]::NewGuid().ToString("N")
)
$script:passed = 0


function Assert-GeneralFailureHtmlTest {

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


function New-GeneralFailureHtmlTestIncident {

    param(
        [string]$Identifier,
        [string]$MatchedCondition,
        [switch]$WithoutErrorDetails
    )

    $errorDetails = @{
        ErrorCode = "500"
        ErrorCategory = "Server Error"
        ErrorMessage = "Synthetic incident message"
        ErrorDescription = "Synthetic incident description"
    }
    if ($WithoutErrorDetails) {
        $errorDetails = @{
            ErrorCode = ""
            ErrorCategory = ""
            ErrorMessage = ""
            ErrorDescription = ""
        }
    }
    $classification = [PSCustomObject]@{
        Status = "FAILURE"
        Reason = "Synthetic general failure."
        MatchedFailures = @($MatchedCondition)
        MatchedFinalFailures = @()
        MatchedRecoveries = @()
        Application = "CustomerSync"
        Environment = "Synthetic"
        JobName = "Synthetic Job"
        FlowName = "Synthetic Flow"
        ExtractedStatus = "FAILED"
        EvaluatedAt = [datetime]::SpecifyKind(
            [datetime]::new(2026, 12, 12, 8, 30, 0),
            [System.DateTimeKind]::Utc
        )
    }
    foreach ($fieldName in $errorDetails.Keys) {
        $classification | Add-Member `
            -MemberType NoteProperty `
            -Name $fieldName `
            -Value $errorDetails[$fieldName]
    }
    $incident = New-IncidentReport `
        -IncidentIdentifier $Identifier `
        -Classification $classification
    Export-IncidentReport `
        -IncidentReport $incident `
        -ProjectRoot $testRoot |
        Out-Null
    return $incident
}


function Add-GeneralFailureHtmlTestRecord {

    param(
        $Record
    )

    $path = Join-Path $testRoot "reports\failure-emails\2026-12-12.jsonl"
    [System.IO.File]::AppendAllText(
        $path,
        (ConvertTo-Json -InputObject $Record -Depth 8 -Compress) +
            [Environment]::NewLine,
        [System.Text.UTF8Encoding]::new($false)
    )
}


function Add-GeneralFailureHtmlTestWindowRecord {

    param(
        [string]$Identifier,
        [string]$ReceivedTime,
        [string]$ProcessedAt,
        [string]$Subject
    )

    $matchedCondition = "Synthetic rolling-window failure"
    $incident = New-GeneralFailureHtmlTestIncident `
        -Identifier $Identifier `
        -MatchedCondition $matchedCondition
    $fingerprint = Get-FailureEmailRegisterHash -Identifier $Identifier
    Add-GeneralFailureHtmlTestRecord -Record ([PSCustomObject]@{
        SchemaVersion = 1
        ReliableReference = "MAIL-" + $fingerprint.Substring(0, 24)
        Fingerprint = $fingerprint
        ReceivedTime = $ReceivedTime
        ReceivedTimeStatus = "Available"
        ProcessedAt = $ProcessedAt
        SenderDisplayName = "Synthetic Window Sender"
        SenderEmailAddress = "[REDACTED]"
        Subject = $Subject
        Application = "CustomerSync"
        SourceId = "customer-sync-test"
        Classification = "FAILURE"
        FailureReason = "Synthetic rolling-window failure."
        ErrorCode = "503"
        ErrorCategory = "Server Error"
        ErrorMessage = "Synthetic rolling-window error"
        ErrorDescription = "Synthetic rolling-window description"
        MatchedFailureConditions = @($matchedCondition)
        IncidentId = $incident.IncidentReference
        NotificationStatus = "Unavailable"
    })
    return $incident
}


function Get-GeneralFailureHtmlTestSourceSnapshot {

    $snapshot = @{}
    foreach ($directory in @("reports\incidents", "reports\failure-emails")) {
        foreach ($file in Get-ChildItem `
                -LiteralPath (Join-Path $testRoot $directory) `
                -File `
                -Recurse) {
            $relativePath = $file.FullName.Substring($testRoot.Length).TrimStart('\')
            $snapshot[$relativePath] = (
                Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256
            ).Hash
        }
    }
    return $snapshot
}


try {
    $testUnicode = ([string][char]0x00E9) + " " + [char]0x6771 + [char]0x4EAC
    $enDash = [string][char]0x2013
    $eAcute = [string][char]0x00E9
    $aGrave = [string][char]0x00E0
    $matchedCondition = "Status < 400 & <script>synthetic</script>"
    $fixedNow = [datetimeoffset]::UtcNow

    foreach ($directory in @(
            "config",
            "state",
            "reports\incidents",
            "reports\failure-emails"
        )) {
        New-Item `
            -ItemType Directory `
            -Path (Join-Path $testRoot $directory) `
            -Force |
            Out-Null
    }

    [System.IO.File]::WriteAllText(
        (Join-Path $testRoot "config\failureEmailTracking.json"),
        '{"exposeSenderEmailAddress":false,"displayTimeZoneId":"Local","pageSize":25}',
        [System.Text.UTF8Encoding]::new($false)
    )
    [System.IO.File]::WriteAllText(
        (Join-Path $testRoot "state\processedEmails.json"),
        '{"processedEntryIds":[],"processedIdentifiers":[]}',
        [System.Text.UTF8Encoding]::new($false)
    )

    . (Join-Path $projectRoot "scripts\runSingleEmailValidation.ps1")

    $emptyProjectRoot = Join-Path $testRoot "empty-dashboard-project"
    New-Item `
        -ItemType Directory `
        -Path (Join-Path $emptyProjectRoot "reports") `
        -Force |
        Out-Null
    Write-GeneralFailureHtmlReport `
        -ProjectRoot $emptyProjectRoot `
        -Now $fixedNow |
        Out-Null
    $emptyDashboardHtml = [System.IO.File]::ReadAllText(
        (Join-Path $emptyProjectRoot "reports\general-failure-dashboard.html"),
        [System.Text.Encoding]::UTF8
    )
    Assert-GeneralFailureHtmlTest `
        -Condition (
            $emptyDashboardHtml -match
                '<strong>0</strong><br>Total Failures' -and
            $emptyDashboardHtml -match
                'No persisted general failure or incident records were found'
        ) `
        -Name "An empty active window regenerates a valid zero-count dashboard"

    $fields400 = Get-GeneralEmailExtractedFields -Body (
        "Application: CustomerSync`nEnvironment = Production`nJob Name: NightlySync`nFlow Name: Customer Flow`nStatus: FAILED`nError Code: 400`nError Message: Bad request`nError Description: Invalid payload"
    )
    $fields500 = Get-GeneralEmailExtractedFields -Body (
        "** Error Code : 500 **`n- Error Message: Upstream dependency failed"
    )
    Assert-GeneralFailureHtmlTest `
        -Condition (
            [string]$fields400.ErrorCode -eq "400" -and
            [string]$fields400.ErrorMessage -eq "Bad request" -and
            [string]$fields400.Application -eq "CustomerSync" -and
            [string]$fields500.ErrorCode -eq "500" -and
            [string]$fields500.ErrorMessage -eq "Upstream dependency failed"
        ) `
        -Name "General email field extraction captures 400 and 500 labelled values"

    $missingFields = Get-GeneralEmailExtractedFields -Body "This body has no labelled fields."
    Assert-GeneralFailureHtmlTest `
        -Condition (
            [string]$missingFields.ErrorCode -eq "" -and
            [string]$missingFields.ErrorMessage -eq ""
        ) `
        -Name "Missing or malformed labelled fields are not inferred"

    $firstIncident = New-GeneralFailureHtmlTestIncident `
        -Identifier "synthetic-html-incident-one" `
        -MatchedCondition $matchedCondition
    $secondIncident = New-GeneralFailureHtmlTestIncident `
        -Identifier "synthetic-html-incident-two" `
        -MatchedCondition "Second synthetic failure condition" `
        -WithoutErrorDetails

    Add-GeneralFailureHtmlTestRecord -Record ([PSCustomObject]@{
        SchemaVersion = 1
        ReliableReference = "MAIL-AAAAAAAAAAAAAAAAAAAAAAAA"
        ReceivedTime = $fixedNow.AddDays(-6).ToString("o")
        ReceivedTimeStatus = "Available"
        ProcessedAt = $fixedNow.AddDays(-10).ToString("o")
        SenderDisplayName = "Synthetic Sender"
        SenderEmailAddress = "private.sender@example.test"
        Subject = "Synthetic & <failure> " + $enDash + " " + $testUnicode
        Application = "CustomerSync & <API>"
        SourceId = "customer-sync-test"
        Classification = "FAILURE"
        FailureReason = "Synthetic failure"
        ErrorCode = "E<42"
        ErrorCategory = "Client Error"
        ErrorMessage = "Synthetic error <detail> & d" +
            $eAcute + "j" + $aGrave + " vu"
        ErrorDescription = "Description <script>unsafe()</script> & synthetic"
        MatchedFailureConditions = @($matchedCondition)
        IncidentId = $firstIncident.IncidentReference
        NotificationStatus = "Unavailable"
        InternetMessageId = "<private@example.test>"
        CorrelationId = "private-correlation-value"
        Body = "BODY_SENTINEL_MUST_NOT_BE_REPORTED"
    })
    Add-GeneralFailureHtmlTestRecord -Record ([PSCustomObject]@{
        SchemaVersion = 1
        ReliableReference = "MAIL-BBBBBBBBBBBBBBBBBBBBBBBB"
        Fingerprint = ("B" * 64)
        ReceivedTime = $fixedNow.AddDays(-2).ToString("o")
        ReceivedTimeStatus = "Available"
        ProcessedAt = $fixedNow.AddMinutes(-10).ToString("o")
        SenderDisplayName = ""
        SenderEmailAddress = "another.private@example.test"
        Subject = $null
        Application = $null
        SourceId = $null
        Classification = "FAILURE"
        FailureReason = "Second synthetic failure"
        ErrorCode = $null
        ErrorCategory = $null
        ErrorMessage = $null
        ErrorDescription = $null
        MatchedFailureConditions = @()
        IncidentId = $secondIncident.IncidentReference
        NotificationStatus = "Unavailable"
        Body = "SECOND_BODY_SENTINEL_MUST_NOT_BE_REPORTED"
    })

    for ($index = 1; $index -le 4; $index++) {
        $daysAgo = @(-1, -2.5, -4, -5.5)[$index - 1]
        $null = Add-GeneralFailureHtmlTestWindowRecord `
            -Identifier ("synthetic-window-record-{0}" -f $index) `
            -ReceivedTime $fixedNow.AddDays($daysAgo).ToString("o") `
            -ProcessedAt $fixedNow.AddHours(-1).ToString("o") `
            -Subject ("Synthetic in-window failure {0}" -f $index)
    }

    $scanAccessor = [PSCustomObject]@{
        MessageId = "<dashboard-rescan@example.test>"
    }
    $scanAccessor |
        Add-Member `
            -MemberType ScriptMethod `
            -Name "GetProperty" `
            -Value {
                param([string]$PropertyTag)
                return $this.MessageId
            }
    $scanEmail = [PSCustomObject]@{
        Class = 43
        InternetMessageId = "<dashboard-rescan@example.test>"
        EntryID = "dashboard-rescan-entry"
        StoreID = "dashboard-rescan-store"
        PropertyAccessor = $scanAccessor
        ReceivedTime = $fixedNow.AddDays(-3)
        ProcessedAt = $fixedNow.AddDays(-10)
        SenderName = "Synthetic Rescan Sender"
        SenderEmailAddress = "rescan@example.test"
        Subject = "Synthetic reviewed rescan failure"
        Application = "CustomerSync"
        SourceId = "customer-sync-test"
    }
    $scanIdentifier = Get-EmailProcessingIdentifier -Email $scanEmail
    $scanIncident = New-GeneralFailureHtmlTestIncident `
        -Identifier $scanIdentifier `
        -MatchedCondition "Synthetic rescan failure"
    $scanClassification = [PSCustomObject]@{
        Status = "FAILURE"
        Reason = "Synthetic rescan failure."
        MatchedFailures = @("Synthetic rescan failure")
        ErrorCode = "502"
        ErrorCategory = "Server Error"
        ErrorMessage = "Synthetic rescan error"
        ErrorDescription = "Synthetic rescan description"
    }
    $scanRecordAdded = Add-FailureEmailRecord `
        -Email $scanEmail `
        -Classification $scanClassification `
        -NotificationStatus "Unavailable" `
        -IncidentId $scanIncident.IncidentReference `
        -ProjectRoot $testRoot
    if (-not $scanRecordAdded) {
        throw "The synthetic rescan fixture was not initially registered."
    }

    $boundaryIdentifier = "synthetic-window-boundary"
    $boundaryReference = Get-IncidentReference `
        -IncidentIdentifier $boundaryIdentifier
    $boundaryFingerprint = Get-FailureEmailRegisterHash `
        -Identifier $boundaryIdentifier
    Add-GeneralFailureHtmlTestRecord -Record ([PSCustomObject]@{
        SchemaVersion = 1
        ReliableReference = "MAIL-" + $boundaryFingerprint.Substring(0, 24)
        Fingerprint = $boundaryFingerprint
        ReceivedTime = $fixedNow.AddDays(-7).ToString("o")
        ReceivedTimeStatus = "Available"
        ProcessedAt = $fixedNow.AddDays(-30).ToString("o")
        SenderDisplayName = "Synthetic Boundary Sender"
        SenderEmailAddress = "[REDACTED]"
        Subject = "Synthetic exact-boundary failure"
        Application = "CustomerSync"
        SourceId = "customer-sync-test"
        Classification = "FAILURE"
        FailureReason = "Synthetic exact-boundary failure."
        ErrorCode = "409"
        ErrorCategory = "Client Error"
        ErrorMessage = "Synthetic boundary error"
        ErrorDescription = "Synthetic boundary description"
        MatchedFailureConditions = @("Synthetic boundary condition")
        IncidentId = $boundaryReference
        NotificationStatus = "Unavailable"
    })
    $boundaryIncident = [PSCustomObject]@{
        IncidentReference = $boundaryReference
    }
    $staleIncident = Add-GeneralFailureHtmlTestWindowRecord `
        -Identifier "synthetic-window-stale" `
        -ReceivedTime $fixedNow.AddDays(-7).AddSeconds(-1).ToString("o") `
        -ProcessedAt $fixedNow.AddMinutes(-1).ToString("o") `
        -Subject "Synthetic stale received, recently processed failure"

    $sourceSnapshotBefore = Get-GeneralFailureHtmlTestSourceSnapshot
    $result = Write-GeneralFailureHtmlReport `
        -ProjectRoot $testRoot `
        -Now $fixedNow
    $reportPath = Join-Path $testRoot "reports\general-failure-dashboard.html"
    $html = [System.IO.File]::ReadAllText(
        $reportPath,
        [System.Text.Encoding]::UTF8
    )
    $records = Get-GeneralFailureDashboardRecords `
        -ProjectRoot $testRoot `
        -Now $fixedNow
    $firstRecord = @(
        $records | Where-Object IncidentId -eq $firstIncident.IncidentReference
    )[0]
    $secondRecord = @(
        $records | Where-Object IncidentId -eq $secondIncident.IncidentReference
    )[0]
    $expectedUnicodeHtml = [System.Net.WebUtility]::HtmlEncode($testUnicode)
    $expectedErrorMessageHtml = [System.Net.WebUtility]::HtmlEncode(
        "Synthetic error <detail> & d" + $eAcute + "j" + $aGrave + " vu"
    )
    $expectedErrorDescriptionHtml = [System.Net.WebUtility]::HtmlEncode(
        "Description <script>unsafe()</script> & synthetic"
    )
    $displayTimeZone = [System.TimeZoneInfo]::Local
    $expectedReceivedLocal = [System.TimeZoneInfo]::ConvertTime(
        $fixedNow.AddDays(-6),
        $displayTimeZone
    ).ToString(
        "yyyy-MM-dd HH:mm:ss.fff",
        [System.Globalization.CultureInfo]::InvariantCulture
    )
    $expectedProcessedLocal = [System.TimeZoneInfo]::ConvertTime(
        $fixedNow.AddDays(-10),
        $displayTimeZone
    ).ToString(
        "yyyy-MM-dd HH:mm:ss.fff",
        [System.Globalization.CultureInfo]::InvariantCulture
    )

    Assert-GeneralFailureHtmlTest `
        -Condition (
            $result.Generated -and
            $result.RecordCount -eq 8 -and
            $result.ReportPath -eq $reportPath -and
            (Test-Path -LiteralPath $reportPath -PathType Leaf) -and
            $html.Contains($firstIncident.IncidentReference) -and
            $html.Contains($secondIncident.IncidentReference) -and
            $html.Contains("Persisted records:</strong> 8")
        ) `
        -Name "Persisted incidents and failure records render as multiple report rows"

    $scanRecord = @(
        $records | Where-Object IncidentId -eq $scanIncident.IncidentReference
    )[0]
    $boundaryRecord = @(
        $records | Where-Object IncidentId -eq $boundaryIncident.IncidentReference
    )[0]
    Assert-GeneralFailureHtmlTest `
        -Condition (
            $records.Count -eq 8 -and
            $null -ne $boundaryRecord -and
            $boundaryRecord.HumanReviewStatus -eq "Required" -and
            $null -eq @(
                $records |
                    Where-Object IncidentId -eq $staleIncident.IncidentReference
            )[0] -and
            $null -ne $scanRecord -and
            [datetimeoffset]::Parse($firstRecord.ReceivedTime) -ge
                $fixedNow.AddDays(-7) -and
            [datetimeoffset]::Parse($firstRecord.ProcessedTime) -lt
                $fixedNow.AddDays(-7) -and
            $html.Contains("Synthetic stale received, recently processed failure") -eq $false
        ) `
        -Name "Dashboard includes all records through the 7-day ReceivedTime boundary and excludes stale receipts"

    $initialReviewButtons = [regex]::Matches(
        $html,
        '>Mark as Reviewed</button>'
    ).Count
    $initialIncidentButtons = [regex]::Matches(
        $html,
        'data-incident="(INC-[A-F0-9]{24})"'
    )
    $uniqueInitialIncidentButtons = @(
        $initialIncidentButtons |
            ForEach-Object { $_.Groups[1].Value } |
            Select-Object -Unique
    )
    Assert-GeneralFailureHtmlTest `
        -Condition (
            $initialReviewButtons -eq 8 -and
            $uniqueInitialIncidentButtons.Count -eq 8 -and
            $html.Contains("<strong>8</strong><br>Total Failures") -and
            $html.Contains("<strong>8</strong><br>Pending Reviews") -and
            $html.Contains("<strong>0</strong><br>Reviewed Failures")
        ) `
        -Name "Every failure has its own review action and initial summary counts are accurate"

    Assert-GeneralFailureHtmlTest `
        -Condition (
            $firstRecord.Subject -eq (
                "Synthetic & <failure> " + $enDash + " " + $testUnicode
            ) -and
            $firstRecord.Application -eq "CustomerSync & <API>" -and
            $firstRecord.Source -eq "customer-sync-test" -and
            $firstRecord.Classification -eq "FAILURE" -and
            $firstRecord.ErrorCategory -eq "Client Error" -and
            $firstRecord.ErrorDescription -eq
                "Description <script>unsafe()</script> & synthetic" -and
            [datetimeoffset]::Parse($firstRecord.ReceivedTime).UtcDateTime.Ticks -eq
                $fixedNow.AddDays(-6).UtcDateTime.Ticks -and
            [datetimeoffset]::Parse($firstRecord.ProcessedTime).UtcDateTime.Ticks -eq
                $fixedNow.AddDays(-10).UtcDateTime.Ticks -and
            $firstRecord.HumanReviewStatus -eq "Required" -and
            $firstRecord.LifecycleState -eq "Detected"
        ) `
        -Name "The report joins persisted failure details with incident review and lifecycle fields"

    Assert-GeneralFailureHtmlTest `
        -Condition (
            $html.Contains("&lt;failure&gt;") -and
            $html.Contains("&amp;") -and
            $html.Contains("&lt;script&gt;") -and
            $html.Contains("&lt;/script&gt;") -and
            $html.Contains($expectedUnicodeHtml) -and
            $html.Contains("E&lt;42") -and
            $html.Contains($expectedErrorMessageHtml) -and
            $html.Contains("Client Error") -and
            $html.Contains($expectedErrorDescriptionHtml) -and
            $html.Contains("Received time (local)") -and
            $html.Contains("Processed time (local)") -and
            $html.Contains($expectedReceivedLocal) -and
            $html.Contains($expectedProcessedLocal) -and
            -not $html.Contains($fixedNow.AddDays(-6).ToString("o")) -and
            -not $html.Contains("Description <script>unsafe()")
        ) `
        -Name "HTML values are escaped and timestamps display in local time without UTC offsets"

    Assert-GeneralFailureHtmlTest `
        -Condition (
            $secondRecord.Subject -eq "Not captured" -and
            $secondRecord.Application -eq "Not captured" -and
            $secondRecord.Source -eq "Not captured" -and
            $secondRecord.ReceivedTime -ne "Not captured" -and
            $secondRecord.ErrorCode -eq "Not captured" -and
            $secondRecord.ErrorCategory -eq "Not captured" -and
            $secondRecord.ErrorMessage -eq "Not captured" -and
            $secondRecord.ErrorDescription -eq "Not captured" -and
            $html.Contains("Not captured")
        ) `
        -Name "Missing persisted fields display exactly as Not captured"

    Assert-GeneralFailureHtmlTest `
        -Condition (
            -not $html.Contains("private.sender@example.test") -and
            -not $html.Contains("another.private@example.test") -and
            -not $html.Contains("MAIL-AAAAAAAAAAAAAAAAAAAAAAAA") -and
            -not $html.Contains("<private@example.test>") -and
            -not $html.Contains("private-correlation-value") -and
            -not $html.Contains("BODY_SENTINEL_MUST_NOT_BE_REPORTED") -and
            -not $html.Contains("SECOND_BODY_SENTINEL_MUST_NOT_BE_REPORTED")
        ) `
        -Name "Sender addresses, identifiers, correlation data, and bodies are excluded"

    $secondPublication = Write-GeneralFailureHtmlReport `
        -ProjectRoot $testRoot `
        -Now $fixedNow
    $temporaryFiles = @(
        Get-ChildItem -LiteralPath (Join-Path $testRoot "reports") -File -Force |
            Where-Object {
                $_.Name -match "general-failure-dashboard\.html\.(tmp|bak)$"
            }
    )
    $sourceSnapshotAfter = Get-GeneralFailureHtmlTestSourceSnapshot
    $sourcesUnchanged = ($sourceSnapshotBefore.Count -eq $sourceSnapshotAfter.Count)
    foreach ($relativePath in $sourceSnapshotBefore.Keys) {
        if (
            -not $sourceSnapshotAfter.ContainsKey($relativePath) -or
            $sourceSnapshotBefore[$relativePath] -ne
                $sourceSnapshotAfter[$relativePath]
        ) {
            $sourcesUnchanged = $false
        }
    }
    Assert-GeneralFailureHtmlTest `
        -Condition (
            $secondPublication.Generated -and
            $secondPublication.ReportPath -eq $reportPath -and
            $temporaryFiles.Count -eq 0 -and
            $sourcesUnchanged
        ) `
        -Name "Atomic report refresh cleans temporary files and preserves source JSON/JSONL/CSV"

    $reviewView = Get-GeneralFailureReviewState -ProjectRoot $testRoot
    $fixedReviewTime = $fixedNow.ToOffset(
        [timespan]::FromMinutes(330)
    )
    $review = Set-GeneralFailureIncidentReviewed `
        -ProjectRoot $testRoot `
        -IncidentReference $firstIncident.IncidentReference `
        -Fingerprint ([string]$firstRecord.Fingerprint) `
        -ActionToken $reviewView.ActionToken `
        -ReviewerName "Reviewer O'Neil & Co" `
        -Now $fixedReviewTime
    $duplicateReview = Set-GeneralFailureIncidentReviewed `
        -ProjectRoot $testRoot `
        -IncidentReference $firstIncident.IncidentReference `
        -Fingerprint ([string]$firstRecord.Fingerprint) `
        -ActionToken $reviewView.ActionToken `
        -ReviewerName "Different Reviewer" `
        -Now $fixedReviewTime
    $reviewHtml = [System.IO.File]::ReadAllText($reportPath)
    $expectedReviewLocal = [System.TimeZoneInfo]::ConvertTime(
        $fixedReviewTime,
        $displayTimeZone
    ).ToString(
        "yyyy-MM-dd HH:mm:ss.fff",
        [System.Globalization.CultureInfo]::InvariantCulture
    )
    $reviewState = Get-GeneralFailureReviewState -ProjectRoot $testRoot
    $reviewRecord = @(
        $reviewState.Records |
            Where-Object IncidentReference -eq $firstIncident.IncidentReference
    )[0]
    Assert-GeneralFailureHtmlTest `
        -Condition (
            $review.Changed -and
            -not $duplicateReview.Changed -and
            $reviewRecord.ReviewerName -eq "Reviewer O'Neil & Co" -and
            $reviewRecord.ReviewedAt -eq $fixedReviewTime.ToString("o") -and
            $reviewHtml.Contains("Reviewed") -and
            $reviewHtml.Contains("Reviewer") -and
            $reviewHtml.Contains("&amp; Co") -and
            $reviewHtml.Contains("Reviewed at (local)") -and
            $reviewHtml.Contains($expectedReviewLocal) -and
            -not $reviewHtml.Contains($fixedReviewTime.ToString("o")) -and
            $reviewHtml.Contains("<strong>8</strong><br>Total Failures") -and
            $reviewHtml.Contains("<strong>7</strong><br>Pending Reviews") -and
            $reviewHtml.Contains("<strong>1</strong><br>Reviewed Failures") -and
            [regex]::Matches(
                $reviewHtml,
                '>Mark as Reviewed</button>'
            ).Count -eq 7
        ) `
        -Name "General review persists reviewer and exact timestamp without duplicate review records"

    $boundaryReview = Set-GeneralFailureIncidentReviewed `
        -ProjectRoot $testRoot `
        -IncidentReference $boundaryIncident.IncidentReference `
        -Fingerprint ([string]$boundaryRecord.Fingerprint) `
        -ActionToken $reviewView.ActionToken `
        -ReviewerName "Boundary Reviewer" `
        -Now $fixedReviewTime
    $boundaryAfterReview = @(
        (Get-GeneralFailureDashboardRecords `
                -ProjectRoot $testRoot `
                -Now $fixedNow) |
            Where-Object IncidentId -eq $boundaryIncident.IncidentReference
    )[0]
    Assert-GeneralFailureHtmlTest `
        -Condition (
            $boundaryReview.Changed -and
            $boundaryAfterReview.HumanReviewStatus -eq "Reviewed" -and
            $boundaryAfterReview.Reviewer -eq "Boundary Reviewer" -and
            $boundaryAfterReview.ReviewedAt -eq $fixedReviewTime.ToString("o")
        ) `
        -Name "A persisted failure without an incident snapshot still has a durable review action"

    $scanReview = Set-GeneralFailureIncidentReviewed `
        -ProjectRoot $testRoot `
        -IncidentReference $scanIncident.IncidentReference `
        -Fingerprint ([string]$scanRecord.Fingerprint) `
        -ActionToken $reviewView.ActionToken `
        -ReviewerName "Rescan Reviewer" `
        -Now $fixedReviewTime
    Add-ProcessedEmail -Email $scanEmail -ProjectRoot $testRoot | Out-Null
    $scanInbox = New-SingleItemInboxAdapter `
        -Item $scanEmail `
        -StoreID "dashboard-rescan-store"
    $rescanSummary = Invoke-MonitoringCycle `
        -Inbox $scanInbox `
        -Namespace ([PSCustomObject]@{ Synthetic = $true }) `
        -Configuration ([PSCustomObject]@{}) `
        -ProjectRoot $testRoot `
        -Limit 1 `
        -CycleTimestamp $fixedNow.UtcDateTime
    $postScanRegister = Get-FailureEmailTrackingPage `
        -ProjectRoot $testRoot `
        -NoDateFilter `
        -AllMatching
    $postScanReport = Write-GeneralFailureHtmlReport `
        -ProjectRoot $testRoot `
        -Now $fixedNow
    $postScanHtml = [System.IO.File]::ReadAllText($reportPath)
    $postScanRecord = @(
        (Get-GeneralFailureDashboardRecords `
                -ProjectRoot $testRoot `
                -Now $fixedNow) |
            Where-Object IncidentId -eq $scanIncident.IncidentReference
    )[0]
    Assert-GeneralFailureHtmlTest `
        -Condition (
            $scanReview.Changed -and
            $rescanSummary.DuplicatesSkipped -eq 1 -and
            $rescanSummary.Processed -eq 0 -and
            $rescanSummary.ProcessingErrors -eq 0 -and
            @(
                $postScanRegister.Records |
                    Where-Object IncidentId -eq $scanIncident.IncidentReference
            ).Count -eq 1 -and
            $postScanRecord.HumanReviewStatus -eq "Reviewed" -and
            $postScanRecord.Reviewer -eq "Rescan Reviewer" -and
            $postScanRecord.ReviewedAt -eq $fixedReviewTime.ToString("o") -and
            $postScanReport.RecordCount -eq 8 -and
            $postScanHtml.Contains("<strong>5</strong><br>Pending Reviews") -and
            $postScanHtml.Contains("<strong>3</strong><br>Reviewed Failures")
        ) `
        -Name "A subsequent monitoring scan skips the duplicate without resetting the independent review"

    $escapedProjectRoot = $projectRoot.Replace("'", "''")
    $escapedTestRoot = $testRoot.Replace("'", "''")
    $fixedNowText = $fixedNow.ToString("o")
    $reloadCommand = @'
. '__PROJECT_ROOT__\scripts\runSingleEmailValidation.ps1'
$reloaded = @(Get-GeneralFailureDashboardRecords -ProjectRoot '__TEST_ROOT__' -Now ([datetimeoffset]::Parse('__FIXED_NOW__')))
Write-GeneralFailureHtmlReport -ProjectRoot '__TEST_ROOT__' -Now ([datetimeoffset]::Parse('__FIXED_NOW__')) | Out-Null
$reviewState = Get-GeneralFailureReviewState -ProjectRoot '__TEST_ROOT__'
[PSCustomObject]@{RecordCount=$reloaded.Count; ReviewCount=$reviewState.Records.Count; ActionToken=$reviewState.ActionToken} | ConvertTo-Json -Compress
'@
    $reloadCommand = $reloadCommand.Replace(
        "__PROJECT_ROOT__",
        $escapedProjectRoot
    )
    $reloadCommand = $reloadCommand.Replace("__TEST_ROOT__", $escapedTestRoot)
    $reloadCommand = $reloadCommand.Replace("__FIXED_NOW__", $fixedNowText)
    $reloadOutput = @(
        & powershell.exe -NoProfile -ExecutionPolicy Bypass -Command $reloadCommand 2>&1
    )
    $reloadExitCode = $LASTEXITCODE
    $reloadResult = $null
    if ($reloadExitCode -eq 0 -and $reloadOutput.Count -gt 0) {
        $reloadResult = [string]$reloadOutput[$reloadOutput.Count - 1] |
            ConvertFrom-Json
    }
    $reloadedHtml = [System.IO.File]::ReadAllText($reportPath)
    $expectedReviewerHtml = [System.Net.WebUtility]::HtmlEncode(
        "Reviewer O'Neil & Co"
    )
    Assert-GeneralFailureHtmlTest `
        -Condition (
            $reloadExitCode -eq 0 -and
            $reloadResult.RecordCount -eq 8 -and
            $reloadResult.ReviewCount -eq 3 -and
            $reloadedHtml.Contains($expectedReviewerHtml) -and
            $reloadedHtml.Contains("Boundary Reviewer") -and
            $reloadedHtml.Contains("Rescan Reviewer")
        ) `
        -Name "Review status, identity and dashboard records survive a fresh PowerShell process"

    $laterNow = $fixedNow.AddDays(1).AddSeconds(1)
    $laterRecords = Get-GeneralFailureDashboardRecords `
        -ProjectRoot $testRoot `
        -Now $laterNow
    $laterReviewState = Get-GeneralFailureReviewState -ProjectRoot $testRoot
    $reviewedHistory = @(
        $laterReviewState.Records |
            Where-Object IncidentReference -eq $firstIncident.IncidentReference
    )[0]
    $boundaryHistory = @(
        $laterReviewState.Records |
            Where-Object IncidentReference -eq $boundaryIncident.IncidentReference
    )[0]
    Assert-GeneralFailureHtmlTest `
        -Condition (
            $laterRecords.Count -lt 8 -and
            $null -eq @(
                $laterRecords |
                    Where-Object IncidentId -eq $firstIncident.IncidentReference
            )[0] -and
            $null -ne $reviewedHistory -and
            $reviewedHistory.ReviewerName -eq "Reviewer O'Neil & Co" -and
            $reviewedHistory.ReviewedAt -eq $fixedReviewTime.ToString("o") -and
            $null -ne $boundaryHistory -and
            $boundaryHistory.ReviewerName -eq "Boundary Reviewer"
        ) `
        -Name "Expired failures leave the active dashboard while historical reviews remain persisted"

    $regenerated = Write-GeneralFailureHtmlReport `
        -ProjectRoot $testRoot `
        -Now $fixedNow
    $regeneratedHtml = [System.IO.File]::ReadAllText($reportPath)
    Assert-GeneralFailureHtmlTest `
        -Condition (
            $regenerated.Generated -and
            $regeneratedHtml.Contains("Reviewed") -and
            $regeneratedHtml.Contains("Reviewer") -and
            $regeneratedHtml.Contains("&amp; Co")
        ) `
        -Name "Reviewed status survives dashboard regeneration"

    Write-Host "`nGeneral failure HTML report tests passed: $script:passed"
}
finally {
    if (Test-Path -LiteralPath $testRoot -PathType Container) {
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
        Remove-Item -LiteralPath $testRoot -Recurse -Force
    }
}
