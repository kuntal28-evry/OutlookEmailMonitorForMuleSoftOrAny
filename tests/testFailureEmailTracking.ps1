$ErrorActionPreference = "Stop"
$projectRoot = Split-Path -Parent $PSScriptRoot
$testRoot = Join-Path ([System.IO.Path]::GetTempPath()) (
    "OutlookEmailMonitor-FailureTracking-" + [guid]::NewGuid().ToString("N")
)
$script:passed = 0

function Assert-FailureTracking {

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


function New-SyntheticFailureEmail {

    param(
        [int]$Number,
        [datetimeoffset]$ReceivedTime
    )

    return [PSCustomObject]@{
        InternetMessageId = "<synthetic-failure-$Number@example.test>"
        EntryID = "synthetic-entry-$Number"
        StoreID = "synthetic-store"
        ReceivedTime = $ReceivedTime
        ProcessedAt = $ReceivedTime.AddMinutes(2)
        SenderName = "Synthetic Sender $($Number % 5)"
        SenderEmailAddress = "synthetic-$Number@example.test"
        Subject = "Synthetic failure record {0:D4}" -f $Number
        Body = "SYNTHETIC_PRIVATE_BODY_$Number"
    }
}


try {
    foreach ($directory in @("config", "state", "reports")) {
        New-Item `
            -ItemType Directory `
            -Path (Join-Path $testRoot $directory) `
            -Force |
            Out-Null
    }
    [System.IO.File]::WriteAllText(
        (Join-Path $testRoot "config\failureEmailTracking.json"),
        (@{
                exposeSenderEmailAddress = $false
                displayTimeZoneId = "Local"
                pageSize = 100
            } | ConvertTo-Json),
        [System.Text.UTF8Encoding]::new($false)
    )
    $statePath = Join-Path $testRoot "state\processedEmails.json"
    [System.IO.File]::WriteAllText(
        $statePath,
        '{"processedEntryIds":["preserve-me"],"processedIdentifiers":[]}',
        [System.Text.UTF8Encoding]::new($false)
    )
    $originalStateHash = (Get-FileHash -LiteralPath $statePath -Algorithm SHA256).Hash

    . (Join-Path $projectRoot "src\reporting\incidentReporting.ps1")
    . (Join-Path $projectRoot "src\engine\deduplication.ps1")
    . (Join-Path $projectRoot "src\reporting\failureEmailTracking.ps1")

    $classification = [PSCustomObject]@{
        Status = "FAILURE"
        Reason = "A synthetic failure condition matched."
        MatchedFailures = @("Synthetic job execution failed")
    }
    $baseTime = [datetimeoffset]::Now
    $timer = [System.Diagnostics.Stopwatch]::StartNew()
    $firstEmail = $null
    for ($index = 0; $index -lt 1000; $index++) {
        $receivedTime = $baseTime.
            AddDays(-($index % 3)).
            AddSeconds($index)
        $email = New-SyntheticFailureEmail `
            -Number $index `
            -ReceivedTime $receivedTime
        if ($index -eq 0) {
            $firstEmail = $email
        }
        $added = Add-FailureEmailRecord `
            -Email $email `
            -Classification $classification `
            -NotificationStatus "Generated" `
            -IncidentId ("INC-SYNTHETIC-{0:D4}" -f $index) `
            -ProjectRoot $testRoot
        if (-not $added) {
            throw "A distinct synthetic email was incorrectly treated as a duplicate."
        }
    }
    $writeElapsedSeconds = $timer.Elapsed.TotalSeconds
    $registerFiles = @(
        Get-ChildItem `
            -LiteralPath (Join-Path $testRoot "reports\failure-emails") `
            -Filter "*.jsonl" `
            -File
    )
    $persistedRecords = @(
        foreach ($file in $registerFiles) {
            Get-Content -LiteralPath $file.FullName |
                ForEach-Object { $_ | ConvertFrom-Json }
        }
    )
    Assert-FailureTracking `
        -Condition ($persistedRecords.Count -eq 1000) `
        -Name "One thousand synthetic FAILURE records persist across daily partitions"
    Assert-FailureTracking `
        -Condition (
            $persistedRecords[0].ReceivedTime -match "[+-]\d{2}:\d{2}$" -and
            $persistedRecords[0].ProcessedAt -match "[+-]\d{2}:\d{2}$" -and
            $persistedRecords[0].ReceivedTime -ne $persistedRecords[0].ProcessedAt
        ) `
        -Name "ReceivedTime and ProcessedAt are separate ISO 8601 UTC timestamps"
    Assert-FailureTracking `
        -Condition (
            $persistedRecords[0].SenderEmailAddress -eq "[REDACTED]" -and
            -not ($persistedRecords | ConvertTo-Json -Depth 6).Contains(
                "synthetic-0@example.test"
            ) -and
            -not ($persistedRecords | ConvertTo-Json -Depth 6).Contains(
                "SYNTHETIC_PRIVATE_BODY"
            ) -and
            -not ($persistedRecords | ConvertTo-Json -Depth 6).Contains(
                "synthetic-entry-0"
            ) -and
            $persistedRecords[0].ReliableReference -match "^MAIL-[A-Fa-f0-9]{24}$"
        ) `
        -Name "Default privacy redacts sender addresses, bodies, and raw identifiers"
    Assert-FailureTracking `
        -Condition (-not (Add-FailureEmailRecord `
                -Email $firstEmail `
                -Classification $classification `
                -NotificationStatus "Generated" `
                -IncidentId "INC-SYNTHETIC-0000" `
                -ProjectRoot $testRoot)) `
        -Name "Repeated registration of the same reliable identifier is prevented"

    $script:FailureEmailTrackingIndexCache = @{}
    Assert-FailureTracking `
        -Condition (-not (Add-FailureEmailRecord `
                -Email $firstEmail `
                -Classification $classification `
                -NotificationStatus "Generated" `
                -IncidentId "INC-SYNTHETIC-0000" `
                -ProjectRoot $testRoot)) `
        -Name "Duplicate prevention survives an index-cache reset"

    $allRecords = Get-FailureEmailTrackingPage `
        -ProjectRoot $testRoot `
        -NoDateFilter
    $timer.Stop()
    Assert-FailureTracking `
        -Condition (
            $allRecords.TotalRecords -eq 1000 -and
            $allRecords.Records.Count -eq 100 -and
            $allRecords.PageCount -eq 10
        ) `
        -Name "Pagination returns a bounded first page and accurate totals"
    Write-Host (
        "Performance: 1,000 register writes: {0:N2}s; first-page query: {1:N2}s" -f
        $writeElapsedSeconds,
        ($timer.Elapsed.TotalSeconds - $writeElapsedSeconds)
    )

    $pageTwo = Get-FailureEmailTrackingPage `
        -ProjectRoot $testRoot `
        -NoDateFilter `
        -PageNumber 2
    $pageOneSubjects = @($allRecords.Records | ForEach-Object { $_.Subject })
    Assert-FailureTracking `
        -Condition (
            $pageTwo.Records.Count -eq 100 -and
            @(
                $pageTwo.Records |
                    Where-Object { $pageOneSubjects -contains $_.Subject }
            ).Count -eq 0
        ) `
        -Name "Pagination returns non-overlapping records"

    $newest = Get-FailureEmailTrackingPage `
        -ProjectRoot $testRoot `
        -NoDateFilter `
        -SortOrder "NewestFirst"
    $oldest = Get-FailureEmailTrackingPage `
        -ProjectRoot $testRoot `
        -NoDateFilter `
        -SortOrder "OldestFirst"
    Assert-FailureTracking `
        -Condition (
            [datetimeoffset]$oldest.Records[0].ReceivedTime -lt
            [datetimeoffset]$newest.Records[0].ReceivedTime
        ) `
        -Name "Newest-first and oldest-first sorting use ReceivedTime"

    $today = [datetime]::Today
    $dateFiltered = Get-FailureEmailTrackingPage `
        -ProjectRoot $testRoot `
        -StartDate $today `
        -EndDate $today
    Assert-FailureTracking `
        -Condition (
            $dateFiltered.TotalRecords -gt 0 -and
            $dateFiltered.TotalRecords -lt 1000 -and
            @(
                $dateFiltered.Records |
                    Where-Object {
                        ([datetimeoffset]$_.ReceivedTime).ToLocalTime().Date -ne
                            $today
                    }
            ).Count -eq 0
        ) `
        -Name "Date filtering uses the configured local timezone date"

    $subjectFiltered = Get-FailureEmailTrackingPage `
        -ProjectRoot $testRoot `
        -NoDateFilter `
        -SubjectSearch "record 0007"
    $senderFiltered = Get-FailureEmailTrackingPage `
        -ProjectRoot $testRoot `
        -NoDateFilter `
        -SenderFilter "Synthetic Sender 2"
    Assert-FailureTracking `
        -Condition (
            $subjectFiltered.TotalRecords -eq 1 -and
            $subjectFiltered.Records[0].Subject -eq
                "Synthetic failure record 0007" -and
            $senderFiltered.TotalRecords -gt 0 -and
            @(
                $senderFiltered.Records |
                    Where-Object { $_.Sender -notlike "Synthetic Sender 2*" }
            ).Count -eq 0
        ) `
        -Name "Subject search and sender filtering work without exposing addresses"

    $missingTimeEmail = [PSCustomObject]@{
        InternetMessageId = "<synthetic-missing-time@example.test>"
        EntryID = "synthetic-missing-time-entry"
        StoreID = "synthetic-store"
        ReceivedTime = $null
        SenderName = "Synthetic Missing-Time Sender"
        SenderEmailAddress = "missing-time@example.test"
        Subject = "Synthetic missing received timestamp"
        Body = "PRIVATE BODY"
    }
    $null = Add-FailureEmailRecord `
        -Email $missingTimeEmail `
        -Classification $classification `
        -NotificationStatus "Unavailable" `
        -IncidentId "INC-SYNTHETIC-MISSING-TIME" `
        -ProjectRoot $testRoot
    $missingTimeRecord = Get-FailureEmailTrackingPage `
        -ProjectRoot $testRoot `
        -NoDateFilter `
        -SenderFilter "Missing-Time Sender"
    Assert-FailureTracking `
        -Condition (
            $missingTimeRecord.TotalRecords -eq 1 -and
            $null -eq $missingTimeRecord.Records[0].ReceivedTime -and
            $missingTimeRecord.Records[0].ReceivedTimeStatus -eq "Missing" -and
            $null -ne $missingTimeRecord.Records[0].ProcessedAt
        ) `
        -Name "Missing ReceivedTime remains unavailable rather than using processing time"

    $comReceivedTime = [datetime]::SpecifyKind(
        [datetime]::new(2026, 12, 11, 21, 11, 10),
        [System.DateTimeKind]::Unspecified
    )
    $comEmail = [PSCustomObject]@{
        InternetMessageId = "<synthetic-outlook-com-time@example.test>"
        EntryID = "synthetic-outlook-com-time-entry"
        StoreID = "synthetic-store"
        ReceivedTime = $comReceivedTime
        ProcessedAt = [datetimeoffset]::Now
        SenderName = "Synthetic COM-Time Sender"
        SenderEmailAddress = "com-time@example.test"
        Subject = "Synthetic Outlook COM timestamp"
        Body = "PRIVATE BODY"
    }
    $expectedComInstant = [datetimeoffset]::new(
        $comReceivedTime,
        [System.TimeZoneInfo]::Local.GetUtcOffset($comReceivedTime)
    ).ToUniversalTime()
    $null = Add-FailureEmailRecord `
        -Email $comEmail `
        -Classification $classification `
        -NotificationStatus "Generated" `
        -IncidentId "INC-SYNTHETIC-COM-TIME" `
        -ProjectRoot $testRoot
    $comRecord = Get-FailureEmailTrackingPage `
        -ProjectRoot $testRoot `
        -NoDateFilter `
        -SenderFilter "COM-Time Sender"
    $storedComRecord = @(
        Get-ChildItem `
            -LiteralPath (Join-Path $testRoot "reports\failure-emails") `
            -Filter "*.jsonl" `
            -File |
            ForEach-Object {
                Get-Content -LiteralPath $_.FullName |
                    ForEach-Object { $_ | ConvertFrom-Json }
            } |
            Where-Object {
                $_.Subject -eq "Synthetic Outlook COM timestamp"
            }
    )
    Assert-FailureTracking `
        -Condition (
            $comRecord.TotalRecords -eq 1 -and
            $comRecord.Records[0].ReceivedTimeStatus -eq "Available" -and
            ([datetimeoffset]$storedComRecord[0].ReceivedTime).Equals(
                $expectedComInstant
            ) -and
            -not $storedComRecord[0].ReceivedTime.Equals(
                $storedComRecord[0].ProcessedAt
            )
        ) `
        -Name "Outlook COM DateTime retains its host-local instant through failure-register persistence"

    $invalidTimeEmail = [PSCustomObject]@{
        InternetMessageId = "<synthetic-invalid-time@example.test>"
        EntryID = "synthetic-invalid-time-entry"
        StoreID = "synthetic-store"
        ReceivedTime = "not-a-valid-timestamp"
        ProcessedAt = [datetimeoffset]::Now
        SenderName = "Synthetic Invalid-Time Sender"
        SenderEmailAddress = "invalid-time@example.test"
        Subject = "Synthetic invalid received timestamp"
        Body = "PRIVATE BODY"
    }
    $null = Add-FailureEmailRecord `
        -Email $invalidTimeEmail `
        -Classification $classification `
        -NotificationStatus "Generated" `
        -IncidentId "INC-SYNTHETIC-INVALID-TIME" `
        -ProjectRoot $testRoot
    $invalidTimeRecord = Get-FailureEmailTrackingPage `
        -ProjectRoot $testRoot `
        -NoDateFilter `
        -SenderFilter "Invalid-Time Sender"
    Assert-FailureTracking `
        -Condition (
            $invalidTimeRecord.TotalRecords -eq 1 -and
            $null -eq $invalidTimeRecord.Records[0].ReceivedTime -and
            $invalidTimeRecord.Records[0].ReceivedTimeStatus -eq "Invalid" -and
            $invalidTimeRecord.InvalidRecordCount -gt 0
        ) `
        -Name "Invalid ReceivedTime is flagged explicitly and never replaced with ProcessedAt"

    $export = Export-FailureEmailTrackingCsv `
        -ProjectRoot $testRoot `
        -NoDateFilter `
        -SubjectSearch "record 0007"
    $exportContent = Get-Content -LiteralPath $export.Path -Raw
    Assert-FailureTracking `
        -Condition (
            $export.ExportedCount -eq 1 -and
            $exportContent.Contains("Synthetic failure record 0007") -and
            -not $exportContent.Contains("synthetic-7@example.test") -and
            -not $exportContent.Contains("synthetic-entry-7") -and
            -not $exportContent.Contains("InternetMessageId")
        ) `
        -Name "CSV exports filtered fields while keeping email addresses and identifiers private"

    [System.IO.File]::WriteAllText(
        (Join-Path $testRoot "config\failureEmailTracking.json"),
        (@{
                exposeSenderEmailAddress = $true
                displayTimeZoneId = "Local"
                pageSize = 100
            } | ConvertTo-Json),
        [System.Text.UTF8Encoding]::new($false)
    )
    $authorizedEmail = New-SyntheticFailureEmail `
        -Number 1001 `
        -ReceivedTime ([datetimeoffset]::Now)
    $null = Add-FailureEmailRecord `
        -Email $authorizedEmail `
        -Classification $classification `
        -NotificationStatus "Generated" `
        -IncidentId "INC-SYNTHETIC-1001" `
        -ProjectRoot $testRoot
    $authorizedRecord = Get-FailureEmailTrackingPage `
        -ProjectRoot $testRoot `
        -NoDateFilter `
        -SenderFilter "synthetic-1001@example.test"
    Assert-FailureTracking `
        -Condition (
            $authorizedRecord.TotalRecords -eq 1 -and
            $authorizedRecord.Records[0].Sender.Contains(
                "synthetic-1001@example.test"
            )
        ) `
        -Name "Authorized privacy configuration permits sender-address display"

    $longApplicationCode = "APP-" + ("SEGMENT-" * 40)
    $extendedEmail = New-SyntheticFailureEmail `
        -Number 1002 `
        -ReceivedTime ([datetimeoffset]::Now)
    $extendedEmail |
        Add-Member -MemberType NoteProperty -Name "Application" -Value "CustomerSync"
    $extendedEmail |
        Add-Member -MemberType NoteProperty -Name "SourceId" -Value "customer-sync"
    $extendedClassification = [PSCustomObject]@{
        Status = "FAILURE"
        Reason = "Explicit synthetic failure status."
        MatchedFailures = @("Explicit synthetic failure status")
        ErrorCode = $longApplicationCode
        ErrorCategory = "Application Error"
        ErrorMessage = "Message <detail> & safely persisted"
        ErrorDescription = "Description <detail> & safely persisted"
    }
    $null = Add-FailureEmailRecord `
        -Email $extendedEmail `
        -Classification $extendedClassification `
        -NotificationStatus "Generated" `
        -IncidentId "INC-SYNTHETIC-1002" `
        -ProjectRoot $testRoot
    $extendedRecord = Get-FailureEmailTrackingPage `
        -ProjectRoot $testRoot `
        -NoDateFilter `
        -SenderFilter "Synthetic Sender 2"
    $reloadedExtended = @(
        $extendedRecord.Records |
            Where-Object Subject -eq "Synthetic failure record 1002"
    ) | Select-Object -First 1
    Assert-FailureTracking `
        -Condition (
            $null -ne $reloadedExtended -and
            $reloadedExtended.ErrorCode -eq $longApplicationCode -and
            $reloadedExtended.ErrorCategory -eq "Application Error" -and
            $reloadedExtended.ErrorMessage -eq "Message <detail> & safely persisted" -and
            $reloadedExtended.ErrorDescription -eq "Description <detail> & safely persisted"
        ) `
        -Name "Long application error codes and labelled message fields survive failure-register reload"

    $currentPartition = Join-Path `
        (Join-Path $testRoot "reports\failure-emails") `
        (([datetimeoffset]::Now.UtcDateTime).ToString("yyyy-MM-dd") + ".jsonl")
    [System.IO.File]::AppendAllText(
        $currentPartition,
        "{invalid-json}" + [Environment]::NewLine,
        [System.Text.UTF8Encoding]::new($false)
    )
    $invalidData = Get-FailureEmailTrackingPage `
        -ProjectRoot $testRoot `
        -NoDateFilter
    Assert-FailureTracking `
        -Condition (
            $invalidData.Availability -eq "Partial" -and
            $invalidData.InvalidRecordCount -gt 0
        ) `
        -Name "Invalid register records are ignored and surfaced as partial data"

    Assert-FailureTracking `
        -Condition (
            (Get-FileHash -LiteralPath $statePath -Algorithm SHA256).Hash -eq
                $originalStateHash
        ) `
        -Name "Existing processed-email state remains unchanged"

    Write-Host "`nFailure email tracking tests passed: $script:passed"
}
finally {
    if (Test-Path -LiteralPath $testRoot) {
        Remove-Item -LiteralPath $testRoot -Recurse -Force
    }
}
