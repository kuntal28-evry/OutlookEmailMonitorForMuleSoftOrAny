$ErrorActionPreference = "Stop"
$projectRoot = Split-Path -Parent $PSScriptRoot
. (Join-Path $projectRoot "src\reporting\dashboard.ps1")

$script:passed = 0
$script:total = 0

function Assert-DashboardTest {

    param(
        [bool]$Condition,
        [string]$Name
    )

    $script:total++
    if (-not $Condition) {
        throw "FAILED: $Name"
    }

    $script:passed++
    Write-Host "PASS: $Name"
}

$comStyleDateTime = [datetime]::SpecifyKind(
    [datetime]::new(2026, 12, 11, 21, 11, 10, 612),
    [System.DateTimeKind]::Unspecified
)
$comStyleInstant = [datetimeoffset]::new(
    $comStyleDateTime,
    [System.TimeZoneInfo]::Local.GetUtcOffset($comStyleDateTime)
).ToUniversalTime()
$expectedDisplayedTime = [System.TimeZoneInfo]::ConvertTime(
    $comStyleInstant,
    [System.TimeZoneInfo]::Local
).ToString("yyyy-MM-dd HH:mm:ss.fff zzz")
Assert-DashboardTest `
    -Condition (
        (Format-FailureEmailTrackingTimestamp `
            -Value $comStyleInstant.ToString("o") `
            -TimeZoneId ([System.TimeZoneInfo]::Local.Id)) -eq
            $expectedDisplayedTime
    ) `
    -Name "Dashboard preserves milliseconds and formats ReceivedTime in the configured local timezone"
Assert-DashboardTest `
    -Condition (
        (Format-FailureEmailTrackingTimestamp `
            -Value $null `
            -TimeZoneId ([System.TimeZoneInfo]::Local.Id) `
            -TimestampStatus "Missing") -eq
            "Not available (missing timestamp)" -and
        (Format-FailureEmailTrackingTimestamp `
            -Value $null `
            -TimeZoneId ([System.TimeZoneInfo]::Local.Id) `
            -TimestampStatus "Invalid") -eq
            "Not available (invalid timestamp)"
    ) `
    -Name "Dashboard distinguishes missing and invalid ReceivedTime values"


function New-TestDashboardRoot {

    $path = Join-Path `
        ([System.IO.Path]::GetTempPath()) `
        ("OutlookEmailMonitor-dashboard-" + [guid]::NewGuid().ToString("N"))
    foreach ($directory in @(
            "logs",
            "state",
            "config",
            "reports\incidents"
        )) {
        New-Item `
            -ItemType Directory `
            -Path (Join-Path $path $directory) `
            -Force |
            Out-Null
    }

    return $path
}


function Write-TestJson {

    param(
        [string]$Path,
        $Value
    )

    $json = ConvertTo-Json -InputObject $Value -Depth 12
    [System.IO.File]::WriteAllText(
        $Path,
        $json,
        [System.Text.UTF8Encoding]::new($false)
    )
}


function Add-TestJsonLine {

    param(
        [string]$Path,
        $Value
    )

    $json = ConvertTo-Json -InputObject $Value -Depth 8 -Compress
    [System.IO.File]::AppendAllText(
        $Path,
        $json + [Environment]::NewLine,
        [System.Text.UTF8Encoding]::new($false)
    )
}


function New-TestPatternAnalysis {

    param(
        [datetime]$Timestamp
    )

    $timestampText = $Timestamp.ToUniversalTime().ToString("o")
    $pattern = [PSCustomObject]@{
        PatternId = "PAT-0123456789ABCDEF"
        MatchType = "EXACT"
        Description = "Synthetic database timeout"
        JobOrProcessName = "NightlyImport"
        OccurrenceCount = 2
        PriorOccurrenceCount = 1
        SimilarityScore = 1.0
        FirstSeenUtc = $Timestamp.AddDays(-1).ToUniversalTime().ToString("o")
        LastSeenUtc = $timestampText
        Sources = @("IncidentReport", "Current")
        SameRootCauseAssumed = $false
        HumanReviewRequired = $true
    }

    return [PSCustomObject]@{
        AnalysisStatus = "ANALYZED"
        WindowDays = 30
        MinimumOccurrences = 2
        SimilarityThreshold = 0.6
        HistoricalRecordsUsed = 1
        InvalidRecordsIgnored = 0
        Patterns = @($pattern)
        DeterministicSummary = "One synthetic recurring pattern was identified."
        AIAdvisory = $null
        HumanReviewRequired = $true
    }
}


function Add-TestIncident {

    param(
        [string]$Root,
        [string]$Identifier,
        [string]$Reason,
        [datetime]$Timestamp,
        $PatternAnalysis
    )

    $classification = [PSCustomObject]@{
        Status = "FAILURE"
        Reason = $Reason
        MatchedFailures = @("Synthetic database timeout")
        MatchedRecoveries = @()
        EvaluatedAt = $Timestamp
    }
    $report = New-IncidentReport `
        -IncidentIdentifier $Identifier `
        -Classification $classification `
        -NotificationGenerationStatus "Generated" `
        -FailurePatternAnalysis $PatternAnalysis
    $null = Export-IncidentReport `
        -IncidentReport $report `
        -ProjectRoot $Root
    return [string]$report.IncidentReference
}


function Get-TestRootHashes {

    param(
        [string]$Root
    )

    $hashes = @{}
    foreach ($file in Get-ChildItem -LiteralPath $Root -File -Recurse) {
        $sha = [System.Security.Cryptography.SHA256]::Create()
        try {
            $bytes = [System.IO.File]::ReadAllBytes($file.FullName)
            $hashes[$file.FullName] = [System.BitConverter]::ToString(
                $sha.ComputeHash($bytes)
            )
        }
        finally {
            $sha.Dispose()
        }
    }

    return $hashes
}


$emptyRoot = New-TestDashboardRoot
$missingRoot = New-TestDashboardRoot
$dataRoot = New-TestDashboardRoot
$invalidHistoryRoot = New-TestDashboardRoot
$launcherRoot = New-TestDashboardRoot
$missingLauncherRoot = New-TestDashboardRoot

Get-ChildItem -LiteralPath $missingRoot -Directory |
    Remove-Item -Recurse -Force

try {
    Write-TestJson `
        -Path (Join-Path $emptyRoot "state\processedEmails.json") `
        -Value ([PSCustomObject]@{
            processedEntryIds = @()
            processedIdentifiers = @()
        })
    Write-TestJson `
        -Path (Join-Path $emptyRoot "state\notificationHistory.json") `
        -Value ([PSCustomObject]@{ notifications = @() })

    $emptyData = Get-OperationalDashboardData `
        -ProjectRoot $emptyRoot `
        -Now ([datetime]::SpecifyKind([datetime]"2030-01-01T12:00:00", "Utc"))
    Assert-DashboardTest `
        -Condition (
            $emptyData.ProcessedEmails.Availability -eq "Available" -and
            $emptyData.ProcessedEmails.Value -eq 0
        ) `
        -Name "Empty processed state is shown as zero"
    Assert-DashboardTest `
        -Condition (
            $emptyData.SuccessCount.Value -eq 0 -and
            $emptyData.FailureCount.Value -eq 0 -and
            $emptyData.UnknownCount.Value -eq 0 -and
            $emptyData.ClassificationDataAvailability -eq "Available"
        ) `
        -Name "Empty log directory is distinct from unavailable logs"
    Assert-DashboardTest `
        -Condition (
            $emptyData.OpenIncidents.Value -eq 0 -and
            $emptyData.HumanReviewsPending.Value -eq 0 -and
            $emptyData.RecentFailureIncidents.Items.Count -eq 0
        ) `
        -Name "Empty incident directory reports zero incidents"
    Assert-DashboardTest `
        -Condition (
            $emptyData.NotificationsGenerated.Value -eq 0 -and
            $emptyData.NotificationsFailed.Value -eq 0 -and
            $emptyData.NotificationsSuppressed.Value -eq 0
        ) `
        -Name "Empty notification history reports zero counts"
    Assert-DashboardTest `
        -Condition (
            $emptyData.MonitoringHealth.Status -eq "Unavailable" -and
            $emptyData.LastSuccessfulPollingCycle.Availability -eq "Unavailable"
        ) `
        -Name "Missing heartbeat is unavailable"
    Assert-DashboardTest `
        -Condition (
            $emptyData.AI.Enabled -eq $false -and
            $emptyData.AI.Availability -eq "Disabled" -and
            $emptyData.RecurringPatterns.Availability -eq "Disabled"
        ) `
        -Name "AI and pattern analysis are disabled when configuration is absent"

    $originalModelCheck = (Get-Command Test-OllamaModelAvailable).ScriptBlock
    try {
        Set-Item Function:\Test-OllamaModelAvailable -Value {
            throw "Disabled AI must not probe Ollama."
        }
        $disabledAIData = Get-OperationalDashboardData `
            -ProjectRoot $emptyRoot `
            -Now ([datetime]::SpecifyKind([datetime]"2030-01-01T12:00:00", "Utc"))
        Assert-DashboardTest `
            -Condition (
                $disabledAIData.AI.Availability -eq "Disabled" -and
                $disabledAIData.AI.ConfigurationAvailability -eq "Available"
            ) `
            -Name "Disabled AI does not probe the local Ollama service"
    }
    finally {
        Set-Item Function:\Test-OllamaModelAvailable -Value $originalModelCheck
    }

    $missingData = Get-OperationalDashboardData `
        -ProjectRoot $missingRoot `
        -Now ([datetime]::SpecifyKind([datetime]"2030-01-01T12:00:00", "Utc"))
    Assert-DashboardTest `
        -Condition (
            $missingData.ProcessedEmails.Availability -eq "Unavailable" -and
            $missingData.ClassificationDataAvailability -eq "Unavailable" -and
            $missingData.OpenIncidents.Availability -eq "Unavailable" -and
            $missingData.NotificationsGenerated.Availability -eq "Unavailable"
        ) `
        -Name "Missing reports and state remain unavailable rather than zero"

    $now = (Get-Date).ToUniversalTime()
    $statePath = Join-Path $dataRoot "state\processedEmails.json"
    Write-TestJson -Path $statePath -Value ([PSCustomObject]@{
        processedEntryIds = @("legacy-entry")
        processedIdentifiers = @(
            "InternetMessageId:<synthetic-1@example.test>",
            "InternetMessageId:<synthetic-1@example.test>"
        )
    })
    Write-TestJson `
        -Path (Join-Path $dataRoot "state\notificationHistory.json") `
        -Value ([PSCustomObject]@{
            notifications = @(
                [PSCustomObject]@{ status = "Generated"; identifier = "secret-1" },
                [PSCustomObject]@{ status = "Failed"; identifier = "secret-2" },
                [PSCustomObject]@{
                    status = "Suppressed as duplicate"
                    identifier = "secret-3"
                }
            )
        })
    Write-TestJson `
        -Path (Join-Path $dataRoot "state\health.json") `
        -Value ([PSCustomObject]@{
            TimestampUtc = $now.AddMinutes(-1).ToString("o")
            ProcessId = 9876
            ProcessStatus = "Running"
            LastSuccessfulPollingCycle = $now.AddMinutes(-3).ToString("o")
        })
    Write-TestJson `
        -Path (Join-Path $dataRoot "config\failurePatterns.json") `
        -Value ([PSCustomObject]@{
            enabled = $true
            windowDays = 30
            minimumOccurrences = 2
            similarityThreshold = 0.6
        })

    $monitoringLog = Join-Path `
        $dataRoot `
        ("logs\monitoring-{0}.jsonl" -f $now.ToString("yyyy-MM-dd"))
    Add-TestJsonLine -Path $monitoringLog -Value ([PSCustomObject]@{
        TimestampUtc = $now.AddMinutes(-3).ToString("o")
        Classification = "SUCCESS"
        Reason = "synthetic success"
        ErrorMessage = $null
    })
    Add-TestJsonLine -Path $monitoringLog -Value ([PSCustomObject]@{
        TimestampUtc = $now.AddMinutes(-2).ToString("o")
        Classification = "FAILURE"
        Reason = "synthetic failure"
        ErrorMessage = "synthetic error for dashboard-test@example.test token=do-not-show"
        Body = "SENSITIVE_BODY_SHOULD_NOT_APPEAR"
    })
    Add-TestJsonLine -Path $monitoringLog -Value ([PSCustomObject]@{
        TimestampUtc = $now.AddMinutes(-1).ToString("o")
        Classification = "UNKNOWN"
        Reason = "synthetic unknown"
        ErrorMessage = $null
    })
    [System.IO.File]::AppendAllText(
        $monitoringLog,
        "{invalid-json}" + [Environment]::NewLine,
        [System.Text.UTF8Encoding]::new($false)
    )

    $operationalLog = Join-Path `
        $dataRoot `
        ("logs\operational-{0}.jsonl" -f $now.ToString("yyyy-MM-dd"))
    Add-TestJsonLine -Path $operationalLog -Value ([PSCustomObject]@{
        TimestampUtc = $now.ToString("o")
        ProcessId = 9876
        Event = "RecoverableCycleError"
        Status = "Recovering"
        Detail = "Synthetic temporary Outlook connection issue."
    })

    $patternAnalysis = New-TestPatternAnalysis -Timestamp $now.AddDays(-1)
    $firstReference = Add-TestIncident `
        -Root $dataRoot `
        -Identifier "synthetic-dashboard-incident-1" `
        -Reason "Synthetic failure for report-test@example.test" `
        -Timestamp $now.AddDays(-1) `
        -PatternAnalysis $patternAnalysis
    $closedReference = Add-TestIncident `
        -Root $dataRoot `
        -Identifier "synthetic-dashboard-incident-2" `
        -Reason "Second synthetic database failure" `
        -Timestamp $now.AddHours(-2) `
        -PatternAnalysis $null
    Set-IncidentLifecycleState `
        -IncidentReference $closedReference `
        -LifecycleState "Closed" `
        -ProjectRoot $dataRoot |
        Out-Null
    New-Item `
        -ItemType Directory `
        -Path (Join-Path $dataRoot "reports\incidents\invalid") `
        -Force |
        Out-Null
    [System.IO.File]::WriteAllText(
        (Join-Path $dataRoot "reports\incidents\invalid\incident-invalid.json"),
        "{invalid-json}",
        [System.Text.UTF8Encoding]::new($false)
    )

    $sourceHashes = Get-TestRootHashes -Root $dataRoot
    $normalData = Get-OperationalDashboardData `
        -ProjectRoot $dataRoot `
        -HeartbeatStaleAfterMinutes 5 `
        -Now $now
    Assert-DashboardTest `
        -Condition (
            $normalData.ProcessedEmails.Value -eq 2
        ) `
        -Name "Processed count deduplicates reliable and legacy identifiers"
    Assert-DashboardTest `
        -Condition (
            $normalData.SuccessCount.Value -eq 1 -and
            $normalData.FailureCount.Value -eq 1 -and
            $normalData.UnknownCount.Value -eq 1 -and
            $normalData.ClassificationDataAvailability -eq "Partial"
        ) `
        -Name "Classification totals include records and flag invalid log JSON"
    Assert-DashboardTest `
        -Condition (
            $normalData.OpenIncidents.Value -eq 1 -and
            $normalData.HumanReviewsPending.Value -eq 1 -and
            $normalData.RecentFailureIncidents.Items.Count -eq 2 -and
            $normalData.RecentFailureIncidents.Availability -eq "Partial"
        ) `
        -Name "Multiple incidents distinguish open state and pending reviews"
    Assert-DashboardTest `
        -Condition (
            $normalData.RecurringPatterns.Availability -eq "Available" -and
            $normalData.RecurringPatterns.Count -eq 1 -and
            $normalData.RecurringPatterns.Items[0].MatchType -eq "EXACT"
        ) `
        -Name "Stored recurring pattern summaries are displayed"
    Assert-DashboardTest `
        -Condition (
            $normalData.NotificationsGenerated.Value -eq 1 -and
            $normalData.NotificationsFailed.Value -eq 1 -and
            $normalData.NotificationsSuppressed.Value -eq 1
        ) `
        -Name "Notification history statuses are counted"
    Assert-DashboardTest `
        -Condition (
            $normalData.MonitoringHealth.Status -eq "Healthy" -and
            $null -ne $normalData.LastSuccessfulPollingCycle.Value
        ) `
        -Name "Fresh heartbeat and successful polling time are shown"
    Assert-DashboardTest `
        -Condition (
            $normalData.RecentProcessingErrors.Items.Count -eq 2 -and
            @(
                $normalData.RecentProcessingErrors.Items |
                    Where-Object {
                        $_.Detail -match "\[REDACTED_EMAIL\]"
                    }
            ).Count -eq 1
        ) `
        -Name "Recent errors are summarized with sensitive values redacted"
    $cachedMonitoringPath = [System.IO.Path]::GetFullPath($monitoringLog)
    $cachedMonitoringSummary =
        $script:OperationalDashboardLogCache[$cachedMonitoringPath].Summary
    $serializedNormalData = ConvertTo-Json -InputObject $normalData -Depth 12
    Assert-DashboardTest `
        -Condition (
            $serializedNormalData -notmatch "dashboard-test@example\.test" -and
            $serializedNormalData -notmatch "do-not-show" -and
            $serializedNormalData -notmatch "SENSITIVE_BODY_SHOULD_NOT_APPEAR" -and
            $serializedNormalData -notmatch "secret-1"
        ) `
        -Name "Dashboard data excludes email bodies, addresses, tokens and identifiers"
    $hashesAfterRead = Get-TestRootHashes -Root $dataRoot
    Assert-DashboardTest `
        -Condition (
            (Compare-Object `
                -ReferenceObject $sourceHashes.Keys `
                -DifferenceObject $hashesAfterRead.Keys).Count -eq 0 -and
            @(
                foreach ($path in $sourceHashes.Keys) {
                    if ($sourceHashes[$path] -ne $hashesAfterRead[$path]) {
                        $path
                    }
                }
            ).Count -eq 0
        ) `
        -Name "Dashboard collection preserves every source file"

    Set-Content `
        -LiteralPath (Join-Path $dataRoot "state\health.json") `
        -Value (ConvertTo-Json -InputObject ([PSCustomObject]@{
            TimestampUtc = $now.AddMinutes(-10).ToString("o")
            ProcessId = 9876
            ProcessStatus = "Running"
            LastSuccessfulPollingCycle = $now.AddMinutes(-12).ToString("o")
        })) `
        -Encoding UTF8
    $staleData = Get-OperationalDashboardData `
        -ProjectRoot $dataRoot `
        -HeartbeatStaleAfterMinutes 5 `
        -Now $now
    Assert-DashboardTest `
        -Condition ($staleData.MonitoringHealth.Status -eq "Stale") `
        -Name "Stale heartbeat is reported as stale"
    Assert-DashboardTest `
        -Condition (
            [object]::ReferenceEquals(
                $cachedMonitoringSummary,
                $script:OperationalDashboardLogCache[$cachedMonitoringPath].Summary
            )
        ) `
        -Name "Unchanged historical monitoring logs are reused from the in-memory refresh cache"

    Add-TestJsonLine -Path $monitoringLog -Value ([PSCustomObject]@{
        TimestampUtc = $now.AddMinutes(1).ToString("o")
        Classification = "SUCCESS"
        Reason = "new synthetic record after refresh"
        ErrorMessage = $null
    })
    $refreshedData = Get-OperationalDashboardData `
        -ProjectRoot $dataRoot `
        -HeartbeatStaleAfterMinutes 5 `
        -Now $now.AddMinutes(1)
    Assert-DashboardTest `
        -Condition (
            $refreshedData.SuccessCount.Value -eq 2 -and
            $refreshedData.RefreshedAtUtc -ne $normalData.RefreshedAtUtc
        ) `
        -Name "A subsequent refresh reads newly appended local data"

    Set-Content `
        -LiteralPath (Join-Path $invalidHistoryRoot "state\notificationHistory.json") `
        -Value "{invalid-json}" `
        -Encoding UTF8
    $invalidHistoryData = Get-OperationalDashboardData `
        -ProjectRoot $invalidHistoryRoot `
        -Now $now
    Assert-DashboardTest `
        -Condition (
            $invalidHistoryData.NotificationsGenerated.Availability -eq "Unavailable" -and
            $invalidHistoryData.NotificationsGenerated.Value -eq $null
        ) `
        -Name "Invalid notification JSON is unavailable rather than zero"

    $originalModelCheck = (Get-Command Test-OllamaModelAvailable).ScriptBlock
    try {
        Set-Item Function:\Test-OllamaModelAvailable -Value {
            param($Model, $TimeoutSeconds)
            return $false
        }
        Write-TestJson `
            -Path (Join-Path $dataRoot "config\ai.json") `
            -Value ([PSCustomObject]@{
                enabled = $true
                model = "synthetic-model"
                timeoutSeconds = 3
            })
        $unavailableAIData = Get-OperationalDashboardData `
            -ProjectRoot $dataRoot `
            -Now $now
        Assert-DashboardTest `
            -Condition (
                $unavailableAIData.AI.Enabled -eq $true -and
                $unavailableAIData.AI.Availability -eq "Unavailable"
            ) `
            -Name "Enabled AI reports local Ollama/model unavailability"
    }
    finally {
        Set-Item Function:\Test-OllamaModelAvailable -Value $originalModelCheck
    }

    Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop
    Add-Type -AssemblyName System.Drawing -ErrorAction Stop
    $cardDefinitions = @(
        @{ Key = "Processed"; Title = "Processed emails" },
        @{ Key = "Success"; Title = "SUCCESS" },
        @{ Key = "Failure"; Title = "FAILURE" },
        @{ Key = "Unknown"; Title = "UNKNOWN" },
        @{ Key = "OpenIncidents"; Title = "Open incidents" },
        @{ Key = "HumanReviews"; Title = "Reviews pending" },
        @{ Key = "NotificationsGenerated"; Title = "Notifications generated" },
        @{ Key = "NotificationsFailed"; Title = "Notifications failed" },
        @{ Key = "NotificationsSuppressed"; Title = "Notifications suppressed" },
        @{ Key = "Health"; Title = "Monitoring health" },
        @{ Key = "LastSuccess"; Title = "Last successful poll" },
        @{ Key = "AI"; Title = "Local AI / Ollama" }
    )
    $cards = @{}
    foreach ($definition in $cardDefinitions) {
        $cards[$definition.Key] = New-OperationalDashboardCard `
            -Title $definition.Title `
            -Value "Loading..." `
            -Scope ""
    }
    $failureStartDate = New-Object System.Windows.Forms.DateTimePicker
    $failureStartDate.ShowCheckBox = $true
    $failureStartDate.Checked = $true
    $failureStartDate.Value = (Get-Date).AddDays(-29)
    $failureEndDate = New-Object System.Windows.Forms.DateTimePicker
    $failureEndDate.ShowCheckBox = $true
    $failureEndDate.Checked = $true
    $failureEndDate.Value = Get-Date
    $failureClassification = New-Object System.Windows.Forms.ComboBox
    [void]$failureClassification.Items.AddRange(@("All", "FAILURE"))
    $failureClassification.SelectedItem = "All"
    $failureSortOrder = New-Object System.Windows.Forms.ComboBox
    [void]$failureSortOrder.Items.AddRange(@("NewestFirst", "OldestFirst"))
    $failureSortOrder.SelectedItem = "NewestFirst"
    $uiState = @{
        ProjectRoot = $emptyRoot
        HeartbeatStaleAfterMinutes = 5
        Cards = $cards
        IncidentGrid = New-OperationalDashboardGrid `
            -ColumnNames @("Incident", "Detected", "Lifecycle", "Human review", "Reason")
        PatternGrid = New-OperationalDashboardGrid `
            -ColumnNames @("Match", "Occurrences", "Job / process", "Similarity", "Description")
        ErrorGrid = New-OperationalDashboardGrid `
            -ColumnNames @("Timestamp", "Source", "Details")
        FailureEmailGrid = New-OperationalDashboardGrid `
            -ColumnNames @(
                "Received date/time",
                "Processed date/time",
                "Sender",
                "Subject",
                "Classification",
                "Failure reason",
                "Incident reference",
                "Notification status"
            )
        FailureEmailPageNumber = 1
        FailureTrackingControls = @{
            StartDate = $failureStartDate
            EndDate = $failureEndDate
            Sender = New-Object System.Windows.Forms.TextBox
            Subject = New-Object System.Windows.Forms.TextBox
            Classification = $failureClassification
            SortOrder = $failureSortOrder
        }
        FailureEmailPageLabel = New-Object System.Windows.Forms.Label
        FailureEmailPreviousButton = New-Object System.Windows.Forms.Button
        FailureEmailNextButton = New-Object System.Windows.Forms.Button
        FailureEmailExportButton = New-Object System.Windows.Forms.Button
        QualityLabel = New-Object System.Windows.Forms.Label
        RefreshLabel = New-Object System.Windows.Forms.Label
    }
    Update-OperationalDashboardView -State $uiState
    Assert-DashboardTest `
        -Condition (
            $cards.Processed.ValueLabel.Text -eq "0" -and
            $cards.AI.ValueLabel.Text -eq "Disabled" -and
            $uiState.IncidentGrid.Rows.Count -eq 1 -and
            $uiState.PatternGrid.Rows.Count -eq 1 -and
            $uiState.FailureEmailGrid.Rows.Count -eq 1 -and
            $uiState.RefreshLabel.Text.StartsWith("Last refresh:")
        ) `
        -Name "WinForms dashboard controls render the refreshed local snapshot"

    $launcherScripts = Join-Path $launcherRoot "scripts"
    $launcherDashboardDirectory = Join-Path `
        $launcherRoot `
        "src\reporting"
    New-Item -ItemType Directory -Path $launcherScripts -Force |
        Out-Null
    New-Item -ItemType Directory -Path $launcherDashboardDirectory -Force |
        Out-Null
    $launcherPath = Join-Path $launcherScripts "openDashboard.ps1"
    Copy-Item `
        -LiteralPath (Join-Path $projectRoot "scripts\openDashboard.ps1") `
        -Destination $launcherPath
    @'
function Show-OperationalDashboard {
    param(
        [string]$ProjectRoot,
        [int]$HeartbeatStaleAfterMinutes
    )
    "LAUNCHER_ROOT=$ProjectRoot;STALE=$HeartbeatStaleAfterMinutes"
}
'@ | Set-Content `
        -LiteralPath (Join-Path $launcherDashboardDirectory "dashboard.ps1") `
        -Encoding UTF8

    foreach ($workingDirectory in @(
            $projectRoot,
            [System.IO.Path]::GetTempPath()
        )) {
        $previousLocation = Get-Location
        try {
            Set-Location -LiteralPath $workingDirectory
            $launcherOutput = @(
                & powershell.exe `
                    -NoProfile `
                    -ExecutionPolicy Bypass `
                    -File $launcherPath `
                    2>&1
            )
            $launcherExitCode = $LASTEXITCODE
        }
        finally {
            Set-Location -LiteralPath $previousLocation
        }

        $launcherText = $launcherOutput | Out-String
        Assert-DashboardTest `
            -Condition (
                $launcherExitCode -eq 0 -and
                $launcherText.Contains("LAUNCHER_ROOT=$launcherRoot") -and
                $launcherText.Contains("STALE=5")
            ) `
            -Name "Launcher resolves project root from its file location across working directories"
    }

    $missingLauncherScripts = Join-Path $missingLauncherRoot "scripts"
    New-Item -ItemType Directory -Path $missingLauncherScripts -Force |
        Out-Null
    $missingLauncherPath = Join-Path `
        $missingLauncherScripts `
        "openDashboard.ps1"
    Copy-Item `
        -LiteralPath (Join-Path $projectRoot "scripts\openDashboard.ps1") `
        -Destination $missingLauncherPath
    $previousLocation = Get-Location
    $previousErrorActionPreference = $ErrorActionPreference
    try {
        Set-Location -LiteralPath ([System.IO.Path]::GetTempPath())
        $ErrorActionPreference = "Continue"
        $missingModuleOutput = @(
            & powershell.exe `
                -NoProfile `
                -ExecutionPolicy Bypass `
                -File $missingLauncherPath `
                2>&1
        )
        $missingModuleExitCode = $LASTEXITCODE
    }
    finally {
        $ErrorActionPreference = $previousErrorActionPreference
        Set-Location -LiteralPath $previousLocation
    }
    $missingModuleText = $missingModuleOutput | Out-String
    Assert-DashboardTest `
        -Condition (
            $missingModuleExitCode -ne 0 -and
            $missingModuleText.Contains("operational dashboard module was not found")
        ) `
        -Name "Launcher reports a missing dashboard module before attempting to open the UI"

    Write-Host ("Dashboard tests: {0}/{1} passed." -f $script:passed, $script:total)
}
finally {
    foreach ($root in @(
            $emptyRoot,
            $missingRoot,
            $dataRoot,
            $invalidHistoryRoot,
            $launcherRoot,
            $missingLauncherRoot
        )) {
        if (Test-Path -LiteralPath $root -PathType Container) {
            Remove-Item -LiteralPath $root -Recurse -Force
        }
    }
}
