$script:OperationalDashboardProjectRoot = Split-Path -Parent (
    Split-Path -Parent $PSScriptRoot
)
$script:OperationalDashboardLogCache = @{}

. (Join-Path $script:OperationalDashboardProjectRoot "src\reporting\reporting.ps1")
. (Join-Path $script:OperationalDashboardProjectRoot "src\ai\failureAnalysis.ps1")
. (Join-Path $script:OperationalDashboardProjectRoot "src\ai\failurePatternAnalysis.ps1")
. (Join-Path $script:OperationalDashboardProjectRoot "src\reporting\incidentReporting.ps1")
. (Join-Path $script:OperationalDashboardProjectRoot "src\reporting\failureEmailTracking.ps1")
. (Join-Path $script:OperationalDashboardProjectRoot "src\engine\deduplication.ps1")
. (Join-Path $script:OperationalDashboardProjectRoot "src\ai\ollamaInterpreter.ps1")


function New-OperationalDashboardMetric {

    param(
        $Value,
        [ValidateSet("Available", "Partial", "Unavailable", "Disabled")]
        [string]$Availability = "Available",
        [string]$Scope = ""
    )

    return [PSCustomObject]@{
        Value = $Value
        Availability = $Availability
        Scope = $Scope
    }
}


function ConvertTo-DashboardSafeText {

    param(
        [string]$Text,
        [int]$MaximumLength = 220
    )

    if ([string]::IsNullOrWhiteSpace($Text)) {
        return "Not available"
    }

    $safeText = ConvertTo-IncidentSafeText -Text $Text
    $safeText = [regex]::Replace($safeText, "\s+", " ").Trim()
    if ($safeText.Length -gt $MaximumLength) {
        $safeText = $safeText.Substring(0, $MaximumLength) + "..."
    }

    return $safeText
}


function ConvertTo-DashboardTimestamp {

    param(
        $Value
    )

    if ($null -eq $Value -or [string]::IsNullOrWhiteSpace([string]$Value)) {
        return $null
    }

    $timestamp = Convert-ReportingTimestamp -Text ([string]$Value)
    if ($null -eq $timestamp) {
        return $null
    }

    return $timestamp.ToUniversalTime()
}


function Add-DashboardDataQualityIssue {

    param(
        [System.Collections.Generic.List[string]]$Issues,
        [string]$Message
    )

    if (
        -not [string]::IsNullOrWhiteSpace($Message) -and
        -not $Issues.Contains($Message)
    ) {
        $Issues.Add($Message)
    }
}


function Read-DashboardLogFileSummary {

    param(
        [Parameter(Mandatory = $true)]
        [string]$Path,

        [ValidateSet("Monitoring", "Operational")]
        [string]$RecordType
    )

    $successCount = 0
    $failureCount = 0
    $unknownCount = 0
    $invalidRecordCount = 0
    $recentErrors = [System.Collections.Generic.List[object]]::new()
    $reader = $null

    try {
        $reader = [System.IO.File]::OpenText($Path)
        while ($null -ne ($line = $reader.ReadLine())) {
            if ([string]::IsNullOrWhiteSpace([string]$line)) {
                continue
            }

            try {
                $entry = [string]$line | ConvertFrom-Json -ErrorAction Stop
                $timestamp = ConvertTo-DashboardTimestamp `
                    -Value $entry.TimestampUtc
                if ($null -eq $timestamp) {
                    $invalidRecordCount++
                    continue
                }

                if ($RecordType -eq "Monitoring") {
                    $classification = [string]$entry.Classification
                    if ($classification -notin @("SUCCESS", "FAILURE", "UNKNOWN")) {
                        $invalidRecordCount++
                        continue
                    }

                    switch ($classification) {
                        "SUCCESS" { $successCount++ }
                        "FAILURE" { $failureCount++ }
                        "UNKNOWN" { $unknownCount++ }
                    }
                    $errorMessage = [string]$entry.ErrorMessage
                    if (-not [string]::IsNullOrWhiteSpace($errorMessage)) {
                        $recentErrors.Add([PSCustomObject]@{
                            TimestampUtc = $timestamp.ToString("o")
                            Source = "Processing"
                            Detail = ConvertTo-DashboardSafeText `
                                -Text $errorMessage
                        })
                    }
                }
                else {
                    $eventName = [string]$entry.Event
                    $status = [string]$entry.Status
                    if (
                        $eventName -eq "RecoverableCycleError" -or
                        $status -eq "Recovering"
                    ) {
                        $detail = [string]$entry.Detail
                        if ([string]::IsNullOrWhiteSpace($detail)) {
                            $detail = $eventName
                        }
                        $recentErrors.Add([PSCustomObject]@{
                            TimestampUtc = $timestamp.ToString("o")
                            Source = "Monitoring cycle"
                            Detail = ConvertTo-DashboardSafeText -Text $detail
                        })
                    }
                }
            }
            catch {
                $invalidRecordCount++
            }
        }
    }
    catch {
        $invalidRecordCount++
    }
    finally {
        if ($null -ne $reader) {
            $reader.Dispose()
        }
    }

    return [PSCustomObject]@{
        SuccessCount = $successCount
        FailureCount = $failureCount
        UnknownCount = $unknownCount
        RecentErrors = @(
            $recentErrors |
                Sort-Object {
                    [datetime]$_.TimestampUtc
                } -Descending |
                Select-Object -First 8
        )
        InvalidRecordCount = $invalidRecordCount
    }
}


function Get-CachedDashboardLogFileSummary {

    param(
        [Parameter(Mandatory = $true)]
        [System.IO.FileInfo]$File,

        [ValidateSet("Monitoring", "Operational")]
        [string]$RecordType
    )

    $cacheKey = [System.IO.Path]::GetFullPath($File.FullName)
    $signature = "{0}|{1}" -f $File.Length, $File.LastWriteTimeUtc.Ticks
    $cached = $script:OperationalDashboardLogCache[$cacheKey]
    if (
        $null -ne $cached -and
        $cached.Signature -eq $signature -and
        $cached.RecordType -eq $RecordType
    ) {
        return $cached.Summary
    }

    $summary = Read-DashboardLogFileSummary `
        -Path $File.FullName `
        -RecordType $RecordType
    $script:OperationalDashboardLogCache[$cacheKey] = [PSCustomObject]@{
        Signature = $signature
        RecordType = $RecordType
        Summary = $summary
    }

    return $summary
}


function Get-DashboardMonitoringData {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,

        [System.Collections.Generic.List[string]]$DataQualityIssues
    )

    $logDirectory = Join-Path $ProjectRoot "logs"
    if (-not (Test-Path -LiteralPath $logDirectory -PathType Container)) {
        Add-DashboardDataQualityIssue `
            -Issues $DataQualityIssues `
            -Message "Monitoring and operational log directory is missing."
        return [PSCustomObject]@{
            Availability = "Unavailable"
            SuccessCount = 0
            FailureCount = 0
            UnknownCount = 0
            RecentErrors = @()
            InvalidRecordCount = 0
        }
    }

    try {
        $monitoringFiles = @(
            Get-ChildItem `
                -LiteralPath $logDirectory `
                -Filter "monitoring-*.jsonl" `
                -File `
                -ErrorAction Stop
        )
        $operationalFiles = @(
            Get-ChildItem `
                -LiteralPath $logDirectory `
                -Filter "operational-*.jsonl" `
                -File `
                -ErrorAction Stop
        )
    }
    catch {
        Add-DashboardDataQualityIssue `
            -Issues $DataQualityIssues `
            -Message "One or more local log files could not be enumerated."
        return [PSCustomObject]@{
            Availability = "Unavailable"
            SuccessCount = 0
            FailureCount = 0
            UnknownCount = 0
            RecentErrors = @()
            InvalidRecordCount = 1
        }
    }

    $successCount = 0
    $failureCount = 0
    $unknownCount = 0
    $invalidRecordCount = 0
    $recentErrors = [System.Collections.Generic.List[object]]::new()
    foreach ($file in $monitoringFiles) {
        $summary = Get-CachedDashboardLogFileSummary `
            -File $file `
            -RecordType "Monitoring"
        $successCount += $summary.SuccessCount
        $failureCount += $summary.FailureCount
        $unknownCount += $summary.UnknownCount
        $invalidRecordCount += $summary.InvalidRecordCount
        $recentErrors.AddRange([object[]]$summary.RecentErrors)
    }
    foreach ($file in $operationalFiles) {
        $summary = Get-CachedDashboardLogFileSummary `
            -File $file `
            -RecordType "Operational"
        $invalidRecordCount += $summary.InvalidRecordCount
        $recentErrors.AddRange([object[]]$summary.RecentErrors)
    }

    if ($invalidRecordCount -gt 0) {
        Add-DashboardDataQualityIssue `
            -Issues $DataQualityIssues `
            -Message (
                "{0} invalid or unreadable log record(s) were ignored." -f
                $invalidRecordCount
            )
    }

    $availability = if ($invalidRecordCount -gt 0) {
        "Partial"
    }
    else {
        "Available"
    }
    return [PSCustomObject]@{
        Availability = $availability
        SuccessCount = $successCount
        FailureCount = $failureCount
        UnknownCount = $unknownCount
        RecentErrors = @(
            $recentErrors |
                Sort-Object {
                    [datetime]$_.TimestampUtc
                } -Descending |
                Select-Object -First 8
        )
        InvalidRecordCount = $invalidRecordCount
    }
}


function Get-DashboardIncidentData {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,

        [System.Collections.Generic.List[string]]$DataQualityIssues
    )

    $incidentDirectory = Join-Path $ProjectRoot "reports\incidents"
    if (-not (Test-Path -LiteralPath $incidentDirectory -PathType Container)) {
        Add-DashboardDataQualityIssue `
            -Issues $DataQualityIssues `
            -Message "Incident report directory is missing."
        return [PSCustomObject]@{
            Availability = "Unavailable"
            Incidents = @()
            OpenCount = $null
            HumanReviewPendingCount = $null
            Patterns = @()
            PatternDataAvailable = $false
        }
    }

    $invalidReportCount = 0
    $latestByReference = @{}
    try {
        $files = @(
            Get-ChildItem `
                -LiteralPath $incidentDirectory `
                -Filter "incident-*.json" `
                -File `
                -Recurse `
                -ErrorAction Stop
        )
    }
    catch {
        Add-DashboardDataQualityIssue `
            -Issues $DataQualityIssues `
            -Message "Incident report files could not be enumerated."
        return [PSCustomObject]@{
            Availability = "Unavailable"
            Incidents = @()
            OpenCount = $null
            HumanReviewPendingCount = $null
            Patterns = @()
            PatternDataAvailable = $false
        }
    }

    foreach ($file in $files) {
        try {
            $report = Read-IncidentReportFile -Path $file.FullName
            $existing = $latestByReference[[string]$report.IncidentReference]
            if (
                $null -eq $existing -or
                [datetime]$report.ReportGeneratedAtUtc -gt
                    [datetime]$existing.ReportGeneratedAtUtc
            ) {
                $latestByReference[[string]$report.IncidentReference] = $report
            }
        }
        catch {
            $invalidReportCount++
        }
    }

    if ($invalidReportCount -gt 0) {
        Add-DashboardDataQualityIssue `
            -Issues $DataQualityIssues `
            -Message (
                "{0} invalid incident report(s) were ignored." -f
                $invalidReportCount
            )
    }

    $incidents = @(
        $latestByReference.Values |
            Sort-Object {
                [datetime]$_.DetectionTimestampUtc
            } -Descending
    )
    $openCount = @(
        $incidents |
            Where-Object {
                [string]$_.LifecycleState -notin @("Resolved", "Closed")
            }
    ).Count
    $humanReviewPendingCount = @(
        $incidents |
            Where-Object {
                [string]$_.HumanReviewStatus -eq "Required" -and
                [string]$_.LifecycleState -notin @("Resolved", "Closed")
            }
    ).Count

    $patternAnalysisEvaluated = $false
    $patternsById = @{}
    foreach ($incident in $incidents) {
        $analysisProperty =
            $incident.AIAdvisories.PSObject.Properties["FailurePatternAnalysis"]
        if ($null -eq $analysisProperty -or $null -eq $analysisProperty.Value) {
            continue
        }

        if (
            [string]$analysisProperty.Value.AnalysisStatus -in @(
                "ANALYZED",
                "NO_RECURRING_PATTERN"
            )
        ) {
            $patternAnalysisEvaluated = $true
        }
        foreach ($pattern in @($analysisProperty.Value.Patterns)) {
            $patternId = [string]$pattern.PatternId
            $existingPattern = $patternsById[$patternId]
            if (
                $null -eq $existingPattern -or
                [int]$pattern.OccurrenceCount -gt
                    [int]$existingPattern.OccurrenceCount -or
                (
                    [int]$pattern.OccurrenceCount -eq
                        [int]$existingPattern.OccurrenceCount -and
                    [datetime]$pattern.LastSeenUtc -gt
                        [datetime]$existingPattern.LastSeenUtc
                )
            ) {
                $patternsById[$patternId] = [PSCustomObject]@{
                    PatternId = $patternId
                    MatchType = [string]$pattern.MatchType
                    OccurrenceCount = [int]$pattern.OccurrenceCount
                    JobOrProcessName = if (
                        [string]::IsNullOrWhiteSpace(
                            [string]$pattern.JobOrProcessName
                        )
                    ) {
                        "Not specified"
                    }
                    else {
                        ConvertTo-DashboardSafeText `
                            -Text ([string]$pattern.JobOrProcessName) `
                            -MaximumLength 80
                    }
                    Description = ConvertTo-DashboardSafeText `
                        -Text ([string]$pattern.Description)
                    SimilarityScore = [double]$pattern.SimilarityScore
                    LastSeenUtc = [string]$pattern.LastSeenUtc
                }
            }
        }
    }

    $availability = if ($invalidReportCount -gt 0) { "Partial" } else { "Available" }
    return [PSCustomObject]@{
        Availability = $availability
        Incidents = $incidents
        OpenCount = $openCount
        HumanReviewPendingCount = $humanReviewPendingCount
        Patterns = @(
            $patternsById.Values |
                Sort-Object OccurrenceCount -Descending
        )
        PatternDataAvailable = $patternAnalysisEvaluated
    }
}


function Get-DashboardNotificationData {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,

        [System.Collections.Generic.List[string]]$DataQualityIssues
    )

    $historyPath = Join-Path $ProjectRoot "state\notificationHistory.json"
    if (-not (Test-Path -LiteralPath $historyPath -PathType Leaf)) {
        Add-DashboardDataQualityIssue `
            -Issues $DataQualityIssues `
            -Message "Notification history is missing."
        return [PSCustomObject]@{
            Availability = "Unavailable"
            Generated = $null
            Failed = $null
            Suppressed = $null
        }
    }

    try {
        $history = Get-Content `
            -LiteralPath $historyPath `
            -Raw `
            -ErrorAction Stop |
            ConvertFrom-Json -ErrorAction Stop
        if (
            $null -eq $history -or
            $null -eq $history.PSObject.Properties["notifications"] -or
            $history.notifications -isnot [array]
        ) {
            throw [System.IO.InvalidDataException]::new(
                "Notification history has an invalid structure."
            )
        }
    }
    catch {
        Add-DashboardDataQualityIssue `
            -Issues $DataQualityIssues `
            -Message "Notification history is invalid or unreadable."
        return [PSCustomObject]@{
            Availability = "Unavailable"
            Generated = $null
            Failed = $null
            Suppressed = $null
        }
    }

    $generated = 0
    $failed = 0
    $suppressed = 0
    $invalidCount = 0
    foreach ($record in @($history.notifications)) {
        switch ([string]$record.status) {
            "Generated" { $generated++ }
            "Failed" { $failed++ }
            "Suppressed as duplicate" { $suppressed++ }
            "Pending" { }
            default { $invalidCount++ }
        }
    }
    if ($invalidCount -gt 0) {
        Add-DashboardDataQualityIssue `
            -Issues $DataQualityIssues `
            -Message (
                "{0} notification history record(s) had unsupported status values." -f
                $invalidCount
            )
    }

    return [PSCustomObject]@{
        Availability = if ($invalidCount -gt 0) { "Partial" } else { "Available" }
        Generated = $generated
        Failed = $failed
        Suppressed = $suppressed
    }
}


function Get-DashboardProcessedEmailCount {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,

        [System.Collections.Generic.List[string]]$DataQualityIssues
    )

    try {
        $state = Get-ProcessedEmailState -ProjectRoot $ProjectRoot
        $identifiers = @($state.processedIdentifiers) +
            @($state.processedEntryIds)

        $uniqueIdentifiers = [System.Collections.Generic.HashSet[string]]::new(
            [System.StringComparer]::Ordinal
        )
        foreach ($identifier in $identifiers) {
            if (-not [string]::IsNullOrWhiteSpace([string]$identifier)) {
                $null = $uniqueIdentifiers.Add([string]$identifier)
            }
        }

        return New-OperationalDashboardMetric `
            -Value $uniqueIdentifiers.Count `
            -Availability "Available" `
            -Scope "Unique processed identifiers"
    }
    catch {
        Add-DashboardDataQualityIssue `
            -Issues $DataQualityIssues `
            -Message "Processed-email state is missing or invalid."
        return New-OperationalDashboardMetric `
            -Value $null `
            -Availability "Unavailable" `
            -Scope "Processed-email state"
    }
}


function Get-DashboardHeartbeatData {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,

        [Parameter(Mandatory = $true)]
        [datetime]$NowUtc,

        [Parameter(Mandatory = $true)]
        [int]$StaleAfterMinutes,

        [System.Collections.Generic.List[string]]$DataQualityIssues
    )

    $heartbeatPath = Join-Path $ProjectRoot "state\health.json"
    if (-not (Test-Path -LiteralPath $heartbeatPath -PathType Leaf)) {
        Add-DashboardDataQualityIssue `
            -Issues $DataQualityIssues `
            -Message "Heartbeat file is missing."
        return [PSCustomObject]@{
            Availability = "Unavailable"
            Status = "Unavailable"
            LastHeartbeatUtc = $null
            LastSuccessfulPollingCycle = $null
            AgeMinutes = $null
            StaleAfterMinutes = $StaleAfterMinutes
        }
    }

    try {
        $heartbeat = Get-Content `
            -LiteralPath $heartbeatPath `
            -Raw `
            -ErrorAction Stop |
            ConvertFrom-Json -ErrorAction Stop
        $timestamp = ConvertTo-DashboardTimestamp -Value $heartbeat.TimestampUtc
        $processStatus = [string]$heartbeat.ProcessStatus
        if (
            $null -eq $heartbeat -or
            $null -eq $timestamp -or
            $processStatus -notin @("Starting", "Running", "Recovering", "Stopped")
        ) {
            throw [System.IO.InvalidDataException]::new(
                "Heartbeat data has an invalid structure."
            )
        }

        $age = $NowUtc.ToUniversalTime() - $timestamp
        if ($age.TotalMinutes -lt -1) {
            throw [System.IO.InvalidDataException]::new(
                "Heartbeat timestamp is in the future."
            )
        }

        $status = $processStatus
        if ($age.TotalMinutes -gt $StaleAfterMinutes) {
            $status = "Stale"
        }
        elseif ($processStatus -eq "Running") {
            $status = "Healthy"
        }

        $lastSuccessfulCycle = ConvertTo-DashboardTimestamp `
            -Value $heartbeat.LastSuccessfulPollingCycle
        return [PSCustomObject]@{
            Availability = "Available"
            Status = $status
            LastHeartbeatUtc = $timestamp.ToString("o")
            LastSuccessfulPollingCycle = if ($null -eq $lastSuccessfulCycle) {
                $null
            }
            else {
                $lastSuccessfulCycle.ToString("o")
            }
            AgeMinutes = [Math]::Max(0, [Math]::Round($age.TotalMinutes, 1))
            StaleAfterMinutes = $StaleAfterMinutes
        }
    }
    catch {
        Add-DashboardDataQualityIssue `
            -Issues $DataQualityIssues `
            -Message "Heartbeat is invalid or unreadable."
        return [PSCustomObject]@{
            Availability = "Unavailable"
            Status = "Unavailable"
            LastHeartbeatUtc = $null
            LastSuccessfulPollingCycle = $null
            AgeMinutes = $null
            StaleAfterMinutes = $StaleAfterMinutes
        }
    }
}


function Get-OperationalDashboardData {

    param(
        [string]$ProjectRoot = $script:OperationalDashboardProjectRoot,

        [ValidateRange(1, 1440)]
        [int]$HeartbeatStaleAfterMinutes = 5,

        [datetime]$Now = (Get-Date),

        [datetime]$FailureEmailStartDate = [datetime]::MinValue,

        [datetime]$FailureEmailEndDate = [datetime]::MaxValue,

        [string]$FailureEmailSenderFilter = "",

        [string]$FailureEmailSubjectSearch = "",

        [ValidateSet("All", "FAILURE")]
        [string]$FailureEmailClassificationFilter = "All",

        [ValidateSet("NewestFirst", "OldestFirst")]
        [string]$FailureEmailSortOrder = "NewestFirst",

        [ValidateRange(1, 500)]
        [int]$FailureEmailPageNumber = 1,

        [switch]$FailureEmailNoDateFilter
    )

    $resolvedRoot = [System.IO.Path]::GetFullPath($ProjectRoot)
    $issues = [System.Collections.Generic.List[string]]::new()
    $nowUtc = $Now.ToUniversalTime()
    $monitoring = Get-DashboardMonitoringData `
        -ProjectRoot $resolvedRoot `
        -DataQualityIssues $issues
    $incidents = Get-DashboardIncidentData `
        -ProjectRoot $resolvedRoot `
        -DataQualityIssues $issues
    $notifications = Get-DashboardNotificationData `
        -ProjectRoot $resolvedRoot `
        -DataQualityIssues $issues
    $processedMetric = Get-DashboardProcessedEmailCount `
        -ProjectRoot $resolvedRoot `
        -DataQualityIssues $issues
    $heartbeat = Get-DashboardHeartbeatData `
        -ProjectRoot $resolvedRoot `
        -NowUtc $nowUtc `
        -StaleAfterMinutes $HeartbeatStaleAfterMinutes `
        -DataQualityIssues $issues
    $failureEmailTracking = Get-FailureEmailTrackingPage `
        -ProjectRoot $resolvedRoot `
        -StartDate $FailureEmailStartDate `
        -EndDate $FailureEmailEndDate `
        -SenderFilter $FailureEmailSenderFilter `
        -SubjectSearch $FailureEmailSubjectSearch `
        -ClassificationFilter $FailureEmailClassificationFilter `
        -SortOrder $FailureEmailSortOrder `
        -PageNumber $FailureEmailPageNumber `
        -NoDateFilter:$FailureEmailNoDateFilter
    foreach ($failureTrackingIssue in $failureEmailTracking.DataQualityIssues) {
        Add-DashboardDataQualityIssue `
            -Issues $issues `
            -Message ([string]$failureTrackingIssue)
    }

    $aiConfiguration = $null
    $aiConfigurationAvailability = "Available"
    $aiConfigurationStatus = "Disabled by default"
    $aiAvailability = "Disabled"
    $modelName = "Not configured"
    try {
        $aiConfigurationPath = Join-Path $resolvedRoot "config\ai.json"
        $aiConfigurationExists = Test-Path `
            -LiteralPath $aiConfigurationPath `
            -PathType Leaf
        $aiConfiguration = Get-AIConfiguration -ProjectRoot $resolvedRoot
        $modelName = [string]$aiConfiguration.Model
        if ($aiConfiguration.Enabled) {
            $aiConfigurationStatus = "Enabled"
            $modelAvailable = Test-OllamaModelAvailable `
                -Model $modelName `
                -TimeoutSeconds ([Math]::Min(3, [int]$aiConfiguration.TimeoutSeconds))
            $aiAvailability = if ($modelAvailable) { "Available" } else { "Unavailable" }
        }
        elseif ($aiConfigurationExists) {
            $aiConfigurationStatus = "Disabled in configuration"
        }
    }
    catch {
        $aiConfigurationAvailability = "Invalid"
        $aiConfigurationStatus = "Invalid configuration"
        $aiAvailability = "Configuration error"
        Add-DashboardDataQualityIssue `
            -Issues $issues `
            -Message "AI configuration is invalid or unreadable."
    }

    $patternConfiguration = $null
    $patternConfigurationAvailability = "Available"
    try {
        $patternConfiguration = Get-FailurePatternConfiguration `
            -ProjectRoot $resolvedRoot
    }
    catch {
        $patternConfigurationAvailability = "Invalid"
        Add-DashboardDataQualityIssue `
            -Issues $issues `
            -Message "Failure-pattern configuration is invalid or unreadable."
    }

    $patternAvailability = "Unavailable"
    $patternStatus = "Pattern data unavailable"
    $patternItems = @()
    if ($patternConfigurationAvailability -eq "Invalid") {
        $patternStatus = "Configuration error"
    }
    elseif (-not $patternConfiguration.Enabled) {
        $patternAvailability = "Disabled"
        $patternConfigurationPath = Join-Path `
            $resolvedRoot `
            "config\failurePatterns.json"
        $patternStatus = if (Test-Path -LiteralPath $patternConfigurationPath -PathType Leaf) {
            "Disabled in configuration"
        }
        else {
            "Disabled by default"
        }
    }
    elseif (-not $incidents.PatternDataAvailable) {
        $patternStatus = "No stored pattern-analysis results"
    }
    else {
        $patternItems = @($incidents.Patterns)
        $patternAvailability = "Available"
        if ($patternItems.Count -eq 0) {
            $patternStatus = "No recurring patterns reported"
        }
        else {
            $patternStatus = "Available"
        }
    }

    $failureIncidents = @()
    if ($incidents.Availability -ne "Unavailable") {
        $failureIncidents = @(
            $incidents.Incidents |
                Select-Object -First 8 |
                ForEach-Object {
                    [PSCustomObject]@{
                        IncidentReference = [string]$_.IncidentReference
                        DetectionTimestampUtc = [string]$_.DetectionTimestampUtc
                        LifecycleState = [string]$_.LifecycleState
                        HumanReviewStatus = [string]$_.HumanReviewStatus
                        NotificationStatus = [string]$_.ConfirmedFacts.NotificationGenerationStatus
                        ClassificationReason = ConvertTo-DashboardSafeText `
                            -Text ([string]$_.ConfirmedFacts.ClassificationReason)
                    }
                }
        )
    }

    $recentErrorsAvailability = if ($monitoring.Availability -eq "Unavailable") {
        "Unavailable"
    }
    elseif ($monitoring.InvalidRecordCount -gt 0) {
        "Partial"
    }
    else {
        "Available"
    }

    $lastRefreshUtc = $nowUtc.ToString("o")
    $lastSuccessfulMetric = if (
        $null -eq $heartbeat.LastSuccessfulPollingCycle
    ) {
        New-OperationalDashboardMetric `
            -Value $null `
            -Availability "Unavailable" `
            -Scope "Heartbeat"
    }
    else {
        New-OperationalDashboardMetric `
            -Value $heartbeat.LastSuccessfulPollingCycle `
            -Availability "Available" `
            -Scope "Heartbeat"
    }
    $aiMetric = New-OperationalDashboardMetric `
        -Value $aiAvailability `
        -Availability $(if ($aiConfigurationAvailability -eq "Invalid") {
            "Unavailable"
        }
        elseif (-not $aiConfiguration.Enabled) {
            "Disabled"
        }
        elseif ($aiAvailability -eq "Available") {
            "Available"
        }
        else {
            "Partial"
        }) `
        -Scope $modelName

    return [PSCustomObject]@{
        RefreshedAtUtc = $lastRefreshUtc
        ProcessedEmails = $processedMetric
        SuccessCount = New-OperationalDashboardMetric `
            -Value $monitoring.SuccessCount `
            -Availability $monitoring.Availability `
            -Scope "Logged classifications"
        FailureCount = New-OperationalDashboardMetric `
            -Value $monitoring.FailureCount `
            -Availability $monitoring.Availability `
            -Scope "Logged classifications"
        UnknownCount = New-OperationalDashboardMetric `
            -Value $monitoring.UnknownCount `
            -Availability $monitoring.Availability `
            -Scope "Logged classifications"
        ClassificationDataAvailability = $monitoring.Availability
        OpenIncidents = New-OperationalDashboardMetric `
            -Value $incidents.OpenCount `
            -Availability $incidents.Availability `
            -Scope "Latest incident snapshots"
        HumanReviewsPending = New-OperationalDashboardMetric `
            -Value $incidents.HumanReviewPendingCount `
            -Availability $incidents.Availability `
            -Scope "HumanReviewStatus=Required"
        RecentFailureIncidents = [PSCustomObject]@{
            Availability = $incidents.Availability
            Items = $failureIncidents
        }
        NotificationsGenerated = New-OperationalDashboardMetric `
            -Value $notifications.Generated `
            -Availability $notifications.Availability `
            -Scope "Notification history"
        NotificationsFailed = New-OperationalDashboardMetric `
            -Value $notifications.Failed `
            -Availability $notifications.Availability `
            -Scope "Notification history"
        NotificationsSuppressed = New-OperationalDashboardMetric `
            -Value $notifications.Suppressed `
            -Availability $notifications.Availability `
            -Scope "Notification history"
        RecurringPatterns = [PSCustomObject]@{
            Availability = $patternAvailability
            Status = $patternStatus
            Enabled = if ($null -eq $patternConfiguration) {
                $null
            }
            else {
                [bool]$patternConfiguration.Enabled
            }
            Count = if ($patternAvailability -eq "Available") {
                $patternItems.Count
            }
            else {
                $null
            }
            Items = $patternItems
        }
        AI = [PSCustomObject]@{
            ConfigurationAvailability = $aiConfigurationAvailability
            ConfigurationStatus = $aiConfigurationStatus
            Enabled = if ($null -eq $aiConfiguration) {
                $null
            }
            else {
                [bool]$aiConfiguration.Enabled
            }
            Availability = $aiAvailability
            Model = $modelName
            PatternAnalysisEnabled = if ($null -eq $patternConfiguration) {
                $null
            }
            else {
                [bool]$patternConfiguration.Enabled
            }
            Metric = $aiMetric
        }
        LastSuccessfulPollingCycle = $lastSuccessfulMetric
        MonitoringHealth = [PSCustomObject]@{
            Availability = $heartbeat.Availability
            Status = $heartbeat.Status
            LastHeartbeatUtc = $heartbeat.LastHeartbeatUtc
            AgeMinutes = $heartbeat.AgeMinutes
            StaleAfterMinutes = $heartbeat.StaleAfterMinutes
        }
        RecentProcessingErrors = [PSCustomObject]@{
            Availability = $recentErrorsAvailability
            Items = @($monitoring.RecentErrors)
        }
        FailureEmailTracking = $failureEmailTracking
        DataQualityIssues = @($issues.ToArray())
    }
}


function Format-OperationalDashboardMetric {

    param(
        $Metric
    )

    if ($null -eq $Metric -or $Metric.Availability -eq "Unavailable") {
        return "Unavailable"
    }
    if ($Metric.Availability -eq "Disabled") {
        return "Disabled"
    }
    if ($null -eq $Metric.Value) {
        return "Unavailable"
    }
    if ($Metric.Value -is [datetime]) {
        return $Metric.Value.ToLocalTime().ToString("yyyy-MM-dd HH:mm")
    }
    if (
        [string]$Metric.Value -match
            "^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}"
    ) {
        $timestamp = ConvertTo-DashboardTimestamp -Value $Metric.Value
        if ($null -ne $timestamp) {
            return $timestamp.ToLocalTime().ToString("yyyy-MM-dd HH:mm")
        }
    }

    return [string]$Metric.Value
}


function New-OperationalDashboardCard {

    param(
        [string]$Title,
        [string]$Value,
        [string]$Scope
    )

    $panel = New-Object System.Windows.Forms.Panel
    $panel.Dock = [System.Windows.Forms.DockStyle]::Fill
    $panel.Margin = [System.Windows.Forms.Padding]::new(6)
    $panel.BackColor = [System.Drawing.Color]::White
    $panel.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle

    $titleLabel = New-Object System.Windows.Forms.Label
    $titleLabel.Text = $Title.ToUpperInvariant()
    $titleLabel.Font = [System.Drawing.Font]::new(
        "Segoe UI",
        8,
        [System.Drawing.FontStyle]::Bold
    )
    $titleLabel.ForeColor = [System.Drawing.Color]::FromArgb(90, 105, 125)
    $titleLabel.Location = [System.Drawing.Point]::new(12, 10)
    $titleLabel.Size = [System.Drawing.Size]::new(225, 20)
    $titleLabel.AutoEllipsis = $true

    $valueLabel = New-Object System.Windows.Forms.Label
    $valueLabel.Text = $Value
    $valueLabel.Font = [System.Drawing.Font]::new(
        "Segoe UI Semibold",
        18,
        [System.Drawing.FontStyle]::Bold
    )
    $valueLabel.ForeColor = [System.Drawing.Color]::FromArgb(24, 42, 66)
    $valueLabel.Location = [System.Drawing.Point]::new(12, 30)
    $valueLabel.Size = [System.Drawing.Size]::new(225, 36)
    $valueLabel.AutoEllipsis = $true

    $scopeLabel = New-Object System.Windows.Forms.Label
    $scopeLabel.Text = $Scope
    $scopeLabel.Font = [System.Drawing.Font]::new(
        "Segoe UI",
        8,
        [System.Drawing.FontStyle]::Regular
    )
    $scopeLabel.ForeColor = [System.Drawing.Color]::FromArgb(115, 128, 145)
    $scopeLabel.Location = [System.Drawing.Point]::new(12, 68)
    $scopeLabel.Size = [System.Drawing.Size]::new(225, 18)
    $scopeLabel.AutoEllipsis = $true

    $panel.Controls.Add($titleLabel)
    $panel.Controls.Add($valueLabel)
    $panel.Controls.Add($scopeLabel)
    return [PSCustomObject]@{
        Panel = $panel
        ValueLabel = $valueLabel
        ScopeLabel = $scopeLabel
    }
}


function New-OperationalDashboardGrid {

    param(
        [string[]]$ColumnNames
    )

    $grid = New-Object System.Windows.Forms.DataGridView
    $grid.Dock = [System.Windows.Forms.DockStyle]::Fill
    $grid.ReadOnly = $true
    $grid.AllowUserToAddRows = $false
    $grid.AllowUserToDeleteRows = $false
    $grid.AllowUserToResizeRows = $false
    $grid.RowHeadersVisible = $false
    $grid.SelectionMode =
        [System.Windows.Forms.DataGridViewSelectionMode]::FullRowSelect
    $grid.MultiSelect = $false
    $grid.AutoSizeColumnsMode =
        [System.Windows.Forms.DataGridViewAutoSizeColumnsMode]::Fill
    $grid.BackgroundColor = [System.Drawing.Color]::White
    $grid.BorderStyle = [System.Windows.Forms.BorderStyle]::None
    $grid.EnableHeadersVisualStyles = $false
    $grid.ColumnHeadersDefaultCellStyle.BackColor =
        [System.Drawing.Color]::FromArgb(235, 240, 246)
    $grid.ColumnHeadersDefaultCellStyle.ForeColor =
        [System.Drawing.Color]::FromArgb(44, 60, 80)
    $grid.ColumnHeadersDefaultCellStyle.Font =
        [System.Drawing.Font]::new("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $grid.DefaultCellStyle.Font =
        [System.Drawing.Font]::new("Segoe UI", 9, [System.Drawing.FontStyle]::Regular)
    $grid.DefaultCellStyle.SelectionBackColor =
        [System.Drawing.Color]::FromArgb(225, 237, 250)
    $grid.DefaultCellStyle.SelectionForeColor =
        [System.Drawing.Color]::FromArgb(24, 42, 66)

    foreach ($columnName in $ColumnNames) {
        $null = $grid.Columns.Add($columnName, $columnName)
    }

    return $grid
}


function Set-OperationalDashboardGridRows {

    param(
        [System.Windows.Forms.DataGridView]$Grid,
        [array]$Rows,
        [string]$Availability,
        [string]$EmptyMessage,
        [scriptblock]$RowValues
    )

    $Grid.Rows.Clear()
    if ($Availability -eq "Unavailable") {
        $rowIndex = $Grid.Rows.Add()
        $Grid.Rows[$rowIndex].Cells[0].Value = "Unavailable"
        $Grid.Rows[$rowIndex].Cells[1].Value = $EmptyMessage
        return
    }
    if ($Rows.Count -eq 0) {
        $rowIndex = $Grid.Rows.Add()
        $Grid.Rows[$rowIndex].Cells[0].Value = "-"
        if ($Grid.Columns.Count -gt 1) {
            $Grid.Rows[$rowIndex].Cells[1].Value = $EmptyMessage
        }
        else {
            $Grid.Rows[$rowIndex].Cells[0].Value = $EmptyMessage
        }
        return
    }

    foreach ($row in $Rows) {
        $values = @(& $RowValues $row)
        $rowIndex = $Grid.Rows.Add()
        for ($columnIndex = 0; $columnIndex -lt $Grid.Columns.Count; $columnIndex++) {
            if ($columnIndex -lt $values.Count) {
                $Grid.Rows[$rowIndex].Cells[$columnIndex].Value =
                    [string]$values[$columnIndex]
            }
        }
    }
}


function Format-FailureEmailTrackingTimestamp {

    param(
        $Value,
        [string]$TimeZoneId,
        [string]$TimestampStatus = ""
    )

    if ($null -eq $Value -or [string]::IsNullOrWhiteSpace([string]$Value)) {
        if ($TimestampStatus -eq "Invalid") {
            return "Not available (invalid timestamp)"
        }
        return "Not available (missing timestamp)"
    }

    try {
        $timeZone = [System.TimeZoneInfo]::FindSystemTimeZoneById($TimeZoneId)
        return [System.TimeZoneInfo]::ConvertTime(
            [datetimeoffset]$Value,
            $timeZone
        ).ToString("yyyy-MM-dd HH:mm:ss.fff zzz")
    }
    catch {
        return "Not available (invalid timestamp)"
    }
}


function Update-OperationalDashboardView {

    param(
        [Parameter(Mandatory = $true)]
        $State
    )

    $failureFilters = $State.FailureTrackingControls
    $failureStartDate = [datetime]::MinValue
    $failureEndDate = [datetime]::MaxValue
    if ($failureFilters.StartDate.Checked) {
        $failureStartDate = $failureFilters.StartDate.Value.Date
    }
    if ($failureFilters.EndDate.Checked) {
        $failureEndDate = $failureFilters.EndDate.Value.Date
    }
    $data = Get-OperationalDashboardData `
        -ProjectRoot $State.ProjectRoot `
        -HeartbeatStaleAfterMinutes $State.HeartbeatStaleAfterMinutes `
        -FailureEmailStartDate $failureStartDate `
        -FailureEmailEndDate $failureEndDate `
        -FailureEmailSenderFilter $failureFilters.Sender.Text `
        -FailureEmailSubjectSearch $failureFilters.Subject.Text `
        -FailureEmailClassificationFilter ([string]$failureFilters.Classification.SelectedItem) `
        -FailureEmailSortOrder ([string]$failureFilters.SortOrder.SelectedItem) `
        -FailureEmailPageNumber $State.FailureEmailPageNumber `
        -FailureEmailNoDateFilter:(
            -not $failureFilters.StartDate.Checked -and
            -not $failureFilters.EndDate.Checked
        )

    $metricValues = @{
        Processed = $(Format-OperationalDashboardMetric -Metric $data.ProcessedEmails)
        Success = $(Format-OperationalDashboardMetric -Metric $data.SuccessCount)
        Failure = $(Format-OperationalDashboardMetric -Metric $data.FailureCount)
        Unknown = $(Format-OperationalDashboardMetric -Metric $data.UnknownCount)
        OpenIncidents = $(Format-OperationalDashboardMetric -Metric $data.OpenIncidents)
        HumanReviews = $(Format-OperationalDashboardMetric -Metric $data.HumanReviewsPending)
        NotificationsGenerated = $(Format-OperationalDashboardMetric -Metric $data.NotificationsGenerated)
        NotificationsFailed = $(Format-OperationalDashboardMetric -Metric $data.NotificationsFailed)
        NotificationsSuppressed = $(Format-OperationalDashboardMetric -Metric $data.NotificationsSuppressed)
        Health = [string]$data.MonitoringHealth.Status
        LastSuccess = Format-OperationalDashboardMetric `
            -Metric $data.LastSuccessfulPollingCycle
        AI = [string]$data.AI.Availability
    }
    foreach ($key in $metricValues.Keys) {
        $State.Cards[$key].ValueLabel.Text = [string]$metricValues[$key]
    }
    $State.Cards.Processed.ScopeLabel.Text =
        [string]$data.ProcessedEmails.Scope
    $State.Cards.Success.ScopeLabel.Text =
        [string]$data.ClassificationDataAvailability + " log data"
    $State.Cards.Failure.ScopeLabel.Text =
        [string]$data.ClassificationDataAvailability + " log data"
    $State.Cards.Unknown.ScopeLabel.Text =
        [string]$data.ClassificationDataAvailability + " log data"
    $State.Cards.OpenIncidents.ScopeLabel.Text =
        [string]$data.RecentFailureIncidents.Availability + " incident data"
    $State.Cards.HumanReviews.ScopeLabel.Text =
        "Review status required"
    $State.Cards.NotificationsGenerated.ScopeLabel.Text =
        [string]$data.NotificationsGenerated.Availability + " history data"
    $State.Cards.NotificationsFailed.ScopeLabel.Text =
        [string]$data.NotificationsFailed.Availability + " history data"
    $State.Cards.NotificationsSuppressed.ScopeLabel.Text =
        [string]$data.NotificationsSuppressed.Availability + " history data"
    $State.Cards.Health.ScopeLabel.Text = if (
        $null -eq $data.MonitoringHealth.AgeMinutes
    ) {
        "Heartbeat unavailable"
    }
    else {
        "Heartbeat {0}m ago" -f $data.MonitoringHealth.AgeMinutes
    }
    $State.Cards.LastSuccess.ScopeLabel.Text = "Last successful poll"
    $State.Cards.AI.ScopeLabel.Text = if ($data.AI.Enabled) {
        [string]$data.AI.Model + " | enabled"
    }
    else {
        [string]$data.AI.ConfigurationStatus
    }

    Set-OperationalDashboardGridRows `
        -Grid $State.IncidentGrid `
        -Rows @($data.RecentFailureIncidents.Items) `
        -Availability $data.RecentFailureIncidents.Availability `
        -EmptyMessage "No failure incidents are available." `
        -RowValues {
            param($incident)
            return @(
                $incident.IncidentReference,
                ([datetime]$incident.DetectionTimestampUtc).ToLocalTime().ToString("MM-dd HH:mm"),
                $incident.LifecycleState,
                $incident.HumanReviewStatus,
                $incident.ClassificationReason
            )
        }
    Set-OperationalDashboardGridRows `
        -Grid $State.PatternGrid `
        -Rows @($data.RecurringPatterns.Items) `
        -Availability $data.RecurringPatterns.Availability `
        -EmptyMessage $data.RecurringPatterns.Status `
        -RowValues {
            param($pattern)
            return @(
                $pattern.MatchType,
                $pattern.OccurrenceCount,
                $pattern.JobOrProcessName,
                $pattern.SimilarityScore,
                $pattern.Description
            )
        }
    Set-OperationalDashboardGridRows `
        -Grid $State.ErrorGrid `
        -Rows @($data.RecentProcessingErrors.Items) `
        -Availability $data.RecentProcessingErrors.Availability `
        -EmptyMessage "No recent processing or cycle errors." `
        -RowValues {
            param($errorRecord)
            return @(
                ([datetime]$errorRecord.TimestampUtc).ToLocalTime().ToString("MM-dd HH:mm"),
                $errorRecord.Source,
                $errorRecord.Detail
            )
        }

    $failureTracking = $data.FailureEmailTracking
    Set-OperationalDashboardGridRows `
        -Grid $State.FailureEmailGrid `
        -Rows @($failureTracking.Records) `
        -Availability $failureTracking.Availability `
        -EmptyMessage "No failure-email records match the current filters." `
        -RowValues {
            param($failure)
            return @(
                (Format-FailureEmailTrackingTimestamp `
                    -Value $failure.ReceivedTime `
                    -TimeZoneId $failureTracking.TimeZoneId `
                    -TimestampStatus $failure.ReceivedTimeStatus),
                (Format-FailureEmailTrackingTimestamp `
                    -Value $failure.ProcessedAt `
                    -TimeZoneId $failureTracking.TimeZoneId),
                $failure.Sender,
                $failure.Subject,
                $failure.Application,
                $failure.SourceId,
                $failure.Classification,
                $failure.FailureReason,
                $failure.ErrorCode,
                $failure.ErrorMessage,
                $failure.IncidentId,
                $failure.NotificationStatus
            )
        }
    if ($failureTracking.Availability -eq "InvalidFilter") {
        $State.FailureEmailPageLabel.Text =
            @($failureTracking.DataQualityIssues)[0]
    }
    elseif ($failureTracking.PageCount -gt 0) {
        $State.FailureEmailPageLabel.Text = (
            "Page {0} of {1} | {2} matching record(s) | timezone: {3}" -f
            $failureTracking.PageNumber,
            $failureTracking.PageCount,
            $failureTracking.TotalRecords,
            $failureTracking.TimeZoneId
        )
    }
    else {
        $State.FailureEmailPageLabel.Text = (
            "{0} matching record(s) | timezone: {1}" -f
            $failureTracking.TotalRecords,
            $failureTracking.TimeZoneId
        )
    }
    $State.FailureEmailPreviousButton.Enabled =
        ($State.FailureEmailPageNumber -gt 1)
    $State.FailureEmailNextButton.Enabled = (
        $failureTracking.PageCount -gt $State.FailureEmailPageNumber -and
        $failureTracking.PageNumber -lt $failureTracking.MaximumPageNumber
    )
    $State.FailureEmailExportButton.Enabled =
        ($failureTracking.Availability -in @("Available", "Partial"))

    $qualityText = if ($data.DataQualityIssues.Count -eq 0) {
        "All local sources loaded without reported data-quality issues."
    }
    else {
        "Data quality: " + ($data.DataQualityIssues -join " | ")
    }
    $State.QualityLabel.Text = $qualityText
    $State.RefreshLabel.Text = "Last refresh: " +
        ([datetime]$data.RefreshedAtUtc).ToLocalTime().ToString("yyyy-MM-dd HH:mm:ss")
    $State.Data = $data
}


function Show-OperationalDashboard {

    param(
        [string]$ProjectRoot = $script:OperationalDashboardProjectRoot,

        [ValidateRange(1, 1440)]
        [int]$HeartbeatStaleAfterMinutes = 5
    )

    Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop
    Add-Type -AssemblyName System.Drawing -ErrorAction Stop
    [System.Windows.Forms.Application]::EnableVisualStyles()
    [System.Windows.Forms.Application]::SetCompatibleTextRenderingDefault($false)

    $form = New-Object System.Windows.Forms.Form
    $form.Text = "OutlookEmailMonitor | Operational Dashboard"
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $form.MinimumSize = [System.Drawing.Size]::new(1100, 760)
    $form.ClientSize = [System.Drawing.Size]::new(1440, 900)
    $form.BackColor = [System.Drawing.Color]::FromArgb(244, 247, 251)
    $form.Font = [System.Drawing.Font]::new("Segoe UI", 9)

    $layout = New-Object System.Windows.Forms.TableLayoutPanel
    $layout.Dock = [System.Windows.Forms.DockStyle]::Fill
    $layout.Padding = [System.Windows.Forms.Padding]::new(14)
    $layout.ColumnCount = 1
    $layout.RowCount = 4
    $layout.RowStyles.Add(
        [System.Windows.Forms.RowStyle]::new(
            [System.Windows.Forms.SizeType]::Absolute,
            72
        )
    ) | Out-Null
    $layout.RowStyles.Add(
        [System.Windows.Forms.RowStyle]::new(
            [System.Windows.Forms.SizeType]::Absolute,
            255
        )
    ) | Out-Null
    $layout.RowStyles.Add(
        [System.Windows.Forms.RowStyle]::new(
            [System.Windows.Forms.SizeType]::Percent,
            100
        )
    ) | Out-Null
    $layout.RowStyles.Add(
        [System.Windows.Forms.RowStyle]::new(
            [System.Windows.Forms.SizeType]::Absolute,
            54
        )
    ) | Out-Null

    $header = New-Object System.Windows.Forms.Panel
    $header.Dock = [System.Windows.Forms.DockStyle]::Fill
    $header.BackColor = [System.Drawing.Color]::FromArgb(24, 42, 66)

    $title = New-Object System.Windows.Forms.Label
    $title.Text = "Operational Dashboard"
    $title.Font = [System.Drawing.Font]::new(
        "Segoe UI Semibold",
        18,
        [System.Drawing.FontStyle]::Bold
    )
    $title.ForeColor = [System.Drawing.Color]::White
    $title.Location = [System.Drawing.Point]::new(18, 8)
    $title.Size = [System.Drawing.Size]::new(500, 32)

    $subtitle = New-Object System.Windows.Forms.Label
    $subtitle.Text =
        "Local, read-only view of monitoring, incidents, notifications and health"
    $subtitle.Font = [System.Drawing.Font]::new("Segoe UI", 9)
    $subtitle.ForeColor = [System.Drawing.Color]::FromArgb(205, 218, 234)
    $subtitle.Location = [System.Drawing.Point]::new(20, 42)
    $subtitle.Size = [System.Drawing.Size]::new(760, 20)

    $refreshButton = New-Object System.Windows.Forms.Button
    $refreshButton.Text = "Refresh data"
    $refreshButton.Font = [System.Drawing.Font]::new(
        "Segoe UI",
        9,
        [System.Drawing.FontStyle]::Bold
    )
    $refreshButton.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $refreshButton.FlatAppearance.BorderSize = 0
    $refreshButton.BackColor = [System.Drawing.Color]::FromArgb(71, 139, 218)
    $refreshButton.ForeColor = [System.Drawing.Color]::White
    $refreshButton.Size = [System.Drawing.Size]::new(126, 36)
    $refreshButton.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor
        [System.Windows.Forms.AnchorStyles]::Right
    $refreshButton.Location = [System.Drawing.Point]::new(1270, 18)

    $header.Controls.Add($title)
    $header.Controls.Add($subtitle)
    $header.Controls.Add($refreshButton)
    $layout.Controls.Add($header, 0, 0)

    $cards = New-Object System.Windows.Forms.TableLayoutPanel
    $cards.Dock = [System.Windows.Forms.DockStyle]::Fill
    $cards.ColumnCount = 4
    $cards.RowCount = 3
    for ($column = 0; $column -lt 4; $column++) {
        $cards.ColumnStyles.Add(
            [System.Windows.Forms.ColumnStyle]::new(
                [System.Windows.Forms.SizeType]::Percent,
                25
            )
        ) | Out-Null
    }
    for ($row = 0; $row -lt 3; $row++) {
        $cards.RowStyles.Add(
            [System.Windows.Forms.RowStyle]::new(
                [System.Windows.Forms.SizeType]::Percent,
                33.3
            )
        ) | Out-Null
    }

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
    $cardControls = @{}
    for ($index = 0; $index -lt $cardDefinitions.Count; $index++) {
        $definition = $cardDefinitions[$index]
        $card = New-OperationalDashboardCard `
            -Title $definition.Title `
            -Value "Loading..." `
            -Scope ""
        $cardControls[$definition.Key] = $card
        $cards.Controls.Add($card.Panel, ($index % 4), [Math]::Floor($index / 4))
    }
    $layout.Controls.Add($cards, 0, 1)

    $tabs = New-Object System.Windows.Forms.TabControl
    $tabs.Dock = [System.Windows.Forms.DockStyle]::Fill
    $incidentTab = New-Object System.Windows.Forms.TabPage
    $incidentTab.Text = "Recent failure incidents"
    $patternTab = New-Object System.Windows.Forms.TabPage
    $patternTab.Text = "Recurring patterns"
    $errorTab = New-Object System.Windows.Forms.TabPage
    $errorTab.Text = "Recent processing errors"
    $failureEmailTab = New-Object System.Windows.Forms.TabPage
    $failureEmailTab.Text = "Failure email tracking"
    $incidentGrid = New-OperationalDashboardGrid `
        -ColumnNames @("Incident", "Detected", "Lifecycle", "Human review", "Reason")
    $patternGrid = New-OperationalDashboardGrid `
        -ColumnNames @("Match", "Occurrences", "Job / process", "Similarity", "Description")
    $errorGrid = New-OperationalDashboardGrid `
        -ColumnNames @("Timestamp", "Source", "Details")
    $failureEmailGrid = New-OperationalDashboardGrid `
        -ColumnNames @(
            "Received date/time",
            "Processed date/time",
            "Sender",
            "Subject",
            "Application",
            "Source",
            "Classification",
            "Failure reason",
            "Error code",
            "Error message",
            "Incident reference",
            "Notification status"
        )
    $incidentTab.Controls.Add($incidentGrid)
    $patternTab.Controls.Add($patternGrid)
    $errorTab.Controls.Add($errorGrid)
    $failureTrackingPanel = New-Object System.Windows.Forms.Panel
    $failureTrackingPanel.Dock = [System.Windows.Forms.DockStyle]::Fill

    $failureFilterPanel = New-Object System.Windows.Forms.FlowLayoutPanel
    $failureFilterPanel.Dock = [System.Windows.Forms.DockStyle]::Top
    $failureFilterPanel.Height = 82
    $failureFilterPanel.WrapContents = $true
    $failureFilterPanel.Padding = [System.Windows.Forms.Padding]::new(4)

    $failureStartDate = New-Object System.Windows.Forms.DateTimePicker
    $failureStartDate.Width = 125
    $failureStartDate.Format = [System.Windows.Forms.DateTimePickerFormat]::Short
    $failureStartDate.ShowCheckBox = $true
    $failureStartDate.Checked = $true
    $failureStartDate.Value = (Get-Date).AddDays(-29)
    $failureEndDate = New-Object System.Windows.Forms.DateTimePicker
    $failureEndDate.Width = 125
    $failureEndDate.Format = [System.Windows.Forms.DateTimePickerFormat]::Short
    $failureEndDate.ShowCheckBox = $true
    $failureEndDate.Checked = $true
    $failureEndDate.Value = Get-Date

    $failureSenderFilter = New-Object System.Windows.Forms.TextBox
    $failureSenderFilter.Width = 140
    $failureSubjectSearch = New-Object System.Windows.Forms.TextBox
    $failureSubjectSearch.Width = 170
    $failureClassificationFilter = New-Object System.Windows.Forms.ComboBox
    $failureClassificationFilter.Width = 90
    $failureClassificationFilter.DropDownStyle =
        [System.Windows.Forms.ComboBoxStyle]::DropDownList
    [void]$failureClassificationFilter.Items.AddRange(@("All", "FAILURE"))
    $failureClassificationFilter.SelectedItem = "All"
    $failureSortOrder = New-Object System.Windows.Forms.ComboBox
    $failureSortOrder.Width = 120
    $failureSortOrder.DropDownStyle =
        [System.Windows.Forms.ComboBoxStyle]::DropDownList
    [void]$failureSortOrder.Items.AddRange(
        @("NewestFirst", "OldestFirst")
    )
    $failureSortOrder.SelectedItem = "NewestFirst"

    $failureApplyButton = New-Object System.Windows.Forms.Button
    $failureApplyButton.Text = "Apply filters"
    $failureApplyButton.Width = 95
    $failureExportButton = New-Object System.Windows.Forms.Button
    $failureExportButton.Text = "Export CSV"
    $failureExportButton.Width = 90
    $failurePreviousButton = New-Object System.Windows.Forms.Button
    $failurePreviousButton.Text = "Previous"
    $failurePreviousButton.Width = 80
    $failureNextButton = New-Object System.Windows.Forms.Button
    $failureNextButton.Text = "Next"
    $failureNextButton.Width = 70

    foreach ($control in @(
            (New-Object System.Windows.Forms.Label -Property @{
                    Text = "From"; AutoSize = $true; Padding = "4,7,0,0"
                }),
            $failureStartDate,
            (New-Object System.Windows.Forms.Label -Property @{
                    Text = "To"; AutoSize = $true; Padding = "4,7,0,0"
                }),
            $failureEndDate,
            (New-Object System.Windows.Forms.Label -Property @{
                    Text = "Sender"; AutoSize = $true; Padding = "4,7,0,0"
                }),
            $failureSenderFilter,
            (New-Object System.Windows.Forms.Label -Property @{
                    Text = "Class"; AutoSize = $true; Padding = "4,7,0,0"
                }),
            $failureClassificationFilter,
            (New-Object System.Windows.Forms.Label -Property @{
                    Text = "Subject"; AutoSize = $true; Padding = "4,7,0,0"
                }),
            $failureSubjectSearch,
            $failureSortOrder,
            $failureApplyButton,
            $failureExportButton,
            $failurePreviousButton,
            $failureNextButton
        )) {
        $failureFilterPanel.Controls.Add($control)
    }

    $failureEmailPageLabel = New-Object System.Windows.Forms.Label
    $failureEmailPageLabel.Dock = [System.Windows.Forms.DockStyle]::Bottom
    $failureEmailPageLabel.Height = 25
    $failureEmailPageLabel.TextAlign =
        [System.Drawing.ContentAlignment]::MiddleLeft
    $failureEmailPageLabel.ForeColor =
        [System.Drawing.Color]::FromArgb(80, 95, 115)
    $failureTrackingPanel.Controls.Add($failureEmailGrid)
    $failureTrackingPanel.Controls.Add($failureEmailPageLabel)
    $failureTrackingPanel.Controls.Add($failureFilterPanel)
    $failureEmailTab.Controls.Add($failureTrackingPanel)

    $tabs.TabPages.Add($incidentTab)
    $tabs.TabPages.Add($patternTab)
    $tabs.TabPages.Add($errorTab)
    $tabs.TabPages.Add($failureEmailTab)
    $layout.Controls.Add($tabs, 0, 2)

    $footer = New-Object System.Windows.Forms.TableLayoutPanel
    $footer.Dock = [System.Windows.Forms.DockStyle]::Fill
    $footer.ColumnCount = 2
    $footer.RowCount = 1
    $footer.ColumnStyles.Add(
        [System.Windows.Forms.ColumnStyle]::new(
            [System.Windows.Forms.SizeType]::Percent,
            68
        )
    ) | Out-Null
    $footer.ColumnStyles.Add(
        [System.Windows.Forms.ColumnStyle]::new(
            [System.Windows.Forms.SizeType]::Percent,
            32
        )
    ) | Out-Null

    $qualityLabel = New-Object System.Windows.Forms.Label
    $qualityLabel.Dock = [System.Windows.Forms.DockStyle]::Fill
    $qualityLabel.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $qualityLabel.AutoEllipsis = $true
    $qualityLabel.ForeColor = [System.Drawing.Color]::FromArgb(80, 95, 115)
    $refreshLabel = New-Object System.Windows.Forms.Label
    $refreshLabel.Dock = [System.Windows.Forms.DockStyle]::Fill
    $refreshLabel.TextAlign = [System.Drawing.ContentAlignment]::MiddleRight
    $refreshLabel.ForeColor = [System.Drawing.Color]::FromArgb(80, 95, 115)
    $footer.Controls.Add($qualityLabel, 0, 0)
    $footer.Controls.Add($refreshLabel, 1, 0)
    $layout.Controls.Add($footer, 0, 3)

    $form.Controls.Add($layout)
    $state = @{
        ProjectRoot = [System.IO.Path]::GetFullPath($ProjectRoot)
        HeartbeatStaleAfterMinutes = $HeartbeatStaleAfterMinutes
        Cards = $cardControls
        IncidentGrid = $incidentGrid
        PatternGrid = $patternGrid
        ErrorGrid = $errorGrid
        FailureEmailGrid = $failureEmailGrid
        FailureEmailPageNumber = 1
        FailureTrackingControls = @{
            StartDate = $failureStartDate
            EndDate = $failureEndDate
            Sender = $failureSenderFilter
            Subject = $failureSubjectSearch
            Classification = $failureClassificationFilter
            SortOrder = $failureSortOrder
        }
        FailureEmailPageLabel = $failureEmailPageLabel
        FailureEmailPreviousButton = $failurePreviousButton
        FailureEmailNextButton = $failureNextButton
        FailureEmailExportButton = $failureExportButton
        QualityLabel = $qualityLabel
        RefreshLabel = $refreshLabel
        Data = $null
    }

    $failureApplyButton.Add_Click({
        $state.FailureEmailPageNumber = 1
        Update-OperationalDashboardView -State $state
    })
    $failurePreviousButton.Add_Click({
        if ($state.FailureEmailPageNumber -gt 1) {
            $state.FailureEmailPageNumber--
            Update-OperationalDashboardView -State $state
        }
    })
    $failureNextButton.Add_Click({
        if (
            $null -ne $state.Data -and
            $state.FailureEmailPageNumber -lt
                $state.Data.FailureEmailTracking.MaximumPageNumber
        ) {
            $state.FailureEmailPageNumber++
            Update-OperationalDashboardView -State $state
        }
    })
    $failureExportButton.Add_Click({
        try {
            $start = [datetime]::MinValue
            $end = [datetime]::MaxValue
            if ($failureStartDate.Checked) {
                $start = $failureStartDate.Value.Date
            }
            if ($failureEndDate.Checked) {
                $end = $failureEndDate.Value.Date
            }
            $export = Export-FailureEmailTrackingCsv `
                -ProjectRoot $state.ProjectRoot `
                -StartDate $start `
                -EndDate $end `
                -SenderFilter $failureSenderFilter.Text `
                -SubjectSearch $failureSubjectSearch.Text `
                -ClassificationFilter ([string]$failureClassificationFilter.SelectedItem) `
                -SortOrder ([string]$failureSortOrder.SelectedItem) `
                -NoDateFilter:(
                    -not $failureStartDate.Checked -and
                    -not $failureEndDate.Checked
                )
            [void][System.Windows.Forms.MessageBox]::Show(
                ("Exported {0} failure record(s):`n{1}" -f
                    $export.ExportedCount,
                    $export.Path),
                "Failure email CSV export",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Information
            )
        }
        catch {
            [void][System.Windows.Forms.MessageBox]::Show(
                "Failure-email export did not complete. Narrow the date range or check local file permissions.",
                "Failure email CSV export",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            )
        }
    })

    $refreshButton.Add_Click({
        try {
            Update-OperationalDashboardView -State $state
        }
        catch {
            $qualityLabel.Text = "Dashboard refresh failed; local source files were not changed."
            $refreshLabel.Text = "Refresh failed"
        }
    })
    $form.Add_Shown({
        try {
            Update-OperationalDashboardView -State $state
        }
        catch {
            $qualityLabel.Text = "Dashboard refresh failed; local source files were not changed."
            $refreshLabel.Text = "Refresh failed"
        }
    })

    [void]$form.ShowDialog()
}
