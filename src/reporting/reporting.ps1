function Resolve-ReportingProjectRoot {

    param(
        [string]$ProjectRoot
    )

    if ([string]::IsNullOrWhiteSpace($ProjectRoot)) {
        $ProjectRoot = Split-Path -Parent (
            Split-Path -Parent $PSScriptRoot
        )
    }

    return [System.IO.Path]::GetFullPath($ProjectRoot)
}


function Read-MonitoringJsonl {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,

        [Parameter(Mandatory = $true)]
        [datetime]$ReportDate
    )

    $date = $ReportDate.ToString("yyyy-MM-dd")
    $logPath = Join-Path $ProjectRoot ("logs\monitoring-$date.jsonl")
    $entries = @()
    $issues = @()

    if (-not (Test-Path -LiteralPath $logPath -PathType Leaf)) {
        $issues += "Missing log file: monitoring-$date.jsonl"
        return [PSCustomObject]@{
            Entries = $entries
            Issues = $issues
            LogPath = $logPath
        }
    }

    $lineNumber = 0
    foreach ($line in @(Get-Content -LiteralPath $logPath -ErrorAction Stop)) {
        $lineNumber++
        if ([string]::IsNullOrWhiteSpace($line)) {
            continue
        }

        try {
            $entries += ($line | ConvertFrom-Json -ErrorAction Stop)
        }
        catch {
            $issues += "Invalid JSONL record at line $lineNumber."
        }
    }

    return [PSCustomObject]@{
        Entries = $entries
        Issues = $issues
        LogPath = $logPath
    }
}


function Get-MatchedArray {

    param(
        $Record,

        [string]$PropertyName
    )

    if (
        $null -eq $Record -or
        $null -eq $Record.PSObject.Properties[$PropertyName]
    ) {
        return @()
    }

    return @($Record.$PropertyName)
}


function Convert-ReportingTimestamp {

    param(
        [string]$Text
    )

    if ([string]::IsNullOrWhiteSpace($Text)) {
        return $null
    }

    $timestamp = [datetime]::MinValue
    $parsed = [datetime]::TryParse(
        $Text,
        [System.Globalization.CultureInfo]::InvariantCulture,
        [System.Globalization.DateTimeStyles]::AssumeUniversal,
        [ref]$timestamp
    )

    if (-not $parsed) {
        return $null
    }

    return $timestamp
}


function Get-DailyMonitoringSummary {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,

        [Parameter(Mandatory = $true)]
        [datetime]$ReportDate
    )

    $readResult = Read-MonitoringJsonl `
        -ProjectRoot $ProjectRoot `
        -ReportDate $ReportDate

    $successCount = 0
    $failureCount = 0
    $unknownCount = 0
    $alertsGenerated = 0
    $processingErrors = 0

    foreach ($entry in @($readResult.Entries)) {
        switch ([string]$entry.Classification) {
            "SUCCESS" { $successCount++ }
            "FAILURE" { $failureCount++ }
            "UNKNOWN" { $unknownCount++ }
            default { $unknownCount++ }
        }

        if (
            $null -ne $entry.PSObject.Properties["AlertGenerated"] -and
            $entry.AlertGenerated -eq $true
        ) {
            $alertsGenerated++
        }

        if (
            -not [string]::IsNullOrWhiteSpace([string]$entry.ErrorMessage)
        ) {
            $processingErrors++
        }
    }

    $notificationHistoryPath = Join-Path $ProjectRoot "state\notificationHistory.json"
    $notificationsGenerated = 0
    $notificationsFailed = 0
    $notificationsSuppressed = 0
    $notificationIssues = @()
    $notificationStatusByReason = @{}

    if (-not (Test-Path -LiteralPath $notificationHistoryPath -PathType Leaf)) {
        $notificationIssues += "Missing notification history: notificationHistory.json"
    }
    else {
        try {
            $history = Get-Content `
                -LiteralPath $notificationHistoryPath `
                -Raw `
                -ErrorAction Stop |
                ConvertFrom-Json -ErrorAction Stop

            if (
                $null -eq $history -or
                $null -eq $history.PSObject.Properties["notifications"] -or
                $history.notifications -isnot [array]
            ) {
                $notificationIssues += "Invalid notification history structure."
            }
            else {
                foreach ($record in @($history.notifications)) {
                    $status = [string]$record.status
                    $timestamp = $null

                    if ($status -ieq "Generated") {
                        $timestampText = [string]$record.generatedAt
                    }
                    else {
                        $timestampText = [string]$record.updatedAt
                    }

                    $timestamp = Convert-ReportingTimestamp `
                        -Text $timestampText

                    if (
                        $null -ne $timestamp -and
                        $timestamp.ToString("yyyy-MM-dd") -eq
                            $ReportDate.ToString("yyyy-MM-dd")
                    ) {
                        switch ($status) {
                            "Generated" { $notificationsGenerated++ }
                            "Failed" { $notificationsFailed++ }
                            "Suppressed as duplicate" { $notificationsSuppressed++ }
                        }

                        $reasonKey = [string]$record.reason
                        if (-not [string]::IsNullOrWhiteSpace($reasonKey)) {
                            $notificationStatusByReason[$reasonKey] = $status
                        }
                    }
                }
            }
        }
        catch {
            $notificationIssues += "Invalid or unreadable notification history."
        }
    }

    $issues = @($readResult.Issues) + @($notificationIssues)

    $totalProcessed = @($readResult.Entries).Count

    $summary = [PSCustomObject]@{
        ReportDate = $ReportDate.ToString("yyyy-MM-dd")
        TotalEmailsProcessed = $totalProcessed
        SUCCESSCount = $successCount
        FAILURECount = $failureCount
        UNKNOWNCount = $unknownCount
        DuplicateCount = 0
        UnconfiguredSenderCount = 0
        ProcessingErrors = $processingErrors
        CycleErrors = 0
        AlertsGenerated = $alertsGenerated
        NotificationsGenerated = $notificationsGenerated
        NotificationsFailed = $notificationsFailed
        NotificationsSuppressed = $notificationsSuppressed
        FlagPreviews = 0
        InvalidJsonlEntries = @(
            $readResult.Issues |
                Where-Object { $_ -like "Invalid JSONL record*" }
        ).Count
        LogFileAvailable = Test-Path -LiteralPath $readResult.LogPath -PathType Leaf
        DataQualityIssues = $issues
        NotificationStatusByReason = $notificationStatusByReason
    }

    if (-not $summary.LogFileAvailable) {
        $summary.DataQualityIssues +=
            "Duplicate, unconfigured sender, cycle error and flag preview counts are unavailable from JSONL logs."
    }
    elseif (
        $summary.DataQualityIssues.Count -eq 0
    ) {
        $summary.DataQualityIssues +=
            "Duplicate, unconfigured sender, cycle error and flag preview counts require cycle summaries and are currently unavailable from JSONL logs."
    }
    else {
        $summary.DataQualityIssues +=
            "Duplicate, unconfigured sender, cycle error and flag preview counts require cycle summaries and are currently unavailable from JSONL logs."
    }

    return $summary
}


function Get-FailureReport {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,

        [Parameter(Mandatory = $true)]
        [datetime]$ReportDate
    )

    $readResult = Read-MonitoringJsonl `
        -ProjectRoot $ProjectRoot `
        -ReportDate $ReportDate

    $summary = Get-DailyMonitoringSummary `
        -ProjectRoot $ProjectRoot `
        -ReportDate $ReportDate

    $notificationStatusByReason =
        $summary.NotificationStatusByReason

    $failures = @()
    foreach ($entry in @($readResult.Entries)) {
        if ([string]$entry.Classification -ine "FAILURE") {
            continue
        }

        $reason = [string]$entry.Reason
        $notificationStatus = "Unavailable"

        if (
            -not [string]::IsNullOrWhiteSpace($reason) -and
            $notificationStatusByReason.ContainsKey($reason)
        ) {
            $notificationStatus =
                [string]$notificationStatusByReason[$reason]
        }

        $matchedFailures = @(
            Get-MatchedArray -Record $entry -PropertyName "MatchedFailures"
        )

        if ($matchedFailures.Count -eq 0) {
            $matchedFailures = @(
                Get-MatchedArray -Record $entry -PropertyName "MatchedConditions"
            )
        }

        $recoveryInformation = "Not available"
        $matchedRecoveries = @(
            Get-MatchedArray -Record $entry -PropertyName "MatchedRecoveries"
        )
        if ($matchedRecoveries.Count -eq 0) {
            $matchedRecoveries = @(
                Get-MatchedArray -Record $entry -PropertyName "RecoveryInformation"
            )
        }
        if ($matchedRecoveries.Count -gt 0) {
            $recoveryInformation = (
                $matchedRecoveries -join "; "
            )
        }

        $failures += [PSCustomObject]@{
            Timestamp = [string]$entry.TimestampUtc
            ClassificationReason = $reason
            MatchedFailureConditions = (
                $matchedFailures -join "; "
            )
            NotificationStatus = $notificationStatus
            RecoveryInformation = $recoveryInformation
        }
    }

    return [PSCustomObject]@{
        ReportDate = $ReportDate.ToString("yyyy-MM-dd")
        Failures = $failures
        DataQualityIssues = @($readResult.Issues)
    }
}


function Get-NotificationHistoryReport {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,

        [Parameter(Mandatory = $true)]
        [datetime]$ReportDate
    )

    $historyPath = Join-Path $ProjectRoot "state\notificationHistory.json"
    $issues = @()

    if (-not (Test-Path -LiteralPath $historyPath -PathType Leaf)) {
        return [PSCustomObject]@{
            ReportDate = $ReportDate.ToString("yyyy-MM-dd")
            Notifications = @()
            DataQualityIssues = @(
                "Missing notification history: notificationHistory.json"
            )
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
                "Invalid notification history structure."
            )
        }
    }
    catch {
        return [PSCustomObject]@{
            ReportDate = $ReportDate.ToString("yyyy-MM-dd")
            Notifications = @()
            DataQualityIssues = @(
                "Invalid or unreadable notification history."
            )
        }
    }

    $notifications = @()
    foreach ($record in @($history.notifications)) {
        $status = [string]$record.status
        $timestampText = if ($status -ieq "Generated") {
            [string]$record.generatedAt
        }
        else {
            [string]$record.updatedAt
        }

        $timestamp = Convert-ReportingTimestamp -Text $timestampText
        if (
            $null -eq $timestamp -or
            $timestamp.ToString("yyyy-MM-dd") -ne
                $ReportDate.ToString("yyyy-MM-dd")
        ) {
            continue
        }

        $notifications += [PSCustomObject]@{
            Timestamp = $timestampText
            Status = $status
            TemplateId = [string]$record.templateId
            Reason = [string]$record.reason
        }
    }

    return [PSCustomObject]@{
        ReportDate = $ReportDate.ToString("yyyy-MM-dd")
        Notifications = $notifications
        DataQualityIssues = $issues
    }
}


function Export-DailyMonitoringReports {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,

        [Parameter(Mandatory = $true)]
        [datetime]$ReportDate
    )

    $resolvedRoot = Resolve-ReportingProjectRoot `
        -ProjectRoot $ProjectRoot

    $reportDirectory = Join-Path $resolvedRoot (
        "reports\daily\" + $ReportDate.ToString("yyyy-MM-dd")
    )
    New-Item -ItemType Directory -Path $reportDirectory -Force |
        Out-Null

    $summary = Get-DailyMonitoringSummary `
        -ProjectRoot $resolvedRoot `
        -ReportDate $ReportDate
    $failureReport = Get-FailureReport `
        -ProjectRoot $resolvedRoot `
        -ReportDate $ReportDate
    $notificationReport = Get-NotificationHistoryReport `
        -ProjectRoot $resolvedRoot `
        -ReportDate $ReportDate

    $jsonReport = [PSCustomObject]@{
        DailySummary = $summary
        FailureReport = $failureReport
        NotificationHistoryReport = $notificationReport
    }

    $jsonPath = Join-Path $reportDirectory "daily-report.json"
    $jsonReport |
        ConvertTo-Json -Depth 8 |
        Set-Content -LiteralPath $jsonPath -Encoding UTF8

    $summaryCsvPath = Join-Path $reportDirectory "daily-summary.csv"
    $summary |
        Select-Object `
            ReportDate,
            TotalEmailsProcessed,
            SUCCESSCount,
            FAILURECount,
            UNKNOWNCount,
            DuplicateCount,
            UnconfiguredSenderCount,
            ProcessingErrors,
            CycleErrors,
            AlertsGenerated,
            NotificationsGenerated,
            NotificationsFailed,
            NotificationsSuppressed,
            FlagPreviews,
            InvalidJsonlEntries |
        Export-Csv -LiteralPath $summaryCsvPath -NoTypeInformation -Encoding UTF8

    $failuresCsvPath = Join-Path $reportDirectory "failure-report.csv"
    if (@($failureReport.Failures).Count -eq 0) {
        [PSCustomObject]@{
            Timestamp = ""
            ClassificationReason = ""
            MatchedFailureConditions = ""
            NotificationStatus = ""
            RecoveryInformation = ""
        } |
            Export-Csv -LiteralPath $failuresCsvPath -NoTypeInformation -Encoding UTF8
    }
    else {
        $failureReport.Failures |
            Export-Csv -LiteralPath $failuresCsvPath -NoTypeInformation -Encoding UTF8
    }

    $notificationsCsvPath =
        Join-Path $reportDirectory "notification-history.csv"
    if (@($notificationReport.Notifications).Count -eq 0) {
        [PSCustomObject]@{
            Timestamp = ""
            Status = ""
            TemplateId = ""
            Reason = ""
        } |
            Export-Csv -LiteralPath $notificationsCsvPath -NoTypeInformation -Encoding UTF8
    }
    else {
        $notificationReport.Notifications |
            Export-Csv -LiteralPath $notificationsCsvPath -NoTypeInformation -Encoding UTF8
    }

    return [PSCustomObject]@{
        ReportDirectory = $reportDirectory
        JsonPath = $jsonPath
        SummaryCsvPath = $summaryCsvPath
        FailuresCsvPath = $failuresCsvPath
        NotificationsCsvPath = $notificationsCsvPath
        Summary = $summary
        FailureReport = $failureReport
        NotificationHistoryReport = $notificationReport
    }
}
