$ErrorActionPreference = "Stop"
$projectRoot = Split-Path -Parent $PSScriptRoot
$testRoot = Join-Path ([System.IO.Path]::GetTempPath()) (
    "OutlookEmailMonitor-EndToEnd-" + [guid]::NewGuid().ToString()
)
$script:passed = 0

class E2EMockPropertyAccessor {
    [string]$MessageId
    [bool]$ShouldFail

    E2EMockPropertyAccessor([string]$messageId, [bool]$shouldFail) {
        $this.MessageId = $messageId
        $this.ShouldFail = $shouldFail
    }

    [object] GetProperty([string]$propertyTag) {
        if ($propertyTag -ne "http://schemas.microsoft.com/mapi/proptag/0x1035001F") {
            throw "Unexpected synthetic MAPI property."
        }
        if ($this.ShouldFail) {
            throw "Synthetic InternetMessageId is unavailable."
        }
        return $this.MessageId
    }
}

class E2EMockOutlookItems {
    [System.Collections.Generic.List[object]]$Values
    [int]$Count

    E2EMockOutlookItems() {
        $this.Values = [System.Collections.Generic.List[object]]::new()
        $this.Count = 0
    }

    [void] Add([object]$item) {
        $this.Values.Add($item)
        $this.Count = $this.Values.Count
    }

    [object] Item([int]$index) {
        return $this.Values[$index - 1]
    }

    [void] Sort([string]$property, [bool]$descending) {
        $sortedItems = @(
            $this.Values |
                Sort-Object -Property ReceivedTime -Descending:$descending
        )
        $this.Values.Clear()
        foreach ($item in $sortedItems) {
            $this.Values.Add($item)
        }
        $this.Count = $this.Values.Count
    }
}

function Assert-E2E {
    param(
        [bool]$Condition,
        [string]$Name
    )

    if (-not $Condition) {
        throw "End-to-end check failed: $Name"
    }
    $script:passed++
    Write-Host "[PASS] $Name" -ForegroundColor Green
}

function Add-SyntheticEmail {
    param(
        [Parameter(Mandatory = $true)]
        [E2EMockOutlookItems]$Items,

        [string]$MessageId,
        [string]$EntryId,
        [string]$Sender = "synthetic-monitor@example.test",
        [string]$Subject,
        [string]$Body,
        [datetime]$ReceivedTime,
        [bool]$PropertyReadFails = $false
    )

    $Items.Add([PSCustomObject]@{
        Class = 43
        EntryID = $EntryId
        PropertyAccessor = [E2EMockPropertyAccessor]::new(
            $MessageId,
            $PropertyReadFails
        )
        SenderName = "Synthetic Sender"
        SenderEmailAddress = $Sender
        Subject = $Subject
        ReceivedTime = $ReceivedTime
        Body = $Body
        BodyFormat = 1
    })
}

try {
    foreach ($directory in @(
            "config",
            "state",
            "logs",
            "reports\incidents",
            "reports\daily"
        )) {
        New-Item `
            -ItemType Directory `
            -Path (Join-Path $testRoot $directory) `
            -Force |
            Out-Null
    }

    $senderConfiguration = [PSCustomObject]@{
        senders = @(
            [PSCustomObject]@{
                id = "SYNTHETIC-SENDER"
                email = "synthetic-monitor@example.test"
                enabled = $true
            }
        )
    }
    $ruleConfiguration = [PSCustomObject]@{
        rules = @(
            [PSCustomObject]@{
                id = "SYNTHETIC-RULE"
                senderId = "SYNTHETIC-SENDER"
                enabled = $true
                failureConditions = @("Job execution failed")
                successConditions = @("Job completed successfully")
                recoveryConditions = @("Retry succeeded")
                finalSuccessConditions = @("Final Status: SUCCESS")
                finalFailureConditions = @("Final Status: FAILED")
            }
        )
    }
    $templateConfiguration = [PSCustomObject]@{
        templates = @(
            [PSCustomObject]@{
                id = "TEMPLATE001"
                enabled = $true
                subject = "[SYNTHETIC ALERT] {Status} - {JobName}"
                body = "Classification: {Status}`nFailure: {FailureCondition}`nRecovery: {RecoveryStatus}"
            }
        )
    }
    $aiConfiguration = [PSCustomObject]@{
        enabled = $false
        model = "llama3.2:latest"
        timeoutSeconds = 30
    }
    $patternConfiguration = [PSCustomObject]@{
        enabled = $true
        windowDays = 30
        minimumOccurrences = 2
        similarityThreshold = 0.6
    }
    foreach ($file in @(
            @{ Name = "senders.json"; Value = $senderConfiguration },
            @{ Name = "rules.json"; Value = $ruleConfiguration },
            @{ Name = "templates.json"; Value = $templateConfiguration },
            @{ Name = "ai.json"; Value = $aiConfiguration },
            @{ Name = "failurePatterns.json"; Value = $patternConfiguration }
        )) {
        $json = ConvertTo-Json -InputObject $file.Value -Depth 10
        [System.IO.File]::WriteAllText(
            (Join-Path (Join-Path $testRoot "config") $file.Name),
            $json,
            [System.Text.UTF8Encoding]::new($false)
        )
    }

    $processedStatePath = Join-Path $testRoot "state\processedEmails.json"
    [PSCustomObject]@{
        processedEntryIds = @("LEGACY-SYNTHETIC-ENTRY")
        processedIdentifiers = @(
            "InternetMessageId:<already-processed@example.test>"
        )
    } |
        ConvertTo-Json -Depth 5 |
        Set-Content -LiteralPath $processedStatePath -Encoding UTF8

    . (Join-Path $projectRoot "src\email\emailReader.ps1")
    . (Join-Path $projectRoot "src\engine\ruleEngine.ps1")
    . (Join-Path $projectRoot "src\engine\classifier.ps1")
    . (Join-Path $projectRoot "src\engine\deduplication.ps1")
    . (Join-Path $projectRoot "src\ai\ollamaInterpreter.ps1")
    . (Join-Path $projectRoot "src\ai\failureAnalysis.ps1")
    . (Join-Path $projectRoot "src\ai\failurePatternAnalysis.ps1")
    . (Join-Path $projectRoot "src\actions\notification.ps1")
    . (Join-Path $projectRoot "src\actions\flagEmail.ps1")
    . (Join-Path $projectRoot "src\logging\logger.ps1")
    . (Join-Path $projectRoot "src\reporting\incidentReporting.ps1")
    . (Join-Path $projectRoot "src\reporting\dashboard.ps1")
    . (Join-Path $projectRoot "src\main.ps1")
    Reset-EmailFlagPreviewCache

    $configuration = Get-MonitoringConfiguration -ProjectRoot $testRoot
    $loadedAIConfiguration = Get-AIConfiguration -ProjectRoot $testRoot
    $loadedPatternConfiguration = Get-FailurePatternConfiguration `
        -ProjectRoot $testRoot
    Get-FailureAlertTemplateConfiguration -ProjectRoot $testRoot |
        Out-Null

    Assert-E2E `
        -Condition (
            -not $loadedAIConfiguration.Enabled -and
            $loadedPatternConfiguration.Enabled
        ) `
        -Name "Synthetic configuration keeps AI disabled and enables pattern analysis"

    $items = [E2EMockOutlookItems]::new()
    $start = [datetime]::SpecifyKind(
        (Get-Date),
        [System.DateTimeKind]::Unspecified
    )
    $privateBodyMarker = "SYNTHETIC_PRIVATE_BODY_MARKER"
    $privateSender = "synthetic-monitor@example.test"
    $privateTokenMarker = "synthetic-token-marker"

    Add-SyntheticEmail `
        -Items $items `
        -MessageId "<e2e-failure-one@example.test>" `
        -EntryId "e2e-entry-failure-one" `
        -Sender $privateSender `
        -Subject "Synthetic failure subject for dashboard" `
        -Body "Job execution failed. $privateBodyMarker token=$privateTokenMarker" `
        -ReceivedTime $start
    Add-SyntheticEmail `
        -Items $items `
        -MessageId "<e2e-failure-one@example.test>" `
        -EntryId "e2e-entry-failure-one-copy" `
        -Sender $privateSender `
        -Subject "Synthetic duplicate failure" `
        -Body "Job execution failed." `
        -ReceivedTime $start.AddSeconds(1)
    Add-SyntheticEmail `
        -Items $items `
        -MessageId "<e2e-failure-two@example.test>" `
        -EntryId "e2e-entry-failure-two" `
        -Sender $privateSender `
        -Subject "Synthetic repeated failure" `
        -Body "Job execution failed. $privateBodyMarker" `
        -ReceivedTime $start.AddSeconds(2)
    Add-SyntheticEmail `
        -Items $items `
        -MessageId "<e2e-success@example.test>" `
        -EntryId "e2e-entry-success" `
        -Sender $privateSender `
        -Subject "Synthetic success" `
        -Body "Job completed successfully." `
        -ReceivedTime $start.AddSeconds(3)
    Add-SyntheticEmail `
        -Items $items `
        -MessageId "<e2e-unknown@example.test>" `
        -EntryId "e2e-entry-unknown" `
        -Sender $privateSender `
        -Subject "Synthetic status" `
        -Body "The job is still running." `
        -ReceivedTime $start.AddSeconds(4)
    Add-SyntheticEmail `
        -Items $items `
        -MessageId "<e2e-recovery@example.test>" `
        -EntryId "e2e-entry-recovery" `
        -Sender $privateSender `
        -Subject "Synthetic retry" `
        -Body "Job execution failed. Retry succeeded." `
        -ReceivedTime $start.AddSeconds(5)
    Add-SyntheticEmail `
        -Items $items `
        -MessageId "<e2e-conflict@example.test>" `
        -EntryId "e2e-entry-conflict" `
        -Sender $privateSender `
        -Subject "Synthetic conflicting final status" `
        -Body "Final Status: SUCCESS. Final Status: FAILED." `
        -ReceivedTime $start.AddSeconds(6)
    Add-SyntheticEmail `
        -Items $items `
        -MessageId "<e2e-unconfigured@example.test>" `
        -EntryId "e2e-entry-unconfigured" `
        -Sender "unconfigured@example.test" `
        -Subject "Synthetic unconfigured sender" `
        -Body "Job execution failed." `
        -ReceivedTime $start.AddSeconds(7)
    Add-SyntheticEmail `
        -Items $items `
        -MessageId "<already-processed@example.test>" `
        -EntryId "e2e-entry-preexisting-duplicate" `
        -Sender $privateSender `
        -Subject "Synthetic preexisting duplicate" `
        -Body "Job execution failed." `
        -ReceivedTime $start.AddSeconds(8)
    Add-SyntheticEmail `
        -Items $items `
        -MessageId "" `
        -EntryId "" `
        -Sender $privateSender `
        -Subject "Synthetic missing identifier" `
        -Body "Job completed successfully." `
        -ReceivedTime $start.AddSeconds(9)

    $firstCycleItems = [E2EMockOutlookItems]::new()
    foreach ($item in $items.Values | Select-Object -First 2) {
        $firstCycleItems.Add($item)
    }
    $inbox = [PSCustomObject]@{
        Items = $items
        StoreID = "synthetic-store"
    }
    $firstCycleInbox = [PSCustomObject]@{
        Items = $firstCycleItems
        StoreID = "synthetic-store"
    }
    $alertCache = [System.Collections.Generic.Dictionary[string, object]]::new(
        [System.StringComparer]::Ordinal
    )

    $firstCycle = Invoke-MonitoringCycle `
        -Inbox $firstCycleInbox `
        -Configuration $configuration `
        -ProjectRoot $testRoot `
        -Limit 1 `
        -CycleTimestamp (Get-Date) `
        -AlertCache $alertCache `
        -AIConfiguration $loadedAIConfiguration `
        -PatternConfiguration $loadedPatternConfiguration
    Assert-E2E `
        -Condition (
            $firstCycle.EmailsRetrieved -eq 2 -and
            $firstCycle.Processed -eq 1 -and
            $firstCycle.Failure -eq 1 -and
            $firstCycle.AlertsGenerated -eq 1 -and
            $firstCycle.NotificationsGenerated -eq 1 -and
            $firstCycle.DuplicatesSkipped -eq 1
        ) `
        -Name "Synthetic Outlook reader and one-item batch process a local failure alert"

    $remainingItems = [E2EMockOutlookItems]::new()
    foreach ($item in $items.Values | Select-Object -Skip 2) {
        $remainingItems.Add($item)
    }
    $remainingInbox = [PSCustomObject]@{
        Items = $remainingItems
        StoreID = "synthetic-store"
    }
    $secondCycle = Invoke-MonitoringCycle `
        -Inbox $remainingInbox `
        -Configuration $configuration `
        -ProjectRoot $testRoot `
        -Limit 2 `
        -CycleTimestamp (Get-Date).AddSeconds(2) `
        -AlertCache $alertCache `
        -AIConfiguration $loadedAIConfiguration `
        -PatternConfiguration $loadedPatternConfiguration
    Assert-E2E `
        -Condition (
            $secondCycle.EmailsRetrieved -eq 8 -and
            $secondCycle.Processed -eq 5 -and
            $secondCycle.Success -eq 1 -and
            $secondCycle.Failure -eq 1 -and
            $secondCycle.Unknown -eq 3 -and
            $secondCycle.DuplicatesSkipped -eq 1 -and
            $secondCycle.UnconfiguredSkipped -eq 1 -and
            $secondCycle.ProcessingErrors -eq 1 -and
            $secondCycle.AlertsGenerated -eq 1 -and
            $secondCycle.NotificationsGenerated -eq 1
        ) `
        -Name "Batched processing covers success, unknown, recovery, conflict, missing data, and unconfigured sender"

    $incidentFiles = @(
        Get-ChildItem `
            -LiteralPath (Join-Path $testRoot "reports\incidents") `
            -Filter "incident-*.json" `
            -File `
            -Recurse
    )
    $incidentReports = @(
        foreach ($incidentFile in $incidentFiles) {
            Get-Content -LiteralPath $incidentFile.FullName -Raw |
                ConvertFrom-Json
        }
    )
    $recurringIncident = $incidentReports |
        Where-Object {
            @($_.AIAdvisories.FailurePatternAnalysis.Patterns).Count -gt 0
        } |
        Select-Object -First 1
    Assert-E2E `
        -Condition (
            $incidentReports.Count -eq 2 -and
            $null -ne $recurringIncident -and
            $recurringIncident.AIAdvisories.FailurePatternAnalysis.Patterns[0].OccurrenceCount -ge 2
        ) `
        -Name "Repeated synthetic failures create separate incidents and a recurring pattern"

    $processedState = Get-ProcessedEmailState -ProjectRoot $testRoot
    Assert-E2E `
        -Condition (
            $processedState.processedIdentifiers.Count -eq 7 -and
            $processedState.processedIdentifiers -contains `
                "InternetMessageId:<already-processed@example.test>" -and
            $processedState.processedEntryIds -contains "LEGACY-SYNTHETIC-ENTRY" -and
            $processedState.processedIdentifiers -notcontains "StoreID:synthetic-store|EntryID:"
        ) `
        -Name "Reliable deduplication preserves existing state and never registers missing identifiers"

    $history = Get-NotificationHistory -ProjectRoot $testRoot
    $generatedNotifications = @(
        $history.notifications |
            Where-Object { [string]$_.status -eq "Generated" }
    )
    $historyJson = Get-Content `
        -LiteralPath (Join-Path $testRoot "state\notificationHistory.json") `
        -Raw
    Assert-E2E `
        -Condition (
            -not $historyJson.Contains($privateBodyMarker) -and
            -not $historyJson.Contains($privateTokenMarker) -and
            -not $historyJson.Contains($privateSender)
        ) `
        -Name "Notification history stores no email body, sender address, or token"
    Assert-E2E `
        -Condition (
            $generatedNotifications.Count -eq 2 -and
            $alertCache.Count -eq 0
        ) `
        -Name "Local alert generation updates notification history without retaining alerts"

    $restartCycle = Invoke-MonitoringCycle `
        -Inbox $inbox `
        -Configuration $configuration `
        -ProjectRoot $testRoot `
        -Limit 3 `
        -CycleTimestamp (Get-Date).AddMinutes(1) `
        -AlertCache $alertCache `
        -AIConfiguration $loadedAIConfiguration `
        -PatternConfiguration $loadedPatternConfiguration
    Assert-E2E `
        -Condition (
            $restartCycle.Processed -eq 0 -and
            $restartCycle.DuplicatesSkipped -eq 8 -and
            $restartCycle.UnconfiguredSkipped -eq 1 -and
            $restartCycle.ProcessingErrors -eq 1 -and
            $restartCycle.NotificationsGenerated -eq 0
        ) `
        -Name "Restart skips previously processed emails and retries items without reliable identifiers"

    $monitoringLogs = @(
        Get-ChildItem `
            -LiteralPath (Join-Path $testRoot "logs") `
            -Filter "monitoring-*.jsonl" `
            -File
    )
    $incidentJson = @(
        Get-ChildItem `
            -LiteralPath (Join-Path $testRoot "reports") `
            -Filter "*.json" `
            -File `
            -Recurse
    )
    $protectedOutput = @(
        foreach ($file in @($monitoringLogs) + @($incidentJson)) {
            Get-Content -LiteralPath $file.FullName -Raw
        }
    ) -join "`n"
    foreach ($sensitiveValue in @(
            $privateBodyMarker,
            $privateTokenMarker,
            "synthetic-monitor@example.test",
            "<e2e-failure-one@example.test>"
        )) {
        Assert-E2E `
            -Condition (-not $protectedOutput.Contains($sensitiveValue)) `
            -Name "Synthetic logs and reports exclude private email content"
    }

    $dashboard = Get-OperationalDashboardData `
        -ProjectRoot $testRoot `
        -Now (Get-Date)
    $trackedFailure = $dashboard.FailureEmailTracking.Records |
        Where-Object {
            $_.Subject -eq "Synthetic failure subject for dashboard"
        } |
        Select-Object -First 1
    Assert-E2E `
        -Condition (
            $null -ne $trackedFailure -and
            [datetimeoffset]$trackedFailure.ReceivedTime -eq
                [datetimeoffset]$start -and
            [datetimeoffset]$trackedFailure.ProcessedAt -gt
                [datetimeoffset]$trackedFailure.ReceivedTime -and
            $trackedFailure.ReceivedTimeStatus -eq "Available" -and
            $trackedFailure.IncidentId -match "^INC-[A-Fa-f0-9]{24}$" -and
            $null -eq $trackedFailure.PSObject.Properties["ReliableReference"]
        ) `
        -Name "Failure register and dashboard retain separate received/processed times without exposing identifiers"
    $dashboardJson = ConvertTo-Json -InputObject $dashboard -Depth 16
    Assert-E2E `
        -Condition (
            $dashboard.ProcessedEmails.Value -eq 8 -and
            $dashboard.SuccessCount.Value -eq 1 -and
            $dashboard.FailureCount.Value -eq 2 -and
            $dashboard.UnknownCount.Value -eq 3 -and
            $dashboard.OpenIncidents.Value -eq 2 -and
            $dashboard.HumanReviewsPending.Value -eq 2 -and
            $dashboard.NotificationsGenerated.Value -eq 2 -and
            $dashboard.RecurringPatterns.Count -ge 1 -and
            $dashboard.FailureEmailTracking.TotalRecords -eq 2 -and
            $dashboard.MonitoringHealth.Status -eq "Unavailable" -and
            $dashboard.AI.Enabled -eq $false
        ) `
        -Name "Read-only dashboard summarizes monitoring, incidents, patterns, notifications, and unavailable heartbeat"
    foreach ($sensitiveValue in @(
            $privateBodyMarker,
            $privateTokenMarker,
            "synthetic-monitor@example.test",
            "<e2e-failure-one@example.test>"
        )) {
        Assert-E2E `
            -Condition (-not $dashboardJson.Contains($sensitiveValue)) `
            -Name "Dashboard output excludes private email content"
    }

    Assert-E2E `
        -Condition (
            @($items.Values | Where-Object {
                    $null -ne $_.PSObject.Properties["FlagStatus"]
                }).Count -eq 0
        ) `
        -Name "Synthetic processing leaves Outlook items unmodified"

    Write-Host "`nEnd-to-end synthetic tests passed: $script:passed" `
        -ForegroundColor Green
}
finally {
    if (Test-Path -LiteralPath $testRoot) {
        Remove-Item -LiteralPath $testRoot -Recurse -Force
    }
}
