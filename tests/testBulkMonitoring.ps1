$ErrorActionPreference = "Stop"
$projectRoot = Split-Path -Parent $PSScriptRoot
$testRoot = Join-Path ([System.IO.Path]::GetTempPath()) (
    "OutlookEmailMonitor-BulkMonitoring-" + [guid]::NewGuid().ToString("N")
)
$errorTestRoot = $testRoot + "-errors"
$script:passed = 0

class BulkMockOutlookItems {
    [System.Collections.Generic.List[object]]$Values
    [int]$Count
    [int]$ThrowAtIndex

    BulkMockOutlookItems() {
        $this.Values = [System.Collections.Generic.List[object]]::new()
        $this.Count = 0
    }

    [void] Add([object]$item) {
        $this.Values.Add($item)
        $this.Count = $this.Values.Count
    }

    [object] Item([int]$index) {
        if ($this.ThrowAtIndex -eq $index) {
            throw "Synthetic Outlook item access failure."
        }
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


function Assert-BulkMonitoring {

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


function Write-BulkTestJson {

    param(
        [string]$Path,
        $Value
    )

    [System.IO.File]::WriteAllText(
        $Path,
        (ConvertTo-Json -InputObject $Value -Depth 10),
        [System.Text.UTF8Encoding]::new($false)
    )
}


function Initialize-BulkTestProject {

    param(
        [string]$Root
    )

    foreach ($directory in @("config", "state", "logs", "reports")) {
        New-Item `
            -ItemType Directory `
            -Path (Join-Path $Root $directory) `
            -Force |
            Out-Null
    }

    [System.IO.File]::WriteAllText(
        (Join-Path $Root "config\email-sources.json"),
@'
{
  "schemaVersion": 1,
  "sources": [
    {
      "id": "bulk-customer-sync",
      "name": "Bulk CustomerSync",
      "application": "CustomerSync",
      "enabled": true,
      "outlook": {
        "mailbox": {"type": "default"},
        "folders": [["Inbox"]]
      },
      "senderMatch": {
        "mode": "allowlist",
        "addresses": [
          {"email": "bulk-customer-sync@example.test", "enabled": true}
        ]
      }
    },
    {
      "id": "mulesoft",
      "name": "Bulk MuleSoft",
      "application": "MuleSoft",
      "enabled": true,
      "outlook": {
        "mailbox": {"type": "default"},
        "folders": [["Inbox"]]
      },
      "senderMatch": {"mode": "any", "addresses": []}
    }
  ]
}
'@,
        [System.Text.UTF8Encoding]::new($false)
    )
    [System.IO.File]::WriteAllText(
        (Join-Path $Root "config\email-rules.json"),
@'
{
  "schemaVersion": 1,
  "fieldSets": [],
  "emailTypes": [],
  "rules": [
    {
      "id": "bulk-failure",
      "name": "Bulk synthetic failure",
      "type": "classification",
      "classificationGroup": "ordinary",
      "enabled": true,
      "priority": 100,
      "sourceIds": ["bulk-customer-sync"],
      "conditions": {
        "any": [
          {"field": "email.content", "operator": "contains", "value": "Synthetic job failed"}
        ]
      },
      "outcome": "FAILURE",
      "reason": "Synthetic bulk failure matched."
    },
    {
      "id": "bulk-success",
      "name": "Bulk synthetic success",
      "type": "classification",
      "classificationGroup": "ordinary",
      "enabled": true,
      "priority": 100,
      "sourceIds": ["bulk-customer-sync"],
      "conditions": {
        "any": [
          {"field": "email.content", "operator": "contains", "value": "Synthetic job completed"}
        ]
      },
      "outcome": "SUCCESS",
      "reason": "Synthetic bulk success matched."
    }
  ]
}
'@,
        [System.Text.UTF8Encoding]::new($false)
    )
    Write-BulkTestJson `
        -Path (Join-Path $Root "config\templates.json") `
        -Value @{
            templates = @(
                @{
                    id = "TEMPLATE001"
                    enabled = $true
                    subject = "[SYNTHETIC ALERT] {Status} - {JobName}"
                    body = "Classification: {Status}; Failure: {FailureCondition}"
                }
            )
        }
    Write-BulkTestJson `
        -Path (Join-Path $Root "config\failureEmailTracking.json") `
        -Value @{
            exposeSenderEmailAddress = $false
            displayTimeZoneId = "Local"
            pageSize = 25
        }
    Write-BulkTestJson `
        -Path (Join-Path $Root "state\processedEmails.json") `
        -Value @{
            processedEntryIds = @()
            processedIdentifiers = @()
        }
    Write-BulkTestJson `
        -Path (Join-Path $Root "state\notificationHistory.json") `
        -Value @{ notifications = @() }
}


function New-BulkMockEmail {

    param(
        [Parameter(Mandatory = $true)]
        [string]$MessageId,

        [Parameter(Mandatory = $true)]
        [string]$EntryId,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$Body,

        [Parameter(Mandatory = $true)]
        [datetime]$ReceivedTime,

        [string]$Sender = "bulk-customer-sync@example.test",

        [int]$Class = 43,

        [switch]$FailBodyRead
    )

    $accessor = [PSCustomObject]@{ MessageId = $MessageId }
    $accessor |
        Add-Member `
            -MemberType ScriptMethod `
            -Name "GetProperty" `
            -Value {
                param([string]$PropertyTag)
                if (
                    $PropertyTag -ne
                    "http://schemas.microsoft.com/mapi/proptag/0x1035001F"
                ) {
                    throw "Unexpected synthetic MAPI property."
                }
                return $this.MessageId
            }

    $itemState = [hashtable]::Synchronized(@{
        Body = $Body
        BodyReads = 0
        FailBodyRead = [bool]$FailBodyRead
    })
    $item = [PSCustomObject]@{
        Parent = [PSCustomObject]@{ StoreID = "bulk-synthetic-store" }
        EntryID = $EntryId
        PropertyAccessor = $accessor
        SenderName = "Synthetic Bulk Sender"
        SenderEmailAddress = $Sender
        Subject = "Synthetic bulk message $EntryId"
        ReceivedTime = $ReceivedTime
        BodyFormat = 1
    }
    $item |
        Add-Member `
            -MemberType NoteProperty `
            -Name "Class" `
            -Value $Class
    $bodyGetter = {
        $itemState.BodyReads++
        if ($itemState.FailBodyRead) {
            throw "Synthetic body read failure."
        }
        return $itemState.Body
    }.GetNewClosure()
    $item |
        Add-Member `
            -MemberType ScriptProperty `
            -Name "Body" `
            -Value $bodyGetter

    return [PSCustomObject]@{
        Item = $item
        State = $itemState
    }
}


try {
    New-Item -ItemType Directory -Path $testRoot -Force | Out-Null
    Initialize-BulkTestProject -Root $testRoot
    . (Join-Path $projectRoot "scripts\runSingleEmailValidation.ps1")

    $configuration = Get-GeneralMonitoringConfiguration -ProjectRoot $testRoot
    $aiConfiguration = [PSCustomObject]@{ Enabled = $false }
    $items = [BulkMockOutlookItems]::new()
    $syntheticEmails = [System.Collections.Generic.List[object]]::new()
    $baseTime = [datetime]::SpecifyKind(
        (Get-Date).AddDays(-1),
        [System.DateTimeKind]::Unspecified
    )

    for ($index = 1; $index -le 1000; $index++) {
        $body = if ($index -eq 1) {
            "Synthetic job failed."
        }
        else {
            "Synthetic job completed successfully."
        }
        $synthetic = New-BulkMockEmail `
            -MessageId ("<bulk-{0}@example.test>" -f $index) `
            -EntryId ("bulk-entry-{0}" -f $index) `
            -Body $body `
            -ReceivedTime $baseTime.AddSeconds($index)
        $items.Add($synthetic.Item)
        $syntheticEmails.Add($synthetic)
    }
    $inbox = [PSCustomObject]@{
        Items = $items
        StoreID = "bulk-synthetic-store"
    }
    $alertCache = [System.Collections.Generic.Dictionary[string, object]]::new(
        [System.StringComparer]::Ordinal
    )

    $cycle = Invoke-MonitoringCycle `
        -Inbox $inbox `
        -Configuration $configuration `
        -ProjectRoot $testRoot `
        -Limit 17 `
        -CycleTimestamp (Get-Date) `
        -AlertCache $alertCache `
        -AIConfiguration $aiConfiguration `
        6>$null

    Assert-BulkMonitoring `
        -Condition (
            $cycle.ItemsDiscovered -eq 1000 -and
            $cycle.EmailsRetrieved -eq 1000 -and
            $cycle.BatchesRead -eq 59 -and
            $cycle.Eligible -eq 1000 -and
            $cycle.Processed -eq 1000 -and
            $cycle.Success -eq 999 -and
            $cycle.Failure -eq 1 -and
            $cycle.ProcessingErrors -eq 0
        ) `
        -Name "A 1,000-email snapshot is fully paginated and processed across 59 batches"

    Assert-BulkMonitoring `
        -Condition (@(
            $syntheticEmails |
                Where-Object { $_.State.BodyReads -ne 1 }
        ).Count -eq 0) `
        -Name "Each eligible, non-duplicate email body is read exactly once"

    $failureFiles = @(
        Get-ChildItem `
            -LiteralPath (Join-Path $testRoot "reports\failure-emails") `
            -Filter "*.jsonl" `
            -File
    )
    $failureRecords = @(
        foreach ($file in $failureFiles) {
            Get-Content -LiteralPath $file.FullName |
                ForEach-Object { $_ | ConvertFrom-Json -ErrorAction Stop }
        }
    )
    $dashboard = Get-OperationalDashboardData `
        -ProjectRoot $testRoot `
        -Now (Get-Date) `
        -FailureEmailNoDateFilter
    $dashboardFailures = @($dashboard.FailureEmailTracking.Records)
    $state = Get-ProcessedEmailState -ProjectRoot $testRoot
    $incidentFiles = @(
        Get-ChildItem `
            -LiteralPath (Join-Path $testRoot "reports\incidents") `
            -Filter "incident-*.json" `
            -File `
            -Recurse
    )
    Assert-BulkMonitoring `
        -Condition (
            $failureRecords.Count -eq 1 -and
            $failureRecords[0].Application -eq "CustomerSync" -and
            $failureRecords[0].SourceId -eq "bulk-customer-sync" -and
            $failureRecords[0].Classification -eq "FAILURE" -and
            [datetimeoffset]$failureRecords[0].ReceivedTime -eq
                [datetimeoffset]$syntheticEmails[0].Item.ReceivedTime -and
            $dashboardFailures.Count -eq 1 -and
            $dashboardFailures[0].Application -eq "CustomerSync" -and
            $dashboardFailures[0].SourceId -eq "bulk-customer-sync" -and
            $incidentFiles.Count -eq 1 -and
            @($state.processedIdentifiers).Count -eq 1000
        ) `
        -Name "The permanent general failure register, dashboard, incident report, source and received time are preserved"

    $bodyReadCountsBeforeRescan = @(
        $syntheticEmails | ForEach-Object { $_.State.BodyReads }
    )
    $repeatCycle = Invoke-MonitoringCycle `
        -Inbox $inbox `
        -Configuration $configuration `
        -ProjectRoot $testRoot `
        -Limit 13 `
        -CycleTimestamp (Get-Date).AddMinutes(1) `
        -AlertCache $alertCache `
        -AIConfiguration $aiConfiguration `
        6>$null
    $failureRecordsAfterRescan = @(
        foreach ($file in $failureFiles) {
            Get-Content -LiteralPath $file.FullName |
                ForEach-Object { $_ | ConvertFrom-Json -ErrorAction Stop }
        }
    )
    Assert-BulkMonitoring `
        -Condition (
            $repeatCycle.ItemsDiscovered -eq 1000 -and
            $repeatCycle.BatchesRead -eq 77 -and
            $repeatCycle.Processed -eq 0 -and
            $repeatCycle.DuplicatesSkipped -eq 1000 -and
            $failureRecordsAfterRescan.Count -eq 1 -and
            @(
                $syntheticEmails |
                    Where-Object { $_.State.BodyReads -ne $bodyReadCountsBeforeRescan[$syntheticEmails.IndexOf($_)] }
            ).Count -eq 0
        ) `
        -Name "A repeat scan skips all duplicates without rereading bodies or duplicating permanent failures"

    $restartScript = @"
`$ErrorActionPreference = 'Stop'
. '$projectRoot\scripts\runSingleEmailValidation.ps1'
`$state = Get-ProcessedEmailState -ProjectRoot '$testRoot'
`$data = Get-OperationalDashboardData -ProjectRoot '$testRoot' -Now (Get-Date) -FailureEmailNoDateFilter
if (@(`$state.processedIdentifiers).Count -ne 1000 -or @(`$data.FailureEmailTracking.Records).Count -ne 1) {
    throw 'Bulk state or failure dashboard was not available after restart.'
}
[Console]::WriteLine('BULK_RESTART_OK')
"@
    $restartEncoded = [Convert]::ToBase64String(
        [System.Text.Encoding]::Unicode.GetBytes($restartScript)
    )
    $restartOutput = @(
        & powershell.exe `
            -NoProfile `
            -ExecutionPolicy Bypass `
            -EncodedCommand $restartEncoded `
            2>&1
    )
    $restartExitCode = $LASTEXITCODE
    Assert-BulkMonitoring `
        -Condition (
            $restartExitCode -eq 0 -and
            ($restartOutput -join "`n").Contains("BULK_RESTART_OK")
        ) `
        -Name "The complete processed state and general failure dashboard survive a fresh PowerShell process"

    New-Item -ItemType Directory -Path $errorTestRoot -Force | Out-Null
    Initialize-BulkTestProject -Root $errorTestRoot
    $errorConfiguration = Get-GeneralMonitoringConfiguration `
        -ProjectRoot $errorTestRoot
    $errorItems = [BulkMockOutlookItems]::new()
    $errorEmailStates = [System.Collections.Generic.List[object]]::new()
    foreach ($definition in @(
            @{ Id = "good-before"; Body = "Synthetic job completed successfully."; Kind = "mail" },
            @{ Id = "non-mail"; Body = ""; Kind = "non-mail" },
            @{ Id = "metadata-error"; Body = ""; Kind = "metadata-error" },
            @{ Id = "body-error"; Body = "Synthetic job completed successfully."; Kind = "body-error" },
            @{ Id = "good-after-one"; Body = "Synthetic job completed successfully."; Kind = "mail" },
            @{ Id = "good-after-two"; Body = "Synthetic job completed successfully."; Kind = "mail" }
        )) {
        $parameters = @{
            MessageId = ("<{0}@example.test>" -f $definition.Id)
            EntryId = $definition.Id
            Body = $definition.Body
            ReceivedTime = $baseTime.AddMinutes($errorItems.Count + 1)
        }
        if ($definition.Kind -eq "non-mail") {
            $parameters.Class = 26
        }
        elseif ($definition.Kind -eq "body-error") {
            $parameters.FailBodyRead = $true
        }
        $synthetic = New-BulkMockEmail @parameters
        $errorItems.Add($synthetic.Item)
        $errorEmailStates.Add($synthetic)
    }
    $errorItems.ThrowAtIndex = 3
    $errorCycle = Invoke-MonitoringCycle `
        -Inbox ([PSCustomObject]@{
            Items = $errorItems
            StoreID = "bulk-error-store"
        }) `
        -Configuration $errorConfiguration `
        -ProjectRoot $errorTestRoot `
        -Limit 2 `
        -CycleTimestamp (Get-Date) `
        -AlertCache ([System.Collections.Generic.Dictionary[string, object]]::new(
            [System.StringComparer]::Ordinal
        )) `
        -AIConfiguration $aiConfiguration `
        6>$null

    Assert-BulkMonitoring `
        -Condition (
            $errorCycle.ItemsDiscovered -eq 6 -and
            $errorCycle.BatchesRead -eq 3 -and
            $errorCycle.EmailsRetrieved -eq 4 -and
            $errorCycle.Eligible -eq 4 -and
            $errorCycle.Processed -eq 3 -and
            $errorCycle.NonMailItemsSkipped -eq 1 -and
            $errorCycle.ProcessingErrors -eq 2 -and
            $errorEmailStates[4].State.BodyReads -eq 1 -and
            $errorEmailStates[5].State.BodyReads -eq 1
        ) `
        -Name "Metadata and body failures are counted while later eligible emails continue processing"

    $scanTestRoot = Join-Path $testRoot "general-dashboard-scan"
    Initialize-BulkTestProject -Root $scanTestRoot
    Copy-Item `
        -LiteralPath (Join-Path $projectRoot "config\muleSoftEmailEvaluation.json") `
        -Destination (Join-Path $scanTestRoot "config\muleSoftEmailEvaluation.json")
    $scanNow = [datetimeoffset]::UtcNow
    $scanItems = [BulkMockOutlookItems]::new()
    $scanEmailFixtures = [System.Collections.Generic.List[object]]::new()
    for ($index = 1; $index -le 8; $index++) {
        $fixture = New-BulkMockEmail `
            -MessageId ("<dashboard-failure-{0}@example.test>" -f $index) `
            -EntryId ("dashboard-failure-{0}" -f $index) `
            -Body "Synthetic job failed." `
            -ReceivedTime $scanNow.UtcDateTime.AddHours(-$index)
        $scanItems.Add($fixture.Item)
        $scanEmailFixtures.Add($fixture)
    }
    $successFixture = New-BulkMockEmail `
        -MessageId "<dashboard-success@example.test>" `
        -EntryId "dashboard-success" `
        -Body "Synthetic job completed successfully." `
        -ReceivedTime $scanNow.UtcDateTime.AddHours(-10)
    $unknownFixture = New-BulkMockEmail `
        -MessageId "<dashboard-unknown@example.test>" `
        -EntryId "dashboard-unknown" `
        -Body "No configured condition is present." `
        -ReceivedTime $scanNow.UtcDateTime.AddHours(-11)
    $oldFixture = New-BulkMockEmail `
        -MessageId "<dashboard-old@example.test>" `
        -EntryId "dashboard-old" `
        -Body "Synthetic job failed." `
        -ReceivedTime $scanNow.AddDays(-7).AddSeconds(-1).UtcDateTime
    $futureFixture = New-BulkMockEmail `
        -MessageId "<dashboard-future@example.test>" `
        -EntryId "dashboard-future" `
        -Body "Synthetic job failed." `
        -ReceivedTime $scanNow.AddDays(1).UtcDateTime
    $muleSoftFixture = New-BulkMockEmail `
        -MessageId "<dashboard-mulesoft@example.test>" `
        -EntryId "dashboard-mulesoft" `
        -Body "Error Code: 400`nError Message: Synthetic MuleSoft failure" `
        -ReceivedTime $scanNow.UtcDateTime.AddHours(-12) `
        -Sender "mulesoft-synthetic@example.test"
    $muleSoftFixture.Item.Subject =
        "[TEST] MuleSoft Application Alert - Synthetic"
    foreach ($fixture in @(
            $successFixture,
            $unknownFixture,
            $oldFixture,
            $futureFixture,
            $muleSoftFixture
        )) {
        $scanItems.Add($fixture.Item)
        $scanEmailFixtures.Add($fixture)
    }
    $scanInbox = [PSCustomObject]@{
        Items = $scanItems
        StoreID = "dashboard-scan-store"
    }
    $script:bulkScanConnection = [PSCustomObject]@{
        Inbox = $scanInbox
        Namespace = [PSCustomObject]@{ Synthetic = $true }
    }
    $script:bulkScanConnectorUnavailable = $false
    function Connect-Outlook {
        if ($script:bulkScanConnectorUnavailable) {
            throw [System.IO.IOException]::new(
                "Synthetic Outlook connection is unavailable."
            )
        }
        return $script:bulkScanConnection
    }

    $initialScan = Invoke-GeneralFailureDashboardInboxScan `
        -ProjectRoot $scanTestRoot `
        -Now $scanNow `
        -BatchSize 3
    $initialDashboard = Write-GeneralFailureHtmlReport `
        -ProjectRoot $scanTestRoot `
        -Now $scanNow
    $initialRecords = @(
        Get-GeneralFailureDashboardRecords `
            -ProjectRoot $scanTestRoot `
            -Now $scanNow
    )
    $failureRegister = Get-FailureEmailTrackingPage `
        -ProjectRoot $scanTestRoot `
        -NoDateFilter `
        -AllMatching
    Assert-BulkMonitoring `
        -Condition (
            $initialScan.Status -eq "Succeeded" -and
            $initialScan.Processed -eq 10 -and
            $initialScan.Failures -eq 9 -and
            $initialScan.MuleSoftFailures -eq 1 -and
            $initialScan.OutOfWindowSkipped -eq 2 -and
            $initialRecords.Count -eq 9 -and
            @($initialRecords | Where-Object Source -eq "MuleSoft").Count -eq 1 -and
            $failureRegister.TotalRecords -eq 8 -and
            $initialDashboard.RecordCount -eq 9 -and
            $oldFixture.State.BodyReads -eq 0 -and
            $futureFixture.State.BodyReads -eq 0 -and
            $muleSoftFixture.State.BodyReads -eq 1 -and
            $initialDashboard.ReportPath -and
            (Get-Content -LiteralPath $initialDashboard.ReportPath -Raw).Contains(
                "<strong>9</strong><br>Total Failures"
            )
        ) `
        -Name "Dashboard scan unifies CustomerSync and MuleSoft failures while filtering by ReceivedTime across batches"

    $reviewedFailure = $initialRecords[0]
    $scanReviewState = Get-GeneralFailureReviewState -ProjectRoot $scanTestRoot
    $reviewTimestamp = $scanNow.AddMinutes(1)
    $reviewedScanFailure = Set-GeneralFailureIncidentReviewed `
        -ProjectRoot $scanTestRoot `
        -IncidentReference $reviewedFailure.IncidentId `
        -Fingerprint $reviewedFailure.Fingerprint `
        -ActionToken $scanReviewState.ActionToken `
        -ReviewerName "Inbox Scan Reviewer" `
        -Now $reviewTimestamp
    $muleSoftFailure = @(
        $initialRecords | Where-Object Source -eq "MuleSoft"
    )[0]
    $muleSoftReviewState = Read-MuleSoftFailureDashboardState `
        -ProjectRoot $scanTestRoot
    $muleSoftReview = Set-MuleSoftFailureReviewed `
        -ProjectRoot $scanTestRoot `
        -Fingerprint $muleSoftFailure.Fingerprint `
        -ActionToken $muleSoftReviewState.ActionToken `
        -ReviewerName "MuleSoft Scan Reviewer" `
        -Now $reviewTimestamp
    $muleSoftIdentifier = Get-EmailProcessingIdentifier -Email (
        [PSCustomObject]@{
            InternetMessageId = $muleSoftFixture.Item.PropertyAccessor.MessageId
            StoreID = "bulk-synthetic-store"
            EntryID = $muleSoftFixture.Item.EntryID
        }
    )
    $muleSoftDuplicateEmail = [PSCustomObject]@{
        InternetMessageId = $muleSoftFixture.Item.PropertyAccessor.MessageId
        StoreID = "bulk-synthetic-store"
        EntryID = $muleSoftFixture.Item.EntryID
        SenderName = "Synthetic MuleSoft Sender"
        SenderEmailAddress = "mulesoft-synthetic@example.test"
        Subject = $muleSoftFixture.Item.Subject
        ReceivedTime = $muleSoftFixture.Item.ReceivedTime
        Application = "MuleSoft"
        SourceId = "mulesoft"
        ProcessedAt = $scanNow
    }
    $muleSoftDuplicateClassification = [PSCustomObject]@{
        Status = "FAILURE"
        Reason = "Synthetic duplicate projection"
        ErrorCode = "400"
        ErrorCategory = "Client Error"
        ErrorMessage = "Synthetic duplicate projection"
        ErrorDescription = ""
        MatchedFailures = @("Synthetic duplicate projection")
    }
    Add-FailureEmailRecord `
        -Email $muleSoftDuplicateEmail `
        -Classification $muleSoftDuplicateClassification `
        -NotificationStatus "Unavailable" `
        -IncidentId (Get-IncidentReference -IncidentIdentifier $muleSoftIdentifier) `
        -ProjectRoot $scanTestRoot |
        Out-Null
    $unknownFixture.State.Body = "Synthetic job failed."
    $bodyReadCountsBeforeRescan = @(
        $scanEmailFixtures | ForEach-Object { $_.State.BodyReads }
    )
    $duplicateScan = Invoke-GeneralFailureDashboardInboxScan `
        -ProjectRoot $scanTestRoot `
        -Now $scanNow.AddMinutes(2) `
        -BatchSize 4
    $rescanRecords = @(
        Get-GeneralFailureDashboardRecords `
            -ProjectRoot $scanTestRoot `
            -Now $scanNow.AddMinutes(2)
    )
    $rescanReview = @(
        (Get-GeneralFailureReviewState -ProjectRoot $scanTestRoot).Records |
            Where-Object IncidentReference -eq $reviewedFailure.IncidentId
    )[0]
    Assert-BulkMonitoring `
        -Condition (
            $reviewedScanFailure.Changed -and
            $duplicateScan.Status -eq "Succeeded" -and
            $duplicateScan.DuplicatesSkipped -eq 10 -and
            $duplicateScan.Failures -eq 1 -and
            $rescanRecords.Count -eq 9 -and
            $muleSoftReview.Changed -and
            @($rescanRecords | Where-Object Source -eq "MuleSoft").Count -eq 1 -and
            @($rescanRecords | Where-Object Source -eq "MuleSoft")[0].HumanReviewStatus -eq "Reviewed" -and
            @($rescanRecords | Where-Object Source -eq "MuleSoft")[0].Reviewer -eq "MuleSoft Scan Reviewer" -and
            $unknownFixture.State.BodyReads -eq 1 -and
            $rescanReview.ReviewStatus -eq "Reviewed" -and
            $rescanReview.ReviewerName -eq "Inbox Scan Reviewer" -and
            $rescanReview.ReviewedAt -eq $reviewTimestamp.ToString("o") -and
            @(
                $scanEmailFixtures |
                    Where-Object {
                        $_.Item.EntryID -ne "dashboard-mulesoft" -and
                        $_.State.BodyReads -ne
                            $bodyReadCountsBeforeRescan[
                                $scanEmailFixtures.IndexOf($_)
                            ]
                    }
            ).Count -eq 0
        ) `
        -Name "Duplicate dashboard scans add no records, reread no bodies, and preserve manual review"

    $bodyFailureFixture = New-BulkMockEmail `
        -MessageId "<dashboard-body-error@example.test>" `
        -EntryId "dashboard-body-error" `
        -Body "Synthetic job failed." `
        -ReceivedTime $scanNow.AddMinutes(4).UtcDateTime `
        -FailBodyRead
    $newFailureFixture = New-BulkMockEmail `
        -MessageId "<dashboard-new-failure@example.test>" `
        -EntryId "dashboard-new-failure" `
        -Body "Synthetic job failed." `
        -ReceivedTime $scanNow.AddMinutes(5).UtcDateTime
    $scanItems.Add($bodyFailureFixture.Item)
    $scanItems.Add($newFailureFixture.Item)
    $previousSuccessfulScan = $duplicateScan.LastSuccessfulScanAt
    $partialFailureScan = Invoke-GeneralFailureDashboardInboxScan `
        -ProjectRoot $scanTestRoot `
        -Now $scanNow.AddMinutes(6) `
        -BatchSize 3
    $partialFailureDashboard = Write-GeneralFailureHtmlReport `
        -ProjectRoot $scanTestRoot `
        -Now $scanNow.AddMinutes(6)
    $recordsAfterBodyFailure = Get-FailureEmailTrackingPage `
        -ProjectRoot $scanTestRoot `
        -NoDateFilter `
        -AllMatching
    $reviewAfterBodyFailure = @(
        (Get-GeneralFailureReviewState -ProjectRoot $scanTestRoot).Records |
            Where-Object IncidentReference -eq $reviewedFailure.IncidentId
    )[0]
    Assert-BulkMonitoring `
        -Condition (
            $partialFailureScan.Status -eq "Failed" -and
            $partialFailureScan.ProcessingErrors -eq 1 -and
            $partialFailureScan.LastSuccessfulScanAt -eq $previousSuccessfulScan -and
            $partialFailureScan.LastError.Contains("1 processing error") -and
            $bodyFailureFixture.State.BodyReads -eq 1 -and
            $newFailureFixture.State.BodyReads -eq 1 -and
            $recordsAfterBodyFailure.TotalRecords -eq 10 -and
            $reviewAfterBodyFailure.ReviewStatus -eq "Reviewed" -and
            (Get-Content -LiteralPath $partialFailureDashboard.ReportPath -Raw).Contains(
                "Scan error:"
            )
        ) `
        -Name "Body-read failure preserves existing records and reviews while later messages continue and the dashboard reports the error"

    $bodyFailureFixture.State.FailBodyRead = $false
    $bodyFailureFixture.State.Body = "Synthetic job completed successfully."
    $recoveredScan = Invoke-GeneralFailureDashboardInboxScan `
        -ProjectRoot $scanTestRoot `
        -Now $scanNow.AddMinutes(7) `
        -BatchSize 5
    Assert-BulkMonitoring `
        -Condition (
            $recoveredScan.Status -eq "Succeeded" -and
            [string]::IsNullOrWhiteSpace($recoveredScan.LastError) -and
            $recoveredScan.LastSuccessfulScanAt -eq
                $scanNow.AddMinutes(7).ToUniversalTime().ToString("o")
        ) `
        -Name "A later successful scan clears the displayed error and advances the successful-scan timestamp"

    $script:bulkScanConnectorUnavailable = $true
    $unavailableScan = Invoke-GeneralFailureDashboardInboxScan `
        -ProjectRoot $scanTestRoot `
        -Now $scanNow.AddMinutes(8) `
        -BatchSize 5
    $registerAfterUnavailable = Get-FailureEmailTrackingPage `
        -ProjectRoot $scanTestRoot `
        -NoDateFilter `
        -AllMatching
    Assert-BulkMonitoring `
        -Condition (
            $unavailableScan.Status -eq "Failed" -and
            $unavailableScan.LastSuccessfulScanAt -eq
                $recoveredScan.LastSuccessfulScanAt -and
            -not [string]::IsNullOrWhiteSpace($unavailableScan.LastError) -and
            $registerAfterUnavailable.TotalRecords -eq 10
        ) `
        -Name "Outlook-unavailable scan reports failure without changing the last successful time or persisted failures"

    Write-Host "`nBulk monitoring synthetic tests passed: $script:passed"
}
finally {
    foreach ($path in @($testRoot, $errorTestRoot)) {
        if (Test-Path -LiteralPath $path) {
            Remove-Item -LiteralPath $path -Recurse -Force
        }
    }
}
