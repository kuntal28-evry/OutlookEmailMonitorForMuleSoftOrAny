$ErrorActionPreference = "Stop"
$projectRoot = Split-Path -Parent $PSScriptRoot
$testRoot = Join-Path ([System.IO.Path]::GetTempPath()) (
    "OutlookEmailMonitor-PersistentSingleEmailTest-" +
    [guid]::NewGuid().ToString("N")
)
$script:passed = 0


function Assert-PersistentEmailTest {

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


function Write-PersistentEmailTestJson {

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


function New-PersistentEmailTestItem {

    param(
        [string]$MessageId = "<persistent-single@example.test>",
        [string]$EntryId = "persistent-entry",
        [int]$Class = 43,
        [string]$Body = "Job execution failed. SECRET_BODY_MUST_NOT_BE_STORED",
        [int]$MessageIdChangesAfterRead = [int]::MaxValue
    )

    $accessor = [PSCustomObject]@{
        MessageId = $MessageId
        ChangedMessageId = "<changed-before-body@example.test>"
        Reads = 0
        MessageIdChangesAfterRead = $MessageIdChangesAfterRead
    }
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
                $this.Reads++
                if ($this.Reads -gt $this.MessageIdChangesAfterRead) {
                    return $this.ChangedMessageId
                }
                return $this.MessageId
            }

    $bodyState = [hashtable]::Synchronized(@{
        Reads = 0
        Value = $Body
    })
    $item = [PSCustomObject]@{
        Class = $Class
        Parent = [PSCustomObject]@{ StoreID = "persistent-test-store" }
        EntryID = $EntryId
        PropertyAccessor = $accessor
        SenderName = "Synthetic Persistent Sender"
        SenderEmailAddress = "persistent@example.test"
        Subject = "Synthetic CustomerSync failure"
        ReceivedTime = (Get-Date).AddMinutes(-2)
        BodyFormat = 1
    }
    $bodyGetter = {
        $bodyState.Reads++
        return $bodyState.Value
    }.GetNewClosure()
    $item |
        Add-Member `
            -MemberType ScriptProperty `
            -Name "Body" `
            -Value $bodyGetter

    return [PSCustomObject]@{
        Item = $item
        BodyState = $bodyState
        PropertyAccessor = $accessor
    }
}


function New-PersistentEmailTestNamespace {

    param(
        [object[]]$Items,
        [string]$StoreID = "persistent-test-store"
    )

    $collection = [PSCustomObject]@{
        Values = @($Items)
        Count = @($Items).Count
    }
    $collection |
        Add-Member `
            -MemberType ScriptMethod `
            -Name "Sort" `
            -Value {
                param([string]$Property, [bool]$Descending)
            }
    $collection |
        Add-Member `
            -MemberType ScriptMethod `
            -Name "Item" `
            -Value {
                param([int]$Index)
                if ($Index -lt 1 -or $Index -gt $this.Count) {
                    throw "Synthetic Inbox item index is out of range."
                }
                return $this.Values[$Index - 1]
            }

    $inbox = [PSCustomObject]@{
        Items = $collection
        StoreID = $StoreID
    }
    $namespace = [PSCustomObject]@{ Inbox = $inbox }
    $namespace |
        Add-Member `
            -MemberType ScriptMethod `
            -Name "GetDefaultFolder" `
            -Value {
                param([int]$FolderType)
                if ($FolderType -ne 6) {
                    throw "Only the synthetic default Inbox is available."
                }
                return $this.Inbox
            }

    return $namespace
}


function Invoke-PersistentEmailTest {

    param(
        [object[]]$Items,
        [object[]]$AdditionalInboxItems = @(),
        [string]$Fingerprint,
        [string]$Root,
        [switch]$Reevaluate,
        [string]$ReevaluationReason = "",
        $Configuration,
        $AIConfiguration,
        $PatternConfiguration
    )

    $inboxItems = @($Items) + @($AdditionalInboxItems)
    $namespace = New-PersistentEmailTestNamespace -Items $inboxItems
    Invoke-PersistentSingleEmailProcessing `
        -Outlook ([PSCustomObject]@{ Mocked = $true }) `
        -Namespace $namespace `
        -Inbox $namespace.Inbox `
        -TargetIdentifierSha256 $Fingerprint `
        -ProjectRoot $Root `
        -Configuration $Configuration `
        -AIConfiguration $AIConfiguration `
        -PatternConfiguration $PatternConfiguration `
        -Reevaluate:$Reevaluate `
        -ReevaluationReason $ReevaluationReason
}


function New-PersistentEmailTestDeferredRead {

    param(
        $Item,
        [string]$Fingerprint
    )

    $adapter = New-PersistentSelectedEmailAdapter `
        -Item $Item `
        -StoreID "persistent-test-store" `
        -TargetIdentifierSha256 $Fingerprint
    $context = New-OutlookEmailBatchContext -Inbox $adapter
    $batch = Get-OutlookEmailBatch `
        -Context $context `
        -Offset 0 `
        -Limit 1 `
        -MetadataOnly

    return [PSCustomObject]@{
        Adapter = $adapter
        Email = $batch.Emails[0]
    }
}


try {
    New-Item -ItemType Directory -Path $testRoot -Force | Out-Null
    foreach ($directory in @("config", "state")) {
        New-Item `
            -ItemType Directory `
            -Path (Join-Path $testRoot $directory) `
            -Force |
            Out-Null
    }

    [System.IO.File]::WriteAllText(
        (Join-Path $testRoot "config\email-sources.json"),
        @'
{
  "schemaVersion": 1,
  "sources": [
    {
      "id": "persistent-test",
      "name": "Persistent Test",
      "application": "CustomerSync",
      "enabled": true,
      "outlook": {
        "mailbox": {"type": "default"},
        "folders": [["Inbox"]]
      },
      "senderMatch": {
        "mode": "allowlist",
        "addresses": [
          {"email": "persistent@example.test", "enabled": true}
        ]
      }
    }
  ]
}
'@,
        [System.Text.UTF8Encoding]::new($false)
    )
    [System.IO.File]::WriteAllText(
        (Join-Path $testRoot "config\email-rules.json"),
        @'
{
  "schemaVersion": 1,
  "fieldSets": [],
  "emailTypes": [],
  "rules": [
    {
      "id": "persistent-test-failure",
      "name": "Persistent test failure",
      "type": "classification",
      "classificationGroup": "ordinary",
      "enabled": true,
      "priority": 100,
      "sourceIds": ["persistent-test"],
      "conditions": {
        "any": [
          {
            "field": "email.content",
            "operator": "containsIgnoringNegation",
            "value": "Job execution failed"
          }
        ]
      },
      "outcome": "FAILURE",
      "reason": "Synthetic persistent failure matched."
    },
    {
      "id": "persistent-test-success",
      "name": "Persistent test success",
      "type": "classification",
      "classificationGroup": "ordinary",
      "enabled": true,
      "priority": 100,
      "sourceIds": ["persistent-test"],
      "conditions": {
        "any": [
          {
            "field": "email.content",
            "operator": "containsIgnoringNegation",
            "value": "Job execution succeeded"
          }
        ]
      },
      "outcome": "SUCCESS",
      "reason": "Synthetic persistent success matched."
    }
  ]
}
'@,
        [System.Text.UTF8Encoding]::new($false)
    )
    Write-PersistentEmailTestJson `
        -Path (Join-Path $testRoot "config\templates.json") `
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
    Write-PersistentEmailTestJson `
        -Path (Join-Path $testRoot "config\failureEmailTracking.json") `
        -Value @{
            exposeSenderEmailAddress = $false
            displayTimeZoneId = "Local"
            pageSize = 25
        }
    Write-PersistentEmailTestJson `
        -Path (Join-Path $testRoot "config\ai.json") `
        -Value @{
            enabled = $false
            model = "disabled-for-persistent-test"
            timeoutSeconds = 1
        }
    Write-PersistentEmailTestJson `
        -Path (Join-Path $testRoot "config\failurePatterns.json") `
        -Value @{
            enabled = $false
            windowDays = 30
            minimumOccurrences = 2
            similarityThreshold = 0.6
        }
    Write-PersistentEmailTestJson `
        -Path (Join-Path $testRoot "state\processedEmails.json") `
        -Value @{
            processedEntryIds = @("preserved-legacy-entry")
            processedIdentifiers = @(
                "InternetMessageId:<preserved-synthetic@example.test>"
            )
        }
    Write-PersistentEmailTestJson `
        -Path (Join-Path $testRoot "state\notificationHistory.json") `
        -Value @{ notifications = @() }

    . (Join-Path $projectRoot "scripts\runSingleEmailValidation.ps1")
    . (Join-Path $projectRoot "src\engine\persistentSingleEmail.ps1")

    $script:mockConnectOutlookCalls = 0
    $script:mockOutlookConnection = [PSCustomObject]@{
        Outlook = [PSCustomObject]@{ Mocked = $true }
        Namespace = [PSCustomObject]@{ Mocked = $true }
        Inbox = (New-PersistentEmailTestNamespace -Items @()).Inbox
    }
    function Connect-Outlook {
        $script:mockConnectOutlookCalls++
        return $script:mockOutlookConnection
    }
    $persistentConnection = Connect-PersistentRunningOutlook
    Assert-PersistentEmailTest `
        -Condition (
            $script:mockConnectOutlookCalls -eq 1 -and
            [object]::ReferenceEquals(
                $persistentConnection,
                $script:mockOutlookConnection
            )
        ) `
        -Name "Persistent processing reuses the established Classic Outlook connector"

    $configuration = Get-GeneralMonitoringConfiguration -ProjectRoot $testRoot
    $aiConfiguration = Get-AIConfiguration -ProjectRoot $testRoot
    $patternConfiguration = Get-FailurePatternConfiguration -ProjectRoot $testRoot
    Get-FailureEmailTrackingConfiguration -ProjectRoot $testRoot | Out-Null
    Get-FailureAlertTemplateConfiguration -ProjectRoot $testRoot | Out-Null

    $deferredReadItem = New-PersistentEmailTestItem
    $deferredReadFingerprint = (
        Get-SingleEmailItemMetadata `
            -Item $deferredReadItem.Item `
            -StoreID "persistent-test-store"
    ).Fingerprint
    $deferredRead = New-PersistentEmailTestDeferredRead `
        -Item $deferredReadItem.Item `
        -Fingerprint $deferredReadFingerprint
    $retainedBodyState = $deferredReadItem.BodyState
    $deferredReadItem = $null
    [GC]::Collect()
    $deferredBody = Get-OutlookEmailBody -Email $deferredRead.Email
    Assert-PersistentEmailTest `
        -Condition (
            $deferredBody -like "Job execution failed*" -and
            $retainedBodyState.Reads -eq 1
        ) `
        -Name "Deferred body getter retains its item closure after adapter creation"

    $mismatchedReadItem = New-PersistentEmailTestItem `
        -MessageIdChangesAfterRead 2
    $mismatchedReadFingerprint = (
        Get-SingleEmailItemMetadata `
            -Item $mismatchedReadItem.Item `
            -StoreID "persistent-test-store"
    ).Fingerprint
    $mismatchedDeferredRead = New-PersistentEmailTestDeferredRead `
        -Item $mismatchedReadItem.Item `
        -Fingerprint $mismatchedReadFingerprint
    $mismatchBodyError = $null
    try {
        Get-OutlookEmailBody -Email $mismatchedDeferredRead.Email | Out-Null
    }
    catch {
        $mismatchBodyError = $_.Exception
    }
    $mismatchDiagnostic = Get-SafeErrorDiagnostic `
        -Exception $mismatchBodyError
    Assert-PersistentEmailTest `
        -Condition (
            $mismatchedReadItem.BodyState.Reads -eq 0 -and
            $mismatchBodyError.InnerException -is [System.IO.InvalidDataException] -and
            $mismatchDiagnostic -match "Fingerprint verification" -and
            $mismatchDiagnostic -match "InvalidDataException" -and
            $mismatchDiagnostic -notmatch "Synthetic CustomerSync failure"
        ) `
        -Name "Fingerprint mismatch is reported distinctly and stops before body access"

    $disconnectedDiagnosticState = [hashtable]::Synchronized(@{
        Stage = "Outlook Body property access"
    })
    $disconnectedProxy = [PSCustomObject]@{
        BodyReadDiagnosticState = $disconnectedDiagnosticState
        DeferredBodyGetter = {
            throw [System.ObjectDisposedException]::new(
                "SyntheticOutlookItem"
            )
        }
        DeferredBodyFormatGetter = { 1 }
    }
    $disconnectedEmail = [PSCustomObject]@{
        Body = $null
        BodyFormat = $null
        OutlookItem = $disconnectedProxy
    }
    $disconnectedBodyError = $null
    try {
        Get-OutlookEmailBody -Email $disconnectedEmail | Out-Null
    }
    catch {
        $disconnectedBodyError = $_.Exception
    }
    $disconnectedDiagnostic = Get-SafeErrorDiagnostic `
        -Exception $disconnectedBodyError
    Assert-PersistentEmailTest `
        -Condition (
            $disconnectedDiagnostic -match "Outlook Body property access" -and
            $disconnectedDiagnostic -match "ObjectDisposedException"
        ) `
        -Name "Disconnected item errors preserve their actual type in safe diagnostics"

    $comDiagnosticState = [hashtable]::Synchronized(@{
        Stage = "Outlook Body property access"
    })
    $comProxy = [PSCustomObject]@{
        BodyReadDiagnosticState = $comDiagnosticState
        DeferredBodyGetter = {
            throw [System.Runtime.InteropServices.COMException]::new(
                "BODY_CONTENT_SECRET",
                -2147467259
            )
        }
        DeferredBodyFormatGetter = { 1 }
    }
    $comEmail = [PSCustomObject]@{
        Body = $null
        BodyFormat = $null
        OutlookItem = $comProxy
    }
    $comBodyError = $null
    try {
        Get-OutlookEmailBody -Email $comEmail | Out-Null
    }
    catch {
        $comBodyError = $_.Exception
    }
    $comDiagnostic = Get-SafeErrorDiagnostic -Exception $comBodyError
    Assert-PersistentEmailTest `
        -Condition (
            $comDiagnostic -match "COMException" -and
            $comDiagnostic -match "HRESULT=0x80004005" -and
            $comDiagnostic -notmatch "BODY_CONTENT_SECRET"
        ) `
        -Name "COM body-property errors expose type and HRESULT without exception text"

    $emptyInboxRejected = $false
    try {
        Invoke-PersistentEmailTest `
            -Items @() `
            -Fingerprint ("0" * 64) `
            -Root $testRoot `
            -Configuration $configuration `
            -AIConfiguration $aiConfiguration `
            -PatternConfiguration $patternConfiguration |
            Out-Null
    }
    catch [System.IO.InvalidDataException] {
        $emptyInboxRejected = $true
    }
    Assert-PersistentEmailTest `
        -Condition $emptyInboxRejected `
        -Name "An empty Inbox produces no target and is rejected before processing"

    $nonMail = New-PersistentEmailTestItem -Class 26
    $nonMailRejected = $false
    try {
        Invoke-PersistentEmailTest `
            -Items @($nonMail.Item) `
            -Fingerprint ("0" * 64) `
            -Root $testRoot `
            -Configuration $configuration `
            -AIConfiguration $aiConfiguration `
            -PatternConfiguration $patternConfiguration |
            Out-Null
    }
    catch [System.IO.InvalidDataException] {
        $nonMailRejected = $true
    }
    Assert-PersistentEmailTest `
        -Condition (
            $nonMailRejected -and
            $nonMail.BodyState.Reads -eq 0
        ) `
        -Name "Non-MailItems are ignored during metadata matching and never have their body read"

    $wrongInboxCandidate = New-PersistentEmailTestItem `
        -MessageId "<persistent-wrong-inbox@example.test>"
    $intendedInboxCandidate = New-PersistentEmailTestItem `
        -MessageId "<persistent-intended-inbox@example.test>"
    $intendedInboxFingerprint = (
        Get-SingleEmailItemMetadata `
            -Item $intendedInboxCandidate.Item `
            -StoreID "persistent-test-store"
    ).Fingerprint
    $matchingInbox = New-PersistentEmailTestNamespace -Items @(
        $wrongInboxCandidate.Item,
        $intendedInboxCandidate.Item
    )
    $resolvedInboxTarget = Get-PersistentInboxTarget `
        -Inbox $matchingInbox.Inbox `
        -TargetIdentifierSha256 $intendedInboxFingerprint
    Assert-PersistentEmailTest `
        -Condition (
            [object]::ReferenceEquals(
                $resolvedInboxTarget.Item,
                $intendedInboxCandidate.Item
            ) -and
            $wrongInboxCandidate.BodyState.Reads -eq 0 -and
            $intendedInboxCandidate.BodyState.Reads -eq 0
        ) `
        -Name "Inbox fingerprint matching finds the exact target without reading candidate bodies"

    $duplicateInboxFirst = New-PersistentEmailTestItem `
        -MessageId "<persistent-duplicate-inbox@example.test>" `
        -EntryId "persistent-duplicate-first"
    $duplicateInboxSecond = New-PersistentEmailTestItem `
        -MessageId "<persistent-duplicate-inbox@example.test>" `
        -EntryId "persistent-duplicate-second"
    $duplicateInboxFingerprint = (
        Get-SingleEmailItemMetadata `
            -Item $duplicateInboxFirst.Item `
            -StoreID "persistent-test-store"
    ).Fingerprint
    $duplicateInbox = New-PersistentEmailTestNamespace -Items @(
        $duplicateInboxFirst.Item,
        $duplicateInboxSecond.Item
    )
    $duplicateInboxRejected = $false
    try {
        Get-PersistentInboxTarget `
            -Inbox $duplicateInbox.Inbox `
            -TargetIdentifierSha256 $duplicateInboxFingerprint |
            Out-Null
    }
    catch [System.IO.InvalidDataException] {
        $duplicateInboxRejected = $true
    }
    Assert-PersistentEmailTest `
        -Condition (
            $duplicateInboxRejected -and
            $duplicateInboxFirst.BodyState.Reads -eq 0 -and
            $duplicateInboxSecond.BodyState.Reads -eq 0
        ) `
        -Name "Duplicate Inbox fingerprints are rejected without reading either body"

    $missingInboxOne = New-PersistentEmailTestItem `
        -MessageId "<persistent-missing-inbox-one@example.test>"
    $missingInboxTwo = New-PersistentEmailTestItem `
        -MessageId "<persistent-missing-inbox-two@example.test>"
    $missingInbox = New-PersistentEmailTestNamespace -Items @(
        $missingInboxOne.Item,
        $missingInboxTwo.Item
    )
    $missingFingerprintRejected = $false
    try {
        Get-PersistentInboxTarget `
            -Inbox $missingInbox.Inbox `
            -TargetIdentifierSha256 ("0" * 64) |
            Out-Null
    }
    catch [System.IO.InvalidDataException] {
        $missingFingerprintRejected = $true
    }
    Assert-PersistentEmailTest `
        -Condition (
            $missingFingerprintRejected -and
            $missingInboxOne.BodyState.Reads -eq 0 -and
            $missingInboxTwo.BodyState.Reads -eq 0
        ) `
        -Name "Missing Inbox fingerprints are rejected without reading any body"

    $mismatch = New-PersistentEmailTestItem
    $secondMismatch = New-PersistentEmailTestItem `
        -MessageId "<persistent-second-mismatch@example.test>" `
        -EntryId "persistent-second-mismatch-entry"
    $mismatchStatePath = Join-Path $testRoot "state\processedEmails.json"
    $mismatchStateHashBefore = (
        Get-FileHash -LiteralPath $mismatchStatePath -Algorithm SHA256
    ).Hash
    $mismatchProjectSnapshotBefore = @{}
    foreach ($file in Get-ChildItem -LiteralPath $testRoot -File -Recurse) {
        $relativePath = $file.FullName.Substring($testRoot.Length).TrimStart('\')
        $mismatchProjectSnapshotBefore[$relativePath] = (
            Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256
        ).Hash
    }
    $mismatchRejected = $false
    try {
        Invoke-PersistentEmailTest `
            -Items @($mismatch.Item) `
            -AdditionalInboxItems @($secondMismatch.Item) `
            -Fingerprint ("0" * 64) `
            -Root $testRoot `
            -Configuration $configuration `
            -AIConfiguration $aiConfiguration `
            -PatternConfiguration $patternConfiguration |
            Out-Null
    }
    catch [System.IO.InvalidDataException] {
        $mismatchRejected = $true
    }
    $mismatchStateHashAfter = (
        Get-FileHash -LiteralPath $mismatchStatePath -Algorithm SHA256
    ).Hash
    $mismatchProjectSnapshotAfter = @{}
    foreach ($file in Get-ChildItem -LiteralPath $testRoot -File -Recurse) {
        $relativePath = $file.FullName.Substring($testRoot.Length).TrimStart('\')
        $mismatchProjectSnapshotAfter[$relativePath] = (
            Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256
        ).Hash
    }
    $mismatchProjectFilesUnchanged = (
        $mismatchProjectSnapshotBefore.Count -eq
        $mismatchProjectSnapshotAfter.Count
    )
    foreach ($relativePath in $mismatchProjectSnapshotBefore.Keys) {
        if (
            -not $mismatchProjectSnapshotAfter.ContainsKey($relativePath) -or
            $mismatchProjectSnapshotBefore[$relativePath] -ne
                $mismatchProjectSnapshotAfter[$relativePath]
        ) {
            $mismatchProjectFilesUnchanged = $false
        }
    }
    Assert-PersistentEmailTest `
        -Condition (
            $mismatchRejected -and
            $mismatch.BodyState.Reads -eq 0 -and
            $secondMismatch.BodyState.Reads -eq 0 -and
            $mismatchStateHashBefore -eq $mismatchStateHashAfter -and
            $mismatchProjectFilesUnchanged
        ) `
        -Name "A missing fingerprint across multiple Inbox messages fails before reading bodies or changing state"

    $identityChangesBeforeBody = New-PersistentEmailTestItem `
        -MessageIdChangesAfterRead 6
    $expectedFingerprint = (
        Get-SingleEmailItemMetadata `
            -Item $identityChangesBeforeBody.Item `
            -StoreID "persistent-test-store"
    ).Fingerprint
    $identityChangeRejected = $false
    try {
        Invoke-PersistentEmailTest `
            -Items @($identityChangesBeforeBody.Item) `
            -Fingerprint $expectedFingerprint `
            -Root $testRoot `
            -Configuration $configuration `
            -AIConfiguration $aiConfiguration `
            -PatternConfiguration $patternConfiguration `
            6>$null |
            Out-Null
    }
    catch [System.IO.IOException] {
        $identityChangeRejected = $true
    }
    $identityChangeState = Get-ProcessedEmailState -ProjectRoot $testRoot
    Assert-PersistentEmailTest `
        -Condition (
            $identityChangeRejected -and
            $identityChangesBeforeBody.BodyState.Reads -eq 0 -and
            @($identityChangeState.processedIdentifiers).Count -eq 1 -and
            @($identityChangeState.processedIdentifiers) -contains
                "InternetMessageId:<preserved-synthetic@example.test>"
        ) `
        -Name "Identity is revalidated immediately before body access"

    $selected = New-PersistentEmailTestItem
    $fingerprint = (
        Get-SingleEmailItemMetadata `
            -Item $selected.Item `
            -StoreID "persistent-test-store"
    ).Fingerprint
    $selectedAdapter = New-PersistentSelectedEmailAdapter `
        -Item $selected.Item `
        -StoreID "persistent-test-store" `
        -TargetIdentifierSha256 $fingerprint
    Assert-PersistentEmailTest `
        -Condition (
            [string]$selectedAdapter.Items.SelectedItem.InternetMessageId -eq
                "<persistent-single@example.test>"
        ) `
        -Name "Persistent selected-email proxy preserves InternetMessageId"
    $result = Invoke-PersistentEmailTest `
        -Items @($selected.Item) `
        -Fingerprint $fingerprint `
        -Root $testRoot `
        -Configuration $configuration `
        -AIConfiguration $aiConfiguration `
        -PatternConfiguration $patternConfiguration
    $generalFailureHtmlPath = Join-Path `
        $testRoot `
        "reports\general-failure-dashboard.html"
    $generalFailureHtml = [System.IO.File]::ReadAllText(
        $generalFailureHtmlPath,
        [System.Text.Encoding]::UTF8
    )

    Assert-PersistentEmailTest `
        -Condition (
            $result.Status -eq "Processed" -and
            $result.CycleSummary.EmailsRetrieved -eq 1 -and
            $result.CycleSummary.Processed -eq 1 -and
            $result.CycleSummary.Failure -eq 1 -and
            $result.GeneralFailureHtmlReportPath -eq $generalFailureHtmlPath -and
            $generalFailureHtml.Contains("General Failure Dashboard") -and
            $generalFailureHtml.Contains("FAILURE") -and
            $selected.BodyState.Reads -eq 1
        ) `
        -Name "One matching email is processed and refreshes the permanent general failure HTML report"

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
    $dashboardRecords = @($dashboard.FailureEmailTracking.Records)
    $processedState = Get-ProcessedEmailState -ProjectRoot $testRoot
    $incidentFiles = @(
        Get-ChildItem `
            -LiteralPath (Join-Path $testRoot "reports\incidents") `
            -Filter "incident-*.json" `
            -File `
            -Recurse
    )
    $incidentReports = @(
        foreach ($file in $incidentFiles) {
            Get-Content -LiteralPath $file.FullName |
                ConvertFrom-Json -ErrorAction Stop
        }
    )
    $savedText = @(
        Get-ChildItem -LiteralPath $testRoot -File -Recurse |
            ForEach-Object { Get-Content -LiteralPath $_.FullName -Raw }
    ) -join "`n"

    Assert-PersistentEmailTest `
        -Condition (
            $failureRecords.Count -eq 1 -and
            $failureRecords[0].Classification -eq "FAILURE" -and
            $generalFailureHtml.Contains($failureRecords[0].IncidentId) -and
            $dashboardRecords.Count -eq 1 -and
            $dashboardRecords[0].Classification -eq "FAILURE" -and
            $incidentReports.Count -eq 1 -and
            -not [string]::IsNullOrWhiteSpace(
                [string]$incidentReports[0].IncidentReference
            ) -and
            @($processedState.processedIdentifiers).Count -eq 2 -and
            @($processedState.processedIdentifiers) -contains
                "InternetMessageId:<preserved-synthetic@example.test>" -and
            @($processedState.processedEntryIds) -contains
                "preserved-legacy-entry" -and
            $savedText -notmatch "SECRET_BODY_MUST_NOT_BE_STORED"
        ) `
        -Name "Incident reporting, dashboard data, and existing deduplication records persist without storing the body"

    $restartVerificationScript = @"
`$ErrorActionPreference = 'Stop'
. '$projectRoot\scripts\runSingleEmailValidation.ps1'
`$restartedDashboard = Get-OperationalDashboardData -ProjectRoot '$testRoot' -Now (Get-Date) -FailureEmailNoDateFilter
`$restartedFailureCount = @(`$restartedDashboard.FailureEmailTracking.Records).Count
`$restartedState = Get-ProcessedEmailState -ProjectRoot '$testRoot'
if (
    `$restartedFailureCount -ne 1 -or
    @(`$restartedState.processedIdentifiers).Count -ne 2
) {
    throw 'Persistent failure data was not available after restart.'
}
[Console]::WriteLine('RESTART_FAILURES=' + `$restartedFailureCount)
"@
    $restartEncodedCommand = [Convert]::ToBase64String(
        [System.Text.Encoding]::Unicode.GetBytes($restartVerificationScript)
    )
    $restartOutput = @(
        & powershell.exe `
            -NoProfile `
            -STA `
            -ExecutionPolicy Bypass `
            -EncodedCommand $restartEncodedCommand `
            2>&1
    )
    $restartExitCode = $LASTEXITCODE
    Assert-PersistentEmailTest `
        -Condition (
            $restartExitCode -eq 0 -and
            ($restartOutput -join "`n").Contains("RESTART_FAILURES=1")
        ) `
        -Name "Failure tracking and dashboard data remain available in a fresh PowerShell process"

    $logFiles = @(
        Get-ChildItem `
            -LiteralPath (Join-Path $testRoot "logs") `
            -Filter "monitoring-*.jsonl" `
            -File
    )
    $duplicate = Invoke-PersistentEmailTest `
        -Items @($selected.Item) `
        -Fingerprint $fingerprint `
        -Root $testRoot `
        -Configuration $configuration `
        -AIConfiguration $aiConfiguration `
        -PatternConfiguration $patternConfiguration
    $failureRecordsAfterDuplicate = @(
        foreach ($file in $failureFiles) {
            Get-Content -LiteralPath $file.FullName |
                ForEach-Object { $_ | ConvertFrom-Json -ErrorAction Stop }
        }
    )
    $processedAfterDuplicate = Get-ProcessedEmailState -ProjectRoot $testRoot
    $incidentFilesAfterDuplicate = @(
        Get-ChildItem `
            -LiteralPath (Join-Path $testRoot "reports\incidents") `
            -Filter "incident-*.json" `
            -File `
            -Recurse
    )

    Assert-PersistentEmailTest `
        -Condition (
            $duplicate.Status -eq "Duplicate" -and
            $duplicate.CycleSummary.Processed -eq 0 -and
            $duplicate.CycleSummary.DuplicatesSkipped -eq 1 -and
            $selected.BodyState.Reads -eq 1 -and
            $failureRecordsAfterDuplicate.Count -eq 1 -and
            $incidentFilesAfterDuplicate.Count -eq 1 -and
            @($processedAfterDuplicate.processedIdentifiers).Count -eq 2 -and
            -not (Test-Path -LiteralPath (Get-ExecutionLockPath -ProjectRoot $testRoot))
        ) `
        -Name "Repeated processing is skipped before body access without duplicating persistent records"

    $failureReevaluation = Invoke-PersistentEmailTest `
        -Items @($selected.Item) `
        -Fingerprint $fingerprint `
        -Root $testRoot `
        -Configuration $configuration `
        -AIConfiguration $aiConfiguration `
        -PatternConfiguration $patternConfiguration `
        -Reevaluate `
        -ReevaluationReason "Verify the existing failure under current rules."
    $failureReevaluationPage = Get-FailureEmailTrackingPage `
        -ProjectRoot $testRoot `
        -NoDateFilter `
        -AllMatching
    $selectedReevaluationEvents = @(
        Get-FailureEmailReevaluationHistory -ProjectRoot $testRoot |
            Where-Object {
                [string]$_.Event.Fingerprint -ieq $fingerprint
            }
    )
    $selectedIncidentFiles = @(
        Get-ChildItem `
            -LiteralPath (Join-Path $testRoot "reports\incidents") `
            -Filter "incident-*.json" `
            -File `
            -Recurse
    )
    $rawFailureRecordCount = @(
        Get-ChildItem `
            -LiteralPath (Join-Path $testRoot "reports\failure-emails") `
            -Filter "*.jsonl" `
            -File |
            ForEach-Object {
                @(Get-Content -LiteralPath $_.FullName).Count
            }
    ) | Measure-Object -Sum | Select-Object -ExpandProperty Sum
    Assert-PersistentEmailTest `
        -Condition (
            $failureReevaluation.Status -eq "Reevaluated" -and
            $failureReevaluation.PreviousClassification -eq "FAILURE" -and
            $failureReevaluation.NewClassification -eq "FAILURE" -and
            $selectedReevaluationEvents.Count -eq 1 -and
            $failureReevaluationPage.TotalRecords -eq 1 -and
            $rawFailureRecordCount -eq 1 -and
            $selectedIncidentFiles.Count -eq 1 -and
            $selected.BodyState.Reads -eq 2
        ) `
        -Name "An existing FAILURE is re-evaluated without duplicate failure records or incidents"
    $normalAfterReevaluation = Invoke-PersistentEmailTest `
        -Items @($selected.Item) `
        -Fingerprint $fingerprint `
        -Root $testRoot `
        -Configuration $configuration `
        -AIConfiguration $aiConfiguration `
        -PatternConfiguration $patternConfiguration
    Assert-PersistentEmailTest `
        -Condition (
            $normalAfterReevaluation.Status -eq "Duplicate" -and
            $normalAfterReevaluation.CycleSummary.DuplicatesSkipped -eq 1 -and
            $selected.BodyState.Reads -eq 2 -and
            $selectedReevaluationEvents.Count -eq 1
        ) `
        -Name "Normal persistent processing still skips an email after explicit re-evaluation"

    $unknownItem = New-PersistentEmailTestItem `
        -MessageId "<persistent-unknown-to-failure@example.test>" `
        -EntryId "persistent-unknown-to-failure-entry" `
        -Body "No configured condition is present."
    $unknownFingerprint = (
        Get-SingleEmailItemMetadata `
            -Item $unknownItem.Item `
            -StoreID "persistent-test-store"
    ).Fingerprint
    $unknownInitial = Invoke-PersistentEmailTest `
        -Items @($unknownItem.Item) `
        -Fingerprint $unknownFingerprint `
        -Root $testRoot `
        -Configuration $configuration `
        -AIConfiguration $aiConfiguration `
        -PatternConfiguration $patternConfiguration
    $stateBeforeUnknownReevaluation = Get-ProcessedEmailState -ProjectRoot $testRoot
    $statePath = Join-Path $testRoot "state\processedEmails.json"
    $stateHashBeforeReevaluation = (
        Get-FileHash -LiteralPath $statePath -Algorithm SHA256
    ).Hash
    $unknownItem.BodyState.Value = "Job execution failed."
    $unknownToFailure = Invoke-PersistentEmailTest `
        -Items @($unknownItem.Item) `
        -Fingerprint $unknownFingerprint `
        -Root $testRoot `
        -Configuration $configuration `
        -AIConfiguration $aiConfiguration `
        -PatternConfiguration $patternConfiguration `
        -Reevaluate `
        -ReevaluationReason "Recheck the prior UNKNOWN after a rule update."
    $activeAfterPromotion = Get-FailureEmailTrackingPage `
        -ProjectRoot $testRoot `
        -NoDateFilter `
        -AllMatching
    $promotedRecord = @(
        $activeAfterPromotion.Records |
            Where-Object { $_.Fingerprint -ieq $unknownFingerprint }
    ) | Select-Object -First 1
    $promotedIncidentReference = [string]$promotedRecord.IncidentId
    $dashboardAfterPromotion = [System.IO.File]::ReadAllText(
        (Join-Path $testRoot "reports\general-failure-dashboard.html"),
        [System.Text.Encoding]::UTF8
    )
    $promotedReviewState = Get-GeneralFailureReviewState -ProjectRoot $testRoot
    $reviewResult = Set-GeneralFailureIncidentReviewed `
        -ProjectRoot $testRoot `
        -IncidentReference $promotedIncidentReference `
        -Fingerprint $unknownFingerprint `
        -ActionToken $promotedReviewState.ActionToken `
        -ReviewerName "Reevaluation Reviewer" `
        -Now ([datetimeoffset]::Parse("2026-12-13T10:11:12.123+05:30"))
    $eventsBeforeRepeat = @(
        Get-FailureEmailReevaluationHistory -ProjectRoot $testRoot |
            Where-Object {
                [string]$_.Event.Fingerprint -ieq $unknownFingerprint
            }
    )
    Assert-PersistentEmailTest `
        -Condition (
            $unknownInitial.CycleSummary.Unknown -eq 1 -and
            $unknownInitial.CycleSummary.Processed -eq 1 -and
            $unknownToFailure.PreviousClassification -eq "Not captured" -and
            $unknownToFailure.NewClassification -eq "FAILURE" -and
            $promotedRecord.Classification -eq "FAILURE" -and
            $dashboardAfterPromotion.Contains($promotedIncidentReference) -and
            $promotedRecord.ReceivedTime -eq
                $eventsBeforeRepeat[0].Event.OriginalReceivedTime -and
            $reviewResult.Changed -and
            $eventsBeforeRepeat.Count -eq 1
        ) `
        -Name "A processed UNKNOWN can become FAILURE with its original timestamp preserved"

    $repeatFailureReevaluation = Invoke-PersistentEmailTest `
        -Items @($unknownItem.Item) `
        -Fingerprint $unknownFingerprint `
        -Root $testRoot `
        -Configuration $configuration `
        -AIConfiguration $aiConfiguration `
        -PatternConfiguration $patternConfiguration `
        -Reevaluate `
        -ReevaluationReason "Confirm the same failure classification."
    $reviewedIncident = Get-IncidentReport `
        -IncidentReference $promotedIncidentReference `
        -ProjectRoot $testRoot
    $reviewStateAfterRepeat = Get-GeneralFailureReviewState -ProjectRoot $testRoot
    $promotedReview = @(
        $reviewStateAfterRepeat.Records |
            Where-Object {
                $_.IncidentReference -eq $promotedIncidentReference
            }
    ) | Select-Object -First 1
    $eventsAfterRepeat = @(
        Get-FailureEmailReevaluationHistory -ProjectRoot $testRoot |
            Where-Object {
                [string]$_.Event.Fingerprint -ieq $unknownFingerprint
            }
    )
    $failureRegisterLineCountAfterRepeat = @(
        Get-ChildItem `
            -LiteralPath (Join-Path $testRoot "reports\failure-emails") `
            -Filter "*.jsonl" `
            -File |
            ForEach-Object {
                @(Get-Content -LiteralPath $_.FullName).Count
            }
    ) | Measure-Object -Sum | Select-Object -ExpandProperty Sum
    $incidentFilesAfterRepeat = @(
        Get-ChildItem `
            -LiteralPath (
                Join-Path `
                    (Join-Path $testRoot "reports\incidents") `
                    $promotedIncidentReference
            ) `
            -Filter "incident-*.json" `
            -File `
            -Recurse
    )
    Assert-PersistentEmailTest `
        -Condition (
            $repeatFailureReevaluation.Status -eq "Reevaluated" -and
            $eventsAfterRepeat.Count -eq 2 -and
            $failureRegisterLineCountAfterRepeat -eq 1 -and
            $activeAfterPromotion.TotalRecords -eq 2 -and
            $incidentFilesAfterRepeat.Count -eq 2 -and
            $reviewedIncident.HumanReviewStatus -eq "Reviewed" -and
            $promotedReview.ReviewerName -eq "Reevaluation Reviewer" -and
            $promotedReview.ReviewedAt -eq "2026-12-13T10:11:12.1230000+05:30"
        ) `
        -Name "Repeated re-evaluation keeps one incident and preserves reviewer identity and timestamp"

    $unknownItem.BodyState.Value = "Job execution succeeded."
    $failureToSuccess = Invoke-PersistentEmailTest `
        -Items @($unknownItem.Item) `
        -Fingerprint $unknownFingerprint `
        -Root $testRoot `
        -Configuration $configuration `
        -AIConfiguration $aiConfiguration `
        -PatternConfiguration $patternConfiguration `
        -Reevaluate `
        -ReevaluationReason "Check for recovery after the failure."
    $activeAfterSuccess = Get-FailureEmailTrackingPage `
        -ProjectRoot $testRoot `
        -NoDateFilter `
        -AllMatching
    $dashboardAfterSuccess = Get-GeneralFailureDashboardRecords `
        -ProjectRoot $testRoot
    $reviewStateAfterSuccess = Get-GeneralFailureReviewState -ProjectRoot $testRoot
    $reviewAfterSuccess = @(
        $reviewStateAfterSuccess.Records |
            Where-Object {
                $_.IncidentReference -eq $promotedIncidentReference
            }
    ) | Select-Object -First 1
    $eventsAfterSuccess = @(
        Get-FailureEmailReevaluationHistory -ProjectRoot $testRoot |
            Where-Object {
                [string]$_.Event.Fingerprint -ieq $unknownFingerprint
            }
    )
    $incidentFilesAfterSuccess = @(
        Get-ChildItem `
            -LiteralPath (
                Join-Path `
                    (Join-Path $testRoot "reports\incidents") `
                    $promotedIncidentReference
            ) `
            -Filter "incident-*.json" `
            -File `
            -Recurse
    )
    $dashboardHtmlAfterSuccess = [System.IO.File]::ReadAllText(
        (Join-Path $testRoot "reports\general-failure-dashboard.html"),
        [System.Text.Encoding]::UTF8
    )
    $stateAfterSuccess = Get-ProcessedEmailState -ProjectRoot $testRoot
    $stateHashAfterSuccess = (
        Get-FileHash -LiteralPath $statePath -Algorithm SHA256
    ).Hash
    Assert-PersistentEmailTest `
        -Condition (
            $failureToSuccess.NewClassification -eq "SUCCESS" -and
            $activeAfterSuccess.TotalRecords -eq 1 -and
            @(
                $activeAfterSuccess.Records |
                    Where-Object { $_.Fingerprint -ieq $unknownFingerprint }
            ).Count -eq 0 -and
            @(
                $dashboardAfterSuccess |
                    Where-Object { $_.IncidentId -eq $promotedIncidentReference }
            ).Count -eq 0 -and
            -not $dashboardHtmlAfterSuccess.Contains($promotedIncidentReference) -and
            $eventsAfterSuccess.Count -eq 3 -and
            $incidentFilesAfterSuccess.Count -eq 2 -and
            $reviewAfterSuccess.ReviewerName -eq "Reevaluation Reviewer" -and
            $reviewAfterSuccess.ReviewedAt -eq "2026-12-13T10:11:12.1230000+05:30" -and
            $stateHashBeforeReevaluation -eq $stateHashAfterSuccess -and
            @($stateBeforeUnknownReevaluation.processedIdentifiers).Count -eq
                @($stateAfterSuccess.processedIdentifiers).Count
        ) `
        -Name "SUCCESS removes only the active failure while retaining audit and review history"

    Assert-PersistentEmailTest `
        -Condition (
            $eventsAfterSuccess.Count -eq 3 -and
            $eventsAfterSuccess[0].Event.PreviousClassification -eq "Not captured" -and
            $eventsAfterSuccess[0].Event.Reason -eq
                "Recheck the prior UNKNOWN after a rule update." -and
            $eventsAfterSuccess[2].Event.NewClassification -eq "SUCCESS"
        ) `
        -Name "Append-only re-evaluation audit retains every classification transition and reason"

    $unknownToSuccessItem = New-PersistentEmailTestItem `
        -MessageId "<persistent-unknown-to-success@example.test>" `
        -EntryId "persistent-unknown-to-success-entry" `
        -Body "No configured condition is present."
    $unknownToSuccessFingerprint = (
        Get-SingleEmailItemMetadata `
            -Item $unknownToSuccessItem.Item `
            -StoreID "persistent-test-store"
    ).Fingerprint
    $unknownToSuccessInitial = Invoke-PersistentEmailTest `
        -Items @($unknownToSuccessItem.Item) `
        -Fingerprint $unknownToSuccessFingerprint `
        -Root $testRoot `
        -Configuration $configuration `
        -AIConfiguration $aiConfiguration `
        -PatternConfiguration $patternConfiguration
    $unknownToSuccessItem.BodyState.Value = "Job execution succeeded."
    $unknownToSuccess = Invoke-PersistentEmailTest `
        -Items @($unknownToSuccessItem.Item) `
        -Fingerprint $unknownToSuccessFingerprint `
        -Root $testRoot `
        -Configuration $configuration `
        -AIConfiguration $aiConfiguration `
        -PatternConfiguration $patternConfiguration `
        -Reevaluate `
        -ReevaluationReason "Verify the updated success rule."
    $activeAfterUnknownToSuccess = Get-FailureEmailTrackingPage `
        -ProjectRoot $testRoot `
        -NoDateFilter `
        -AllMatching
    Assert-PersistentEmailTest `
        -Condition (
            $unknownToSuccessInitial.CycleSummary.Unknown -eq 1 -and
            $unknownToSuccess.PreviousClassification -eq "Not captured" -and
            $unknownToSuccess.NewClassification -eq "SUCCESS" -and
            @(
                $activeAfterUnknownToSuccess.Records |
                    Where-Object {
                        $_.Fingerprint -ieq $unknownToSuccessFingerprint
                    }
            ).Count -eq 0
        ) `
        -Name "A previously processed UNKNOWN can become SUCCESS without an active failure record"

    $missingReevaluationRejected = $false
    try {
        Invoke-PersistentEmailTest `
            -Items @() `
            -Fingerprint ("0" * 64) `
            -Root $testRoot `
            -Configuration $configuration `
            -AIConfiguration $aiConfiguration `
            -PatternConfiguration $patternConfiguration `
            -Reevaluate `
            -ReevaluationReason "Target does not exist." |
            Out-Null
    }
    catch [System.IO.InvalidDataException] {
        $missingReevaluationRejected = $true
    }
    $wrongReevaluationItem = New-PersistentEmailTestItem `
        -MessageId "<persistent-wrong-reevaluation@example.test>"
    $wrongReevaluationRejected = $false
    try {
        Invoke-PersistentEmailTest `
            -Items @($wrongReevaluationItem.Item) `
            -Fingerprint ("0" * 64) `
            -Root $testRoot `
            -Configuration $configuration `
            -AIConfiguration $aiConfiguration `
            -PatternConfiguration $patternConfiguration `
            -Reevaluate `
            -ReevaluationReason "Fingerprint must match." |
            Out-Null
    }
    catch [System.IO.InvalidDataException] {
        $wrongReevaluationRejected = $true
    }
    Assert-PersistentEmailTest `
        -Condition (
            $missingReevaluationRejected -and
            $wrongReevaluationRejected -and
            $wrongReevaluationItem.BodyState.Reads -eq 0
        ) `
        -Name "Re-evaluation refuses missing or mismatched fingerprints before body access"

    $changingReevaluationItem = New-PersistentEmailTestItem `
        -MessageId "<persistent-changing-reevaluation@example.test>" `
        -EntryId "persistent-changing-reevaluation-entry" `
        -MessageIdChangesAfterRead 5
    $changingMetadata = Get-SingleEmailItemMetadata `
        -Item $changingReevaluationItem.Item `
        -StoreID "persistent-test-store"
    Add-ProcessedEmail -Email $changingMetadata.Email -ProjectRoot $testRoot |
        Out-Null
    $stateHashBeforeChangingReevaluation = (
        Get-FileHash -LiteralPath $statePath -Algorithm SHA256
    ).Hash
    $changingReevaluationRejected = $false
    try {
        Invoke-PersistentEmailTest `
            -Items @($changingReevaluationItem.Item) `
            -Fingerprint $changingMetadata.Fingerprint `
            -Root $testRoot `
            -Configuration $configuration `
            -AIConfiguration $aiConfiguration `
            -PatternConfiguration $patternConfiguration `
            -Reevaluate `
            -ReevaluationReason "Identity race must be rejected." `
            6>$null |
            Out-Null
    }
    catch [System.IO.IOException] {
        $changingReevaluationRejected = $true
    }
    Assert-PersistentEmailTest `
        -Condition (
            $changingReevaluationRejected -and
            $changingReevaluationItem.BodyState.Reads -eq 0 -and
            $stateHashBeforeChangingReevaluation -eq
                (Get-FileHash -LiteralPath $statePath -Algorithm SHA256).Hash
        ) `
        -Name "Fingerprint changes before body access abort re-evaluation without changing processed history"

    $missingReasonRejected = $false
    try {
        Invoke-PersistentEmailTest `
            -Items @($selected.Item) `
            -Fingerprint $fingerprint `
            -Root $testRoot `
            -Configuration $configuration `
            -AIConfiguration $aiConfiguration `
            -PatternConfiguration $patternConfiguration `
            -Reevaluate |
            Out-Null
    }
    catch [System.ArgumentException] {
        $missingReasonRejected = $true
    }
    Assert-PersistentEmailTest `
        -Condition $missingReasonRejected `
        -Name "Explicit re-evaluation requires both its fingerprint and an operator reason"

    Write-Host "`nPersistent single-email processing tests passed: $script:passed"
}
finally {
    if (Test-Path -LiteralPath $testRoot -PathType Container) {
        Remove-Item -LiteralPath $testRoot -Recurse -Force
    }
}
