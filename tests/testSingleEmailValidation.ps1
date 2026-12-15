$ErrorActionPreference = "Stop"
$projectRoot = Split-Path -Parent $PSScriptRoot
$testRoot = Join-Path ([System.IO.Path]::GetTempPath()) (
    "OutlookEmailMonitor-SingleEmailTest-" + [guid]::NewGuid().ToString("N")
)
$productionRoot = Join-Path $testRoot "production"
$scratchRoot = Join-Path $testRoot "scratch"
$script:passed = 0

class SingleValidationPropertyAccessor {
    [string]$MessageId
    [bool]$ShouldFail

    SingleValidationPropertyAccessor(
        [string]$messageId,
        [bool]$shouldFail
    ) {
        $this.MessageId = $messageId
        $this.ShouldFail = $shouldFail
    }

    [object] GetProperty([string]$propertyTag) {
        if (
            $propertyTag -ne
            "http://schemas.microsoft.com/mapi/proptag/0x1035001F"
        ) {
            throw "Unexpected synthetic MAPI property."
        }
        if ($this.ShouldFail) {
            throw "Synthetic InternetMessageId is unavailable."
        }
        return $this.MessageId
    }
}

class SingleValidationMockItems {
    [System.Collections.Generic.List[object]]$Values
    [int]$Count

    SingleValidationMockItems() {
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
    }
}


function Assert-SingleEmailTest {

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


function New-SingleValidationEmail {

    param(
        [string]$MessageId,
        [string]$EntryId,
        [string]$Subject,
        [string]$Body,
        [datetime]$ReceivedTime,
        [bool]$PropertyReadFails = $false
    )

    return [PSCustomObject]@{
        Class = 43
        EntryID = $EntryId
        PropertyAccessor = [SingleValidationPropertyAccessor]::new(
            $MessageId,
            $PropertyReadFails
        )
        SenderName = "Synthetic Validation Sender"
        SenderEmailAddress = "single-validation@example.test"
        Subject = $Subject
        ReceivedTime = $ReceivedTime
        Body = $Body
        BodyFormat = 1
    }
}


function Write-SingleValidationJson {

    param(
        [string]$Path,
        $Value
    )

    $json = ConvertTo-Json -InputObject $Value -Depth 10
    [System.IO.File]::WriteAllText(
        $Path,
        $json,
        [System.Text.UTF8Encoding]::new($false)
    )
}


try {
    New-Item -ItemType Directory -Path $productionRoot -Force |
        Out-Null
    foreach ($directory in @("config", "state", "logs", "reports\incidents")) {
        New-Item `
            -ItemType Directory `
            -Path (Join-Path $productionRoot $directory) `
            -Force |
            Out-Null
    }

    Write-SingleValidationJson `
        -Path (Join-Path $productionRoot "config\senders.json") `
        -Value @{
            senders = @(
                @{
                    id = "SYNTHETIC-SENDER"
                    email = "single-validation@example.test"
                    enabled = $true
                }
            )
        }
    Write-SingleValidationJson `
        -Path (Join-Path $productionRoot "config\rules.json") `
        -Value @{
            rules = @(
                @{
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
    [System.IO.File]::WriteAllText(
        (Join-Path $productionRoot "config\email-sources.json"),
        @'
{
  "schemaVersion": 1,
  "sources": [
    {
      "id": "single-validation",
      "name": "Single Validation",
      "application": "CustomerSync",
      "enabled": true,
      "outlook": {
        "mailbox": {"type": "default"},
        "folders": [["Inbox"]]
      },
      "senderMatch": {
        "mode": "allowlist",
        "addresses": [
          {"email": "single-validation@example.test", "enabled": true}
        ]
      }
    }
  ]
}
'@,
        [System.Text.UTF8Encoding]::new($false)
    )
    [System.IO.File]::WriteAllText(
        (Join-Path $productionRoot "config\email-rules.json"),
        @'
{
  "schemaVersion": 1,
  "fieldSets": [],
  "emailTypes": [],
  "rules": [
    {
      "id": "single-validation-failure",
      "name": "Single validation failure",
      "type": "classification",
      "classificationGroup": "ordinary",
      "enabled": true,
      "priority": 100,
      "sourceIds": ["single-validation"],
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
      "reason": "A configured failure condition matched."
    }
  ]
}
'@,
        [System.Text.UTF8Encoding]::new($false)
    )
    Write-SingleValidationJson `
        -Path (Join-Path $productionRoot "config\templates.json") `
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
    Write-SingleValidationJson `
        -Path (Join-Path $productionRoot "config\failureEmailTracking.json") `
        -Value @{
            exposeSenderEmailAddress = $false
            displayTimeZoneId = "Local"
            pageSize = 25
        }
    Write-SingleValidationJson `
        -Path (Join-Path $productionRoot "state\processedEmails.json") `
        -Value @{
            processedEntryIds = @("legacy-sentinel")
            processedIdentifiers = @(
                "InternetMessageId:<preexisting-synthetic@example.test>"
            )
        }
    [System.IO.File]::WriteAllText(
        (Join-Path $productionRoot "state\notificationHistory.json"),
        '{"notifications":[]}',
        [System.Text.UTF8Encoding]::new($false)
    )
    [System.IO.File]::WriteAllText(
        (Join-Path $productionRoot "state\health.json"),
        '{"ProcessStatus":"Stopped"}',
        [System.Text.UTF8Encoding]::new($false)
    )
    [System.IO.File]::WriteAllText(
        (Join-Path $productionRoot "logs\synthetic-sentinel.log"),
        "PRESERVE_PRODUCTION_LOG",
        [System.Text.UTF8Encoding]::new($false)
    )
    [System.IO.File]::WriteAllText(
        (Join-Path $productionRoot "reports\synthetic-sentinel.json"),
        '{"Preserve":"production report"}',
        [System.Text.UTF8Encoding]::new($false)
    )

    . (Join-Path $projectRoot "scripts\runSingleEmailValidation.ps1")
    $fingerprintDisplay = Format-SingleEmailCandidatePreview `
        -Candidates @(
            [PSCustomObject]@{
                Subject = "[QA TEST] CustomerSync - Job Execution Failed"
                ReceivedTime = "2026-12-11 21:11:10.612"
                IdentifierType = "InternetMessageId"
                AlreadyProcessed = $false
                TargetIdentifierSha256 =
                    "938F21B22C737E0BE0B9B31E877C53C5E75C31794115D3D2BF2C297DC0890922"
            }
        )
    Assert-SingleEmailTest `
        -Condition (
            $fingerprintDisplay.Contains("TargetIdentifierSha256") -and
            $fingerprintDisplay.Contains(
                "938F21B22C737E0BE0B9B31E877C53C5E75C31794115D3D2BF2C297DC0890922"
            )
        ) `
        -Name "Candidate discovery displays the complete SHA-256 fingerprint"

    $configuration = Get-GeneralMonitoringConfiguration `
        -ProjectRoot $productionRoot
    $trackingConfiguration = Get-FailureEmailTrackingConfiguration `
        -ProjectRoot $productionRoot

    $now = (Get-Date).AddMinutes(-2)
    $receivedTime = [datetime]::SpecifyKind(
        [datetime]::new(
            $now.Year,
            $now.Month,
            $now.Day,
            $now.Hour,
            $now.Minute,
            $now.Second,
            612
        ),
        [System.DateTimeKind]::Unspecified
    )
    $target = New-SingleValidationEmail `
        -MessageId "<target-synthetic@example.test>" `
        -EntryId "target-entry" `
        -Subject "Synthetic Paymentsync failure" `
        -Body "Job execution failed. TARGET_PRIVATE_BODY" `
        -ReceivedTime $receivedTime
    $sameSubjectDifferentId = New-SingleValidationEmail `
        -MessageId "<different-synthetic@example.test>" `
        -EntryId "different-entry" `
        -Subject "Synthetic Paymentsync failure" `
        -Body "Job execution failed. MUST_NOT_BE_READ_OR_LOGGED" `
        -ReceivedTime $receivedTime.AddSeconds(-1)
    $sameSubjectDifferentId |
        Add-Member `
            -MemberType ScriptProperty `
            -Name "Body" `
            -Value { throw "Non-target email body was accessed." } `
            -Force
    $unrelated = New-SingleValidationEmail `
        -MessageId "<unrelated-synthetic@example.test>" `
        -EntryId "unrelated-entry" `
        -Subject "Unrelated synthetic email" `
        -Body "Unrelated message body" `
        -ReceivedTime $receivedTime.AddSeconds(-2)
    $items = [SingleValidationMockItems]::new()
    $items.Add($sameSubjectDifferentId)
    $items.Add($unrelated)
    $items.Add($target)
    $inbox = [PSCustomObject]@{
        Items = $items
        StoreID = "synthetic-store"
    }

    $targetMetadata = Get-SingleEmailItemMetadata `
        -Item $target `
        -StoreID $inbox.StoreID
    $targetFingerprint = $targetMetadata.Fingerprint
    if ([string]::IsNullOrWhiteSpace($targetFingerprint)) {
        throw "Synthetic target did not produce an identifier fingerprint."
    }

    $originalSnapshot = Get-SingleEmailProductionSnapshot `
        -ProjectRoot $productionRoot
    $expectedReceivedOffset = [System.TimeZoneInfo]::Local.GetUtcOffset(
        $receivedTime
    )
    $expectedReceivedInstant = [datetimeoffset]::new(
        $receivedTime,
        $expectedReceivedOffset
    ).ToUniversalTime()
    $expectedReceivedSourceOffset = [datetimeoffset]::new(
        $receivedTime,
        $expectedReceivedOffset
    ).ToString("zzz")
    $expectedDisplayedReceivedTime = [System.TimeZoneInfo]::ConvertTime(
        $expectedReceivedInstant,
        [System.TimeZoneInfo]::Local
    ).ToString("yyyy-MM-dd HH:mm:ss.fff zzz")

    $result = Invoke-SingleEmailValidationCore `
        -Inbox $inbox `
        -TargetIdentifierSha256 $targetFingerprint `
        -ProductionProjectRoot $productionRoot `
        -ScratchProjectRoot $scratchRoot `
        -Configuration $configuration `
        -FailureTrackingConfiguration $trackingConfiguration

    Assert-SingleEmailTest `
        -Condition (
            $result.Processed -eq 1 -and
            $result.Classification -eq "FAILURE" -and
            $result.FlagPreviews -eq 1
        ) `
        -Name "Only the selected reliable identifier reaches the existing monitoring pipeline"

    $scratchLog = @(
        Get-ChildItem `
            -LiteralPath (Join-Path $scratchRoot "logs") `
            -Filter "monitoring-*.jsonl" `
            -File |
            ForEach-Object {
                Get-Content -LiteralPath $_.FullName |
                    ForEach-Object { $_ | ConvertFrom-Json }
            }
    )
    $scratchFailureRecord = @(
        Get-ChildItem `
            -LiteralPath (Join-Path $scratchRoot "reports\failure-emails") `
            -Filter "*.jsonl" `
            -File |
            ForEach-Object {
                Get-Content -LiteralPath $_.FullName |
                    ForEach-Object { $_ | ConvertFrom-Json }
            }
    )
    $scratchProcessedState = Get-ProcessedEmailState `
        -ProjectRoot $scratchRoot
    $loggedReceivedTime = [datetimeoffset]$scratchLog[0].ReceivedTime
    $loggedProcessedAt = [datetimeoffset]$scratchLog[0].ProcessedAt
    $registeredReceivedTime = [datetimeoffset]$scratchFailureRecord[0].ReceivedTime
    $registeredProcessedAt = [datetimeoffset]$scratchFailureRecord[0].ProcessedAt
    Assert-SingleEmailTest `
        -Condition (
            $scratchLog.Count -eq 1 -and
            $scratchFailureRecord.Count -eq 1 -and
            $loggedReceivedTime.Equals($expectedReceivedInstant) -and
            $registeredReceivedTime.Equals($expectedReceivedInstant) -and
            $loggedProcessedAt -gt $loggedReceivedTime -and
            $registeredProcessedAt -gt $registeredReceivedTime -and
            $scratchLog[0].ReceivedTimeStatus -eq "Available" -and
            $scratchFailureRecord[0].ReceivedTimeStatus -eq "Available"
        ) `
        -Name "ReceivedTime milliseconds and ProcessedAt remain distinct in logs and failure tracking"

    Assert-SingleEmailTest `
        -Condition (
            $result.ReceivedTimeDisplayed -eq $expectedDisplayedReceivedTime -and
            $result.ReceivedTimeDisplayed -match "\.612 " -and
            $result.ReceivedTimeOriginal -eq
                $receivedTime.ToString("yyyy-MM-dd HH:mm:ss.fff") -and
            $result.ReceivedTimeKind -eq "Unspecified" -and
            $result.ReceivedTimeSourceTimeZoneId -eq
                [System.TimeZoneInfo]::Local.Id -and
            $result.ReceivedTimeSourceUtcOffset -eq
                $expectedReceivedSourceOffset -and
            $result.FailureRegisterCount -eq 1 -and
            $result.FailureRegisterReceivedTime -eq $scratchFailureRecord[0].ReceivedTime -and
            $result.FailureRegisterProcessedAt -eq $scratchFailureRecord[0].ProcessedAt
        ) `
        -Name "Dashboard data preserves milliseconds and reports the derived Windows timezone offset"

    $failureCsv = Export-FailureEmailTrackingCsv `
        -ProjectRoot $scratchRoot `
        -NoDateFilter
    $failureCsvText = Get-Content -LiteralPath $failureCsv.Path -Raw
    Assert-SingleEmailTest `
        -Condition (
            $failureCsvText.Contains(
                $expectedDisplayedReceivedTime
            ) -and
            $failureCsvText.Contains(".612")
        ) `
        -Name "Failure CSV export retains the received-time millisecond precision"

    Assert-SingleEmailTest `
        -Condition (
            $scratchProcessedState.processedIdentifiers.Count -eq 1 -and
            $scratchProcessedState.processedIdentifiers[0] -eq
                $targetMetadata.Identifier -and
            $originalSnapshot.Count -eq
                (Get-SingleEmailProductionSnapshot `
                    -ProjectRoot $productionRoot).Count -and
            (Compare-SingleEmailProductionSnapshots `
                -Before $originalSnapshot `
                -After (Get-SingleEmailProductionSnapshot `
                    -ProjectRoot $productionRoot))
        ) `
        -Name "Existing production state, logs, reports, notification history, and heartbeat remain unchanged"

    $scratchText = @(
        Get-ChildItem `
            -LiteralPath $scratchRoot `
            -File `
            -Recurse |
            ForEach-Object {
                Get-Content -LiteralPath $_.FullName -Raw
            }
    ) -join "`n"
    $scratchAIConfiguration = Get-Content `
        -LiteralPath (Join-Path $scratchRoot "config\ai.json") `
        -Raw |
        ConvertFrom-Json
    Assert-SingleEmailTest `
        -Condition (
            -not $scratchText.Contains("MUST_NOT_BE_READ_OR_LOGGED") -and
            -not $scratchText.Contains("TARGET_PRIVATE_BODY") -and
            $scratchAIConfiguration.enabled -eq $false
        ) `
        -Name "Email bodies are not persisted and the isolated AI configuration stays disabled"

    $secondRun = Invoke-SingleEmailValidationCore `
        -Inbox $inbox `
        -TargetIdentifierSha256 $targetFingerprint `
        -ProductionProjectRoot $productionRoot `
        -ScratchProjectRoot $scratchRoot `
        -Configuration $configuration `
        -FailureTrackingConfiguration $trackingConfiguration
    $afterDuplicateLogCount = @(
        Get-ChildItem `
            -LiteralPath (Join-Path $scratchRoot "logs") `
            -Filter "monitoring-*.jsonl" `
            -File |
            ForEach-Object {
                @(Get-Content -LiteralPath $_.FullName).Count
            }
    ) | Measure-Object -Sum
    Assert-SingleEmailTest `
        -Condition (
            $secondRun.Processed -eq 0 -and
            $secondRun.DuplicatesSkipped -eq 1 -and
            $afterDuplicateLogCount.Sum -eq 1
        ) `
        -Name "A repeat validation is skipped by deduplication without appending another log"

    $fallbackItem = New-SingleValidationEmail `
        -MessageId "" `
        -EntryId "fallback-entry" `
        -Subject "Synthetic fallback identity" `
        -Body "No processing required." `
        -ReceivedTime $receivedTime `
        -PropertyReadFails $true
    $fallbackMetadata = Get-SingleEmailItemMetadata `
        -Item $fallbackItem `
        -StoreID "synthetic-store"
    $fallbackItems = [SingleValidationMockItems]::new()
    $fallbackItems.Add($fallbackItem)
    $fallbackContext = New-OutlookEmailBatchContext -Inbox ([PSCustomObject]@{
            Items = $fallbackItems
            StoreID = "synthetic-store"
        })
    $fallbackSelection = Find-SingleEmailByIdentifierFingerprint `
        -Context $fallbackContext `
        -TargetIdentifierSha256 $fallbackMetadata.Fingerprint
    Assert-SingleEmailTest `
        -Condition (
            $fallbackMetadata.IdentifierType -eq "StoreID + EntryID" -and
            $fallbackSelection.Metadata.Email.EntryID -eq "fallback-entry"
        ) `
        -Name "Fallback StoreID plus EntryID reliably selects one target"

    $duplicateItems = [SingleValidationMockItems]::new()
    $duplicateItems.Add($target)
    $duplicateItems.Add(
        (New-SingleValidationEmail `
            -MessageId "<target-synthetic@example.test>" `
            -EntryId "second-copy-entry" `
            -Subject "A different subject" `
            -Body "Must not be processed." `
            -ReceivedTime $receivedTime)
    )
    $duplicateContext = New-OutlookEmailBatchContext -Inbox ([PSCustomObject]@{
            Items = $duplicateItems
            StoreID = "synthetic-store"
        })
    $ambiguousRejected = $false
    try {
        Find-SingleEmailByIdentifierFingerprint `
            -Context $duplicateContext `
            -TargetIdentifierSha256 $targetFingerprint |
            Out-Null
    }
    catch [System.IO.InvalidDataException] {
        $ambiguousRejected = $true
    }
    Assert-SingleEmailTest `
        -Condition $ambiguousRejected `
        -Name "Ambiguous duplicate InternetMessageIds are rejected before processing"

    $missingId = New-SingleValidationEmail `
        -MessageId "" `
        -EntryId "" `
        -Subject "Unidentifiable synthetic email" `
        -Body "Must not be processed." `
        -ReceivedTime $receivedTime `
        -PropertyReadFails $true
    $missingIdItems = [SingleValidationMockItems]::new()
    $missingIdItems.Add($missingId)
    $missingIdContext = New-OutlookEmailBatchContext -Inbox ([PSCustomObject]@{
            Items = $missingIdItems
            StoreID = ""
        })
    $missingIdRejected = $false
    try {
        Find-SingleEmailByIdentifierFingerprint `
            -Context $missingIdContext `
            -TargetIdentifierSha256 $targetFingerprint |
            Out-Null
    }
    catch [System.IO.InvalidDataException] {
        $missingIdRejected = $true
    }
    Assert-SingleEmailTest `
        -Condition $missingIdRejected `
        -Name "Emails without a reliable identifier cannot be selected"

    $lockPath = Get-ExecutionLockPath -ProjectRoot $productionRoot
    [System.IO.File]::WriteAllText(
        $lockPath,
        '{"Pid":99999999,"Machine":"SYNTHETIC"}',
        [System.Text.UTF8Encoding]::new($false)
    )
    $lockContentsBefore = Get-Content -LiteralPath $lockPath -Raw
    $lockRejected = $false
    try {
        Enter-SingleEmailValidationExclusivity `
            -ProjectRoot $productionRoot |
            Out-Null
    }
    catch [System.InvalidOperationException] {
        $lockRejected = $true
    }
    Assert-SingleEmailTest `
        -Condition (
            $lockRejected -and
            (Get-Content -LiteralPath $lockPath -Raw) -eq $lockContentsBefore
        ) `
        -Name "An existing monitor lock causes a fail-closed abort without changing the lock"
    Remove-Item -LiteralPath $lockPath -Force

    $mutexName = Get-ExecutionMutexName -ProjectRoot $productionRoot
    $mutexHolderScript = @"
`$ErrorActionPreference = 'Stop'
`$mutex = [System.Threading.Mutex]::new(`$false, '$mutexName')
try {
    if (-not `$mutex.WaitOne(0)) {
        [Console]::WriteLine('LOCK_FAILED')
        exit 2
    }
    [Console]::WriteLine('LOCK_READY')
    [void][Console]::ReadLine()
}
finally {
    if (`$null -ne `$mutex) {
        try { `$mutex.ReleaseMutex() } catch { }
        `$mutex.Dispose()
    }
}
"@
    $mutexHolderEncoded = [Convert]::ToBase64String(
        [System.Text.Encoding]::Unicode.GetBytes($mutexHolderScript)
    )
    $mutexHolderInfo = [System.Diagnostics.ProcessStartInfo]::new()
    $mutexHolderInfo.FileName = "powershell.exe"
    $mutexHolderInfo.Arguments =
        "-NoProfile -NonInteractive -STA -ExecutionPolicy Bypass -EncodedCommand " +
        $mutexHolderEncoded
    $mutexHolderInfo.UseShellExecute = $false
    $mutexHolderInfo.CreateNoWindow = $true
    $mutexHolderInfo.RedirectStandardInput = $true
    $mutexHolderInfo.RedirectStandardOutput = $true
    $mutexHolderInfo.RedirectStandardError = $true
    $mutexHolder = [System.Diagnostics.Process]::new()
    $mutexHolder.StartInfo = $mutexHolderInfo
    if (-not $mutexHolder.Start()) {
        throw "Unable to start the synthetic mutex-holder process."
    }

    $readyLineTask = $mutexHolder.StandardOutput.ReadLineAsync()
    if (-not $readyLineTask.Wait([TimeSpan]::FromSeconds(15))) {
        Stop-Process -Id $mutexHolder.Id -Force
        throw "Synthetic mutex holder did not become ready."
    }
    $readyLine = $readyLineTask.Result
    $activeMutexRejected = $false
    try {
        Enter-SingleEmailValidationExclusivity `
            -ProjectRoot $productionRoot |
            Out-Null
    }
    catch [System.InvalidOperationException] {
        $activeMutexRejected = $true
    }
    finally {
        $mutexHolder.StandardInput.WriteLine("release")
        $mutexHolder.StandardInput.Close()
        if (-not $mutexHolder.WaitForExit(15000)) {
            Stop-Process -Id $mutexHolder.Id -Force
            throw "Synthetic mutex holder did not exit after release."
        }
    }
    $mutexHolderError = $mutexHolder.StandardError.ReadToEnd()
    $mutexHolder.Dispose()
    Assert-SingleEmailTest `
        -Condition (
            $readyLine -eq "LOCK_READY" -and
            $activeMutexRejected -and
            [string]::IsNullOrWhiteSpace($mutexHolderError)
        ) `
        -Name "An active application mutex causes a fail-closed abort"

    $alreadyProcessedRoot = Join-Path $testRoot "already-processed"
    New-Item -ItemType Directory -Path $alreadyProcessedRoot -Force |
        Out-Null
    New-Item `
        -ItemType Directory `
        -Path (Join-Path $alreadyProcessedRoot "state") `
        -Force |
        Out-Null
    Write-SingleValidationJson `
        -Path (Join-Path $alreadyProcessedRoot "state\processedEmails.json") `
        -Value @{
            processedEntryIds = @()
            processedIdentifiers = @($targetMetadata.Identifier)
        }
    $alreadyProcessedScratch = Join-Path $testRoot "already-processed-scratch"
    $alreadyProcessedRejected = $false
    try {
        Invoke-SingleEmailValidationCore `
            -Inbox $inbox `
            -TargetIdentifierSha256 $targetFingerprint `
            -ProductionProjectRoot $alreadyProcessedRoot `
            -ScratchProjectRoot $alreadyProcessedScratch `
            -Configuration $configuration `
            -FailureTrackingConfiguration $trackingConfiguration |
            Out-Null
    }
    catch [System.InvalidOperationException] {
        $alreadyProcessedRejected = $true
    }
    Assert-SingleEmailTest `
        -Condition (
            $alreadyProcessedRejected -and
            -not (Test-Path -LiteralPath $alreadyProcessedScratch)
        ) `
        -Name "A target already in production deduplication state aborts before scratch processing"

    Write-Host "`nSingle-email validation tests passed: $script:passed"
}
finally {
    if (Test-Path -LiteralPath $testRoot -PathType Container) {
        Remove-Item -LiteralPath $testRoot -Recurse -Force
    }
}
