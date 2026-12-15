$ErrorActionPreference = "Stop"
$projectRoot = Split-Path -Parent $PSScriptRoot
$testRoot = Join-Path ([System.IO.Path]::GetTempPath()) (
    "OutlookEmailMonitor-ConfigurationDriven-" + [guid]::NewGuid().ToString("N")
)
$script:passed = 0
$script:bodyAccessCount = 0
$script:bodyShouldFail = $false

class ConfigurationDrivenPropertyAccessor {
    [string]$MessageId

    ConfigurationDrivenPropertyAccessor([string]$messageId) {
        $this.MessageId = $messageId
    }

    [object] GetProperty([string]$propertyTag) {
        if ($propertyTag -ne "http://schemas.microsoft.com/mapi/proptag/0x1035001F") {
            throw "Unexpected synthetic MAPI property."
        }
        return $this.MessageId
    }
}

class ConfigurationDrivenItems {
    [System.Collections.Generic.List[object]]$Values
    [int]$Count

    ConfigurationDrivenItems() {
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


function Assert-ConfigurationDrivenCondition {

    param(
        [bool]$Condition,
        [string]$Name
    )

    if (-not $Condition) {
        throw "FAILED: $Name"
    }
    $script:passed++
    Write-Host "[PASS] $Name" -ForegroundColor Green
}


function New-ConfigurationDrivenEmailItem {

    param(
        [string]$MessageId,
        [string]$Sender,
        [string]$Subject,
        [bool]$FailBody = $false
    )

    $item = [PSCustomObject]@{
        Class = 43
        EntryID = "entry-$MessageId"
        PropertyAccessor = [ConfigurationDrivenPropertyAccessor]::new($MessageId)
        SenderName = "Synthetic sender"
        SenderEmailAddress = $Sender
        Subject = $Subject
        ReceivedTime = [datetime]"2025-01-01T00:00:00"
        BodyFormat = 1
    }
    $item |
        Add-Member `
            -MemberType ScriptProperty `
            -Name "Body" `
            -Value {
                $script:bodyAccessCount++
                if ($script:bodyShouldFail) {
                    throw "Synthetic body read failure."
                }
                return "Job execution failed."
            }
    return $item
}


function New-ConfigurationDrivenInbox {

    param(
        [Parameter(Mandatory = $true)]
        $Item
    )

    $items = [ConfigurationDrivenItems]::new()
    $items.Add($Item)
    return [PSCustomObject]@{
        Items = $items
        StoreID = "configuration-driven-store"
    }
}


try {
    foreach ($directory in @("config", "state", "logs", "reports\incidents")) {
        New-Item -ItemType Directory -Path (Join-Path $testRoot $directory) -Force |
            Out-Null
    }
    [System.IO.File]::WriteAllText(
        (Join-Path $testRoot "state\processedEmails.json"),
        '{"processedEntryIds":[],"processedIdentifiers":[]}',
        [System.Text.UTF8Encoding]::new($false)
    )

    . (Join-Path $projectRoot "src\email\emailReader.ps1")
    . (Join-Path $projectRoot "src\engine\configurationLoader.ps1")
    . (Join-Path $projectRoot "src\engine\ruleEngine.ps1")
    . (Join-Path $projectRoot "src\engine\classifier.ps1")
    . (Join-Path $projectRoot "src\engine\deduplication.ps1")
    . (Join-Path $projectRoot "src\main.ps1")

    $configuration = Get-GeneralMonitoringConfiguration -ProjectRoot $projectRoot
    $customerRules = @(
        Get-ApplicableRules `
            -SenderEmail " testdemo28111999@gmail.com " `
            -Configuration $configuration
    )
    $bugRules = @(
        Get-ApplicableRules `
            -SenderEmail "123@gmail.com" `
            -Configuration $configuration
    )
    $muleSoftRules = @(
        Get-ApplicableRules `
            -SenderEmail "any-mulesoft-sender@example.test" `
            -Configuration $configuration
    )
    Assert-ConfigurationDrivenCondition `
        -Condition (
            $customerRules.Count -eq 8 -and
            @($customerRules | Where-Object {
                $_.id -in @(
                    "customer-sync-http-status-failure",
                    "customer-sync-explicit-failure-status",
                    "customer-sync-explicit-success-status"
                )
            }).Count -eq 3 -and
            $bugRules.Count -eq 1 -and
            $bugRules[0].type -eq "detection" -and
            $muleSoftRules.Count -eq 0
        ) `
        -Name "Sources use allowlists and the unrestricted MuleSoft source stays out of general rules"

    $priorSnapshot = Get-CurrentEmailMonitorConfiguration
    $invalidSources = Get-Content `
        -LiteralPath (Join-Path $projectRoot "config\email-sources.json") `
        -Raw |
        ConvertFrom-Json
    $invalidSources.sources[0].senderMatch.mode = "any"
    $invalidSources.sources[0].senderMatch.addresses = @()
    [System.IO.File]::WriteAllText(
        (Join-Path $testRoot "config\email-sources.json"),
        (ConvertTo-Json -InputObject $invalidSources -Depth 20),
        [System.Text.UTF8Encoding]::new($false)
    )
    Copy-Item `
        -LiteralPath (Join-Path $projectRoot "config\email-rules.json") `
        -Destination (Join-Path $testRoot "config\email-rules.json")
    $generalConfigurationRejected = $false
    try {
        Get-GeneralMonitoringConfiguration -ProjectRoot $testRoot | Out-Null
    }
    catch [System.IO.InvalidDataException] {
        $generalConfigurationRejected = $true
    }
    Assert-ConfigurationDrivenCondition `
        -Condition (
            $generalConfigurationRejected -and
            [object]::ReferenceEquals(
                $priorSnapshot,
                (Get-CurrentEmailMonitorConfiguration)
            )
        ) `
        -Name "General-path validation failure preserves the previous active snapshot"

    Copy-Item `
        -LiteralPath (Join-Path $projectRoot "config\email-sources.json") `
        -Destination (Join-Path $testRoot "config\email-sources.json") `
        -Force
    $passRules = Get-Content `
        -LiteralPath (Join-Path $projectRoot "config\email-rules.json") `
        -Raw |
        ConvertFrom-Json
    $passRule = $passRules.rules |
        Where-Object { $_.id -eq "customer-sync-ordinary-success" }
    $passRule.outcome = "PASS"
    [System.IO.File]::WriteAllText(
        (Join-Path $testRoot "config\email-rules.json"),
        (ConvertTo-Json -InputObject $passRules -Depth 20),
        [System.Text.UTF8Encoding]::new($false)
    )
    $passOutcomeRejected = $false
    try {
        Get-GeneralMonitoringConfiguration -ProjectRoot $testRoot | Out-Null
    }
    catch [System.IO.InvalidDataException] {
        $passOutcomeRejected = $true
    }
    Assert-ConfigurationDrivenCondition `
        -Condition (
            $passOutcomeRejected -and
            [object]::ReferenceEquals(
                $priorSnapshot,
                (Get-CurrentEmailMonitorConfiguration)
            )
        ) `
        -Name "General monitoring rejects PASS without affecting the active snapshot"

    $legacyDocument = Get-Content `
        -LiteralPath (Join-Path $projectRoot "config\rules.json") `
        -Raw |
        ConvertFrom-Json
    $legacyRules = @($legacyDocument.rules[0])
    $parityCases = @(
        @{
            Name = "ordinary failure"
            Subject = "CustomerSync alert"
            Body = "Job execution failed."
            ExpectedStatus = "FAILURE"
            ExpectedReason = "A configured failure condition matched."
        },
        @{
            Name = "ordinary success"
            Subject = "CustomerSync alert"
            Body = "Job completed successfully."
            ExpectedStatus = "SUCCESS"
            ExpectedReason = "A configured success condition matched."
        },
        @{
            Name = "unmatched message"
            Subject = "CustomerSync daily summary"
            Body = "The report is ready."
            ExpectedStatus = "UNKNOWN"
            ExpectedReason = "No configured condition matched."
        },
        @{
            Name = "ordinary success and failure conflict"
            Subject = "CustomerSync update"
            Body = "Job execution failed. Job completed successfully."
            ExpectedStatus = "UNKNOWN"
            ExpectedReason = "Conflicting success and failure conditions matched."
        },
        @{
            Name = "case variation"
            Subject = "CUSTOMERSYNC ALERT"
            Body = "JOB COMPLETED SUCCESSFULLY."
            ExpectedStatus = "SUCCESS"
            ExpectedReason = "A configured success condition matched."
        },
        @{
            Name = "negated failure"
            Subject = "CustomerSync alert"
            Body = "No Job execution failed."
            ExpectedStatus = "UNKNOWN"
            ExpectedReason = "No configured condition matched."
        },
        @{
            Name = "subject condition"
            Subject = "Final Status: SUCCESS"
            Body = "Job execution failed."
            ExpectedStatus = "SUCCESS"
            ExpectedReason = "An explicit final success condition matched."
        },
        @{
            Name = "body condition"
            Subject = "CustomerSync alert"
            Body = "Final Job Status: FAILED."
            ExpectedStatus = "FAILURE"
            ExpectedReason = "An explicit final failure condition matched."
        },
        @{
            Name = "recovery overrides ordinary failure"
            Subject = "CustomerSync retry"
            Body = "Job failed, but retry succeeded."
            ExpectedStatus = "UNKNOWN"
            ExpectedReason = "Recovery was mentioned, but final execution status is not confirmed."
        },
        @{
            Name = "final success overrides ordinary failure"
            Subject = "CustomerSync final"
            Body = "Job failed initially. Final Status: SUCCESS."
            ExpectedStatus = "SUCCESS"
            ExpectedReason = "An explicit final success condition matched."
        },
        @{
            Name = "final failure overrides ordinary success"
            Subject = "CustomerSync final"
            Body = "Job completed successfully. Final Status: FAILED."
            ExpectedStatus = "FAILURE"
            ExpectedReason = "An explicit final failure condition matched."
        },
        @{
            Name = "conflicting final statuses"
            Subject = "CustomerSync final"
            Body = "Final Status: SUCCESS. Final Job Status: FAILED."
            ExpectedStatus = "UNKNOWN"
            ExpectedReason = "Conflicting final success and failure statuses matched."
        },
        @{
            Name = "negated final status"
            Subject = "CustomerSync final"
            Body = "Without Final Status: FAILED, the process is considered successful."
            ExpectedStatus = "UNKNOWN"
            ExpectedReason = "No configured condition matched."
        }
    )

    foreach ($testCase in $parityCases) {
        $email = [PSCustomObject]@{
            Subject = $testCase.Subject
            Body = $testCase.Body
        }
        $oldResult = Get-LegacyEmailClassification `
            -Email $email `
            -Rules $legacyRules
        $newResult = Get-EmailClassification `
            -Email $email `
            -Rules $customerRules

        $oldArrays = @(
            @($oldResult.MatchedFailures) -join "`n",
            @($oldResult.MatchedSuccesses) -join "`n",
            @($oldResult.MatchedRecoveries) -join "`n",
            @($oldResult.MatchedFinalSuccesses) -join "`n",
            @($oldResult.MatchedFinalFailures) -join "`n"
        ) -join "`r"
        $newArrays = @(
            @($newResult.MatchedFailures) -join "`n",
            @($newResult.MatchedSuccesses) -join "`n",
            @($newResult.MatchedRecoveries) -join "`n",
            @($newResult.MatchedFinalSuccesses) -join "`n",
            @($newResult.MatchedFinalFailures) -join "`n"
        ) -join "`r"
        Assert-ConfigurationDrivenCondition `
            -Condition (
                $oldResult.Status -eq $testCase.ExpectedStatus -and
                $newResult.Status -eq $oldResult.Status -and
                $newResult.Reason -ceq $oldResult.Reason -and
                $newResult.Reason -ceq $testCase.ExpectedReason -and
                $newArrays -ceq $oldArrays
            ) `
            -Name ("Golden V1/V2 classification parity: " + $testCase.Name)
    }

    $bugEmail = [PSCustomObject]@{
        Subject = "BUG detected from the configured sender"
        Body = "Job execution failed."
    }
    $bugClassification = Get-EmailClassification `
        -Email $bugEmail `
        -Rules $bugRules
    Assert-ConfigurationDrivenCondition `
        -Condition (
            $bugClassification.Status -eq "UNKNOWN" -and
            $bugClassification.MatchedDetections.Count -eq 1 -and
            $bugClassification.MatchedDetections[0].RuleId -eq "bug-subject-detection"
        ) `
        -Name "BUG detection is reported without changing UNKNOWN classification"

    $script:bodyAccessCount = 0
    $script:bodyShouldFail = $false
    $unconfiguredInbox = New-ConfigurationDrivenInbox -Item (
        New-ConfigurationDrivenEmailItem `
            -MessageId "<unconfigured@example.test>" `
            -Sender "unconfigured@example.test" `
            -Subject "No configured source"
    )
    $unconfiguredSummary = Invoke-MonitoringCycle `
        -Inbox $unconfiguredInbox `
        -Configuration $configuration `
        -ProjectRoot $testRoot `
        -Limit 5
    Assert-ConfigurationDrivenCondition `
        -Condition (
            $unconfiguredSummary.UnconfiguredSkipped -eq 1 -and
            $script:bodyAccessCount -eq 0
        ) `
        -Name "Unmatched sender is filtered before body access"

    $duplicateId = "<already-processed@example.test>"
    [System.IO.File]::WriteAllText(
        (Join-Path $testRoot "state\processedEmails.json"),
        (ConvertTo-Json -InputObject @{
                processedEntryIds = @()
                processedIdentifiers = @("InternetMessageId:$duplicateId")
            } -Depth 4),
        [System.Text.UTF8Encoding]::new($false)
    )
    $script:bodyAccessCount = 0
    $duplicateInbox = New-ConfigurationDrivenInbox -Item (
        New-ConfigurationDrivenEmailItem `
            -MessageId $duplicateId `
            -Sender "testdemo28111999@gmail.com" `
            -Subject "CustomerSync duplicate"
    )
    $duplicateSummary = Invoke-MonitoringCycle `
        -Inbox $duplicateInbox `
        -Configuration $configuration `
        -ProjectRoot $testRoot `
        -Limit 5
    Assert-ConfigurationDrivenCondition `
        -Condition (
            $duplicateSummary.DuplicatesSkipped -eq 1 -and
            $script:bodyAccessCount -eq 0
        ) `
        -Name "Duplicate detection occurs before body access"

    $statePath = Join-Path $testRoot "state\processedEmails.json"
    $stateBeforeBodyFailure = [System.IO.File]::ReadAllText($statePath)
    $script:bodyAccessCount = 0
    $script:bodyShouldFail = $true
    $bodyFailureInbox = New-ConfigurationDrivenInbox -Item (
        New-ConfigurationDrivenEmailItem `
            -MessageId "<body-failure@example.test>" `
            -Sender "testdemo28111999@gmail.com" `
            -Subject "CustomerSync body read failure"
    )
    $bodyFailureSummary = Invoke-MonitoringCycle `
        -Inbox $bodyFailureInbox `
        -Configuration $configuration `
        -ProjectRoot $testRoot `
        -Limit 5
    $script:bodyShouldFail = $false
    $stateAfterBodyFailure = [System.IO.File]::ReadAllText($statePath)
    Assert-ConfigurationDrivenCondition `
        -Condition (
            $bodyFailureSummary.ProcessingErrors -eq 1 -and
            $script:bodyAccessCount -eq 1 -and
            [string]::Equals(
                $stateBeforeBodyFailure,
                $stateAfterBodyFailure,
                [System.StringComparison]::Ordinal
            )
        ) `
        -Name "Body-read failure is surfaced without processed-state registration"

    Write-Host "`nConfiguration-driven monitoring tests passed: $script:passed"
}
finally {
    if (Test-Path -LiteralPath $testRoot -PathType Container) {
        Remove-Item -LiteralPath $testRoot -Recurse -Force -ErrorAction Stop
    }
}
