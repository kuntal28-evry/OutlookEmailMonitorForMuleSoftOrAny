Write-Host "`nStarting Error Handling Tests..." -ForegroundColor Cyan

$projectRoot = Split-Path -Parent $PSScriptRoot
$testRoot = Join-Path ([System.IO.Path]::GetTempPath()) (
    "OutlookEmailMonitor-ErrorHandling-" + [guid]::NewGuid().ToString()
)
$configDirectory = Join-Path $testRoot "config"
$stateDirectory = Join-Path $testRoot "state"
$stateFile = Join-Path $stateDirectory "processedEmails.json"
$passed = 0

try {
    New-Item -ItemType Directory -Path $configDirectory -Force |
        Out-Null
    New-Item -ItemType Directory -Path $stateDirectory -Force |
        Out-Null

    . (Join-Path $projectRoot "src\engine\ruleEngine.ps1")
    . (Join-Path $projectRoot "src\actions\notification.ps1")
    . (Join-Path $projectRoot "src\engine\deduplication.ps1")
    . (Join-Path $projectRoot "src\actions\flagEmail.ps1")
    . (Join-Path $projectRoot "src\main.ps1")

    function Assert-ExpectedException {
        param(
            [scriptblock]$Action,
            [type]$ExpectedType,
            [string]$Name
        )

        try {
            & $Action
        }
        catch {
            if ($ExpectedType.IsInstanceOfType($_.Exception)) {
                Write-Host "[PASS] $Name" -ForegroundColor Green
                $script:passed++
                return
            }

            throw "$Name raised an unexpected exception type."
        }

        throw "$Name did not raise an exception."
    }

    Assert-ExpectedException `
        -Action { Get-MonitoringConfiguration -ProjectRoot $testRoot } `
        -ExpectedType ([System.IO.FileNotFoundException]) `
        -Name "Missing configuration file is rejected"

    $rulesJson = @'
{
  "rules": [
    {
      "id": "RULE-1",
      "senderId": "SENDER-1",
      "enabled": true,
      "failureConditions": [],
      "successConditions": [],
      "recoveryConditions": [],
      "finalSuccessConditions": [],
      "finalFailureConditions": []
    }
  ]
}
'@
    Set-Content `
        -LiteralPath (Join-Path $configDirectory "rules.json") `
        -Value $rulesJson `
        -Encoding UTF8
    Set-Content `
        -LiteralPath (Join-Path $configDirectory "senders.json") `
        -Value '{"senders": [' `
        -Encoding UTF8

    Assert-ExpectedException `
        -Action { Get-MonitoringConfiguration -ProjectRoot $testRoot } `
        -ExpectedType ([System.IO.InvalidDataException]) `
        -Name "Invalid configuration JSON is rejected"

    Set-Content `
        -LiteralPath (Join-Path $configDirectory "senders.json") `
        -Value '{"senders":[{"id":"SENDER-1","enabled":true}]}' `
        -Encoding UTF8

    Assert-ExpectedException `
        -Action { Get-MonitoringConfiguration -ProjectRoot $testRoot } `
        -ExpectedType ([System.IO.InvalidDataException]) `
        -Name "Missing required sender properties are rejected"

    Set-Content `
        -LiteralPath (Join-Path $configDirectory "senders.json") `
        -Value '{"senders":[{"id":"SENDER-1","email":"monitor@example.test","enabled":true}]}' `
        -Encoding UTF8

    Set-Content `
        -LiteralPath (Join-Path $configDirectory "rules.json") `
        -Value '{"rules":[{"id":"RULE-1","senderId":"SENDER-1","enabled":true,"failureConditions":[]}]}' `
        -Encoding UTF8

    Assert-ExpectedException `
        -Action { Get-MonitoringConfiguration -ProjectRoot $testRoot } `
        -ExpectedType ([System.IO.InvalidDataException]) `
        -Name "Missing required rule properties are rejected"

    Set-Content `
        -LiteralPath (Join-Path $configDirectory "rules.json") `
        -Value $rulesJson `
        -Encoding UTF8
    $configuration = Get-MonitoringConfiguration -ProjectRoot $testRoot
    if ($configuration.Senders.Count -ne 1 -or $configuration.Rules.Count -ne 1) {
        throw "Valid configuration was not loaded."
    }
    $passed++
    Write-Host "[PASS] Valid configuration is accepted" -ForegroundColor Green

    Assert-ExpectedException `
        -Action { Get-FailureAlertTemplateConfiguration -ProjectRoot $testRoot } `
        -ExpectedType ([System.IO.FileNotFoundException]) `
        -Name "Missing alert template configuration is rejected"

    Set-Content `
        -LiteralPath (Join-Path $configDirectory "templates.json") `
        -Value '{"templates":[{"id":"TEMPLATE001","enabled":true,"subject":"Alert"}]}' `
        -Encoding UTF8

    Assert-ExpectedException `
        -Action { Get-FailureAlertTemplateConfiguration -ProjectRoot $testRoot } `
        -ExpectedType ([System.IO.InvalidDataException]) `
        -Name "Missing required alert template properties are rejected"

    $corruptState = "{ invalid state JSON"
    Set-Content -LiteralPath $stateFile -Value $corruptState -Encoding UTF8
    $stateBefore = [System.IO.File]::ReadAllText($stateFile)

    Assert-ExpectedException `
        -Action { Get-ProcessedEmailState -ProjectRoot $testRoot } `
        -ExpectedType ([System.IO.InvalidDataException]) `
        -Name "Corrupted state is rejected"

    $email = [PSCustomObject]@{
        InternetMessageId = "<state-test@example.test>"
        StoreID = "state-test-store"
        EntryID = "state-test-entry"
    }
    Assert-ExpectedException `
        -Action { Add-ProcessedEmail -Email $email -ProjectRoot $testRoot } `
        -ExpectedType ([System.IO.InvalidDataException]) `
        -Name "Corrupted state blocks registration"

    if ([System.IO.File]::ReadAllText($stateFile) -ne $stateBefore) {
        throw "Corrupted state was replaced or modified."
    }
    $passed++
    Write-Host "[PASS] Corrupted state file remains unchanged" -ForegroundColor Green

    $script:cycleEmails = @(
        [PSCustomObject]@{
            InternetMessageId = "<log-failure@example.test>"
            StoreID = "mock-store"
            EntryID = "log-failure"
            SenderEmailAddress = "synthetic@example.test"
            Subject = "Synthetic"
            Body = "Synthetic body"
        },
        [PSCustomObject]@{
            InternetMessageId = "<classification-error@example.test>"
            StoreID = "mock-store"
            EntryID = "classification-error"
            SenderEmailAddress = "synthetic@example.test"
            Subject = "Synthetic"
            Body = "Synthetic body"
        },
        [PSCustomObject]@{
            InternetMessageId = "<successful-email@example.test>"
            StoreID = "mock-store"
            EntryID = "successful-email"
            SenderEmailAddress = "synthetic@example.test"
            Subject = "Synthetic"
            Body = "Synthetic body"
        }
    )
    $script:registeredIdentifiers = @{}
    $script:logAttempts = 0
    $script:logFailuresRemaining = 1
    $script:alertsGenerated = 0
    $script:registrations = 0

    function Get-OutlookEmails {
        param($Inbox, [int]$Limit)
        return $script:cycleEmails
    }

    function New-OutlookEmailBatchContext {
        param($Inbox)

        $emails = @(Get-OutlookEmails -Inbox $Inbox -Limit 2147483647)
        return [PSCustomObject]@{
            Emails = $emails
            SnapshotCount = $emails.Count
        }
    }

    function Get-OutlookEmailBatch {
        param($Context, [int]$Offset, [int]$Limit, [switch]$MetadataOnly)

        $endOffset = [Math]::Min($Context.SnapshotCount, ($Offset + $Limit))
        $emails = @()
        if ($Offset -lt $endOffset) {
            $emails = @($Context.Emails[$Offset..($endOffset - 1)])
        }

        return [PSCustomObject]@{
            Emails = $emails
            NextOffset = $endOffset
            HasMore = ($endOffset -lt $Context.SnapshotCount)
        }
    }

    function Test-IsEmailProcessed {
        param($Email, [string]$ProjectRoot)
        return $script:registeredIdentifiers.ContainsKey(
            $Email.InternetMessageId
        )
    }

    function Get-ApplicableRules {
        param($SenderEmail, $Configuration)
        return @([PSCustomObject]@{ enabled = $true })
    }

    function Get-EmailClassification {
        param($Email, [array]$Rules)

        if ($Email.EntryID -eq "classification-error") {
            throw "Synthetic classification failure."
        }

        $status = if ($Email.EntryID -eq "log-failure") {
            "FAILURE"
        }
        else {
            "SUCCESS"
        }

        return [PSCustomObject]@{
            Status = $status
            Reason = "Synthetic test result."
            MatchedFailures = @("Synthetic condition")
            MatchedSuccesses = @()
            MatchedRecoveries = @()
        }
    }

    function New-FailureAlert {
        param($Email, $Classification, $JobName, $ProjectRoot)
        $script:alertsGenerated++
        return [PSCustomObject]@{ Body = "Synthetic alert." }
    }

    function Write-MonitoringLog {
        param($Email, $Classification, $AlertGenerated, $ProjectRoot)

        $script:logAttempts++
        if ($script:logFailuresRemaining -gt 0) {
            $script:logFailuresRemaining--
            throw [System.IO.IOException]::new(
                "Synthetic log write failure."
            )
        }
    }

    function Start-FailureNotification {
        param($Email, $Classification, [string]$ProjectRoot)

        if ([string]$Classification.Status -ne "FAILURE") {
            return [PSCustomObject]@{
                Status = "NOT_APPLICABLE"
                Identifier = $null
            }
        }

        return [PSCustomObject]@{
            Status = "Pending"
            Identifier = [string]$Email.InternetMessageId
        }
    }

    function Complete-FailureNotification {
        param([string]$Identifier, [string]$ProjectRoot)
    }

    function Fail-FailureNotification {
        param([string]$Identifier, [string]$ProjectRoot)
    }

    function Add-ProcessedEmail {
        param($Email, [string]$ProjectRoot)

        $script:registrations++
        $script:registeredIdentifiers[$Email.InternetMessageId] = $true
        return $true
    }

    $alertCache = [System.Collections.Generic.Dictionary[string, object]]::new(
        [System.StringComparer]::Ordinal
    )
    $firstCycle = Invoke-MonitoringCycle `
        -Inbox "mock-inbox" `
        -Configuration ([PSCustomObject]@{}) `
        -ProjectRoot $testRoot `
        -Limit 5 `
        -AlertCache $alertCache

    if (
        $firstCycle.ProcessingErrors -ne 2 -or
        $firstCycle.Processed -ne 1 -or
        $script:registrations -ne 1 -or
        $script:registeredIdentifiers.ContainsKey("<log-failure@example.test>")
    ) {
        throw "Email or logging failures were not isolated from registration."
    }
    $passed++
    Write-Host "[PASS] Log failure prevents email registration" -ForegroundColor Green
    Write-Host "[PASS] Email processing errors do not stop later emails" `
        -ForegroundColor Green
    $passed++

    $script:cycleEmails = @(
        $script:cycleEmails[0],
        $script:cycleEmails[2]
    )
    $retryCycle = Invoke-MonitoringCycle `
        -Inbox "mock-inbox" `
        -Configuration ([PSCustomObject]@{}) `
        -ProjectRoot $testRoot `
        -Limit 5 `
        -AlertCache $alertCache

    if (
        $retryCycle.Processed -ne 1 -or
        $retryCycle.DuplicatesSkipped -ne 1 -or
        $script:alertsGenerated -ne 2 -or
        $script:registrations -ne 2
    ) {
        throw (
            "Retry generated a duplicate alert or reprocessed a registered email. " +
            "Processed=$($retryCycle.Processed); Duplicates=$($retryCycle.DuplicatesSkipped); " +
            "Alerts=$($script:alertsGenerated); Registrations=$($script:registrations)"
        )
    }
    $passed++
    Write-Host "[PASS] Logging retry reuses local alert and skips registered email" `
        -ForegroundColor Green

    Write-Host "`nError handling tests passed: $passed" -ForegroundColor Green
}
finally {
    if (Test-Path -LiteralPath $testRoot) {
        Remove-Item -LiteralPath $testRoot -Recurse -Force
    }
}
