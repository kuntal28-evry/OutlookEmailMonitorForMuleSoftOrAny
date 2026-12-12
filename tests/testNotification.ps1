$ErrorActionPreference = "Stop"
$projectRoot = Split-Path -Parent $PSScriptRoot
$testRoot = Join-Path ([System.IO.Path]::GetTempPath()) (
    "OutlookEmailMonitor-Notification-" + [guid]::NewGuid().ToString()
)
$configDirectory = Join-Path $testRoot "config"
$passed = 0
$failed = 0

function Test-Result {
    param(
        [string]$Name,
        [bool]$Condition
    )

    if ($Condition) {
        Write-Host "[PASS] $Name" -ForegroundColor Green
        $script:passed++
    }
    else {
        Write-Host "[FAIL] $Name" -ForegroundColor Red
        $script:failed++
    }
}

try {
    New-Item -ItemType Directory -Path $configDirectory -Force |
        Out-Null

    @'
{
  "senders": [
    {
      "id": "SENDER001",
      "email": "monitor@example.test",
      "enabled": true
    }
  ]
}
'@ | Set-Content -LiteralPath (Join-Path $configDirectory "senders.json") `
        -Encoding UTF8

    @'
{
  "rules": [
    {
      "id": "RULE001",
      "senderId": "SENDER001",
      "enabled": true,
      "failureConditions": ["Job execution failed"],
      "successConditions": ["Job completed successfully"],
      "recoveryConditions": ["Retry succeeded"],
      "finalSuccessConditions": [],
      "finalFailureConditions": []
    }
  ]
}
'@ | Set-Content -LiteralPath (Join-Path $configDirectory "rules.json") `
        -Encoding UTF8

    @'
{
  "templates": [
    {
      "id": "TEMPLATE001",
      "enabled": true,
      "subject": "[MONITORING ALERT] {Status} - {JobName}",
      "body": "Classification: {Status}\nMatched Failure Condition: {FailureCondition}\nRecovery Information: {RecoveryStatus}\n"
    }
  ]
}
'@ | Set-Content -LiteralPath (Join-Path $configDirectory "templates.json") `
        -Encoding UTF8

    . (Join-Path $projectRoot "src\engine\ruleEngine.ps1")
    . (Join-Path $projectRoot "src\engine\classifier.ps1")
    . (Join-Path $projectRoot "src\actions\notification.ps1")

    $configuration = Get-MonitoringConfiguration -ProjectRoot $testRoot
    $senderEmail = "monitor@example.test"
    $rules = @(
        Get-ApplicableRules `
            -SenderEmail $senderEmail `
            -Configuration $configuration
    )

    Write-Host "`nStarting Notification Tests..." -ForegroundColor Cyan

    $failureEmail = [PSCustomObject]@{
        SenderEmailAddress = $senderEmail
        Subject = "[QA] Synthetic Job Execution Failed"
        ReceivedTime = Get-Date
        Body = "The synthetic job execution has failed."
    }

    $failureClassification = Get-EmailClassification `
        -Email $failureEmail `
        -Rules $rules

    $failureAlert = New-FailureAlert `
        -Email $failureEmail `
        -Classification $failureClassification `
        -JobName "SyntheticJob" `
        -ProjectRoot $testRoot

    Test-Result `
        -Name "Failure alert generated" `
        -Condition ($null -ne $failureAlert)

    Test-Result `
        -Name "Alert classification is FAILURE" `
        -Condition ($failureAlert.Body -match "Classification: FAILURE")

    Test-Result `
        -Name "Matched failure condition populated" `
        -Condition ($failureAlert.Body -match "Matched Failure Condition: .+")

    Test-Result `
        -Name "Alert is not automatically sent" `
        -Condition ($failureAlert.Sent -eq $false)

    $successEmail = [PSCustomObject]@{
        SenderEmailAddress = $senderEmail
        Subject = "Synthetic Job Completed"
        ReceivedTime = Get-Date
        Body = "Job completed successfully."
    }
    $successClassification = Get-EmailClassification `
        -Email $successEmail `
        -Rules $rules
    $successBlocked = $false
    try {
        New-FailureAlert `
            -Email $successEmail `
            -Classification $successClassification `
            -JobName "SyntheticJob" `
            -ProjectRoot $testRoot |
            Out-Null
    }
    catch {
        $successBlocked = $true
    }
    Test-Result `
        -Name "SUCCESS failure alert blocked" `
        -Condition $successBlocked

    $unknownEmail = [PSCustomObject]@{
        SenderEmailAddress = $senderEmail
        Subject = "Synthetic Job Status Update"
        ReceivedTime = Get-Date
        Body = "Processing information is available."
    }
    $unknownClassification = Get-EmailClassification `
        -Email $unknownEmail `
        -Rules $rules
    $unknownBlocked = $false
    try {
        New-FailureAlert `
            -Email $unknownEmail `
            -Classification $unknownClassification `
            -JobName "SyntheticJob" `
            -ProjectRoot $testRoot |
            Out-Null
    }
    catch {
        $unknownBlocked = $true
    }
    Test-Result `
        -Name "UNKNOWN failure alert blocked" `
        -Condition $unknownBlocked

    Write-Host "`n--------------------------------"
    Write-Host "NOTIFICATION TEST SUMMARY"
    Write-Host "--------------------------------"
    Write-Host "Total tests :" ($passed + $failed)
    Write-Host "Passed      :" $passed
    Write-Host "Failed      :" $failed

    if ($failed -gt 0) {
        throw "Notification tests failed."
    }

    Write-Host "`nAll notification tests passed!" -ForegroundColor Green
}
finally {
    if (Test-Path -LiteralPath $testRoot) {
        Remove-Item -LiteralPath $testRoot -Recurse -Force
    }
}
