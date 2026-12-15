$ErrorActionPreference = "Stop"
$projectRoot = Split-Path -Parent $PSScriptRoot
$script:passed = 0


function Assert-CustomerSyncErrorTest {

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


function Get-CustomerSyncErrorTestResult {

    param(
        [Parameter(Mandatory = $true)]
        [string]$Body
    )

    $fields = Get-GeneralEmailExtractedFields -Body $Body
    $email = [PSCustomObject]@{
        Subject = "Synthetic CustomerSync test"
        Body = $Body
        SourceId = "customer-sync"
        ExtractedFields = $fields
    }
    $classification = Get-EmailClassification `
        -Email $email `
        -Rules $script:customerSyncRules
    return [PSCustomObject]@{
        Fields = $fields
        Classification = $classification
        ErrorCategory = Get-GeneralEmailErrorCategory `
            -ExtractedFields $fields `
            -ClassificationStatus $classification.Status
    }
}


. (Join-Path $projectRoot "scripts\runSingleEmailValidation.ps1")
$configuration = Get-GeneralMonitoringConfiguration -ProjectRoot $projectRoot
$customerSyncSource = @(
    $configuration.Sources |
        Where-Object { [string]$_.id -eq "customer-sync" -and $_.enabled -eq $true }
) | Select-Object -First 1
if ($null -eq $customerSyncSource) {
    throw "The enabled synthetic-test CustomerSync source was not found."
}
$testSender = @(
    $customerSyncSource.senderMatch.addresses |
        Where-Object { $_.enabled -eq $true }
) | Select-Object -First 1
if ($null -eq $testSender) {
    throw "The configured CustomerSync sender allowlist is empty."
}
$script:customerSyncRules = @(
    Get-ApplicableRules `
        -SenderEmail ([string]$testSender.email) `
        -Configuration $configuration
)

$requiredCodes = @(
    400, 401, 403, 404, 409, 422, 429,
    500, 501, 502, 503, 504, 507, 508, 511
)
foreach ($code in $requiredCodes) {
    $result = Get-CustomerSyncErrorTestResult -Body "Error Code: $code"
    $expectedCategory = if ($code -lt 500) { "Client Error" } else { "Server Error" }
    Assert-CustomerSyncErrorTest `
        -Condition (
            $result.Classification.Status -eq "FAILURE" -and
            $result.Fields.HttpStatusCode -eq [string]$code -and
            $result.Fields.ErrorCodeCategory -eq $expectedCategory
        ) `
        -Name "HTTP $code is retained and classified in the correct category"
}

foreach ($code in 100..599) {
    $result = Get-CustomerSyncErrorTestResult -Body "HTTP Status Code: $code"
    $expectedStatus = if ($code -ge 400) { "FAILURE" } else { "UNKNOWN" }
    $expectedCategory = if ($code -lt 400) {
        "Non-failure HTTP status"
    }
    elseif ($code -lt 500) {
        "Client Error"
    }
    else {
        "Server Error"
    }
    if (
        $result.Classification.Status -ne $expectedStatus -or
        $result.Fields.HttpStatusCode -ne [string]$code -or
        $result.Fields.ErrorCodeCategory -ne $expectedCategory
    ) {
        throw "FAILED: HTTP status range classification for $code"
    }
}
Assert-CustomerSyncErrorTest `
    -Condition $true `
    -Name "All HTTP status codes 100 through 599 preserve their code and category"

foreach ($code in @(200, 302)) {
    $result = Get-CustomerSyncErrorTestResult -Body "HTTP Status: $code"
    Assert-CustomerSyncErrorTest `
        -Condition (
            $result.Classification.Status -eq "UNKNOWN" -and
            $result.Fields.HttpStatusCode -eq [string]$code
        ) `
        -Name "HTTP $code is not classified as a failure from the code alone"
}

foreach ($case in @(
        @{ Label = "Error Code"; Value = "503"; ExpectedKind = "Server Error" },
        @{ Label = "HTTP Status Code"; Value = "429"; ExpectedKind = "Client Error" },
        @{ Label = "HTTP Status"; Value = "502"; ExpectedKind = "Server Error" },
        @{ Label = "Status Code"; Value = "409"; ExpectedKind = "Client Error" },
        @{ Label = "Response Code"; Value = "504"; ExpectedKind = "Server Error" }
    )) {
    $result = Get-CustomerSyncErrorTestResult `
        -Body ("{0} : {1}" -f $case.Label, $case.Value)
    Assert-CustomerSyncErrorTest `
        -Condition (
            $result.Fields.ErrorCode -eq $case.Value -and
            $result.Fields.ErrorCodeCategory -eq $case.ExpectedKind -and
            $result.Classification.Status -eq "FAILURE"
        ) `
        -Name ("Label variation '{0}' is extracted and classified" -f $case.Label)
}

$applicationCode = "CSYNC-ERR-00042-SEGMENT-EXTRA"
$applicationOnly = Get-CustomerSyncErrorTestResult `
    -Body ("Application Error Code: {0}" -f $applicationCode)
Assert-CustomerSyncErrorTest `
    -Condition (
        $applicationOnly.Fields.ErrorCode -eq $applicationCode -and
        $applicationOnly.Fields.ErrorCodeCategory -eq "Application-specific" -and
        $applicationOnly.Classification.Status -eq "UNKNOWN"
    ) `
    -Name "Application-specific identifiers are preserved and do not imply HTTP failure"

$applicationWithFailure = Get-CustomerSyncErrorTestResult `
    -Body ("Application Error Code: {0}`nStatus: FAILURE" -f $applicationCode)
Assert-CustomerSyncErrorTest `
    -Condition (
        $applicationWithFailure.Classification.Status -eq "FAILURE" -and
        $applicationWithFailure.ErrorCategory -eq "Application Error"
    ) `
    -Name "Application-specific identifiers become an error category only with explicit failure"

$leadingZero = Get-CustomerSyncErrorTestResult -Body "Error Code: 0400"
Assert-CustomerSyncErrorTest `
    -Condition (
        $leadingZero.Fields.ErrorCode -eq "0400" -and
        $leadingZero.Fields.HttpStatusCode -eq "" -and
        $leadingZero.Classification.Status -eq "UNKNOWN"
    ) `
    -Name "Leading zeros are retained without treating a four-digit application code as HTTP"

$malformedHttp = Get-CustomerSyncErrorTestResult -Body "HTTP Status Code: 60O"
Assert-CustomerSyncErrorTest `
    -Condition (
        $malformedHttp.Fields.ErrorCode -eq "60O" -and
        $malformedHttp.Fields.ErrorCodeValidationStatus -eq "Invalid HTTP status code" -and
        $malformedHttp.Classification.Status -eq "UNKNOWN"
    ) `
    -Name "Malformed HTTP values receive a validation status and do not classify as failures"

$unrelatedIds = Get-CustomerSyncErrorTestResult `
    -Body "Correlation ID: 500`nJob ID: 400`nCode: 404"
Assert-CustomerSyncErrorTest `
    -Condition (
        [string]::IsNullOrWhiteSpace($unrelatedIds.Fields.ErrorCode) -and
        $unrelatedIds.Classification.Status -eq "UNKNOWN"
    ) `
    -Name "Correlation IDs, job IDs, and unqualified Code labels are not treated as HTTP errors"

foreach ($status in @("FAILURE", "FAILED", "ERROR", "ABORTED")) {
    foreach ($code in @(400, 500)) {
        $result = Get-CustomerSyncErrorTestResult `
            -Body "Status: $status`nError Code: $code"
        Assert-CustomerSyncErrorTest `
            -Condition ($result.Classification.Status -eq "FAILURE") `
            -Name "Explicit $status with HTTP $code is a final failure"
    }
}

$arbitraryNumber = Get-CustomerSyncErrorTestResult `
    -Body "Application Error Code: 700`nCorrelation ID: 500"
Assert-CustomerSyncErrorTest `
    -Condition (
        $arbitraryNumber.Fields.ErrorCode -eq "700" -and
        $arbitraryNumber.Classification.Status -eq "UNKNOWN"
    ) `
    -Name "An arbitrary numeric application code alone does not classify as failure"

$configuredFailure = Get-CustomerSyncErrorTestResult `
    -Body "Job execution failed."
Assert-CustomerSyncErrorTest `
    -Condition ($configuredFailure.Classification.Status -eq "FAILURE") `
    -Name "Existing configured failure phrases continue to classify"

$recovered = Get-CustomerSyncErrorTestResult `
    -Body "Error Code: 500`nRetry succeeded."
Assert-CustomerSyncErrorTest `
    -Condition (
        $recovered.Classification.Status -eq "UNKNOWN" -and
        $recovered.Classification.Reason -match "Recovery was mentioned"
    ) `
    -Name "Recovery precedence remains above ordinary HTTP failure classification"

$negatedPhrase = Get-CustomerSyncErrorTestResult `
    -Body "No Job execution failed."
Assert-CustomerSyncErrorTest `
    -Condition ($negatedPhrase.Classification.Status -eq "UNKNOWN") `
    -Name "Existing negation handling remains unchanged"

$finalSuccess = Get-CustomerSyncErrorTestResult `
    -Body "Error Code: 500`nFinal Status: SUCCESS"
Assert-CustomerSyncErrorTest `
    -Condition (
        $finalSuccess.Classification.Status -eq "SUCCESS" -and
        $finalSuccess.Classification.Reason -eq "An explicit final success condition matched."
    ) `
    -Name "Explicit final success continues to override ordinary HTTP failure"

$finalConflict = Get-CustomerSyncErrorTestResult `
    -Body "Status: FAILURE`nFinal Status: SUCCESS"
Assert-CustomerSyncErrorTest `
    -Condition (
        $finalConflict.Classification.Status -eq "UNKNOWN" -and
        $finalConflict.Classification.Reason -match "Conflicting final"
    ) `
    -Name "Conflicting final statuses remain UNKNOWN"

foreach ($messageLabel in @(
        "Error Message",
        "Failure Reason",
        "Exception Message",
        "Response Message"
    )) {
    $result = Get-CustomerSyncErrorTestResult `
        -Body ("{0}: explicit message`nError Description: <unsafe>&" -f $messageLabel)
    Assert-CustomerSyncErrorTest `
        -Condition (
            $result.Fields.ErrorMessage -eq "explicit message" -and
            $result.Fields.ErrorDescription -eq "<unsafe>&"
        ) `
        -Name ("'{0}' and Error Description values are extracted without invention" -f $messageLabel)
}

$missingCode = Get-CustomerSyncErrorTestResult -Body "Status: FAILURE"
Assert-CustomerSyncErrorTest `
    -Condition (
        $missingCode.Fields.ErrorCodeValidationStatus -eq "Not captured" -and
        $missingCode.Classification.Status -eq "FAILURE"
    ) `
    -Name "A missing code remains Not captured while explicit failure status is honored"

Write-Host "`nCustomerSync error classification tests passed: $script:passed"
