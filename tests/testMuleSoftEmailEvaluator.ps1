$ErrorActionPreference = "Stop"
$projectRoot = Split-Path -Parent $PSScriptRoot
. (Join-Path $projectRoot "src\email\muleSoftEmailEvaluator.ps1")

$script:passed = 0

function Assert-MuleSoftTest {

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


function New-SyntheticSuccessEmail {

    param(
        [string]$Total,
        [string]$Successful,
        [string]$Failed,
        [string]$Subject = "MuleSoft success notification - SyntheticApplication"
    )

    $body = @(
        "Application Name: SyntheticApplication"
        "Start Time: 2026-12-11 20:00:00"
        "End Time: 2026-12-11 20:05:00"
    )
    if ($null -ne $Total) {
        $body += "Total Number of records: $Total"
    }
    if ($null -ne $Successful) {
        $body += "Number of Successful records: $Successful"
    }
    if ($null -ne $Failed) {
        $body += "Number of Failed records: $Failed"
    }
    return [PSCustomObject]@{
        Subject = $Subject
        Body = $body -join "`n"
    }
}


function New-SyntheticAlert {

    param(
        [string]$ErrorCode,
        [string]$CorrelationId,
        [string]$FlowName = "synthetic-flow",
        [string]$ErrorMessage = "synthetic failure",
        [string]$ErrorDescription = "synthetic description",
        [string]$Subject = "MuleSoft Application Alert - SyntheticApplication",
        [switch]$OmitErrorCode
    )

    $body = @(
        "Environment: Test"
        "Application Name: SyntheticApplication"
    )
    if (-not $OmitErrorCode) {
        $body += "Error Code: $ErrorCode"
    }
    $body += @(
        "Correlation ID: $CorrelationId"
        "Flow Name: $FlowName"
        "Error Message: $ErrorMessage"
        "Error Description: $ErrorDescription"
    )
    return [PSCustomObject]@{
        Subject = $Subject
        Body = $body -join "`n"
    }
}


$fixturePath = Join-Path $PSScriptRoot "fixtures\muleSoftEmails.json"
$fixtures = Get-Content -LiteralPath $fixturePath -Raw | ConvertFrom-Json
$evaluatedFixtures = @(
    foreach ($fixture in $fixtures.fixtures) {
        Invoke-MuleSoftEmailEvaluation -Email ([PSCustomObject]@{
                Subject = $fixture.subject
                Body = $fixture.body
            })
    }
)

Assert-MuleSoftTest `
    -Condition (
        $fixtures.fixtures.Count -eq 5 -and
        $evaluatedFixtures.Count -eq 5 -and
        $evaluatedFixtures[0].Classification -eq "FAILURE" -and
        $evaluatedFixtures[0].EmailType -eq "MULESOFT_APPLICATION_ALERT" -and
        $evaluatedFixtures[0].ExtractedFields.Environment -eq "Production" -and
        $evaluatedFixtures[0].ExtractedFields.ErrorCode -eq "400"
    ) `
    -Name "Synthetic Application Alert fixture extracts fields and classifies error 400 as FAILURE"

Assert-MuleSoftTest `
    -Condition (
        $evaluatedFixtures[1].Classification -eq "FAILURE" -and
        $evaluatedFixtures[1].ExtractedFields.ErrorCode -eq "500" -and
        $evaluatedFixtures[1].ExtractedFields.FlowName -eq "[Flow Name]" -and
        $evaluatedFixtures[1].ExtractedFields.ErrorMessage -eq "[Error Message]" -and
        @($evaluatedFixtures[1].IncompleteFields).Count -eq 3
    ) `
    -Name "CRITICAL error 500 remains FAILURE with explicit incomplete-field placeholders"

Assert-MuleSoftTest `
    -Condition (
        $evaluatedFixtures[4].Classification -eq "FAILURE" -and
        $evaluatedFixtures[4].ExtractedFields.ErrorCode -eq "500" -and
        $evaluatedFixtures[4].ExtractedFields.FlowName -eq "CustomerSync" -and
        $evaluatedFixtures[4].ExtractedFields.ErrorMessage -eq
            "CustomerSync process failed during customer data synchronization." -and
        $evaluatedFixtures[4].ExtractedFields.ErrorDescription -eq
            "The application encountered an error while processing customer synchronization."
    ) `
    -Name "CustomerSync TEST fixture uses the numeric Error Code contract with a separate application identifier"

foreach ($errorCode in @("400", "500")) {
    $failureAlert = Invoke-MuleSoftEmailEvaluation -Email (
        New-SyntheticAlert `
            -ErrorCode $errorCode `
            -CorrelationId "corr-explicit-$errorCode"
    )
    Assert-MuleSoftTest `
        -Condition (
            $failureAlert.ExtractedFields.ErrorCode -eq $errorCode -and
            $failureAlert.Classification -eq "FAILURE"
        ) `
        -Name "Error Code $errorCode is extracted and classified FAILURE"
}

$missingErrorCode = Invoke-MuleSoftEmailEvaluation -Email (
    New-SyntheticAlert `
        -ErrorCode "" `
        -CorrelationId "corr-missing-code" `
        -Subject "MuleSoft Application Alert - SyntheticApplication Error Code: 500" `
        -OmitErrorCode
)
Assert-MuleSoftTest `
    -Condition (
        $null -eq $missingErrorCode.ExtractedFields.ErrorCode -and
        $missingErrorCode.Classification -eq "UNKNOWN"
    ) `
    -Name "Missing Error Code field classifies UNKNOWN"

Assert-MuleSoftTest `
    -Condition (
        $evaluatedFixtures[2].Classification -eq "PASS" -and
        $evaluatedFixtures[2].ExtractedFields.ApplicationName -eq "InventorySync" -and
        $evaluatedFixtures[2].ExtractedFields.StartTime -and
        $evaluatedFixtures[2].ExtractedFields.EndTime
    ) `
    -Name "Success-notification counts 13/13/0 classify PASS and extract run metadata"

Assert-MuleSoftTest `
    -Condition (
        $evaluatedFixtures[3].Classification -eq "FAILURE" -and
        $evaluatedFixtures[3].ExtractedFields.NumberOfFailedRecords -eq "2"
    ) `
    -Name "Success-notification counts 13/11/2 classify FAILURE"

$countScenarios = @(
    @{ Total = "13"; Successful = "11"; Failed = "2"; Expected = "FAILURE" },
    @{ Total = "13"; Successful = "12"; Failed = "1"; Expected = "FAILURE" },
    @{ Total = "13"; Successful = "13"; Failed = "0"; Expected = "PASS" },
    @{ Total = "13"; Successful = "11"; Failed = "0"; Expected = "FAILURE" },
    @{ Total = "013"; Successful = "013"; Failed = "0"; Expected = "PASS" },
    @{ Total = "0"; Successful = "0"; Failed = "0"; Expected = "UNKNOWN" }
)
foreach ($scenario in $countScenarios) {
    $result = Invoke-MuleSoftEmailEvaluation -Email (
        New-SyntheticSuccessEmail `
            -Total $scenario.Total `
            -Successful $scenario.Successful `
            -Failed $scenario.Failed
    )
    Assert-MuleSoftTest `
        -Condition ($result.Classification -eq $scenario.Expected) `
        -Name (
            "Counts {0}/{1}/{2} classify {3}" -f
            $scenario.Total,
            $scenario.Successful,
            $scenario.Failed,
            $scenario.Expected
        )
}

$missingCounts = Invoke-MuleSoftEmailEvaluation -Email (
    New-SyntheticSuccessEmail -Total $null -Successful "13" -Failed "0"
)
Assert-MuleSoftTest `
    -Condition (
        $missingCounts.Classification -eq "UNKNOWN" -and
        $missingCounts.Reason -like "*missing or invalid*"
    ) `
    -Name "Missing count fields classify UNKNOWN"

foreach ($invalid in @("-1", "1.5", "twelve", "999999999999999999999999")) {
    $invalidCounts = Invoke-MuleSoftEmailEvaluation -Email (
        New-SyntheticSuccessEmail `
            -Total "13" `
            -Successful $invalid `
            -Failed "0"
    )
    Assert-MuleSoftTest `
        -Condition ($invalidCounts.Classification -eq "UNKNOWN") `
        -Name "Invalid count '$invalid' classifies UNKNOWN"
}

$inconsistentCounts = Invoke-MuleSoftEmailEvaluation -Email (
    New-SyntheticSuccessEmail -Total "13" -Successful "12" -Failed "0"
)
Assert-MuleSoftTest `
    -Condition (
        $inconsistentCounts.Classification -eq "FAILURE" -and
        $inconsistentCounts.Reason -like "*inconsistent*"
    ) `
    -Name "Inconsistent count totals classify FAILURE"

$missingFlowAlert = Invoke-MuleSoftEmailEvaluation -Email (
    New-SyntheticAlert `
        -ErrorCode "400" `
        -CorrelationId "corr-missing-flow" `
        -FlowName "" `
        -ErrorDescription ""
)
Assert-MuleSoftTest `
    -Condition (
        $missingFlowAlert.Classification -eq "FAILURE" -and
        $null -eq $missingFlowAlert.ExtractedFields.FlowName -and
        $null -eq $missingFlowAlert.ExtractedFields.ErrorDescription
    ) `
    -Name "Missing Flow Name and Error Description do not block 400 failure classification"

$missingMessageAlert = Invoke-MuleSoftEmailEvaluation -Email (
    New-SyntheticAlert `
        -ErrorCode "500" `
        -CorrelationId "corr-missing-message" `
        -ErrorMessage ""
)
Assert-MuleSoftTest `
    -Condition (
        $missingMessageAlert.Classification -eq "FAILURE" -and
        $null -eq $missingMessageAlert.ExtractedFields.ErrorMessage
    ) `
    -Name "Missing Error Message does not block 500 failure classification"

$formattingAlertResults = @(
    foreach ($lineEnding in @("`r`n", "`n", "`r")) {
        $formattedBody = @(
            " Environment  :  Production "
            "Application Name :  SyntheticApplication"
            "Error   Code  :"
            " 500 "
            "Correlation Id: corr-formatting"
            "Flow Name: synthetic-flow"
            "Error Message: synthetic failure"
            "Error Description: synthetic description"
        ) -join $lineEnding
        Invoke-MuleSoftEmailEvaluation -Email ([PSCustomObject]@{
                Subject = "MuleSoft Application CRITICAL Alert - SyntheticApplication"
                Body = $formattedBody
            })
    }
)
Assert-MuleSoftTest `
    -Condition (
        $formattingAlertResults.Count -eq 3 -and
        @(
            $formattingAlertResults |
                Where-Object {
                    $_.Classification -ne "FAILURE" -or
                    $_.ExtractedFields.ErrorCode -ne "500" -or
                    $_.ExtractedFields.Environment -ne "Production" -or
                    $_.CorrelationId -ne "corr-formatting"
                }
        ).Count -eq 0
    ) `
    -Name "CRLF, LF, CR, expanded label whitespace, and wrapped values extract a 500 failure"

$htmlTableAlert = Invoke-MuleSoftEmailEvaluation -Email ([PSCustomObject]@{
        Subject = "MuleSoft Application Alert - SyntheticApplication"
        Body = '<html><body><table><tr><td><strong>Environment:</strong></td><td>Production</td></tr><tr><td><b>Application Name</b></td><td>SyntheticApplication</td></tr><tr><td><b>Error Code:</b></td><td>500</td></tr><tr><td>Correlation Id:</td><td>corr-html</td></tr><tr><td>Flow Name:</td><td>synthetic-flow</td></tr><tr><td>Error Message:</td><td>synthetic failure</td></tr><tr><td>Error Description:</td><td>synthetic description</td></tr></table></body></html>'
    })
Assert-MuleSoftTest `
    -Condition (
        $htmlTableAlert.Classification -eq "FAILURE" -and
        $htmlTableAlert.ExtractedFields.ErrorCode -eq "500" -and
        $htmlTableAlert.ExtractedFields.Environment -eq "Production" -and
        $htmlTableAlert.CorrelationId -eq "corr-html"
    ) `
    -Name "Outlook-like HTML table markup still extracts labeled alert fields"

$markdownAlert = Invoke-MuleSoftEmailEvaluation -Email ([PSCustomObject]@{
        Subject = "MuleSoft Application Alert - SyntheticApplication"
        Body = @(
            "**Environment** ： Production"
            "- **Application Name**: SyntheticApplication"
            "**Error Code** : 500"
            "CorrelationId: corr-markdown"
        ) -join "`n"
    })
Assert-MuleSoftTest `
    -Condition (
        $markdownAlert.Classification -eq "FAILURE" -and
        $markdownAlert.ExtractedFields.ErrorCode -eq "500" -and
        $markdownAlert.CorrelationId -eq "corr-markdown"
    ) `
    -Name "Markdown labels, full-width colons, and configured label aliases are supported"

$subjectApplicationEmail = Invoke-MuleSoftEmailEvaluation -Email ([PSCustomObject]@{
        Subject = "[TEST] MuleSoft Application Notification:Successfully Completed Exception Tracking process (anb-ncino-del)"
        Body = @(
            "Total Number of records: 13"
            "Number of Successful records: 13"
            "Number of Failed records: 0"
        ) -join "`n"
    })
Assert-MuleSoftTest `
    -Condition (
        $subjectApplicationEmail.Classification -eq "PASS" -and
        $subjectApplicationEmail.Application -eq "anb-ncino-del" -and
        $subjectApplicationEmail.ExtractedFields.ApplicationName -eq "anb-ncino-del" -and
        @(
            $subjectApplicationEmail.IncompleteFields |
                Where-Object { $_ -eq "ApplicationName" }
        ).Count -eq 0
    ) `
    -Name "Success subject suffix supplies Application Name when the body omits it"

$subjectApplicationAlert = Invoke-MuleSoftEmailEvaluation -Email ([PSCustomObject]@{
        Subject = "[TEST] MuleSoft Application Alert: Error in ARP SMS SFTP flow (anb-arp-sms-del)"
        Body = @(
            "Error Code: 500"
            "Correlation ID: corr-subject-app"
        ) -join "`n"
    })
Assert-MuleSoftTest `
    -Condition (
        $subjectApplicationAlert.Classification -eq "FAILURE" -and
        $subjectApplicationAlert.Application -eq "anb-arp-sms-del" -and
        $subjectApplicationAlert.ExtractedFields.ApplicationName -eq "anb-arp-sms-del"
    ) `
    -Name "Application alert subject suffix supplies Application Name when the body omits it"

$unlabelledBody = "Synthetic text with no configured body field labels."
$unlabelledAlert = Invoke-MuleSoftEmailEvaluation -Email ([PSCustomObject]@{
        Subject = "[TEST] MuleSoft Application Alert: Synthetic alert (synthetic-app)"
        Body = $unlabelledBody
    })
Assert-MuleSoftTest `
    -Condition (
        $unlabelledBody.Length -gt 0 -and
        $unlabelledAlert.Classification -eq "UNKNOWN" -and
        $unlabelledAlert.Application -eq "synthetic-app" -and
        $null -eq $unlabelledAlert.ExtractedFields.Environment -and
        $null -eq $unlabelledAlert.ExtractedFields.ErrorCode -and
        $null -eq $unlabelledAlert.ExtractedFields.CorrelationId -and
        $null -eq $unlabelledAlert.ExtractedFields.FlowName -and
        $null -eq $unlabelledAlert.ExtractedFields.ErrorMessage -and
        $null -eq $unlabelledAlert.ExtractedFields.ErrorDescription
    ) `
    -Name "Non-empty body without configured labels remains UNKNOWN while subject application is retained"

foreach ($invalidCode in @("", "abc", "2000", "40")) {
    $invalidAlert = Invoke-MuleSoftEmailEvaluation -Email (
        New-SyntheticAlert `
            -ErrorCode $invalidCode `
            -CorrelationId ("corr-invalid-" + [guid]::NewGuid().ToString("N"))
    )
    Assert-MuleSoftTest `
        -Condition ($invalidAlert.Classification -eq "UNKNOWN") `
        -Name "Missing or invalid error code '$invalidCode' classifies UNKNOWN"
}

$nonFailureAlert = Invoke-MuleSoftEmailEvaluation -Email (
    New-SyntheticAlert -ErrorCode "200" -CorrelationId "corr-200"
)
Assert-MuleSoftTest `
    -Condition ($nonFailureAlert.Classification -eq "UNKNOWN") `
    -Name "An error alert with a non-failure code is never inferred as PASS"

$sameSubjectFirst = Invoke-MuleSoftEmailEvaluation -Email (
    New-SyntheticAlert `
        -ErrorCode "400" `
        -CorrelationId "corr-separate-1"
)
$sameSubjectSecond = Invoke-MuleSoftEmailEvaluation -Email (
    New-SyntheticAlert `
        -ErrorCode "400" `
        -CorrelationId "corr-separate-2"
)
Assert-MuleSoftTest `
    -Condition (
        $sameSubjectFirst.ExtractedFields.Subject -eq
            $sameSubjectSecond.ExtractedFields.Subject -and
        $sameSubjectFirst.CorrelationId -ne $sameSubjectSecond.CorrelationId -and
        $sameSubjectFirst.CorrelationId -eq "corr-separate-1" -and
        $sameSubjectSecond.CorrelationId -eq "corr-separate-2"
    ) `
    -Name "Same-subject alerts with different correlation IDs remain separate events"

$unknownEmail = Invoke-MuleSoftEmailEvaluation -Email ([PSCustomObject]@{
        Subject = "Synthetic unrelated message"
        Body = "Application Name: Synthetic"
    })
Assert-MuleSoftTest `
    -Condition (
        $unknownEmail.EmailType -eq "UNKNOWN" -and
        $unknownEmail.Classification -eq "UNKNOWN"
    ) `
    -Name "Unrecognized email format classifies UNKNOWN"

$allEvaluations = @($evaluatedFixtures) + @(
    $missingCounts,
    $inconsistentCounts,
    $missingFlowAlert,
    $missingMessageAlert,
    $htmlTableAlert,
    $markdownAlert,
    $subjectApplicationEmail,
    $nonFailureAlert,
    $sameSubjectFirst
)
Assert-MuleSoftTest `
    -Condition (
        @($allEvaluations | Where-Object {
                [string]::IsNullOrWhiteSpace($_.EvaluatedAt) -or
                [string]::IsNullOrWhiteSpace($_.EmailType) -or
                $null -eq $_.ExtractedFields
            }).Count -eq 0 -and
        -not ($allEvaluations | ConvertTo-Json -Depth 10).Contains("Body")
    ) `
    -Name "Evaluations include type, extracted fields, reason, and timestamp without email bodies"

Write-Host ""
Write-Host "MuleSoft email evaluator tests passed: $script:passed"
