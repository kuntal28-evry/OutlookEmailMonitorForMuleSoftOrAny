$ErrorActionPreference = "Stop"
$projectRoot = Split-Path -Parent $PSScriptRoot
. (Join-Path $projectRoot "src\reporting\muleSoftEvaluationReporting.ps1")

$script:passed = 0

function Assert-MuleSoftReportTest {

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


function New-SyntheticMuleSoftValidationResult {

    param(
        [string]$Classification,
        [string]$Fingerprint,
        [string]$EvaluatedAt,
        [switch]$MissingOptionalFields
    )

    if ($MissingOptionalFields) {
        return [PSCustomObject]@{
            Subject = $null
            ReceivedTime = $null
            TargetIdentifierSha256 = $Fingerprint
            ProductionFilesUnchanged = $true
            Evaluation = [PSCustomObject]@{
                Application = $null
                EmailType = "MULESOFT_SUCCESS_NOTIFICATION"
                Classification = $Classification
                Reason = "Synthetic optional values are unavailable."
                CorrelationId = $null
                EvaluatedAt = $EvaluatedAt
                ExtractedFields = $null
                IncompleteFields = $null
            }
        }
    }

    $subject = if ($Classification -eq "PASS") {
        'Alert, "A" & <tag>'
    }
    else {
        "Synthetic $Classification result"
    }
    $reason = if ($Classification -eq "FAILURE") {
        "=SUM(1,1)"
    }
    else {
        "Synthetic <reason> & detail"
    }

    return [PSCustomObject]@{
        Subject = $subject
        ReceivedTime = "2026-12-12T14:15:16.1234567+05:30"
        TargetIdentifierSha256 = $Fingerprint
        ProductionFilesUnchanged = $true
        Evaluation = [PSCustomObject]@{
            Application = "SyntheticApp & <node>"
            EmailType = if ($Classification -eq "FAILURE") {
                "MULESOFT_APPLICATION_ALERT"
            }
            else {
                "MULESOFT_SUCCESS_NOTIFICATION"
            }
            Classification = $Classification
            Reason = $reason
            CorrelationId = "corr,`"synthetic`""
            EvaluatedAt = $EvaluatedAt
            ExtractedFields = [PSCustomObject]@{
                ApplicationName = "SyntheticApp & <node>"
                ErrorCode = if ($Classification -eq "FAILURE") { "500" } else { $null }
                ErrorMessage = "Synthetic detail with <tag> & quote `"value`". user@example.test password=SensitivePassword123"
                Subject = "Do not duplicate this subject in extracted fields."
                Body = "COMPLETE_BODY_SENTINEL_MUST_NOT_BE_REPORTED"
            }
            IncompleteFields = if ($Classification -eq "UNKNOWN") {
                @("TotalNumberOfRecords", "NumberOfFailedRecords")
            }
            else {
                @()
            }
        }
    }
}


function Get-MuleSoftReportTestSnapshot {

    param(
        [Parameter(Mandatory = $true)]
        [string]$Root
    )

    $snapshot = [System.Collections.Generic.SortedDictionary[string, string]]::new(
        [System.StringComparer]::OrdinalIgnoreCase
    )
    foreach ($directoryName in @("state", "logs", "reports")) {
        $directory = Join-Path $Root $directoryName
        if (Test-Path -LiteralPath $directory -PathType Container) {
            foreach ($file in Get-ChildItem `
                    -LiteralPath $directory `
                    -File `
                    -Recurse `
                    -Force) {
                $snapshot[$file.FullName] = (Get-FileHash `
                        -LiteralPath $file.FullName `
                        -Algorithm SHA256).Hash
            }
        }
    }
    return $snapshot
}


function Test-MuleSoftReportSnapshotPreserved {

    param(
        [System.Collections.Generic.IDictionary[string, string]]$Before,
        [System.Collections.Generic.IDictionary[string, string]]$After
    )

    foreach ($path in $Before.Keys) {
        if (
            -not $After.ContainsKey($path) -or
            $Before[$path] -ne $After[$path]
        ) {
            return $false
        }
    }
    return $true
}


$tempRoot = Join-Path `
    ([System.IO.Path]::GetTempPath()) `
    ("OutlookEmailMonitor-MuleSoftReporting-" + [guid]::NewGuid().ToString("N"))
$historicalRoot = Join-Path $tempRoot "history-failure"

try {
    foreach ($directory in @("state", "logs", "reports")) {
        New-Item `
            -ItemType Directory `
            -Path (Join-Path $tempRoot $directory) `
            -Force |
            Out-Null
    }
    foreach ($relativePath in @(
            "state\processedEmails.json",
            "logs\monitoring-sentinel.jsonl",
            "reports\historical-report.csv"
        )) {
        [System.IO.File]::WriteAllText(
            (Join-Path $tempRoot $relativePath),
            "PRESERVE_SYNTHETIC_SENTINEL:$relativePath",
            [System.Text.UTF8Encoding]::new($false)
        )
    }

    $baseline = Get-MuleSoftReportTestSnapshot -Root $tempRoot
    $evaluations = @(
        (New-SyntheticMuleSoftValidationResult `
            -Classification "PASS" `
            -Fingerprint ("A" * 64) `
            -EvaluatedAt "2026-12-12T08:45:12.1234567+00:00"),
        (New-SyntheticMuleSoftValidationResult `
            -Classification "FAILURE" `
            -Fingerprint ("B" * 64) `
            -EvaluatedAt "2026-12-12T04:15:12.7654321-04:00"),
        (New-SyntheticMuleSoftValidationResult `
            -Classification "UNKNOWN" `
            -Fingerprint ("C" * 64) `
            -EvaluatedAt "2026-12-12T08:45:13.1234567+00:00")
    )
    $report = Write-MuleSoftEvaluationReport `
        -ValidationResults $evaluations `
        -ProjectRoot $tempRoot

    Assert-MuleSoftReportTest `
        -Condition (
            $report.Generated -and
            $report.TotalEvaluatedEmails -eq 3 -and
            $report.DuplicateEvaluationsSkipped -eq 0 -and
            (Test-Path -LiteralPath $report.HtmlReportPath -PathType Leaf) -and
            (Test-Path -LiteralPath $report.CsvReportPath -PathType Leaf) -and
            (Test-Path -LiteralPath $report.HistoryPath -PathType Leaf) -and
            [System.IO.Path]::GetFileName($report.HtmlReportPath) -match
                "^MuleSoft_Evaluation_Report_\d{4}-\d{2}-\d{2}_\d{6}(?:_\d+)?\.html$"
        ) `
        -Name "One timestamped HTML report, CSV export, and JSONL history are generated"

    $html = Get-Content -LiteralPath $report.HtmlReportPath -Raw
    Assert-MuleSoftReportTest `
        -Condition (
            $html.Contains("Total evaluated emails</strong><br>3") -and
            $html.Contains("<strong>PASS</strong><br>1") -and
            $html.Contains("<strong>FAILURE</strong><br>1") -and
            $html.Contains("<strong>UNKNOWN</strong><br>1") -and
            $html.Contains("POC report") -and
            $html.Contains("ReceivedTime") -and
            $html.Contains("EvaluatedAt") -and
            $html.Contains("IncompleteFields") -eq $false -and
            $html.Contains("Missing fields") -and
            $html.Contains("Target fingerprint")
        ) `
        -Name "HTML contains POC notice, counts, timestamps, required fields, and detail table"

    Assert-MuleSoftReportTest `
        -Condition (
            $html.Contains("Alert, &quot;A&quot; &amp; &lt;tag&gt;") -and
            $html.Contains("SyntheticApp &amp; &lt;node&gt;") -and
            $html.Contains("[REDACTED_CREDENTIAL]") -and
            -not $html.Contains("SensitivePassword123") -and
            -not $html.Contains("user@example.test") -and
            -not $html.Contains("COMPLETE_BODY_SENTINEL_MUST_NOT_BE_REPORTED") -and
            -not $html.Contains("Do not duplicate this subject")
        ) `
        -Name "HTML data is escaped and complete body content is excluded"

    $csvRows = @(Import-Csv -LiteralPath $report.CsvReportPath)
    Assert-MuleSoftReportTest `
        -Condition (
            $csvRows.Count -eq 3 -and
            $csvRows[0].Subject -eq 'Alert, "A" & <tag>' -and
            $csvRows[0].Application -eq "SyntheticApp & <node>" -and
            $csvRows[0].CorrelationId -eq 'corr,"synthetic"' -and
            $csvRows[1].Reason -eq "'=SUM(1,1)"
        ) `
        -Name "CSV has one row per evaluation, quotes special characters, and guards formula cells"

    $historyLines = @(Get-Content -LiteralPath $report.HistoryPath)
    $historyRecords = @(
        foreach ($line in $historyLines) {
            ConvertFrom-Json -InputObject $line
        }
    )
    Assert-MuleSoftReportTest `
        -Condition (
            $historyLines.Count -eq 3 -and
            $historyRecords.Count -eq 3 -and
            $historyRecords[0].Classification -eq "PASS" -and
            $historyRecords[1].Classification -eq "FAILURE" -and
            $historyRecords[2].Classification -eq "UNKNOWN" -and
            $historyRecords[0].ProductionFilesUnchanged -eq $true -and
            $historyRecords[0].TargetIdentifierSha256 -eq ("A" * 64)
        ) `
        -Name "JSONL appends one sanitized structured record for each evaluation"

    Assert-MuleSoftReportTest `
        -Condition (
            $historyRecords[0].ReceivedTime -eq
                "2026-12-12T14:15:16.1234567+05:30" -and
            $historyRecords[1].EvaluatedAt -eq
                "2026-12-12T04:15:12.7654321-04:00" -and
            $historyRecords[0].ReportGeneratedAt -eq $report.ReportGeneratedAt -and
            $report.ReportGeneratedAt -match "[+-]00:00$"
        ) `
        -Name "Received, evaluated, and report timestamps preserve their supplied offsets"

    Assert-MuleSoftReportTest `
        -Condition (
            -not $historyRecords[0].ExtractedFields.PSObject.Properties["Subject"] -and
            -not $historyRecords[0].ExtractedFields.PSObject.Properties["Body"] -and
            -not $html.Contains("COMPLETE_BODY_SENTINEL_MUST_NOT_BE_REPORTED") -and
            -not (Get-Content -LiteralPath $report.CsvReportPath -Raw).Contains(
                "COMPLETE_BODY_SENTINEL_MUST_NOT_BE_REPORTED"
            ) -and
            -not (Get-Content -LiteralPath $report.HistoryPath -Raw).Contains(
                "COMPLETE_BODY_SENTINEL_MUST_NOT_BE_REPORTED"
            )
        ) `
        -Name "Body and duplicate subject properties are not included in report fields"

    $afterFirstWrite = Get-MuleSoftReportTestSnapshot -Root $tempRoot
    Assert-MuleSoftReportTest `
        -Condition (Test-MuleSoftReportSnapshotPreserved `
            -Before $baseline `
            -After $afterFirstWrite) `
        -Name "Existing state, logs, and historical report hashes remain unchanged"
    $newPaths = @(
        $afterFirstWrite.Keys |
            Where-Object { -not $baseline.ContainsKey($_) }
    )
    $mulesoftReportPrefix = Join-Path `
        $tempRoot `
        "reports\mulesoft-evaluations"
    Assert-MuleSoftReportTest `
        -Condition (
            $newPaths.Count -eq 3 -and
            @(
                $newPaths | Where-Object {
                    -not $_.StartsWith(
                        $mulesoftReportPrefix + [System.IO.Path]::DirectorySeparatorChar,
                        [System.StringComparison]::OrdinalIgnoreCase
                    )
                }
            ).Count -eq 0
        ) `
        -Name "New outputs are confined to the dedicated MuleSoft report directory"

    $duplicateResult = Write-MuleSoftEvaluationReport `
        -ValidationResults $evaluations `
        -ProjectRoot $tempRoot
    $afterDuplicate = Get-MuleSoftReportTestSnapshot -Root $tempRoot
    Assert-MuleSoftReportTest `
        -Condition (
            -not $duplicateResult.Generated -and
            $duplicateResult.DuplicateEvaluationsSkipped -eq 3 -and
            (Get-Content -LiteralPath $report.HistoryPath).Count -eq 3 -and
            (Test-MuleSoftReportSnapshotPreserved `
                -Before $afterFirstWrite `
                -After $afterDuplicate) -and
            $afterFirstWrite.Count -eq $afterDuplicate.Count
        ) `
        -Name "Repeated evaluation records are skipped without changing reports or history"

    $appendResult = New-SyntheticMuleSoftValidationResult `
        -Classification "PASS" `
        -Fingerprint ("A" * 64) `
        -EvaluatedAt "2026-12-12T08:46:12.1234567+00:00"
    $appendReport = Write-MuleSoftEvaluationReport `
        -ValidationResults @($evaluations[0], $appendResult) `
        -ProjectRoot $tempRoot
    $appendedHistory = @(Get-Content -LiteralPath $report.HistoryPath)
    Assert-MuleSoftReportTest `
        -Condition (
            $appendReport.Generated -and
            $appendReport.TotalEvaluatedEmails -eq 1 -and
            $appendReport.DuplicateEvaluationsSkipped -eq 1 -and
            $appendedHistory.Count -eq 4 -and
            @(
                for ($lineIndex = 0; $lineIndex -lt $historyLines.Count; $lineIndex++) {
                    if ($appendedHistory[$lineIndex] -ne $historyLines[$lineIndex]) {
                        $true
                    }
                }
            ).Count -eq 0
        ) `
        -Name "History is append-only and a mixed duplicate/new batch exports only the new evaluation"

    $missingRoot = Join-Path $tempRoot "missing-fields"
    New-Item -ItemType Directory -Path $missingRoot -Force | Out-Null
    $missingResult = New-SyntheticMuleSoftValidationResult `
        -Classification "UNKNOWN" `
        -Fingerprint ("D" * 64) `
        -EvaluatedAt "2026-12-12T08:47:12.1234567+00:00" `
        -MissingOptionalFields
    $missingReport = Write-MuleSoftEvaluationReport `
        -ValidationResults @($missingResult) `
        -ProjectRoot $missingRoot
    $missingHtml = Get-Content -LiteralPath $missingReport.HtmlReportPath -Raw
    $missingCsv = @(Import-Csv -LiteralPath $missingReport.CsvReportPath)
    Assert-MuleSoftReportTest `
        -Condition (
            $missingHtml.Contains("Unavailable") -and
            $missingCsv.Count -eq 1 -and
            $missingCsv[0].Subject -eq "Unavailable" -and
            $missingCsv[0].CorrelationId -eq "Unavailable" -and
            $missingCsv[0].ReceivedTime -eq "Unavailable" -and
            $missingCsv[0].ExtractedFields -eq "{}"
        ) `
        -Name "Missing optional evaluation fields are explicit and safely represented"

    $invalidResult = New-SyntheticMuleSoftValidationResult `
        -Classification "PASS" `
        -Fingerprint ("E" * 64) `
        -EvaluatedAt ""
    $missingTimestampRejected = $false
    try {
        Write-MuleSoftEvaluationReport `
            -ValidationResults @($invalidResult) `
            -ProjectRoot $missingRoot |
            Out-Null
    }
    catch [System.IO.InvalidDataException] {
        $missingTimestampRejected = $true
    }
    Assert-MuleSoftReportTest `
        -Condition $missingTimestampRejected `
        -Name "Missing required evaluation timestamp fails explicitly"

    $offsetlessResult = New-SyntheticMuleSoftValidationResult `
        -Classification "PASS" `
        -Fingerprint ("F" * 64) `
        -EvaluatedAt "2026-12-12T08:47:12.1234567"
    $offsetlessTimestampRejected = $false
    try {
        Write-MuleSoftEvaluationReport `
            -ValidationResults @($offsetlessResult) `
            -ProjectRoot $missingRoot |
            Out-Null
    }
    catch [System.IO.InvalidDataException] {
        $offsetlessTimestampRejected = $true
    }
    Assert-MuleSoftReportTest `
        -Condition $offsetlessTimestampRejected `
        -Name "Evaluation timestamps without an explicit UTC offset are rejected"

    $historyFailureDirectory = Join-Path `
        $historicalRoot `
        "reports\mulesoft-evaluations\MuleSoft_Evaluation_History.jsonl"
    New-Item -ItemType Directory -Path $historyFailureDirectory -Force |
        Out-Null
    $failureSentinel = Join-Path $historyFailureDirectory "preserve.txt"
    [System.IO.File]::WriteAllText(
        $failureSentinel,
        "PRESERVE_REPORT_FAILURE_SENTINEL",
        [System.Text.UTF8Encoding]::new($false)
    )
    $failureBefore = Get-MuleSoftReportTestSnapshot -Root $historicalRoot
    $reportFailureSurfaced = $false
    try {
        Write-MuleSoftEvaluationReport `
            -ValidationResults @($evaluations[0]) `
            -ProjectRoot $historicalRoot |
            Out-Null
    }
    catch [System.IO.IOException] {
        $reportFailureSurfaced = $true
    }
    $failureAfter = Get-MuleSoftReportTestSnapshot -Root $historicalRoot
    Assert-MuleSoftReportTest `
        -Condition (
            $reportFailureSurfaced -and
            (Test-MuleSoftReportSnapshotPreserved `
                -Before $failureBefore `
                -After $failureAfter) -and
            $failureBefore.Count -eq $failureAfter.Count
        ) `
        -Name "Report-generation failures surface and preserve existing files"

    $writeFailureRoot = Join-Path $tempRoot "history-write-failure"
    $writeFailureDirectory = Join-Path `
        $writeFailureRoot `
        "reports\mulesoft-evaluations"
    New-Item -ItemType Directory -Path $writeFailureDirectory -Force |
        Out-Null
    $writeFailureHistory = Join-Path `
        $writeFailureDirectory `
        "MuleSoft_Evaluation_History.jsonl"
    [System.IO.File]::WriteAllText(
        $writeFailureHistory,
        $historyLines[0] + [Environment]::NewLine,
        [System.Text.UTF8Encoding]::new($false)
    )
    $writeFailureBefore = Get-MuleSoftReportTestSnapshot `
        -Root $writeFailureRoot
    $historyLock = [System.IO.File]::Open(
        $writeFailureHistory,
        [System.IO.FileMode]::Open,
        [System.IO.FileAccess]::Read,
        [System.IO.FileShare]::Read
    )
    $atomicWriteFailureSurfaced = $false
    try {
        Write-MuleSoftEvaluationReport `
            -ValidationResults @($appendResult) `
            -ProjectRoot $writeFailureRoot |
            Out-Null
    }
    catch [System.IO.IOException] {
        $atomicWriteFailureSurfaced = $true
    }
    finally {
        $historyLock.Dispose()
    }
    $writeFailureAfter = Get-MuleSoftReportTestSnapshot `
        -Root $writeFailureRoot
    Assert-MuleSoftReportTest `
        -Condition (
            $atomicWriteFailureSurfaced -and
            (Test-MuleSoftReportSnapshotPreserved `
                -Before $writeFailureBefore `
                -After $writeFailureAfter) -and
            $writeFailureBefore.Count -eq $writeFailureAfter.Count
        ) `
        -Name "Atomic history commit failure preserves valid history and removes incomplete report outputs"

    $incompleteHistoryRoot = Join-Path $tempRoot "incomplete-history"
    $incompleteHistoryDirectory = Join-Path `
        $incompleteHistoryRoot `
        "reports\mulesoft-evaluations"
    New-Item -ItemType Directory -Path $incompleteHistoryDirectory -Force |
        Out-Null
    $incompleteHistoryPath = Join-Path `
        $incompleteHistoryDirectory `
        "MuleSoft_Evaluation_History.jsonl"
    $incompleteHistoryText = $historyLines[0] + [Environment]::NewLine +
        '{"RecordId":"EVAL-PARTIAL'
    [System.IO.File]::WriteAllText(
        $incompleteHistoryPath,
        $incompleteHistoryText,
        [System.Text.UTF8Encoding]::new($false)
    )
    $incompleteHistoryHash = (Get-FileHash `
            -LiteralPath $incompleteHistoryPath `
            -Algorithm SHA256).Hash
    $incompleteRecordRejected = $false
    try {
        Write-MuleSoftEvaluationReport `
            -ValidationResults @($appendResult) `
            -ProjectRoot $incompleteHistoryRoot |
            Out-Null
    }
    catch [System.IO.InvalidDataException] {
        $incompleteRecordRejected = $true
    }
    Assert-MuleSoftReportTest `
        -Condition (
            $incompleteRecordRejected -and
            (Get-FileHash `
                    -LiteralPath $incompleteHistoryPath `
                    -Algorithm SHA256).Hash -eq $incompleteHistoryHash -and
            @(Get-ChildItem `
                    -LiteralPath $incompleteHistoryDirectory `
                    -File).Count -eq 1
        ) `
        -Name "Incomplete JSONL records are rejected without changing valid history or creating reports"

    $malformedHistoryRoot = Join-Path $tempRoot "malformed-history"
    $malformedHistoryDirectory = Join-Path `
        $malformedHistoryRoot `
        "reports\mulesoft-evaluations"
    New-Item -ItemType Directory -Path $malformedHistoryDirectory -Force |
        Out-Null
    $malformedHistoryPath = Join-Path `
        $malformedHistoryDirectory `
        "MuleSoft_Evaluation_History.jsonl"
    [System.IO.File]::WriteAllText(
        $malformedHistoryPath,
        '{"RecordId":' + [Environment]::NewLine,
        [System.Text.UTF8Encoding]::new($false)
    )
    $malformedRecordRejected = $false
    try {
        Write-MuleSoftEvaluationReport `
            -ValidationResults @($appendResult) `
            -ProjectRoot $malformedHistoryRoot |
            Out-Null
    }
    catch [System.IO.InvalidDataException] {
        $malformedRecordRejected = $true
    }
    Assert-MuleSoftReportTest `
        -Condition (
            $malformedRecordRejected -and
            @(Get-ChildItem `
                    -LiteralPath $malformedHistoryDirectory `
                    -File).Count -eq 1
        ) `
        -Name "Malformed complete JSONL records are rejected before any report write"

    $duplicateHistoryRoot = Join-Path $tempRoot "duplicate-history"
    $duplicateHistoryDirectory = Join-Path `
        $duplicateHistoryRoot `
        "reports\mulesoft-evaluations"
    New-Item -ItemType Directory -Path $duplicateHistoryDirectory -Force |
        Out-Null
    $duplicateHistoryPath = Join-Path `
        $duplicateHistoryDirectory `
        "MuleSoft_Evaluation_History.jsonl"
    [System.IO.File]::WriteAllText(
        $duplicateHistoryPath,
        $historyLines[0] + [Environment]::NewLine +
        $historyLines[0] + [Environment]::NewLine,
        [System.Text.UTF8Encoding]::new($false)
    )
    $duplicateHistoryRejected = $false
    try {
        Write-MuleSoftEvaluationReport `
            -ValidationResults @($appendResult) `
            -ProjectRoot $duplicateHistoryRoot |
            Out-Null
    }
    catch [System.IO.InvalidDataException] {
        $duplicateHistoryRejected = $true
    }
    Assert-MuleSoftReportTest `
        -Condition (
            $duplicateHistoryRejected -and
            @(Get-ChildItem `
                    -LiteralPath $duplicateHistoryDirectory `
                    -File).Count -eq 1
        ) `
        -Name "Duplicate identities already present in history are treated as corruption"

    $invalidUtf8Root = Join-Path $tempRoot "invalid-utf8-history"
    $invalidUtf8Directory = Join-Path `
        $invalidUtf8Root `
        "reports\mulesoft-evaluations"
    New-Item -ItemType Directory -Path $invalidUtf8Directory -Force |
        Out-Null
    $invalidUtf8Path = Join-Path `
        $invalidUtf8Directory `
        "MuleSoft_Evaluation_History.jsonl"
    [System.IO.File]::WriteAllBytes(
        $invalidUtf8Path,
        [byte[]]@(255, 10)
    )
    $invalidUtf8Rejected = $false
    try {
        Write-MuleSoftEvaluationReport `
            -ValidationResults @($appendResult) `
            -ProjectRoot $invalidUtf8Root |
            Out-Null
    }
    catch [System.IO.InvalidDataException] {
        $invalidUtf8Rejected = $true
    }
    Assert-MuleSoftReportTest `
        -Condition (
            $invalidUtf8Rejected -and
            @(Get-ChildItem `
                    -LiteralPath $invalidUtf8Directory `
                    -File).Count -eq 1
        ) `
        -Name "Invalid UTF-8 history is rejected before any report write"

    $invalidSchemaRoot = Join-Path $tempRoot "invalid-schema-history"
    $invalidSchemaDirectory = Join-Path `
        $invalidSchemaRoot `
        "reports\mulesoft-evaluations"
    New-Item -ItemType Directory -Path $invalidSchemaDirectory -Force |
        Out-Null
    $invalidSchemaPath = Join-Path `
        $invalidSchemaDirectory `
        "MuleSoft_Evaluation_History.jsonl"
    [System.IO.File]::WriteAllText(
        $invalidSchemaPath,
        ('{"RecordId":"EVAL-' + ("A" * 64) + '"}') + [Environment]::NewLine,
        [System.Text.UTF8Encoding]::new($false)
    )
    $invalidSchemaRejected = $false
    try {
        Write-MuleSoftEvaluationReport `
            -ValidationResults @($appendResult) `
            -ProjectRoot $invalidSchemaRoot |
            Out-Null
    }
    catch [System.IO.InvalidDataException] {
        $invalidSchemaRejected = $true
    }
    Assert-MuleSoftReportTest `
        -Condition (
            $invalidSchemaRejected -and
            @(Get-ChildItem `
                    -LiteralPath $invalidSchemaDirectory `
                    -File).Count -eq 1
        ) `
        -Name "History records missing required schema fields are rejected"
}
finally {
    if (Test-Path -LiteralPath $tempRoot -PathType Container) {
        Remove-Item -LiteralPath $tempRoot -Recurse -Force
    }
}

Write-Host ""
Write-Host "MuleSoft evaluation reporting tests passed: $script:passed"
