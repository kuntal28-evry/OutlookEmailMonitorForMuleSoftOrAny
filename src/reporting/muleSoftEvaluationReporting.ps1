$script:MuleSoftEvaluationReportingProjectRoot = Split-Path -Parent (
    Split-Path -Parent $PSScriptRoot
)

. (Join-Path $PSScriptRoot "incidentReporting.ps1")


function Get-MuleSoftReportProperty {

    param(
        $InputObject,
        [Parameter(Mandatory = $true)]
        [string]$Name
    )

    if ($null -eq $InputObject) {
        return $null
    }

    if ($InputObject -is [System.Collections.IDictionary]) {
        if ($InputObject.Contains($Name)) {
            return $InputObject[$Name]
        }
        return $null
    }

    $property = $InputObject.PSObject.Properties[$Name]
    if ($null -eq $property) {
        return $null
    }

    return ,$property.Value
}


function ConvertTo-MuleSoftReportText {

    param(
        $Value,
        [string]$MissingValue = "Unavailable"
    )

    if ($null -eq $Value) {
        return $MissingValue
    }

    $text = [string]$Value
    if ([string]::IsNullOrWhiteSpace($text)) {
        return $MissingValue
    }

    $text = [regex]::Replace($text, "\r\n|\r|\n", " ")
    return ConvertTo-IncidentSafeText -Text $text
}


function ConvertTo-MuleSoftReportFields {

    param(
        $ExtractedFields
    )

    $safeFields = [ordered]@{}
    if ($null -eq $ExtractedFields) {
        return [PSCustomObject]$safeFields
    }

    $excludedNames = @(
        "Subject",
        "Body",
        "BodyFormat",
        "EntryID",
        "StoreID",
        "InternetMessageId"
    )

    if ($ExtractedFields -is [System.Collections.IDictionary]) {
        foreach ($name in $ExtractedFields.Keys) {
            if ($excludedNames -contains [string]$name) {
                continue
            }

            $value = $ExtractedFields[$name]
            if ($null -eq $value) {
                $safeFields[[string]$name] = $null
            }
            else {
                if ($value -is [string] -or $value -is [ValueType]) {
                    $valueText = [string]$value
                }
                else {
                    $valueText = ConvertTo-Json `
                        -InputObject $value `
                        -Depth 8 `
                        -Compress
                }
                $safeFields[[string]$name] = ConvertTo-MuleSoftReportText `
                    -Value $valueText
            }
        }
    }
    else {
        foreach ($property in $ExtractedFields.PSObject.Properties) {
            if ($excludedNames -contains [string]$property.Name) {
                continue
            }

            if ($null -eq $property.Value) {
                $safeFields[[string]$property.Name] = $null
            }
            else {
                if (
                    $property.Value -is [string] -or
                    $property.Value -is [ValueType]
                ) {
                    $valueText = [string]$property.Value
                }
                else {
                    $valueText = ConvertTo-Json `
                        -InputObject $property.Value `
                        -Depth 8 `
                        -Compress
                }
                $safeFields[[string]$property.Name] =
                    ConvertTo-MuleSoftReportText -Value $valueText
            }
        }
    }

    return [PSCustomObject]$safeFields
}


function New-MuleSoftEvaluationRecordId {

    param(
        [Parameter(Mandatory = $true)]
        [string]$EvaluationIdentity
    )

    $sha256 = [System.Security.Cryptography.SHA256]::Create()
    try {
        $bytes = [System.Text.Encoding]::UTF8.GetBytes($EvaluationIdentity)
        $hash = $sha256.ComputeHash($bytes)
    }
    finally {
        $sha256.Dispose()
    }

    return "EVAL-" + ([System.BitConverter]::ToString($hash)).Replace("-", "")
}


function ConvertTo-MuleSoftReportRecord {

    param(
        [Parameter(Mandatory = $true)]
        $ValidationResult
    )

    $evaluation = Get-MuleSoftReportProperty `
        -InputObject $ValidationResult `
        -Name "Evaluation"
    if ($null -eq $evaluation) {
        throw [System.IO.InvalidDataException]::new(
            "MuleSoft validation result is missing its evaluation object."
        )
    }

    $classification = [string](Get-MuleSoftReportProperty `
            -InputObject $evaluation `
            -Name "Classification")
    $classification = $classification.ToUpperInvariant()
    if ($classification -notin @("PASS", "FAILURE", "UNKNOWN")) {
        throw [System.IO.InvalidDataException]::new(
            "MuleSoft evaluation has an unsupported classification."
        )
    }

    $evaluatedAt = [string](Get-MuleSoftReportProperty `
            -InputObject $evaluation `
            -Name "EvaluatedAt")
    if ([string]::IsNullOrWhiteSpace($evaluatedAt)) {
        throw [System.IO.InvalidDataException]::new(
            "MuleSoft evaluation is missing its evaluation timestamp."
        )
    }
    if ($evaluatedAt -notmatch "(?:Z|[+-]\d{2}:\d{2})$") {
        throw [System.IO.InvalidDataException]::new(
            "MuleSoft evaluation timestamp must include its UTC offset."
        )
    }
    $parsedEvaluatedAt = [datetimeoffset]::MinValue
    if (-not [datetimeoffset]::TryParse(
            $evaluatedAt,
            [System.Globalization.CultureInfo]::InvariantCulture,
            [System.Globalization.DateTimeStyles]::None,
            [ref]$parsedEvaluatedAt
        )) {
        throw [System.IO.InvalidDataException]::new(
            "MuleSoft evaluation timestamp is invalid."
        )
    }

    $targetFingerprint = [string](Get-MuleSoftReportProperty `
            -InputObject $ValidationResult `
            -Name "TargetIdentifierSha256")
    if ($targetFingerprint -notmatch "^[A-Fa-f0-9]{64}$") {
        throw [System.IO.InvalidDataException]::new(
            "MuleSoft validation result has an invalid target fingerprint."
        )
    }

    $productionFilesUnchanged = Get-MuleSoftReportProperty `
        -InputObject $ValidationResult `
        -Name "ProductionFilesUnchanged"
    if ($productionFilesUnchanged -isnot [bool]) {
        throw [System.IO.InvalidDataException]::new(
            "MuleSoft validation result is missing its production-file integrity status."
        )
    }

    $receivedTime = Get-MuleSoftReportProperty `
        -InputObject $ValidationResult `
        -Name "ReceivedTime"
    $incompleteFields = Get-MuleSoftReportProperty `
        -InputObject $evaluation `
        -Name "IncompleteFields"
    if ($null -eq $incompleteFields) {
        $incompleteFields = @()
    }
    elseif ($incompleteFields -isnot [array]) {
        $incompleteFields = @($incompleteFields)
    }

    $safeIncompleteFields = @(
        foreach ($field in $incompleteFields) {
            ConvertTo-MuleSoftReportText -Value $field
        }
    )

    $fingerprint = $targetFingerprint.ToUpperInvariant()
    $recordIdentity = $fingerprint + "`n" + $evaluatedAt
    $recordId = New-MuleSoftEvaluationRecordId `
        -EvaluationIdentity $recordIdentity

    return [PSCustomObject][ordered]@{
        RecordId                 = $recordId
        Subject                  = ConvertTo-MuleSoftReportText -Value (
            Get-MuleSoftReportProperty -InputObject $ValidationResult -Name "Subject"
        )
        Application              = ConvertTo-MuleSoftReportText -Value (
            Get-MuleSoftReportProperty -InputObject $evaluation -Name "Application"
        )
        EmailType                = ConvertTo-MuleSoftReportText -Value (
            Get-MuleSoftReportProperty -InputObject $evaluation -Name "EmailType"
        )
        Classification           = $classification
        Reason                   = ConvertTo-MuleSoftReportText -Value (
            Get-MuleSoftReportProperty -InputObject $evaluation -Name "Reason"
        )
        CorrelationId            = ConvertTo-MuleSoftReportText -Value (
            Get-MuleSoftReportProperty -InputObject $evaluation -Name "CorrelationId"
        )
        ReceivedTime             = ConvertTo-MuleSoftReportText -Value $receivedTime
        EvaluatedAt              = $evaluatedAt
        ExtractedFields          = ConvertTo-MuleSoftReportFields -ExtractedFields (
            Get-MuleSoftReportProperty -InputObject $evaluation -Name "ExtractedFields"
        )
        IncompleteFields         = $safeIncompleteFields
        TargetIdentifierSha256   = $fingerprint
        ProductionFilesUnchanged = $productionFilesUnchanged
        ReportGeneratedAt        = $null
    }
}


function Get-MuleSoftReportHistoryIds {

    param(
        [Parameter(Mandatory = $true)]
        [string]$HistoryPath
    )

    $recordIds = [System.Collections.Generic.HashSet[string]]::new(
        [System.StringComparer]::OrdinalIgnoreCase
    )
    if (-not (Test-Path -LiteralPath $HistoryPath)) {
        return ,$recordIds
    }
    if (-not (Test-Path -LiteralPath $HistoryPath -PathType Leaf)) {
        throw [System.IO.IOException]::new(
            "MuleSoft evaluation history path is not a file."
        )
    }
    $historyBytes = [System.IO.File]::ReadAllBytes($HistoryPath)
    if ($historyBytes.Length -eq 0) {
        return ,$recordIds
    }
    if (
        $historyBytes[$historyBytes.Length - 1] -ne 10
    ) {
        throw [System.IO.InvalidDataException]::new(
            "MuleSoft evaluation history does not end at a complete JSONL record."
        )
    }

    try {
        $historyText = [System.Text.UTF8Encoding]::new(
            $false,
            $true
        ).GetString($historyBytes)
    }
    catch [System.Text.DecoderFallbackException] {
        throw [System.IO.InvalidDataException]::new(
            "MuleSoft evaluation history is not valid UTF-8."
        )
    }

    $historyLines = [regex]::Split($historyText, "\r\n|\n|\r")
    if ($historyLines[$historyLines.Count - 1] -eq "") {
        $historyLines = @($historyLines[0..($historyLines.Count - 2)])
    }
    foreach ($line in $historyLines) {
        if ([string]::IsNullOrWhiteSpace($line)) {
            throw [System.IO.InvalidDataException]::new(
                "MuleSoft evaluation history contains an empty record."
            )
        }

        try {
            $historyRecord = ConvertFrom-Json -InputObject $line -ErrorAction Stop
        }
        catch {
            throw [System.IO.InvalidDataException]::new(
                "MuleSoft evaluation history contains invalid JSON."
            )
        }

        if ($historyRecord -isnot [System.Management.Automation.PSCustomObject]) {
            throw [System.IO.InvalidDataException]::new(
                "MuleSoft evaluation history contains a record that is not a JSON object."
            )
        }
        foreach ($requiredProperty in @(
                "RecordId",
                "Subject",
                "Application",
                "EmailType",
                "Classification",
                "Reason",
                "CorrelationId",
                "ReceivedTime",
                "EvaluatedAt",
                "ExtractedFields",
                "IncompleteFields",
                "TargetIdentifierSha256",
                "ProductionFilesUnchanged",
                "ReportGeneratedAt"
            )) {
            if ($null -eq $historyRecord.PSObject.Properties[$requiredProperty]) {
                throw [System.IO.InvalidDataException]::new(
                    "MuleSoft evaluation history contains a record with missing fields."
                )
            }
        }

        $recordId = [string](Get-MuleSoftReportProperty `
                -InputObject $historyRecord `
                -Name "RecordId")
        if ([string]::IsNullOrWhiteSpace($recordId)) {
            throw [System.IO.InvalidDataException]::new(
                "MuleSoft evaluation history contains a record without an identity."
            )
        }
        if ($recordId -notmatch "^EVAL-[A-Fa-f0-9]{64}$") {
            throw [System.IO.InvalidDataException]::new(
                "MuleSoft evaluation history contains an invalid record identity."
            )
        }
        if (-not $recordIds.Add($recordId)) {
            throw [System.IO.InvalidDataException]::new(
                "MuleSoft evaluation history contains a duplicate record identity."
            )
        }
        if (
            [string]$historyRecord.Classification -notin @(
                "PASS",
                "FAILURE",
                "UNKNOWN"
            ) -or
            [string]$historyRecord.TargetIdentifierSha256 -notmatch
                "^[A-Fa-f0-9]{64}$" -or
            $historyRecord.ProductionFilesUnchanged -isnot [bool] -or
            $null -eq $historyRecord.ExtractedFields -or
            $null -eq $historyRecord.IncompleteFields
        ) {
            throw [System.IO.InvalidDataException]::new(
                "MuleSoft evaluation history contains invalid record fields."
            )
        }
        foreach ($timestamp in @(
                [string]$historyRecord.EvaluatedAt,
                [string]$historyRecord.ReportGeneratedAt
            )) {
            if ($timestamp -notmatch "(?:Z|[+-]\d{2}:\d{2})$") {
                throw [System.IO.InvalidDataException]::new(
                    "MuleSoft evaluation history contains a timestamp without a UTC offset."
                )
            }
            $parsedTimestamp = [datetimeoffset]::MinValue
            if (-not [datetimeoffset]::TryParse(
                    $timestamp,
                    [System.Globalization.CultureInfo]::InvariantCulture,
                    [System.Globalization.DateTimeStyles]::None,
                    [ref]$parsedTimestamp
                )) {
                throw [System.IO.InvalidDataException]::new(
                    "MuleSoft evaluation history contains an invalid timestamp."
                )
            }
        }
    }

    return ,$recordIds
}


function Add-MuleSoftEvaluationHistoryAtomically {

    param(
        [Parameter(Mandatory = $true)]
        [string]$HistoryPath,
        [Parameter(Mandatory = $true)]
        [string]$AppendText,
        [string]$ExpectedExistingHash
    )

    $historyDirectory = Split-Path -Parent $HistoryPath
    $temporaryHistoryPath = Join-Path `
        $historyDirectory `
        (".{0}.jsonl.tmp" -f [guid]::NewGuid().ToString("N"))
    $backupHistoryPath = Join-Path `
        $historyDirectory `
        (".{0}.jsonl.bak" -f [guid]::NewGuid().ToString("N"))
    $encoding = [System.Text.UTF8Encoding]::new($false)
    $appendBytes = $encoding.GetBytes($AppendText)
    $destinationStream = $null
    $sourceStream = $null
    $historyReplaced = $false

    try {
        $destinationStream = [System.IO.File]::Open(
            $temporaryHistoryPath,
            [System.IO.FileMode]::CreateNew,
            [System.IO.FileAccess]::Write,
            [System.IO.FileShare]::None
        )
        if (Test-Path -LiteralPath $HistoryPath -PathType Leaf) {
            $sourceStream = [System.IO.File]::Open(
                $HistoryPath,
                [System.IO.FileMode]::Open,
                [System.IO.FileAccess]::Read,
                [System.IO.FileShare]::Read
            )
            $sourceStream.CopyTo($destinationStream)
            $sourceStream.Dispose()
            $sourceStream = $null
        }
        $destinationStream.Write($appendBytes, 0, $appendBytes.Length)
        $destinationStream.Flush($true)
        $destinationStream.Dispose()
        $destinationStream = $null

        if (-not [string]::IsNullOrWhiteSpace($ExpectedExistingHash)) {
            if (-not (Test-Path -LiteralPath $HistoryPath -PathType Leaf)) {
                throw [System.IO.IOException]::new(
                    "MuleSoft evaluation history changed before commit."
                )
            }
            $currentHash = (Get-FileHash `
                    -LiteralPath $HistoryPath `
                    -Algorithm SHA256 `
                    -ErrorAction Stop).Hash
            if ($currentHash -ne $ExpectedExistingHash) {
                throw [System.IO.IOException]::new(
                    "MuleSoft evaluation history changed before commit."
                )
            }
            [System.IO.File]::Replace(
                $temporaryHistoryPath,
                $HistoryPath,
                $backupHistoryPath
            )
            $historyReplaced = $true
        }
        else {
            if (Test-Path -LiteralPath $HistoryPath) {
                throw [System.IO.IOException]::new(
                    "MuleSoft evaluation history appeared before commit."
                )
            }
            [System.IO.File]::Move($temporaryHistoryPath, $HistoryPath)
        }
    }
    finally {
        if ($null -ne $sourceStream) {
            $sourceStream.Dispose()
        }
        if ($null -ne $destinationStream) {
            $destinationStream.Dispose()
        }
        if (Test-Path -LiteralPath $temporaryHistoryPath -PathType Leaf) {
            Remove-Item `
                -LiteralPath $temporaryHistoryPath `
                -Force `
                -ErrorAction Stop
        }
        if (
            $historyReplaced -and
            (Test-Path -LiteralPath $backupHistoryPath -PathType Leaf)
        ) {
            try {
                Remove-Item `
                    -LiteralPath $backupHistoryPath `
                    -Force `
                    -ErrorAction Stop
            }
            catch {
                Write-Warning (
                    "The evaluation history was committed, but its temporary backup could not be removed: $backupHistoryPath"
                )
            }
        }
    }
}


function ConvertTo-MuleSoftCsvField {

    param(
        $Value
    )

    if ($null -eq $Value) {
        $text = ""
    }
    elseif ($Value -is [string]) {
        $text = $Value
    }
    else {
        $text = [string]$Value
    }

    return '"' + $text.Replace('"', '""') + '"'
}


function ConvertTo-MuleSoftHtmlText {

    param(
        $Value
    )

    if ($null -eq $Value) {
        return ""
    }
    return [System.Net.WebUtility]::HtmlEncode([string]$Value)
}


function New-MuleSoftEvaluationCsv {

    param(
        [Parameter(Mandatory = $true)]
        [object[]]$Records
    )

    $columns = @(
        "Subject",
        "Application",
        "EmailType",
        "Classification",
        "Reason",
        "CorrelationId",
        "ReceivedTime",
        "EvaluatedAt",
        "ExtractedFields",
        "IncompleteFields",
        "TargetIdentifierSha256",
        "ProductionFilesUnchanged",
        "ReportGeneratedAt"
    )
    $lines = [System.Collections.Generic.List[string]]::new()
    $lines.Add(((@($columns) | ForEach-Object {
                ConvertTo-MuleSoftCsvField -Value $_
            }) -join ","))

    foreach ($record in $Records) {
        $fieldJson = ConvertTo-Json `
            -InputObject $record.ExtractedFields `
            -Depth 8 `
            -Compress
        $values = @(
            $record.Subject
            $record.Application
            $record.EmailType
            $record.Classification
            $record.Reason
            $record.CorrelationId
            $record.ReceivedTime
            $record.EvaluatedAt
            $fieldJson
            (@($record.IncompleteFields) -join "; ")
            $record.TargetIdentifierSha256
            $record.ProductionFilesUnchanged
            $record.ReportGeneratedAt
        )
        $lines.Add(((@($values) | ForEach-Object {
                    ConvertTo-MuleSoftCsvField -Value $_
                }) -join ","))
    }

    return ($lines -join [Environment]::NewLine) + [Environment]::NewLine
}


function New-MuleSoftEvaluationHtml {

    param(
        [Parameter(Mandatory = $true)]
        [object[]]$Records,
        [Parameter(Mandatory = $true)]
        [string]$ReportGeneratedAt
    )

    $passCount = @($Records | Where-Object Classification -eq "PASS").Count
    $failureCount = @($Records | Where-Object Classification -eq "FAILURE").Count
    $unknownCount = @($Records | Where-Object Classification -eq "UNKNOWN").Count

    $builder = [System.Text.StringBuilder]::new()
    [void]$builder.AppendLine("<!doctype html>")
    [void]$builder.AppendLine('<html lang="en"><head><meta charset="utf-8">')
    [void]$builder.AppendLine(
        "<meta name=`"viewport`" content=`"width=device-width, initial-scale=1`">"
    )
    [void]$builder.AppendLine(
        "<title>MuleSoft Email Evaluation Report</title>"
    )
    [void]$builder.AppendLine(@"
<style>
body { font-family: Segoe UI, Arial, sans-serif; color: #1f2937; margin: 2rem; }
h1 { color: #123b5d; }
.notice { border-left: 5px solid #d99000; background: #fff7df; padding: 1rem; }
.summary { display: flex; flex-wrap: wrap; gap: .75rem; margin: 1rem 0; }
.summary div { border: 1px solid #d1d5db; border-radius: 4px; padding: .75rem 1rem; }
.table-wrap { overflow-x: auto; }
table { border-collapse: collapse; width: 100%; }
th, td { border: 1px solid #d1d5db; padding: .55rem; text-align: left; vertical-align: top; }
th { background: #eaf0f5; }
pre { white-space: pre-wrap; overflow-wrap: anywhere; margin: 0; }
.muted { color: #4b5563; }
</style></head><body>
"@)
    [void]$builder.AppendLine("<h1>MuleSoft Email Evaluation Report</h1>")
    [void]$builder.AppendLine(
        '<p class="notice"><strong>POC report:</strong> evaluation output for review only; not a production monitoring or incident record.</p>'
    )
    [void]$builder.AppendLine(
        "<p><strong>Report generated at:</strong> $(ConvertTo-MuleSoftHtmlText $ReportGeneratedAt)</p>"
    )
    [void]$builder.AppendLine('<div class="summary">')
    [void]$builder.AppendLine(
        "<div><strong>Total evaluated emails</strong><br>$($Records.Count)</div>"
    )
    [void]$builder.AppendLine(
        "<div><strong>PASS</strong><br>$passCount</div>"
    )
    [void]$builder.AppendLine(
        "<div><strong>FAILURE</strong><br>$failureCount</div>"
    )
    [void]$builder.AppendLine(
        "<div><strong>UNKNOWN</strong><br>$unknownCount</div>"
    )
    [void]$builder.AppendLine("</div>")
    [void]$builder.AppendLine(
        '<p class="muted">ReceivedTime is shown as supplied by the isolated validator. Any displayed UTC offset is preserved; a value without an offset is not assigned one. EvaluatedAt marks evaluation start, immediately before field extraction and classification; no completion timestamp is recorded. EvaluatedAt and report generation time retain their UTC offset.</p>'
    )
    [void]$builder.AppendLine(
        '<p class="muted">ProductionFilesUnchanged reflects the existing state, logs, and reports snapshot taken during isolated email evaluation. The new report files below are expected reporting outputs.</p>'
    )
    [void]$builder.AppendLine('<div class="table-wrap"><table><thead><tr>')
    foreach ($heading in @(
            "Subject",
            "Application",
            "EmailType",
            "Classification",
            "Reason",
            "CorrelationId",
            "ReceivedTime",
            "EvaluatedAt",
            "Missing fields",
            "Extracted fields",
            "Target fingerprint",
            "Production files unchanged"
        )) {
        [void]$builder.AppendLine(
            "<th>$(ConvertTo-MuleSoftHtmlText $heading)</th>"
        )
    }
    [void]$builder.AppendLine("</tr></thead><tbody>")

    foreach ($record in $Records) {
        $fieldJson = ConvertTo-Json `
            -InputObject $record.ExtractedFields `
            -Depth 8
        $cells = @(
            $record.Subject
            $record.Application
            $record.EmailType
            $record.Classification
            $record.Reason
            $record.CorrelationId
            $record.ReceivedTime
            $record.EvaluatedAt
            (@($record.IncompleteFields) -join "; ")
            $fieldJson
            $record.TargetIdentifierSha256
            [string]$record.ProductionFilesUnchanged
        )
        [void]$builder.AppendLine("<tr>")
        foreach ($cell in $cells) {
            [void]$builder.AppendLine(
                "<td>$(ConvertTo-MuleSoftHtmlText $cell)</td>"
            )
        }
        [void]$builder.AppendLine("</tr>")
    }

    [void]$builder.AppendLine("</tbody></table></div></body></html>")
    return $builder.ToString()
}


function Write-MuleSoftEvaluationReport {

    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [object[]]$ValidationResults,
        [string]$ProjectRoot = $script:MuleSoftEvaluationReportingProjectRoot
    )

    if ($ValidationResults.Count -eq 0) {
        throw [System.ArgumentException]::new(
            "At least one actual MuleSoft validation result is required."
        )
    }
    if ([string]::IsNullOrWhiteSpace($ProjectRoot)) {
        throw [System.ArgumentException]::new(
            "A project root is required for MuleSoft evaluation reporting."
        )
    }

    $resolvedProjectRoot = [System.IO.Path]::GetFullPath($ProjectRoot)
    if (-not (Test-Path -LiteralPath $resolvedProjectRoot -PathType Container)) {
        throw [System.IO.DirectoryNotFoundException]::new(
            "MuleSoft evaluation report project root does not exist."
        )
    }

    $records = [System.Collections.Generic.List[object]]::new()
    foreach ($validationResult in $ValidationResults) {
        $records.Add(
            (ConvertTo-MuleSoftReportRecord -ValidationResult $validationResult)
        )
    }

    $reportDirectory = Join-Path `
        $resolvedProjectRoot `
        "reports\mulesoft-evaluations"
    if (
        (Test-Path -LiteralPath $reportDirectory) -and
        -not (Test-Path -LiteralPath $reportDirectory -PathType Container)
    ) {
        throw [System.IO.IOException]::new(
            "MuleSoft evaluation report path is not a directory."
        )
    }

    $historyPath = Join-Path `
        $reportDirectory `
        "MuleSoft_Evaluation_History.jsonl"
    $existingRecordIds = Get-MuleSoftReportHistoryIds -HistoryPath $historyPath
    $expectedExistingHistoryHash = $null
    if (Test-Path -LiteralPath $historyPath -PathType Leaf) {
        $expectedExistingHistoryHash = (Get-FileHash `
                -LiteralPath $historyPath `
                -Algorithm SHA256 `
                -ErrorAction Stop).Hash
    }
    $newRecords = [System.Collections.Generic.List[object]]::new()
    $seenRecordIds = [System.Collections.Generic.HashSet[string]]::new(
        [System.StringComparer]::OrdinalIgnoreCase
    )
    $duplicateCount = 0
    foreach ($record in $records) {
        if (
            $existingRecordIds.Contains($record.RecordId) -or
            -not $seenRecordIds.Add($record.RecordId)
        ) {
            $duplicateCount++
            continue
        }
        $newRecords.Add($record)
    }

    if ($newRecords.Count -eq 0) {
        return [PSCustomObject]@{
            Generated = $false
            TotalEvaluatedEmails = 0
            DuplicateEvaluationsSkipped = $duplicateCount
            ReportGeneratedAt = $null
            HtmlReportPath = $null
            CsvReportPath = $null
            HistoryPath = $historyPath
        }
    }

    if (-not (Test-Path -LiteralPath $reportDirectory -PathType Container)) {
        New-Item `
            -ItemType Directory `
            -Path $reportDirectory `
            -Force `
            -ErrorAction Stop |
            Out-Null
    }

    $generatedAt = [datetimeoffset]::UtcNow
    $generatedAtText = $generatedAt.ToString(
        "o",
        [System.Globalization.CultureInfo]::InvariantCulture
    )
    foreach ($record in $newRecords) {
        $record.ReportGeneratedAt = $generatedAtText
    }

    $fileTimestamp = $generatedAt.UtcDateTime.ToString(
        "yyyy-MM-dd_HHmmss",
        [System.Globalization.CultureInfo]::InvariantCulture
    )
    $baseName = "MuleSoft_Evaluation_Report_$fileTimestamp"
    $suffix = 0
    do {
        $candidateName = if ($suffix -eq 0) {
            $baseName
        }
        else {
            "{0}_{1:D2}" -f $baseName, $suffix
        }
        $htmlPath = Join-Path $reportDirectory "$candidateName.html"
        $csvPath = Join-Path $reportDirectory "$candidateName.csv"
        $suffix++
    } while (
        (Test-Path -LiteralPath $htmlPath) -or
        (Test-Path -LiteralPath $csvPath)
    )

    $temporaryId = [guid]::NewGuid().ToString("N")
    $temporaryHtmlPath = Join-Path `
        $reportDirectory `
        ".$temporaryId.html.tmp"
    $temporaryCsvPath = Join-Path `
        $reportDirectory `
        ".$temporaryId.csv.tmp"
    $htmlCreated = $false
    $csvCreated = $false
    $historyCommitted = $false

    try {
        $html = New-MuleSoftEvaluationHtml `
            -Records $newRecords.ToArray() `
            -ReportGeneratedAt $generatedAtText
        $csv = New-MuleSoftEvaluationCsv -Records $newRecords.ToArray()
        $encoding = [System.Text.UTF8Encoding]::new($false)
        [System.IO.File]::WriteAllText(
            $temporaryHtmlPath,
            $html,
            $encoding
        )
        [System.IO.File]::WriteAllText(
            $temporaryCsvPath,
            $csv,
            $encoding
        )
        [System.IO.File]::Move($temporaryHtmlPath, $htmlPath)
        $htmlCreated = $true
        [System.IO.File]::Move($temporaryCsvPath, $csvPath)
        $csvCreated = $true

        $historyBuilder = [System.Text.StringBuilder]::new()
        foreach ($record in $newRecords) {
            [void]$historyBuilder.AppendLine(
                (ConvertTo-Json `
                        -InputObject $record `
                        -Depth 12 `
                        -Compress)
            )
        }
        Add-MuleSoftEvaluationHistoryAtomically `
            -HistoryPath $historyPath `
            -AppendText $historyBuilder.ToString() `
            -ExpectedExistingHash $expectedExistingHistoryHash
        $historyCommitted = $true
    }
    catch {
        if (
            -not $historyCommitted -and
            $htmlCreated -and
            (Test-Path -LiteralPath $htmlPath -PathType Leaf)
        ) {
            Remove-Item -LiteralPath $htmlPath -Force -ErrorAction SilentlyContinue
        }
        if (
            -not $historyCommitted -and
            $csvCreated -and
            (Test-Path -LiteralPath $csvPath -PathType Leaf)
        ) {
            Remove-Item -LiteralPath $csvPath -Force -ErrorAction SilentlyContinue
        }
        throw [System.IO.IOException]::new(
            "MuleSoft evaluation report generation failed; no success was reported.",
            $_.Exception
        )
    }
    finally {
        foreach ($temporaryPath in @($temporaryHtmlPath, $temporaryCsvPath)) {
            if (Test-Path -LiteralPath $temporaryPath -PathType Leaf) {
                Remove-Item `
                    -LiteralPath $temporaryPath `
                    -Force `
                    -ErrorAction Stop
            }
        }
    }

    return [PSCustomObject]@{
        Generated = $true
        TotalEvaluatedEmails = $newRecords.Count
        DuplicateEvaluationsSkipped = $duplicateCount
        ReportGeneratedAt = $generatedAtText
        HtmlReportPath = $htmlPath
        CsvReportPath = $csvPath
        HistoryPath = $historyPath
    }
}
