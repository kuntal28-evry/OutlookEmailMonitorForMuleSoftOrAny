$script:IncidentProjectRoot = Split-Path -Parent (
    Split-Path -Parent $PSScriptRoot
)


function Resolve-IncidentProjectRoot {

    param(
        [string]$ProjectRoot
    )

    if ([string]::IsNullOrWhiteSpace($ProjectRoot)) {
        $ProjectRoot = $script:IncidentProjectRoot
    }
    if ([string]::IsNullOrWhiteSpace($ProjectRoot)) {
        throw [System.InvalidOperationException]::new(
            "Unable to determine the OutlookEmailMonitor project root."
        )
    }

    return [System.IO.Path]::GetFullPath($ProjectRoot)
}


function ConvertTo-IncidentSafeText {

    param(
        [Parameter(Mandatory = $true)]
        [string]$Text
    )

    $safeText = [regex]::Replace(
        $Text,
        "(?i)\b[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}\b",
        "[REDACTED_EMAIL]"
    )
    $safeText = [regex]::Replace(
        $safeText,
        "(?i)\bBearer\s+[A-Za-z0-9._~+/-]+=*",
        "[REDACTED_TOKEN]"
    )
    $safeText = [regex]::Replace(
        $safeText,
        "(?i)\b(?:password|passphrase|secret|token|credential|access[_ -]?token|refresh[_ -]?token|api[_ -]?key|client[_ -]?secret|authorization)\b\s*[:=]\s*[^,;\r\n]+",
        "[REDACTED_CREDENTIAL]"
    )
    $safeText = [regex]::Replace(
        $safeText,
        "\b[A-Za-z0-9_-]{10,}\.[A-Za-z0-9_-]{10,}\.[A-Za-z0-9_-]{10,}\b",
        "[REDACTED_TOKEN]"
    )
    $safeText = [regex]::Replace(
        $safeText,
        "\b[A-Za-z0-9_+/-]{32,}={0,2}\b",
        "[REDACTED_TOKEN]"
    )

    if ($safeText.Length -gt 500) {
        $safeText = $safeText.Substring(0, 500)
    }
    if ($safeText -match "^[=+\-@]") {
        $safeText = "'" + $safeText
    }

    return $safeText
}


function ConvertTo-IncidentUtcTimestamp {

    param(
        [Parameter(Mandatory = $true)]
        $Value,

        [Parameter(Mandatory = $true)]
        [string]$FieldName
    )

    $timestamp = [datetime]::MinValue
    if ($Value -is [datetime]) {
        $timestamp = [datetime]$Value
    }
    elseif (-not [datetime]::TryParse(
            [string]$Value,
            [System.Globalization.CultureInfo]::InvariantCulture,
            [System.Globalization.DateTimeStyles]::AssumeUniversal,
            [ref]$timestamp
        )) {
        throw [System.IO.InvalidDataException]::new(
            "$FieldName must be a valid timestamp."
        )
    }

    return $timestamp.ToUniversalTime().ToString("o")
}


function Get-IncidentStringArray {

    param(
        $Value,
        [string]$FieldName
    )

    if ($null -eq $Value) {
        return @()
    }
    if ($Value -isnot [array]) {
        throw [System.IO.InvalidDataException]::new(
            "$FieldName must be an array."
        )
    }

    $values = @()
    foreach ($item in $Value) {
        $text = [string]$item
        if ([string]::IsNullOrWhiteSpace($text)) {
            throw [System.IO.InvalidDataException]::new(
                "$FieldName cannot contain empty values."
            )
        }
        $values += ConvertTo-IncidentSafeText -Text $text
    }
    return ,$values
}


function Get-IncidentReference {

    param(
        [Parameter(Mandatory = $true)]
        [string]$IncidentIdentifier
    )

    if ([string]::IsNullOrWhiteSpace($IncidentIdentifier)) {
        throw [System.IO.InvalidDataException]::new(
            "A reliable email identifier is required for an incident reference."
        )
    }

    $sha256 = [System.Security.Cryptography.SHA256]::Create()
    try {
        $bytes = [System.Text.Encoding]::UTF8.GetBytes($IncidentIdentifier)
        $hash = $sha256.ComputeHash($bytes)
    }
    finally {
        $sha256.Dispose()
    }

    $hexHash = ([System.BitConverter]::ToString($hash)).Replace("-", "")
    return "INC-" + $hexHash.Substring(0, 24)
}


function ConvertTo-IncidentConfidence {

    param(
        $Value,
        [string]$FieldName
    )

    if ($Value -is [bool] -or $Value -isnot [ValueType]) {
        throw [System.IO.InvalidDataException]::new(
            "$FieldName must be a numeric value from 0 to 1."
        )
    }

    $confidence = [double]$Value
    if (
        [double]::IsNaN($confidence) -or
        [double]::IsInfinity($confidence) -or
        $confidence -lt 0 -or
        $confidence -gt 1
    ) {
        throw [System.IO.InvalidDataException]::new(
            "$FieldName must be a numeric value from 0 to 1."
        )
    }

    return $confidence
}


function ConvertTo-IncidentAIInterpretation {

    param(
        $Interpretation
    )

    if ($null -eq $Interpretation) {
        return $null
    }

    $suggestion = ([string]$Interpretation.SuggestedClassification).ToUpperInvariant()
    if ($suggestion -notin @("FAILURE", "SUCCESS", "UNKNOWN")) {
        throw [System.IO.InvalidDataException]::new(
            "AI interpretation contains an unsupported classification."
        )
    }
    if ($Interpretation.HumanReviewRequired -ne $true) {
        throw [System.IO.InvalidDataException]::new(
            "AI interpretation must require human review."
        )
    }

    $evidence = Get-IncidentStringArray `
        -Value $Interpretation.EvidencePhrases `
        -FieldName "AI evidence phrases"

    return [PSCustomObject]@{
        SuggestedClassification = $suggestion
        Confidence = ConvertTo-IncidentConfidence `
            -Value $Interpretation.Confidence `
            -FieldName "AI interpretation confidence"
        EvidencePhraseCount = $evidence.Count
        EvidenceTextIncluded = $false
        ExplanationIncluded = $false
        HumanReviewRequired = $true
    }
}


function ConvertTo-IncidentAIFailureAnalysis {

    param(
        $Analysis
    )

    if ($null -eq $Analysis) {
        return $null
    }
    if (
        [string]$Analysis.AnalysisStatus -notin @(
            "ADVISORY_AVAILABLE",
            "INSUFFICIENT_EVIDENCE"
        ) -or
        $Analysis.HumanReviewRequired -ne $true
    ) {
        throw [System.IO.InvalidDataException]::new(
            "AI failure analysis contains an invalid status or review requirement."
        )
    }

    $rootCauseCategories = @(
        "NETWORK_OR_DEPENDENCY",
        "AUTHENTICATION_OR_AUTHORIZATION",
        "RESOURCE_CONSTRAINT",
        "CONFIGURATION",
        "TRANSIENT_OR_RETRYABLE"
    )
    $rootCauseCatalog = @{}
    if (Get-Command Get-FailureAnalysisRootCauseCatalog -ErrorAction SilentlyContinue) {
        $rootCauseCatalog = Get-FailureAnalysisRootCauseCatalog
    }
    $possibleRootCauses = @()
    foreach ($cause in @($Analysis.PossibleRootCauses)) {
        $category = [string]$cause.Category
        if (
            $rootCauseCategories -notcontains $category -or
            -not $rootCauseCatalog.ContainsKey($category) -or
            $cause.IsConfirmed -ne $false
        ) {
            throw [System.IO.InvalidDataException]::new(
                "AI failure analysis contains an unsupported or confirmed root cause."
            )
        }

        $supportingEvidence = Get-IncidentStringArray `
            -Value $cause.SupportingEvidence `
            -FieldName "AI supporting evidence"
        $possibleRootCauses += [PSCustomObject]@{
            Category = $category
            Suggestion = [string]$rootCauseCatalog[$category]
            IsConfirmed = $false
            SupportingEvidenceCount = $supportingEvidence.Count
            EvidenceTextIncluded = $false
        }
    }

    $recommendedSteps = Get-IncidentStringArray `
        -Value $Analysis.RecommendedInvestigationSteps `
        -FieldName "AI investigation steps"
    $knownSteps = @()
    if (Get-Command Get-FailureAnalysisInvestigationCatalog -ErrorAction SilentlyContinue) {
        $knownSteps = @(
            (Get-FailureAnalysisInvestigationCatalog).Values
        )
    }
    foreach ($step in $recommendedSteps) {
        if ($knownSteps -notcontains $step) {
            throw [System.IO.InvalidDataException]::new(
                "AI failure analysis contains an unsupported investigation step."
            )
        }
    }

    $observedEvidence = Get-IncidentStringArray `
        -Value $Analysis.ObservedEvidence `
        -FieldName "AI observed evidence"
    $recoveryEvidence = Get-IncidentStringArray `
        -Value $Analysis.RecoveryEvidence `
        -FieldName "AI recovery evidence"
    $missingInformation = Get-IncidentStringArray `
        -Value $Analysis.MissingInformation `
        -FieldName "AI missing information"

    return [PSCustomObject]@{
        AnalysisStatus = [string]$Analysis.AnalysisStatus
        Confidence = ConvertTo-IncidentConfidence `
            -Value $Analysis.Confidence `
            -FieldName "AI failure-analysis confidence"
        ObservedEvidenceCount = $observedEvidence.Count
        EvidenceTextIncluded = $false
        FailureSummaryIncluded = $false
        PossibleRootCauses = $possibleRootCauses
        RecoveryEvidenceCount = $recoveryEvidence.Count
        RecoveryEvidenceTextIncluded = $false
        MissingInformationCount = $missingInformation.Count
        MissingInformationTextIncluded = $false
        RecommendedInvestigationSteps = $recommendedSteps
        HumanReviewRequired = $true
    }
}


function ConvertTo-IncidentFailurePatternAnalysis {

    param(
        $Analysis
    )

    if ($null -eq $Analysis) {
        return $null
    }

    $analysisProperties = @(
        "AnalysisStatus",
        "WindowDays",
        "MinimumOccurrences",
        "SimilarityThreshold",
        "HistoricalRecordsUsed",
        "InvalidRecordsIgnored",
        "Patterns",
        "DeterministicSummary",
        "AIAdvisory",
        "HumanReviewRequired"
    )
    if (
        @(
            Compare-Object `
                -ReferenceObject $analysisProperties `
                -DifferenceObject @($Analysis.PSObject.Properties.Name) `
                -CaseSensitive
        ).Count -ne 0 -or
        [string]$Analysis.AnalysisStatus -notin @(
            "DISABLED",
            "INSUFFICIENT_EVIDENCE",
            "NO_RECURRING_PATTERN",
            "ANALYZED"
        ) -or
        $Analysis.WindowDays -is [bool] -or
        [int]$Analysis.WindowDays -lt 1 -or
        [int]$Analysis.WindowDays -gt 3650 -or
        $Analysis.MinimumOccurrences -is [bool] -or
        [int]$Analysis.MinimumOccurrences -lt 2 -or
        [int]$Analysis.MinimumOccurrences -gt 1000 -or
        $Analysis.HistoricalRecordsUsed -is [bool] -or
        [int]$Analysis.HistoricalRecordsUsed -lt 0 -or
        $Analysis.InvalidRecordsIgnored -is [bool] -or
        [int]$Analysis.InvalidRecordsIgnored -lt 0 -or
        $Analysis.Patterns -isnot [array] -or
        $Analysis.HumanReviewRequired -ne $true
    ) {
        throw [System.IO.InvalidDataException]::new(
            "Failure-pattern analysis contains an invalid status or structure."
        )
    }

    $threshold = [double]$Analysis.SimilarityThreshold
    if (
        [double]::IsNaN($threshold) -or
        [double]::IsInfinity($threshold) -or
        $threshold -lt 0.5 -or
        $threshold -gt 1.0
    ) {
        throw [System.IO.InvalidDataException]::new(
            "Failure-pattern similarity threshold is invalid."
        )
    }

    $summary = ConvertTo-IncidentSafeText `
        -Text ([string]$Analysis.DeterministicSummary)
    if ([string]::IsNullOrWhiteSpace($summary)) {
        throw [System.IO.InvalidDataException]::new(
            "Failure-pattern analysis summary is required."
        )
    }

    $patterns = @()
    foreach ($pattern in $Analysis.Patterns) {
        $patternProperties = @(
            "PatternId",
            "MatchType",
            "Description",
            "JobOrProcessName",
            "OccurrenceCount",
            "PriorOccurrenceCount",
            "SimilarityScore",
            "FirstSeenUtc",
            "LastSeenUtc",
            "Sources",
            "SameRootCauseAssumed",
            "HumanReviewRequired"
        )
        if (
            @(
                Compare-Object `
                    -ReferenceObject $patternProperties `
                    -DifferenceObject @($pattern.PSObject.Properties.Name) `
                    -CaseSensitive
            ).Count -ne 0 -or
            [string]$pattern.PatternId -notmatch "^PAT-[A-F0-9]{16}$" -or
            [string]$pattern.MatchType -notin @("EXACT", "APPROXIMATE") -or
            [string]::IsNullOrWhiteSpace([string]$pattern.Description) -or
            $pattern.OccurrenceCount -is [bool] -or
            [int]$pattern.OccurrenceCount -lt [int]$Analysis.MinimumOccurrences -or
            $pattern.PriorOccurrenceCount -is [bool] -or
            [int]$pattern.PriorOccurrenceCount -lt 1 -or
            [int]$pattern.OccurrenceCount -ne
                ([int]$pattern.PriorOccurrenceCount + 1) -or
            $pattern.Sources -isnot [array] -or
            $pattern.SameRootCauseAssumed -ne $false -or
            $pattern.HumanReviewRequired -ne $true
        ) {
            throw [System.IO.InvalidDataException]::new(
                "Failure-pattern analysis contains an invalid pattern record."
            )
        }

        $patternScore = [double]$pattern.SimilarityScore
        if (
            [double]::IsNaN($patternScore) -or
            [double]::IsInfinity($patternScore) -or
            $patternScore -lt $threshold -or
            $patternScore -gt 1.0 -or
            (
                [string]$pattern.MatchType -eq "EXACT" -and
                $patternScore -ne 1.0
            ) -or
            (
                [string]$pattern.MatchType -eq "APPROXIMATE" -and
                $patternScore -ge 1.0
            )
        ) {
            throw [System.IO.InvalidDataException]::new(
                "Failure-pattern similarity score does not match its type."
            )
        }

        $sources = @()
        foreach ($source in $pattern.Sources) {
            if ([string]$source -notin @(
                    "IncidentReport",
                    "MonitoringLog",
                    "Current"
                )) {
                throw [System.IO.InvalidDataException]::new(
                    "Failure-pattern analysis contains an unsupported source."
                )
            }
            if ($sources -notcontains [string]$source) {
                $sources += [string]$source
            }
        }
        if ($sources.Count -eq 0 -or $sources -notcontains "Current") {
            throw [System.IO.InvalidDataException]::new(
                "Failure patterns must include the current failure as a source."
            )
        }

        $firstSeen = ConvertTo-IncidentUtcTimestamp `
            -Value $pattern.FirstSeenUtc `
            -FieldName "Pattern first-seen timestamp"
        $lastSeen = ConvertTo-IncidentUtcTimestamp `
            -Value $pattern.LastSeenUtc `
            -FieldName "Pattern last-seen timestamp"
        if ([datetime]$firstSeen -gt [datetime]$lastSeen) {
            throw [System.IO.InvalidDataException]::new(
                "Failure-pattern timestamps are out of order."
            )
        }

        $description = ConvertTo-IncidentSafeText `
            -Text ([string]$pattern.Description)
        $jobOrProcessName = $null
        if (-not [string]::IsNullOrWhiteSpace([string]$pattern.JobOrProcessName)) {
            $jobOrProcessName = ConvertTo-IncidentSafeText `
                -Text ([string]$pattern.JobOrProcessName)
        }

        $patterns += [PSCustomObject]@{
            PatternId = [string]$pattern.PatternId
            MatchType = [string]$pattern.MatchType
            Description = $description
            JobOrProcessName = $jobOrProcessName
            OccurrenceCount = [int]$pattern.OccurrenceCount
            PriorOccurrenceCount = [int]$pattern.PriorOccurrenceCount
            SimilarityScore = $patternScore
            FirstSeenUtc = $firstSeen
            LastSeenUtc = $lastSeen
            Sources = $sources
            SameRootCauseAssumed = $false
            HumanReviewRequired = $true
        }
    }

    if (
        (
            [string]$Analysis.AnalysisStatus -eq "ANALYZED" -and
            $patterns.Count -eq 0
        ) -or
        (
            [string]$Analysis.AnalysisStatus -ne "ANALYZED" -and
            $patterns.Count -gt 0
        )
    ) {
        throw [System.IO.InvalidDataException]::new(
            "Failure-pattern analysis status does not match its patterns."
        )
    }

    $aiAdvisory = $null
    if ($null -ne $Analysis.AIAdvisory) {
        if (
            [string]$Analysis.AnalysisStatus -ne "ANALYZED" -or
            -not (Get-Command Get-FailurePatternInvestigationCatalog -ErrorAction SilentlyContinue) -or
            -not (Get-Command Get-FailurePatternMissingInformationCatalog -ErrorAction SilentlyContinue)
        ) {
            throw [System.IO.InvalidDataException]::new(
                "Failure-pattern AI advisory validation catalogs are unavailable."
            )
        }

        $advisory = $Analysis.AIAdvisory
        $advisoryProperties = @(
            "PatternReferences",
            "InvestigationPriorities",
            "MissingDiagnosticInformation",
            "Confidence",
            "HumanReviewRequired"
        )
        if (
            @(
                Compare-Object `
                    -ReferenceObject $advisoryProperties `
                    -DifferenceObject @($advisory.PSObject.Properties.Name) `
                    -CaseSensitive
            ).Count -ne 0 -or
            $advisory.PatternReferences -isnot [array] -or
            $advisory.InvestigationPriorities -isnot [array] -or
            $advisory.MissingDiagnosticInformation -isnot [array] -or
            $advisory.HumanReviewRequired -ne $true
        ) {
            throw [System.IO.InvalidDataException]::new(
                "Failure-pattern AI advisory contains an invalid structure."
            )
        }

        $patternIds = @($patterns | ForEach-Object { [string]$_.PatternId })
        $references = @()
        foreach ($reference in $advisory.PatternReferences) {
            if ($patternIds -notcontains [string]$reference) {
                throw [System.IO.InvalidDataException]::new(
                    "Failure-pattern AI advisory references an unknown pattern."
                )
            }
            if ($references -notcontains [string]$reference) {
                $references += [string]$reference
            }
        }

        $priorityCatalog = Get-FailurePatternInvestigationCatalog
        $priorities = @()
        foreach ($priority in $advisory.InvestigationPriorities) {
            if (-not $priorityCatalog.ContainsKey([string]$priority)) {
                throw [System.IO.InvalidDataException]::new(
                    "Failure-pattern AI advisory contains an unsupported priority."
                )
            }
            if ($priorities -notcontains [string]$priority) {
                $priorities += [string]$priority
            }
        }

        $missingCatalog = Get-FailurePatternMissingInformationCatalog
        $missingInformation = @()
        foreach ($category in $advisory.MissingDiagnosticInformation) {
            if (-not $missingCatalog.ContainsKey([string]$category)) {
                throw [System.IO.InvalidDataException]::new(
                    "Failure-pattern AI advisory contains an unsupported missing-information code."
                )
            }
            if ($missingInformation -notcontains [string]$category) {
                $missingInformation += [string]$category
            }
        }

        $aiAdvisory = [PSCustomObject]@{
            PatternReferences = $references
            InvestigationPriorities = $priorities
            MissingDiagnosticInformation = $missingInformation
            Confidence = ConvertTo-IncidentConfidence `
                -Value $advisory.Confidence `
                -FieldName "Failure-pattern AI confidence"
            HumanReviewRequired = $true
        }
    }

    return [PSCustomObject]@{
        AnalysisStatus = [string]$Analysis.AnalysisStatus
        WindowDays = [int]$Analysis.WindowDays
        MinimumOccurrences = [int]$Analysis.MinimumOccurrences
        SimilarityThreshold = $threshold
        HistoricalRecordsUsed = [int]$Analysis.HistoricalRecordsUsed
        InvalidRecordsIgnored = [int]$Analysis.InvalidRecordsIgnored
        Patterns = $patterns
        DeterministicSummary = $summary
        AIAdvisory = $aiAdvisory
        HumanReviewRequired = $true
    }
}


function Update-IncidentUnavailableInformation {

    param(
        [Parameter(Mandatory = $true)]
        $IncidentReport
    )

    $unavailable = @(
        "Raw email text, sender addresses, identifiers and quoted AI evidence are omitted for privacy."
    )
    if ($null -eq $IncidentReport.AIAdvisories.Interpretation) {
        $unavailable += "No AI interpretation was attached to this incident."
    }
    if ($null -eq $IncidentReport.AIAdvisories.FailureAnalysis) {
        $unavailable += "AI failure analysis was unavailable, disabled, or failed."
    }
    if (
        $null -ne $IncidentReport.AIAdvisories.PSObject.Properties["FailurePatternAnalysis"] -and
        $null -eq $IncidentReport.AIAdvisories.FailurePatternAnalysis
    ) {
        $unavailable += "Failure-pattern analysis was unavailable or disabled."
    }
    elseif (
        $null -ne $IncidentReport.AIAdvisories.PSObject.Properties["FailurePatternAnalysis"] -and
        [string]$IncidentReport.AIAdvisories.FailurePatternAnalysis.AnalysisStatus -ne
            "ANALYZED"
    ) {
        $unavailable += (
            "Failure-pattern analysis status: {0}." -f
            [string]$IncidentReport.AIAdvisories.FailurePatternAnalysis.AnalysisStatus
        )
    }
    elseif (
        [int]$IncidentReport.AIAdvisories.FailureAnalysis.MissingInformationCount -gt 0
    ) {
        $unavailable += (
            "AI analysis identified {0} additional missing-information item(s); source text is omitted." -f
            [int]$IncidentReport.AIAdvisories.FailureAnalysis.MissingInformationCount
        )
    }
    if ($null -eq $IncidentReport.ConfirmedFacts.RecoveryInformation) {
        $unavailable +=
            "No deterministic recovery condition was matched; recovery outcome is unavailable."
    }
    if (
        [string]$IncidentReport.ConfirmedFacts.NotificationGenerationStatus -eq
            "Unavailable"
    ) {
        $unavailable += "Notification generation status was unavailable."
    }

    $IncidentReport.UnavailableInformation = $unavailable
}


function New-IncidentReport {

    param(
        [Parameter(Mandatory = $true)]
        [string]$IncidentIdentifier,

        [Parameter(Mandatory = $true)]
        $Classification,

        [string]$NotificationGenerationStatus = "Unavailable",

        $AIInterpretation,

        $AIFailureAnalysis,

        $FailurePatternAnalysis
    )

    if ([string]$Classification.Status -ine "FAILURE") {
        return $null
    }
    if ([string]$NotificationGenerationStatus -notin @(
            "Generated",
            "Pending",
            "Failed",
            "Suppressed as duplicate",
            "Unavailable"
        )) {
        throw [System.IO.InvalidDataException]::new(
            "Notification generation status is invalid."
        )
    }

    $reason = [string]$Classification.Reason
    if ([string]::IsNullOrWhiteSpace($reason)) {
        throw [System.IO.InvalidDataException]::new(
            "A deterministic classification reason is required."
        )
    }

    $detectionTimestamp = Get-Date
    if ($null -ne $Classification.PSObject.Properties["EvaluatedAt"]) {
        $detectionTimestamp = $Classification.EvaluatedAt
    }

    $matchedFailureValues = @($Classification.MatchedFailures)
    if ($null -ne $Classification.PSObject.Properties["MatchedFinalFailures"]) {
        $matchedFailureValues += @($Classification.MatchedFinalFailures)
    }
    $matchedFailures = Get-IncidentStringArray `
        -Value @($matchedFailureValues | Select-Object -Unique) `
        -FieldName "Matched failure conditions"
    $matchedRecoveries = Get-IncidentStringArray `
        -Value $Classification.MatchedRecoveries `
        -FieldName "Matched recovery conditions"

    $recoveryInformation = $null
    if ($matchedRecoveries.Count -gt 0) {
        $recoveryInformation = [PSCustomObject]@{
            MatchedRecoveryConditions = $matchedRecoveries
            Outcome = "Mentioned; final recovery is not confirmed."
            EvidenceType = "Deterministic classifier match"
        }
    }

    $report = [PSCustomObject]@{
        SchemaVersion = 2
        IncidentReference = Get-IncidentReference `
            -IncidentIdentifier $IncidentIdentifier
        DetectionTimestampUtc = ConvertTo-IncidentUtcTimestamp `
            -Value $detectionTimestamp `
            -FieldName "Detection timestamp"
        ConfirmedFacts = [PSCustomObject]@{
            DeterministicClassification = "FAILURE"
            ClassificationReason = ConvertTo-IncidentSafeText -Text $reason
            MatchedFailureConditions = $matchedFailures
            RecoveryInformation = $recoveryInformation
            NotificationGenerationStatus = $NotificationGenerationStatus
        }
        AIAdvisories = [PSCustomObject]@{
            Interpretation = ConvertTo-IncidentAIInterpretation `
                -Interpretation $AIInterpretation
            FailureAnalysis = ConvertTo-IncidentAIFailureAnalysis `
                -Analysis $AIFailureAnalysis
            FailurePatternAnalysis = ConvertTo-IncidentFailurePatternAnalysis `
                -Analysis $FailurePatternAnalysis
        }
        HumanReviewStatus = "Required"
        RecommendedInvestigationSteps = @()
        LifecycleState = "Detected"
        ReportGeneratedAtUtc = (Get-Date).ToUniversalTime().ToString("o")
        UnavailableInformation = @()
    }

    if ($null -ne $report.AIAdvisories.FailureAnalysis) {
        $report.RecommendedInvestigationSteps = @(
            $report.AIAdvisories.FailureAnalysis.RecommendedInvestigationSteps
        )
    }

    Update-IncidentUnavailableInformation -IncidentReport $report
    return $report
}


function Get-IncidentReportFiles {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,

        [Parameter(Mandatory = $true)]
        [string]$IncidentReference
    )

    $incidentDirectory = Join-Path `
        (Join-Path $ProjectRoot "reports\incidents") `
        $IncidentReference
    if (-not (Test-Path -LiteralPath $incidentDirectory -PathType Container)) {
        return @()
    }

    return @(
        Get-ChildItem `
            -LiteralPath $incidentDirectory `
            -Filter "incident-*.json" `
            -File |
            Sort-Object Name
    )
}


function Read-IncidentReportFile {

    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    try {
        $report = Get-Content `
            -LiteralPath $Path `
            -Raw `
            -ErrorAction Stop |
            ConvertFrom-Json -ErrorAction Stop
    }
    catch {
        throw [System.IO.InvalidDataException]::new(
            "An existing incident report is unreadable or contains invalid JSON; it was not overwritten."
        )
    }

    if ($null -eq $report) {
        throw [System.IO.InvalidDataException]::new(
            "An existing incident report is empty; it was not overwritten."
        )
    }
    Assert-IncidentReportData -IncidentReport $report
    return $report
}


function Get-LatestIncidentReport {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,

        [Parameter(Mandatory = $true)]
        [string]$IncidentReference
    )

    $files = Get-IncidentReportFiles `
        -ProjectRoot $ProjectRoot `
        -IncidentReference $IncidentReference
    $reports = @()
    foreach ($file in $files) {
        $report = Read-IncidentReportFile -Path $file.FullName
        if ($report.IncidentReference -ne $IncidentReference) {
            throw [System.IO.InvalidDataException]::new(
                "An incident report filename does not match its incident reference."
            )
        }
        $reports += [PSCustomObject]@{
            Path = $file.FullName
            Report = $report
        }
    }

    if ($reports.Count -eq 0) {
        return $null
    }

    return $reports |
        Sort-Object {
            ConvertTo-IncidentUtcTimestamp `
                -Value $_.Report.ReportGeneratedAtUtc `
                -FieldName "Report generation timestamp"
        } -Descending |
        Select-Object -First 1
}


function Get-IncidentFingerprint {

    param(
        [Parameter(Mandatory = $true)]
        $IncidentReport
    )

    $comparison = [PSCustomObject]@{
        SchemaVersion = $IncidentReport.SchemaVersion
        IncidentReference = $IncidentReport.IncidentReference
        DetectionTimestampUtc = $IncidentReport.DetectionTimestampUtc
        ConfirmedFacts = $IncidentReport.ConfirmedFacts
        AIAdvisories = $IncidentReport.AIAdvisories
        HumanReviewStatus = $IncidentReport.HumanReviewStatus
        RecommendedInvestigationSteps = $IncidentReport.RecommendedInvestigationSteps
        LifecycleState = $IncidentReport.LifecycleState
        UnavailableInformation = $IncidentReport.UnavailableInformation
    }
    $json = ConvertTo-Json -InputObject $comparison -Depth 12 -Compress
    $sha256 = [System.Security.Cryptography.SHA256]::Create()
    try {
        $bytes = [System.Text.Encoding]::UTF8.GetBytes($json)
        return ([System.BitConverter]::ToString(
            $sha256.ComputeHash($bytes)
        )).Replace("-", "")
    }
    finally {
        $sha256.Dispose()
    }
}


function Write-IncidentUniqueFile {

    param(
        [Parameter(Mandatory = $true)]
        [string]$Path,

        [Parameter(Mandatory = $true)]
        [string]$Content
    )

    $encoding = [System.Text.UTF8Encoding]::new($false)
    $stream = $null
    $writer = $null
    try {
        $stream = [System.IO.File]::Open(
            $Path,
            [System.IO.FileMode]::CreateNew,
            [System.IO.FileAccess]::Write,
            [System.IO.FileShare]::None
        )
        $writer = [System.IO.StreamWriter]::new($stream, $encoding)
        $writer.Write($Content)
        $writer.Flush()
    }
    finally {
        if ($null -ne $writer) {
            $writer.Dispose()
        }
        elseif ($null -ne $stream) {
            $stream.Dispose()
        }
    }
}


function Assert-IncidentReportData {

    param(
        [Parameter(Mandatory = $true)]
        $IncidentReport
    )

    $expectedProperties = @(
        "SchemaVersion",
        "IncidentReference",
        "DetectionTimestampUtc",
        "ConfirmedFacts",
        "AIAdvisories",
        "HumanReviewStatus",
        "RecommendedInvestigationSteps",
        "LifecycleState",
        "ReportGeneratedAtUtc",
        "UnavailableInformation"
    )
    $actualProperties = @($IncidentReport.PSObject.Properties.Name)
    if (
        @(
            Compare-Object `
                -ReferenceObject $expectedProperties `
                -DifferenceObject $actualProperties `
                -CaseSensitive
        ).Count -ne 0
    ) {
        throw [System.IO.InvalidDataException]::new(
            "Incident report contains missing or unsupported fields."
        )
    }

    $confirmedFactsProperties = @(
        "DeterministicClassification",
        "ClassificationReason",
        "MatchedFailureConditions",
        "RecoveryInformation",
        "NotificationGenerationStatus"
    )
    $actualConfirmedFactsProperties =
        @($IncidentReport.ConfirmedFacts.PSObject.Properties.Name)
    $schemaVersion = [int]$IncidentReport.SchemaVersion
    $advisoryProperties = @("Interpretation", "FailureAnalysis")
    if ($schemaVersion -eq 2) {
        $advisoryProperties += "FailurePatternAnalysis"
    }
    $actualAdvisoryProperties =
        @($IncidentReport.AIAdvisories.PSObject.Properties.Name)
    if (
        @(
            Compare-Object `
                -ReferenceObject $confirmedFactsProperties `
                -DifferenceObject $actualConfirmedFactsProperties `
                -CaseSensitive
        ).Count -ne 0 -or
        @(
            Compare-Object `
                -ReferenceObject $advisoryProperties `
                -DifferenceObject $actualAdvisoryProperties `
                -CaseSensitive
        ).Count -ne 0
    ) {
        throw [System.IO.InvalidDataException]::new(
            "Incident report fact or advisory sections have an invalid structure."
        )
    }

    if (
        $schemaVersion -notin @(1, 2) -or
        [string]$IncidentReport.IncidentReference -notmatch "^INC-[A-F0-9]{24}$" -or
        [string]$IncidentReport.ConfirmedFacts.DeterministicClassification -ne
            "FAILURE" -or
        [string]::IsNullOrWhiteSpace(
            [string]$IncidentReport.ConfirmedFacts.ClassificationReason
        ) -or
        [string]$IncidentReport.HumanReviewStatus -ne "Required" -or
        [string]$IncidentReport.LifecycleState -notin @(
            "Detected",
            "Under Review",
            "Investigating",
            "Resolved",
            "Closed"
        ) -or
        [string]$IncidentReport.ConfirmedFacts.NotificationGenerationStatus -notin @(
            "Generated",
            "Pending",
            "Failed",
            "Suppressed as duplicate",
            "Unavailable"
        )
    ) {
        throw [System.IO.InvalidDataException]::new(
            "Incident report contains invalid classification, status, or identifier data."
        )
    }

    $IncidentReport.DetectionTimestampUtc = ConvertTo-IncidentUtcTimestamp `
        -Value $IncidentReport.DetectionTimestampUtc `
        -FieldName "Detection timestamp"
    $IncidentReport.ReportGeneratedAtUtc = ConvertTo-IncidentUtcTimestamp `
        -Value $IncidentReport.ReportGeneratedAtUtc `
        -FieldName "Report generation timestamp"
    $IncidentReport.ConfirmedFacts.ClassificationReason =
        ConvertTo-IncidentSafeText `
            -Text ([string]$IncidentReport.ConfirmedFacts.ClassificationReason)
    $IncidentReport.ConfirmedFacts.MatchedFailureConditions =
        Get-IncidentStringArray `
            -Value $IncidentReport.ConfirmedFacts.MatchedFailureConditions `
            -FieldName "Matched failure conditions"
    $IncidentReport.RecommendedInvestigationSteps =
        Get-IncidentStringArray `
            -Value $IncidentReport.RecommendedInvestigationSteps `
            -FieldName "Recommended investigation steps"
    $IncidentReport.UnavailableInformation =
        Get-IncidentStringArray `
            -Value $IncidentReport.UnavailableInformation `
            -FieldName "Unavailable information"

    $allowedCategories = @(
        "NETWORK_OR_DEPENDENCY",
        "AUTHENTICATION_OR_AUTHORIZATION",
        "RESOURCE_CONSTRAINT",
        "CONFIGURATION",
        "TRANSIENT_OR_RETRYABLE"
    )
    $stepCatalog = @()
    if (Get-Command Get-FailureAnalysisInvestigationCatalog -ErrorAction SilentlyContinue) {
        $stepCatalog = @(
            (Get-FailureAnalysisInvestigationCatalog).Values
        )
    }
    foreach ($step in $IncidentReport.RecommendedInvestigationSteps) {
        if ($stepCatalog -notcontains $step) {
            throw [System.IO.InvalidDataException]::new(
                "Incident report contains an unsupported investigation step."
            )
        }
    }

    if ($null -ne $IncidentReport.ConfirmedFacts.RecoveryInformation) {
        $recoveryProperties = @(
            "MatchedRecoveryConditions",
            "Outcome",
            "EvidenceType"
        )
        $actualRecoveryProperties = @(
            $IncidentReport.ConfirmedFacts.RecoveryInformation.PSObject.Properties.Name
        )
        if (
            @(
                Compare-Object `
                    -ReferenceObject $recoveryProperties `
                    -DifferenceObject $actualRecoveryProperties `
                    -CaseSensitive
            ).Count -ne 0 -or
            [string]$IncidentReport.ConfirmedFacts.RecoveryInformation.Outcome -ne
                "Mentioned; final recovery is not confirmed." -or
            [string]$IncidentReport.ConfirmedFacts.RecoveryInformation.EvidenceType -ne
                "Deterministic classifier match"
        ) {
            throw [System.IO.InvalidDataException]::new(
                "Incident recovery information has an invalid structure."
            )
        }
        $IncidentReport.ConfirmedFacts.RecoveryInformation.MatchedRecoveryConditions =
            Get-IncidentStringArray `
                -Value $IncidentReport.ConfirmedFacts.RecoveryInformation.MatchedRecoveryConditions `
                -FieldName "Matched recovery conditions"
    }

    if ($null -ne $IncidentReport.AIAdvisories.Interpretation) {
        $interpretation = $IncidentReport.AIAdvisories.Interpretation
        $interpretationProperties = @(
            "SuggestedClassification",
            "Confidence",
            "EvidencePhraseCount",
            "EvidenceTextIncluded",
            "ExplanationIncluded",
            "HumanReviewRequired"
        )
        $actualInterpretationProperties =
            @($interpretation.PSObject.Properties.Name)
        if (
            @(
                Compare-Object `
                    -ReferenceObject $interpretationProperties `
                    -DifferenceObject $actualInterpretationProperties `
                    -CaseSensitive
            ).Count -ne 0 -or
            [string]$interpretation.SuggestedClassification -notin @(
                "FAILURE",
                "SUCCESS",
                "UNKNOWN"
            ) -or
            [int]$interpretation.EvidencePhraseCount -lt 0 -or
            $interpretation.EvidenceTextIncluded -ne $false -or
            $interpretation.ExplanationIncluded -ne $false -or
            $interpretation.HumanReviewRequired -ne $true
        ) {
            throw [System.IO.InvalidDataException]::new(
                "Incident report contains invalid AI interpretation data."
            )
        }
        $interpretation.Confidence = ConvertTo-IncidentConfidence `
            -Value $interpretation.Confidence `
            -FieldName "AI interpretation confidence"
    }

    if ($null -ne $IncidentReport.AIAdvisories.FailureAnalysis) {
        $analysis = $IncidentReport.AIAdvisories.FailureAnalysis
        if (
            -not (Get-Command Get-FailureAnalysisRootCauseCatalog -ErrorAction SilentlyContinue) -or
            -not (Get-Command Get-FailureAnalysisInvestigationCatalog -ErrorAction SilentlyContinue)
        ) {
            throw [System.IO.InvalidDataException]::new(
                "AI failure-analysis validation catalogs are unavailable."
            )
        }
        $rootCauseCatalog = Get-FailureAnalysisRootCauseCatalog
        $analysisProperties = @(
            "AnalysisStatus",
            "Confidence",
            "ObservedEvidenceCount",
            "EvidenceTextIncluded",
            "FailureSummaryIncluded",
            "PossibleRootCauses",
            "RecoveryEvidenceCount",
            "RecoveryEvidenceTextIncluded",
            "MissingInformationCount",
            "MissingInformationTextIncluded",
            "RecommendedInvestigationSteps",
            "HumanReviewRequired"
        )
        $actualAnalysisProperties = @($analysis.PSObject.Properties.Name)
        if (
            @(
                Compare-Object `
                    -ReferenceObject $analysisProperties `
                    -DifferenceObject $actualAnalysisProperties `
                    -CaseSensitive
            ).Count -ne 0 -or
            [string]$analysis.AnalysisStatus -notin @(
                "ADVISORY_AVAILABLE",
                "INSUFFICIENT_EVIDENCE"
            ) -or
            $analysis.ObservedEvidenceCount -is [bool] -or
            [int]$analysis.ObservedEvidenceCount -lt 0 -or
            $analysis.RecoveryEvidenceCount -is [bool] -or
            [int]$analysis.RecoveryEvidenceCount -lt 0 -or
            $analysis.MissingInformationCount -is [bool] -or
            [int]$analysis.MissingInformationCount -lt 0 -or
            $analysis.EvidenceTextIncluded -ne $false -or
            $analysis.FailureSummaryIncluded -ne $false -or
            $analysis.RecoveryEvidenceTextIncluded -ne $false -or
            $analysis.MissingInformationTextIncluded -ne $false -or
            $analysis.HumanReviewRequired -ne $true
        ) {
            throw [System.IO.InvalidDataException]::new(
                "Incident report contains invalid AI failure-analysis data."
            )
        }
        $analysis.Confidence = ConvertTo-IncidentConfidence `
            -Value $analysis.Confidence `
            -FieldName "AI failure-analysis confidence"

        foreach ($cause in @($analysis.PossibleRootCauses)) {
            $causeProperties = @(
                "Category",
                "Suggestion",
                "IsConfirmed",
                "SupportingEvidenceCount",
                "EvidenceTextIncluded"
            )
            $actualCauseProperties = @($cause.PSObject.Properties.Name)
            if (
                @(
                    Compare-Object `
                        -ReferenceObject $causeProperties `
                        -DifferenceObject $actualCauseProperties `
                        -CaseSensitive
                ).Count -ne 0 -or
                $allowedCategories -notcontains [string]$cause.Category -or
                -not $rootCauseCatalog.ContainsKey([string]$cause.Category) -or
                [string]$cause.Suggestion -ne
                    [string]$rootCauseCatalog[[string]$cause.Category] -or
                $cause.IsConfirmed -ne $false -or
                $cause.EvidenceTextIncluded -ne $false -or
                [int]$cause.SupportingEvidenceCount -lt 0
            ) {
                throw [System.IO.InvalidDataException]::new(
                    "Incident report contains an invalid possible root cause."
                )
            }
        }

        $analysisSteps = Get-IncidentStringArray `
            -Value $analysis.RecommendedInvestigationSteps `
            -FieldName "AI investigation steps"
        foreach ($step in $analysisSteps) {
            if ($stepCatalog -notcontains $step) {
                throw [System.IO.InvalidDataException]::new(
                    "Incident report contains an unsupported AI investigation step."
                )
            }
        }
        $analysis.RecommendedInvestigationSteps = $analysisSteps
        $IncidentReport.RecommendedInvestigationSteps = $analysisSteps
    }

    if (
        $schemaVersion -eq 2 -and
        $null -ne $IncidentReport.AIAdvisories.FailurePatternAnalysis
    ) {
        $IncidentReport.AIAdvisories.FailurePatternAnalysis =
            ConvertTo-IncidentFailurePatternAnalysis `
                -Analysis $IncidentReport.AIAdvisories.FailurePatternAnalysis
    }
}


function Get-IncidentSummaryRow {

    param(
        [Parameter(Mandatory = $true)]
        $IncidentReport
    )

    $aiInterpretationStatus = "Unavailable"
    if ($null -ne $IncidentReport.AIAdvisories.Interpretation) {
        $aiInterpretationStatus =
            [string]$IncidentReport.AIAdvisories.Interpretation.SuggestedClassification
    }
    $aiFailureAnalysisStatus = "Unavailable"
    if ($null -ne $IncidentReport.AIAdvisories.FailureAnalysis) {
        $aiFailureAnalysisStatus =
            [string]$IncidentReport.AIAdvisories.FailureAnalysis.AnalysisStatus
    }
    $failurePatternAnalysisStatus = "Unavailable"
    $recurringPatternCount = 0
    if (
        $null -ne $IncidentReport.AIAdvisories.PSObject.Properties["FailurePatternAnalysis"] -and
        $null -ne $IncidentReport.AIAdvisories.FailurePatternAnalysis
    ) {
        $failurePatternAnalysisStatus =
            [string]$IncidentReport.AIAdvisories.FailurePatternAnalysis.AnalysisStatus
        $recurringPatternCount = @(
            $IncidentReport.AIAdvisories.FailurePatternAnalysis.Patterns
        ).Count
    }
    $recoverySummary = "Not available"
    if ($null -ne $IncidentReport.ConfirmedFacts.RecoveryInformation) {
        $recoverySummary = "Recovery condition mentioned; outcome not confirmed."
    }
    $possibleRootCauses = @()
    if ($null -ne $IncidentReport.AIAdvisories.FailureAnalysis) {
        $possibleRootCauses = @(
            $IncidentReport.AIAdvisories.FailureAnalysis.PossibleRootCauses |
                ForEach-Object { [string]$_.Suggestion }
        )
    }

    return [PSCustomObject]@{
        IncidentReference = [string]$IncidentReport.IncidentReference
        DetectionTimestampUtc = [string]$IncidentReport.DetectionTimestampUtc
        DeterministicClassification = [string]$IncidentReport.ConfirmedFacts.DeterministicClassification
        ClassificationReason = [string]$IncidentReport.ConfirmedFacts.ClassificationReason
        MatchedFailureConditions = @(
            $IncidentReport.ConfirmedFacts.MatchedFailureConditions
        ) -join "; "
        RecoveryInformation = $recoverySummary
        NotificationGenerationStatus = [string]$IncidentReport.ConfirmedFacts.NotificationGenerationStatus
        AIInterpretationStatus = $aiInterpretationStatus
        AIFailureAnalysisStatus = $aiFailureAnalysisStatus
        FailurePatternAnalysisStatus = $failurePatternAnalysisStatus
        RecurringPatternCount = $recurringPatternCount
        PossibleRootCauses = $possibleRootCauses -join "; "
        HumanReviewStatus = [string]$IncidentReport.HumanReviewStatus
        RecommendedInvestigationSteps = @(
            $IncidentReport.RecommendedInvestigationSteps
        ) -join "; "
        LifecycleState = [string]$IncidentReport.LifecycleState
        ReportGeneratedAtUtc = [string]$IncidentReport.ReportGeneratedAtUtc
    }
}


function Get-IncidentDailySummary {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,

        [Parameter(Mandatory = $true)]
        [datetime]$ReportDate
    )

    $incidentRoot = Join-Path $ProjectRoot "reports\incidents"
    $latestByReference = @{}
    $issues = @()

    if (Test-Path -LiteralPath $incidentRoot -PathType Container) {
        foreach ($file in @(
            Get-ChildItem `
                -LiteralPath $incidentRoot `
                -Filter "incident-*.json" `
                -File `
                -Recurse
        )) {
            try {
                $report = Read-IncidentReportFile -Path $file.FullName
                $existing = $latestByReference[[string]$report.IncidentReference]
                if (
                    $null -eq $existing -or
                    [datetime]$report.ReportGeneratedAtUtc -gt
                        [datetime]$existing.ReportGeneratedAtUtc
                ) {
                    $latestByReference[[string]$report.IncidentReference] = $report
                }
            }
            catch {
                $issues += "Invalid incident report ignored: $($file.Name)"
            }
        }
    }

    $dateText = $ReportDate.ToString("yyyy-MM-dd")
    $incidents = @(
        $latestByReference.Values |
            Where-Object {
                try {
                    ([datetime]$_.DetectionTimestampUtc).ToUniversalTime().
                        ToString("yyyy-MM-dd") -eq $dateText
                }
                catch {
                    $false
                }
            } |
            Sort-Object DetectionTimestampUtc
    )

    return [PSCustomObject]@{
        ReportDate = $dateText
        TotalIncidents = $incidents.Count
        FailureIncidents = @(
            $incidents |
                Where-Object {
                    $_.ConfirmedFacts.DeterministicClassification -eq "FAILURE"
                }
        ).Count
        Incidents = $incidents
        DataQualityIssues = $issues
    }
}


function Write-IncidentCsvSnapshot {

    param(
        [Parameter(Mandatory = $true)]
        [string]$Path,

        [Parameter(Mandatory = $true)]
        [array]$Rows
    )

    if ($Rows.Count -eq 0) {
        $Rows = @([PSCustomObject]@{
            IncidentReference = ""
            DetectionTimestampUtc = ""
            DeterministicClassification = ""
            ClassificationReason = ""
            MatchedFailureConditions = ""
            RecoveryInformation = ""
            NotificationGenerationStatus = ""
            AIInterpretationStatus = ""
            AIFailureAnalysisStatus = ""
            FailurePatternAnalysisStatus = ""
            RecurringPatternCount = 0
            PossibleRootCauses = ""
            HumanReviewStatus = ""
            RecommendedInvestigationSteps = ""
            LifecycleState = ""
            ReportGeneratedAtUtc = ""
        })
    }

    $content = @(
        $Rows |
            ConvertTo-Csv -NoTypeInformation
    ) -join [Environment]::NewLine
    Write-IncidentUniqueFile -Path $Path -Content $content
}


function Export-IncidentReport {

    param(
        [Parameter(Mandatory = $true)]
        $IncidentReport,

        [string]$ProjectRoot
    )

    $resolvedRoot = Resolve-IncidentProjectRoot -ProjectRoot $ProjectRoot
    Assert-IncidentReportData -IncidentReport $IncidentReport

    $incidentDirectory = Join-Path `
        (Join-Path $resolvedRoot "reports\incidents") `
        ([string]$IncidentReport.IncidentReference)
    if (-not (Test-Path -LiteralPath $incidentDirectory -PathType Container)) {
        New-Item -ItemType Directory -Path $incidentDirectory -Force |
            Out-Null
    }

    $latest = Get-LatestIncidentReport `
        -ProjectRoot $resolvedRoot `
        -IncidentReference ([string]$IncidentReport.IncidentReference)
    $action = "Created"
    if ($null -ne $latest) {
        $IncidentReport.DetectionTimestampUtc =
            [string]$latest.Report.DetectionTimestampUtc
        $IncidentReport.LifecycleState =
            [string]$latest.Report.LifecycleState
        $IncidentReport.HumanReviewStatus =
            [string]$latest.Report.HumanReviewStatus

        if (
            $IncidentReport.ConfirmedFacts.NotificationGenerationStatus -eq
                "Unavailable" -and
            $latest.Report.ConfirmedFacts.NotificationGenerationStatus -ne
                "Unavailable"
        ) {
            $IncidentReport.ConfirmedFacts.NotificationGenerationStatus =
                [string]$latest.Report.ConfirmedFacts.NotificationGenerationStatus
        }
        if (
            $null -eq $IncidentReport.ConfirmedFacts.RecoveryInformation -and
            $null -ne $latest.Report.ConfirmedFacts.RecoveryInformation
        ) {
            $IncidentReport.ConfirmedFacts.RecoveryInformation =
                $latest.Report.ConfirmedFacts.RecoveryInformation
        }
        if (
            $null -eq $IncidentReport.AIAdvisories.Interpretation -and
            $null -ne $latest.Report.AIAdvisories.Interpretation
        ) {
            $IncidentReport.AIAdvisories.Interpretation =
                $latest.Report.AIAdvisories.Interpretation
        }
        if (
            $null -eq $IncidentReport.AIAdvisories.FailureAnalysis -and
            $null -ne $latest.Report.AIAdvisories.FailureAnalysis
        ) {
            $IncidentReport.AIAdvisories.FailureAnalysis =
                $latest.Report.AIAdvisories.FailureAnalysis
            $IncidentReport.RecommendedInvestigationSteps = @(
                $latest.Report.RecommendedInvestigationSteps
            )
        }
        if (
            $null -ne $IncidentReport.AIAdvisories.PSObject.Properties["FailurePatternAnalysis"] -and
            $null -eq $IncidentReport.AIAdvisories.FailurePatternAnalysis -and
            $null -ne $latest.Report.AIAdvisories.PSObject.Properties["FailurePatternAnalysis"] -and
            $null -ne $latest.Report.AIAdvisories.FailurePatternAnalysis
        ) {
            $IncidentReport.AIAdvisories.FailurePatternAnalysis =
                $latest.Report.AIAdvisories.FailurePatternAnalysis
        }
        Update-IncidentUnavailableInformation -IncidentReport $IncidentReport

        if (
            (Get-IncidentFingerprint -IncidentReport $IncidentReport) -eq
                (Get-IncidentFingerprint -IncidentReport $latest.Report)
        ) {
            return [PSCustomObject]@{
                Action = "Unchanged"
                IncidentReference = [string]$latest.Report.IncidentReference
                JsonPath = $latest.Path
                SummaryCsvPath = $null
                DailySummaryCsvPath = $null
                IncidentReport = $latest.Report
            }
        }
        $action = "Updated"
    }

    $IncidentReport.ReportGeneratedAtUtc =
        (Get-Date).ToUniversalTime().ToString("o")
    $suffix = (Get-Date).ToUniversalTime().ToString("yyyyMMddTHHmmssfffZ") +
        "-" + [guid]::NewGuid().ToString("N")
    $jsonPath = Join-Path $incidentDirectory "incident-$suffix.json"
    $json = ConvertTo-Json -InputObject $IncidentReport -Depth 12
    Write-IncidentUniqueFile -Path $jsonPath -Content $json

    $summaryCsvPath = Join-Path `
        $incidentDirectory `
        "incident-summary-$suffix.csv"
    $summaryRow = Get-IncidentSummaryRow -IncidentReport $IncidentReport
    Write-IncidentCsvSnapshot `
        -Path $summaryCsvPath `
        -Rows @($summaryRow)

    $reportDate = [datetime]$IncidentReport.DetectionTimestampUtc
    $dailySummary = Get-IncidentDailySummary `
        -ProjectRoot $resolvedRoot `
        -ReportDate $reportDate
    $dailyDirectory = Join-Path `
        $resolvedRoot `
        ("reports\daily\" + $reportDate.ToString("yyyy-MM-dd"))
    if (-not (Test-Path -LiteralPath $dailyDirectory -PathType Container)) {
        New-Item -ItemType Directory -Path $dailyDirectory -Force |
            Out-Null
    }
    $dailySummaryCsvPath = Join-Path `
        $dailyDirectory `
        "daily-incidents-$suffix.csv"
    $dailyRows = @(
        $dailySummary.Incidents |
            ForEach-Object {
                Get-IncidentSummaryRow -IncidentReport $_
            }
    )
    Write-IncidentCsvSnapshot `
        -Path $dailySummaryCsvPath `
        -Rows $dailyRows

    return [PSCustomObject]@{
        Action = $action
        IncidentReference = [string]$IncidentReport.IncidentReference
        JsonPath = $jsonPath
        SummaryCsvPath = $summaryCsvPath
        DailySummaryCsvPath = $dailySummaryCsvPath
        IncidentReport = $IncidentReport
    }
}


function Get-IncidentReport {

    param(
        [Parameter(Mandatory = $true)]
        [string]$IncidentReference,

        [string]$ProjectRoot
    )

    if ($IncidentReference -notmatch "^INC-[A-F0-9]{24}$") {
        throw [System.ArgumentException]::new(
            "Incident reference has an invalid format."
        )
    }
    $resolvedRoot = Resolve-IncidentProjectRoot -ProjectRoot $ProjectRoot
    $latest = Get-LatestIncidentReport `
        -ProjectRoot $resolvedRoot `
        -IncidentReference $IncidentReference
    if ($null -eq $latest) {
        throw [System.IO.FileNotFoundException]::new(
            "The requested incident report was not found."
        )
    }
    return $latest.Report
}


function Set-IncidentLifecycleState {

    param(
        [Parameter(Mandatory = $true)]
        [string]$IncidentReference,

        [Parameter(Mandatory = $true)]
        [ValidateSet(
            "Detected",
            "Under Review",
            "Investigating",
            "Resolved",
            "Closed"
        )]
        [string]$LifecycleState,

        [string]$ProjectRoot
    )

    $resolvedRoot = Resolve-IncidentProjectRoot -ProjectRoot $ProjectRoot
    $incident = Get-IncidentReport `
        -IncidentReference $IncidentReference `
        -ProjectRoot $resolvedRoot

    $incident.LifecycleState = $LifecycleState
    $incident.ReportGeneratedAtUtc =
        (Get-Date).ToUniversalTime().ToString("o")

    $incidentDirectory = Join-Path `
        (Join-Path $resolvedRoot "reports\incidents") `
        $IncidentReference
    $suffix = (Get-Date).ToUniversalTime().ToString("yyyyMMddTHHmmssfffZ") +
        "-" + [guid]::NewGuid().ToString("N")
    $jsonPath = Join-Path $incidentDirectory "incident-$suffix.json"
    $json = ConvertTo-Json -InputObject $incident -Depth 12
    Write-IncidentUniqueFile -Path $jsonPath -Content $json

    $summaryCsvPath = Join-Path `
        $incidentDirectory `
        "incident-summary-$suffix.csv"
    Write-IncidentCsvSnapshot `
        -Path $summaryCsvPath `
        -Rows @((Get-IncidentSummaryRow -IncidentReport $incident))

    $reportDate = [datetime]$incident.DetectionTimestampUtc
    $dailySummary = Get-IncidentDailySummary `
        -ProjectRoot $resolvedRoot `
        -ReportDate $reportDate
    $dailyDirectory = Join-Path `
        $resolvedRoot `
        ("reports\daily\" + $reportDate.ToString("yyyy-MM-dd"))
    if (-not (Test-Path -LiteralPath $dailyDirectory -PathType Container)) {
        New-Item -ItemType Directory -Path $dailyDirectory -Force |
            Out-Null
    }
    $dailySummaryCsvPath = Join-Path `
        $dailyDirectory `
        "daily-incidents-$suffix.csv"
    $dailyRows = @(
        $dailySummary.Incidents |
            ForEach-Object {
                Get-IncidentSummaryRow -IncidentReport $_
            }
    )
    Write-IncidentCsvSnapshot `
        -Path $dailySummaryCsvPath `
        -Rows $dailyRows

    return [PSCustomObject]@{
        IncidentReference = $IncidentReference
        LifecycleState = $LifecycleState
        JsonPath = $jsonPath
        SummaryCsvPath = $summaryCsvPath
        DailySummaryCsvPath = $dailySummaryCsvPath
    }
}
