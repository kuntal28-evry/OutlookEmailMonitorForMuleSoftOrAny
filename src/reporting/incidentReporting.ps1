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


. (Join-Path $PSScriptRoot "generalFailureDashboardScan.ps1")

function ConvertTo-IncidentSafeText {

    param(
        [AllowEmptyString()]
        [string]$Text,

        [ValidateRange(1, 2147483647)]
        [int]$MaximumLength = 500,

        [switch]$PreserveIdentifier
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
    if (-not $PreserveIdentifier) {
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
    }

    if ($safeText.Length -gt $MaximumLength) {
        $safeText = $safeText.Substring(0, $MaximumLength)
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
            Application = ConvertTo-IncidentSafeText -Text ([string]$Classification.Application)
            Environment = ConvertTo-IncidentSafeText -Text ([string]$Classification.Environment)
            JobName = ConvertTo-IncidentSafeText -Text ([string]$Classification.JobName)
            FlowName = ConvertTo-IncidentSafeText -Text ([string]$Classification.FlowName)
            Status = ConvertTo-IncidentSafeText -Text ([string]$Classification.ExtractedStatus)
            ErrorCode = ConvertTo-IncidentSafeText `
                -Text ([string]$Classification.ErrorCode) `
                -MaximumLength ([int]::MaxValue) `
                -PreserveIdentifier
            ErrorCategory = ConvertTo-IncidentSafeText -Text ([string]$Classification.ErrorCategory)
            ErrorMessage = ConvertTo-IncidentSafeText -Text ([string]$Classification.ErrorMessage)
            ErrorDescription = ConvertTo-IncidentSafeText -Text ([string]$Classification.ErrorDescription)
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


function ConvertTo-GeneralFailureHtmlText {

    param(
        $Value
    )

    if ($null -eq $Value) {
        return ""
    }
    return [System.Net.WebUtility]::HtmlEncode([string]$Value)
}


function Get-GeneralFailureHtmlValue {

    param(
        $Value
    )

    if ($null -eq $Value) {
        return "Not captured"
    }

    $text = [string]$Value
    if (
        [string]::IsNullOrWhiteSpace($text) -or
        $text -in @("Not available", "Unavailable", "[REDACTED]")
    ) {
        return "Not captured"
    }
    return $text
}


function Get-GeneralFailureReviewStatePath {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot
    )

    return Join-Path $ProjectRoot "state\generalFailureReviewState.json"
}


function New-GeneralFailureReviewState {

    $bytes = New-Object byte[] 32
    $generator = [System.Security.Cryptography.RandomNumberGenerator]::Create()
    try {
        $generator.GetBytes($bytes)
        $token = ([System.BitConverter]::ToString($bytes)).Replace("-", "")
    }
    finally {
        $generator.Dispose()
    }

    return [PSCustomObject]@{
        SchemaVersion = 1
        ActionToken = $token
        ConfiguredReviewerName = ""
        Records = @()
    }
}


function Get-GeneralFailureReviewState {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot
    )

    $path = Get-GeneralFailureReviewStatePath -ProjectRoot $ProjectRoot
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) {
        $newState = New-GeneralFailureReviewState
        Write-GeneralFailureReviewState `
            -ProjectRoot $ProjectRoot `
            -State $newState
        return $newState
    }

    try {
        $state = Get-Content -LiteralPath $path -Raw -ErrorAction Stop |
            ConvertFrom-Json -ErrorAction Stop
    }
    catch {
        throw [System.IO.InvalidDataException]::new(
            "General failure review state is unreadable or invalid; it was not changed."
        )
    }

    if (
        $null -eq $state -or
        $state.SchemaVersion -ne 1 -or
        [string]$state.ActionToken -notmatch "^[A-Fa-f0-9]{64}$" -or
        $state.Records -isnot [array]
    ) {
        throw [System.IO.InvalidDataException]::new(
            "General failure review state has an unsupported structure; it was not changed."
        )
    }

    $seen = [System.Collections.Generic.HashSet[string]]::new(
        [System.StringComparer]::OrdinalIgnoreCase
    )
    foreach ($record in @($state.Records)) {
        if (
            [string]$record.IncidentReference -notmatch "^INC-[A-F0-9]{24}$" -or
            [string]$record.Fingerprint -notmatch "^[A-Fa-f0-9]{64}$" -or
            -not $seen.Add([string]$record.IncidentReference) -or
            [string]$record.ReviewStatus -notin @("Required", "Reviewed")
        ) {
            throw [System.IO.InvalidDataException]::new(
                "General failure review state contains an invalid or duplicate record."
            )
        }
        if ([string]$record.ReviewStatus -eq "Reviewed") {
            if (
                [string]::IsNullOrWhiteSpace([string]$record.ReviewerName) -or
                [string]$record.ReviewedAt -notmatch "(?:Z|[+-]\d{2}:\d{2})$"
            ) {
                throw [System.IO.InvalidDataException]::new(
                    "General failure review state contains incomplete review metadata."
                )
            }
        }
    }

    return $state
}


function Write-GeneralFailureReviewState {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,
        [Parameter(Mandatory = $true)]
        $State
    )

    $statePath = Get-GeneralFailureReviewStatePath -ProjectRoot $ProjectRoot
    $stateDirectory = Split-Path -Parent $statePath
    if (-not (Test-Path -LiteralPath $stateDirectory -PathType Container)) {
        New-Item -ItemType Directory -Path $stateDirectory -Force | Out-Null
    }
    $temporaryPath = $statePath + "." + [guid]::NewGuid().ToString("N") + ".tmp"
    try {
        [System.IO.File]::WriteAllText(
            $temporaryPath,
            (ConvertTo-Json -InputObject $State -Depth 8),
            [System.Text.UTF8Encoding]::new($false)
        )
        if (Test-Path -LiteralPath $statePath -PathType Leaf) {
            $backupPath = $statePath + "." + [guid]::NewGuid().ToString("N") + ".bak"
            [System.IO.File]::Replace($temporaryPath, $statePath, $backupPath)
            if (Test-Path -LiteralPath $backupPath -PathType Leaf) {
                Remove-Item -LiteralPath $backupPath -Force
            }
        }
        else {
            [System.IO.File]::Move($temporaryPath, $statePath)
        }
    }
    catch {
        if (Test-Path -LiteralPath $temporaryPath -PathType Leaf) {
            Remove-Item -LiteralPath $temporaryPath -Force
        }
        throw [System.IO.IOException]::new(
            "Unable to atomically persist general failure review state.",
            $_.Exception
        )
    }
}


function Set-GeneralFailureIncidentReviewed {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,
        [Parameter(Mandatory = $true)]
        [string]$IncidentReference,
        [Parameter(Mandatory = $true)]
        [string]$Fingerprint,
        [Parameter(Mandatory = $true)]
        [string]$ActionToken,
        [AllowEmptyString()]
        [string]$ReviewerName = "",
        [datetimeoffset]$Now = [datetimeoffset]::Now
    )

    if (
        $IncidentReference -notmatch "^INC-[A-F0-9]{24}$" -or
        $Fingerprint -notmatch "^[A-Fa-f0-9]{64}$"
    ) {
        throw [System.ArgumentException]::new(
            "The review action contains an invalid incident reference or fingerprint."
        )
    }

    $resolvedRoot = [System.IO.Path]::GetFullPath($ProjectRoot)
    $sha256 = [System.Security.Cryptography.SHA256]::Create()
    try {
        $bytes = [System.Text.Encoding]::UTF8.GetBytes(
            $resolvedRoot.ToLowerInvariant()
        )
        $rootHash = ([System.BitConverter]::ToString(
            $sha256.ComputeHash($bytes)
        )).Replace("-", "").Substring(0, 32)
    }
    finally {
        $sha256.Dispose()
    }
    $mutex = [System.Threading.Mutex]::new(
        $false,
        "Local\OutlookEmailMonitor-GeneralFailureReview-" + $rootHash
    )
    $acquired = $false
    try {
        try {
            $acquired = $mutex.WaitOne([TimeSpan]::FromSeconds(15))
        }
        catch [System.Threading.AbandonedMutexException] {
            $acquired = $true
        }
        if (-not $acquired) {
            throw [System.TimeoutException]::new(
                "The general failure review state is busy."
            )
        }

        $state = Get-GeneralFailureReviewState -ProjectRoot $resolvedRoot
        if (
            -not [string]::Equals(
                [string]$state.ActionToken,
                [string]$ActionToken,
                [System.StringComparison]::Ordinal
            )
        ) {
            throw [System.UnauthorizedAccessException]::new(
                "The review action token is invalid."
            )
        }

        $record = @(
            $state.Records | Where-Object {
                [string]$_.IncidentReference -ieq $IncidentReference
            }
        ) | Select-Object -First 1
        if ($null -ne $record -and $record.ReviewStatus -eq "Reviewed") {
            return [PSCustomObject]@{
                Changed = $false
                ReviewStatus = "Reviewed"
                ReviewerName = [string]$record.ReviewerName
                ReviewedAt = [string]$record.ReviewedAt
            }
        }

        $safeReviewerName = [regex]::Replace(
            ([string]$ReviewerName),
            "\s+",
            " "
        ).Trim()
        if ([string]::IsNullOrWhiteSpace($safeReviewerName)) {
            $safeReviewerName = [regex]::Replace(
                ([string]$state.ConfiguredReviewerName),
                "\s+",
                " "
            ).Trim()
        }
        if ([string]::IsNullOrWhiteSpace($safeReviewerName)) {
            throw [System.ArgumentException]::new(
                "A reviewer name is required before a failure can be marked reviewed."
            )
        }
        if ($safeReviewerName.Length -gt 100) {
            $safeReviewerName = $safeReviewerName.Substring(0, 100)
        }

        $reviewedAt = $Now.ToString("o")
        $originalReceivedTime = $null
        $failureRoot = Join-Path $resolvedRoot "reports\failure-emails"
        if (Test-Path -LiteralPath $failureRoot -PathType Container) {
            foreach ($failureFile in Get-ChildItem -LiteralPath $failureRoot -Filter "*.jsonl" -File -Recurse) {
                $failureReader = $null
                try {
                    $failureReader = [System.IO.File]::OpenText(
                        $failureFile.FullName
                    )
                    while ($null -ne ($line = $failureReader.ReadLine())) {
                        if ([string]::IsNullOrWhiteSpace($line)) { continue }
                        try {
                            $failure = $line | ConvertFrom-Json -ErrorAction Stop
                            if ([string]$failure.IncidentId -ieq $IncidentReference) {
                                $originalReceivedTime = [string]$failure.ReceivedTime
                                break
                            }
                        }
                        catch { continue }
                    }
                }
                finally {
                    if ($null -ne $failureReader) {
                        $failureReader.Dispose()
                    }
                }
                if ($null -ne $originalReceivedTime) {
                    break
                }
            }
        }

        if ($null -eq $record) {
            $record = [PSCustomObject]@{
                IncidentReference = $IncidentReference
                Fingerprint = $Fingerprint.ToUpperInvariant()
                OriginalReceivedTime = $originalReceivedTime
                ReviewStatus = "Reviewed"
                ReviewerName = $safeReviewerName
                ReviewedAt = $reviewedAt
            }
            $state.Records = @($state.Records) + $record
        }
        else {
            $record.ReviewStatus = "Reviewed"
            $record.ReviewerName = $safeReviewerName
            $record.ReviewedAt = $reviewedAt
            if (
                [string]::IsNullOrWhiteSpace([string]$record.OriginalReceivedTime) -and
                $null -ne $originalReceivedTime
            ) {
                $record.OriginalReceivedTime = $originalReceivedTime
            }
        }
        $state.ConfiguredReviewerName = $safeReviewerName
        Write-GeneralFailureReviewState `
            -ProjectRoot $resolvedRoot `
            -State $state

        $latest = Get-LatestIncidentReport `
            -ProjectRoot $resolvedRoot `
            -IncidentReference $IncidentReference
        if ($null -ne $latest) {
            $incident = $latest.Report
            $incident.HumanReviewStatus = "Reviewed"
            $incident.ReportGeneratedAtUtc =
                [datetimeoffset]::UtcNow.ToString("o")
            $incidentDirectory = Join-Path `
                (Join-Path $resolvedRoot "reports\incidents") `
                $IncidentReference
            $suffix = [datetimeoffset]::UtcNow.ToString("yyyyMMddTHHmmssfffZ") +
                "-" + [guid]::NewGuid().ToString("N")
            Write-IncidentUniqueFile `
                -Path (Join-Path $incidentDirectory "incident-$suffix.json") `
                -Content (ConvertTo-Json -InputObject $incident -Depth 12)
        }
        Write-GeneralFailureHtmlReport `
            -ProjectRoot $resolvedRoot `
            -Now $Now |
            Out-Null

        return [PSCustomObject]@{
            Changed = $true
            ReviewStatus = "Reviewed"
            ReviewerName = $safeReviewerName
            ReviewedAt = $reviewedAt
        }
    }
    finally {
        if ($acquired) {
            $mutex.ReleaseMutex()
        }
        $mutex.Dispose()
    }
}


function ConvertTo-GeneralFailureDashboardRecord {

    param(
        $Incident,
        $Failure
    )

    $incidentId = ""
    $incidentFacts = $null
    if ($null -ne $Incident) {
        $incidentId = [string]$Incident.IncidentReference
        $incidentFacts = $Incident.ConfirmedFacts
    }
    elseif ($null -ne $Failure) {
        $incidentId = [string]$Failure.IncidentId
    }
    if ($incidentId -notmatch "^INC-[A-Fa-f0-9]{24}$") {
        $incidentId = ""
    }

    $classification = $null
    if (
        $null -ne $incidentFacts -and
        $null -ne $incidentFacts.PSObject.Properties[
            "DeterministicClassification"
        ]
    ) {
        $classification = $incidentFacts.DeterministicClassification
    }
    elseif ($null -ne $Failure) {
        $classification = $Failure.Classification
    }

    $matchedConditions = @()
    if (
        $null -ne $incidentFacts -and
        $null -ne $incidentFacts.PSObject.Properties[
            "MatchedFailureConditions"
        ]
    ) {
        $matchedConditions = @($incidentFacts.MatchedFailureConditions)
    }
    if ($matchedConditions.Count -eq 0 -and $null -ne $Failure) {
        $matchedConditions = @($Failure.MatchedFailureConditions)
    }
    $safeMatchedConditions = @(
        foreach ($condition in $matchedConditions) {
            $safeCondition = Get-FailureEmailSafeText `
                -Text ([string]$condition) `
                -MaximumLength 500
            if (-not [string]::IsNullOrWhiteSpace($safeCondition)) {
                $safeCondition
            }
        }
    )
    $matchedConditionsText = if ($safeMatchedConditions.Count -eq 0) {
        "Not captured"
    }
    else {
        $safeMatchedConditions -join "; "
    }

    $subject = ""
    $application = ""
    $source = ""
    $receivedTime = ""
    $processedTime = ""
    $errorCode = ""
    $errorCategory = ""
    $errorMessage = ""
    $errorDescription = ""
    $fingerprint = ""
    if ($null -ne $Failure) {
        $subject = Get-FailureEmailSafeText `
            -Text ([string]$Failure.Subject) `
            -MaximumLength 500
        $application = Get-FailureEmailSafeText `
            -Text ([string]$Failure.Application) `
            -MaximumLength 120
        $source = Get-FailureEmailSafeText `
            -Text ([string]$Failure.SourceId) `
            -MaximumLength 64
        $receivedTime = [string]$Failure.ReceivedTime
        $processedTime = [string]$Failure.ProcessedAt
        $errorCode = Get-FailureEmailSafeText `
            -Text ([string]$Failure.ErrorCode) `
            -MaximumLength ([int]::MaxValue) `
            -PreserveIdentifier
        $errorCategory = Get-FailureEmailSafeText `
            -Text ([string]$Failure.ErrorCategory) `
            -MaximumLength 120
        $errorMessage = Get-FailureEmailSafeText `
            -Text ([string]$Failure.ErrorMessage) `
            -MaximumLength 500
        $errorDescription = Get-FailureEmailSafeText `
            -Text ([string]$Failure.ErrorDescription) `
            -MaximumLength 500
        $fingerprint = [string]$Failure.Fingerprint
    }
    if ($null -ne $incidentFacts) {
        if ([string]::IsNullOrWhiteSpace($errorCode)) {
            $errorCode = Get-FailureEmailSafeText `
                -Text ([string]$incidentFacts.ErrorCode) `
                -MaximumLength ([int]::MaxValue) `
                -PreserveIdentifier
        }
        if ([string]::IsNullOrWhiteSpace($errorCategory)) {
            $errorCategory = Get-FailureEmailSafeText `
                -Text ([string]$incidentFacts.ErrorCategory) `
                -MaximumLength 120
        }
        if ([string]::IsNullOrWhiteSpace($errorMessage)) {
            $errorMessage = Get-FailureEmailSafeText `
                -Text ([string]$incidentFacts.ErrorMessage) `
                -MaximumLength 500
        }
        if ([string]::IsNullOrWhiteSpace($errorDescription)) {
            $errorDescription = Get-FailureEmailSafeText `
                -Text ([string]$incidentFacts.ErrorDescription) `
                -MaximumLength 500
        }
    }
    if (
        [string]::IsNullOrWhiteSpace($fingerprint) -and
        -not [string]::IsNullOrWhiteSpace($incidentId)
    ) {
        $sha = [System.Security.Cryptography.SHA256]::Create()
        try {
            $bytes = [System.Text.Encoding]::UTF8.GetBytes(
                "IncidentReference:" + $incidentId
            )
            $fingerprint = ([System.BitConverter]::ToString(
                $sha.ComputeHash($bytes)
            )).Replace("-", "")
        }
        finally {
            $sha.Dispose()
        }
    }

    $reviewStatus = ""
    $lifecycleState = ""
    $reviewer = ""
    $reviewedAt = ""
    if ($null -ne $Incident) {
        $reviewStatus = [string]$Incident.HumanReviewStatus
        $lifecycleState = [string]$Incident.LifecycleState
    }
    if ($null -ne $Global:GeneralFailureReviewStateCache) {
        $reviewRecord = @(
            $Global:GeneralFailureReviewStateCache.Records |
                Where-Object {
                    [string]$_.IncidentReference -eq $incidentId
                }
        ) | Select-Object -First 1
        if (
            $null -ne $reviewRecord -and
            [string]$reviewRecord.ReviewStatus -eq "Reviewed"
        ) {
            $reviewStatus = "Reviewed"
            $reviewer = [string]$reviewRecord.ReviewerName
            $reviewedAt = [string]$reviewRecord.ReviewedAt
        }
    }
    if (
        $null -ne $Failure -and
        $reviewStatus -notin @("Required", "Reviewed")
    ) {
        $reviewStatus = "Required"
    }

    return [PSCustomObject]@{
        IncidentId = Get-GeneralFailureHtmlValue -Value $incidentId
        Subject = Get-GeneralFailureHtmlValue -Value $subject
        Application = Get-GeneralFailureHtmlValue -Value $application
        Source = Get-GeneralFailureHtmlValue -Value $source
        Classification = Get-GeneralFailureHtmlValue -Value $classification
        ReceivedTime = Get-GeneralFailureHtmlValue -Value $receivedTime
        ProcessedTime = Get-GeneralFailureHtmlValue -Value $processedTime
        MatchedFailureConditions = Get-GeneralFailureHtmlValue `
            -Value $matchedConditionsText
        ErrorCode = Get-GeneralFailureHtmlValue -Value $errorCode
        ErrorCategory = Get-GeneralFailureHtmlValue -Value $errorCategory
        ErrorMessage = Get-GeneralFailureHtmlValue -Value $errorMessage
        ErrorDescription = Get-GeneralFailureHtmlValue -Value $errorDescription
        HumanReviewStatus = Get-GeneralFailureHtmlValue -Value $reviewStatus
        Reviewer = Get-GeneralFailureHtmlValue -Value $reviewer
        ReviewedAt = Get-GeneralFailureHtmlValue -Value $reviewedAt
        Fingerprint = Get-GeneralFailureHtmlValue -Value $fingerprint
        ReviewSource = "General"
        ReviewActionToken = [string]$Global:GeneralFailureReviewStateCache.ActionToken
        LifecycleState = Get-GeneralFailureHtmlValue -Value $lifecycleState
    }
}


function Test-GeneralFailureDashboardMuleSoftSourceEnabled {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot
    )

    $sourcesPath = Join-Path $ProjectRoot "config\email-sources.json"
    if (-not (Test-Path -LiteralPath $sourcesPath -PathType Leaf)) {
        return $false
    }

    if (-not (Get-Command Import-EmailMonitorConfiguration `
                -ErrorAction SilentlyContinue)) {
        . (Join-Path $ProjectRoot "src\engine\configurationLoader.ps1")
    }
    $configuration = Import-EmailMonitorConfiguration `
        -ProjectRoot $ProjectRoot
    return @(
        $configuration.Sources |
            Where-Object {
                [string]$_.id -eq "mulesoft" -and
                $_.enabled -eq $true
            }
    ).Count -eq 1
}


function ConvertTo-GeneralFailureDashboardMuleSoftRecord {

    param(
        [Parameter(Mandatory = $true)]
        $Failure,

        [Parameter(Mandatory = $true)]
        [string]$ActionToken
    )

    $fingerprint = [string]$Failure.Fingerprint
    $incidentId = Get-IncidentReference `
        -IncidentIdentifier ("MuleSoftFingerprint:" + $fingerprint)
    $reviewStatus = if ([string]$Failure.ReviewStatus -eq "Reviewed") {
        "Reviewed"
    }
    else {
        "Required"
    }

    return [PSCustomObject]@{
        IncidentId = $incidentId
        Subject = Get-GeneralFailureHtmlValue -Value $Failure.Subject
        Application = Get-GeneralFailureHtmlValue -Value $Failure.Application
        Source = "MuleSoft"
        Classification = "FAILURE"
        ReceivedTime = Get-GeneralFailureHtmlValue `
            -Value $Failure.OriginalReceivedTime
        ProcessedTime = Get-GeneralFailureHtmlValue `
            -Value $Failure.LastSeenAt
        MatchedFailureConditions = Get-GeneralFailureHtmlValue `
            -Value "MuleSoft configured failure evaluation"
        ErrorCode = Get-GeneralFailureHtmlValue -Value $Failure.ErrorCode
        ErrorCategory = "Not captured"
        ErrorMessage = Get-GeneralFailureHtmlValue -Value $Failure.ErrorMessage
        ErrorDescription = "Not captured"
        HumanReviewStatus = $reviewStatus
        Reviewer = Get-GeneralFailureHtmlValue -Value $Failure.ReviewerName
        ReviewedAt = Get-GeneralFailureHtmlValue -Value $Failure.ReviewedAt
        Fingerprint = $fingerprint
        ReviewSource = "MuleSoft"
        ReviewActionToken = $ActionToken
        LifecycleState = if ($Failure.Active) { "Active" } else { "Inactive" }
    }
}


function Get-GeneralFailureDashboardRecords {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,

        [datetimeoffset]$Now = [datetimeoffset]::UtcNow
    )

    $windowEnd = $Now.ToUniversalTime()
    $windowStart = $windowEnd.AddDays(-7)
    $Global:GeneralFailureReviewStateCache =
        Get-GeneralFailureReviewState -ProjectRoot $ProjectRoot
    $muleSoftSourceEnabled =
        Test-GeneralFailureDashboardMuleSoftSourceEnabled `
            -ProjectRoot $ProjectRoot

    $incidentRoot = Join-Path $ProjectRoot "reports\incidents"
    $incidents = [System.Collections.Generic.Dictionary[string, object]]::new(
        [System.StringComparer]::OrdinalIgnoreCase
    )
    if (Test-Path -LiteralPath $incidentRoot -PathType Container) {
        foreach ($directory in Get-ChildItem `
                -LiteralPath $incidentRoot `
                -Directory `
                -ErrorAction Stop) {
            if ($directory.Name -notmatch "^INC-[A-F0-9]{24}$") {
                continue
            }
            $latest = Get-LatestIncidentReport `
                -ProjectRoot $ProjectRoot `
                -IncidentReference $directory.Name
            if ($null -ne $latest) {
                $incidents.Add($directory.Name, $latest.Report)
            }
        }
    }

    $failures = @()
    $failureRoot = Join-Path $ProjectRoot "reports\failure-emails"
    if (Test-Path -LiteralPath $failureRoot -PathType Container) {
        $trackingConfiguration = Get-FailureEmailTrackingConfiguration `
            -ProjectRoot $ProjectRoot
        $displayTimeZone = Get-FailureEmailDisplayTimeZone `
            -Configuration $trackingConfiguration
        $startLocalDate = [System.TimeZoneInfo]::ConvertTime(
            $windowStart,
            $displayTimeZone
        ).Date
        $endLocalDate = [System.TimeZoneInfo]::ConvertTime(
            $windowEnd,
            $displayTimeZone
        ).Date
        $tracking = Get-FailureEmailTrackingPage `
            -ProjectRoot $ProjectRoot `
            -StartDate $startLocalDate `
            -EndDate $endLocalDate `
            -AllMatching
        if ($tracking.Availability -ne "Available") {
            throw [System.IO.InvalidDataException]::new(
                "The persisted failure register is unavailable or incomplete; the general HTML report was not refreshed."
            )
        }
        $failures = @($tracking.Records)
    }

    $latestReevaluations = Get-LatestFailureEmailReevaluations `
        -ProjectRoot $ProjectRoot
    foreach ($fingerprint in $latestReevaluations.Keys) {
        $event = $latestReevaluations[$fingerprint].Event
        if (
            [string]$event.NewClassification -ne "FAILURE" -and
            $incidents.ContainsKey([string]$event.IncidentReference)
        ) {
            $null = $incidents.Remove([string]$event.IncidentReference)
        }
    }

    $records = [System.Collections.Generic.List[object]]::new()
    $representedIncidentIds =
        [System.Collections.Generic.HashSet[string]]::new(
            [System.StringComparer]::OrdinalIgnoreCase
        )
    foreach ($failure in $failures) {
        $incidentId = [string]$failure.IncidentId
        $incident = $null
        if (
            $incidentId -match "^INC-[A-F0-9]{24}$" -and
            $incidents.ContainsKey($incidentId)
        ) {
            $incident = $incidents[$incidentId]
            $null = $representedIncidentIds.Add($incidentId)
        }
        $records.Add(
            (ConvertTo-GeneralFailureDashboardRecord `
                -Incident $incident `
                -Failure $failure)
        )
    }

    foreach ($incidentId in $incidents.Keys) {
        if (-not $representedIncidentIds.Contains($incidentId)) {
            $records.Add(
                (ConvertTo-GeneralFailureDashboardRecord `
                    -Incident $incidents[$incidentId] `
                    -Failure $null)
            )
        }
    }

    if ($muleSoftSourceEnabled) {
        if (-not (Get-Command Get-MuleSoftFailureDashboardRows `
                    -ErrorAction SilentlyContinue)) {
            . (Join-Path `
                    $ProjectRoot `
                    "src\reporting\muleSoftFailureDashboard.ps1")
        }
        $muleSoftState = Read-MuleSoftFailureDashboardState `
            -ProjectRoot $ProjectRoot
        foreach ($failure in Get-MuleSoftFailureDashboardRows `
                -State $muleSoftState `
                -Now $Now) {
            $records.Add(
                (ConvertTo-GeneralFailureDashboardMuleSoftRecord `
                    -Failure $failure `
                    -ActionToken ([string]$muleSoftState.ActionToken))
            )
        }
    }

    $activeRecords = [System.Collections.Generic.List[object]]::new()
    foreach ($record in $records) {
        $receivedTime = [datetimeoffset]::MinValue
        if (
            [datetimeoffset]::TryParse(
                [string]$record.ReceivedTime,
                [System.Globalization.CultureInfo]::InvariantCulture,
                [System.Globalization.DateTimeStyles]::None,
                [ref]$receivedTime
            ) -and
            $receivedTime.ToUniversalTime() -ge $windowStart -and
            $receivedTime.ToUniversalTime() -le $windowEnd
        ) {
            $activeRecords.Add($record)
        }
    }

    $deduplicated = [System.Collections.Generic.List[object]]::new()
    $fingerprintIndexes =
        [System.Collections.Generic.Dictionary[string, int]]::new(
            [System.StringComparer]::OrdinalIgnoreCase
        )
    foreach ($record in $activeRecords) {
        $fingerprint = [string]$record.Fingerprint
        if (
            $fingerprint -notmatch "^[A-Fa-f0-9]{64}$" -or
            -not $fingerprintIndexes.ContainsKey($fingerprint)
        ) {
            if ($fingerprint -match "^[A-Fa-f0-9]{64}$") {
                $fingerprintIndexes[$fingerprint] = $deduplicated.Count
            }
            $deduplicated.Add($record)
            continue
        }

        $existing = $deduplicated[$fingerprintIndexes[$fingerprint]]
        if (
            [string]$existing.HumanReviewStatus -ne "Reviewed" -and
            [string]$record.HumanReviewStatus -eq "Reviewed"
        ) {
            $existing.HumanReviewStatus = "Reviewed"
            $existing.Reviewer = $record.Reviewer
            $existing.ReviewedAt = $record.ReviewedAt
            $existing.ReviewSource = $record.ReviewSource
            $existing.ReviewActionToken = $record.ReviewActionToken
        }
        elseif (
            [string]$existing.HumanReviewStatus -ne "Reviewed" -and
            [string]$record.ReviewSource -eq "MuleSoft"
        ) {
            $existing.ReviewSource = $record.ReviewSource
            $existing.ReviewActionToken = $record.ReviewActionToken
        }
        foreach ($fieldName in @(
                "ErrorCode",
                "ErrorCategory",
                "ErrorMessage",
                "ErrorDescription"
            )) {
            if (
                [string]$existing.$fieldName -eq "Not captured" -and
                [string]$record.$fieldName -ne "Not captured"
            ) {
                $existing.$fieldName = $record.$fieldName
            }
        }
    }

    return @($deduplicated.ToArray())
}


function Format-GeneralFailureDashboardTimestamp {

    param(
        [AllowNull()]
        $Value,

        [Parameter(Mandatory = $true)]
        [System.TimeZoneInfo]$TimeZone
    )

    if ($null -eq $Value -or [string]::IsNullOrWhiteSpace([string]$Value)) {
        return "Not captured"
    }

    $timestamp = [datetimeoffset]::MinValue
    if (
        -not [datetimeoffset]::TryParse(
            [string]$Value,
            [System.Globalization.CultureInfo]::InvariantCulture,
            [System.Globalization.DateTimeStyles]::None,
            [ref]$timestamp
        )
    ) {
        return "Not captured"
    }

    return [System.TimeZoneInfo]::ConvertTime(
        $timestamp,
        $TimeZone
    ).ToString(
        "yyyy-MM-dd HH:mm:ss.fff",
        [System.Globalization.CultureInfo]::InvariantCulture
    )
}


function New-GeneralFailureDashboardHtml {

    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$Records,

        [Parameter(Mandatory = $true)]
        [string]$ReportGeneratedAt,

        [AllowEmptyString()]
        [string]$ActionToken = "",

        [Parameter(Mandatory = $true)]
        [System.TimeZoneInfo]$DisplayTimeZone,

        $ScanState = $null
    )

    $builder = [System.Text.StringBuilder]::new()
    [void]$builder.AppendLine("<!doctype html>")
    [void]$builder.AppendLine('<html lang="en"><head><meta charset="utf-8">')
    [void]$builder.AppendLine(
        '<meta name="viewport" content="width=device-width, initial-scale=1">'
    )
    [void]$builder.AppendLine("<title>General Failure Dashboard</title>")
    [void]$builder.AppendLine(@"
<style>
body { font-family: Segoe UI, Arial, sans-serif; color: #1f2937; margin: 2rem; }
h1 { color: #123b5d; }
.notice { border-left: 5px solid #2563a6; background: #edf5fc; padding: 1rem; }
.scan-error { border-left: 5px solid #b91c1c; background: #fef2f2; padding: 1rem; color: #7f1d1d; }
.muted { color: #4b5563; }
.table-wrap { overflow-x: auto; margin-top: 1rem; }
table { border-collapse: collapse; width: 100%; }
th, td { border: 1px solid #d1d5db; padding: .55rem; text-align: left; vertical-align: top; }
th { background: #eaf0f5; }
td { overflow-wrap: anywhere; white-space: pre-wrap; }
.summary{display:flex;gap:1rem;margin:1rem 0}.summary-card{border:1px solid #d1d5db;border-radius:6px;padding:.75rem 1rem;min-width:150px}.review-button,.scan-button{background:#1769aa;color:#fff;border:0;border-radius:4px;padding:.45rem .65rem;cursor:pointer}.reviewed{color:#17643a;font-weight:600}#action-status{min-height:1.25rem;color:#8a3400}
</style></head><body>
"@)
    [void]$builder.AppendLine("<h1>General Failure Dashboard</h1>")
    [void]$builder.AppendLine(
        '<p class="notice">This report is built from persisted general incident and failure records. It does not access Outlook. Sender addresses, mailbox identifiers, fingerprints, and email bodies are not included.</p>'
    )
    [void]$builder.AppendLine(
        "<p><strong>Report generated at (local):</strong> " +
        (ConvertTo-GeneralFailureHtmlText (
            Format-GeneralFailureDashboardTimestamp `
                -Value $ReportGeneratedAt `
                -TimeZone $DisplayTimeZone
        )) +
        "</p>"
    )
    $scanStatus = "Inbox scan has not completed yet."
    $lastSuccessfulScan = "Not captured"
    $scanError = ""
    if ($null -ne $ScanState) {
        switch ([string]$ScanState.Status) {
            "Succeeded" { $scanStatus = "Recent Inbox scan succeeded." }
            "Failed" { $scanStatus = "Recent Inbox scan failed." }
        }
        if (-not [string]::IsNullOrWhiteSpace(
                [string]$ScanState.LastSuccessfulScanAt
            )) {
            $lastSuccessfulScan = Format-GeneralFailureDashboardTimestamp `
                -Value $ScanState.LastSuccessfulScanAt `
                -TimeZone $DisplayTimeZone
        }
        $scanError = [string]$ScanState.LastError
    }
    [void]$builder.AppendLine(
        '<p><strong>Inbox scan status:</strong> ' +
        (ConvertTo-GeneralFailureHtmlText $scanStatus) +
        '</p><p><strong>Last successful scan (local):</strong> ' +
        (ConvertTo-GeneralFailureHtmlText $lastSuccessfulScan) +
        '</p>'
    )
    if (-not [string]::IsNullOrWhiteSpace($scanError)) {
        [void]$builder.AppendLine(
            '<p class="scan-error" role="alert"><strong>Scan error:</strong> ' +
            (ConvertTo-GeneralFailureHtmlText $scanError) +
            '</p>'
        )
    }
    [void]$builder.AppendLine(
        '<p><button id="scan-inbox-button" type="button" class="scan-button" onclick="scanInbox(this)">Refresh / Scan Inbox</button></p>'
    )
    [void]$builder.AppendLine(
        "<p><strong>Persisted records:</strong> $($Records.Count)</p>"
    )
    $pendingCount = @(
        $Records | Where-Object {
            [string]$_.HumanReviewStatus -in @("Required", "Not captured")
        }
    ).Count
    $reviewedCount = @(
        $Records | Where-Object {
            [string]$_.HumanReviewStatus -eq "Reviewed"
        }
    ).Count
    [void]$builder.AppendLine(
        "<div class=""summary""><div class=""summary-card""><strong>$($Records.Count)</strong><br>Total Failures</div>" +
        "<div class=""summary-card""><strong>$pendingCount</strong><br>Pending Reviews</div>" +
        "<div class=""summary-card""><strong>$reviewedCount</strong><br>Reviewed Failures</div></div>"
    )
    [void]$builder.AppendLine('<div id="action-status" role="status"></div>')
    [void]$builder.AppendLine(
        '<div class="table-wrap"><table><thead><tr>'
    )
    foreach ($heading in @(
            "Incident ID",
            "Subject",
            "Application",
            "Source",
            "Classification",
            "Received time (local)",
            "Processed time (local)",
            "Matched failure conditions",
            "Error code",
            "Error category",
            "Error message",
            "Error description",
            "Review status",
            "Reviewer",
            "Reviewed at (local)",
            "Lifecycle state",
            "Action"
        )) {
        [void]$builder.AppendLine(
            "<th>$(ConvertTo-GeneralFailureHtmlText $heading)</th>"
        )
    }
    [void]$builder.AppendLine("</tr></thead><tbody>")

    if ($Records.Count -eq 0) {
        [void]$builder.AppendLine(
            '<tr><td colspan="17">No persisted general failure or incident records were found.</td></tr>'
        )
    }
    else {
        foreach ($record in $Records) {
            [void]$builder.AppendLine("<tr>")
            foreach ($value in @(
                    $record.IncidentId,
                    $record.Subject,
                    $record.Application,
                    $record.Source,
                    $record.Classification,
                    (Format-GeneralFailureDashboardTimestamp `
                        -Value $record.ReceivedTime `
                        -TimeZone $DisplayTimeZone),
                    (Format-GeneralFailureDashboardTimestamp `
                        -Value $record.ProcessedTime `
                        -TimeZone $DisplayTimeZone),
                    $record.MatchedFailureConditions,
                    $record.ErrorCode,
                    $record.ErrorCategory,
                    $record.ErrorMessage,
                    $record.ErrorDescription,
                    $record.HumanReviewStatus,
                    $record.Reviewer,
                    (Format-GeneralFailureDashboardTimestamp `
                        -Value $record.ReviewedAt `
                        -TimeZone $DisplayTimeZone),
                    $record.LifecycleState
                )) {
                [void]$builder.AppendLine(
                    "<td>$(ConvertTo-GeneralFailureHtmlText $value)</td>"
                )
            }
            if ([string]$record.HumanReviewStatus -eq "Required") {
                $fingerprint = ""
                if (
                    $null -ne $record.PSObject.Properties["Fingerprint"]
                ) {
                    $fingerprint = [string]$record.Fingerprint
                }
                [void]$builder.AppendLine(
                    "<td><button type=""button"" class=""review-button"" data-incident=""" +
                    (ConvertTo-GeneralFailureHtmlText $record.IncidentId) +
                    """ data-fingerprint=""" +
                    (ConvertTo-GeneralFailureHtmlText $fingerprint) +
                    """ data-review-source=""" +
                    (ConvertTo-GeneralFailureHtmlText $record.ReviewSource) +
                    """ data-action-token=""" +
                    (ConvertTo-GeneralFailureHtmlText $record.ReviewActionToken) +
                    """ onclick=""markReviewed(this)"">Mark as Reviewed</button></td>"
                )
            }
            else {
                [void]$builder.AppendLine('<td><span class="reviewed">Reviewed</span></td>')
            }
            [void]$builder.AppendLine("</tr>")
        }
    }

    [void]$builder.AppendLine(
        '<script>' +
        'const generalReviewActionToken=' +
        "'" + (ConvertTo-GeneralFailureHtmlText $ActionToken).Replace("'", "\\'") + "'" +
        ';async function scanInbox(button){button.disabled=true;document.getElementById("action-status").textContent="Scanning recent Inbox messages...";try{const response=await fetch("/scan",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({actionToken:generalReviewActionToken})});const result=await response.json();if(!response.ok){throw new Error(result.message||"Inbox scan could not be completed.");}window.location.reload();}catch(error){button.disabled=false;document.getElementById("action-status").textContent=error.message;}}' +
        'async function markReviewed(button){let reviewer=window.prompt("Enter your name to record this review:")||"";reviewer=reviewer.trim();if(!reviewer){document.getElementById("action-status").textContent="Review cancelled; a reviewer name is required.";return;}button.disabled=true;try{const response=await fetch("/review",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({incidentReference:button.dataset.incident,fingerprint:button.dataset.fingerprint,reviewSource:button.dataset.reviewSource,reviewerName:reviewer,actionToken:button.dataset.actionToken})});const result=await response.json();if(!response.ok){throw new Error(result.message||"Review could not be saved.");}window.location.reload();}catch(error){button.disabled=false;document.getElementById("action-status").textContent=error.message;}}' +
        '</script>'
    )
    [void]$builder.AppendLine("</tbody></table></div></body></html>")
    return $builder.ToString()
}


function Write-GeneralFailureHtmlReport {

    [CmdletBinding()]
    param(
        [string]$ProjectRoot,

        [datetimeoffset]$Now = [datetimeoffset]::UtcNow
    )

    $resolvedRoot = Resolve-IncidentProjectRoot -ProjectRoot $ProjectRoot
    $reportDirectory = Join-Path $resolvedRoot "reports"
    if (
        (Test-Path -LiteralPath $reportDirectory) -and
        -not (Test-Path -LiteralPath $reportDirectory -PathType Container)
    ) {
        throw [System.IO.IOException]::new(
            "The reports path is not a directory."
        )
    }
    if (-not (Test-Path -LiteralPath $reportDirectory -PathType Container)) {
        New-Item `
            -ItemType Directory `
            -Path $reportDirectory `
            -Force `
            -ErrorAction Stop |
            Out-Null
    }

    $reportPath = Join-Path $reportDirectory "general-failure-dashboard.html"
    if (Test-Path -LiteralPath $reportPath -PathType Container) {
        throw [System.IO.IOException]::new(
            "The general failure HTML report path is a directory."
        )
    }

    $records = @(
        Get-GeneralFailureDashboardRecords `
            -ProjectRoot $resolvedRoot `
            -Now $Now
    )
    $scanState = Get-GeneralFailureDashboardScanState `
        -ProjectRoot $resolvedRoot
    $generatedAt = $Now.ToUniversalTime().ToString(
        "o",
        [System.Globalization.CultureInfo]::InvariantCulture
    )
    $trackingConfiguration = Get-FailureEmailTrackingConfiguration `
        -ProjectRoot $resolvedRoot
    $displayTimeZone = Get-FailureEmailDisplayTimeZone `
        -Configuration $trackingConfiguration
    $html = New-GeneralFailureDashboardHtml `
        -Records $records `
        -ReportGeneratedAt $generatedAt `
        -ActionToken ([string](Get-GeneralFailureReviewState -ProjectRoot $resolvedRoot).ActionToken) `
        -DisplayTimeZone $displayTimeZone `
        -ScanState $scanState

    $temporaryId = [guid]::NewGuid().ToString("N")
    $temporaryPath = Join-Path `
        $reportDirectory `
        ".$temporaryId.general-failure-dashboard.html.tmp"
    $backupPath = Join-Path `
        $reportDirectory `
        ".$temporaryId.general-failure-dashboard.html.bak"
    $published = $false

    try {
        [System.IO.File]::WriteAllText(
            $temporaryPath,
            $html,
            [System.Text.UTF8Encoding]::new($false)
        )
        if (Test-Path -LiteralPath $reportPath -PathType Leaf) {
            [System.IO.File]::Replace(
                $temporaryPath,
                $reportPath,
                $backupPath
            )
        }
        else {
            [System.IO.File]::Move($temporaryPath, $reportPath)
        }
        $published = $true
    }
    catch {
        throw [System.IO.IOException]::new(
            "General failure HTML report publication failed; the prior report was preserved.",
            $_.Exception
        )
    }
    finally {
        if (Test-Path -LiteralPath $temporaryPath -PathType Leaf) {
            Remove-Item `
                -LiteralPath $temporaryPath `
                -Force `
                -ErrorAction Stop
        }
        if (
            $published -and
            (Test-Path -LiteralPath $backupPath -PathType Leaf)
        ) {
            try {
                Remove-Item `
                    -LiteralPath $backupPath `
                    -Force `
                    -ErrorAction Stop
            }
            catch {
                Write-Warning (
                    "The HTML report was published, but its temporary backup could not be removed: $backupPath"
                )
            }
        }
    }

    return [PSCustomObject]@{
        Generated = $true
        RecordCount = $records.Count
        ReportPath = $reportPath
        ReportGeneratedAt = $generatedAt
    }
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
        "NotificationGenerationStatus",
        "Application",
        "Environment",
        "JobName",
        "FlowName",
        "Status",
        "ErrorCode",
        "ErrorCategory",
        "ErrorMessage",
        "ErrorDescription"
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
    $requiredConfirmedFactsProperties = @(
        "DeterministicClassification",
        "ClassificationReason",
        "MatchedFailureConditions",
        "RecoveryInformation",
        "NotificationGenerationStatus"
    )
    $missingRequiredConfirmedFacts = @(
        $requiredConfirmedFactsProperties |
            Where-Object { $actualConfirmedFactsProperties -notcontains $_ }
    )
    if (
        $missingRequiredConfirmedFacts.Count -ne 0 -or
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
        [string]$IncidentReport.HumanReviewStatus -notin @("Required", "Reviewed") -or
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


function Write-GeneralFailureDashboardHttpResponse {

    param(
        [Parameter(Mandatory = $true)]
        $Response,
        [Parameter(Mandatory = $true)]
        [int]$StatusCode,
        [Parameter(Mandatory = $true)]
        [string]$ContentType,
        [Parameter(Mandatory = $true)]
        [string]$Content
    )

    $bytes = [System.Text.Encoding]::UTF8.GetBytes($Content)
    $Response.StatusCode = $StatusCode
    $Response.ContentType = $ContentType
    $Response.ContentEncoding = [System.Text.Encoding]::UTF8
    $Response.Headers["Cache-Control"] = "no-store"
    $Response.Headers["X-Content-Type-Options"] = "nosniff"
    $Response.Headers["Content-Security-Policy"] =
        "default-src 'none'; script-src 'unsafe-inline'; style-src 'unsafe-inline'; connect-src 'self'; base-uri 'none'; frame-ancestors 'none'"
    $Response.ContentLength64 = $bytes.Length
    $Response.OutputStream.Write($bytes, 0, $bytes.Length)
    $Response.Close()
}


function Start-GeneralFailureDashboardServer {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,
        [ValidateRange(0, 65535)]
        [int]$Port = 0,
        [switch]$NoBrowser,
        [scriptblock]$ScanAction
    )

    $resolvedRoot = [System.IO.Path]::GetFullPath($ProjectRoot)
    $listenerPort = $Port
    if ($listenerPort -eq 0) {
        $tcpListener = [System.Net.Sockets.TcpListener]::new(
            [System.Net.IPAddress]::Loopback,
            0
        )
        $tcpListener.Start()
        $listenerPort = ([System.Net.IPEndPoint]$tcpListener.LocalEndpoint).Port
        $tcpListener.Stop()
    }
    $baseUri = "http://127.0.0.1:$listenerPort"
    $listener = [System.Net.HttpListener]::new()
    $listener.Prefixes.Add("$baseUri/")
    try {
        $listener.Start()
    }
    catch {
        $listener.Close()
        throw [System.IO.IOException]::new(
            "Unable to start the loopback-only general failure dashboard action host."
        )
    }

    $startupScanNow = [datetimeoffset]::UtcNow
    $startupScan = Invoke-GeneralFailureDashboardInboxScan `
        -ProjectRoot $resolvedRoot `
        -Now $startupScanNow `
        -ScanAction $ScanAction
    if ($startupScan.Status -eq "Failed") {
        Write-Warning "Recent Inbox scan failed; persisted dashboard records were preserved."
    }
    Write-GeneralFailureHtmlReport `
        -ProjectRoot $resolvedRoot `
        -Now $startupScanNow |
        Out-Null
    Write-Host "General failure dashboard: $baseUri/" -ForegroundColor Cyan
    if (-not $NoBrowser) {
        try { Start-Process $baseUri }
        catch { Write-Warning "Open the local dashboard URL shown above." }
    }

    try {
        while ($listener.IsListening) {
            $context = $listener.GetContext()
            $request = $context.Request
            $response = $context.Response
            if (
                $request.HttpMethod -eq "GET" -and
                $request.Url.AbsolutePath -eq "/"
            ) {
                $view = Write-GeneralFailureHtmlReport -ProjectRoot $resolvedRoot
                $html = [System.IO.File]::ReadAllText(
                    $view.ReportPath,
                    [System.Text.Encoding]::UTF8
                )
                Write-GeneralFailureDashboardHttpResponse `
                    -Response $response `
                    -StatusCode 200 `
                    -ContentType "text/html; charset=utf-8" `
                    -Content $html
                continue
            }
            if (
                $request.HttpMethod -eq "POST" -and
                $request.Url.AbsolutePath -eq "/scan"
            ) {
                $origin = [string]$request.Headers["Origin"]
                if (
                    -not [string]::Equals(
                        $origin,
                        $baseUri,
                        [System.StringComparison]::OrdinalIgnoreCase
                    ) -or
                    $request.ContentType -notmatch "^application/json(?:\s*;|$)" -or
                    $request.ContentLength64 -lt 0 -or
                    $request.ContentLength64 -gt 8192
                ) {
                    Write-GeneralFailureDashboardHttpResponse `
                        -Response $response `
                        -StatusCode 403 `
                        -ContentType "application/json; charset=utf-8" `
                        -Content '{"message":"Inbox scan action rejected."}'
                    continue
                }

                $reader = [System.IO.StreamReader]::new(
                    $request.InputStream,
                    $request.ContentEncoding
                )
                try { $requestText = $reader.ReadToEnd() }
                finally { $reader.Dispose() }
                try {
                    $action = ConvertFrom-Json `
                        -InputObject $requestText `
                        -ErrorAction Stop
                    $reviewState = Get-GeneralFailureReviewState `
                        -ProjectRoot $resolvedRoot
                    if (
                        -not [string]::Equals(
                            [string]$reviewState.ActionToken,
                            [string]$action.actionToken,
                            [System.StringComparison]::Ordinal
                        )
                    ) {
                        throw [System.UnauthorizedAccessException]::new(
                            "Inbox scan action token is invalid."
                        )
                    }

                    $scanNow = [datetimeoffset]::UtcNow
                    $scanResult = Invoke-GeneralFailureDashboardInboxScan `
                        -ProjectRoot $resolvedRoot `
                        -Now $scanNow `
                        -ScanAction $ScanAction
                    Write-GeneralFailureHtmlReport `
                        -ProjectRoot $resolvedRoot `
                        -Now $scanNow |
                        Out-Null
                    $responseBody = ConvertTo-Json `
                        -InputObject ([PSCustomObject]@{
                            status = $scanResult.Status
                            lastSuccessfulScanAt = $scanResult.LastSuccessfulScanAt
                            lastError = $scanResult.LastError
                        }) `
                        -Compress
                    Write-GeneralFailureDashboardHttpResponse `
                        -Response $response `
                        -StatusCode 200 `
                        -ContentType "application/json; charset=utf-8" `
                        -Content $responseBody
                }
                catch {
                    $statusCode = 500
                    $safeMessage = "Inbox scan could not be completed or recorded."
                    if ($_.Exception -is [System.UnauthorizedAccessException]) {
                        $statusCode = 403
                        $safeMessage = "Inbox scan action rejected."
                    }
                    Write-GeneralFailureDashboardHttpResponse `
                        -Response $response `
                        -StatusCode $statusCode `
                        -ContentType "application/json; charset=utf-8" `
                        -Content (ConvertTo-Json `
                            -InputObject ([PSCustomObject]@{message=$safeMessage}) `
                            -Compress)
                }
                continue
            }
            if (
                $request.HttpMethod -eq "POST" -and
                $request.Url.AbsolutePath -eq "/review"
            ) {
                $origin = [string]$request.Headers["Origin"]
                if (
                    -not [string]::Equals(
                        $origin,
                        $baseUri,
                        [System.StringComparison]::OrdinalIgnoreCase
                    ) -or
                    $request.ContentType -notmatch "^application/json(?:\s*;|$)" -or
                    $request.ContentLength64 -lt 0 -or
                    $request.ContentLength64 -gt 8192
                ) {
                    Write-GeneralFailureDashboardHttpResponse `
                        -Response $response `
                        -StatusCode 403 `
                        -ContentType "application/json; charset=utf-8" `
                        -Content '{"message":"Review action rejected."}'
                    continue
                }
                $reader = [System.IO.StreamReader]::new(
                    $request.InputStream,
                    $request.ContentEncoding
                )
                try { $requestText = $reader.ReadToEnd() }
                finally { $reader.Dispose() }
                try {
                    $action = ConvertFrom-Json -InputObject $requestText -ErrorAction Stop
                    if ([string]$action.reviewSource -eq "MuleSoft") {
                        if (-not (Get-Command Set-MuleSoftFailureReviewed `
                                    -ErrorAction SilentlyContinue)) {
                            . (Join-Path `
                                    $resolvedRoot `
                                    "src\reporting\muleSoftFailureDashboard.ps1")
                        }
                        $result = Set-MuleSoftFailureReviewed `
                            -ProjectRoot $resolvedRoot `
                            -Fingerprint ([string]$action.fingerprint) `
                            -ActionToken ([string]$action.actionToken) `
                            -ReviewerName ([string]$action.reviewerName)
                    }
                    elseif ([string]$action.reviewSource -eq "General") {
                        $result = Set-GeneralFailureIncidentReviewed `
                            -ProjectRoot $resolvedRoot `
                            -IncidentReference ([string]$action.incidentReference) `
                            -Fingerprint ([string]$action.fingerprint) `
                            -ActionToken ([string]$action.actionToken) `
                            -ReviewerName ([string]$action.reviewerName)
                    }
                    else {
                        throw [System.ArgumentException]::new(
                            "The review action source is invalid."
                        )
                    }
                    Write-GeneralFailureHtmlReport `
                        -ProjectRoot $resolvedRoot |
                        Out-Null
                    $message = if ($result.Changed) { "Review saved." } else { "This failure is already reviewed." }
                    Write-GeneralFailureDashboardHttpResponse `
                        -Response $response `
                        -StatusCode 200 `
                        -ContentType "application/json; charset=utf-8" `
                        -Content (ConvertTo-Json -InputObject ([PSCustomObject]@{message=$message}) -Compress)
                }
                catch {
                    $safeMessage = "Review could not be saved."
                    if (
                        $_.Exception -is [System.ArgumentException] -or
                        $_.Exception -is [System.UnauthorizedAccessException] -or
                        $_.Exception -is [System.InvalidOperationException]
                    ) {
                        $safeMessage = $_.Exception.Message
                    }
                    Write-GeneralFailureDashboardHttpResponse `
                        -Response $response `
                        -StatusCode 400 `
                        -ContentType "application/json; charset=utf-8" `
                        -Content (ConvertTo-Json -InputObject ([PSCustomObject]@{message=$safeMessage}) -Compress)
                }
                continue
            }
            Write-GeneralFailureDashboardHttpResponse `
                -Response $response `
                -StatusCode 404 `
                -ContentType "text/plain; charset=utf-8" `
                -Content "Not found"
        }
    }
    finally {
        $listener.Stop()
        $listener.Close()
    }
}
