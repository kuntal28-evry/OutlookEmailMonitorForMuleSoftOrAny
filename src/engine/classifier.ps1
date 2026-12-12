
function Test-PositiveCondition {

    param(
        [string]$Text,
        [string]$Condition
    )

    if (
        [string]::IsNullOrWhiteSpace($Text) -or
        [string]::IsNullOrWhiteSpace($Condition)
    ) {
        return $false
    }

    $matches = [regex]::Matches(
        $Text,
        [regex]::Escape($Condition),
        [System.Text.RegularExpressions.RegexOptions]::IgnoreCase
    )

    foreach ($match in $matches) {

        $start = [Math]::Max(0, $match.Index - 40)

        $prefix = $Text.Substring(
            $start,
            $match.Index - $start
        )

        $negationPattern = "(?i)\b(no|not|never|without|did\s+not|didn't|does\s+not|doesn't|was\s+not|wasn't|is\s+not|isn't)\s*$"

        if ($prefix -match $negationPattern) {
            continue
        }

        return $true
    }

    return $false
}


function Get-EmailClassification {

    param(
        [Parameter(Mandatory = $true)]
        $Email,

        [Parameter(Mandatory = $true)]
        [array]$Rules
    )

    $emailContent = "$([string]$Email.Subject)`n$([string]$Email.Body)"

    $matchedFailures = @()
    $matchedSuccesses = @()
    $matchedRecoveries = @()
    $matchedFinalSuccesses = @()
    $matchedFinalFailures = @()

    foreach ($rule in $Rules) {

        if ($rule.enabled -ne $true) {
            continue
        }

        # Ordinary failure conditions
        foreach ($condition in @($rule.failureConditions)) {

            if (Test-PositiveCondition -Text $emailContent -Condition $condition) {
                $matchedFailures += $condition
            }
        }

        # Ordinary success conditions
        foreach ($condition in @($rule.successConditions)) {

            if (Test-PositiveCondition -Text $emailContent -Condition $condition) {
                $matchedSuccesses += $condition
            }
        }

        # Recovery and retry conditions
        foreach ($condition in @($rule.recoveryConditions)) {

            if (Test-PositiveCondition -Text $emailContent -Condition $condition) {
                $matchedRecoveries += $condition
            }
        }

        # Explicit final success
        foreach ($condition in @($rule.finalSuccessConditions)) {

            if (Test-PositiveCondition -Text $emailContent -Condition $condition) {
                $matchedFinalSuccesses += $condition
            }
        }

        # Explicit final failure
        foreach ($condition in @($rule.finalFailureConditions)) {

            if (Test-PositiveCondition -Text $emailContent -Condition $condition) {
                $matchedFinalFailures += $condition
            }
        }
    }

    # An explicitly conflicting final status is ambiguous
    if (
        $matchedFinalSuccesses.Count -gt 0 -and
        $matchedFinalFailures.Count -gt 0
    ) {
        $status = "UNKNOWN"
        $reason = "Conflicting final success and failure statuses matched."
    }
    elseif ($matchedFinalFailures.Count -gt 0) {
        $status = "FAILURE"
        $reason = "An explicit final failure condition matched."
    }
    elseif ($matchedFinalSuccesses.Count -gt 0) {
        $status = "SUCCESS"
        $reason = "An explicit final success condition matched."
    }
    elseif ($matchedRecoveries.Count -gt 0) {
        $status = "UNKNOWN"
        $reason = "Recovery was mentioned, but final execution status is not confirmed."
    }
    elseif (
        $matchedFailures.Count -gt 0 -and
        $matchedSuccesses.Count -gt 0
    ) {
        $status = "UNKNOWN"
        $reason = "Conflicting success and failure conditions matched."
    }
    elseif ($matchedFailures.Count -gt 0) {
        $status = "FAILURE"
        $reason = "A configured failure condition matched."
    }
    elseif ($matchedSuccesses.Count -gt 0) {
        $status = "SUCCESS"
        $reason = "A configured success condition matched."
    }
    else {
        $status = "UNKNOWN"
        $reason = "No configured condition matched."
    }

    return [PSCustomObject]@{
        Status               = $status
        Reason               = $reason
        MatchedFailures      = $matchedFailures
        MatchedSuccesses     = $matchedSuccesses
        MatchedRecoveries    = $matchedRecoveries
        MatchedFinalSuccesses = $matchedFinalSuccesses
        MatchedFinalFailures  = $matchedFinalFailures
        EvaluatedAt          = Get-Date
    }
}
