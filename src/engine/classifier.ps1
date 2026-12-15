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
        $prefix = $Text.Substring($start, $match.Index - $start)
        $negationPattern = "(?i)\b(no|not|never|without|did\s+not|didn't|does\s+not|doesn't|was\s+not|wasn't|is\s+not|isn't)\s*$"
        if ($prefix -match $negationPattern) {
            continue
        }
        return $true
    }

    return $false
}


function Get-LegacyEmailClassification {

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

        foreach ($condition in @($rule.failureConditions)) {
            if (Test-PositiveCondition -Text $emailContent -Condition $condition) {
                $matchedFailures += $condition
            }
        }
        foreach ($condition in @($rule.successConditions)) {
            if (Test-PositiveCondition -Text $emailContent -Condition $condition) {
                $matchedSuccesses += $condition
            }
        }
        foreach ($condition in @($rule.recoveryConditions)) {
            if (Test-PositiveCondition -Text $emailContent -Condition $condition) {
                $matchedRecoveries += $condition
            }
        }
        foreach ($condition in @($rule.finalSuccessConditions)) {
            if (Test-PositiveCondition -Text $emailContent -Condition $condition) {
                $matchedFinalSuccesses += $condition
            }
        }
        foreach ($condition in @($rule.finalFailureConditions)) {
            if (Test-PositiveCondition -Text $emailContent -Condition $condition) {
                $matchedFinalFailures += $condition
            }
        }
    }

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
        Status                = $status
        Reason                = $reason
        MatchedFailures       = $matchedFailures
        MatchedSuccesses      = $matchedSuccesses
        MatchedRecoveries     = $matchedRecoveries
        MatchedFinalSuccesses = $matchedFinalSuccesses
        MatchedFinalFailures  = $matchedFinalFailures
        EvaluatedAt           = Get-Date
    }
}


function Get-EmailRuleFieldValue {

    param(
        [Parameter(Mandatory = $true)]
        [string]$Field,

        [Parameter(Mandatory = $true)]
        $Email
    )

    switch -CaseSensitive ($Field) {
        "subject" { return [string]$Email.Subject }
        "email.content" {
            return "$([string]$Email.Subject)`n$([string]$Email.Body)"
        }
        "body.text" { return [string]$Email.Body }
        "sender.address" { return [string]$Email.SenderEmailAddress }
        "source.id" { return [string]$Email.SourceId }
        "emailType" { return [string]$Email.EmailType }
        default {
            if ($Field -match "^body\.fields\.([A-Za-z][A-Za-z0-9_]*)$") {
                $fieldName = $matches[1]
                if ($null -ne $Email.ExtractedFields) {
                    return [string]$Email.ExtractedFields.$fieldName
                }
            }
            return $null
        }
    }
}


function Test-EmailRuleCondition {

    param(
        [Parameter(Mandatory = $true)]
        $Condition,

        [Parameter(Mandatory = $true)]
        $Email
    )

    $conditionProperties = @($Condition.PSObject.Properties | ForEach-Object { $_.Name })
    if ($conditionProperties -contains "all") {
        $children = @(
            foreach ($child in $Condition.all) {
                Test-EmailRuleCondition -Condition $child -Email $Email
            }
        )
        $matched = @($children | Where-Object { -not $_.Matched }).Count -eq 0
        $values = [System.Collections.Generic.List[string]]::new()
        if ($matched) {
            foreach ($child in $children) {
                foreach ($value in @($child.MatchedValues)) {
                    $values.Add([string]$value)
                }
            }
        }
        return [PSCustomObject]@{
            Matched = $matched
            MatchedValues = @($values.ToArray())
        }
    }

    if ($conditionProperties -contains "any") {
        $children = @(
            foreach ($child in $Condition.any) {
                Test-EmailRuleCondition -Condition $child -Email $Email
            }
        )
        $matched = @($children | Where-Object { $_.Matched }).Count -gt 0
        $values = [System.Collections.Generic.List[string]]::new()
        foreach ($child in $children) {
            if ($child.Matched) {
                foreach ($value in @($child.MatchedValues)) {
                    $values.Add([string]$value)
                }
            }
        }
        return [PSCustomObject]@{
            Matched = $matched
            MatchedValues = @($values.ToArray())
        }
    }

    $fieldValue = Get-EmailRuleFieldValue `
        -Field ([string]$Condition.field) `
        -Email $Email
    $expectedValue = if ($Condition.PSObject.Properties["value"]) {
        [string]$Condition.value
    }
    else {
        $null
    }
    $comparison = [System.StringComparison]::OrdinalIgnoreCase
    $matched = $false

    switch -CaseSensitive ([string]$Condition.operator) {
        "equals" {
            $matched = [string]::Equals(
                [string]$fieldValue,
                $expectedValue,
                $comparison
            )
        }
        "notEquals" {
            $matched = -not [string]::Equals(
                [string]$fieldValue,
                $expectedValue,
                $comparison
            )
        }
        "contains" {
            $matched = -not [string]::IsNullOrEmpty($fieldValue) -and
                $fieldValue.IndexOf($expectedValue, $comparison) -ge 0
        }
        "containsIgnoringNegation" {
            if (
                -not [string]::IsNullOrWhiteSpace($fieldValue) -and
                -not [string]::IsNullOrWhiteSpace($expectedValue)
            ) {
                $matches = [regex]::Matches(
                    $fieldValue,
                    [regex]::Escape($expectedValue),
                    [System.Text.RegularExpressions.RegexOptions]::IgnoreCase
                )
                foreach ($match in $matches) {
                    $start = [Math]::Max(0, $match.Index - 40)
                    $prefix = $fieldValue.Substring($start, $match.Index - $start)
                    $negationPattern = "(?i)\b(no|not|never|without|did\s+not|didn't|does\s+not|doesn't|was\s+not|wasn't|is\s+not|isn't)\s*$"
                    if ($prefix -notmatch $negationPattern) {
                        $matched = $true
                        break
                    }
                }
            }
        }
        "notContains" {
            $matched = [string]::IsNullOrEmpty($fieldValue) -or
                $fieldValue.IndexOf($expectedValue, $comparison) -lt 0
        }
        "startsWith" {
            $matched = $null -ne $fieldValue -and
                $fieldValue.StartsWith($expectedValue, $comparison)
        }
        "endsWith" {
            $matched = $null -ne $fieldValue -and
                $fieldValue.EndsWith($expectedValue, $comparison)
        }
        "regex" {
            $matched = -not [string]::IsNullOrEmpty($fieldValue) -and
                [regex]::IsMatch(
                    $fieldValue,
                    $expectedValue,
                    [System.Text.RegularExpressions.RegexOptions]::IgnoreCase,
                    [TimeSpan]::FromMilliseconds(250)
                )
        }
        "in" {
            $matched = @($Condition.values) -contains [string]$fieldValue
        }
        "exists" {
            $matched = -not [string]::IsNullOrWhiteSpace([string]$fieldValue)
        }
        "notExists" {
            $matched = [string]::IsNullOrWhiteSpace([string]$fieldValue)
        }
        "equalsField" {
            $otherValue = Get-EmailRuleFieldValue `
                -Field ([string]$Condition.otherField) `
                -Email $Email
            $matched = [string]::Equals(
                [string]$fieldValue,
                [string]$otherValue,
                $comparison
            )
        }
        { $_ -in @("greaterThan", "greaterThanOrEqual", "lessThan", "lessThanOrEqual") } {
            [decimal]$actualNumber = 0
            [decimal]$expectedNumber = 0
            $actualIsNumber = [decimal]::TryParse(
                [string]$fieldValue,
                [System.Globalization.NumberStyles]::Number,
                [System.Globalization.CultureInfo]::InvariantCulture,
                [ref]$actualNumber
            )
            $expectedIsNumber = [decimal]::TryParse(
                $expectedValue,
                [System.Globalization.NumberStyles]::Number,
                [System.Globalization.CultureInfo]::InvariantCulture,
                [ref]$expectedNumber
            )
            if ($actualIsNumber -and $expectedIsNumber) {
                switch -CaseSensitive ([string]$Condition.operator) {
                    "greaterThan" { $matched = $actualNumber -gt $expectedNumber }
                    "greaterThanOrEqual" { $matched = $actualNumber -ge $expectedNumber }
                    "lessThan" { $matched = $actualNumber -lt $expectedNumber }
                    "lessThanOrEqual" { $matched = $actualNumber -le $expectedNumber }
                }
            }
        }
        default {
            throw [System.IO.InvalidDataException]::new(
                "The configured email rule uses an unsupported operator."
            )
        }
    }

    if ($matched -and $Condition.PSObject.Properties["value"]) {
        $matchedValues = @([string]$Condition.value)
    }
    elseif ($matched -and $Condition.PSObject.Properties["values"]) {
        $matchedValues = @($Condition.values | ForEach-Object { [string]$_ })
    }
    else {
        $matchedValues = @()
    }
    return [PSCustomObject]@{
        Matched = $matched
        MatchedValues = $matchedValues
    }
}


function Get-ConfiguredEmailClassification {

    param(
        [Parameter(Mandatory = $true)]
        $Email,

        [Parameter(Mandatory = $true)]
        [array]$Rules
    )

    $matchedDetections = [System.Collections.Generic.List[object]]::new()
    $matchedRules = [System.Collections.Generic.List[object]]::new()
    $matchedFailures = [System.Collections.Generic.List[string]]::new()
    $matchedSuccesses = [System.Collections.Generic.List[string]]::new()
    $matchedRecoveries = [System.Collections.Generic.List[string]]::new()
    $matchedFinalSuccesses = [System.Collections.Generic.List[string]]::new()
    $matchedFinalFailures = [System.Collections.Generic.List[string]]::new()

    foreach ($rule in $Rules) {
        if ($rule.enabled -ne $true) {
            continue
        }

        $conditionResult = Test-EmailRuleCondition `
            -Condition $rule.conditions `
            -Email $Email
        if (-not $conditionResult.Matched) {
            continue
        }

        if ($rule.type -eq "detection") {
            $matchedDetections.Add([PSCustomObject]@{
                RuleId = [string]$rule.id
                Name = [string]$rule.name
                Reason = [string]$rule.reason
                MatchedConditions = @($conditionResult.MatchedValues)
            })
            continue
        }

        $matchedRules.Add([PSCustomObject]@{
            Rule = $rule
            MatchedValues = @($conditionResult.MatchedValues)
        })

        $targetMatches = $null
        if ($rule.classificationGroup -eq "ordinary") {
            if ($rule.outcome -eq "FAILURE") {
                $targetMatches = $matchedFailures
            }
            elseif ($rule.outcome -eq "SUCCESS") {
                $targetMatches = $matchedSuccesses
            }
        }
        elseif ($rule.classificationGroup -eq "recovery") {
            $targetMatches = $matchedRecoveries
        }
        elseif ($rule.classificationGroup -eq "final") {
            if ($rule.outcome -eq "FAILURE") {
                $targetMatches = $matchedFinalFailures
            }
            elseif ($rule.outcome -eq "SUCCESS") {
                $targetMatches = $matchedFinalSuccesses
            }
        }
        if ($null -ne $targetMatches) {
            foreach ($value in @($conditionResult.MatchedValues)) {
                $targetMatches.Add([string]$value)
            }
        }
    }

    $status = "UNKNOWN"
    $reason = "No configured condition matched."
    if ($matchedRules.Count -gt 0) {
        $highestPriority = [int](
            $matchedRules |
                ForEach-Object { [int]$_.Rule.priority } |
                Measure-Object -Maximum
        ).Maximum
        $highestPriorityRules = @(
            $matchedRules |
                Where-Object { [int]$_.Rule.priority -eq $highestPriority }
        )
        $highestOutcomes = @(
            $highestPriorityRules |
                ForEach-Object { [string]$_.Rule.outcome } |
                Sort-Object -Unique
        )
        $highestGroups = @(
            $highestPriorityRules |
                ForEach-Object { [string]$_.Rule.classificationGroup } |
                Sort-Object -Unique
        )

        if ($highestOutcomes.Count -gt 1) {
            $status = "UNKNOWN"
            if ($highestGroups.Count -eq 1 -and $highestGroups[0] -eq "final") {
                $reason = "Conflicting final success and failure statuses matched."
            }
            elseif (
                $highestGroups.Count -eq 1 -and
                $highestGroups[0] -eq "ordinary"
            ) {
                $reason = "Conflicting success and failure conditions matched."
            }
            else {
                $reason = "Conflicting configured outcomes at the highest priority matched."
            }
        }
        else {
            $status = $highestOutcomes[0]
            $highestGroup = $highestGroups[0]
            if ($highestGroup -eq "recovery") {
                $reason = "Recovery was mentioned, but final execution status is not confirmed."
            }
            elseif ($highestGroup -eq "final" -and $status -eq "FAILURE") {
                $reason = "An explicit final failure condition matched."
            }
            elseif ($highestGroup -eq "final" -and $status -eq "SUCCESS") {
                $reason = "An explicit final success condition matched."
            }
            elseif ($highestGroup -eq "ordinary" -and $status -eq "FAILURE") {
                $reason = "A configured failure condition matched."
            }
            elseif ($highestGroup -eq "ordinary" -and $status -eq "SUCCESS") {
                $reason = "A configured success condition matched."
            }
            else {
                $reason = [string]$highestPriorityRules[0].Rule.reason
            }
        }
    }
    elseif ($matchedDetections.Count -gt 0) {
        $reason = [string]$matchedDetections[0].Reason
    }

    return [PSCustomObject]@{
        Status                = $status
        Reason                = $reason
        MatchedFailures       = @($matchedFailures.ToArray())
        MatchedSuccesses      = @($matchedSuccesses.ToArray())
        MatchedRecoveries     = @($matchedRecoveries.ToArray())
        MatchedFinalSuccesses = @($matchedFinalSuccesses.ToArray())
        MatchedFinalFailures  = @($matchedFinalFailures.ToArray())
        MatchedDetections     = @($matchedDetections.ToArray())
        EvaluatedAt           = Get-Date
    }
}


function Get-EmailClassification {

    param(
        [Parameter(Mandatory = $true)]
        $Email,

        [Parameter(Mandatory = $true)]
        [array]$Rules
    )

    if (
        $Rules.Count -eq 0 -or
        $null -ne $Rules[0].PSObject.Properties["failureConditions"]
    ) {
        return Get-LegacyEmailClassification -Email $Email -Rules $Rules
    }

    return Get-ConfiguredEmailClassification -Email $Email -Rules $Rules
}
