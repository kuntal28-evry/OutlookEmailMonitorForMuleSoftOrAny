$script:MuleSoftEmailEvaluatorProjectRoot = Split-Path -Parent (
    Split-Path -Parent $PSScriptRoot
)


function Get-MuleSoftEmailProperty {

    param(
        $InputObject,
        [Parameter(Mandatory = $true)]
        [string]$Name
    )

    if ($null -eq $InputObject) {
        return $null
    }

    $property = $InputObject.PSObject.Properties[$Name]
    if ($null -eq $property) {
        return $null
    }

    return ,$property.Value
}


function Get-MuleSoftEmailConfiguration {

    param(
        [string]$ConfigurationPath
    )

    if ([string]::IsNullOrWhiteSpace($ConfigurationPath)) {
        $ConfigurationPath = Join-Path `
            $script:MuleSoftEmailEvaluatorProjectRoot `
            "config\muleSoftEmailEvaluation.json"
    }

    $resolvedPath = [System.IO.Path]::GetFullPath($ConfigurationPath)
    if (-not (Test-Path -LiteralPath $resolvedPath -PathType Leaf)) {
        throw [System.IO.FileNotFoundException]::new(
            "MuleSoft email evaluation configuration was not found."
        )
    }

    try {
        $configuration = Get-Content `
            -LiteralPath $resolvedPath `
            -Raw `
            -ErrorAction Stop |
            ConvertFrom-Json -ErrorAction Stop
    }
    catch {
        throw [System.IO.InvalidDataException]::new(
            "MuleSoft email evaluation configuration is unreadable or invalid."
        )
    }

    foreach ($sectionName in @("applicationAlert", "successNotification")) {
        $section = Get-MuleSoftEmailProperty `
            -InputObject $configuration `
            -Name $sectionName
        if ($null -eq $section) {
            throw [System.IO.InvalidDataException]::new(
                "MuleSoft email evaluation configuration is missing '$sectionName'."
            )
        }

        $emailType = [string](Get-MuleSoftEmailProperty `
                -InputObject $section `
                -Name "emailType")
        $subjectPatterns = Get-MuleSoftEmailProperty `
            -InputObject $section `
            -Name "subjectPatterns"
        $subjectApplicationPatterns = Get-MuleSoftEmailProperty `
            -InputObject $section `
            -Name "subjectApplicationPatterns"
        $fieldLabels = Get-MuleSoftEmailProperty `
            -InputObject $section `
            -Name "fieldLabels"
        if (
            [string]::IsNullOrWhiteSpace($emailType) -or
            $subjectPatterns -isnot [array] -or
            $subjectPatterns.Count -eq 0 -or
            $null -eq $fieldLabels
        ) {
            throw [System.IO.InvalidDataException]::new(
                "MuleSoft email evaluation configuration has an invalid '$sectionName' definition."
            )
        }

        foreach ($pattern in $subjectPatterns) {
            try {
                $null = [regex]::new(
                    [string]$pattern,
                    [System.Text.RegularExpressions.RegexOptions]::IgnoreCase `
                        -bor [System.Text.RegularExpressions.RegexOptions]::CultureInvariant
                )
            }
            catch {
                throw [System.IO.InvalidDataException]::new(
                    "MuleSoft email evaluation configuration contains an invalid subject pattern."
                )
            }
        }

        if ($null -ne $subjectApplicationPatterns) {
            if ($subjectApplicationPatterns -isnot [array]) {
                throw [System.IO.InvalidDataException]::new(
                    "MuleSoft subject application patterns must be an array."
                )
            }
            foreach ($pattern in $subjectApplicationPatterns) {
                try {
                    $null = [regex]::new(
                        [string]$pattern,
                        [System.Text.RegularExpressions.RegexOptions]::IgnoreCase `
                            -bor [System.Text.RegularExpressions.RegexOptions]::CultureInvariant
                    )
                }
                catch {
                    throw [System.IO.InvalidDataException]::new(
                        "MuleSoft email evaluation configuration contains an invalid subject application pattern."
                    )
                }
            }
        }
    }

    $classificationSettings = Get-MuleSoftEmailProperty `
        -InputObject $configuration `
        -Name "classifications"
    $classificationValues = @()
    foreach ($name in @("pass", "failure", "unknown")) {
        $classificationValue = [string](Get-MuleSoftEmailProperty `
                    -InputObject $classificationSettings `
                    -Name $name)
        if ([string]::IsNullOrWhiteSpace($classificationValue)) {
            throw [System.IO.InvalidDataException]::new(
                "MuleSoft email evaluation configuration has an invalid classification setting."
            )
        }
        $classificationValues += $classificationValue
    }

    $zeroRecordsClassification = [string](Get-MuleSoftEmailProperty `
            -InputObject $configuration.successNotification `
            -Name "zeroRecordsClassification")
    if ($classificationValues -notcontains $zeroRecordsClassification) {
        throw [System.IO.InvalidDataException]::new(
            "MuleSoft email evaluation configuration has an invalid zero-record classification."
        )
    }

    return $configuration
}


function Find-MuleSoftEmailType {

    param(
        [string]$Subject,
        [Parameter(Mandatory = $true)]
        $Configuration
    )

    $matches = [System.Collections.Generic.List[object]]::new()
    foreach ($sectionName in @("applicationAlert", "successNotification")) {
        $section = Get-MuleSoftEmailProperty `
            -InputObject $Configuration `
            -Name $sectionName
        $patterns = Get-MuleSoftEmailProperty `
            -InputObject $section `
            -Name "subjectPatterns"
        foreach ($pattern in $patterns) {
            if ([regex]::IsMatch(
                    $Subject,
                    [string]$pattern,
                    [System.Text.RegularExpressions.RegexOptions]::IgnoreCase `
                        -bor [System.Text.RegularExpressions.RegexOptions]::CultureInvariant
                )) {
                $matches.Add($section)
                break
            }
        }
    }

    if ($matches.Count -eq 1) {
        return $matches[0]
    }
    return $null
}

function Get-MuleSoftSubjectApplication {

    param(
        [Parameter(Mandatory = $true)]
        [string]$Subject,

        [Parameter(Mandatory = $true)]
        $Configuration,

        $Section
    )

    if ($null -eq $Section) {
        $Section = Find-MuleSoftEmailType `
            -Subject $Subject `
            -Configuration $Configuration
    }
    if ($null -eq $Section) {
        return $null
    }

    $patterns = @()
    if ($null -ne $Section.PSObject.Properties["subjectApplicationPatterns"]) {
        $patterns += @($Section.subjectApplicationPatterns)
    }
    $patterns += @($Section.subjectPatterns)

    foreach ($pattern in $patterns) {
        $regexMatch = [regex]::Match(
            $Subject,
            [string]$pattern,
            [System.Text.RegularExpressions.RegexOptions]::IgnoreCase `
                -bor [System.Text.RegularExpressions.RegexOptions]::CultureInvariant
        )
        if (-not $regexMatch.Success) {
            continue
        }

        foreach ($groupName in @("Application", "ApplicationName")) {
            $applicationGroup = $regexMatch.Groups[$groupName]
            if ($applicationGroup.Success) {
                $application = $applicationGroup.Value.Trim(
                    [char[]]@(" ", "-", ":", "|", "[", "]", "(", ")")
                )
                if (-not [string]::IsNullOrWhiteSpace($application)) {
                    return $application
                }
            }
        }
    }

    return $null
}


function ConvertTo-MuleSoftNormalizedBody {

    param(
        [AllowEmptyString()]
        [string]$Body
    )

    if ([string]::IsNullOrEmpty($Body)) {
        return ""
    }

    $text = [System.Net.WebUtility]::HtmlDecode($Body)
    $text = [regex]::Replace(
        $text,
        '(?is)<\s*br\b[^>]*>',
        "`n"
    )
    $text = [regex]::Replace(
        $text,
        '(?is)</\s*t[dh]\s*>\s*<\s*t[dh]\b[^>]*>',
        ": "
    )
    $text = [regex]::Replace(
        $text,
        '(?is)</\s*(?:p|div|tr|li|h[1-6]|pre|section|article|table|blockquote)\s*>',
        "`n"
    )
    $text = [regex]::Replace($text, '(?is)</\s*t[dh]\s*>', "`n")
    $text = [regex]::Replace($text, '(?is)<[^>]*>', "")
    $text = [regex]::Replace($text, ':\s*:\s*', ": ")
    $text = $text.Replace([char]0x00A0, " ")
    $text = [regex]::Replace($text, '[\u200B-\u200F\uFEFF\u00AD]', "")
    $text = [regex]::Replace($text, '[\u2028\u2029]', "`n")
    $text = [regex]::Replace($text, "\r\n|\n|\r", "`n")

    return $text
}


function Get-MuleSoftExtractedFields {

    param(
        [string]$Body,
        [Parameter(Mandatory = $true)]
        $FieldLabels
    )

    $values = @{}
    $issues = [System.Collections.Generic.List[string]]::new()
    $lines = @()
    if (-not [string]::IsNullOrEmpty($Body)) {
        $normalizedBody = ConvertTo-MuleSoftNormalizedBody -Body $Body
        $lines = [regex]::Split($normalizedBody, "\n")
    }

    $knownFieldLabelPatterns = [System.Collections.Generic.List[string]]::new()
    foreach ($knownField in $FieldLabels.PSObject.Properties) {
        foreach ($knownLabel in @($knownField.Value)) {
            $escapedKnownLabel = [regex]::Escape([string]$knownLabel).Replace(
                '\ ',
                '[ \t]+'
            )
            $knownFieldLabelPatterns.Add(
                "^\s*(?:[-•*]\s+)?(?:\*\*|__)?\s*$escapedKnownLabel\s*(?:\*\*|__)?\s*[:：]"
            )
        }
    }

    foreach ($property in $FieldLabels.PSObject.Properties) {
        $foundValues = [System.Collections.Generic.List[string]]::new()
        foreach ($label in @($property.Value)) {
            $escapedLabel = [regex]::Escape([string]$label).Replace(
                '\ ',
                '[ \t]+'
            )
            $pattern = "^\s*(?:[-•*]\s+)?(?:\*\*|__)?\s*$escapedLabel\s*(?:\*\*|__)?\s*[:：]\s*(.*?)\s*$"
            for ($lineIndex = 0; $lineIndex -lt $lines.Count; $lineIndex++) {
                $line = [string]$lines[$lineIndex]
                $match = [regex]::Match(
                    $line,
                    $pattern,
                    [System.Text.RegularExpressions.RegexOptions]::IgnoreCase `
                        -bor [System.Text.RegularExpressions.RegexOptions]::CultureInvariant
                )
                if ($match.Success) {
                    $value = $match.Groups[1].Value.Trim()
                    if (
                        $property.Name -eq "ErrorCode" -and
                        [string]::IsNullOrWhiteSpace($value)
                    ) {
                        for ($nextIndex = $lineIndex + 1; $nextIndex -lt $lines.Count; $nextIndex++) {
                            $nextLine = [string]$lines[$nextIndex]
                            if ([string]::IsNullOrWhiteSpace($nextLine)) {
                                continue
                            }

                            $isAnotherField = $false
                            foreach ($knownPattern in $knownFieldLabelPatterns) {
                                if ([regex]::IsMatch(
                                        $nextLine,
                                        $knownPattern,
                                        [System.Text.RegularExpressions.RegexOptions]::IgnoreCase `
                                            -bor [System.Text.RegularExpressions.RegexOptions]::CultureInvariant
                                    )) {
                                    $isAnotherField = $true
                                    break
                                }
                            }
                            if (-not $isAnotherField) {
                                $value = $nextLine.Trim()
                            }
                            break
                        }
                    }
                    $foundValues.Add($value)
                }
            }
        }

        $key = [string]$property.Name
        if ($foundValues.Count -eq 1) {
            if ([string]::IsNullOrWhiteSpace($foundValues[0])) {
                $values[$key] = $null
                $issues.Add($key)
            }
            else {
                $values[$key] = $foundValues[0]
            }
            if ($foundValues[0] -match "^\[[^\]]+\]$") {
                $issues.Add($key)
            }
        }
        elseif ($foundValues.Count -gt 1) {
            $values[$key] = $null
            $issues.Add("$key (duplicate field labels)")
        }
        else {
            $values[$key] = $null
            $issues.Add($key)
        }
    }

    return [PSCustomObject]@{
        Values = $values
        IncompleteFields = $issues.ToArray()
    }
}


function New-MuleSoftEmailEvaluation {

    param(
        [string]$EmailType,
        [string]$Application,
        [string]$CorrelationId,
        [string]$Classification,
        [string]$Reason,
        [System.Collections.IDictionary]$ExtractedFields,
        [string[]]$IncompleteFields,
        [string]$EvaluatedAt
    )

    return [PSCustomObject]@{
        EmailType = $EmailType
        Application = $Application
        CorrelationId = $CorrelationId
        Classification = $Classification
        Reason = $Reason
        ExtractedFields = [PSCustomObject]$ExtractedFields
        IncompleteFields = @($IncompleteFields)
        EvaluatedAt = $EvaluatedAt
    }
}


function Test-MuleSoftNonNegativeInteger {

    param(
        [string]$Value,
        [string]$Pattern,
        [ref]$ParsedValue
    )

    if (
        [string]::IsNullOrWhiteSpace($Value) -or
        -not [regex]::IsMatch($Value, $Pattern)
    ) {
        return $false
    }

    [long]$number = 0
    $parsed = [long]::TryParse(
        $Value,
        [System.Globalization.NumberStyles]::None,
        [System.Globalization.CultureInfo]::InvariantCulture,
        [ref]$number
    )
    if ($parsed) {
        $ParsedValue.Value = $number
    }
    return $parsed
}


function Invoke-MuleSoftEmailEvaluation {

    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Email,

        [string]$ConfigurationPath
    )

    $configuration = Get-MuleSoftEmailConfiguration `
        -ConfigurationPath $ConfigurationPath
    $classifications = $configuration.classifications
    $subject = [string](Get-MuleSoftEmailProperty -InputObject $Email -Name "Subject")
    $body = [string](Get-MuleSoftEmailProperty -InputObject $Email -Name "Body")
    $section = Find-MuleSoftEmailType `
        -Subject $subject `
        -Configuration $configuration
    $evaluatedAt = [datetimeoffset]::UtcNow.ToString("o")

    if ($null -eq $section) {
        return New-MuleSoftEmailEvaluation `
            -EmailType "UNKNOWN" `
            -Application $null `
            -CorrelationId $null `
            -Classification $classifications.unknown `
            -Reason "Subject does not uniquely match a configured MuleSoft email type." `
            -ExtractedFields @{ Subject = $subject } `
            -IncompleteFields @() `
            -EvaluatedAt $evaluatedAt
    }

    $extraction = Get-MuleSoftExtractedFields `
        -Body $body `
        -FieldLabels $section.fieldLabels
    $fields = $extraction.Values
    $fields.Subject = $subject
    $incompleteFields = @($extraction.IncompleteFields)
    $applicationField = [string]$fields["ApplicationName"]
    $applicationFieldAmbiguous = (
        $incompleteFields -contains
        "ApplicationName (duplicate field labels)"
    )
    if (
        -not $applicationFieldAmbiguous -and
        (
            [string]::IsNullOrWhiteSpace($applicationField) -or
            $applicationField -match "^\[[^\]]+\]$"
        )
    ) {
        $subjectApplication = Get-MuleSoftSubjectApplication `
            -Subject $subject `
            -Configuration $configuration `
            -Section $section
        if (-not [string]::IsNullOrWhiteSpace($subjectApplication)) {
            $fields["ApplicationName"] = $subjectApplication
            $incompleteFields = @(
                $incompleteFields | Where-Object {
                    $_ -ne "ApplicationName"
                }
            )
        }
    }
    $classification = [string]$classifications.unknown
    $reason = "Required evaluation data is missing or invalid."

    if ($section.emailType -eq $configuration.applicationAlert.emailType) {
        $errorCode = [string]$fields["ErrorCode"]
        $validCodePattern = [string]$section.validErrorCodePattern
        if (
            -not [string]::IsNullOrWhiteSpace($errorCode) -and
            [regex]::IsMatch($errorCode, $validCodePattern)
        ) {
            $failureCodes = @($section.failureErrorCodes | ForEach-Object {
                    [string]$_
                })
            if (Test-MuleSoftConfiguredValue `
                    -Actual $errorCode `
                    -ConfiguredValues $failureCodes) {
                $classification = [string]$classifications.failure
                $reason = "Configured MuleSoft failure error code '$errorCode' was detected."
            }
            else {
                $reason = "Error code '$errorCode' is valid but is not configured as a failure; alerts never imply PASS."
            }
        }
        else {
            $reason = "Error Code is missing or invalid."
        }
    }
    elseif ($section.emailType -eq $configuration.successNotification.emailType) {
        $total = [long]0
        $successful = [long]0
        $failed = [long]0
        $integerPattern = [string]$section.nonNegativeIntegerPattern
        $validCounts = (
            (Test-MuleSoftNonNegativeInteger `
                -Value ([string]$fields["TotalNumberOfRecords"]) `
                -Pattern $integerPattern `
                -ParsedValue ([ref]$total)) -and
            (Test-MuleSoftNonNegativeInteger `
                -Value ([string]$fields["NumberOfSuccessfulRecords"]) `
                -Pattern $integerPattern `
                -ParsedValue ([ref]$successful)) -and
            (Test-MuleSoftNonNegativeInteger `
                -Value ([string]$fields["NumberOfFailedRecords"]) `
                -Pattern $integerPattern `
                -ParsedValue ([ref]$failed))
        )

        if ($validCounts) {
            if (
                $failed -gt $total -or
                $successful -gt $total -or
                $successful -ne ($total - $failed)
            ) {
                $classification = [string]$classifications.failure
                $reason = "Record counts are inconsistent: Total must equal Successful plus Failed."
            }
            elseif ($failed -gt 0) {
                $classification = [string]$classifications.failure
                $reason = "$failed failed record(s) were reported."
            }
            elseif ($successful -lt $total) {
                $classification = [string]$classifications.failure
                $reason = "Successful record count is less than Total."
            }
            elseif ($total -eq 0 -and $successful -eq 0 -and $failed -eq 0) {
                $classification = [string]$section.zeroRecordsClassification
                $reason = "Zero records were reported; no execution outcome can be confirmed."
            }
            else {
                $classification = [string]$classifications.pass
                $reason = "All records succeeded and the configured counts are consistent."
            }
        }
        else {
            $reason = "One or more record counts are missing or invalid."
        }
    }

    return New-MuleSoftEmailEvaluation `
        -EmailType ([string]$section.emailType) `
        -Application ([string]$fields["ApplicationName"]) `
        -CorrelationId ([string]$fields["CorrelationId"]) `
        -Classification $classification `
        -Reason $reason `
        -ExtractedFields $fields `
        -IncompleteFields $incompleteFields `
        -EvaluatedAt $evaluatedAt
}


function Test-MuleSoftConfiguredValue {

    param(
        [string]$Actual,
        [string[]]$ConfiguredValues
    )

    foreach ($value in $ConfiguredValues) {
        if ([string]::Equals(
                $Actual,
                $value,
                [System.StringComparison]::OrdinalIgnoreCase
            )) {
            return $true
        }
    }
    return $false
}
