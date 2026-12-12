$script:CheckpointEngineProjectRoot = Split-Path -Parent (
    Split-Path -Parent $PSScriptRoot
)


function Get-CheckpointPropertyValue {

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


function ConvertTo-CheckpointValueList {

    param(
        [AllowEmptyCollection()]
        [object[]]$Value,
        [Parameter(Mandatory = $true)]
        [string]$PropertyName,
        [Parameter(Mandatory = $true)]
        [string]$CheckpointId
    )

    if ($null -eq $Value) {
        throw [System.IO.InvalidDataException]::new(
            "Checkpoint '$CheckpointId' property '$PropertyName' must be an array."
        )
    }

    $values = [System.Collections.Generic.List[string]]::new()
    foreach ($item in $Value) {
        if ($null -eq $item -or [string]::IsNullOrWhiteSpace([string]$item)) {
            throw [System.IO.InvalidDataException]::new(
                "Checkpoint '$CheckpointId' property '$PropertyName' contains an empty value."
            )
        }
        $normalized = ([string]$item).Trim()
        if (
            -not $values.Exists(
                [Predicate[string]]{
                    param($existing)
                    [string]::Equals(
                        $existing,
                        $normalized,
                        [System.StringComparison]::OrdinalIgnoreCase
                    )
                }
            )
        ) {
            $values.Add($normalized)
        }
    }

    return $values.ToArray()
}


function Get-CheckpointDefinitions {

    param(
        [string]$ConfigurationPath
    )

    if ([string]::IsNullOrWhiteSpace($ConfigurationPath)) {
        $ConfigurationPath = Join-Path `
            $script:CheckpointEngineProjectRoot `
            "config\checkpoints.json"
    }
    $resolvedPath = [System.IO.Path]::GetFullPath($ConfigurationPath)
    if (-not (Test-Path -LiteralPath $resolvedPath -PathType Leaf)) {
        throw [System.IO.FileNotFoundException]::new(
            "Checkpoint configuration file was not found."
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
            "Checkpoint configuration is unreadable or contains invalid JSON."
        )
    }

    $checkpointProperty = Get-CheckpointPropertyValue `
        -InputObject $configuration `
        -Name "checkpoints"
    if ($null -eq $checkpointProperty -or $checkpointProperty -isnot [array]) {
        throw [System.IO.InvalidDataException]::new(
            "Checkpoint configuration must contain a checkpoints array."
        )
    }

    $definitions = [System.Collections.Generic.List[object]]::new()
    $ids = [System.Collections.Generic.HashSet[string]]::new(
        [System.StringComparer]::OrdinalIgnoreCase
    )
    foreach ($checkpoint in $checkpointProperty) {
        $id = [string](Get-CheckpointPropertyValue `
                -InputObject $checkpoint `
                -Name "id")
        $title = [string](Get-CheckpointPropertyValue `
                -InputObject $checkpoint `
                -Name "title")
        $enabledValue = Get-CheckpointPropertyValue `
            -InputObject $checkpoint `
            -Name "enabled"
        $expectedStatus = [string](Get-CheckpointPropertyValue `
                -InputObject $checkpoint `
                -Name "expectedStatus")

        if ([string]::IsNullOrWhiteSpace($id)) {
            throw [System.IO.InvalidDataException]::new(
                "Every checkpoint requires a non-empty ID."
            )
        }
        if (-not $ids.Add($id.Trim())) {
            throw [System.IO.InvalidDataException]::new(
                "Duplicate checkpoint ID '$id' is not allowed."
            )
        }
        if ([string]::IsNullOrWhiteSpace($title)) {
            throw [System.IO.InvalidDataException]::new(
                "Checkpoint '$id' requires a non-empty title."
            )
        }
        if ($enabledValue -isnot [bool]) {
            throw [System.IO.InvalidDataException]::new(
                "Checkpoint '$id' enabled must be a Boolean."
            )
        }
        if ([string]::IsNullOrWhiteSpace($expectedStatus)) {
            throw [System.IO.InvalidDataException]::new(
                "Checkpoint '$id' requires an expectedStatus value."
            )
        }

        [string[]]$passValues = @(
            ConvertTo-CheckpointValueList `
                -Value (Get-CheckpointPropertyValue $checkpoint "acceptedPassValues") `
                -PropertyName "acceptedPassValues" `
                -CheckpointId $id
        )
        [string[]]$failValues = @(
            ConvertTo-CheckpointValueList `
                -Value (Get-CheckpointPropertyValue $checkpoint "acceptedFailValues") `
                -PropertyName "acceptedFailValues" `
                -CheckpointId $id
        )
        [string[]]$partialValues = @(
            ConvertTo-CheckpointValueList `
                -Value (Get-CheckpointPropertyValue $checkpoint "acceptedPartialPassValues") `
                -PropertyName "acceptedPartialPassValues" `
                -CheckpointId $id
        )
        [string[]]$expectedCodes = @(
            ConvertTo-CheckpointValueList `
                -Value (Get-CheckpointPropertyValue $checkpoint "expectedStatusCodes") `
                -PropertyName "expectedStatusCodes" `
                -CheckpointId $id
        )
        if (-not (Test-CheckpointValueMatch `
                    -Actual $expectedStatus.Trim() `
                    -Accepted $passValues)) {
            throw [System.IO.InvalidDataException]::new(
                "Checkpoint '$id' expectedStatus must be included in acceptedPassValues."
            )
        }

        $configuredValues = @{}
        foreach ($group in @(
                @{ Name = "PASS"; Values = $passValues },
                @{ Name = "FAIL"; Values = $failValues },
                @{ Name = "PARTIAL PASS"; Values = $partialValues }
            )) {
            foreach ($value in $group.Values) {
                $key = $value.ToUpperInvariant()
                if ($configuredValues.ContainsKey($key)) {
                    throw [System.IO.InvalidDataException]::new(
                        "Checkpoint '$id' status value '$value' appears in multiple result categories."
                    )
                }
                $configuredValues[$key] = $group.Name
            }
        }

        $definitions.Add([PSCustomObject]@{
            Id = $id.Trim()
            Title = $title.Trim()
            Enabled = [bool]$enabledValue
            ExpectedStatus = $expectedStatus.Trim()
            AcceptedPassValues = $passValues
            AcceptedFailValues = $failValues
            AcceptedPartialPassValues = $partialValues
            ExpectedStatusCodes = $expectedCodes
        })
    }

    return $definitions.ToArray()
}


function Test-CheckpointValueMatch {

    param(
        [string]$Actual,
        [string[]]$Accepted
    )

    foreach ($value in $Accepted) {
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


function New-CheckpointEvaluationResult {

    param(
        [string]$CheckpointId,
        [string]$Title,
        [string]$ActualStatus,
        $ActualStatusCode,
        [string]$Result,
        [string]$Reason,
        [bool]$Configured,
        [bool]$Enabled
    )

    return [PSCustomObject]@{
        CheckpointId = $CheckpointId
        Title = $Title
        ActualStatus = $ActualStatus
        ActualStatusCode = $ActualStatusCode
        Result = $Result
        Reason = $Reason
        Configured = $Configured
        Enabled = $Enabled
    }
}


function Invoke-CheckpointEvaluation {

    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$CheckpointResults,

        [string]$ConfigurationPath
    )

    $definitions = @(Get-CheckpointDefinitions -ConfigurationPath $ConfigurationPath)
    $inputById = [System.Collections.Generic.Dictionary[string, System.Collections.Generic.List[object]]]::new(
        [System.StringComparer]::OrdinalIgnoreCase
    )
    $invalidIdentityResults = [System.Collections.Generic.List[object]]::new()
    foreach ($inputResult in $CheckpointResults) {
        $id = [string](Get-CheckpointPropertyValue `
                -InputObject $inputResult `
                -Name "CheckpointId")
        if ([string]::IsNullOrWhiteSpace($id)) {
            $invalidIdentityResults.Add(
                (New-CheckpointEvaluationResult `
                    -CheckpointId "" `
                    -Title "" `
                    -ActualStatus "" `
                    -ActualStatusCode $null `
                    -Result "UNKNOWN" `
                    -Reason "Result is missing a checkpoint ID." `
                    -Configured $false `
                    -Enabled $true)
            )
            continue
        }
        $key = $id.Trim()
        if (-not $inputById.ContainsKey($key)) {
            $inputById.Add(
                $key,
                [System.Collections.Generic.List[object]]::new()
            )
        }
        $inputById[$key].Add($inputResult)
    }

    $evaluated = [System.Collections.Generic.List[object]]::new()
    $activeResults = [System.Collections.Generic.List[object]]::new()
    foreach ($definition in $definitions) {
        $inputs = [System.Collections.Generic.List[object]]::new()
        if ($inputById.ContainsKey($definition.Id)) {
            $inputs = $inputById[$definition.Id]
        }
        $actualStatus = ""
        $actualStatusCode = $null
        if ($inputs.Count -eq 1) {
            $actualStatus = [string](Get-CheckpointPropertyValue `
                    -InputObject $inputs[0] `
                    -Name "Status")
            $actualStatusCode = Get-CheckpointPropertyValue `
                -InputObject $inputs[0] `
                -Name "StatusCode"
        }

        if (-not $definition.Enabled) {
            $entry = New-CheckpointEvaluationResult `
                -CheckpointId $definition.Id `
                -Title $definition.Title `
                -ActualStatus $actualStatus `
                -ActualStatusCode $actualStatusCode `
                -Result "UNKNOWN" `
                -Reason "Checkpoint is disabled." `
                -Configured $true `
                -Enabled $false
        }
        elseif ($inputs.Count -gt 1) {
            $entry = New-CheckpointEvaluationResult `
                -CheckpointId $definition.Id `
                -Title $definition.Title `
                -ActualStatus "" `
                -ActualStatusCode $null `
                -Result "UNKNOWN" `
                -Reason "Multiple results were supplied for this checkpoint." `
                -Configured $true `
                -Enabled $true
        }
        elseif ($inputs.Count -eq 0) {
            $entry = New-CheckpointEvaluationResult `
                -CheckpointId $definition.Id `
                -Title $definition.Title `
                -ActualStatus "" `
                -ActualStatusCode $null `
                -Result "UNKNOWN" `
                -Reason "No result was supplied for this checkpoint." `
                -Configured $true `
                -Enabled $true
        }
        elseif ([string]::IsNullOrWhiteSpace($actualStatus)) {
            $entry = New-CheckpointEvaluationResult `
                -CheckpointId $definition.Id `
                -Title $definition.Title `
                -ActualStatus "" `
                -ActualStatusCode $actualStatusCode `
                -Result "UNKNOWN" `
                -Reason "Actual status is missing." `
                -Configured $true `
                -Enabled $true
        }
        elseif (
            -not (Test-CheckpointValueMatch `
                -Actual ([string]$actualStatusCode) `
                -Accepted $definition.ExpectedStatusCodes)
        ) {
            $entry = New-CheckpointEvaluationResult `
                -CheckpointId $definition.Id `
                -Title $definition.Title `
                -ActualStatus $actualStatus.Trim() `
                -ActualStatusCode $actualStatusCode `
                -Result "UNKNOWN" `
                -Reason "Status code is missing or not configured as expected." `
                -Configured $true `
                -Enabled $true
        }
        elseif (Test-CheckpointValueMatch `
                -Actual $actualStatus.Trim() `
                -Accepted $definition.AcceptedPassValues) {
            $entry = New-CheckpointEvaluationResult `
                -CheckpointId $definition.Id `
                -Title $definition.Title `
                -ActualStatus $actualStatus.Trim() `
                -ActualStatusCode $actualStatusCode `
                -Result "PASS" `
                -Reason "Actual status is an accepted pass value and the status code is expected." `
                -Configured $true `
                -Enabled $true
        }
        elseif (Test-CheckpointValueMatch `
                -Actual $actualStatus.Trim() `
                -Accepted $definition.AcceptedFailValues) {
            $entry = New-CheckpointEvaluationResult `
                -CheckpointId $definition.Id `
                -Title $definition.Title `
                -ActualStatus $actualStatus.Trim() `
                -ActualStatusCode $actualStatusCode `
                -Result "FAIL" `
                -Reason "Actual status is an accepted failure value." `
                -Configured $true `
                -Enabled $true
        }
        elseif (Test-CheckpointValueMatch `
                -Actual $actualStatus.Trim() `
                -Accepted $definition.AcceptedPartialPassValues) {
            $entry = New-CheckpointEvaluationResult `
                -CheckpointId $definition.Id `
                -Title $definition.Title `
                -ActualStatus $actualStatus.Trim() `
                -ActualStatusCode $actualStatusCode `
                -Result "PARTIAL PASS" `
                -Reason "Actual status is an accepted partial-pass value." `
                -Configured $true `
                -Enabled $true
        }
        else {
            $entry = New-CheckpointEvaluationResult `
                -CheckpointId $definition.Id `
                -Title $definition.Title `
                -ActualStatus $actualStatus.Trim() `
                -ActualStatusCode $actualStatusCode `
                -Result "UNKNOWN" `
                -Reason "Actual status is not configured as pass, fail, or partial pass." `
                -Configured $true `
                -Enabled $true
        }

        $evaluated.Add($entry)
        if ($definition.Enabled) {
            $activeResults.Add($entry)
        }
        if ($inputById.ContainsKey($definition.Id)) {
            $null = $inputById.Remove($definition.Id)
        }
    }

    foreach ($entry in $invalidIdentityResults) {
        $evaluated.Add($entry)
        $activeResults.Add($entry)
    }
    foreach ($unknownId in $inputById.Keys) {
        foreach ($inputResult in $inputById[$unknownId]) {
            $status = [string](Get-CheckpointPropertyValue `
                    -InputObject $inputResult `
                    -Name "Status")
            $statusCode = Get-CheckpointPropertyValue `
                -InputObject $inputResult `
                -Name "StatusCode"
            $entry = New-CheckpointEvaluationResult `
                -CheckpointId $unknownId `
                -Title ([string](Get-CheckpointPropertyValue `
                        -InputObject $inputResult `
                        -Name "Title")) `
                -ActualStatus $status `
                -ActualStatusCode $statusCode `
                -Result "UNKNOWN" `
                -Reason "Checkpoint ID is not configured." `
                -Configured $false `
                -Enabled $true
            $evaluated.Add($entry)
            $activeResults.Add($entry)
        }
    }

    $overall = "UNKNOWN"
    if ($activeResults.Count -gt 0) {
        if (@($activeResults | Where-Object Result -eq "FAIL").Count -gt 0) {
            $overall = "FAIL"
        }
        elseif (@($activeResults | Where-Object Result -eq "UNKNOWN").Count -gt 0) {
            $overall = "UNKNOWN"
        }
        elseif (@($activeResults | Where-Object Result -eq "PARTIAL PASS").Count -gt 0) {
            $overall = "PARTIAL PASS"
        }
        else {
            $overall = "PASS"
        }
    }

    return [PSCustomObject]@{
        OverallResult = $overall
        Results = $evaluated.ToArray()
    }
}
