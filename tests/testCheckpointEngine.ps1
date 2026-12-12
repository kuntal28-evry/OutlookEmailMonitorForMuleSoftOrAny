$ErrorActionPreference = "Stop"
$projectRoot = Split-Path -Parent $PSScriptRoot
. (Join-Path $projectRoot "src\engine\checkpointEngine.ps1")

$script:passed = 0

function Assert-CheckpointTest {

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


function New-CheckpointTestRoot {

    $path = Join-Path `
        ([System.IO.Path]::GetTempPath()) `
        ("OutlookEmailMonitor-CheckpointTest-" + [guid]::NewGuid().ToString("N"))
    New-Item -ItemType Directory -Path $path -Force | Out-Null
    return $path
}


function Write-CheckpointTestConfiguration {

    param(
        [string]$Path,
        [object[]]$Checkpoints
    )

    $json = ConvertTo-Json -InputObject ([PSCustomObject]@{
            checkpoints = @($Checkpoints)
        }) -Depth 10
    [System.IO.File]::WriteAllText(
        $Path,
        $json,
        [System.Text.UTF8Encoding]::new($false)
    )
}


$tempRoot = New-CheckpointTestRoot
try {
    $defaultConfig = Join-Path $projectRoot "config\checkpoints.json"
    $syntheticData = Get-Content `
        -LiteralPath (Join-Path $PSScriptRoot "data\checkpointResults.json") `
        -Raw |
        ConvertFrom-Json
    $sample = Invoke-CheckpointEvaluation `
        -CheckpointResults @($syntheticData.results) `
        -ConfigurationPath $defaultConfig

    Assert-CheckpointTest `
        -Condition (
            $sample.Results.Count -eq 4 -and
            $sample.Results[0].CheckpointId -eq "API-GATEWAY" -and
            $sample.Results[0].Title -eq "API gateway health" -and
            $sample.Results[0].ActualStatus -eq "HEALTHY" -and
            $sample.Results[0].ActualStatusCode -eq 200 -and
            $sample.Results[0].Result -eq "PASS" -and
            -not [string]::IsNullOrWhiteSpace($sample.Results[0].Reason)
        ) `
        -Name "Configured results include identity, actual values, outcome, and reason"

    Assert-CheckpointTest `
        -Condition (
            $sample.Results[1].Result -eq "PARTIAL PASS" -and
            $sample.Results[2].Result -eq "UNKNOWN" -and
            $sample.Results[2].Reason -eq "Checkpoint is disabled." -and
            $sample.Results[3].Result -eq "UNKNOWN" -and
            $sample.Results[3].Reason -eq "Checkpoint ID is not configured." -and
            $sample.OverallResult -eq "UNKNOWN"
        ) `
        -Name "Partial pass, disabled and unknown checkpoints aggregate safely"
    $knownSample = Invoke-CheckpointEvaluation `
        -CheckpointResults @($syntheticData.results | Select-Object -First 2) `
        -ConfigurationPath $defaultConfig
    Assert-CheckpointTest `
        -Condition ($knownSample.OverallResult -eq "PARTIAL PASS") `
        -Name "Partial-pass aggregation is reported when no active result is unknown"

    $config = Join-Path $tempRoot "checkpoints.json"
    $oneCheckpoint = @(
        [PSCustomObject]@{
            id = "SERVICE"
            title = "Synthetic service"
            enabled = $true
            expectedStatus = "UP"
            acceptedPassValues = @("UP")
            acceptedFailValues = @("DOWN")
            acceptedPartialPassValues = @("DEGRADED")
            expectedStatusCodes = @("200", "206", "503")
        }
    )
    Write-CheckpointTestConfiguration -Path $config -Checkpoints $oneCheckpoint

    $missingStatus = Invoke-CheckpointEvaluation `
        -CheckpointResults @(
        [PSCustomObject]@{ CheckpointId = "SERVICE"; StatusCode = 200 }
    ) -ConfigurationPath $config
    Assert-CheckpointTest `
        -Condition (
            $missingStatus.Results[0].Result -eq "UNKNOWN" -and
            $missingStatus.Results[0].Reason -eq "Actual status is missing."
        ) `
        -Name "Missing status never becomes PASS"

    $unknownCode = Invoke-CheckpointEvaluation `
        -CheckpointResults @(
        [PSCustomObject]@{
            CheckpointId = "SERVICE"
            Status = "UP"
            StatusCode = 201
        }
    ) -ConfigurationPath $config
    Assert-CheckpointTest `
        -Condition (
            $unknownCode.Results[0].Result -eq "UNKNOWN" -and
            $unknownCode.Results[0].Reason -like "Status code is missing*"
        ) `
        -Name "Unexpected status code is UNKNOWN even when status says UP"

    $missingCode = Invoke-CheckpointEvaluation `
        -CheckpointResults @(
        [PSCustomObject]@{ CheckpointId = "SERVICE"; Status = "UP" }
    ) -ConfigurationPath $config
    Assert-CheckpointTest `
        -Condition ($missingCode.Results[0].Result -eq "UNKNOWN") `
        -Name "Missing configured status code is UNKNOWN"

    $http200Failure = Invoke-CheckpointEvaluation `
        -CheckpointResults @(
        [PSCustomObject]@{
            CheckpointId = "SERVICE"
            Status = "DOWN"
            StatusCode = 200
        }
    ) -ConfigurationPath $config
    Assert-CheckpointTest `
        -Condition (
            $http200Failure.Results[0].Result -eq "FAIL" -and
            $http200Failure.OverallResult -eq "FAIL"
        ) `
        -Name "HTTP 200 does not override an explicitly configured failure status"

    $unexpectedStatus = Invoke-CheckpointEvaluation `
        -CheckpointResults @(
        [PSCustomObject]@{
            CheckpointId = "SERVICE"
            Status = "MAINTENANCE"
            StatusCode = 200
        }
    ) -ConfigurationPath $config
    Assert-CheckpointTest `
        -Condition ($unexpectedStatus.Results[0].Result -eq "UNKNOWN") `
        -Name "Unconfigured status values are UNKNOWN"

    $missingResult = Invoke-CheckpointEvaluation `
        -CheckpointResults @() `
        -ConfigurationPath $config
    Assert-CheckpointTest `
        -Condition (
            $missingResult.Results[0].Result -eq "UNKNOWN" -and
            $missingResult.OverallResult -eq "UNKNOWN"
        ) `
        -Name "Missing checkpoint result is UNKNOWN"

    $duplicateResults = Invoke-CheckpointEvaluation `
        -CheckpointResults @(
        [PSCustomObject]@{
            CheckpointId = "SERVICE"
            Status = "UP"
            StatusCode = 200
        },
        [PSCustomObject]@{
            CheckpointId = "SERVICE"
            Status = "DOWN"
            StatusCode = 503
        }
    ) -ConfigurationPath $config
    Assert-CheckpointTest `
        -Condition (
            $duplicateResults.Results[0].Result -eq "UNKNOWN" -and
            $duplicateResults.Results[0].Reason -like "Multiple results*"
        ) `
        -Name "Duplicate results for one checkpoint are UNKNOWN"

    $unknownOnly = Invoke-CheckpointEvaluation `
        -CheckpointResults @(
        [PSCustomObject]@{
            CheckpointId = "NOT-CONFIGURED"
            Status = "READY"
            StatusCode = 200
        }
    ) -ConfigurationPath $config
    Assert-CheckpointTest `
        -Condition (
            $unknownOnly.Results.Count -eq 2 -and
            $unknownOnly.Results[1].CheckpointId -eq "NOT-CONFIGURED" -and
            $unknownOnly.OverallResult -eq "UNKNOWN"
        ) `
        -Name "Unknown checkpoint IDs are reported and affect the overall result"

    $invalidExpectedStatus = $oneCheckpoint[0] | Select-Object *
    $invalidExpectedStatus.expectedStatus = "NOT-A-PASS-VALUE"
    Write-CheckpointTestConfiguration `
        -Path $config `
        -Checkpoints @($invalidExpectedStatus)
    $invalidExpectedRejected = $false
    try {
        Get-CheckpointDefinitions -ConfigurationPath $config | Out-Null
    }
    catch [System.IO.InvalidDataException] {
        $invalidExpectedRejected = $_.Exception.Message -like "*expectedStatus*"
    }
    Assert-CheckpointTest `
        -Condition $invalidExpectedRejected `
        -Name "Expected status must be configured as an accepted pass value"

    $duplicates = @(
        $oneCheckpoint[0],
        ($oneCheckpoint[0] | Select-Object *)
    )
    $duplicates[1].id = "service"
    Write-CheckpointTestConfiguration -Path $config -Checkpoints $duplicates
    $duplicateConfigRejected = $false
    try {
        Get-CheckpointDefinitions -ConfigurationPath $config | Out-Null
    }
    catch [System.IO.InvalidDataException] {
        $duplicateConfigRejected = $_.Exception.Message -like "Duplicate checkpoint ID*"
    }
    Assert-CheckpointTest `
        -Condition $duplicateConfigRejected `
        -Name "Duplicate configured checkpoint IDs fail configuration validation"

    $performanceCheckpoints = [System.Collections.Generic.List[object]]::new()
    $performanceResults = [System.Collections.Generic.List[object]]::new()
    for ($index = 0; $index -lt 150; $index++) {
        $id = "SYNTH-{0:D3}" -f $index
        $performanceCheckpoints.Add([PSCustomObject]@{
                id = $id
                title = "Synthetic checkpoint $index"
                enabled = $true
                expectedStatus = "READY"
                acceptedPassValues = @("READY")
                acceptedFailValues = @("FAILED")
                acceptedPartialPassValues = @("DEGRADED")
                expectedStatusCodes = @(200)
            })
        $performanceResults.Add([PSCustomObject]@{
                CheckpointId = $id
                Status = "READY"
                StatusCode = 200
            })
    }
    Write-CheckpointTestConfiguration `
        -Path $config `
        -Checkpoints $performanceCheckpoints.ToArray()
    $timer = [System.Diagnostics.Stopwatch]::StartNew()
    $performance = Invoke-CheckpointEvaluation `
        -CheckpointResults $performanceResults.ToArray() `
        -ConfigurationPath $config
    $timer.Stop()
    Assert-CheckpointTest `
        -Condition (
            $performance.Results.Count -eq 150 -and
            $performance.OverallResult -eq "PASS" -and
            $timer.Elapsed.TotalSeconds -lt 10
        ) `
        -Name ("150 synthetic checkpoints evaluate in {0:N3} seconds" -f $timer.Elapsed.TotalSeconds)
}
finally {
    if (Test-Path -LiteralPath $tempRoot -PathType Container) {
        Remove-Item -LiteralPath $tempRoot -Recurse -Force
    }
}

Write-Host ""
Write-Host "Checkpoint engine tests passed: $script:passed"
