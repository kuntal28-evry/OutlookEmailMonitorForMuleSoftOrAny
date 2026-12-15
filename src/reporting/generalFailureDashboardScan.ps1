function Get-GeneralFailureDashboardScanStatePath {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot
    )

    return Join-Path $ProjectRoot "state\generalFailureDashboardScanState.json"
}


function New-GeneralFailureDashboardScanState {

    return [PSCustomObject]@{
        SchemaVersion = 1
        Status = "NotScanned"
        LastAttemptAt = ""
        LastSuccessfulScanAt = ""
        LastError = ""
        Processed = 0
        Failures = 0
        MuleSoftFailures = 0
        DuplicatesSkipped = 0
        ProcessingErrors = 0
        OutOfWindowSkipped = 0
    }
}


function Get-GeneralFailureDashboardScanState {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot
    )

    $path = Get-GeneralFailureDashboardScanStatePath -ProjectRoot $ProjectRoot
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) {
        return New-GeneralFailureDashboardScanState
    }

    try {
        $state = [System.IO.File]::ReadAllText(
            $path,
            [System.Text.Encoding]::UTF8
        ) | ConvertFrom-Json -ErrorAction Stop
    }
    catch {
        throw [System.IO.InvalidDataException]::new(
            "General failure dashboard scan state is unreadable or invalid; it was not changed."
        )
    }
    if ($null -eq $state) {
        throw [System.IO.InvalidDataException]::new(
            "General failure dashboard scan state is empty; it was not changed."
        )
    }

    $requiredProperties = @(
        "SchemaVersion",
        "Status",
        "LastAttemptAt",
        "LastSuccessfulScanAt",
        "LastError",
        "Processed",
        "Failures",
        "DuplicatesSkipped",
        "ProcessingErrors",
        "OutOfWindowSkipped"
    )
    foreach ($propertyName in $requiredProperties) {
        if ($null -eq $state.PSObject.Properties[$propertyName]) {
            throw [System.IO.InvalidDataException]::new(
                "General failure dashboard scan state is missing a required field; it was not changed."
            )
        }
    }

    if (
        $state.SchemaVersion -ne 1 -or
        [string]$state.Status -notin @("NotScanned", "Succeeded", "Failed") -or
        [string]$state.LastAttemptAt -notmatch "^(|.+(?:Z|[+-]\d{2}:\d{2}))$" -or
        [string]$state.LastSuccessfulScanAt -notmatch "^(|.+(?:Z|[+-]\d{2}:\d{2}))$" -or
        $state.LastError -isnot [string] -or
        [int]$state.Processed -lt 0 -or
        [int]$state.Failures -lt 0 -or
        [int]$state.DuplicatesSkipped -lt 0 -or
        [int]$state.ProcessingErrors -lt 0 -or
        [int]$state.OutOfWindowSkipped -lt 0
    ) {
        throw [System.IO.InvalidDataException]::new(
            "General failure dashboard scan state has an unsupported structure; it was not changed."
        )
    }

    return $state
}


function Write-GeneralFailureDashboardScanState {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,

        [Parameter(Mandatory = $true)]
        $State
    )

    $path = Get-GeneralFailureDashboardScanStatePath -ProjectRoot $ProjectRoot
    $directory = Split-Path -Parent $path
    if (-not (Test-Path -LiteralPath $directory -PathType Container)) {
        New-Item -ItemType Directory -Path $directory -Force -ErrorAction Stop |
            Out-Null
    }

    $temporaryPath = $path + "." + [guid]::NewGuid().ToString("N") + ".tmp"
    try {
        [System.IO.File]::WriteAllText(
            $temporaryPath,
            (ConvertTo-Json -InputObject $State -Depth 5),
            [System.Text.UTF8Encoding]::new($false)
        )
        if (Test-Path -LiteralPath $path -PathType Leaf) {
            $backupPath = $path + "." + [guid]::NewGuid().ToString("N") + ".bak"
            [System.IO.File]::Replace($temporaryPath, $path, $backupPath)
            if (Test-Path -LiteralPath $backupPath -PathType Leaf) {
                Remove-Item -LiteralPath $backupPath -Force -ErrorAction Stop
            }
        }
        else {
            [System.IO.File]::Move($temporaryPath, $path)
        }
    }
    catch {
        if (Test-Path -LiteralPath $temporaryPath -PathType Leaf) {
            Remove-Item -LiteralPath $temporaryPath -Force
        }
        throw [System.IO.IOException]::new(
            "Unable to atomically persist general failure dashboard scan state.",
            $_.Exception
        )
    }
}


function Invoke-GeneralFailureDashboardInboxScan {

    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,

        [datetimeoffset]$Now = [datetimeoffset]::UtcNow,

        [ValidateRange(1, 2147483647)]
        [int]$BatchSize = 250,

        [scriptblock]$ScanAction
    )

    $resolvedRoot = [System.IO.Path]::GetFullPath($ProjectRoot)
    $priorState = Get-GeneralFailureDashboardScanState `
        -ProjectRoot $resolvedRoot
    $status = "Succeeded"
    $lastError = ""
    $cycleSummary = $null
    $muleSoftScanResult = $null
    $muleSoftScanError = ""

    try {
        if ($null -ne $ScanAction) {
            $cycleSummary = & $ScanAction $resolvedRoot $Now
        }
        else {
            if (
                -not (Get-Command Invoke-MonitoringCycle -ErrorAction SilentlyContinue) -or
                -not (Get-Command Connect-Outlook -ErrorAction SilentlyContinue)
            ) {
                . (Join-Path $resolvedRoot "scripts\runSingleEmailValidation.ps1")
            }

            if (
                [System.Threading.Thread]::CurrentThread.ApartmentState -ne
                [System.Threading.ApartmentState]::STA
            ) {
                throw [System.InvalidOperationException]::new(
                    "Run the general failure dashboard with Windows PowerShell -STA to scan Classic Outlook."
                )
            }

            $configuration = Get-GeneralMonitoringConfiguration `
                -ProjectRoot $resolvedRoot
            $aiConfiguration = Get-AIConfiguration -ProjectRoot $resolvedRoot
            $patternConfiguration = Get-FailurePatternConfiguration `
                -ProjectRoot $resolvedRoot
            Get-FailureEmailTrackingConfiguration `
                -ProjectRoot $resolvedRoot |
                Out-Null
            Get-FailureAlertTemplateConfiguration `
                -ProjectRoot $resolvedRoot |
                Out-Null
            Get-ProcessedEmailState -ProjectRoot $resolvedRoot | Out-Null

            $connection = Connect-Outlook
            if (
                $null -eq $connection -or
                $null -eq $connection.Inbox -or
                $null -eq $connection.Namespace
            ) {
                throw [System.InvalidOperationException]::new(
                    "The read-only Outlook connector returned an incomplete connection."
                )
            }

            $scanEnd = $Now.ToUniversalTime()
            $cycleSummary = Invoke-MonitoringCycle `
                -Inbox $connection.Inbox `
                -Namespace $connection.Namespace `
                -Configuration $configuration `
                -ProjectRoot $resolvedRoot `
                -Limit $BatchSize `
                -CycleTimestamp $scanEnd.UtcDateTime `
                -ReceivedSince $scanEnd.AddDays(-7) `
                -ReceivedUntil $scanEnd `
                -AlertCache ([System.Collections.Generic.Dictionary[string, object]]::new(
                    [System.StringComparer]::Ordinal
                )) `
                -AIConfiguration $aiConfiguration `
                -PatternConfiguration $patternConfiguration

            try {
                $muleSoftSourceEnabled = @(
                    $configuration.Sources |
                        Where-Object {
                            [string]$_.id -eq "mulesoft" -and
                            $_.enabled -eq $true
                        }
                ).Count -eq 1
                if (
                    $muleSoftSourceEnabled -and
                    -not (Get-Command Update-MuleSoftFailureDashboard `
                            -ErrorAction SilentlyContinue)
                ) {
                    . (Join-Path `
                            $resolvedRoot `
                            "src\reporting\muleSoftFailureDashboard.ps1")
                }
                if ($muleSoftSourceEnabled) {
                    $muleSoftConfiguration = Get-MuleSoftEmailConfiguration `
                        -ConfigurationPath (Join-Path `
                            $resolvedRoot `
                            "config\muleSoftEmailEvaluation.json")
                    $muleSoftScanResult = Update-MuleSoftFailureDashboard `
                        -Inbox $connection.Inbox `
                        -ProjectRoot $resolvedRoot `
                        -Configuration $muleSoftConfiguration `
                        -Now $scanEnd
                }
            }
            catch {
                if (Get-Command Get-SafeErrorDiagnostic `
                        -ErrorAction SilentlyContinue) {
                    $muleSoftScanError = Get-SafeErrorDiagnostic `
                        -Exception $_.Exception
                }
                else {
                    $muleSoftScanError = (
                        "MuleSoft scan failed ({0})." -f
                        $_.Exception.GetType().Name
                    )
                }
            }
        }

        if ($null -eq $cycleSummary) {
            throw [System.IO.InvalidDataException]::new(
                "The Inbox scan did not return a monitoring summary."
            )
        }

        $processingErrors = [int]$cycleSummary.ProcessingErrors
        $cycleErrors = 0
        if ($null -ne $cycleSummary.PSObject.Properties["CycleErrors"]) {
            $cycleErrors = [int]$cycleSummary.CycleErrors
        }
        if (
            $processingErrors -gt 0 -or
            $cycleErrors -gt 0 -or
            -not [string]::IsNullOrWhiteSpace($muleSoftScanError)
        ) {
            $status = "Failed"
            $errorParts = [System.Collections.Generic.List[string]]::new()
            if ($processingErrors -gt 0 -or $cycleErrors -gt 0) {
                $errorParts.Add((
                "Recent Inbox scan encountered {0} processing error(s) and {1} cycle error(s); other safe messages were continued." -f
                $processingErrors,
                $cycleErrors
                ))
            }
            if (-not [string]::IsNullOrWhiteSpace($muleSoftScanError)) {
                $errorParts.Add("MuleSoft source scan: $muleSoftScanError")
            }
            $lastError = [string]::Join(" ", $errorParts)
        }
    }
    catch {
        $status = "Failed"
        if (Get-Command Get-SafeErrorDiagnostic -ErrorAction SilentlyContinue) {
            $lastError = Get-SafeErrorDiagnostic -Exception $_.Exception
        }
        else {
            $lastError = "Recent Inbox scan failed ($($_.Exception.GetType().Name))."
        }
    }

    $scanState = [PSCustomObject]@{
        SchemaVersion = 1
        Status = $status
        LastAttemptAt = $Now.ToUniversalTime().ToString("o")
        LastSuccessfulScanAt = if ($status -eq "Succeeded") {
            $Now.ToUniversalTime().ToString("o")
        }
        else {
            [string]$priorState.LastSuccessfulScanAt
        }
        LastError = $lastError
        Processed = if ($null -eq $cycleSummary) {
            0
        }
        else {
            [int]$cycleSummary.Processed
        }
        Failures = if ($null -eq $cycleSummary) {
            0
        }
        else {
            [int]$cycleSummary.Failure +
                [int]$(if ($null -eq $muleSoftScanResult) {
                    0
                }
                else {
                    $muleSoftScanResult.TotalFailures
                })
        }
        MuleSoftFailures = if ($null -eq $muleSoftScanResult) {
            0
        }
        else {
            [int]$muleSoftScanResult.TotalFailures
        }
        DuplicatesSkipped = if (
            $null -eq $cycleSummary -or
            $null -eq $cycleSummary.PSObject.Properties["DuplicatesSkipped"]
        ) {
            0
        }
        else {
            [int]$cycleSummary.DuplicatesSkipped
        }
        ProcessingErrors = if ($null -eq $cycleSummary) {
            0
        }
        else {
            [int]$cycleSummary.ProcessingErrors
        }
        OutOfWindowSkipped = if (
            $null -eq $cycleSummary -or
            $null -eq $cycleSummary.PSObject.Properties["OutOfWindowSkipped"]
        ) {
            0
        }
        else {
            [int]$cycleSummary.OutOfWindowSkipped
        }
    }
    Write-GeneralFailureDashboardScanState `
        -ProjectRoot $resolvedRoot `
        -State $scanState
    return $scanState
}
