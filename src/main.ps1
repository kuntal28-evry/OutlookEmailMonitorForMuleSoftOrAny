param(
    [switch]$Continuous,

    [switch]$ApplyFlagging,

    [ValidateRange(1, 2147483647)]
    [int]$PollIntervalSeconds = 60,

    [ValidateRange(1, 2147483647)]
    [int]$Limit = 10
)

if ($ApplyFlagging) {
    throw [System.InvalidOperationException]::new(
        "The integrated monitoring workflow is read-only and does not permit -ApplyFlagging."
    )
}

$ErrorActionPreference = "Stop"
$ProjectRoot = Split-Path -Parent $PSScriptRoot
. (Join-Path $ProjectRoot "src/reporting/incidentReporting.ps1")
. (Join-Path $ProjectRoot "src/reporting/failureEmailTracking.ps1")
. (Join-Path $ProjectRoot "src/reporting/muleSoftFailureDashboard.ps1")

function New-MonitoringCycleSummary {

    param(
        [datetime]$CycleTimestamp = (Get-Date)
    )

    return [PSCustomObject]@{
        ItemsDiscovered     = 0
        CycleTimestamp      = $CycleTimestamp
        BatchesRead         = 0
        EmailsRetrieved     = 0
        OutOfWindowSkipped = 0
        InvalidReceivedTimeSkipped = 0
        Eligible            = 0
        Processed           = 0
        NonMailItemsSkipped = 0
        UnconfiguredSkipped = 0
        DuplicatesSkipped   = 0
        Success             = 0
        Failure             = 0
        Unknown             = 0
        AlertsGenerated     = 0
        NotificationsGenerated = 0
        NotificationsFailed = 0
        NotificationsSuppressed = 0
        AIAdvisories = 0
        AIAnalysisFailures = 0
        FailureAnalyses = 0
        FailureAnalysisFailures = 0
        FailurePatternAnalyses = 0
        FailurePatternAnalysisFailures = 0
        FailurePatternAIAdvisories = 0
        FailurePatternAIAdvisoryFailures = 0
        IncidentReportsGenerated = 0
        IncidentReportFailures = 0
        Reevaluations = 0
        ReevaluationFingerprint = ""
        ReevaluationPreviousClassification = ""
        ReevaluationNewClassification = ""
        ReevaluationReason = ""
        ReevaluationAuditPath = ""
        MuleSoftDashboardFailures = 0
        MuleSoftDashboardRefreshFailures = 0
        FlagPreviews        = 0
        DuplicateFlagPreviews = 0
        ProcessingErrors    = 0
        CycleErrors         = 0
    }
}


function Get-SafeErrorDiagnostic {

    param(
        [Parameter(Mandatory = $true)]
        [System.Exception]$Exception
    )

    $exceptionChain = [System.Collections.Generic.List[System.Exception]]::new()
    $currentException = $Exception
    $safeContext = ""
    while ($null -ne $currentException) {
        $exceptionChain.Add($currentException)
        if (
            $currentException.Data.Contains("SafeDiagnosticContext") -and
            -not [string]::IsNullOrWhiteSpace(
                [string]$currentException.Data["SafeDiagnosticContext"]
            )
        ) {
            $safeContext = [string]$currentException.Data[
                "SafeDiagnosticContext"
            ]
        }
        $currentException = $currentException.InnerException
    }

    if ($exceptionChain.Count -gt 1) {
        $rootException = $exceptionChain[$exceptionChain.Count - 1]
        $hresult = [BitConverter]::ToUInt32(
            [BitConverter]::GetBytes([int]$rootException.HResult),
            0
        ).ToString("X8")
        if ([string]::IsNullOrWhiteSpace($safeContext)) {
            $safeContext = "Email processing"
        }
        return (
            "{0} failed (underlying exception: {1}; HRESULT=0x{2})." -f
            $safeContext,
            $rootException.GetType().Name,
            $hresult
        )
    }

    if (
        $Exception -is [System.IO.IOException] -or
        $Exception -is [System.UnauthorizedAccessException] -or
        $Exception -is [System.IO.InvalidDataException]
    ) {
        return $Exception.Message
    }

    return "Operation failed ($($Exception.GetType().Name))."
}

function Write-MonitoringRuntimeWarning {

    param(
        [Parameter(Mandatory = $true)]
        [string]$Operation,

        [Parameter(Mandatory = $true)]
        [System.Exception]$Exception
    )

    $diagnostic = Get-SafeErrorDiagnostic -Exception $Exception
    Write-Warning "$Operation failed: $diagnostic"
}


function Export-MonitoringIncidentReport {

    param(
        [Parameter(Mandatory = $true)]
        $Classification,

        [Parameter(Mandatory = $true)]
        [string]$IncidentIdentifier,

        [Parameter(Mandatory = $true)]
        [string]$NotificationGenerationStatus,

        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot
    )

    $aiInterpretation = $null
    if ($null -ne $Classification.PSObject.Properties["AIInterpretation"]) {
        $aiInterpretation = $Classification.AIInterpretation
    }
    $aiFailureAnalysis = $null
    if ($null -ne $Classification.PSObject.Properties["FailureAnalysis"]) {
        $aiFailureAnalysis = $Classification.FailureAnalysis
    }
    $failurePatternAnalysis = $null
    if (
        $null -ne $Classification.PSObject.Properties["FailurePatternAnalysis"]
    ) {
        $failurePatternAnalysis = $Classification.FailurePatternAnalysis
    }

    $incidentReport = New-IncidentReport `
        -IncidentIdentifier $IncidentIdentifier `
        -Classification $Classification `
        -NotificationGenerationStatus $NotificationGenerationStatus `
        -AIInterpretation $aiInterpretation `
        -AIFailureAnalysis $aiFailureAnalysis `
        -FailurePatternAnalysis $failurePatternAnalysis

    return Export-IncidentReport `
        -IncidentReport $incidentReport `
        -ProjectRoot $ProjectRoot
}


function Invoke-MonitoringCycle {

    param(
        [Parameter(Mandatory = $true)]
        $Inbox,

        $Namespace,

        [Parameter(Mandatory = $true)]
        $Configuration,

        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,

        [string]$ReevaluationFingerprint = "",

        [string]$ReevaluationReason = "",

        [datetimeoffset]$ReceivedSince = [datetimeoffset]::MinValue,

        [datetimeoffset]$ReceivedUntil = [datetimeoffset]::MaxValue,

        [ValidateRange(1, 2147483647)]
        [int]$Limit = 10,

        [datetime]$CycleTimestamp = (Get-Date),

        $AlertCache,

        $AIConfiguration,

        $PatternConfiguration,

        [switch]$ApplyFlagging
    )

    if ($null -eq $AlertCache) {
        $AlertCache = [System.Collections.Generic.Dictionary[string, object]]::new(
            [System.StringComparer]::Ordinal
        )
    }
    if (
        -not [string]::IsNullOrWhiteSpace($ReevaluationFingerprint) -and
        $ReevaluationFingerprint -notmatch "^[A-Fa-f0-9]{64}$"
    ) {
        throw [System.ArgumentException]::new(
            "The re-evaluation fingerprint must be an exact SHA-256 value."
        )
    }
    if (
        [string]::IsNullOrWhiteSpace($ReevaluationFingerprint) -and
        -not [string]::IsNullOrWhiteSpace($ReevaluationReason)
    ) {
        throw [System.ArgumentException]::new(
            "A re-evaluation reason requires an explicit fingerprint."
        )
    }
    if (
        -not [string]::IsNullOrWhiteSpace($ReevaluationFingerprint) -and
        [string]::IsNullOrWhiteSpace($ReevaluationReason)
    ) {
        throw [System.ArgumentException]::new(
            "An explicit reason is required for email re-evaluation."
        )
    }
    if ($ReceivedSince -gt $ReceivedUntil) {
        throw [System.ArgumentException]::new(
            "The monitoring ReceivedTime range is invalid."
        )
    }

    $summary = New-MonitoringCycleSummary -CycleTimestamp $CycleTimestamp
    $batchContext = New-OutlookEmailBatchContext -Inbox $Inbox
    $summary.ItemsDiscovered = [int]$batchContext.SnapshotCount
    $batchOffset = 0

    do {
        $emailBatch = Get-OutlookEmailBatch `
            -Context $batchContext `
            -Offset $batchOffset `
            -Limit $Limit `
            -MetadataOnly
        $summary.BatchesRead++
        $summary.EmailsRetrieved += @($emailBatch.Emails).Count
        $nonMailItemsProperty = $emailBatch.PSObject.Properties[
            "NonMailItemsSkipped"
        ]
        if ($null -ne $nonMailItemsProperty) {
            $summary.NonMailItemsSkipped += [int]$nonMailItemsProperty.Value
        }
        $metadataErrorsProperty = $emailBatch.PSObject.Properties[
            "MetadataErrors"
        ]
        if ($null -ne $metadataErrorsProperty) {
            foreach ($metadataError in @($metadataErrorsProperty.Value)) {
                if ($null -eq $metadataError) {
                    continue
                }
                $summary.ProcessingErrors++
                Write-Host (
                    "Outlook item metadata failed at snapshot position {0} ({1}); remaining items will continue." -f
                    $metadataError.ItemIndex,
                    $metadataError.ErrorType
                ) -ForegroundColor Red
            }
        }

        foreach ($email in @($emailBatch.Emails)) {

        $classification = $null
        $notificationIdentifier = $null
        $identifier = $null
        $incidentReportAttempted = $false
        $notificationGenerationStatus = "Unavailable"
        $isRequestedReevaluation = $false
        $previousClassification = "Not captured"
        $previousNotificationStatus = "Unavailable"

        try {
            if (
                $ReceivedSince -ne [datetimeoffset]::MinValue -or
                $ReceivedUntil -ne [datetimeoffset]::MaxValue
            ) {
                $receivedTime = $null
                try {
                    $receivedTime = ConvertTo-OutlookReceivedTimeOffset `
                        -Value $email.ReceivedTime
                }
                catch {
                    $summary.ProcessingErrors++
                    $summary.InvalidReceivedTimeSkipped++
                    Write-Host (
                        "Inbox item at the current batch position had an invalid ReceivedTime; it was not body-read."
                    ) -ForegroundColor Yellow
                    continue
                }
                if (
                    $receivedTime.ToUniversalTime() -lt
                        $ReceivedSince.ToUniversalTime() -or
                    $receivedTime.ToUniversalTime() -gt
                        $ReceivedUntil.ToUniversalTime()
                ) {
                    $summary.OutOfWindowSkipped++
                    continue
                }
            }

            if (-not [string]::IsNullOrWhiteSpace($ReevaluationFingerprint)) {
                $identifier = Get-EmailProcessingIdentifier -Email $email
                $actualFingerprint = Get-EmailIdentifierFingerprint `
                    -Identifier $identifier
                if ([string]::Equals(
                        $actualFingerprint,
                        $ReevaluationFingerprint,
                        [System.StringComparison]::OrdinalIgnoreCase
                    )) {
                    if (-not (Test-IsEmailProcessed `
                                -Email $email `
                                -ProjectRoot $ProjectRoot)) {
                        throw [System.InvalidOperationException]::new(
                            "Only a previously processed email can be re-evaluated."
                        )
                    }
                    $isRequestedReevaluation = $true
                    $priorEvaluation = Get-FailureEmailPreviousClassification `
                        -ProjectRoot $ProjectRoot `
                        -Fingerprint $actualFingerprint
                    $previousClassification = [string]$priorEvaluation.Classification
                    $previousNotificationStatus =
                        [string]$priorEvaluation.NotificationStatus
                }
            }

            if (
                -not $isRequestedReevaluation -and
                (Test-IsEmailProcessed `
                    -Email $email `
                    -ProjectRoot $ProjectRoot)
            ) {

                $summary.DuplicatesSkipped++
                continue
            }

            $rules = @(
                Get-ApplicableRules `
                    -SenderEmail $email.SenderEmailAddress `
                    -Configuration $Configuration
            )

            if ($rules.Count -eq 0) {
                $summary.UnconfiguredSkipped++
                continue
            }

            $source = $null
            if ($null -ne $Configuration.PSObject.Properties["Sources"]) {
                $source = Get-ApplicableMonitoringSource `
                    -SenderEmail $email.SenderEmailAddress `
                    -Configuration $Configuration
            }
            $email |
                Add-Member `
                    -MemberType NoteProperty `
                    -Name "SourceId" `
                    -Value $(if ($null -eq $source) { "" } else { [string]$source.id }) `
                    -Force
            $email |
                Add-Member `
                    -MemberType NoteProperty `
                    -Name "Application" `
                    -Value $(if ($null -eq $source) {
                        "General Monitoring"
                    }
                    elseif ([string]::IsNullOrWhiteSpace([string]$source.application)) {
                        [string]$source.name
                    }
                    else {
                        [string]$source.application
                    }) `
                    -Force
            $summary.Eligible++

            if ($null -ne $email.PSObject.Properties["OutlookItem"]) {
                $null = Get-OutlookEmailBody -Email $email
            }

            $extractedFields = Get-GeneralEmailExtractedFields `
                -Body ([string]$email.Body)
            $email |
                Add-Member `
                    -MemberType NoteProperty `
                    -Name "ExtractedFields" `
                    -Value $extractedFields `
                    -Force

            $email |
                Add-Member `
                    -MemberType NoteProperty `
                    -Name "ProcessedAt" `
                    -Value ([datetimeoffset]::Now) `
                    -Force

            $classification = Get-EmailClassification `
                -Email $email `
                -Rules $rules
            foreach ($fieldName in @(
                    "Application",
                    "Environment",
                    "JobName",
                    "FlowName",
                    "ErrorCode",
                    "HttpStatusCode",
                    "ErrorCodeCategory",
                    "ErrorCodeValidationStatus",
                    "ErrorMessage",
                    "ErrorDescription"
                )) {
                $value = [string]$extractedFields.PSObject.Properties[$fieldName].Value
                $classification |
                    Add-Member `
                        -MemberType NoteProperty `
                        -Name $fieldName `
                        -Value $value `
                        -Force
            }
            $classification |
                Add-Member `
                    -MemberType NoteProperty `
                    -Name "ErrorCategory" `
                    -Value (Get-GeneralEmailErrorCategory `
                        -ExtractedFields $extractedFields `
                        -ClassificationStatus $classification.Status) `
                    -Force
            $classification |
                Add-Member `
                    -MemberType NoteProperty `
                    -Name "ExtractedStatus" `
                    -Value ([string]$extractedFields.Status) `
                    -Force

            if ($isRequestedReevaluation) {
                $incidentIdentifier = Get-IncidentReference `
                    -IncidentIdentifier $identifier
                $reevaluationTimestamp = [datetimeoffset]::UtcNow
                $reevaluation = Write-FailureEmailReevaluation `
                    -Email $email `
                    -Classification $classification `
                    -Identifier $identifier `
                    -Fingerprint $ReevaluationFingerprint `
                    -IncidentReference $incidentIdentifier `
                    -PreviousClassification $previousClassification `
                    -Reason $ReevaluationReason `
                    -ProjectRoot $ProjectRoot `
                    -ReevaluationTimestamp $reevaluationTimestamp `
                    -NotificationStatus $previousNotificationStatus
                $summary.Reevaluations++
                $summary.ReevaluationFingerprint =
                    $ReevaluationFingerprint.ToUpperInvariant()
                $summary.ReevaluationPreviousClassification =
                    $previousClassification
                $summary.ReevaluationNewClassification =
                    [string]$classification.Status
                $summary.ReevaluationReason =
                    [string]$reevaluation.Event.Reason
                $summary.ReevaluationAuditPath =
                    [string]$reevaluation.Path
            }

            if (
                $classification.Status -eq "FAILURE" -and
                $null -ne $PatternConfiguration
            ) {
                try {
                    $identifier = Get-EmailProcessingIdentifier -Email $email
                    $currentIncidentReference = Get-IncidentReference `
                        -IncidentIdentifier $identifier
                    $failurePatternAnalysis = Get-FailurePatternAnalysis `
                        -Classification $classification `
                        -ProjectRoot $ProjectRoot `
                        -Configuration $PatternConfiguration `
                        -CurrentIncidentReference $currentIncidentReference `
                        -AsOf $CycleTimestamp
                    if ($PatternConfiguration.Enabled -eq $true) {
                        $summary.FailurePatternAnalyses++
                        if (
                            $failurePatternAnalysis.AnalysisStatus -eq "ANALYZED" -and
                            $null -ne $AIConfiguration -and
                            $AIConfiguration.Enabled -eq $true
                        ) {
                            try {
                                $failurePatternAnalysis.AIAdvisory =
                                    Get-AIFailurePatternAdvisory `
                                        -PatternAnalysis $failurePatternAnalysis `
                                        -AIConfiguration $AIConfiguration
                                if ($null -ne $failurePatternAnalysis.AIAdvisory) {
                                    $summary.FailurePatternAIAdvisories++
                                }
                            }
                            catch {
                                $summary.FailurePatternAIAdvisoryFailures++
                                $diagnostic = Get-SafeErrorDiagnostic `
                                    -Exception $_.Exception
                                Write-Host "Local AI pattern advisory unavailable: $diagnostic" `
                                    -ForegroundColor Yellow
                            }
                        }
                    }

                    $classification |
                        Add-Member `
                            -MemberType NoteProperty `
                            -Name "FailurePatternAnalysis" `
                            -Value $failurePatternAnalysis `
                            -Force
                }
                catch {
                    $summary.FailurePatternAnalysisFailures++
                    $diagnostic = Get-SafeErrorDiagnostic `
                        -Exception $_.Exception
                    Write-Host "Failure-pattern analysis unavailable: $diagnostic" `
                        -ForegroundColor Yellow
                }
            }

            $hasConflictingFinalStatuses = (
                @($classification.MatchedFinalSuccesses).Count -gt 0 -and
                @($classification.MatchedFinalFailures).Count -gt 0
            )
            if (
                $classification.Status -eq "UNKNOWN" -and
                $null -ne $AIConfiguration -and
                $AIConfiguration.Enabled -eq $true -and
                -not $hasConflictingFinalStatuses
            ) {
                try {
                    $aiInterpretation = Get-AIEmailInterpretation `
                        -Email $email `
                        -Configuration $AIConfiguration
                    $classification |
                        Add-Member `
                            -MemberType NoteProperty `
                            -Name "AIInterpretation" `
                            -Value $aiInterpretation `
                            -Force
                    $summary.AIAdvisories++
                }
                catch {
                    $summary.AIAnalysisFailures++
                    $diagnostic = Get-SafeErrorDiagnostic `
                        -Exception $_.Exception
                    Write-Host "Local AI advisory unavailable: $diagnostic" `
                        -ForegroundColor Yellow
                }
            }
            elseif (
                $classification.Status -eq "FAILURE" -and
                $null -ne $AIConfiguration -and
                $AIConfiguration.Enabled -eq $true
            ) {
                try {
                    $failureAnalysis = Get-AIFailureAnalysis `
                        -Email $email `
                        -Classification $classification `
                        -Configuration $AIConfiguration
                    $classification |
                        Add-Member `
                            -MemberType NoteProperty `
                            -Name "FailureAnalysis" `
                            -Value $failureAnalysis `
                            -Force
                    $summary.FailureAnalyses++
                }
                catch {
                    $summary.FailureAnalysisFailures++
                    $diagnostic = Get-SafeErrorDiagnostic `
                        -Exception $_.Exception
                    Write-Host "Local AI failure analysis unavailable: $diagnostic" `
                        -ForegroundColor Yellow
                }
            }

            switch ($classification.Status) {
                "SUCCESS" { $summary.Success++ }
                "FAILURE" { $summary.Failure++ }
                default { $summary.Unknown++ }
            }

            $alertGenerated = $false
            $flagPreview = $null

            if ($classification.Status -eq "FAILURE") {
                if ($isRequestedReevaluation) {
                    $notificationGenerationStatus = $previousNotificationStatus
                }
                else {
                    $identifier = Get-EmailProcessingIdentifier -Email $email
                    $notificationAttempt = Start-FailureNotification `
                        -Email $email `
                        -Classification $classification `
                        -ProjectRoot $ProjectRoot
                    $notificationIdentifier = $notificationAttempt.Identifier
                    $notificationGenerationStatus =
                        [string]$notificationAttempt.Status

                    if (
                        $notificationAttempt.Status -eq "Suppressed as duplicate"
                    ) {
                        $summary.NotificationsSuppressed++
                    }
                    elseif (
                        $notificationAttempt.Status -eq "Pending"
                    ) {
                        $alert = New-FailureAlert `
                            -Email $email `
                            -Classification $classification `
                            -JobName "CustomerSync" `
                            -ProjectRoot $ProjectRoot

                        if (-not $AlertCache.ContainsKey($identifier)) {
                            $AlertCache.Add($identifier, $alert)
                        }

                        $alertGenerated = $true
                    }
                }
                if (-not $isRequestedReevaluation) {
                    $flagPreview = Invoke-EmailFlagging `
                        -Email $email `
                        -Classification $classification `
                        -Namespace $Namespace `
                        -Apply:$ApplyFlagging

                    if ($flagPreview.Status -eq "PREVIEW") {
                        $summary.FlagPreviews++
                    }
                    elseif ($flagPreview.Status -eq "DUPLICATE_PREVIEW") {
                        $summary.DuplicateFlagPreviews++
                    }
                }
            }

            Write-MonitoringLog `
                -Email $email `
                -Classification $classification `
                -AlertGenerated $alertGenerated `
                -ProjectRoot $ProjectRoot |
                Out-Null

            if (
                $classification.Status -eq "FAILURE" -and
                $null -ne $notificationIdentifier -and
                $alertGenerated
            ) {
                Complete-FailureNotification `
                    -Identifier $notificationIdentifier `
                    -ProjectRoot $ProjectRoot
                $notificationGenerationStatus = "Generated"
                $summary.NotificationsGenerated++
            }

            if ($classification.Status -eq "FAILURE") {
                $incidentReportAttempted = $true
                try {
                    $incidentExport = Export-MonitoringIncidentReport `
                        -Classification $classification `
                        -IncidentIdentifier $identifier `
                        -NotificationGenerationStatus $notificationGenerationStatus `
                        -ProjectRoot $ProjectRoot
                    if ($incidentExport.Action -ne "Unchanged") {
                        $summary.IncidentReportsGenerated++
                    }
                }
                catch {
                    $summary.IncidentReportFailures++
                    $diagnostic = Get-SafeErrorDiagnostic `
                        -Exception $_.Exception
                    Write-Host "Incident report generation failed: $diagnostic" `
                        -ForegroundColor Red
                    throw
                }
            }

            if (
                $classification.Status -eq "FAILURE" -and
                -not $isRequestedReevaluation
            ) {
                $incidentId = Get-IncidentReference `
                    -IncidentIdentifier $identifier
                Add-FailureEmailRecord `
                    -Email $email `
                    -Classification $classification `
                    -NotificationStatus $notificationGenerationStatus `
                    -IncidentId $incidentId `
                    -ProjectRoot $ProjectRoot |
                    Out-Null
            }

            if (-not $isRequestedReevaluation) {
                Add-ProcessedEmail `
                    -Email $email `
                    -ProjectRoot $ProjectRoot |
                    Out-Null
            }

            $summary.Processed++
            if ($alertGenerated) {
                $summary.AlertsGenerated++
                $null = $AlertCache.Remove($identifier)
            }
        }
        catch [System.Management.Automation.PipelineStoppedException] {
            throw
        }
        catch {
            $summary.ProcessingErrors++
            if (
                $classification.Status -eq "FAILURE" -and
                -not [string]::IsNullOrWhiteSpace($notificationIdentifier) -and
                $notificationGenerationStatus -ne "Generated" -and
                $notificationGenerationStatus -ne "Suppressed as duplicate"
            ) {
                try {
                    Fail-FailureNotification `
                        -Identifier $notificationIdentifier `
                        -ProjectRoot $ProjectRoot
                    $notificationGenerationStatus = "Failed"
                    $summary.NotificationsFailed++
                }
                catch {
                    Write-MonitoringRuntimeWarning `
                        -Operation "Unable to update failure-notification history" `
                        -Exception $_.Exception
                }
            }
            if (
                $classification.Status -eq "FAILURE" -and
                -not $incidentReportAttempted
            ) {
                $incidentReportAttempted = $true
                try {
                    if ([string]::IsNullOrWhiteSpace($identifier)) {
                        $identifier = Get-EmailProcessingIdentifier -Email $email
                    }
                    $incidentExport = Export-MonitoringIncidentReport `
                        -Classification $classification `
                        -IncidentIdentifier $identifier `
                        -NotificationGenerationStatus $notificationGenerationStatus `
                        -ProjectRoot $ProjectRoot
                    if ($incidentExport.Action -ne "Unchanged") {
                        $summary.IncidentReportsGenerated++
                    }
                }
                catch {
                    $summary.IncidentReportFailures++
                    $diagnostic = Get-SafeErrorDiagnostic `
                        -Exception $_.Exception
                    Write-Host "Incident report generation failed: $diagnostic" `
                        -ForegroundColor Red
                }
            }
            $diagnostic = Get-SafeErrorDiagnostic -Exception $_.Exception
            Write-Host "Email processing failed: $diagnostic" `
                -ForegroundColor Red
        }
        }

        $batchOffset = [int]$emailBatch.NextOffset
    } while ($emailBatch.HasMore)

    return $summary
}


function Test-OutlookConnection {

    param(
        $Connection
    )

    if ($null -eq $Connection) {
        return $false
    }

    try {
        $inbox = $Connection.Inbox
        if ($null -eq $inbox) {
            return $false
        }

        $null = $inbox.StoreID
        return $true
    }
    catch {
        return $false
    }
}


function Write-MonitoringCycleSummary {

    param(
        [Parameter(Mandatory = $true)]
        $CycleSummary
    )

    Write-Host "`n========================================" -ForegroundColor Cyan
    Write-Host (
        " MONITORING CYCLE: {0}" -f
        $CycleSummary.CycleTimestamp.ToString("yyyy-MM-dd HH:mm:ss")
    ) -ForegroundColor Cyan
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host "Outlook items discovered: $($CycleSummary.ItemsDiscovered)"
    Write-Host "Batches read          : $($CycleSummary.BatchesRead)"
    Write-Host "Emails retrieved     : $($CycleSummary.EmailsRetrieved)"
    Write-Host "Emails eligible      : $($CycleSummary.Eligible)"
    Write-Host "Emails processed     : $($CycleSummary.Processed)"
    Write-Host "Non-Mail items skipped: $($CycleSummary.NonMailItemsSkipped)"
    Write-Host "Unconfigured skipped : $($CycleSummary.UnconfiguredSkipped)"
    Write-Host "Duplicates skipped   : $($CycleSummary.DuplicatesSkipped)"
    Write-Host "SUCCESS              : $($CycleSummary.Success)"
    Write-Host "FAILURE              : $($CycleSummary.Failure)"
    Write-Host "UNKNOWN              : $($CycleSummary.Unknown)"
    Write-Host "Alerts generated     : $($CycleSummary.AlertsGenerated)"
    Write-Host "Notifications generated : $($CycleSummary.NotificationsGenerated)"
    Write-Host "Notifications failed    : $($CycleSummary.NotificationsFailed)"
    Write-Host "Notifications suppressed: $($CycleSummary.NotificationsSuppressed)"
    Write-Host "AI advisories           : $($CycleSummary.AIAdvisories)"
    Write-Host "AI analysis failures    : $($CycleSummary.AIAnalysisFailures)"
    Write-Host "Failure analyses        : $($CycleSummary.FailureAnalyses)"
    Write-Host "Failure analysis errors : $($CycleSummary.FailureAnalysisFailures)"
    Write-Host "Failure pattern analyses: $($CycleSummary.FailurePatternAnalyses)"
    Write-Host "Failure pattern errors  : $($CycleSummary.FailurePatternAnalysisFailures)"
    Write-Host "Pattern AI advisories   : $($CycleSummary.FailurePatternAIAdvisories)"
    Write-Host "Pattern AI errors       : $($CycleSummary.FailurePatternAIAdvisoryFailures)"
    Write-Host "Incident reports generated: $($CycleSummary.IncidentReportsGenerated)"
    Write-Host "Incident report failures  : $($CycleSummary.IncidentReportFailures)"
    Write-Host "MuleSoft dashboard failures: $($CycleSummary.MuleSoftDashboardFailures)"
    Write-Host "MuleSoft dashboard refresh failures: $($CycleSummary.MuleSoftDashboardRefreshFailures)"
    Write-Host "Flag previews        : $($CycleSummary.FlagPreviews)"
    Write-Host "Duplicate previews   : $($CycleSummary.DuplicateFlagPreviews)"
    Write-Host "Processing errors    : $($CycleSummary.ProcessingErrors)"
    Write-Host "Cycle errors         : $($CycleSummary.CycleErrors)"
}


function Start-ContinuousMonitoring {

    param(
        $Connection,

        [Parameter(Mandatory = $true)]
        $Configuration,

        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,

        [ValidateRange(1, 2147483647)]
        [int]$Limit = 10,

        [ValidateRange(1, 2147483647)]
        [int]$PollIntervalSeconds = 60,

        [ValidateRange(0, 2147483647)]
        [int]$CycleLimit = 0,

        $AlertCache,

        $AIConfiguration,

        $PatternConfiguration,

        $MuleSoftEvaluationConfiguration,

        [switch]$ApplyFlagging,

        [scriptblock]$SummaryAction,

        [scriptblock]$SleepAction
    )

    if ($null -eq $SleepAction) {
        $SleepAction = {
            param($Seconds)
            Start-Sleep -Seconds $Seconds
        }
    }

    if ($null -eq $AlertCache) {
        $AlertCache = [System.Collections.Generic.Dictionary[string, object]]::new(
            [System.StringComparer]::Ordinal
        )
    }

    $cycleNumber = 0

    while ($CycleLimit -eq 0 -or $cycleNumber -lt $CycleLimit) {
        $cycleTimestamp = Get-Date
        $cycleSummary = New-MonitoringCycleSummary `
            -CycleTimestamp $cycleTimestamp

        try {
            if (-not (Test-OutlookConnection -Connection $Connection)) {
                Write-Host "Outlook connection unavailable; reconnecting." `
                    -ForegroundColor Yellow
                $Connection = Connect-Outlook
            }

            $cycleSummary = Invoke-MonitoringCycle `
                -Inbox $Connection.Inbox `
                -Namespace $Connection.Namespace `
                -Configuration $Configuration `
                -ProjectRoot $ProjectRoot `
                -Limit $Limit `
                -CycleTimestamp $cycleTimestamp `
                -AlertCache $AlertCache `
                -AIConfiguration $AIConfiguration `
                -PatternConfiguration $PatternConfiguration `
                -Apply:$ApplyFlagging
        }
        catch [System.Management.Automation.PipelineStoppedException] {
            throw
        }
        catch {
            $cycleSummary.CycleErrors++
            $Connection = $null
            $diagnostic = Get-SafeErrorDiagnostic -Exception $_.Exception
            try {
                Update-ApplicationHeartbeat `
                    -ProjectRoot $ProjectRoot `
                    -ProcessStatus "Recovering"
                Write-OperationalLog `
                    -ProjectRoot $ProjectRoot `
                    -Event "RecoverableCycleError" `
                    -Status "Recovering" `
                    -Detail $diagnostic
            }
            catch {
                Write-MonitoringRuntimeWarning `
                    -Operation "Unable to record recoverable cycle status" `
                    -Exception $_.Exception
            }
            Write-Host "Monitoring cycle failed: $diagnostic It will retry after the polling interval." `
                -ForegroundColor Red
        }

        if (
            $null -ne $MuleSoftEvaluationConfiguration -and
            $null -ne $Connection
        ) {
            try {
                $dashboardResult = Update-MuleSoftFailureDashboard `
                    -Inbox $Connection.Inbox `
                    -ProjectRoot $ProjectRoot `
                    -Configuration $MuleSoftEvaluationConfiguration
                $cycleSummary.MuleSoftDashboardFailures =
                    $dashboardResult.TotalFailures
            }
            catch {
                $cycleSummary.MuleSoftDashboardRefreshFailures++
                Write-MonitoringRuntimeWarning `
                    -Operation "Unable to refresh the MuleSoft failure dashboard" `
                    -Exception $_.Exception
            }
        }
        elseif ($null -ne $MuleSoftEvaluationConfiguration) {
            $cycleSummary.MuleSoftDashboardRefreshFailures++
            Write-Warning (
                "MuleSoft failure dashboard was not refreshed because Outlook was unavailable; the previous dashboard remains in place."
            )
        }

        Write-MonitoringCycleSummary -CycleSummary $cycleSummary
        try {
            if ($cycleSummary.CycleErrors -eq 0) {
                Update-ApplicationHeartbeat `
                    -ProjectRoot $ProjectRoot `
                    -ProcessStatus "Running" `
                    -LastSuccessfulPollingCycle $cycleTimestamp
            }
            Write-OperationalLog `
                -ProjectRoot $ProjectRoot `
                -Event "PollingCycleCompleted" `
                -Status $(if ($cycleSummary.CycleErrors -eq 0) { "Completed" } else { "Recovering" }) `
                -Detail "Cycle processed=$($cycleSummary.Processed); errors=$($cycleSummary.ProcessingErrors); cycleErrors=$($cycleSummary.CycleErrors)"
        }
        catch {
            Write-MonitoringRuntimeWarning `
                -Operation "Unable to update polling-cycle status" `
                -Exception $_.Exception
        }
        if ($null -ne $SummaryAction) {
            $null = & $SummaryAction $cycleSummary
        }
        $cycleNumber++

        if ($CycleLimit -gt 0 -and $cycleNumber -ge $CycleLimit) {
            break
        }

        & $SleepAction $PollIntervalSeconds
    }
}


function Start-OutlookEmailMonitor {

    param(
        [switch]$Continuous,
        [switch]$ApplyFlagging,
        [int]$PollIntervalSeconds = 60,
        [int]$Limit = 10
    )

    if ($ApplyFlagging) {
        throw [System.InvalidOperationException]::new(
            "The integrated monitoring workflow is read-only and does not permit -ApplyFlagging."
        )
    }

    Write-Host "`n========================================" -ForegroundColor Cyan
    Write-Host " OUTLOOK EMAIL MONITORING APPLICATION" -ForegroundColor Cyan
    Write-Host "========================================" -ForegroundColor Cyan

    . (Join-Path $ProjectRoot "src/outlook/outlookConnector.ps1")
    . (Join-Path $ProjectRoot "src/email/emailReader.ps1")
    . (Join-Path $ProjectRoot "src/engine/configurationLoader.ps1")
    . (Join-Path $ProjectRoot "src/engine/ruleEngine.ps1")
    . (Join-Path $ProjectRoot "src/engine/classifier.ps1")
    . (Join-Path $ProjectRoot "src/engine/deduplication.ps1")
    . (Join-Path $ProjectRoot "src/ai/ollamaInterpreter.ps1")
    . (Join-Path $ProjectRoot "src/ai/failureAnalysis.ps1")
    . (Join-Path $ProjectRoot "src/ai/failurePatternAnalysis.ps1")
    . (Join-Path $ProjectRoot "src/actions/notification.ps1")
    . (Join-Path $ProjectRoot "src/actions/flagEmail.ps1")
    . (Join-Path $ProjectRoot "src/logging/logger.ps1")
    . (Join-Path $ProjectRoot "src/runtime/execution.ps1")

    Write-Host "`nLoading monitoring configuration..." -ForegroundColor Yellow
    $configuration = Get-GeneralMonitoringConfiguration -ProjectRoot $ProjectRoot
    $muleSoftEvaluationConfiguration = Get-MuleSoftEmailConfiguration `
        -ConfigurationPath (Join-Path $ProjectRoot "config\muleSoftEmailEvaluation.json")
    $aiConfiguration = Get-AIConfiguration -ProjectRoot $ProjectRoot
    $patternConfiguration = Get-FailurePatternConfiguration `
        -ProjectRoot $ProjectRoot
    Get-FailureAlertTemplateConfiguration -ProjectRoot $ProjectRoot |
        Out-Null
    Get-ProcessedEmailState -ProjectRoot $ProjectRoot |
        Out-Null
    Write-Host "Configuration loaded successfully." -ForegroundColor Green
    if ($aiConfiguration.Enabled) {
        Write-Host "Local AI advisory enabled; all suggestions require human review." `
            -ForegroundColor Yellow
    }
    else {
        Write-Host "Local AI advisory disabled by configuration." `
            -ForegroundColor DarkGray
    }

    $executionLock = Acquire-ExecutionLock -ProjectRoot $ProjectRoot
    try {
        Update-ApplicationHeartbeat `
            -ProjectRoot $ProjectRoot `
            -ProcessStatus "Starting"
        Write-OperationalLog `
            -ProjectRoot $ProjectRoot `
            -Event "ApplicationStarted" `
            -Status "Starting" `
            -Detail $(if ($Continuous) { "Mode=Continuous" } else { "Mode=OneTime" })

    $alertCache = [System.Collections.Generic.Dictionary[string, object]]::new(
        [System.StringComparer]::Ordinal
    )

    if ($Continuous) {
        Write-Host (
            "Continuous monitoring enabled. Poll interval: {0}s; limit: {1}." -f
            $PollIntervalSeconds,
            $Limit
        ) -ForegroundColor Cyan

        $null = Start-ContinuousMonitoring `
            -Connection $null `
            -Configuration $configuration `
            -ProjectRoot $ProjectRoot `
            -Limit $Limit `
            -PollIntervalSeconds $PollIntervalSeconds `
            -AlertCache $alertCache `
            -AIConfiguration $aiConfiguration `
            -PatternConfiguration $patternConfiguration `
            -MuleSoftEvaluationConfiguration $muleSoftEvaluationConfiguration `
            -Apply:$ApplyFlagging

        Write-Host "`nContinuous monitoring stopped." -ForegroundColor Green
        return
    }

    Write-Host "`nConnecting to Outlook..." -ForegroundColor Yellow
    $connection = Connect-Outlook

    $cycleSummary = Invoke-MonitoringCycle `
        -Inbox $connection.Inbox `
        -Namespace $connection.Namespace `
        -Configuration $configuration `
        -ProjectRoot $ProjectRoot `
        -Limit $Limit `
        -AlertCache $alertCache `
        -AIConfiguration $aiConfiguration `
        -PatternConfiguration $patternConfiguration `
        -Apply:$ApplyFlagging

    try {
        $dashboardResult = Update-MuleSoftFailureDashboard `
            -Inbox $connection.Inbox `
            -ProjectRoot $ProjectRoot `
            -Configuration $muleSoftEvaluationConfiguration
        $cycleSummary.MuleSoftDashboardFailures =
            $dashboardResult.TotalFailures
    }
    catch {
        $cycleSummary.MuleSoftDashboardRefreshFailures++
        Write-MonitoringRuntimeWarning `
            -Operation "Unable to refresh the MuleSoft failure dashboard" `
            -Exception $_.Exception
    }

    Write-MonitoringCycleSummary -CycleSummary $cycleSummary
    try {
        Update-ApplicationHeartbeat `
            -ProjectRoot $ProjectRoot `
            -ProcessStatus "Stopped" `
            -LastSuccessfulPollingCycle (Get-Date)
        Write-OperationalLog `
            -ProjectRoot $ProjectRoot `
            -Event "PollingCycleCompleted" `
            -Status "Completed" `
            -Detail "One-time polling cycle completed"
    }
    catch {
        Write-MonitoringRuntimeWarning `
            -Operation "Unable to record completed polling-cycle status" `
            -Exception $_.Exception
    }
    Write-Host "`nMonitoring execution completed." -ForegroundColor Green
    }
    catch [System.Management.Automation.PipelineStoppedException] {
        throw
    }
    finally {
        try {
            Update-ApplicationHeartbeat `
                -ProjectRoot $ProjectRoot `
                -ProcessStatus "Stopped"
            Write-OperationalLog `
                -ProjectRoot $ProjectRoot `
                -Event "ApplicationStopped" `
                -Status "Stopped" `
                -Detail "Monitoring shutdown completed"
        }
        catch {
            Write-MonitoringRuntimeWarning `
                -Operation "Unable to record monitoring shutdown status" `
                -Exception $_.Exception
        }
        Release-ExecutionLock -ProjectRoot $ProjectRoot
    }
}


if ($MyInvocation.InvocationName -ne ".") {
    try {
        Start-OutlookEmailMonitor `
            -Continuous:$Continuous `
            -ApplyFlagging:$ApplyFlagging `
            -PollIntervalSeconds $PollIntervalSeconds `
            -Limit $Limit
    }
    catch [System.Management.Automation.PipelineStoppedException] {
        throw
    }
    catch {
        Write-MonitoringRuntimeWarning `
            -Operation "Unable to record monitoring shutdown status" `
            -Exception $_.Exception
        $diagnostic = Get-SafeErrorDiagnostic -Exception $_.Exception
        Write-Host "Monitoring application failed: $diagnostic" `
            -ForegroundColor Red
        throw "Monitoring application failed: $diagnostic"
    }
}
