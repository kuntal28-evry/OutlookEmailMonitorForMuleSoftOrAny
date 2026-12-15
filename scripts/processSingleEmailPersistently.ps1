[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [ValidatePattern("^[A-Fa-f0-9]{64}$")]
    [string]$TargetIdentifierSha256,

    [switch]$Reevaluate,

    [string]$ReevaluationReason = ""
)

$ErrorActionPreference = "Stop"
$projectRoot = [System.IO.Path]::GetFullPath(
    (Split-Path -Parent $PSScriptRoot)
)
$persistentTargetIdentifierSha256 = $TargetIdentifierSha256

if (
    [System.Threading.Thread]::CurrentThread.ApartmentState -ne
    [System.Threading.ApartmentState]::STA
) {
    throw [System.InvalidOperationException]::new(
        "Run persistent Outlook processing from a Windows PowerShell STA session."
    )
}

. (Join-Path $projectRoot "scripts\runSingleEmailValidation.ps1")
. (Join-Path $projectRoot "src\engine\persistentSingleEmail.ps1")

$configuration = Get-GeneralMonitoringConfiguration -ProjectRoot $projectRoot
$aiConfiguration = Get-AIConfiguration -ProjectRoot $projectRoot
$patternConfiguration = Get-FailurePatternConfiguration -ProjectRoot $projectRoot
Get-FailureEmailTrackingConfiguration -ProjectRoot $projectRoot | Out-Null
Get-FailureAlertTemplateConfiguration -ProjectRoot $projectRoot | Out-Null

$connection = Connect-PersistentRunningOutlook
$result = Invoke-PersistentSingleEmailProcessing `
    -Outlook $connection.Outlook `
    -Namespace $connection.Namespace `
    -Inbox $connection.Inbox `
    -TargetIdentifierSha256 $persistentTargetIdentifierSha256 `
    -ProjectRoot $projectRoot `
    -Configuration $configuration `
    -AIConfiguration $aiConfiguration `
    -PatternConfiguration $patternConfiguration `
    -Reevaluate:$Reevaluate `
    -ReevaluationReason $ReevaluationReason

[PSCustomObject]@{
    Status = $result.Status
    TargetIdentifierSha256 = $result.TargetIdentifierSha256
    Reevaluated = $result.Reevaluated
    PreviousClassification = $result.PreviousClassification
    NewClassification = $result.NewClassification
    ReevaluationReason = $result.ReevaluationReason
    ReevaluationAuditPath = $result.ReevaluationAuditPath
    GeneralFailureHtmlReportPath = $result.GeneralFailureHtmlReportPath
    ItemsDiscovered = $result.CycleSummary.ItemsDiscovered
    BatchesRead = $result.CycleSummary.BatchesRead
    EmailsRetrieved = $result.CycleSummary.EmailsRetrieved
    Eligible = $result.CycleSummary.Eligible
    Processed = $result.CycleSummary.Processed
    NonMailItemsSkipped = $result.CycleSummary.NonMailItemsSkipped
    DuplicatesSkipped = $result.CycleSummary.DuplicatesSkipped
    UnconfiguredSkipped = $result.CycleSummary.UnconfiguredSkipped
    Success = $result.CycleSummary.Success
    Failure = $result.CycleSummary.Failure
    Unknown = $result.CycleSummary.Unknown
    ProcessingErrors = $result.CycleSummary.ProcessingErrors
    IncidentReportFailures = $result.CycleSummary.IncidentReportFailures
} | Format-List
