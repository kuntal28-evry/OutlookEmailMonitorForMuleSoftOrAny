$ErrorActionPreference = "Stop"
$projectRoot = Split-Path -Parent $PSScriptRoot
. (Join-Path $projectRoot "src\reporting\muleSoftFailureDashboard.ps1")

$script:passed = 0
$script:mockEmails = @()
$script:mockReadErrors = 0

function Assert-MuleSoftFailureDashboardTest {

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


function Get-OutlookRecentMuleSoftEmails {

    param(
        $Inbox,
        [datetimeoffset]$Since,
        [datetimeoffset]$Until,
        $Configuration
    )

    $selected = @(
        foreach ($email in $script:mockEmails) {
            $received = [datetimeoffset]$email.ReceivedTime
            if ($received -ge $Since -and $received -le $Until) {
                $email
            }
        }
    )
    return [PSCustomObject]@{
        Emails = $selected
        ReadErrors = $script:mockReadErrors
        InboxItemCount = $script:mockEmails.Count
    }
}


function Invoke-MuleSoftEmailEvaluation {

    param(
        $Email,
        [string]$ConfigurationPath
    )

    $match = [regex]::Match([string]$Email.Body, "Error Code:\s*(\d{3})")
    $errorCode = if ($match.Success) { $match.Groups[1].Value } else { $null }
    $classification = if ($errorCode -in @("400", "500")) {
        "FAILURE"
    }
    else {
        "UNKNOWN"
    }
    return [PSCustomObject]@{
        EmailType = "MULESOFT_APPLICATION_ALERT"
        Application = "synthetic-app"
        CorrelationId = "corr-" + [string]$Email.EntryID
        Classification = $classification
        ExtractedFields = [PSCustomObject]@{
            ErrorCode = $errorCode
            ErrorMessage = 'Synthetic failure <script>alert("x")</script> & detail'
        }
    }
}


function New-SyntheticDashboardEmail {

    param(
        [Parameter(Mandatory = $true)]
        [string]$EntryId,

        [Parameter(Mandatory = $true)]
        [datetimeoffset]$ReceivedTime,

        [string]$InternetMessageId = ""
    )

    if ([string]::IsNullOrWhiteSpace($InternetMessageId)) {
        $InternetMessageId = "<$EntryId@example.test>"
    }

    return [PSCustomObject]@{
        EntryID = $EntryId
        StoreID = "synthetic-store"
        InternetMessageId = $InternetMessageId
        Subject = "MuleSoft Application Alert <synthetic> & test $EntryId"
        ReceivedTime = $ReceivedTime
        Body = "Error Code: 500`nBODY_SENTINEL_DO_NOT_RENDER"
    }
}


$tempRoot = Join-Path `
    ([System.IO.Path]::GetTempPath()) `
    ("MuleSoftFailureDashboardTest-" + [guid]::NewGuid().ToString("N"))
$fixedNow = [datetimeoffset]::Parse(
    "2026-12-12T15:00:00+05:30",
    [System.Globalization.CultureInfo]::InvariantCulture
)
$cutoff = $fixedNow.AddDays(-7)

try {
    New-Item -ItemType Directory -Path $tempRoot -Force | Out-Null
    $script:mockEmails = @(
        for ($index = 0; $index -lt 12; $index++) {
            $received = if ($index -eq 0) {
                $cutoff
            }
            else {
                $fixedNow.AddHours(-$index)
            }
            New-SyntheticDashboardEmail `
                -EntryId ("entry-{0:D2}" -f $index) `
                -ReceivedTime $received
        }
        New-SyntheticDashboardEmail `
            -EntryId "expired-entry" `
            -ReceivedTime $cutoff.AddSeconds(-1)
    )

    $configuration = [PSCustomObject]@{}
    $firstUpdate = Update-MuleSoftFailureDashboard `
        -Inbox ([PSCustomObject]@{}) `
        -ProjectRoot $tempRoot `
        -Configuration $configuration `
        -Now $fixedNow
    Assert-MuleSoftFailureDashboardTest `
        -Condition ($firstUpdate.TotalFailures -eq 12) `
        -Name "Rolling window includes the exact 7-day boundary and has no 10-email cap"
    Assert-MuleSoftFailureDashboardTest `
        -Condition ($firstUpdate.PendingReviews -eq 12) `
        -Name "New failures start pending review"

    $view = Get-MuleSoftFailureDashboardView `
        -ProjectRoot $tempRoot `
        -Now $fixedNow
    $first = @(
        $view.State.Records | Where-Object Fingerprint -eq (
            Get-EmailIdentifierFingerprint -Identifier (
                Get-EmailProcessingIdentifier -Email $script:mockEmails[0]
            )
        )
    ) | Select-Object -First 1
    Assert-MuleSoftFailureDashboardTest `
        -Condition ($null -ne $first -and $first.OriginalReceivedTime.EndsWith("+05:30")) `
        -Name "Original received-time offset is retained in state"

    $html = [System.IO.File]::ReadAllText($view.ReportPath)
    Assert-MuleSoftFailureDashboardTest `
        -Condition (
            $html.Contains("12</div><div class=""label"">Total failures") -and
            $html.Contains("Mark as Reviewed") -and
            -not $html.Contains("BODY_SENTINEL_DO_NOT_RENDER") -and
            $html.Contains("&lt;script&gt;")
        ) `
        -Name "HTML totals, action, escaping, and body exclusion are correct"

    $missingReviewerRejected = $false
    try {
        Set-MuleSoftFailureReviewed `
            -ProjectRoot $tempRoot `
            -Fingerprint $first.Fingerprint `
            -ActionToken $view.State.ActionToken `
            -ReviewerName "" `
            -Now $fixedNow
    }
    catch [System.ArgumentException] {
        $missingReviewerRejected = $true
    }
    Assert-MuleSoftFailureDashboardTest `
        -Condition $missingReviewerRejected `
        -Name "First review requires a reviewer name"

    $reviewedAt = $fixedNow
    $reviewResult = Set-MuleSoftFailureReviewed `
        -ProjectRoot $tempRoot `
        -Fingerprint $first.Fingerprint `
        -ActionToken $view.State.ActionToken `
        -ReviewerName "Reviewer O'Neil & Co" `
        -Now $reviewedAt
    Assert-MuleSoftFailureDashboardTest `
        -Condition (
            $reviewResult.Changed -and
            $reviewResult.ReviewedAt.EndsWith("+05:30") -and
            $reviewResult.ReviewerName -eq "Reviewer O'Neil & Co"
        ) `
        -Name "Review stores reviewer name and timestamp with offset"

    $duplicateReview = Set-MuleSoftFailureReviewed `
        -ProjectRoot $tempRoot `
        -Fingerprint $first.Fingerprint `
        -ActionToken $view.State.ActionToken `
        -ReviewerName "Different Reviewer" `
        -Now $reviewedAt
    Assert-MuleSoftFailureDashboardTest `
        -Condition (
            -not $duplicateReview.Changed -and
            $duplicateReview.ReviewedAt -eq $reviewResult.ReviewedAt
        ) `
        -Name "Repeated review does not replace existing review metadata"

    $script:mockEmails = @($script:mockEmails[0], $script:mockEmails[0]) + @(
        New-SyntheticDashboardEmail `
            -EntryId "second-failure" `
            -ReceivedTime $fixedNow.AddMinutes(-2)
    )
    $secondUpdate = Update-MuleSoftFailureDashboard `
        -Inbox ([PSCustomObject]@{}) `
        -ProjectRoot $tempRoot `
        -Configuration $configuration `
        -Now $fixedNow
    $persistedView = Get-MuleSoftFailureDashboardView `
        -ProjectRoot $tempRoot `
        -Now $fixedNow
    $firstFingerprint = $first.Fingerprint
    $persistedFirst = @(
        $persistedView.State.Records |
            Where-Object Fingerprint -eq $firstFingerprint
    ) | Select-Object -First 1
    $secondFingerprint = Get-EmailIdentifierFingerprint -Identifier (
        Get-EmailProcessingIdentifier -Email $script:mockEmails[2]
    )
    $secondRecord = @(
        $persistedView.State.Records |
            Where-Object Fingerprint -eq $secondFingerprint
    ) | Select-Object -First 1
    Assert-MuleSoftFailureDashboardTest `
        -Condition (
            $secondUpdate.TotalFailures -eq 2 -and
            @($persistedView.State.Records).Count -eq 13 -and
            $persistedFirst.ReviewStatus -eq "Reviewed" -and
            $null -ne $secondRecord -and
            $secondRecord.ReviewStatus -eq "Pending"
        ) `
        -Name "Rescan deduplicates fingerprints and preserves independent review state"

    $expiredUpdate = Update-MuleSoftFailureDashboard `
        -Inbox ([PSCustomObject]@{}) `
        -ProjectRoot $tempRoot `
        -Configuration $configuration `
        -Now $fixedNow.AddDays(1)
    $expiredView = Get-MuleSoftFailureDashboardView `
        -ProjectRoot $tempRoot `
        -Now $fixedNow.AddDays(1)
    $historicalFirst = @(
        $expiredView.State.Records |
            Where-Object Fingerprint -eq $firstFingerprint
    ) | Select-Object -First 1
    Assert-MuleSoftFailureDashboardTest `
        -Condition (
            $expiredUpdate.TotalFailures -eq 1 -and
            @($expiredView.Rows | Where-Object Fingerprint -eq $firstFingerprint).Count -eq 0 -and
            $null -ne $historicalFirst -and
            $historicalFirst.ReviewStatus -eq "Reviewed" -and
            -not $historicalFirst.Active
        ) `
        -Name "Expired failures leave the active dashboard but remain in review history"

    . (Join-Path $projectRoot "src\reporting\muleSoftFailureDashboard.ps1")
    $restartedView = Get-MuleSoftFailureDashboardView `
        -ProjectRoot $tempRoot `
        -Now $fixedNow
    $restartedFirst = @(
        $restartedView.State.Records |
            Where-Object Fingerprint -eq $firstFingerprint
    ) | Select-Object -First 1
    Assert-MuleSoftFailureDashboardTest `
        -Condition (
            $restartedFirst.ReviewStatus -eq "Reviewed" -and
            $restartedFirst.ReviewerName -eq "Reviewer O'Neil & Co" -and
            $restartedFirst.ReviewedAt -eq $reviewResult.ReviewedAt
        ) `
        -Name "Review status survives a module/process-style reload"

    $invalidRoot = Join-Path $tempRoot "invalid-state"
    $invalidStateDirectory = Join-Path $invalidRoot "state"
    New-Item -ItemType Directory -Path $invalidStateDirectory -Force |
        Out-Null
    $invalidStatePath = Join-Path `
        $invalidStateDirectory `
        "muleSoftFailureDashboardState.json"
    [System.IO.File]::WriteAllText($invalidStatePath, '{"SchemaVersion":1}')
    $invalidStateHashBefore = (Get-FileHash `
            -LiteralPath $invalidStatePath `
            -Algorithm SHA256).Hash
    $invalidStateRejected = $false
    try {
        Get-MuleSoftFailureDashboardView -ProjectRoot $invalidRoot | Out-Null
    }
    catch [System.IO.InvalidDataException] {
        $invalidStateRejected = $true
    }
    $invalidStateHashAfter = (Get-FileHash `
            -LiteralPath $invalidStatePath `
            -Algorithm SHA256).Hash
    Assert-MuleSoftFailureDashboardTest `
        -Condition (
            $invalidStateRejected -and
            $invalidStateHashBefore -eq $invalidStateHashAfter
        ) `
        -Name "Malformed existing state is rejected without being overwritten"

    $tamperedTokenRejected = $false
    try {
        Set-MuleSoftFailureReviewed `
            -ProjectRoot $tempRoot `
            -Fingerprint $secondFingerprint `
            -ActionToken ("0" * 64) `
            -ReviewerName "Reviewer" `
            -Now $fixedNow
    }
    catch [System.UnauthorizedAccessException] {
        $tamperedTokenRejected = $true
    }
    Assert-MuleSoftFailureDashboardTest `
        -Condition $tamperedTokenRejected `
        -Name "Invalid review-action token is rejected"

    . (Join-Path $projectRoot "src\main.ps1")
    $flaggingGuardRejected = $false
    try {
        Start-OutlookEmailMonitor -ApplyFlagging
    }
    catch [System.InvalidOperationException] {
        $flaggingGuardRejected = (
            $_.Exception.Message -like "*does not permit -ApplyFlagging*"
        )
    }
    Assert-MuleSoftFailureDashboardTest `
        -Condition $flaggingGuardRejected `
        -Name "Integrated monitoring rejects Outlook flagging before connecting"

    Write-Host ("MuleSoft failure dashboard tests: {0}/{1} passed." -f
        $script:passed,
        13)
}
finally {
    if (Test-Path -LiteralPath $tempRoot -PathType Container) {
        Remove-Item -LiteralPath $tempRoot -Recurse -Force
    }
}
