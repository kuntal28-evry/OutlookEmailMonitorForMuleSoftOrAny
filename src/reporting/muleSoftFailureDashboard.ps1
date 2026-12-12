$script:MuleSoftFailureDashboardProjectRoot = Split-Path -Parent (
    Split-Path -Parent $PSScriptRoot
)

. (Join-Path $script:MuleSoftFailureDashboardProjectRoot "src\engine\deduplication.ps1")
. (Join-Path $script:MuleSoftFailureDashboardProjectRoot "src\email\emailReader.ps1")
. (Join-Path $script:MuleSoftFailureDashboardProjectRoot "src\email\muleSoftEmailEvaluator.ps1")
. (Join-Path $script:MuleSoftFailureDashboardProjectRoot "src\reporting\incidentReporting.ps1")


function Get-MuleSoftFailureDashboardStatePath {

    param(
        [string]$ProjectRoot = $script:MuleSoftFailureDashboardProjectRoot
    )

    $resolvedRoot = [System.IO.Path]::GetFullPath($ProjectRoot)
    return Join-Path $resolvedRoot "state\muleSoftFailureDashboardState.json"
}


function Get-MuleSoftFailureDashboardMutexName {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot
    )

    $resolvedRoot = [System.IO.Path]::GetFullPath($ProjectRoot).ToLowerInvariant()
    $sha256 = [System.Security.Cryptography.SHA256]::Create()
    try {
        $bytes = [System.Text.Encoding]::UTF8.GetBytes($resolvedRoot)
        $hash = ([System.BitConverter]::ToString(
            $sha256.ComputeHash($bytes)
        )).Replace("-", "")
        return "Local\OutlookEmailMonitor-MuleSoftFailureDashboard-" +
            $hash.Substring(0, 32)
    }
    finally {
        $sha256.Dispose()
    }
}


function Enter-MuleSoftFailureDashboardStateLock {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot
    )

    $mutex = [System.Threading.Mutex]::new(
        $false,
        (Get-MuleSoftFailureDashboardMutexName -ProjectRoot $ProjectRoot)
    )
    try {
        $acquired = $false
        try {
            $acquired = $mutex.WaitOne([System.TimeSpan]::FromSeconds(15))
        }
        catch [System.Threading.AbandonedMutexException] {
            $acquired = $true
        }
        if (-not $acquired) {
            throw [System.TimeoutException]::new(
                "The MuleSoft dashboard state is busy; retry the operation."
            )
        }
    }
    catch {
        $mutex.Dispose()
        throw
    }

    return $mutex
}


function Exit-MuleSoftFailureDashboardStateLock {

    param(
        [Parameter(Mandatory = $true)]
        [System.Threading.Mutex]$Mutex
    )

    try {
        $Mutex.ReleaseMutex()
    }
    finally {
        $Mutex.Dispose()
    }
}


function New-MuleSoftFailureDashboardActionToken {

    $bytes = New-Object byte[] 32
    $generator = [System.Security.Cryptography.RandomNumberGenerator]::Create()
    try {
        $generator.GetBytes($bytes)
        return ([System.BitConverter]::ToString($bytes)).Replace("-", "")
    }
    finally {
        $generator.Dispose()
    }
}


function Test-MuleSoftDashboardTimestamp {

    param(
        [AllowNull()]
        [string]$Value
    )

    if (
        [string]::IsNullOrWhiteSpace($Value) -or
        $Value -notmatch "(?:Z|[+-]\d{2}:\d{2})$"
    ) {
        return $false
    }

    $parsed = [datetimeoffset]::MinValue
    return [datetimeoffset]::TryParse(
        $Value,
        [System.Globalization.CultureInfo]::InvariantCulture,
        [System.Globalization.DateTimeStyles]::None,
        [ref]$parsed
    )
}


function Test-MuleSoftDashboardActionToken {

    param(
        [AllowEmptyString()]
        [string]$Expected,

        [AllowEmptyString()]
        [string]$Actual
    )

    if ($Expected.Length -ne $Actual.Length) {
        return $false
    }

    $difference = 0
    for ($index = 0; $index -lt $Expected.Length; $index++) {
        $difference = $difference -bor (
            [int][char]$Expected[$index] -bxor [int][char]$Actual[$index]
        )
    }
    return ($difference -eq 0)
}


function New-MuleSoftFailureDashboardState {

    return [PSCustomObject]@{
        SchemaVersion = 1
        ConfiguredReviewerName = ""
        ActionToken = New-MuleSoftFailureDashboardActionToken
        LastScanAt = $null
        Records = @()
    }
}


function Read-MuleSoftFailureDashboardState {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot
    )

    $statePath = Get-MuleSoftFailureDashboardStatePath `
        -ProjectRoot $ProjectRoot
    if (-not (Test-Path -LiteralPath $statePath -PathType Leaf)) {
        return New-MuleSoftFailureDashboardState
    }

    try {
        $state = Get-Content `
            -LiteralPath $statePath `
            -Raw `
            -ErrorAction Stop |
            ConvertFrom-Json -ErrorAction Stop
    }
    catch {
        throw [System.IO.InvalidDataException]::new(
            "MuleSoft dashboard state is unreadable or invalid; it was not changed."
        )
    }

    if (
        $null -eq $state -or
        $state.SchemaVersion -ne 1 -or
        $state.Records -isnot [array] -or
        [string]$state.ActionToken -notmatch "^[A-Fa-f0-9]{64}$" -or
        $null -eq $state.PSObject.Properties["ConfiguredReviewerName"]
    ) {
        throw [System.IO.InvalidDataException]::new(
            "MuleSoft dashboard state has an unsupported structure; it was not changed."
        )
    }

    if (
        $null -ne $state.LastScanAt -and
        -not (Test-MuleSoftDashboardTimestamp -Value ([string]$state.LastScanAt))
    ) {
        throw [System.IO.InvalidDataException]::new(
            "MuleSoft dashboard state has an invalid scan timestamp; it was not changed."
        )
    }

    $seenFingerprints = [System.Collections.Generic.HashSet[string]]::new(
        [System.StringComparer]::Ordinal
    )
    foreach ($record in @($state.Records)) {
        if (
            $null -eq $record -or
            [string]$record.Fingerprint -notmatch "^[A-Fa-f0-9]{64}$" -or
            -not $seenFingerprints.Add([string]$record.Fingerprint) -or
            $record.Classification -cne "FAILURE" -or
            $record.ReviewStatus -notin @("Pending", "Reviewed") -or
            $record.Active -isnot [bool] -or
            -not (Test-MuleSoftDashboardTimestamp `
                    -Value ([string]$record.OriginalReceivedTime))
        ) {
            throw [System.IO.InvalidDataException]::new(
                "MuleSoft dashboard state contains an invalid or duplicate failure record; it was not changed."
            )
        }

        if ($record.ReviewStatus -eq "Reviewed") {
            if (
                [string]::IsNullOrWhiteSpace([string]$record.ReviewerName) -or
                -not (Test-MuleSoftDashboardTimestamp `
                        -Value ([string]$record.ReviewedAt))
            ) {
                throw [System.IO.InvalidDataException]::new(
                    "MuleSoft dashboard state contains incomplete review metadata; it was not changed."
                )
            }
        }
        elseif (
            -not [string]::IsNullOrWhiteSpace([string]$record.ReviewerName) -or
            $null -ne $record.ReviewedAt
        ) {
            throw [System.IO.InvalidDataException]::new(
                "Pending MuleSoft dashboard records cannot contain review metadata."
            )
        }
    }

    return $state
}


function Write-MuleSoftFailureDashboardState {

    param(
        [Parameter(Mandatory = $true)]
        $State,

        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot
    )

    $statePath = Get-MuleSoftFailureDashboardStatePath `
        -ProjectRoot $ProjectRoot
    $stateDirectory = Split-Path -Parent $statePath
    if (-not (Test-Path -LiteralPath $stateDirectory -PathType Container)) {
        New-Item -ItemType Directory -Path $stateDirectory -Force |
            Out-Null
    }

    $temporaryPath = $statePath + "." + [guid]::NewGuid().ToString("N") + ".tmp"
    $json = ConvertTo-Json -InputObject $State -Depth 10
    try {
        [System.IO.File]::WriteAllText(
            $temporaryPath,
            $json,
            [System.Text.UTF8Encoding]::new($false)
        )
        Move-MuleSoftFailureDashboardFileAtomically `
            -TemporaryPath $temporaryPath `
            -DestinationPath $statePath
    }
    catch {
        if (Test-Path -LiteralPath $temporaryPath -PathType Leaf) {
            try {
                Remove-Item -LiteralPath $temporaryPath -Force -ErrorAction Stop
            }
            catch {
                Write-Warning "Temporary MuleSoft dashboard state could not be removed."
            }
        }
        throw [System.IO.IOException]::new(
            "Unable to atomically persist MuleSoft dashboard state.",
            $_.Exception
        )
    }
}


function Move-MuleSoftFailureDashboardFileAtomically {

    param(
        [Parameter(Mandatory = $true)]
        [string]$TemporaryPath,

        [Parameter(Mandatory = $true)]
        [string]$DestinationPath
    )

    if (-not (Test-Path -LiteralPath $DestinationPath -PathType Leaf)) {
        [System.IO.File]::Move($TemporaryPath, $DestinationPath)
        return
    }

    $backupPath = $DestinationPath + "." + [guid]::NewGuid().ToString("N") + ".bak"
    [System.IO.File]::Replace(
        $TemporaryPath,
        $DestinationPath,
        $backupPath
    )
    if (Test-Path -LiteralPath $backupPath -PathType Leaf) {
        try {
            Remove-Item -LiteralPath $backupPath -Force -ErrorAction Stop
        }
        catch {
            Write-Warning "Dashboard update succeeded, but its temporary backup could not be removed."
        }
    }
}


function ConvertTo-MuleSoftDashboardSafeText {

    param(
        [AllowNull()]
        [string]$Text,

        [int]$MaximumLength = 1000
    )

    if ([string]::IsNullOrWhiteSpace($Text)) {
        return ""
    }

    $safeText = ConvertTo-IncidentSafeText -Text $Text
    $safeText = [regex]::Replace($safeText, "\s+", " ").Trim()
    if ($safeText.Length -gt $MaximumLength) {
        $safeText = $safeText.Substring(0, $MaximumLength)
    }
    return $safeText
}


function ConvertTo-MuleSoftDashboardHtmlText {

    param(
        [AllowNull()]
        [string]$Text
    )

    if ($null -eq $Text) {
        return ""
    }
    return [System.Net.WebUtility]::HtmlEncode($Text)
}


function Get-MuleSoftFailureDashboardRows {

    param(
        [Parameter(Mandatory = $true)]
        $State,

        [Parameter(Mandatory = $true)]
        [datetimeoffset]$Now
    )

    $cutoff = $Now.AddDays(-7)
    return @(
        foreach ($record in @($State.Records)) {
            if (-not $record.Active) {
                continue
            }
            $received = [datetimeoffset]::Parse(
                [string]$record.OriginalReceivedTime,
                [System.Globalization.CultureInfo]::InvariantCulture,
                [System.Globalization.DateTimeStyles]::None
            )
            if ($received -ge $cutoff -and $received -le $Now) {
                $record
            }
        }
    ) | Sort-Object {
        [datetimeoffset]::Parse(
            [string]$_.OriginalReceivedTime,
            [System.Globalization.CultureInfo]::InvariantCulture,
            [System.Globalization.DateTimeStyles]::None
        ).UtcDateTime.Ticks
    } -Descending
}


function New-MuleSoftFailureDashboardHtml {

    param(
        [Parameter(Mandatory = $true)]
        $State,

        [Parameter(Mandatory = $true)]
        [datetimeoffset]$Now
    )

    $rows = @(Get-MuleSoftFailureDashboardRows -State $State -Now $Now)
    $pendingCount = @(
        $rows | Where-Object ReviewStatus -eq "Pending"
    ).Count
    $reviewedCount = @(
        $rows | Where-Object ReviewStatus -eq "Reviewed"
    ).Count
    $reviewerName = ConvertTo-MuleSoftDashboardHtmlText `
        -Text ([string]$State.ConfiguredReviewerName)
    $actionToken = [string]$State.ActionToken
    $generatedAt = ConvertTo-MuleSoftDashboardHtmlText `
        -Text $Now.ToString("o")
    $tableRows = [System.Text.StringBuilder]::new()

    foreach ($record in $rows) {
        $received = [datetimeoffset]::Parse(
            [string]$record.OriginalReceivedTime,
            [System.Globalization.CultureInfo]::InvariantCulture,
            [System.Globalization.DateTimeStyles]::None
        )
        $receivedText = ConvertTo-MuleSoftDashboardHtmlText `
            -Text $received.ToString("yyyy-MM-dd HH:mm:ss zzz")
        $subject = ConvertTo-MuleSoftDashboardHtmlText `
            -Text ([string]$record.Subject)
        $application = ConvertTo-MuleSoftDashboardHtmlText `
            -Text ([string]$record.Application)
        $errorCode = ConvertTo-MuleSoftDashboardHtmlText `
            -Text ([string]$record.ErrorCode)
        $errorMessage = ConvertTo-MuleSoftDashboardHtmlText `
            -Text ([string]$record.ErrorMessage)
        $correlationId = ConvertTo-MuleSoftDashboardHtmlText `
            -Text ([string]$record.CorrelationId)
        $fingerprint = [string]$record.Fingerprint
        $status = [string]$record.ReviewStatus
        $actionCell = ""
        if ($status -eq "Pending") {
            $actionCell = (
                '<button type="button" class="review-button" data-fingerprint="{0}" ' +
                'data-reviewer="{1}" onclick="markReviewed(this)">Mark as Reviewed</button>'
            ) -f $fingerprint, $reviewerName
        }
        else {
            $reviewedAt = [datetimeoffset]::Parse(
                [string]$record.ReviewedAt,
                [System.Globalization.CultureInfo]::InvariantCulture,
                [System.Globalization.DateTimeStyles]::None
            ).ToString("yyyy-MM-dd HH:mm:ss zzz")
            $actionCell = (
                '<span class="reviewed">Reviewed by {0}<br>{1}</span>'
            ) -f (
                (ConvertTo-MuleSoftDashboardHtmlText `
                    -Text ([string]$record.ReviewerName)),
                (ConvertTo-MuleSoftDashboardHtmlText -Text $reviewedAt)
            )
        }

        $rowHtml = (
            "<tr><td>{0}</td><td>{1}</td><td>{2}</td><td>{3}</td>" +
            "<td>{4}</td><td>{5}</td><td>{6}</td></tr>"
        ) -f @(
            $receivedText,
            $subject,
            $application,
            $errorCode,
            $errorMessage,
            $correlationId,
            $actionCell
        )
        $null = $tableRows.AppendLine($rowHtml)
    }

    if ($rows.Count -eq 0) {
        $null = $tableRows.AppendLine(
            '<tr><td colspan="7" class="empty">No MuleSoft failures received in the rolling last 7 days.</td></tr>'
        )
    }

    return @"
<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta http-equiv="Cache-Control" content="no-store">
<title>MuleSoft Rolling 7-Day Failure Dashboard</title>
<style>
body{font-family:Segoe UI,Arial,sans-serif;margin:28px;background:#f4f7fb;color:#182230}
h1{margin-bottom:4px}.subtle{color:#5d6878;font-size:13px}
.totals{display:flex;gap:14px;margin:20px 0}.card{background:#fff;border:1px solid #dce3ec;border-radius:8px;padding:14px 18px;min-width:150px}
.value{font-size:26px;font-weight:700}.label{color:#5d6878}
.table-wrap{overflow:auto;background:#fff;border:1px solid #dce3ec;border-radius:8px}
table{width:100%;border-collapse:collapse;min-width:1150px}th,td{text-align:left;padding:11px 12px;border-bottom:1px solid #e6ebf1;vertical-align:top}
th{background:#edf2f8;position:sticky;top:0}td{max-width:320px;overflow-wrap:anywhere}
.review-button{background:#1769aa;color:#fff;border:0;border-radius:4px;padding:8px 11px;cursor:pointer}
.review-button:disabled{opacity:.55;cursor:wait}.reviewed{color:#17643a}.empty{text-align:center;padding:30px;color:#5d6878}
#action-status{min-height:20px;color:#8a3400;margin:10px 0}
</style>
</head>
<body>
<h1>MuleSoft Failure Dashboard</h1>
<div class="subtle">Rolling window: last 7 days · Updated: $generatedAt · POC monitoring view</div>
<div class="totals">
  <div class="card"><div class="value">$($rows.Count)</div><div class="label">Total failures</div></div>
  <div class="card"><div class="value">$pendingCount</div><div class="label">Pending reviews</div></div>
  <div class="card"><div class="value">$reviewedCount</div><div class="label">Reviewed failures</div></div>
</div>
<div id="action-status" role="status"></div>
<div class="table-wrap">
<table>
<thead><tr><th>Received date/time</th><th>Subject</th><th>Application</th><th>Error code</th><th>Error message</th><th>Correlation ID</th><th>Review status</th></tr></thead>
<tbody>
$($tableRows.ToString())
</tbody>
</table>
</div>
<script>
const actionToken = '$actionToken';
async function markReviewed(button) {
  let reviewerName = button.dataset.reviewer || '';
  if (!reviewerName) {
    reviewerName = window.prompt('Enter your name to record this review:') || '';
  }
  reviewerName = reviewerName.trim();
  if (!reviewerName) {
    document.getElementById('action-status').textContent = 'Review cancelled; a reviewer name is required.';
    return;
  }
  button.disabled = true;
  try {
    const response = await fetch('/review', {
      method: 'POST',
      headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({
        fingerprint: button.dataset.fingerprint,
        reviewerName: reviewerName,
        actionToken: actionToken
      })
    });
    const result = await response.json();
    if (!response.ok) {
      throw new Error(result.message || 'Review could not be saved.');
    }
    window.location.reload();
  } catch (error) {
    button.disabled = false;
    document.getElementById('action-status').textContent = error.message;
  }
}
</script>
</body>
</html>
"@
}


function Write-MuleSoftFailureDashboardHtml {

    param(
        [Parameter(Mandatory = $true)]
        $State,

        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,

        [Parameter(Mandatory = $true)]
        [datetimeoffset]$Now
    )

    $resolvedRoot = [System.IO.Path]::GetFullPath($ProjectRoot)
    $reportPath = Join-Path $resolvedRoot "reports\mulesoft-failure-dashboard.html"
    $reportDirectory = Split-Path -Parent $reportPath
    if (-not (Test-Path -LiteralPath $reportDirectory -PathType Container)) {
        New-Item -ItemType Directory -Path $reportDirectory -Force |
            Out-Null
    }

    $temporaryPath = $reportPath + "." + [guid]::NewGuid().ToString("N") + ".tmp"
    $html = New-MuleSoftFailureDashboardHtml -State $State -Now $Now
    try {
        [System.IO.File]::WriteAllText(
            $temporaryPath,
            $html,
            [System.Text.UTF8Encoding]::new($false)
        )
        Move-MuleSoftFailureDashboardFileAtomically `
            -TemporaryPath $temporaryPath `
            -DestinationPath $reportPath
    }
    catch {
        if (Test-Path -LiteralPath $temporaryPath -PathType Leaf) {
            try {
                Remove-Item -LiteralPath $temporaryPath -Force -ErrorAction Stop
            }
            catch {
                Write-Warning "Temporary MuleSoft dashboard HTML could not be removed."
            }
        }
        throw [System.IO.IOException]::new(
            "Unable to atomically update the MuleSoft failure dashboard HTML.",
            $_.Exception
        )
    }

    return $reportPath
}


function Update-MuleSoftFailureDashboard {

    param(
        [Parameter(Mandatory = $true)]
        $Inbox,

        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,

        $Configuration,

        [datetimeoffset]$Now = [datetimeoffset]::Now
    )

    $resolvedRoot = [System.IO.Path]::GetFullPath($ProjectRoot)
    if ($null -eq $Configuration) {
        $Configuration = Get-MuleSoftEmailConfiguration `
            -ConfigurationPath (Join-Path $resolvedRoot "config\muleSoftEmailEvaluation.json")
    }

    $cutoff = $Now.AddDays(-7)
    $scan = Get-OutlookRecentMuleSoftEmails `
        -Inbox $Inbox `
        -Since $cutoff `
        -Until $Now `
        -Configuration $Configuration
    if ($scan.ReadErrors -gt 0) {
        throw [System.IO.IOException]::new(
            "MuleSoft dashboard scan was incomplete ($($scan.ReadErrors) Inbox item read errors); the previous dashboard state was retained."
        )
    }

    $failures = [System.Collections.Generic.List[object]]::new()
    foreach ($email in @($scan.Emails)) {
        $identifier = Get-EmailProcessingIdentifier -Email $email
        $fingerprint = Get-EmailIdentifierFingerprint -Identifier $identifier
        $evaluation = Invoke-MuleSoftEmailEvaluation `
            -Email $email `
            -ConfigurationPath (Join-Path $resolvedRoot "config\muleSoftEmailEvaluation.json")
        if ([string]$evaluation.Classification -cne "FAILURE") {
            continue
        }

        $fields = $evaluation.ExtractedFields
        $failures.Add([PSCustomObject]@{
            Fingerprint = $fingerprint
            Subject = ConvertTo-MuleSoftDashboardSafeText `
                -Text ([string]$email.Subject) `
                -MaximumLength 500
            Application = ConvertTo-MuleSoftDashboardSafeText `
                -Text ([string]$evaluation.Application) `
                -MaximumLength 200
            EmailType = ConvertTo-MuleSoftDashboardSafeText `
                -Text ([string]$evaluation.EmailType) `
                -MaximumLength 100
            ErrorCode = ConvertTo-MuleSoftDashboardSafeText `
                -Text ([string]$fields.ErrorCode) `
                -MaximumLength 100
            ErrorMessage = ConvertTo-MuleSoftDashboardSafeText `
                -Text ([string]$fields.ErrorMessage) `
                -MaximumLength 1000
            CorrelationId = ConvertTo-MuleSoftDashboardSafeText `
                -Text ([string]$evaluation.CorrelationId) `
                -MaximumLength 200
            OriginalReceivedTime = ([datetimeoffset]$email.ReceivedTime).ToString("o")
        })
    }

    $mutex = Enter-MuleSoftFailureDashboardStateLock -ProjectRoot $resolvedRoot
    try {
        $state = Read-MuleSoftFailureDashboardState -ProjectRoot $resolvedRoot
        $recordIndex = [System.Collections.Generic.Dictionary[string, object]]::new(
            [System.StringComparer]::Ordinal
        )
        $recordList = [System.Collections.Generic.List[object]]::new()
        foreach ($record in @($state.Records)) {
            $record.Active = $false
            $recordIndex.Add([string]$record.Fingerprint, $record)
            $recordList.Add($record)
        }

        foreach ($failure in $failures) {
            $record = $null
            if (-not $recordIndex.TryGetValue(
                    [string]$failure.Fingerprint,
                    [ref]$record
                )) {
                $record = [PSCustomObject]@{
                    Fingerprint = $failure.Fingerprint
                    OriginalReceivedTime = $failure.OriginalReceivedTime
                    Subject = $failure.Subject
                    Application = $failure.Application
                    EmailType = $failure.EmailType
                    ErrorCode = $failure.ErrorCode
                    ErrorMessage = $failure.ErrorMessage
                    CorrelationId = $failure.CorrelationId
                    Classification = "FAILURE"
                    ReviewStatus = "Pending"
                    ReviewerName = $null
                    ReviewedAt = $null
                    Active = $true
                    LastSeenAt = $Now.ToString("o")
                }
                $recordList.Add($record)
                $recordIndex.Add([string]$failure.Fingerprint, $record)
            }
            else {
                $record.Subject = $failure.Subject
                $record.Application = $failure.Application
                $record.EmailType = $failure.EmailType
                $record.ErrorCode = $failure.ErrorCode
                $record.ErrorMessage = $failure.ErrorMessage
                $record.CorrelationId = $failure.CorrelationId
                $record.Active = $true
                $record.LastSeenAt = $Now.ToString("o")
            }
        }

        $state.Records = $recordList.ToArray()
        $state.LastScanAt = $Now.ToString("o")
        Write-MuleSoftFailureDashboardState `
            -State $state `
            -ProjectRoot $resolvedRoot
        $reportPath = Write-MuleSoftFailureDashboardHtml `
            -State $state `
            -ProjectRoot $resolvedRoot `
            -Now $Now
        $rows = @(Get-MuleSoftFailureDashboardRows -State $state -Now $Now)
    }
    finally {
        Exit-MuleSoftFailureDashboardStateLock -Mutex $mutex
    }

    return [PSCustomObject]@{
        ReportPath = $reportPath
        InboxItemsScanned = $scan.InboxItemCount
        MuleSoftCandidatesEvaluated = $scan.Emails.Count
        TotalFailures = $rows.Count
        PendingReviews = @($rows | Where-Object ReviewStatus -eq "Pending").Count
        ReviewedFailures = @($rows | Where-Object ReviewStatus -eq "Reviewed").Count
        RefreshedAt = $Now.ToString("o")
    }
}


function Get-MuleSoftFailureDashboardView {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,

        [datetimeoffset]$Now = [datetimeoffset]::Now
    )

    $resolvedRoot = [System.IO.Path]::GetFullPath($ProjectRoot)
    $mutex = Enter-MuleSoftFailureDashboardStateLock -ProjectRoot $resolvedRoot
    try {
        $state = Read-MuleSoftFailureDashboardState -ProjectRoot $resolvedRoot
        $reportPath = Write-MuleSoftFailureDashboardHtml `
            -State $state `
            -ProjectRoot $resolvedRoot `
            -Now $Now
        return [PSCustomObject]@{
            ReportPath = $reportPath
            State = $state
            Rows = @(Get-MuleSoftFailureDashboardRows -State $state -Now $Now)
        }
    }
    finally {
        Exit-MuleSoftFailureDashboardStateLock -Mutex $mutex
    }
}


function Set-MuleSoftFailureReviewed {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,

        [Parameter(Mandatory = $true)]
        [string]$Fingerprint,

        [Parameter(Mandatory = $true)]
        [string]$ActionToken,

        [AllowEmptyString()]
        [string]$ReviewerName = "",

        [datetimeoffset]$Now = [datetimeoffset]::Now
    )

    if ($Fingerprint -notmatch "^[A-Fa-f0-9]{64}$") {
        throw [System.ArgumentException]::new(
            "The review action contains an invalid email fingerprint."
        )
    }

    $resolvedRoot = [System.IO.Path]::GetFullPath($ProjectRoot)
    $mutex = Enter-MuleSoftFailureDashboardStateLock -ProjectRoot $resolvedRoot
    try {
        $state = Read-MuleSoftFailureDashboardState -ProjectRoot $resolvedRoot
        if (-not (Test-MuleSoftDashboardActionToken `
                    -Expected ([string]$state.ActionToken) `
                    -Actual ([string]$ActionToken))) {
            throw [System.UnauthorizedAccessException]::new(
                "The review action token is invalid."
            )
        }

        $record = @(
            $state.Records | Where-Object {
                [string]::Equals(
                    [string]$_.Fingerprint,
                    $Fingerprint,
                    [System.StringComparison]::OrdinalIgnoreCase
                )
            }
        ) | Select-Object -First 1
        if ($null -eq $record) {
            throw [System.Collections.Generic.KeyNotFoundException]::new(
                "The failure is not present in the dashboard review history."
            )
        }

        $received = [datetimeoffset]::Parse(
            [string]$record.OriginalReceivedTime,
            [System.Globalization.CultureInfo]::InvariantCulture,
            [System.Globalization.DateTimeStyles]::None
        )
        if (
            -not $record.Active -or
            $received -lt $Now.AddDays(-7) -or
            $received -gt $Now
        ) {
            throw [System.InvalidOperationException]::new(
                "This failure is outside the active 7-day dashboard window."
            )
        }

        if ($record.ReviewStatus -eq "Reviewed") {
            return [PSCustomObject]@{
                Changed = $false
                ReviewStatus = "Reviewed"
                ReviewerName = [string]$record.ReviewerName
                ReviewedAt = [string]$record.ReviewedAt
            }
        }

        if ([string]::IsNullOrWhiteSpace([string]$state.ConfiguredReviewerName)) {
            $safeReviewerName = ConvertTo-MuleSoftDashboardSafeText `
                -Text $ReviewerName `
                -MaximumLength 100
            if ([string]::IsNullOrWhiteSpace($safeReviewerName)) {
                throw [System.ArgumentException]::new(
                    "A reviewer name is required before a failure can be marked reviewed."
                )
            }
            $state.ConfiguredReviewerName = $safeReviewerName
        }

        $record.ReviewStatus = "Reviewed"
        $record.ReviewerName = [string]$state.ConfiguredReviewerName
        $record.ReviewedAt = $Now.ToString("o")
        Write-MuleSoftFailureDashboardState `
            -State $state `
            -ProjectRoot $resolvedRoot
        $reportPath = Write-MuleSoftFailureDashboardHtml `
            -State $state `
            -ProjectRoot $resolvedRoot `
            -Now $Now

        return [PSCustomObject]@{
            Changed = $true
            ReviewStatus = [string]$record.ReviewStatus
            ReviewerName = [string]$record.ReviewerName
            ReviewedAt = [string]$record.ReviewedAt
            ReportPath = $reportPath
        }
    }
    finally {
        Exit-MuleSoftFailureDashboardStateLock -Mutex $mutex
    }
}


function Get-MuleSoftFailureDashboardListenerPort {

    param(
        [ValidateRange(0, 65535)]
        [int]$Port = 0
    )

    if ($Port -gt 0) {
        return $Port
    }

    $tcpListener = [System.Net.Sockets.TcpListener]::new(
        [System.Net.IPAddress]::Loopback,
        0
    )
    try {
        $tcpListener.Start()
        return ([System.Net.IPEndPoint]$tcpListener.LocalEndpoint).Port
    }
    finally {
        $tcpListener.Stop()
    }
}


function Write-MuleSoftFailureDashboardHttpResponse {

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
    $Response.Headers["Content-Security-Policy"] = (
        "default-src 'none'; script-src 'unsafe-inline'; style-src 'unsafe-inline'; " +
        "connect-src 'self'; base-uri 'none'; frame-ancestors 'none'"
    )
    $Response.ContentLength64 = $bytes.Length
    $Response.OutputStream.Write($bytes, 0, $bytes.Length)
    $Response.Close()
}


function Start-MuleSoftFailureDashboardServer {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,

        [ValidateRange(0, 65535)]
        [int]$Port = 0,

        [switch]$NoBrowser
    )

    $resolvedRoot = [System.IO.Path]::GetFullPath($ProjectRoot)
    $view = Get-MuleSoftFailureDashboardView -ProjectRoot $resolvedRoot
    $listenerPort = Get-MuleSoftFailureDashboardListenerPort -Port $Port
    $baseUri = "http://127.0.0.1:$listenerPort"
    $listener = [System.Net.HttpListener]::new()
    $listener.Prefixes.Add("$baseUri/")

    try {
        $listener.Start()
    }
    catch {
        $listener.Close()
        throw [System.IO.IOException]::new(
            "Unable to start the loopback-only dashboard action host."
        )
    }

    Write-Host "MuleSoft failure dashboard: $baseUri/" -ForegroundColor Cyan
    Write-Host "The local review-action host remains active until you stop this script." `
        -ForegroundColor DarkGray
    if (-not $NoBrowser) {
        try {
            Start-Process $baseUri
        }
        catch {
            Write-Warning "The browser could not be opened automatically; open the local dashboard URL shown above."
        }
    }

    try {
        while ($listener.IsListening) {
            $context = $listener.GetContext()
            $request = $context.Request
            $response = $context.Response
            try {
                if (
                    $request.HttpMethod -eq "GET" -and
                    $request.Url.AbsolutePath -eq "/"
                ) {
                    $view = Get-MuleSoftFailureDashboardView `
                        -ProjectRoot $resolvedRoot
                    $html = [System.IO.File]::ReadAllText(
                        $view.ReportPath,
                        [System.Text.Encoding]::UTF8
                    )
                    Write-MuleSoftFailureDashboardHttpResponse `
                        -Response $response `
                        -StatusCode 200 `
                        -ContentType "text/html; charset=utf-8" `
                        -Content $html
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
                        Write-MuleSoftFailureDashboardHttpResponse `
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
                    try {
                        $requestText = $reader.ReadToEnd()
                    }
                    finally {
                        $reader.Dispose()
                    }
                    try {
                        $action = ConvertFrom-Json `
                            -InputObject $requestText `
                            -ErrorAction Stop
                    }
                    catch {
                        Write-MuleSoftFailureDashboardHttpResponse `
                            -Response $response `
                            -StatusCode 400 `
                            -ContentType "application/json; charset=utf-8" `
                            -Content '{"message":"Review action payload is invalid."}'
                        continue
                    }

                    try {
                        $result = Set-MuleSoftFailureReviewed `
                            -ProjectRoot $resolvedRoot `
                            -Fingerprint ([string]$action.fingerprint) `
                            -ActionToken ([string]$action.actionToken) `
                            -ReviewerName ([string]$action.reviewerName)
                        $resultJson = ConvertTo-Json `
                            -InputObject ([PSCustomObject]@{
                                message = if ($result.Changed) {
                                    "Review saved."
                                }
                                else {
                                    "This failure is already reviewed."
                                }
                            }) `
                            -Compress
                        Write-MuleSoftFailureDashboardHttpResponse `
                            -Response $response `
                            -StatusCode 200 `
                            -ContentType "application/json; charset=utf-8" `
                            -Content $resultJson
                    }
                    catch {
                        $safeMessage = "Review could not be saved."
                        if (
                            $_.Exception -is [System.ArgumentException] -or
                            $_.Exception -is [System.InvalidOperationException] -or
                            $_.Exception -is [System.Collections.Generic.KeyNotFoundException]
                        ) {
                            $safeMessage = $_.Exception.Message
                        }
                        Write-MuleSoftFailureDashboardHttpResponse `
                            -Response $response `
                            -StatusCode 400 `
                            -ContentType "application/json; charset=utf-8" `
                            -Content (ConvertTo-Json `
                                -InputObject ([PSCustomObject]@{
                                    message = $safeMessage
                                }) `
                                -Compress)
                    }
                    continue
                }

                Write-MuleSoftFailureDashboardHttpResponse `
                    -Response $response `
                    -StatusCode 404 `
                    -ContentType "text/plain; charset=utf-8" `
                    -Content "Not found."
            }
            catch {
                if (-not $response.OutputStream.CanWrite) {
                    continue
                }
                try {
                    Write-MuleSoftFailureDashboardHttpResponse `
                        -Response $response `
                        -StatusCode 500 `
                        -ContentType "application/json; charset=utf-8" `
                        -Content '{"message":"Dashboard request failed."}'
                }
                catch {
                    Write-Warning "The dashboard request could not be completed."
                }
            }
        }
    }
    finally {
        if ($listener.IsListening) {
            $listener.Stop()
        }
        $listener.Close()
    }
}
