[CmdletBinding()]
param(
    [string]$TargetIdentifierSha256
)

$ErrorActionPreference = "Stop"
$script:MuleSoftInboxValidationProjectRoot = [System.IO.Path]::GetFullPath(
    (Split-Path -Parent $PSScriptRoot)
)

. (Join-Path $script:MuleSoftInboxValidationProjectRoot "src\engine\deduplication.ps1")
. (Join-Path $script:MuleSoftInboxValidationProjectRoot "src\runtime\execution.ps1")
. (Join-Path $script:MuleSoftInboxValidationProjectRoot "src\outlook\outlookConnector.ps1")
. (Join-Path $script:MuleSoftInboxValidationProjectRoot "src\email\muleSoftEmailEvaluator.ps1")
. (Join-Path $script:MuleSoftInboxValidationProjectRoot "src\reporting\muleSoftEvaluationReporting.ps1")


function Get-MuleSoftIdentifierFingerprint {

    param(
        [Parameter(Mandatory = $true)]
        [string]$Identifier
    )

    return Get-EmailIdentifierFingerprint -Identifier $Identifier
}


function Get-MuleSoftInboxContext {

    param(
        [Parameter(Mandatory = $true)]
        $Inbox
    )

    try {
        $items = $Inbox.Items
        $snapshotCount = [int]$items.Count
    }
    catch {
        throw [System.IO.IOException]::new(
            "Unable to enumerate Inbox metadata for MuleSoft validation."
        )
    }

    $storeId = ""
    try {
        $storeId = [string]$Inbox.StoreID
    }
    catch {
        $storeId = ""
    }
    if ([string]::IsNullOrWhiteSpace($storeId)) {
        try {
            $storeId = [string]$Inbox.Store.StoreID
        }
        catch {
            $storeId = ""
        }
    }

    return [PSCustomObject]@{
        Items = $items
        SnapshotCount = $snapshotCount
        StoreID = $storeId
    }
}


function Get-MuleSoftItemIdentity {

    param(
        [Parameter(Mandatory = $true)]
        $Item,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$StoreID
    )

    $internetMessageId = $null
    try {
        $internetMessageId = [string]$Item.PropertyAccessor.GetProperty(
            "http://schemas.microsoft.com/mapi/proptag/0x1035001F"
        )
    }
    catch {
        $internetMessageId = $null
    }

    $emailIdentity = [PSCustomObject]@{
        InternetMessageId = $internetMessageId
        StoreID = $StoreID
        EntryID = [string]$Item.EntryID
    }
    $identifier = $null
    try {
        $identifier = Get-EmailProcessingIdentifier -Email $emailIdentity
    }
    catch {
        $identifier = $null
    }

    return [PSCustomObject]@{
        Identifier = $identifier
        IdentifierType = if (
            -not [string]::IsNullOrWhiteSpace($internetMessageId)
        ) {
            "InternetMessageId"
        }
        elseif (
            -not [string]::IsNullOrWhiteSpace($emailIdentity.StoreID) -and
            -not [string]::IsNullOrWhiteSpace($emailIdentity.EntryID)
        ) {
            "StoreID + EntryID"
        }
        else {
            "Unavailable"
        }
        Fingerprint = if ([string]::IsNullOrWhiteSpace($identifier)) {
            $null
        }
        else {
            Get-MuleSoftIdentifierFingerprint -Identifier $identifier
        }
    }
}


function Assert-MuleSoftTestEmailSubject {

    param(
        [AllowEmptyString()]
        [string]$Subject
    )

    if (-not $Subject.StartsWith(
            "[TEST]",
            [System.StringComparison]::OrdinalIgnoreCase
        )) {
        throw [System.IO.InvalidDataException]::new(
            "Only a MuleSoft email whose subject starts with [TEST] can be validated; the selected email was rejected before body access."
        )
    }
}


function Get-MuleSoftSubjectMetadata {

    param(
        [Parameter(Mandatory = $true)]
        [string]$Subject,

        [Parameter(Mandatory = $true)]
        $Configuration
    )

    $section = Find-MuleSoftEmailType `
        -Subject $Subject `
        -Configuration $Configuration
    $application = $null
    if ($null -ne $section) {
        $application = Get-MuleSoftSubjectApplication `
            -Subject $Subject `
            -Configuration $Configuration `
            -Section $section
    }

    $errorCode = $null
    $correlationId = $null
    $errorCodeMatch = [regex]::Match(
        $Subject,
        "(?:^|[\s|;,\-])Error\s+Code\s*[:=]\s*(?<Value>[^|;]+)",
        [System.Text.RegularExpressions.RegexOptions]::IgnoreCase
    )
    if ($errorCodeMatch.Success) {
        $errorCode = $errorCodeMatch.Groups["Value"].Value.Trim()
    }
    $correlationMatch = [regex]::Match(
        $Subject,
        "(?:^|[\s|;,\-])Correlation\s+ID\s*[:=]\s*(?<Value>[^|;]+)",
        [System.Text.RegularExpressions.RegexOptions]::IgnoreCase
    )
    if ($correlationMatch.Success) {
        $correlationId = $correlationMatch.Groups["Value"].Value.Trim()
    }

    return [PSCustomObject]@{
        ApplicationName = $application
        ErrorCode = $errorCode
        CorrelationId = $correlationId
    }
}


function Get-MuleSoftCandidatePreview {

    param(
        [Parameter(Mandatory = $true)]
        $Inbox,

        $Configuration
    )

    if ($null -eq $Configuration) {
        $Configuration = Get-MuleSoftEmailConfiguration
    }
    $context = Get-MuleSoftInboxContext -Inbox $Inbox
    $candidates = [System.Collections.Generic.List[object]]::new()

    for ($index = 1; $index -le $context.SnapshotCount; $index++) {
        try {
            $item = $context.Items.Item($index)
        }
        catch {
            throw [System.IO.IOException]::new(
                "Unable to read Inbox item metadata during MuleSoft discovery."
            )
        }
        if ($item.Class -ne 43) {
            continue
        }

        $subject = [string]$item.Subject
        $subjectMetadata = Get-MuleSoftSubjectMetadata `
            -Subject $subject `
            -Configuration $Configuration
        if ($null -eq (Find-MuleSoftEmailType `
                    -Subject $subject `
                    -Configuration $Configuration)) {
            continue
        }

        $identity = Get-MuleSoftItemIdentity `
            -Item $item `
            -StoreID $context.StoreID
        $receivedTime = $null
        try {
            $receivedTime = $item.ReceivedTime
        }
        catch {
            $receivedTime = $null
        }
        $receivedTimeText = if ($receivedTime -is [datetime]) {
            $receivedTime.ToString("yyyy-MM-dd HH:mm:ss.fff")
        }
        elseif ($receivedTime -is [datetimeoffset]) {
            $receivedTime.ToString("yyyy-MM-dd HH:mm:ss.fff zzz")
        }
        else {
            "Unavailable"
        }

        $candidates.Add([PSCustomObject]@{
            Subject = $subject
            ReceivedTime = $receivedTimeText
            ApplicationName = $subjectMetadata.ApplicationName
            ErrorCode = $subjectMetadata.ErrorCode
            CorrelationId = $subjectMetadata.CorrelationId
            TargetIdentifierSha256 = $identity.Fingerprint
        })
    }

    return $candidates.ToArray()
}


function Find-MuleSoftEmailByFingerprint {

    param(
        [Parameter(Mandatory = $true)]
        $Inbox,

        [Parameter(Mandatory = $true)]
        [string]$TargetIdentifierSha256,

        $Configuration
    )

    if ($TargetIdentifierSha256 -notmatch "^[A-Fa-f0-9]{64}$") {
        throw [System.ArgumentException]::new(
            "Target identifier must be a SHA-256 hexadecimal fingerprint."
        )
    }
    if ($null -eq $Configuration) {
        $Configuration = Get-MuleSoftEmailConfiguration
    }

    $context = Get-MuleSoftInboxContext -Inbox $Inbox
    $matches = [System.Collections.Generic.List[object]]::new()
    for ($index = 1; $index -le $context.SnapshotCount; $index++) {
        try {
            $item = $context.Items.Item($index)
        }
        catch {
            throw [System.IO.IOException]::new(
                "Unable to read Inbox item identity during target selection."
            )
        }
        if ($item.Class -ne 43) {
            continue
        }

        $identity = Get-MuleSoftItemIdentity `
            -Item $item `
            -StoreID $context.StoreID
        if (
            [string]::Equals(
                [string]$identity.Fingerprint,
                $TargetIdentifierSha256,
                [System.StringComparison]::OrdinalIgnoreCase
            )
        ) {
            $matches.Add([PSCustomObject]@{
                Item = $item
                Identity = $identity
            })
        }
    }

    if ($matches.Count -ne 1) {
        throw [System.IO.InvalidDataException]::new(
            "Reliable identifier fingerprint must resolve to exactly one Inbox email."
        )
    }

    $selected = $matches[0]
    $verifiedIdentity = Get-MuleSoftItemIdentity `
        -Item $selected.Item `
        -StoreID $context.StoreID
    if (
        -not [string]::Equals(
            [string]$verifiedIdentity.Fingerprint,
            $TargetIdentifierSha256,
            [System.StringComparison]::OrdinalIgnoreCase
        )
    ) {
        throw [System.IO.InvalidDataException]::new(
            "Selected email identity changed during target verification."
        )
    }

    $subject = [string]$selected.Item.Subject
    Assert-MuleSoftTestEmailSubject -Subject $subject
    if ($null -eq (Find-MuleSoftEmailType `
                -Subject $subject `
                -Configuration $Configuration)) {
        throw [System.IO.InvalidDataException]::new(
            "The identifier-selected email does not match a configured MuleSoft email format."
        )
    }

    $receivedTime = $null
    try {
        $receivedTime = $selected.Item.ReceivedTime
    }
    catch {
        $receivedTime = $null
    }

    return [PSCustomObject]@{
        Item = $selected.Item
        Identifier = $verifiedIdentity.Identifier
        Fingerprint = $verifiedIdentity.Fingerprint
        Subject = $subject
        ReceivedTime = $receivedTime
        StoreID = $context.StoreID
    }
}


function Get-MuleSoftProductionSnapshot {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot
    )

    $snapshot = [System.Collections.Generic.SortedDictionary[string, string]]::new(
        [System.StringComparer]::OrdinalIgnoreCase
    )
    $resolvedRoot = [System.IO.Path]::GetFullPath($ProjectRoot)
    foreach ($directory in @("state", "logs", "reports")) {
        $path = Join-Path $resolvedRoot $directory
        if (-not (Test-Path -LiteralPath $path -PathType Container)) {
            $snapshot.Add("D:$directory", "MISSING")
            continue
        }
        foreach ($file in Get-ChildItem `
                -LiteralPath $path `
                -File `
                -Force `
                -Recurse `
                -ErrorAction Stop) {
            $relativePath = $file.FullName.Substring(
                $resolvedRoot.Length
            ).TrimStart("\", "/")
            $snapshot.Add(
                "F:$relativePath",
                (Get-FileHash `
                    -LiteralPath $file.FullName `
                    -Algorithm SHA256 `
                    -ErrorAction Stop).Hash
            )
        }
    }
    return $snapshot
}


function Compare-MuleSoftProductionSnapshots {

    param(
        [Parameter(Mandatory = $true)]
        [System.Collections.Generic.IDictionary[string, string]]$Before,
        [Parameter(Mandatory = $true)]
        [System.Collections.Generic.IDictionary[string, string]]$After
    )

    if ($Before.Count -ne $After.Count) {
        return $false
    }
    foreach ($key in $Before.Keys) {
        if (
            -not $After.ContainsKey($key) -or
            $Before[$key] -ne $After[$key]
        ) {
            return $false
        }
    }
    return $true
}


function Assert-MuleSoftScratchRoot {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,
        [Parameter(Mandatory = $true)]
        [string]$ScratchRoot
    )

    $tempRoot = [System.IO.Path]::GetFullPath(
        [System.IO.Path]::GetTempPath()
    ).TrimEnd([char[]]@("\", "/"))
    $project = [System.IO.Path]::GetFullPath(
        $ProjectRoot
    ).TrimEnd([char[]]@("\", "/"))
    $scratch = [System.IO.Path]::GetFullPath(
        $ScratchRoot
    ).TrimEnd([char[]]@("\", "/"))
    $tempPrefix = $tempRoot + [System.IO.Path]::DirectorySeparatorChar
    if (
        -not $scratch.StartsWith(
            $tempPrefix,
            [System.StringComparison]::OrdinalIgnoreCase
        ) -or
        [string]::Equals(
            $scratch,
            $project,
            [System.StringComparison]::OrdinalIgnoreCase
        ) -or
        $scratch.StartsWith(
            $project + [System.IO.Path]::DirectorySeparatorChar,
            [System.StringComparison]::OrdinalIgnoreCase
        )
    ) {
        throw [System.ArgumentException]::new(
            "MuleSoft validation scratch storage must be a separate directory under the user's temporary directory."
        )
    }
}


function Remove-MuleSoftValidationScratch {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,
        [Parameter(Mandatory = $true)]
        [string]$ScratchRoot
    )

    if (Test-Path -LiteralPath $ScratchRoot -PathType Container) {
        Assert-MuleSoftScratchRoot `
            -ProjectRoot $ProjectRoot `
            -ScratchRoot $ScratchRoot
        Remove-Item `
            -LiteralPath $ScratchRoot `
            -Recurse `
            -Force `
            -ErrorAction Stop
    }
}


function Enter-MuleSoftValidationExclusivity {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot
    )

    $lockPath = Get-ExecutionLockPath -ProjectRoot $ProjectRoot
    if (Test-Path -LiteralPath $lockPath -PathType Leaf) {
        throw [System.InvalidOperationException]::new(
            "Monitor lock file exists; MuleSoft validation stopped without changing it."
        )
    }

    $mutex = [System.Threading.Mutex]::new(
        $false,
        (Get-ExecutionMutexName -ProjectRoot $ProjectRoot)
    )
    $acquired = $false
    try {
        try {
            $acquired = $mutex.WaitOne(0)
        }
        catch [System.Threading.AbandonedMutexException] {
            $acquired = $true
        }
        if (-not $acquired) {
            throw [System.InvalidOperationException]::new(
                "Another monitor owns the application mutex; MuleSoft validation stopped."
            )
        }
        if (Test-Path -LiteralPath $lockPath -PathType Leaf) {
            throw [System.InvalidOperationException]::new(
                "A monitor lock appeared during validation startup; MuleSoft validation stopped."
            )
        }
        return [PSCustomObject]@{
            Mutex = $mutex
            Acquired = $true
        }
    }
    catch {
        if ($acquired) {
            $mutex.ReleaseMutex()
        }
        $mutex.Dispose()
        throw
    }
}


function Invoke-MuleSoftIsolatedEmailEvaluation {

    param(
        [Parameter(Mandatory = $true)]
        $Inbox,
        [Parameter(Mandatory = $true)]
        [string]$TargetIdentifierSha256,
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,
        [Parameter(Mandatory = $true)]
        [string]$ScratchRoot
    )

    if ($TargetIdentifierSha256 -notmatch "^[A-Fa-f0-9]{64}$") {
        throw [System.ArgumentException]::new(
            "TargetIdentifierSha256 must be a 64-character SHA-256 fingerprint."
        )
    }
    Assert-MuleSoftScratchRoot `
        -ProjectRoot $ProjectRoot `
        -ScratchRoot $ScratchRoot
    $productionBefore = Get-MuleSoftProductionSnapshot -ProjectRoot $ProjectRoot
    if (Test-Path -LiteralPath $ScratchRoot) {
        throw [System.IO.IOException]::new(
            "MuleSoft validation scratch directory already exists."
        )
    }

    $null = New-Item -ItemType Directory -Path $ScratchRoot
    $target = Find-MuleSoftEmailByFingerprint `
        -Inbox $Inbox `
        -TargetIdentifierSha256 $TargetIdentifierSha256

    $currentSubject = [string]$target.Item.Subject
    Assert-MuleSoftTestEmailSubject -Subject $currentSubject
    if (-not [string]::Equals(
            $currentSubject,
            $target.Subject,
            [System.StringComparison]::Ordinal
        )) {
        throw [System.IO.InvalidDataException]::new(
            "The selected email subject changed after TEST-only validation; its body was not read."
        )
    }

    try {
        $bodyValue = $target.Item.Body
    }
    catch {
        throw [System.IO.IOException]::new(
            "Unable to read the body of the fingerprint-selected email."
        )
    }
    if ($null -ne $bodyValue -and $bodyValue -isnot [string]) {
        throw [System.IO.InvalidDataException]::new(
            "The fingerprint-selected email body is not text."
        )
    }
    $body = [string]$bodyValue
    $email = [PSCustomObject]@{
        Subject = $target.Subject
        Body = $body
    }
    $evaluation = Invoke-MuleSoftEmailEvaluation -Email $email
    $result = [PSCustomObject]@{
        Subject = $target.Subject
        ReceivedTime = if ($target.ReceivedTime -is [datetime]) {
            $target.ReceivedTime.ToString(
                "o",
                [System.Globalization.CultureInfo]::InvariantCulture
            )
        }
        elseif ($target.ReceivedTime -is [datetimeoffset]) {
            $target.ReceivedTime.ToString(
                "o",
                [System.Globalization.CultureInfo]::InvariantCulture
            )
        }
        elseif ($null -eq $target.ReceivedTime) {
            "Unavailable"
        }
        else {
            [string]$target.ReceivedTime
        }
        TargetIdentifierSha256 = $target.Fingerprint
        Evaluation = $evaluation
        ProductionFilesUnchanged = $null
    }
    $productionAfter = Get-MuleSoftProductionSnapshot -ProjectRoot $ProjectRoot
    if (-not (Compare-MuleSoftProductionSnapshots `
                -Before $productionBefore `
                -After $productionAfter)) {
        throw [System.IO.IOException]::new(
            "Production state, logs, or reports changed during MuleSoft validation."
        )
    }
    $result.ProductionFilesUnchanged = $true
    $resultPath = Join-Path $ScratchRoot "muleSoftEvaluation.json"
    $result |
        ConvertTo-Json -Depth 12 |
        Set-Content -LiteralPath $resultPath -Encoding UTF8
    $persistedResult = Get-Content `
        -LiteralPath $resultPath `
        -Raw `
        -ErrorAction Stop |
        ConvertFrom-Json -ErrorAction Stop

    return $persistedResult
}


if ($MyInvocation.InvocationName -ne ".") {
    if ($TargetIdentifierSha256 -notmatch "^[A-Fa-f0-9]{64}$") {
        throw [System.ArgumentException]::new(
            "TargetIdentifierSha256 must be a 64-character SHA-256 fingerprint."
        )
    }
    if (
        [System.Threading.Thread]::CurrentThread.ApartmentState -ne
        [System.Threading.ApartmentState]::STA
    ) {
        throw [System.InvalidOperationException]::new(
            "Run MuleSoft Inbox validation from Windows PowerShell with -STA."
        )
    }

    $exclusivity = $null
    $scratchRoot = $null
    try {
        $exclusivity = Enter-MuleSoftValidationExclusivity `
            -ProjectRoot $script:MuleSoftInboxValidationProjectRoot
        $connection = Connect-Outlook

        $scratchRoot = Join-Path `
            ([System.IO.Path]::GetTempPath()) `
            ("OutlookEmailMonitor-MuleSoft-" + [guid]::NewGuid().ToString("N"))
        $result = Invoke-MuleSoftIsolatedEmailEvaluation `
            -Inbox $connection.Inbox `
            -TargetIdentifierSha256 $TargetIdentifierSha256 `
            -ProjectRoot $script:MuleSoftInboxValidationProjectRoot `
            -ScratchRoot $scratchRoot
        $report = Write-MuleSoftEvaluationReport `
            -ValidationResults @($result) `
            -ProjectRoot $script:MuleSoftInboxValidationProjectRoot
        if ($report.Generated) {
            Write-Host "`nMuleSoft evaluation report generated:" `
                -ForegroundColor Green
            Write-Host "HTML report : $($report.HtmlReportPath)"
            Write-Host "CSV export  : $($report.CsvReportPath)"
            Write-Host "JSONL history: $($report.HistoryPath)"
            Write-Host "Generated at: $($report.ReportGeneratedAt)"
        }
        else {
            Write-Host (
                "`nDuplicate evaluation skipped; existing JSONL history was not appended."
            ) -ForegroundColor Yellow
        }
        $result | Format-List `
            Subject,
            ReceivedTime,
            TargetIdentifierSha256,
            @{ Label = "EmailType"; Expression = { $_.Evaluation.EmailType } },
            @{ Label = "Application"; Expression = { $_.Evaluation.Application } },
            @{ Label = "CorrelationId"; Expression = { $_.Evaluation.CorrelationId } },
            @{ Label = "Classification"; Expression = { $_.Evaluation.Classification } },
            @{ Label = "Reason"; Expression = { $_.Evaluation.Reason } },
            @{ Label = "ExtractedFields"; Expression = {
                $_.Evaluation.ExtractedFields | ConvertTo-Json -Depth 8
            } },
            @{ Label = "IncompleteFields"; Expression = {
                $_.Evaluation.IncompleteFields -join ", "
            } },
            @{ Label = "EvaluatedAt"; Expression = { $_.Evaluation.EvaluatedAt } },
            ProductionFilesUnchanged
    }
    finally {
        if (
            -not [string]::IsNullOrWhiteSpace($scratchRoot) -and
            (Test-Path -LiteralPath $scratchRoot -PathType Container)
        ) {
            Remove-MuleSoftValidationScratch `
                -ProjectRoot $script:MuleSoftInboxValidationProjectRoot `
                -ScratchRoot $scratchRoot
        }
        if ($null -ne $exclusivity) {
            if ($exclusivity.Acquired) {
                $exclusivity.Mutex.ReleaseMutex()
            }
            $exclusivity.Mutex.Dispose()
        }
    }
}
