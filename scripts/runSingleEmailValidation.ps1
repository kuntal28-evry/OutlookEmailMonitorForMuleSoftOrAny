[CmdletBinding()]
param(
    [string]$CandidateSubject,

    [string]$TargetIdentifierSha256
)

$ErrorActionPreference = "Stop"
$script:SingleEmailValidationProjectRoot = [System.IO.Path]::GetFullPath(
    (Split-Path -Parent $PSScriptRoot)
)

. (Join-Path $script:SingleEmailValidationProjectRoot "src\outlook\outlookConnector.ps1")
. (Join-Path $script:SingleEmailValidationProjectRoot "src\email\emailReader.ps1")
. (Join-Path $script:SingleEmailValidationProjectRoot "src\engine\configurationLoader.ps1")
. (Join-Path $script:SingleEmailValidationProjectRoot "src\engine\ruleEngine.ps1")
. (Join-Path $script:SingleEmailValidationProjectRoot "src\engine\classifier.ps1")
. (Join-Path $script:SingleEmailValidationProjectRoot "src\engine\deduplication.ps1")
. (Join-Path $script:SingleEmailValidationProjectRoot "src\ai\ollamaInterpreter.ps1")
. (Join-Path $script:SingleEmailValidationProjectRoot "src\ai\failureAnalysis.ps1")
. (Join-Path $script:SingleEmailValidationProjectRoot "src\ai\failurePatternAnalysis.ps1")
. (Join-Path $script:SingleEmailValidationProjectRoot "src\actions\notification.ps1")
. (Join-Path $script:SingleEmailValidationProjectRoot "src\actions\flagEmail.ps1")
. (Join-Path $script:SingleEmailValidationProjectRoot "src\logging\logger.ps1")
. (Join-Path $script:SingleEmailValidationProjectRoot "src\runtime\execution.ps1")
. (Join-Path $script:SingleEmailValidationProjectRoot "src\main.ps1")
. (Join-Path $script:SingleEmailValidationProjectRoot "src\reporting\dashboard.ps1")


function Get-SingleEmailIdentifierFingerprint {

    param(
        [Parameter(Mandatory = $true)]
        [string]$Identifier
    )

    $sha256 = [System.Security.Cryptography.SHA256]::Create()
    try {
        $bytes = [System.Text.Encoding]::UTF8.GetBytes($Identifier)
        return [BitConverter]::ToString(
            $sha256.ComputeHash($bytes)
        ).Replace("-", "")
    }
    finally {
        $sha256.Dispose()
    }
}


function Get-SingleEmailItemMetadata {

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
        # The existing StoreID + EntryID fallback remains available.
    }

    $email = [PSCustomObject]@{
        InternetMessageId = $internetMessageId
        StoreID = $StoreID
        EntryID = [string]$Item.EntryID
    }
    $identifier = $null
    try {
        $identifier = Get-EmailProcessingIdentifier -Email $email
    }
    catch {
        # An item without a reliable identifier cannot be selected.
    }

    $identifierType = if (
        -not [string]::IsNullOrWhiteSpace($internetMessageId)
    ) {
        "InternetMessageId"
    }
    elseif (
        -not [string]::IsNullOrWhiteSpace($email.StoreID) -and
        -not [string]::IsNullOrWhiteSpace($email.EntryID)
    ) {
        "StoreID + EntryID"
    }
    else {
        "Unavailable"
    }

    $receivedTime = $null
    try {
        $receivedTime = $Item.ReceivedTime
    }
    catch {
        # The original timestamp may be unavailable.
    }

    return [PSCustomObject]@{
        Email = $email
        Identifier = $identifier
        IdentifierType = $identifierType
        Fingerprint = if ([string]::IsNullOrWhiteSpace($identifier)) {
            $null
        }
        else {
            Get-SingleEmailIdentifierFingerprint -Identifier $identifier
        }
        Subject = [string]$Item.Subject
        ReceivedTime = $receivedTime
    }
}


function Get-SingleEmailReceivedTimeDetails {

    param(
        $Value
    )

    if ($Value -is [datetimeoffset]) {
        $timestamp = [datetimeoffset]$Value
        return [PSCustomObject]@{
            OriginalText = $timestamp.ToString("yyyy-MM-dd HH:mm:ss.fff")
            Kind = "DateTimeOffset"
            SourceTimeZoneId = "Explicit DateTimeOffset offset"
            SourceUtcOffset = $timestamp.ToString("zzz")
        }
    }

    if ($Value -isnot [datetime]) {
        return [PSCustomObject]@{
            OriginalText = "Unavailable"
            Kind = "Unavailable"
            SourceTimeZoneId = [System.TimeZoneInfo]::Local.Id
            SourceUtcOffset = "Unavailable"
        }
    }

    $dateTime = [datetime]$Value
    if ($dateTime.Kind -eq [System.DateTimeKind]::Utc) {
        $timestamp = [datetimeoffset]::new($dateTime)
        $sourceZoneId = "UTC"
    }
    elseif ($dateTime.Kind -eq [System.DateTimeKind]::Unspecified) {
        $sourceOffset = [System.TimeZoneInfo]::Local.GetUtcOffset($dateTime)
        $timestamp = [datetimeoffset]::new($dateTime, $sourceOffset)
        $sourceZoneId = [System.TimeZoneInfo]::Local.Id
    }
    else {
        $sourceOffset = [System.TimeZoneInfo]::Local.GetUtcOffset($dateTime)
        $timestamp = [datetimeoffset]::new($dateTime, $sourceOffset)
        $sourceZoneId = [System.TimeZoneInfo]::Local.Id
    }

    return [PSCustomObject]@{
        OriginalText = $dateTime.ToString("yyyy-MM-dd HH:mm:ss.fff")
        Kind = [string]$dateTime.Kind
        SourceTimeZoneId = $sourceZoneId
        SourceUtcOffset = $timestamp.ToString("zzz")
    }
}


function Get-SingleEmailCandidatePreview {

    param(
        [Parameter(Mandatory = $true)]
        $Inbox,

        [Parameter(Mandatory = $true)]
        [string]$CandidateSubject,

        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot
    )

    $context = New-OutlookEmailBatchContext -Inbox $Inbox
    $candidates = [System.Collections.Generic.List[object]]::new()

    for (
        $itemIndex = 1;
        $itemIndex -le $context.SnapshotCount;
        $itemIndex++
    ) {
        $item = $context.Items.Item($itemIndex)
        if (
            $item.Class -ne 43 -or
            -not [string]::Equals(
                [string]$item.Subject,
                $CandidateSubject,
                [System.StringComparison]::OrdinalIgnoreCase
            )
        ) {
            continue
        }

        $metadata = Get-SingleEmailItemMetadata `
            -Item $item `
            -StoreID ([string]$context.StoreID)
        $alreadyProcessed = $null
        if (-not [string]::IsNullOrWhiteSpace($metadata.Identifier)) {
            $alreadyProcessed = Test-IsEmailProcessed `
                -Email $metadata.Email `
                -ProjectRoot $ProjectRoot
        }

        $receivedTimeText = "Unavailable"
        if ($metadata.ReceivedTime -is [datetime]) {
            $receivedTimeText = ([datetime]$metadata.ReceivedTime).ToString(
                "yyyy-MM-dd HH:mm:ss.fff"
            )
        }

        $candidates.Add([PSCustomObject]@{
            Subject = $metadata.Subject
            ReceivedTime = $receivedTimeText
            IdentifierType = $metadata.IdentifierType
            AlreadyProcessed = $alreadyProcessed
            TargetIdentifierSha256 = $metadata.Fingerprint
        })
    }

    return @($candidates.ToArray())
}


function Format-SingleEmailCandidatePreview {

    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$Candidates
    )

    return (
        $Candidates |
            Format-List `
                Subject,
                ReceivedTime,
                IdentifierType,
                AlreadyProcessed,
                TargetIdentifierSha256 `
                -Force |
            Out-String -Width 4096
    )
}


function Find-SingleEmailByIdentifierFingerprint {

    param(
        [Parameter(Mandatory = $true)]
        $Context,

        [Parameter(Mandatory = $true)]
        [string]$TargetIdentifierSha256
    )

    if ($TargetIdentifierSha256 -notmatch "^[A-Fa-f0-9]{64}$") {
        throw [System.ArgumentException]::new(
            "Target identifier fingerprint must be a SHA-256 hexadecimal value."
        )
    }

    $matches = [System.Collections.Generic.List[object]]::new()
    for (
        $itemIndex = 1;
        $itemIndex -le $Context.SnapshotCount;
        $itemIndex++
    ) {
        $item = $Context.Items.Item($itemIndex)
        if ($item.Class -ne 43) {
            continue
        }

        $metadata = Get-SingleEmailItemMetadata `
            -Item $item `
            -StoreID ([string]$Context.StoreID)
        if (
            [string]::Equals(
                [string]$metadata.Fingerprint,
                $TargetIdentifierSha256,
                [System.StringComparison]::OrdinalIgnoreCase
            )
        ) {
            $matches.Add([PSCustomObject]@{
                Item = $item
                Metadata = $metadata
            })
        }
    }

    if ($matches.Count -ne 1) {
        throw [System.IO.InvalidDataException]::new(
            "Target identifier did not resolve to exactly one Inbox email."
        )
    }

    $selected = $matches[0]
    $verifiedMetadata = Get-SingleEmailItemMetadata `
        -Item $selected.Item `
        -StoreID ([string]$Context.StoreID)
    if (
        -not [string]::Equals(
            [string]$verifiedMetadata.Fingerprint,
            $TargetIdentifierSha256,
            [System.StringComparison]::OrdinalIgnoreCase
        )
    ) {
        throw [System.IO.InvalidDataException]::new(
            "Target email identity changed during the read-only Inbox scan."
        )
    }

    return [PSCustomObject]@{
        Item = $selected.Item
        Metadata = $verifiedMetadata
    }
}


function New-SingleItemInboxAdapter {

    param(
        [Parameter(Mandatory = $true)]
        $Item,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$StoreID
    )

    $items = [PSCustomObject]@{
        Count = 1
        SelectedItem = $Item
    }
    $items | Add-Member -MemberType ScriptMethod -Name Sort -Value {
        param(
            [string]$Property,
            [bool]$Descending
        )
    }
    $items | Add-Member -MemberType ScriptMethod -Name Item -Value {
        param([int]$Index)
        if ($Index -ne 1) {
            throw [System.ArgumentOutOfRangeException]::new(
                "Index",
                "The isolated Inbox adapter contains only one item."
            )
        }
        return $this.SelectedItem
    }

    return [PSCustomObject]@{
        Items = $items
        StoreID = $StoreID
    }
}


function Assert-SingleEmailScratchRoot {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProductionProjectRoot,

        [Parameter(Mandatory = $true)]
        [string]$ScratchProjectRoot
    )

    $pathSeparators = [char[]]@(
        [System.IO.Path]::DirectorySeparatorChar,
        [System.IO.Path]::AltDirectorySeparatorChar
    )
    $productionRoot = [System.IO.Path]::GetFullPath(
        $ProductionProjectRoot
    ).TrimEnd($pathSeparators)
    $scratchRoot = [System.IO.Path]::GetFullPath(
        $ScratchProjectRoot
    ).TrimEnd($pathSeparators)
    $temporaryRoot = [System.IO.Path]::GetFullPath(
        [System.IO.Path]::GetTempPath()
    ).TrimEnd($pathSeparators)

    $temporaryPrefix = $temporaryRoot + [System.IO.Path]::DirectorySeparatorChar
    $productionPrefix = $productionRoot +
        [System.IO.Path]::DirectorySeparatorChar

    if (
        [string]::Equals(
            $productionRoot,
            $scratchRoot,
            [System.StringComparison]::OrdinalIgnoreCase
        ) -or
        $scratchRoot.StartsWith(
            $productionPrefix,
            [System.StringComparison]::OrdinalIgnoreCase
        ) -or
        -not $scratchRoot.StartsWith(
            $temporaryPrefix,
            [System.StringComparison]::OrdinalIgnoreCase
        )
    ) {
        throw [System.ArgumentException]::new(
            "Scratch project root must be a separate directory under the current user's temporary directory."
        )
    }
}


function Initialize-SingleEmailScratchProject {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProductionProjectRoot,

        [Parameter(Mandatory = $true)]
        [string]$ScratchProjectRoot,

        [Parameter(Mandatory = $true)]
        $FailureTrackingConfiguration
    )

    Assert-SingleEmailScratchRoot `
        -ProductionProjectRoot $ProductionProjectRoot `
        -ScratchProjectRoot $ScratchProjectRoot

    if (-not (Test-Path -LiteralPath $ScratchProjectRoot -PathType Container)) {
        New-Item -ItemType Directory -Path $ScratchProjectRoot -Force |
            Out-Null
    }

    foreach ($directory in @(
            "config",
            "state",
            "logs",
            "reports\incidents",
            "reports\failure-emails"
        )) {
        $path = Join-Path $ScratchProjectRoot $directory
        if (-not (Test-Path -LiteralPath $path -PathType Container)) {
            New-Item -ItemType Directory -Path $path -Force |
                Out-Null
        }
    }

    $sourceTemplate = Join-Path `
        $ProductionProjectRoot `
        "config\templates.json"
    if (-not (Test-Path -LiteralPath $sourceTemplate -PathType Leaf)) {
        throw [System.IO.FileNotFoundException]::new(
            "Failure alert template configuration is missing."
        )
    }
    $scratchTemplate = Join-Path `
        $ScratchProjectRoot `
        "config\templates.json"
    if (-not (Test-Path -LiteralPath $scratchTemplate -PathType Leaf)) {
        Copy-Item `
            -LiteralPath $sourceTemplate `
            -Destination $scratchTemplate |
            Out-Null
    }

    $trackingConfigurationPath = Join-Path `
        $ScratchProjectRoot `
        "config\failureEmailTracking.json"
    if (
        -not (Test-Path `
                -LiteralPath $trackingConfigurationPath `
                -PathType Leaf)
    ) {
        [PSCustomObject]@{
            exposeSenderEmailAddress = $false
            displayTimeZoneId = [string]$FailureTrackingConfiguration.DisplayTimeZoneId
            pageSize = [int]$FailureTrackingConfiguration.PageSize
        } |
            ConvertTo-Json -Depth 3 |
            Set-Content -LiteralPath $trackingConfigurationPath -Encoding UTF8
    }

    $disabledAIPath = Join-Path $ScratchProjectRoot "config\ai.json"
    if (-not (Test-Path -LiteralPath $disabledAIPath -PathType Leaf)) {
        [PSCustomObject]@{
            enabled = $false
            model = "disabled-for-isolated-validation"
            timeoutSeconds = 1
        } |
            ConvertTo-Json -Depth 3 |
            Set-Content -LiteralPath $disabledAIPath -Encoding UTF8
    }

    $disabledPatternsPath = Join-Path `
        $ScratchProjectRoot `
        "config\failurePatterns.json"
    if (-not (Test-Path -LiteralPath $disabledPatternsPath -PathType Leaf)) {
        [PSCustomObject]@{
            enabled = $false
            windowDays = 30
            minimumOccurrences = 2
            similarityThreshold = 0.6
        } |
            ConvertTo-Json -Depth 3 |
            Set-Content -LiteralPath $disabledPatternsPath -Encoding UTF8
    }

    $scratchStatePath = Join-Path `
        $ScratchProjectRoot `
        "state\processedEmails.json"
    if (-not (Test-Path -LiteralPath $scratchStatePath -PathType Leaf)) {
        [PSCustomObject]@{
            processedEntryIds = [string[]]@()
            processedIdentifiers = [string[]]@()
        } |
            ConvertTo-Json -Depth 3 |
            Set-Content -LiteralPath $scratchStatePath -Encoding UTF8
    }
}


function Invoke-SingleEmailValidationCore {

    param(
        [Parameter(Mandatory = $true)]
        $Inbox,

        [Parameter(Mandatory = $true)]
        [string]$TargetIdentifierSha256,

        [Parameter(Mandatory = $true)]
        [string]$ProductionProjectRoot,

        [Parameter(Mandatory = $true)]
        [string]$ScratchProjectRoot,

        [Parameter(Mandatory = $true)]
        $Configuration,

        [Parameter(Mandatory = $true)]
        $FailureTrackingConfiguration
    )

    $context = New-OutlookEmailBatchContext -Inbox $Inbox
    $target = Find-SingleEmailByIdentifierFingerprint `
        -Context $context `
        -TargetIdentifierSha256 $TargetIdentifierSha256

    if (Test-IsEmailProcessed `
            -Email $target.Metadata.Email `
            -ProjectRoot $ProductionProjectRoot) {
        throw [System.InvalidOperationException]::new(
            "Target email is already present in the production deduplication state."
        )
    }

    Initialize-SingleEmailScratchProject `
        -ProductionProjectRoot $ProductionProjectRoot `
        -ScratchProjectRoot $ScratchProjectRoot `
        -FailureTrackingConfiguration $FailureTrackingConfiguration

    $singleItemInbox = New-SingleItemInboxAdapter `
        -Item $target.Item `
        -StoreID ([string]$context.StoreID)
    $disabledAIConfiguration = [PSCustomObject]@{
        Enabled = $false
        Model = "disabled-for-isolated-validation"
        TimeoutSeconds = 1
    }
    $alertCache = [System.Collections.Generic.Dictionary[string, object]]::new(
        [System.StringComparer]::Ordinal
    )
    $cycle = Invoke-MonitoringCycle `
        -Inbox $singleItemInbox `
        -Configuration $Configuration `
        -ProjectRoot $ScratchProjectRoot `
        -Limit 1 `
        -CycleTimestamp (Get-Date) `
        -AlertCache $alertCache `
        -AIConfiguration $disabledAIConfiguration `
        -PatternConfiguration $null

    $dashboard = Get-OperationalDashboardData `
        -ProjectRoot $ScratchProjectRoot `
        -Now (Get-Date) `
        -FailureEmailNoDateFilter
    $monitoringLogs = @(
        Get-ChildItem `
            -LiteralPath (Join-Path $ScratchProjectRoot "logs") `
            -Filter "monitoring-*.jsonl" `
            -File `
            -ErrorAction SilentlyContinue
    )
    $logEntries = @(
        foreach ($file in $monitoringLogs) {
            Get-Content -LiteralPath $file.FullName |
                ForEach-Object { $_ | ConvertFrom-Json -ErrorAction Stop }
        }
    )
    $logEntry = $logEntries | Select-Object -Last 1
    if ($null -eq $logEntry) {
        throw [System.IO.InvalidDataException]::new(
            "Isolated validation did not produce a monitoring log record."
        )
    }

    $dashboardFailureRecord = $null
    if ($logEntry.Classification -eq "FAILURE") {
        $dashboardFailureRecord = @(
            $dashboard.FailureEmailTracking.Records
        ) | Select-Object -First 1
        if ($null -eq $dashboardFailureRecord) {
            throw [System.IO.InvalidDataException]::new(
                "Failure classification did not appear in isolated dashboard data."
            )
        }
    }

    $timeZoneId = [string]$dashboard.FailureEmailTracking.TimeZoneId
    $receivedTimeDetails = Get-SingleEmailReceivedTimeDetails `
        -Value $target.Metadata.ReceivedTime
    return [PSCustomObject]@{
        Processed = [int]$cycle.Processed
        DuplicatesSkipped = [int]$cycle.DuplicatesSkipped
        FlagPreviews = [int]$cycle.FlagPreviews
        Classification = [string]$logEntry.Classification
        ReceivedTimeUtc = [string]$logEntry.ReceivedTime
        ReceivedTimeStatus = [string]$logEntry.ReceivedTimeStatus
        ReceivedTimeOriginal = $receivedTimeDetails.OriginalText
        ReceivedTimeKind = $receivedTimeDetails.Kind
        ReceivedTimeSourceTimeZoneId = $receivedTimeDetails.SourceTimeZoneId
        ReceivedTimeSourceUtcOffset = $receivedTimeDetails.SourceUtcOffset
        ProcessedAtUtc = [string]$logEntry.ProcessedAt
        ReceivedTimeDisplayed = Format-FailureEmailTrackingTimestamp `
            -Value $logEntry.ReceivedTime `
            -TimeZoneId $timeZoneId `
            -TimestampStatus $logEntry.ReceivedTimeStatus
        ProcessedAtDisplayed = Format-FailureEmailTrackingTimestamp `
            -Value $logEntry.ProcessedAt `
            -TimeZoneId $timeZoneId
        FailureRegisterCount = [int]$dashboard.FailureEmailTracking.TotalRecords
        FailureRegisterReceivedTime = if (
            $null -eq $dashboardFailureRecord
        ) {
            $null
        }
        else {
            [string]$dashboardFailureRecord.ReceivedTime
        }
        FailureRegisterProcessedAt = if (
            $null -eq $dashboardFailureRecord
        ) {
            $null
        }
        else {
            [string]$dashboardFailureRecord.ProcessedAt
        }
    }
}


function Get-SingleEmailProductionSnapshot {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot
    )

    $snapshot = [System.Collections.Generic.SortedDictionary[string, string]]::new(
        [System.StringComparer]::OrdinalIgnoreCase
    )
    $resolvedRoot = [System.IO.Path]::GetFullPath($ProjectRoot)

    foreach ($relativeRoot in @("state", "logs", "reports")) {
        $rootPath = Join-Path $resolvedRoot $relativeRoot
        if (-not (Test-Path -LiteralPath $rootPath -PathType Container)) {
            $snapshot.Add($relativeRoot, "MISSING")
            continue
        }

        $rootInfo = Get-Item -LiteralPath $rootPath -ErrorAction Stop
        $snapshot.Add(
            ("D:" + $relativeRoot),
            [string]$rootInfo.LastWriteTimeUtc.Ticks
        )
        $entries = @(
            Get-ChildItem `
                -LiteralPath $rootPath `
                -Force `
                -Recurse `
                -ErrorAction Stop
        )
        foreach ($entry in $entries) {
            $relativePath = $entry.FullName.Substring(
                $resolvedRoot.Length
            ).TrimStart("\", "/")
            if ($entry.PSIsContainer) {
                $snapshot.Add(
                    ("D:" + $relativePath),
                    [string]$entry.LastWriteTimeUtc.Ticks
                )
                continue
            }

            $hash = (Get-FileHash `
                    -LiteralPath $entry.FullName `
                    -Algorithm SHA256 `
                    -ErrorAction Stop).Hash
            $snapshot.Add(
                ("F:" + $relativePath),
                ("{0}|{1}|{2}" -f @(
                    $entry.Length,
                    $entry.LastWriteTimeUtc.Ticks,
                    $hash
                ))
            )
        }
    }

    return $snapshot
}


function Enter-SingleEmailValidationExclusivity {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot
    )

    $lockPath = Get-ExecutionLockPath -ProjectRoot $ProjectRoot
    if (Test-Path -LiteralPath $lockPath -PathType Leaf) {
        throw [System.InvalidOperationException]::new(
            "A monitor lock file exists; isolated validation stopped without changing it."
        )
    }

    $mutexName = Get-ExecutionMutexName -ProjectRoot $ProjectRoot
    $mutex = [System.Threading.Mutex]::new($false, $mutexName)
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
                "Another monitor owns the application mutex; isolated validation stopped."
            )
        }

        if (Test-Path -LiteralPath $lockPath -PathType Leaf) {
            throw [System.InvalidOperationException]::new(
                "A monitor lock file appeared during validation startup; isolated validation stopped."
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


function Compare-SingleEmailProductionSnapshots {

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
            -not [string]::Equals(
                [string]$Before[$key],
                [string]$After[$key],
                [System.StringComparison]::Ordinal
            )
        ) {
            return $false
        }
    }
    return $true
}


function Invoke-SingleEmailValidationRunner {

    param(
        [Parameter(Mandatory = $true)]
        [string]$TargetIdentifierSha256,

        [Parameter(Mandatory = $true)]
        [string]$ProductionProjectRoot
    )

    $resolvedProductionRoot = [System.IO.Path]::GetFullPath(
        $ProductionProjectRoot
    )
    if (
        [System.Threading.Thread]::CurrentThread.ApartmentState -ne
        [System.Threading.ApartmentState]::STA
    ) {
        throw [System.InvalidOperationException]::new(
            "Run the isolated Outlook validation from a Windows PowerShell STA session."
        )
    }

    $exclusivity = $null
    $scratchRoot = $null
    $scratchRootOwned = $false
    try {
        $exclusivity = Enter-SingleEmailValidationExclusivity `
            -ProjectRoot $resolvedProductionRoot

        $productionSnapshotBefore = Get-SingleEmailProductionSnapshot `
            -ProjectRoot $resolvedProductionRoot
        $configuration = Get-GeneralMonitoringConfiguration `
            -ProjectRoot $resolvedProductionRoot
        $trackingConfiguration = Get-FailureEmailTrackingConfiguration `
            -ProjectRoot $resolvedProductionRoot
        Get-FailureAlertTemplateConfiguration `
            -ProjectRoot $resolvedProductionRoot |
            Out-Null

        $connection = Connect-Outlook
        $scratchRoot = Join-Path `
            ([System.IO.Path]::GetTempPath()) `
            ("OutlookEmailMonitor-SingleEmail-" +
                [guid]::NewGuid().ToString("N"))
        if (Test-Path -LiteralPath $scratchRoot) {
            throw [System.IO.IOException]::new(
                "The isolated validation directory already exists."
            )
        }
        $scratchRootOwned = $true
        $result = Invoke-SingleEmailValidationCore `
            -Inbox $connection.Inbox `
            -TargetIdentifierSha256 $TargetIdentifierSha256 `
            -ProductionProjectRoot $resolvedProductionRoot `
            -ScratchProjectRoot $scratchRoot `
            -Configuration $configuration `
            -FailureTrackingConfiguration $trackingConfiguration

        $productionSnapshotAfter = Get-SingleEmailProductionSnapshot `
            -ProjectRoot $resolvedProductionRoot
        if (-not (Compare-SingleEmailProductionSnapshots `
                    -Before $productionSnapshotBefore `
                    -After $productionSnapshotAfter)) {
            throw [System.IO.IOException]::new(
                "Production state, logs, or reports changed during isolated validation."
            )
        }

        [PSCustomObject]@{
            Processed = $result.Processed
            DuplicatesSkipped = $result.DuplicatesSkipped
            FlagPreviews = $result.FlagPreviews
            Classification = $result.Classification
            ReceivedTimeUtc = $result.ReceivedTimeUtc
            ReceivedTimeStatus = $result.ReceivedTimeStatus
            ReceivedTimeOriginal = $result.ReceivedTimeOriginal
            ReceivedTimeKind = $result.ReceivedTimeKind
            ReceivedTimeSourceTimeZoneId = $result.ReceivedTimeSourceTimeZoneId
            ReceivedTimeSourceUtcOffset = $result.ReceivedTimeSourceUtcOffset
            ProcessedAtUtc = $result.ProcessedAtUtc
            ReceivedTimeDisplayed = $result.ReceivedTimeDisplayed
            ProcessedAtDisplayed = $result.ProcessedAtDisplayed
            FailureRegisterCount = $result.FailureRegisterCount
            FailureRegisterReceivedTime = $result.FailureRegisterReceivedTime
            FailureRegisterProcessedAt = $result.FailureRegisterProcessedAt
            ProductionFilesUnchanged = $true
        }
    }
    finally {
        if (
            $null -ne $scratchRoot -and
            $scratchRootOwned -and
            (Test-Path -LiteralPath $scratchRoot -PathType Container)
        ) {
            $resolvedScratchRoot = [System.IO.Path]::GetFullPath($scratchRoot)
            $temporaryRoot = [System.IO.Path]::GetFullPath(
                [System.IO.Path]::GetTempPath()
            ).TrimEnd(
                [char[]]@(
                    [System.IO.Path]::DirectorySeparatorChar,
                    [System.IO.Path]::AltDirectorySeparatorChar
                )
            ) + [System.IO.Path]::DirectorySeparatorChar
            if (
                $resolvedScratchRoot.StartsWith(
                    $temporaryRoot,
                    [System.StringComparison]::OrdinalIgnoreCase
                ) -and
                [System.IO.Path]::GetFileName($resolvedScratchRoot) -like
                    "OutlookEmailMonitor-SingleEmail-*"
            ) {
                Remove-Item -LiteralPath $resolvedScratchRoot -Recurse -Force
            }
        }

        if ($null -ne $exclusivity -and $exclusivity.Acquired) {
            $exclusivity.Mutex.ReleaseMutex()
        }
        if ($null -ne $exclusivity) {
            $exclusivity.Mutex.Dispose()
        }
    }
}


if ($MyInvocation.InvocationName -ne ".") {
    if (
        -not [string]::IsNullOrWhiteSpace($CandidateSubject) -and
        -not [string]::IsNullOrWhiteSpace($TargetIdentifierSha256)
    ) {
        throw "Specify either CandidateSubject for read-only preview or TargetIdentifierSha256 for isolated validation, not both."
    }

    $productionRoot = $script:SingleEmailValidationProjectRoot
    if (-not [string]::IsNullOrWhiteSpace($CandidateSubject)) {
        if (
            [System.Threading.Thread]::CurrentThread.ApartmentState -ne
            [System.Threading.ApartmentState]::STA
        ) {
            throw [System.InvalidOperationException]::new(
                "Run the Outlook candidate preview from a Windows PowerShell STA session."
            )
        }
        $connection = Connect-Outlook
        $preview = Get-SingleEmailCandidatePreview `
            -Inbox $connection.Inbox `
            -CandidateSubject $CandidateSubject `
            -ProjectRoot $productionRoot
        if ($preview.Count -eq 0) {
            Write-Host "No exact subject candidate was found. No email was processed."
        }
        else {
            Write-Output (
                Format-SingleEmailCandidatePreview `
                    -Candidates $preview
            )
        }
        return
    }

    if ([string]::IsNullOrWhiteSpace($TargetIdentifierSha256)) {
        throw "Use CandidateSubject for read-only discovery or provide TargetIdentifierSha256 to run isolated validation."
    }

    $result = Invoke-SingleEmailValidationRunner `
        -TargetIdentifierSha256 $TargetIdentifierSha256 `
        -ProductionProjectRoot $productionRoot
    $result | Format-List
}
