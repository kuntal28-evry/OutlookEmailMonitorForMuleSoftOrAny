$script:FailureEmailTrackingProjectRoot = Split-Path -Parent (
    Split-Path -Parent $PSScriptRoot
)
$script:FailureEmailTrackingIndexCache = @{}
$script:FailureEmailTrackingConfigurationCache = @{}


function Get-FailureEmailTrackingConfiguration {

    param(
        [string]$ProjectRoot = $script:FailureEmailTrackingProjectRoot
    )

    $defaults = [PSCustomObject]@{
        ExposeSenderEmailAddress = $false
        DisplayTimeZoneId = "Local"
        PageSize = 100
    }
    $configurationPath = Join-Path $ProjectRoot "config\failureEmailTracking.json"
    $cacheKey = [System.IO.Path]::GetFullPath($configurationPath)
    $signature = "missing"
    if (Test-Path -LiteralPath $configurationPath -PathType Leaf) {
        $file = Get-Item -LiteralPath $configurationPath -ErrorAction Stop
        $signature = "{0}|{1}" -f $file.Length, $file.LastWriteTimeUtc.Ticks
    }
    if (
        $script:FailureEmailTrackingConfigurationCache.ContainsKey($cacheKey) -and
        $script:FailureEmailTrackingConfigurationCache[$cacheKey].Signature -eq
            $signature
    ) {
        return $script:FailureEmailTrackingConfigurationCache[$cacheKey].Value
    }

    if (-not (Test-Path -LiteralPath $configurationPath -PathType Leaf)) {
        $script:FailureEmailTrackingConfigurationCache[$cacheKey] =
            [PSCustomObject]@{
                Signature = $signature
                Value = $defaults
            }
        return $defaults
    }

    try {
        $configuration = Get-Content `
            -LiteralPath $configurationPath `
            -Raw `
            -ErrorAction Stop |
            ConvertFrom-Json -ErrorAction Stop
    }
    catch {
        throw [System.IO.InvalidDataException]::new(
            "Failure-email tracking configuration is unreadable or invalid."
        )
    }

    if (
        $null -eq $configuration -or
        $configuration.ExposeSenderEmailAddress -isnot [bool] -or
        [string]::IsNullOrWhiteSpace([string]$configuration.DisplayTimeZoneId) -or
        $configuration.PageSize -isnot [ValueType] -or
        [int]$configuration.PageSize -lt 1 -or
        [int]$configuration.PageSize -gt 500
    ) {
        throw [System.IO.InvalidDataException]::new(
            "Failure-email tracking configuration has invalid privacy, timezone, or page-size settings."
        )
    }

    $timeZoneId = [string]$configuration.DisplayTimeZoneId
    if ($timeZoneId -ne "Local") {
        try {
            [void][System.TimeZoneInfo]::FindSystemTimeZoneById($timeZoneId)
        }
        catch {
            throw [System.IO.InvalidDataException]::new(
                "Failure-email tracking configuration names an unknown timezone."
            )
        }
    }

    $validatedConfiguration = [PSCustomObject]@{
        ExposeSenderEmailAddress = [bool]$configuration.ExposeSenderEmailAddress
        DisplayTimeZoneId = $timeZoneId
        PageSize = [int]$configuration.PageSize
    }
    $script:FailureEmailTrackingConfigurationCache[$cacheKey] =
        [PSCustomObject]@{
            Signature = $signature
            Value = $validatedConfiguration
        }

    return $validatedConfiguration
}


function Get-FailureEmailDisplayTimeZone {

    param(
        [Parameter(Mandatory = $true)]
        $Configuration
    )

    if ([string]$Configuration.DisplayTimeZoneId -eq "Local") {
        return [System.TimeZoneInfo]::Local
    }

    return [System.TimeZoneInfo]::FindSystemTimeZoneById(
        [string]$Configuration.DisplayTimeZoneId
    )
}


function ConvertTo-FailureEmailTimestamp {

    param(
        $Value
    )

    if ($null -eq $Value -or [string]::IsNullOrWhiteSpace([string]$Value)) {
        return $null
    }

    if ($Value -is [datetimeoffset]) {
        return [datetimeoffset]$Value
    }
    if ($Value -is [datetime]) {
        $dateTime = [datetime]$Value
        if ($dateTime.Kind -eq [System.DateTimeKind]::Unspecified) {
            $localOffset = [System.TimeZoneInfo]::Local.GetUtcOffset($dateTime)
            return [datetimeoffset]::new($dateTime, $localOffset)
        }
        return [datetimeoffset]::new($dateTime)
    }

    $timestamp = [datetimeoffset]::MinValue
    if (-not [datetimeoffset]::TryParse(
            [string]$Value,
            [System.Globalization.CultureInfo]::InvariantCulture,
            [System.Globalization.DateTimeStyles]::AssumeLocal,
            [ref]$timestamp
        )) {
        return $null
    }

    return $timestamp
}


function Get-FailureEmailSafeText {

    param(
        [string]$Text,
        [int]$MaximumLength = 500,
        [switch]$PreserveIdentifier
    )

    if ([string]::IsNullOrWhiteSpace($Text)) {
        return ""
    }

    $safeText = ConvertTo-IncidentSafeText `
        -Text $Text `
        -MaximumLength $MaximumLength `
        -PreserveIdentifier:$PreserveIdentifier
    $safeText = [regex]::Replace($safeText, "\s+", " ").Trim()
    if ($safeText.Length -gt $MaximumLength) {
        $safeText = $safeText.Substring(0, $MaximumLength)
    }

    return $safeText
}


function Get-FailureEmailRegisterHash {

    param(
        [Parameter(Mandatory = $true)]
        [string]$Identifier
    )

    $sha256 = [System.Security.Cryptography.SHA256]::Create()
    try {
        $bytes = [System.Text.Encoding]::UTF8.GetBytes($Identifier)
        return ([System.BitConverter]::ToString(
            $sha256.ComputeHash($bytes)
        )).Replace("-", "")
    }
    finally {
        $sha256.Dispose()
    }
}


function Get-FailureEmailRegisterIndex {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,

        [Parameter(Mandatory = $true)]
        [string]$Hash
    )

    $prefix = $Hash.Substring(0, 2)
    $indexPath = Join-Path `
        (Join-Path $ProjectRoot "state\failureEmailRegisterIndex") `
        ($prefix + ".txt")
    $cacheKey = [System.IO.Path]::GetFullPath($indexPath)

    if (-not $script:FailureEmailTrackingIndexCache.ContainsKey($cacheKey)) {
        $hashes = [System.Collections.Generic.HashSet[string]]::new(
            [System.StringComparer]::Ordinal
        )
        if (Test-Path -LiteralPath $indexPath -PathType Leaf) {
            try {
                foreach ($line in [System.IO.File]::ReadLines($indexPath)) {
                    $storedHash = [string]$line
                    if ($storedHash -notmatch "^[A-Fa-f0-9]{64}$") {
                        throw [System.IO.InvalidDataException]::new(
                            "Failure-email register index contains an invalid entry."
                        )
                    }
                    $null = $hashes.Add($storedHash.ToUpperInvariant())
                }
            }
            catch {
                if ($_.Exception -is [System.IO.InvalidDataException]) {
                    throw
                }
                throw [System.IO.InvalidDataException]::new(
                    "Failure-email register index is unreadable."
                )
            }
        }
        $script:FailureEmailTrackingIndexCache[$cacheKey] = $hashes
    }

    return [PSCustomObject]@{
        Path = $indexPath
        Hashes = $script:FailureEmailTrackingIndexCache[$cacheKey]
    }
}


function Test-FailureEmailRegisterPartition {

    param(
        [string]$Path,
        [string]$ReliableReference
    )

    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        return $false
    }

    $reader = $null
    try {
        $reader = [System.IO.File]::OpenText($Path)
        while ($null -ne ($line = $reader.ReadLine())) {
            if ([string]::IsNullOrWhiteSpace([string]$line)) {
                continue
            }
            try {
                $record = [string]$line | ConvertFrom-Json -ErrorAction Stop
                if (
                    [string]$record.ReliableReference -ceq
                    $ReliableReference
                ) {
                    return $true
                }
            }
            catch {
                continue
            }
        }
    }
    finally {
        if ($null -ne $reader) {
            $reader.Dispose()
        }
    }

    return $false
}


function Add-FailureEmailRecord {

    param(
        [Parameter(Mandatory = $true)]
        $Email,

        [Parameter(Mandatory = $true)]
        $Classification,

        [Parameter(Mandatory = $true)]
        [string]$NotificationStatus,

        [string]$IncidentId,

        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot
    )

    if ([string]$Classification.Status -ine "FAILURE") {
        throw [System.ArgumentException]::new(
            "Only FAILURE classifications can be added to the failure-email register."
        )
    }

    $identifier = Get-EmailProcessingIdentifier -Email $Email
    $hash = Get-FailureEmailRegisterHash -Identifier $identifier
    $reliableReference = "MAIL-" + $hash.Substring(0, 24)
    $receivedTime = $null
    $receivedTimeStatus = "Missing"
    if ($null -ne $Email.PSObject.Properties["ReceivedTime"]) {
        if ($null -ne $Email.ReceivedTime) {
            $receivedTime = ConvertTo-FailureEmailTimestamp `
                -Value $Email.ReceivedTime
            $receivedTimeStatus = if ($null -eq $receivedTime) {
                "Invalid"
            }
            else {
                "Available"
            }
        }
    }
    $processedTime = $null
    if ($null -ne $Email.PSObject.Properties["ProcessedAt"]) {
        $processedTime = ConvertTo-FailureEmailTimestamp -Value $Email.ProcessedAt
    }
    if ($null -eq $processedTime) {
        $processedTime = [datetimeoffset]::Now
    }

    $configuration = Get-FailureEmailTrackingConfiguration `
        -ProjectRoot $ProjectRoot
    $senderAddress = "[REDACTED]"
    if ($configuration.ExposeSenderEmailAddress) {
        $candidateAddress = ([string]$Email.SenderEmailAddress).Trim()
        if (
            $candidateAddress.Length -le 320 -and
            $candidateAddress -match
                '^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}$'
        ) {
            $senderAddress = $candidateAddress
        }
        else {
            $senderAddress = "Not available"
        }
    }

    $partition = "undated"
    if ($null -ne $receivedTime) {
        $partition = $receivedTime.UtcDateTime.ToString("yyyy-MM-dd")
    }
    $registerDirectory = Join-Path $ProjectRoot "reports\failure-emails"
    $registerPath = Join-Path $registerDirectory ($partition + ".jsonl")
    $index = Get-FailureEmailRegisterIndex -ProjectRoot $ProjectRoot -Hash $hash

    if (
        $index.Hashes.Contains($hash) -or
        (Test-FailureEmailRegisterPartition `
            -Path $registerPath `
            -ReliableReference $reliableReference)
    ) {
        if (-not $index.Hashes.Contains($hash)) {
            $indexDirectory = Split-Path -Parent $index.Path
            if (-not (Test-Path -LiteralPath $indexDirectory -PathType Container)) {
                New-Item -ItemType Directory -Path $indexDirectory -Force |
                    Out-Null
            }
            [System.IO.File]::AppendAllText(
                $index.Path,
                $hash + [Environment]::NewLine,
                [System.Text.UTF8Encoding]::new($false)
            )
            $null = $index.Hashes.Add($hash)
        }
        return $false
    }

    $matchedFailures = @()
    if ($null -ne $Classification.PSObject.Properties["MatchedFailures"]) {
        $matchedFailures = @(
            foreach ($condition in @($Classification.MatchedFailures)) {
                $safeCondition = Get-FailureEmailSafeText `
                    -Text ([string]$condition)
                if (-not [string]::IsNullOrWhiteSpace($safeCondition)) {
                    $safeCondition
                }
            }
        )
    }

    $record = [PSCustomObject]@{
        SchemaVersion = 1
        ReliableReference = $reliableReference
        Fingerprint = $hash
        ReceivedTime = if ($null -eq $receivedTime) {
            $null
        }
        else {
            $receivedTime.ToUniversalTime().ToString("o")
        }
        ReceivedTimeStatus = $receivedTimeStatus
        ProcessedAt = $processedTime.ToUniversalTime().ToString("o")
        SenderDisplayName = Get-FailureEmailSafeText `
            -Text ([string]$Email.SenderName) `
            -MaximumLength 200
        SenderEmailAddress = $senderAddress
        Subject = Get-FailureEmailSafeText `
            -Text ([string]$Email.Subject) `
            -MaximumLength 500
        Application = Get-FailureEmailSafeText `
            -Text ([string]$Email.Application) `
            -MaximumLength 120
        SourceId = Get-FailureEmailSafeText `
            -Text ([string]$Email.SourceId) `
            -MaximumLength 64
        Classification = "FAILURE"
        FailureReason = Get-FailureEmailSafeText `
            -Text ([string]$Classification.Reason) `
            -MaximumLength 500
        ErrorCode = Get-FailureEmailSafeText `
            -Text ([string]$Classification.ErrorCode) `
            -MaximumLength ([int]::MaxValue) `
            -PreserveIdentifier
        ErrorCategory = Get-FailureEmailSafeText `
            -Text ([string]$Classification.ErrorCategory) `
            -MaximumLength 120
        ErrorMessage = Get-FailureEmailSafeText `
            -Text ([string]$Classification.ErrorMessage) `
            -MaximumLength 500
        ErrorDescription = Get-FailureEmailSafeText `
            -Text ([string]$Classification.ErrorDescription) `
            -MaximumLength 500
        MatchedFailureConditions = @($matchedFailures)
        IncidentId = Get-FailureEmailSafeText `
            -Text $IncidentId `
            -MaximumLength 64
        NotificationStatus = Get-FailureEmailSafeText `
            -Text $NotificationStatus `
            -MaximumLength 80
    }
    $json = ConvertTo-Json -InputObject $record -Depth 6 -Compress

    try {
        if (-not (Test-Path -LiteralPath $registerDirectory -PathType Container)) {
            New-Item -ItemType Directory -Path $registerDirectory -Force |
                Out-Null
        }
        [System.IO.File]::AppendAllText(
            $registerPath,
            $json + [Environment]::NewLine,
            [System.Text.UTF8Encoding]::new($false)
        )

        $indexDirectory = Split-Path -Parent $index.Path
        if (-not (Test-Path -LiteralPath $indexDirectory -PathType Container)) {
            New-Item -ItemType Directory -Path $indexDirectory -Force |
                Out-Null
        }
        [System.IO.File]::AppendAllText(
            $index.Path,
            $hash + [Environment]::NewLine,
            [System.Text.UTF8Encoding]::new($false)
        )
        $null = $index.Hashes.Add($hash)
    }
    catch {
        throw [System.IO.IOException]::new(
            "Unable to persist the failure-email register record."
        )
    }

    return $true
}


function Compare-FailureEmailTrackingRecord {

    param(
        $Left,
        $Right,
        [ValidateSet("NewestFirst", "OldestFirst")]
        [string]$SortOrder
    )

    $leftTime = [datetimeoffset]::MinValue
    $rightTime = [datetimeoffset]::MinValue
    if ($null -ne $Left.ReceivedTime) {
        $leftTime = [datetimeoffset]$Left.ReceivedTime
    }
    if ($null -ne $Right.ReceivedTime) {
        $rightTime = [datetimeoffset]$Right.ReceivedTime
    }

    $comparison = $leftTime.UtcDateTime.Ticks.CompareTo(
        $rightTime.UtcDateTime.Ticks
    )
    if ($SortOrder -eq "NewestFirst") {
        $comparison = -$comparison
    }
    if ($comparison -eq 0) {
        $comparison = [string]::CompareOrdinal(
            [string]$Left.ReliableReference,
            [string]$Right.ReliableReference
        )
    }
    return $comparison
}


function Get-FailureEmailTrackingPageRaw {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,

        [datetime]$StartDate = [datetime]::MinValue,

        [datetime]$EndDate = [datetime]::MaxValue,

        [string]$SenderFilter = "",

        [string]$SubjectSearch = "",

        [ValidateSet("All", "FAILURE")]
        [string]$ClassificationFilter = "All",

        [ValidateSet("NewestFirst", "OldestFirst")]
        [string]$SortOrder = "NewestFirst",

        [ValidateRange(1, 500)]
        [int]$PageNumber = 1,

        [switch]$NoDateFilter,

        [switch]$AllMatching
    )

    $resolvedRoot = [System.IO.Path]::GetFullPath($ProjectRoot)
    $registerDirectory = Join-Path $resolvedRoot "reports\failure-emails"
    $issues = [System.Collections.Generic.List[string]]::new()
    $configuration = $null
    try {
        $configuration = Get-FailureEmailTrackingConfiguration `
            -ProjectRoot $resolvedRoot
    }
    catch {
        return [PSCustomObject]@{
            Availability = "Unavailable"
            Records = @()
            TotalRecords = $null
            PageNumber = $PageNumber
            PageSize = $null
            PageCount = $null
            MaximumPageNumber = $null
            TimeZoneId = "Local"
            ExposeSenderEmailAddress = $false
            InvalidRecordCount = 0
            DataQualityIssues = @("Failure-email tracking configuration is invalid.")
        }
    }

    $timeZone = Get-FailureEmailDisplayTimeZone -Configuration $configuration
    $startEnabled = $StartDate -ne [datetime]::MinValue
    $endEnabled = $EndDate -ne [datetime]::MaxValue
    if ($startEnabled -and $endEnabled -and $StartDate.Date -gt $EndDate.Date) {
        return [PSCustomObject]@{
            Availability = "InvalidFilter"
            Records = @()
            TotalRecords = 0
            PageNumber = $PageNumber
            PageSize = $configuration.PageSize
            PageCount = 0
            MaximumPageNumber = [int][Math]::Max(
                1,
                [Math]::Floor(50000 / [double]$configuration.PageSize)
            )
            TimeZoneId = $timeZone.Id
            ExposeSenderEmailAddress = $configuration.ExposeSenderEmailAddress
            InvalidRecordCount = 0
            DataQualityIssues = @("The start date must not be later than the end date.")
        }
    }

    if (-not $startEnabled -and -not $endEnabled -and -not $NoDateFilter) {
        $endLocal = [System.TimeZoneInfo]::ConvertTime(
            [datetimeoffset]::Now,
            $timeZone
        ).Date
        $StartDate = $endLocal.AddDays(-29)
        $EndDate = $endLocal
        $startEnabled = $true
        $endEnabled = $true
    }
    elseif (-not $startEnabled) {
        $StartDate = $EndDate.Date.AddDays(-29)
        $startEnabled = $true
    }
    elseif (-not $endEnabled) {
        $EndDate = [System.TimeZoneInfo]::ConvertTime(
            [datetimeoffset]::Now,
            $timeZone
        ).Date
        $endEnabled = $true
    }

    $pageSize = [int]$configuration.PageSize
    $maximumRetainedRecords = 50000
    $maximumPageNumber = [int][Math]::Max(
        1,
        [Math]::Floor($maximumRetainedRecords / [double]$pageSize)
    )
    if ($PageNumber -gt $maximumPageNumber) {
        return [PSCustomObject]@{
            Availability = "InvalidFilter"
            Records = @()
            TotalRecords = $null
            PageNumber = $PageNumber
            PageSize = $pageSize
            PageCount = $null
            MaximumPageNumber = $maximumPageNumber
            TimeZoneId = $timeZone.Id
            ExposeSenderEmailAddress = $configuration.ExposeSenderEmailAddress
            InvalidRecordCount = 0
            DataQualityIssues = @(
                "Narrow the date range to view records beyond the bounded page limit."
            )
        }
    }
    $retainCount = if ($AllMatching) {
        $maximumRetainedRecords
    }
    else {
        [Math]::Min(
            $maximumRetainedRecords,
            ($PageNumber * $pageSize)
        )
    }
    $totalRecords = 0
    $invalidRecordCount = 0
    $orderedRecords = [System.Collections.Generic.List[object]]::new()
    $dateFilterEnabled = (
        -not $NoDateFilter -and
        ($startEnabled -or $endEnabled)
    )
    $startUtcDate = [datetime]::MinValue
    $endUtcDate = [datetime]::MaxValue
    if ($dateFilterEnabled) {
        $startUtcDate = $StartDate.Date.AddDays(-1)
        $endUtcDate = $EndDate.Date.AddDays(1)
    }

    if (Test-Path -LiteralPath $registerDirectory -PathType Container) {
        try {
            $files = @(
                Get-ChildItem `
                    -LiteralPath $registerDirectory `
                    -Filter "*.jsonl" `
                    -File `
                    -ErrorAction Stop |
                    Where-Object {
                        if ($_.BaseName -eq "undated") {
                            return -not $dateFilterEnabled
                        }
                        if ($_.BaseName -notmatch "^\d{4}-\d{2}-\d{2}$") {
                            return $false
                        }
                        if (-not $dateFilterEnabled) {
                            return $true
                        }
                        $partitionDate = [datetime]::MinValue
                        if (-not [datetime]::TryParseExact(
                                $_.BaseName,
                                "yyyy-MM-dd",
                                [System.Globalization.CultureInfo]::InvariantCulture,
                                [System.Globalization.DateTimeStyles]::None,
                                [ref]$partitionDate
                            )) {
                            return $false
                        }
                        return (
                            $partitionDate.Date -ge $startUtcDate.Date -and
                            $partitionDate.Date -le $endUtcDate.Date
                        )
                    }
            )
        }
        catch {
            $issues.Add("Failure-email register files could not be enumerated.")
            $files = @()
        }

        foreach ($file in $files) {
            $reader = $null
            try {
                $reader = [System.IO.File]::OpenText($file.FullName)
                while ($null -ne ($line = $reader.ReadLine())) {
                    if ([string]::IsNullOrWhiteSpace([string]$line)) {
                        continue
                    }
                    try {
                        $stored = [string]$line |
                            ConvertFrom-Json -ErrorAction Stop
                        $reference = [string]$stored.ReliableReference
                        $processedTime = ConvertTo-FailureEmailTimestamp `
                            -Value $stored.ProcessedAt
                        $receivedTime = ConvertTo-FailureEmailTimestamp `
                            -Value $stored.ReceivedTime
                        $receivedTimeStatus = [string]$stored.ReceivedTimeStatus
                        if ([string]::IsNullOrWhiteSpace($receivedTimeStatus)) {
                            $receivedTimeStatus = if (
                                [string]::IsNullOrWhiteSpace(
                                    [string]$stored.ReceivedTime
                                )
                            ) {
                                "Missing"
                            }
                            else {
                                "Available"
                            }
                        }
                        if (
                            $receivedTimeStatus -notin @(
                                "Available",
                                "Missing",
                                "Invalid"
                            ) -or
                            (
                                $receivedTimeStatus -eq "Available" -and
                                $null -eq $receivedTime
                            )
                        ) {
                            $receivedTimeStatus = "Invalid"
                        }
                        if ($receivedTimeStatus -eq "Invalid") {
                            $invalidRecordCount++
                        }
                        if (
                            [int]$stored.SchemaVersion -ne 1 -or
                            $reference -notmatch "^MAIL-[A-Fa-f0-9]{24}$" -or
                            [string]$stored.Classification -cne "FAILURE" -or
                            ($null -eq $processedTime -and $null -eq $receivedTime)
                        ) {
                            $invalidRecordCount++
                            continue
                        }

                        if ($dateFilterEnabled) {
                            if ($null -eq $receivedTime) {
                                continue
                            }
                            $localReceivedTime = [System.TimeZoneInfo]::ConvertTime(
                                $receivedTime,
                                $timeZone
                            )
                            if (
                                $localReceivedTime.Date -lt $StartDate.Date -or
                                $localReceivedTime.Date -gt $EndDate.Date
                            ) {
                                continue
                            }
                        }

                        $senderName = Get-FailureEmailSafeText `
                            -Text ([string]$stored.SenderDisplayName) `
                            -MaximumLength 200
                        $senderAddress = "[REDACTED]"
                        if ($configuration.ExposeSenderEmailAddress) {
                            $storedAddress = [string]$stored.SenderEmailAddress
                            if (
                                $storedAddress.Length -le 320 -and
                                $storedAddress -match
                                '^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}$'
                            ) {
                                $senderAddress = $storedAddress
                            }
                            else {
                                $senderAddress = "Not available"
                            }
                        }
                        $senderText = $senderName
                        if (
                            $configuration.ExposeSenderEmailAddress -and
                            -not [string]::IsNullOrWhiteSpace($senderAddress) -and
                            $senderAddress -ne "[REDACTED]" -and
                            $senderAddress -ne "Not available"
                        ) {
                            $senderText += " <$senderAddress>"
                        }

                        $subject = Get-FailureEmailSafeText `
                            -Text ([string]$stored.Subject) `
                            -MaximumLength 500
                        $senderTerm = [string]$SenderFilter
                        if (
                            -not [string]::IsNullOrWhiteSpace($senderTerm) -and
                            $senderName.IndexOf(
                                $senderTerm,
                                [System.StringComparison]::OrdinalIgnoreCase
                            ) -lt 0 -and
                            $senderAddress.IndexOf(
                                $senderTerm,
                                [System.StringComparison]::OrdinalIgnoreCase
                            ) -lt 0
                        ) {
                            continue
                        }
                        if (
                            -not [string]::IsNullOrWhiteSpace($SubjectSearch) -and
                            $subject.IndexOf(
                                $SubjectSearch,
                                [System.StringComparison]::OrdinalIgnoreCase
                            ) -lt 0
                        ) {
                            continue
                        }
                        if (
                            $ClassificationFilter -ne "All" -and
                            [string]$stored.Classification -ne $ClassificationFilter
                        ) {
                            continue
                        }

                        $record = [PSCustomObject]@{
                            ReceivedTime = if ($null -eq $receivedTime) {
                                $null
                            }
                            else {
                                $receivedTime.ToUniversalTime().ToString("o")
                            }
                            ReceivedTimeStatus = $receivedTimeStatus
                            ProcessedAt = if ($null -eq $processedTime) {
                                $null
                            }
                            else {
                                $processedTime.ToUniversalTime().ToString("o")
                            }
                            Sender = if (
                                [string]::IsNullOrWhiteSpace($senderText)
                            ) {
                                "Not available"
                            }
                            else {
                                $senderText
                            }
                            Subject = if (
                                [string]::IsNullOrWhiteSpace($subject)
                            ) {
                                "Not available"
                            }
                            else {
                                $subject
                            }
                            Application = Get-FailureEmailSafeText `
                                -Text ([string]$stored.Application) `
                                -MaximumLength 120
                            SourceId = Get-FailureEmailSafeText `
                                -Text ([string]$stored.SourceId) `
                                -MaximumLength 64
                            Classification = "FAILURE"
                            FailureReason = Get-FailureEmailSafeText `
                                -Text ([string]$stored.FailureReason) `
                                -MaximumLength 500
                            ErrorCode = Get-FailureEmailSafeText `
                                -Text ([string]$stored.ErrorCode) `
                                -MaximumLength ([int]::MaxValue) `
                                -PreserveIdentifier
                            ErrorCategory = Get-FailureEmailSafeText `
                                -Text ([string]$stored.ErrorCategory) `
                                -MaximumLength 120
                            ErrorMessage = Get-FailureEmailSafeText `
                                -Text ([string]$stored.ErrorMessage) `
                                -MaximumLength 500
                            ErrorDescription = Get-FailureEmailSafeText `
                                -Text ([string]$stored.ErrorDescription) `
                                -MaximumLength 500
                            IncidentId = Get-FailureEmailSafeText `
                                -Text ([string]$stored.IncidentId) `
                                -MaximumLength 64
                            NotificationStatus = Get-FailureEmailSafeText `
                                -Text ([string]$stored.NotificationStatus) `
                                -MaximumLength 80
                            Fingerprint = if (
                                [string]$stored.Fingerprint -match "^[A-Fa-f0-9]{64}$"
                            ) {
                                [string]$stored.Fingerprint
                            }
                            else {
                                $null
                            }
                            ReliableReference = $reference
                        }
                        $totalRecords++

                        if ($AllMatching -and $totalRecords -gt $maximumRetainedRecords) {
                            throw [System.InvalidOperationException]::new(
                                "Filtered export exceeds the 50000-record safety limit; narrow the filters."
                            )
                        }

                        $insertAt = 0
                        $upperBound = $orderedRecords.Count
                        while ($insertAt -lt $upperBound) {
                            $middle = [int][Math]::Floor(
                                ($insertAt + $upperBound) / 2
                            )
                            $comparison = Compare-FailureEmailTrackingRecord `
                                -Left $record `
                                -Right $orderedRecords[$middle] `
                                -SortOrder $SortOrder
                            if ($comparison -lt 0) {
                                $upperBound = $middle
                            }
                            else {
                                $insertAt = $middle + 1
                            }
                        }
                        if ($insertAt -lt $retainCount) {
                            $orderedRecords.Insert($insertAt, $record)
                            if ($orderedRecords.Count -gt $retainCount) {
                                $orderedRecords.RemoveAt(
                                    $orderedRecords.Count - 1
                                )
                            }
                        }
                    }
                    catch {
                        if (
                            $_.Exception -is
                            [System.InvalidOperationException] -and
                            $AllMatching
                        ) {
                            throw
                        }
                        $invalidRecordCount++
                    }
                }
            }
            catch {
                if (
                    $_.Exception -is [System.InvalidOperationException] -and
                    $AllMatching
                ) {
                    throw
                }
                $invalidRecordCount++
            }
            finally {
                if ($null -ne $reader) {
                    $reader.Dispose()
                }
            }
        }
    }

    if ($invalidRecordCount -gt 0) {
        $issues.Add(
            ("{0} invalid or unreadable failure record(s) were ignored." -f
                $invalidRecordCount)
        )
    }
    $availability = if (
        -not (Test-Path -LiteralPath $registerDirectory -PathType Container)
    ) {
        "Unavailable"
    }
    elseif ($invalidRecordCount -gt 0 -or $issues.Count -gt 0) {
        "Partial"
    }
    else {
        "Available"
    }

    $skipCount = ($PageNumber - 1) * $pageSize
    $pageRecords = @()
    if ($AllMatching) {
        $pageRecords = @($orderedRecords.ToArray())
    }
    elseif ($skipCount -lt $orderedRecords.Count) {
        $pageRecords = @(
            $orderedRecords |
                Select-Object -Skip $skipCount -First $pageSize
        )
    }
    $pageCount = if ($totalRecords -eq 0) {
        0
    }
    else {
        [int][Math]::Ceiling($totalRecords / [double]$pageSize)
    }

    foreach ($record in $pageRecords) {
        $record.PSObject.Properties.Remove("ReliableReference")
    }

    return [PSCustomObject]@{
        Availability = $availability
        Records = @($pageRecords)
        TotalRecords = $totalRecords
        PageNumber = $PageNumber
        PageSize = $pageSize
        PageCount = $pageCount
        MaximumPageNumber = $maximumPageNumber
        TimeZoneId = $timeZone.Id
        ExposeSenderEmailAddress = $configuration.ExposeSenderEmailAddress
        InvalidRecordCount = $invalidRecordCount
        DataQualityIssues = @($issues.ToArray())
    }
}


function Get-FailureEmailReevaluationHistory {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot
    )

    $historyRoot = Join-Path `
        (Join-Path $ProjectRoot "reports") `
        "email-reevaluations"
    if (-not (Test-Path -LiteralPath $historyRoot -PathType Container)) {
        return @()
    }

    $events = [System.Collections.Generic.List[object]]::new()
    foreach ($file in Get-ChildItem `
            -LiteralPath $historyRoot `
            -Filter "r-*.json" `
            -File `
            -Recurse `
            -ErrorAction Stop) {
        try {
            $event = Get-Content `
                -LiteralPath $file.FullName `
                -Raw `
                -ErrorAction Stop |
                ConvertFrom-Json -ErrorAction Stop
            $timestamp = [datetimeoffset]::MinValue
            if (
                $null -eq $event -or
                [int]$event.SchemaVersion -ne 1 -or
                [string]$event.Fingerprint -notmatch "^[A-Fa-f0-9]{64}$" -or
                -not [string]::Equals(
                    ([string]$event.Fingerprint).Substring(0, 2),
                    $file.Directory.Name,
                    [System.StringComparison]::OrdinalIgnoreCase
                ) -or
                [string]$event.IncidentReference -notmatch "^INC-[A-F0-9]{24}$" -or
                [string]$event.IncidentReference -ine (
                    "INC-" + ([string]$event.Fingerprint).Substring(0, 24)
                ) -or
                [string]$event.PreviousClassification -notin @(
                    "FAILURE",
                    "SUCCESS",
                    "UNKNOWN",
                    "Not captured"
                ) -or
                [string]$event.NewClassification -notin @(
                    "FAILURE",
                    "SUCCESS",
                    "UNKNOWN"
                ) -or
                [string]::IsNullOrWhiteSpace([string]$event.Reason) -or
                -not [datetimeoffset]::TryParse(
                    [string]$event.ReevaluationTimestampUtc,
                    [System.Globalization.CultureInfo]::InvariantCulture,
                    [System.Globalization.DateTimeStyles]::AssumeUniversal,
                    [ref]$timestamp
                )
            ) {
                throw [System.IO.InvalidDataException]::new(
                    "The re-evaluation audit entry has an invalid structure."
                )
            }
            if ([string]$event.NewClassification -eq "FAILURE") {
                if (
                    $null -eq $event.FailureRecord -or
                    [string]$event.FailureRecord.Classification -cne "FAILURE" -or
                    [string]$event.FailureRecord.Fingerprint -ine
                        [string]$event.Fingerprint -or
                    [string]$event.FailureRecord.IncidentId -ine
                        [string]$event.IncidentReference -or
                    [string]$event.FailureRecord.ReliableReference -ine (
                        "MAIL-" + ([string]$event.Fingerprint).Substring(0, 24)
                    ) -or
                    [string]$event.FailureRecord.ReceivedTime -ne
                        [string]$event.OriginalReceivedTime
                ) {
                    throw [System.IO.InvalidDataException]::new(
                        "The re-evaluation failure snapshot is invalid."
                    )
                }
            }
            elseif ($null -ne $event.FailureRecord) {
                throw [System.IO.InvalidDataException]::new(
                    "A non-failure re-evaluation cannot contain an active failure snapshot."
                )
            }

            $events.Add([PSCustomObject]@{
                Event = $event
                Path = $file.FullName
                Timestamp = $timestamp.ToUniversalTime()
            })
        }
        catch {
            throw [System.IO.InvalidDataException]::new(
                "A re-evaluation audit record is unreadable or invalid; active failure data was not refreshed.",
                $_.Exception
            )
        }
    }
    return @(
        $events.ToArray() |
            Sort-Object Timestamp, Path
    )
}


function Get-LatestFailureEmailReevaluations {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot
    )

    $latestByFingerprint =
        [System.Collections.Generic.Dictionary[string, object]]::new(
            [System.StringComparer]::OrdinalIgnoreCase
        )
    foreach ($entry in Get-FailureEmailReevaluationHistory `
            -ProjectRoot $ProjectRoot) {
        $fingerprint = [string]$entry.Event.Fingerprint
        $latest = $latestByFingerprint[$fingerprint]
        if (
            $null -eq $latest -or
            $entry.Timestamp -gt $latest.Timestamp -or
            (
                $entry.Timestamp -eq $latest.Timestamp -and
                [string]::CompareOrdinal(
                    [string]$entry.Path,
                    [string]$latest.Path
                ) -gt 0
            )
        ) {
            $latestByFingerprint[$fingerprint] = $entry
        }
    }
    return $latestByFingerprint
}


function Get-FailureEmailPreviousClassification {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,

        [Parameter(Mandatory = $true)]
        [ValidatePattern("^[A-Fa-f0-9]{64}$")]
        [string]$Fingerprint
    )

    $latest = Get-LatestFailureEmailReevaluations -ProjectRoot $ProjectRoot
    if ($latest.ContainsKey($Fingerprint)) {
        $event = $latest[$Fingerprint].Event
        return [PSCustomObject]@{
            Classification = [string]$event.NewClassification
            NotificationStatus = if ($null -ne $event.FailureRecord) {
                [string]$event.FailureRecord.NotificationStatus
            }
            else {
                "Unavailable"
            }
        }
    }

    $existing = Get-FailureEmailTrackingPageRaw `
        -ProjectRoot $ProjectRoot `
        -NoDateFilter `
        -AllMatching
    $record = @(
        $existing.Records |
            Where-Object {
                [string]$_.Fingerprint -ieq $Fingerprint
            }
    ) | Select-Object -First 1
    if ($null -ne $record) {
        return [PSCustomObject]@{
            Classification = "FAILURE"
            NotificationStatus = [string]$record.NotificationStatus
        }
    }
    return [PSCustomObject]@{
        Classification = "Not captured"
        NotificationStatus = "Unavailable"
    }
}


function New-FailureEmailReevaluationFailureRecord {

    param(
        [Parameter(Mandatory = $true)]
        $Email,

        [Parameter(Mandatory = $true)]
        $Classification,

        [Parameter(Mandatory = $true)]
        [string]$NotificationStatus,

        [Parameter(Mandatory = $true)]
        [string]$IncidentReference,

        [Parameter(Mandatory = $true)]
        [string]$Fingerprint,

        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,

        [Parameter(Mandatory = $true)]
        [datetimeoffset]$ReevaluationTimestamp
    )

    $configuration = Get-FailureEmailTrackingConfiguration `
        -ProjectRoot $ProjectRoot
    $receivedTime = $null
    $receivedTimeStatus = "Missing"
    if ($null -ne $Email.PSObject.Properties["ReceivedTime"]) {
        $receivedTime = ConvertTo-FailureEmailTimestamp `
            -Value $Email.ReceivedTime
        $receivedTimeStatus = if ($null -eq $receivedTime) {
            "Invalid"
        }
        else {
            "Available"
        }
    }

    $senderName = Get-FailureEmailSafeText `
        -Text ([string]$Email.SenderName) `
        -MaximumLength 200
    $senderAddress = "[REDACTED]"
    if ($configuration.ExposeSenderEmailAddress) {
        $candidateAddress = ([string]$Email.SenderEmailAddress).Trim()
        if (
            $candidateAddress.Length -le 320 -and
            $candidateAddress -match
                '^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}$'
        ) {
            $senderAddress = $candidateAddress
        }
        else {
            $senderAddress = "Not available"
        }
    }
    if (
        $configuration.ExposeSenderEmailAddress -and
        $senderAddress -notin @("[REDACTED]", "Not available")
    ) {
        $senderName += " <$senderAddress>"
    }

    return [PSCustomObject]@{
        ReceivedTime = if ($null -eq $receivedTime) {
            $null
        }
        else {
            $receivedTime.ToUniversalTime().ToString("o")
        }
        ReceivedTimeStatus = $receivedTimeStatus
        ProcessedAt = $ReevaluationTimestamp.ToUniversalTime().ToString("o")
        Sender = if ([string]::IsNullOrWhiteSpace($senderName)) {
            "Not available"
        }
        else {
            $senderName
        }
        Subject = Get-FailureEmailSafeText `
            -Text ([string]$Email.Subject) `
            -MaximumLength 500
        Application = Get-FailureEmailSafeText `
            -Text ([string]$Email.Application) `
            -MaximumLength 120
        SourceId = Get-FailureEmailSafeText `
            -Text ([string]$Email.SourceId) `
            -MaximumLength 64
        Classification = "FAILURE"
        FailureReason = Get-FailureEmailSafeText `
            -Text ([string]$Classification.Reason) `
            -MaximumLength 500
        ErrorCode = Get-FailureEmailSafeText `
            -Text ([string]$Classification.ErrorCode) `
            -MaximumLength ([int]::MaxValue) `
            -PreserveIdentifier
        ErrorCategory = Get-FailureEmailSafeText `
            -Text ([string]$Classification.ErrorCategory) `
            -MaximumLength 120
        ErrorMessage = Get-FailureEmailSafeText `
            -Text ([string]$Classification.ErrorMessage) `
            -MaximumLength 500
        ErrorDescription = Get-FailureEmailSafeText `
            -Text ([string]$Classification.ErrorDescription) `
            -MaximumLength 500
        IncidentId = $IncidentReference
        NotificationStatus = Get-FailureEmailSafeText `
            -Text $NotificationStatus `
            -MaximumLength 80
        Fingerprint = $Fingerprint.ToUpperInvariant()
        ReliableReference = "MAIL-" + $Fingerprint.Substring(0, 24).ToUpperInvariant()
    }
}


function Write-FailureEmailReevaluation {

    param(
        [Parameter(Mandatory = $true)]
        $Email,

        [Parameter(Mandatory = $true)]
        $Classification,

        [Parameter(Mandatory = $true)]
        [string]$Identifier,

        [Parameter(Mandatory = $true)]
        [ValidatePattern("^[A-Fa-f0-9]{64}$")]
        [string]$Fingerprint,

        [Parameter(Mandatory = $true)]
        [string]$IncidentReference,

        [Parameter(Mandatory = $true)]
        [ValidateSet("FAILURE", "SUCCESS", "UNKNOWN", "Not captured")]
        [string]$PreviousClassification,

        [Parameter(Mandatory = $true)]
        [string]$Reason,

        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,

        [Parameter(Mandatory = $true)]
        [datetimeoffset]$ReevaluationTimestamp,

        [string]$NotificationStatus = "Unavailable"
    )

    if ([string]$Classification.Status -notin @("FAILURE", "SUCCESS", "UNKNOWN")) {
        throw [System.IO.InvalidDataException]::new(
            "The re-evaluation classification is invalid."
        )
    }
    if (
        (Get-EmailIdentifierFingerprint -Identifier $Identifier) -ine
            $Fingerprint -or
        (Get-IncidentReference -IncidentIdentifier $Identifier) -ine
            $IncidentReference
    ) {
        throw [System.IO.InvalidDataException]::new(
            "The re-evaluation identity does not match its requested fingerprint."
        )
    }
    if ([string]::IsNullOrWhiteSpace($Reason)) {
        throw [System.ArgumentException]::new(
            "A reason is required for explicit email re-evaluation."
        )
    }

    $failureRecord = $null
    if ([string]$Classification.Status -eq "FAILURE") {
        $failureRecord = New-FailureEmailReevaluationFailureRecord `
            -Email $Email `
            -Classification $Classification `
            -NotificationStatus $NotificationStatus `
            -IncidentReference $IncidentReference `
            -Fingerprint $Fingerprint `
            -ProjectRoot $ProjectRoot `
            -ReevaluationTimestamp $ReevaluationTimestamp
    }
    $receivedTime = $null
    if ($null -ne $Email.PSObject.Properties["ReceivedTime"]) {
        $parsedReceivedTime = ConvertTo-FailureEmailTimestamp `
            -Value $Email.ReceivedTime
        if ($null -ne $parsedReceivedTime) {
            $receivedTime = $parsedReceivedTime.ToUniversalTime().ToString("o")
        }
    }
    $event = [PSCustomObject]@{
        SchemaVersion = 1
        Fingerprint = $Fingerprint.ToUpperInvariant()
        IncidentReference = $IncidentReference
        ReevaluationTimestampUtc = $ReevaluationTimestamp.ToUniversalTime().ToString("o")
        PreviousClassification = $PreviousClassification
        NewClassification = [string]$Classification.Status
        Reason = Get-FailureEmailSafeText -Text $Reason -MaximumLength 500
        OriginalReceivedTime = $receivedTime
        FailureRecord = $failureRecord
    }

    $directory = Join-Path `
        (Join-Path `
            (Join-Path $ProjectRoot "reports") `
            "email-reevaluations") `
        $Fingerprint.Substring(0, 2).ToUpperInvariant()
    if (-not (Test-Path -LiteralPath $directory -PathType Container)) {
        [System.IO.Directory]::CreateDirectory($directory) |
            Out-Null
    }
    $suffix = $ReevaluationTimestamp.ToUniversalTime().ToString(
        "yyyyMMddTHHmmssfffffffZ",
        [System.Globalization.CultureInfo]::InvariantCulture
    ) + "-" + [guid]::NewGuid().ToString("N")
    $path = Join-Path $directory ("r-" + $suffix + ".json")
    $temporaryPath = $path + ".tmp"
    try {
        [System.IO.File]::WriteAllText(
            $temporaryPath,
            (ConvertTo-Json -InputObject $event -Depth 8),
            [System.Text.UTF8Encoding]::new($false)
        )
        [System.IO.File]::Move($temporaryPath, $path)
    }
    catch {
        if (Test-Path -LiteralPath $temporaryPath -PathType Leaf) {
            Remove-Item -LiteralPath $temporaryPath -Force
        }
        throw [System.IO.IOException]::new(
            "Unable to persist the re-evaluation audit record.",
            $_.Exception
        )
    }
    return [PSCustomObject]@{
        Event = $event
        Path = $path
    }
}


function Get-FailureEmailTrackingPage {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,
        [datetime]$StartDate = [datetime]::MinValue,
        [datetime]$EndDate = [datetime]::MaxValue,
        [string]$SenderFilter = "",
        [string]$SubjectSearch = "",
        [ValidateSet("All", "FAILURE")]
        [string]$ClassificationFilter = "All",
        [ValidateSet("NewestFirst", "OldestFirst")]
        [string]$SortOrder = "NewestFirst",
        [ValidateRange(1, 500)]
        [int]$PageNumber = 1,
        [switch]$NoDateFilter,
        [switch]$AllMatching
    )

    $historyRoot = Join-Path `
        (Join-Path $ProjectRoot "reports") `
        "email-reevaluations"
    if (-not (Test-Path -LiteralPath $historyRoot -PathType Container)) {
        return Get-FailureEmailTrackingPageRaw `
            -ProjectRoot $ProjectRoot `
            -StartDate $StartDate `
            -EndDate $EndDate `
            -SenderFilter $SenderFilter `
            -SubjectSearch $SubjectSearch `
            -ClassificationFilter $ClassificationFilter `
            -SortOrder $SortOrder `
            -PageNumber $PageNumber `
            -NoDateFilter:$NoDateFilter `
            -AllMatching:$AllMatching
    }

    $latestReevaluations = Get-LatestFailureEmailReevaluations `
        -ProjectRoot $ProjectRoot
    if ($latestReevaluations.Count -eq 0) {
        return Get-FailureEmailTrackingPageRaw `
            -ProjectRoot $ProjectRoot `
            -StartDate $StartDate `
            -EndDate $EndDate `
            -SenderFilter $SenderFilter `
            -SubjectSearch $SubjectSearch `
            -ClassificationFilter $ClassificationFilter `
            -SortOrder $SortOrder `
            -PageNumber $PageNumber `
            -NoDateFilter:$NoDateFilter `
            -AllMatching:$AllMatching
    }

    $page = Get-FailureEmailTrackingPageRaw `
        -ProjectRoot $ProjectRoot `
        -StartDate $StartDate `
        -EndDate $EndDate `
        -SenderFilter $SenderFilter `
        -SubjectSearch $SubjectSearch `
        -ClassificationFilter $ClassificationFilter `
        -SortOrder $SortOrder `
        -PageNumber 1 `
        -NoDateFilter:$NoDateFilter `
        -AllMatching
    if ($page.Availability -notin @("Available", "Unavailable")) {
        return $page
    }
    if ([int]$page.PageSize -lt 1) {
        return $page
    }

    $configuration = Get-FailureEmailTrackingConfiguration `
        -ProjectRoot $ProjectRoot
    $timeZone = Get-FailureEmailDisplayTimeZone -Configuration $configuration
    $activeRecords =
        [System.Collections.Generic.Dictionary[string, object]]::new(
            [System.StringComparer]::OrdinalIgnoreCase
        )
    foreach ($record in @($page.Records)) {
        $fingerprint = [string]$record.Fingerprint
        if ([string]::IsNullOrWhiteSpace($fingerprint)) {
            continue
        }
        if (-not $latestReevaluations.ContainsKey($fingerprint)) {
            $record | Add-Member `
                -MemberType NoteProperty `
                -Name "ReliableReference" `
                -Value ("MAIL-" + $fingerprint.Substring(0, 24).ToUpperInvariant()) `
                -Force
            $activeRecords[$fingerprint] = $record
        }
    }

    foreach ($fingerprint in $latestReevaluations.Keys) {
        $event = $latestReevaluations[$fingerprint].Event
        if ([string]$event.NewClassification -ne "FAILURE") {
            $null = $activeRecords.Remove($fingerprint)
            continue
        }
        $failureRecord = $event.FailureRecord
        if (
            -not [string]::IsNullOrWhiteSpace($SenderFilter) -and
            ([string]$failureRecord.Sender).IndexOf(
                $SenderFilter,
                [System.StringComparison]::OrdinalIgnoreCase
            ) -lt 0
        ) {
            $null = $activeRecords.Remove($fingerprint)
            continue
        }
        if (
            -not [string]::IsNullOrWhiteSpace($SubjectSearch) -and
            ([string]$failureRecord.Subject).IndexOf(
                $SubjectSearch,
                [System.StringComparison]::OrdinalIgnoreCase
            ) -lt 0
        ) {
            $null = $activeRecords.Remove($fingerprint)
            continue
        }

        $receivedTime = ConvertTo-FailureEmailTimestamp `
            -Value $failureRecord.ReceivedTime
        $dateFilterEnabled = (
            -not $NoDateFilter -and
            (
                $StartDate -ne [datetime]::MinValue -or
                $EndDate -ne [datetime]::MaxValue
            )
        )
        if (-not $NoDateFilter -and -not $dateFilterEnabled) {
            $endLocal = [System.TimeZoneInfo]::ConvertTime(
                [datetimeoffset]::Now,
                $timeZone
            ).Date
            $StartDate = $endLocal.AddDays(-29)
            $EndDate = $endLocal
            $dateFilterEnabled = $true
        }
        elseif ($dateFilterEnabled -and $StartDate -eq [datetime]::MinValue) {
            $StartDate = $EndDate.Date.AddDays(-29)
        }
        elseif ($dateFilterEnabled -and $EndDate -eq [datetime]::MaxValue) {
            $EndDate = [System.TimeZoneInfo]::ConvertTime(
                [datetimeoffset]::Now,
                $timeZone
            ).Date
        }
        if ($dateFilterEnabled) {
            if ($null -eq $receivedTime) {
                $null = $activeRecords.Remove($fingerprint)
                continue
            }
            $localReceivedTime = [System.TimeZoneInfo]::ConvertTime(
                $receivedTime,
                $timeZone
            )
            if (
                $localReceivedTime.Date -lt $StartDate.Date -or
                $localReceivedTime.Date -gt $EndDate.Date
            ) {
                $null = $activeRecords.Remove($fingerprint)
                continue
            }
        }
        $activeRecords[$fingerprint] = $failureRecord
    }

    $orderedRecords = [System.Collections.Generic.List[object]]::new()
    foreach ($record in $activeRecords.Values) {
        $insertAt = 0
        $upperBound = $orderedRecords.Count
        while ($insertAt -lt $upperBound) {
            $middle = [int][Math]::Floor(($insertAt + $upperBound) / 2)
            if ((Compare-FailureEmailTrackingRecord `
                        -Left $record `
                        -Right $orderedRecords[$middle] `
                        -SortOrder $SortOrder) -lt 0) {
                $upperBound = $middle
            }
            else {
                $insertAt = $middle + 1
            }
        }
        $orderedRecords.Insert($insertAt, $record)
    }
    if ($orderedRecords.Count -gt 50000) {
        throw [System.InvalidOperationException]::new(
            "The active failure projection exceeds the 50000-record safety limit."
        )
    }

    $pageSize = [int]$page.PageSize
    if ($pageSize -lt 1) {
        $pageSize = [int]$configuration.PageSize
    }
    $totalRecords = $orderedRecords.Count
    $pageCount = if ($totalRecords -eq 0) {
        0
    }
    else {
        [int][Math]::Ceiling($totalRecords / [double]$pageSize)
    }
    $maximumPageNumber = [int][Math]::Max(
        1,
        [Math]::Floor(50000 / [double]$pageSize)
    )
    if ($PageNumber -gt $maximumPageNumber) {
        $page.Availability = "InvalidFilter"
        $page.Records = @()
        $page.TotalRecords = $null
        $page.PageCount = $null
        $page.MaximumPageNumber = $maximumPageNumber
        return $page
    }
    $pageRecords = if ($AllMatching) {
        @($orderedRecords.ToArray())
    }
    else {
        @(
            $orderedRecords |
                Select-Object -Skip (($PageNumber - 1) * $pageSize) `
                    -First $pageSize
        )
    }
    foreach ($record in $pageRecords) {
        $record.PSObject.Properties.Remove("ReliableReference")
    }

    $page.Availability = if (
        $page.Availability -eq "Unavailable" -and
        $latestReevaluations.Count -gt 0
    ) {
        "Available"
    }
    else {
        $page.Availability
    }
    $page.Records = @($pageRecords)
    $page.TotalRecords = $totalRecords
    $page.PageNumber = $PageNumber
    $page.PageSize = $pageSize
    $page.PageCount = $pageCount
    $page.MaximumPageNumber = $maximumPageNumber
    return $page
}


function Export-FailureEmailTrackingCsv {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,

        [datetime]$StartDate = [datetime]::MinValue,

        [datetime]$EndDate = [datetime]::MaxValue,

        [string]$SenderFilter = "",

        [string]$SubjectSearch = "",

        [ValidateSet("All", "FAILURE")]
        [string]$ClassificationFilter = "All",

        [ValidateSet("NewestFirst", "OldestFirst")]
        [string]$SortOrder = "NewestFirst",

        [switch]$NoDateFilter
    )

    $records = Get-FailureEmailTrackingPage `
        -ProjectRoot $ProjectRoot `
        -StartDate $StartDate `
        -EndDate $EndDate `
        -SenderFilter $SenderFilter `
        -SubjectSearch $SubjectSearch `
        -ClassificationFilter $ClassificationFilter `
        -SortOrder $SortOrder `
        -PageNumber 1 `
        -NoDateFilter:$NoDateFilter `
        -AllMatching

    if ($records.Availability -eq "Unavailable") {
        throw [System.IO.IOException]::new(
            "Failure-email tracking data is unavailable for export."
        )
    }

    $exportDirectory = Join-Path `
        (Join-Path $ProjectRoot "reports") `
        "failure-email-exports"
    if (-not (Test-Path -LiteralPath $exportDirectory -PathType Container)) {
        New-Item -ItemType Directory -Path $exportDirectory -Force |
            Out-Null
    }
    $suffix = (Get-Date).ToUniversalTime().ToString("yyyyMMddTHHmmssfffZ") +
        "-" + [guid]::NewGuid().ToString("N")
    $exportPath = Join-Path `
        $exportDirectory `
        ("failure-emails-" + $suffix + ".csv")

    $displayTimeZone = [System.TimeZoneInfo]::FindSystemTimeZoneById(
        [string]$records.TimeZoneId
    )
    $rows = @(
        foreach ($record in $records.Records) {
            $receivedLocal = "Not available"
            if (-not [string]::IsNullOrWhiteSpace([string]$record.ReceivedTime)) {
                $receivedLocal = [System.TimeZoneInfo]::ConvertTime(
                    [datetimeoffset]$record.ReceivedTime,
                    $displayTimeZone
                ).ToString("yyyy-MM-dd HH:mm:ss.fff zzz")
            }
            $processedLocal = "Not available"
            if (-not [string]::IsNullOrWhiteSpace([string]$record.ProcessedAt)) {
                $processedLocal = [System.TimeZoneInfo]::ConvertTime(
                    [datetimeoffset]$record.ProcessedAt,
                    $displayTimeZone
                ).ToString("yyyy-MM-dd HH:mm:ss.fff zzz")
            }
            [PSCustomObject]@{
                ReceivedTime = $receivedLocal
                ReceivedTimeStatus = [string]$record.ReceivedTimeStatus
                ProcessedAt = $processedLocal
                Sender = $record.Sender
                Subject = $record.Subject
                Application = $record.Application
                SourceId = $record.SourceId
                Classification = $record.Classification
                FailureReason = $record.FailureReason
                ErrorCode = $record.ErrorCode
                ErrorCategory = $record.ErrorCategory
                ErrorMessage = $record.ErrorMessage
                ErrorDescription = $record.ErrorDescription
                IncidentId = $record.IncidentId
                NotificationStatus = $record.NotificationStatus
            }
        }
    )
    $content = @($rows | ConvertTo-Csv -NoTypeInformation) -join (
        [Environment]::NewLine
    )
    [System.IO.File]::WriteAllText(
        $exportPath,
        $content + [Environment]::NewLine,
        [System.Text.UTF8Encoding]::new($false)
    )

    return [PSCustomObject]@{
        Path = $exportPath
        ExportedCount = $records.TotalRecords
    }
}
