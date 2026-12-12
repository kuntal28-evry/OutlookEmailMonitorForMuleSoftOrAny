$ErrorActionPreference = "Stop"
$projectRoot = Split-Path -Parent $PSScriptRoot
. (Join-Path $projectRoot "scripts\validateMuleSoftInbox.ps1")
. (Join-Path $projectRoot "scripts\discoverMuleSoftEmails.ps1")

$script:passed = 0

class MuleSoftValidationItems {
    [System.Collections.Generic.List[object]]$Values
    [int]$Count
    [string]$SortProperty
    [bool]$SortDescending

    MuleSoftValidationItems() {
        $this.Values = [System.Collections.Generic.List[object]]::new()
        $this.Count = 0
        $this.SortProperty = ""
        $this.SortDescending = $false
    }

    [void] Add([object]$Item) {
        $this.Values.Add($Item)
        $this.Count = $this.Values.Count
    }

    [object] Item([int]$Index) {
        return $this.Values[$Index - 1]
    }

    [void] Sort([string]$Property, [bool]$Descending) {
        $this.SortProperty = $Property
        $this.SortDescending = $Descending
    }
}


function Assert-MuleSoftValidationTest {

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


function New-MuleSoftValidationItem {

    param(
        [string]$EntryId,
        [string]$MessageId,
        [string]$Subject,
        [string]$Body,
        [bool]$ThrowOnBodyRead = $true
    )

    $accessor = [PSCustomObject]@{
        MessageId = $MessageId
    }
    $accessor | Add-Member `
        -MemberType ScriptMethod `
        -Name GetProperty `
        -Value {
        param([string]$PropertyTag)
        if (
            $PropertyTag -ne
            "http://schemas.microsoft.com/mapi/proptag/0x1035001F"
        ) {
            throw "Unexpected synthetic MAPI property."
        }
        return $this.MessageId
    }

    $item = [PSCustomObject]@{
        Class = 43
        EntryID = $EntryId
        PropertyAccessor = $accessor
        Subject = $Subject
        SenderName = "Synthetic Sender"
        SenderEmailAddress = "synthetic@example.test"
        ReceivedTime = [datetime]::SpecifyKind(
            [datetime]::new(2026, 12, 11, 21, 11, 10, 612),
            [System.DateTimeKind]::Unspecified
        )
        BodyText = $Body
        BodyReadCount = 0
        ThrowOnBodyRead = $ThrowOnBodyRead
    }
    $item | Add-Member `
        -MemberType ScriptProperty `
        -Name Body `
        -Value {
        $this.BodyReadCount++
        if ($this.ThrowOnBodyRead) {
            throw "Non-target synthetic email body must not be accessed."
        }
        return $this.BodyText
    }
    return $item
}


function New-MuleSoftValidationInbox {

    param(
        [object[]]$Items
    )

    $collection = [MuleSoftValidationItems]::new()
    foreach ($item in $Items) {
        $collection.Add($item)
    }
    return [PSCustomObject]@{
        Items = $collection
        StoreID = "synthetic-store-id"
    }
}


function Get-TestValidationHashes {

    param(
        [string]$Root
    )

    $hashes = [System.Collections.Generic.SortedDictionary[string, string]]::new(
        [System.StringComparer]::OrdinalIgnoreCase
    )
    foreach ($relative in @("state", "logs", "reports")) {
        $directory = Join-Path $Root $relative
        if (Test-Path -LiteralPath $directory -PathType Container) {
            foreach ($file in Get-ChildItem `
                    -LiteralPath $directory `
                    -File `
                    -Recurse) {
                $hashes[$file.FullName] = (Get-FileHash `
                        -LiteralPath $file.FullName `
                        -Algorithm SHA256).Hash
            }
        }
    }
    return $hashes
}


$tempRoot = Join-Path `
    ([System.IO.Path]::GetTempPath()) `
    ("OutlookEmailMonitor-MuleSoftInboxTest-" + [guid]::NewGuid().ToString("N"))
$productionRoot = Join-Path $tempRoot "production"
$scratchRoot = Join-Path $tempRoot "scratch"
$lockTestRoot = Join-Path $tempRoot "lock-test"

try {
    foreach ($directory in @(
            "production\state",
            "production\logs",
            "production\reports\incidents",
            "lock-test\state"
        )) {
        New-Item `
            -ItemType Directory `
            -Path (Join-Path $tempRoot $directory) `
            -Force |
            Out-Null
    }
    foreach ($relativePath in @(
            "state\processedEmails.json",
            "state\notificationHistory.json",
            "logs\synthetic-sentinel.log",
            "reports\synthetic-sentinel.json"
        )) {
        $path = Join-Path $productionRoot $relativePath
        [System.IO.File]::WriteAllText(
            $path,
            "KEEP_SYNTHETIC_PRODUCTION_SENTINEL",
            [System.Text.UTF8Encoding]::new($false)
        )
    }

    $subjects = @(
        "MuleSoft Application Alert - PaymentSync | Error Code: 400 | Correlation ID: corr-preview-1"
        "MuleSoft Application CRITICAL Alert - CustomerSync"
        "MuleSoft Application Notification success - InventorySync"
        "MuleSoft success notification - OrderSync"
        "Unrelated synthetic email"
    )
    $previewItems = @()
    for ($index = 0; $index -lt $subjects.Count; $index++) {
        $previewItems += New-MuleSoftValidationItem `
            -EntryId "preview-entry-$index" `
            -MessageId "<preview-$index@example.test>" `
            -Subject $subjects[$index] `
            -Body "UNREAD_SYNTHETIC_BODY_$index"
    }
    $previewInbox = New-MuleSoftValidationInbox -Items $previewItems
    $configuration = Get-MuleSoftEmailConfiguration
    $preview = @(Get-MuleSoftCandidatePreview `
            -Inbox $previewInbox `
            -Configuration $configuration)

    $expectedPreviewFields = @(
        "Subject",
        "ReceivedTime",
        "ApplicationName",
        "ErrorCode",
        "CorrelationId",
        "TargetIdentifierSha256"
    )
    Assert-MuleSoftValidationTest `
        -Condition (
            $preview.Count -eq 4 -and
            (@($preview[0].PSObject.Properties.Name) -join ",") -eq
                ($expectedPreviewFields -join ",") -and
            $preview[0].ApplicationName -eq "PaymentSync" -and
            $preview[0].ErrorCode -eq "400" -and
            $preview[0].CorrelationId -eq "corr-preview-1" -and
            $preview[0].TargetIdentifierSha256 -match "^[A-Fa-f0-9]{64}$" -and
            $preview[1].ApplicationName -eq "CustomerSync" -and
            $preview[2].ApplicationName -eq "InventorySync" -and
            $preview[3].ApplicationName -eq "OrderSync"
        ) `
        -Name "Discovery recognizes the four supported formats and exposes only approved metadata"

    Assert-MuleSoftValidationTest `
        -Condition (
            @($previewItems | Where-Object BodyReadCount -ne 0).Count -eq 0
        ) `
        -Name "Discovery reads no Inbox email bodies"

    $recentItems = @(
        (New-MuleSoftValidationItem `
            -EntryId "recent-alert" `
            -MessageId "<recent-alert@example.test>" `
            -Subject "MuleSoft Application Alert - RecentApp" `
            -Body "UNREAD_RECENT_ALERT"),
        (New-MuleSoftValidationItem `
            -EntryId "recent-unrelated" `
            -MessageId "<recent-unrelated@example.test>" `
            -Subject "Unrelated recent email" `
            -Body "UNREAD_RECENT_UNRELATED"),
        (New-MuleSoftValidationItem `
            -EntryId "recent-success" `
            -MessageId "<recent-success@example.test>" `
            -Subject "MuleSoft Application Notification success - NewSync" `
            -Body "UNREAD_RECENT_SUCCESS"),
        (New-MuleSoftValidationItem `
            -EntryId "recent-critical" `
            -MessageId "<recent-critical@example.test>" `
            -Subject "MuleSoft Application CRITICAL Alert - NewCritical" `
            -Body "UNREAD_RECENT_CRITICAL"),
        (New-MuleSoftValidationItem `
            -EntryId "outside-window" `
            -MessageId "<outside-window@example.test>" `
            -Subject "MuleSoft Application Alert - OlderApp" `
            -Body "UNREAD_OUTSIDE_WINDOW")
    )
    for ($index = 0; $index -lt $recentItems.Count; $index++) {
        $recentItems[$index].ReceivedTime = [datetime]::new(
            2026,
            12,
            11,
            22,
            0,
            0
        ).AddMinutes(-$index)
        $recentItems[$index].SenderName = "Synthetic Sender $index"
        $recentItems[$index].SenderEmailAddress = "sender$index@example.test"
    }
    $recentInbox = New-MuleSoftValidationInbox -Items $recentItems
    $recentScan = Get-MuleSoftRecentCandidatePreview `
        -Inbox $recentInbox `
        -MaxItems 4 `
        -Configuration $configuration
    Assert-MuleSoftValidationTest `
        -Condition (
            $recentScan.TotalInboxItems -eq 5 -and
            $recentScan.ItemsScanned -eq 4 -and
            $recentScan.CandidateCount -eq 3 -and
            $recentInbox.Items.SortProperty -eq "[ReceivedTime]" -and
            $recentInbox.Items.SortDescending -and
            $recentScan.Candidates[0].SenderName -eq "Synthetic Sender 0" -and
            $recentScan.Candidates[0].SenderEmailAddress -eq
                "sender0@example.test" -and
            $recentScan.Candidates[0].IdentifierType -eq "InternetMessageId" -and
            $recentScan.Candidates[0].TargetIdentifierSha256 -match
                "^[A-Fa-f0-9]{64}$" -and
            $recentItems[4].BodyReadCount -eq 0
        ) `
        -Name "Recent discovery is bounded, newest-first, and includes sender plus hashed reliable identity"
    Assert-MuleSoftValidationTest `
        -Condition (
            @($recentItems | Where-Object BodyReadCount -ne 0).Count -eq 0
        ) `
        -Name "Recent metadata discovery does not read candidate or non-candidate bodies"

    $targetSubject = "[TEST] MuleSoft Application Alert - TargetApp"
    $targetBody = '<html><body><table><tr><td>Environment:</td><td>Synthetic</td></tr><tr><td>Application Name:</td><td>TargetApp</td></tr><tr><td>Error Code:</td><td>500</td></tr><tr><td>Correlation Id:</td><td>corr-target</td></tr><tr><td>Flow Name:</td><td>target-flow</td></tr><tr><td>Error Message:</td><td>Synthetic target error</td></tr><tr><td>Error Description:</td><td>Synthetic target failure</td></tr></table><p>BODY_ONLY_SENTINEL_MUST_NOT_BE_PERSISTED</p></body></html>'
    $targetItem = New-MuleSoftValidationItem `
        -EntryId "target-entry" `
        -MessageId "<target@example.test>" `
        -Subject $targetSubject `
        -Body $targetBody `
        -ThrowOnBodyRead $false
    $targetReceivedTime = $targetItem.ReceivedTime.ToString(
        "o",
        [System.Globalization.CultureInfo]::InvariantCulture
    )
    $sameSubjectNonTarget = New-MuleSoftValidationItem `
        -EntryId "other-entry" `
        -MessageId "<other@example.test>" `
        -Subject $targetSubject `
        -Body "NON_TARGET_BODY_MUST_NOT_BE_READ"
    $otherFormat = New-MuleSoftValidationItem `
        -EntryId "other-format-entry" `
        -MessageId "<other-format@example.test>" `
        -Subject "MuleSoft Application Notification success - OtherApp" `
        -Body "NON_TARGET_BODY_MUST_NOT_BE_READ"
    $targetInbox = New-MuleSoftValidationInbox -Items @(
        $sameSubjectNonTarget,
        $otherFormat,
        $targetItem
    )
    $sameSubjectCandidates = @(
        Get-MuleSoftCandidatePreview `
            -Inbox $targetInbox `
            -Configuration $configuration |
            Where-Object Subject -eq $targetSubject
    )
    Assert-MuleSoftValidationTest `
        -Condition (
            $sameSubjectCandidates.Count -eq 2 -and
            $sameSubjectCandidates[0].Subject -eq $sameSubjectCandidates[1].Subject -and
            $sameSubjectCandidates[0].TargetIdentifierSha256 -ne
                $sameSubjectCandidates[1].TargetIdentifierSha256 -and
            @($targetInbox.Items.Values | Where-Object BodyReadCount -ne 0).Count -eq 0
        ) `
        -Name "Same-subject emails with different message identifiers remain distinct metadata candidates"

    $targetIdentifier = Get-EmailProcessingIdentifier -Email (
        [PSCustomObject]@{
            InternetMessageId = "<target@example.test>"
            StoreID = $targetInbox.StoreID
            EntryID = "target-entry"
        }
    )
    $targetFingerprint = Get-MuleSoftIdentifierFingerprint `
        -Identifier $targetIdentifier

    [System.IO.File]::WriteAllText(
        (Join-Path $productionRoot "state\processedEmails.json"),
        '{"processedEntryIds":[],"processedIdentifiers":[]}',
        [System.Text.UTF8Encoding]::new($false)
    )
    $productionBefore = Get-MuleSoftProductionSnapshot `
        -ProjectRoot $productionRoot
    $result = Invoke-MuleSoftIsolatedEmailEvaluation `
        -Inbox $targetInbox `
        -TargetIdentifierSha256 $targetFingerprint `
        -ProjectRoot $productionRoot `
        -ScratchRoot $scratchRoot
    Assert-MuleSoftValidationTest `
        -Condition (
            $result.Subject -eq $targetSubject -and
            $result.TargetIdentifierSha256 -eq $targetFingerprint -and
            $result.ReceivedTime -eq $targetReceivedTime -and
            $result.Evaluation.Classification -eq "FAILURE" -and
            $result.Evaluation.Application -eq "TargetApp" -and
            $result.Evaluation.CorrelationId -eq "corr-target" -and
            $result.Evaluation.ExtractedFields.ErrorCode -eq "500" -and
            $result.Evaluation.Reason -like "*500*" -and
            $result.ProductionFilesUnchanged -eq $true -and
            $targetItem.BodyReadCount -eq 1 -and
            $sameSubjectNonTarget.BodyReadCount -eq 0 -and
            $otherFormat.BodyReadCount -eq 0
        ) `
        -Name "A fingerprint-selected [TEST] email is accepted and only its body is evaluated"

    $rejectedSubjects = @(
        "[PROD] MuleSoft Application Alert - ProductionApp",
        "MuleSoft Application Alert - UntaggedApp",
        "[DEV] MuleSoft Application Alert - DevelopmentApp"
    )
    $rejectionProductionBefore = Get-MuleSoftProductionSnapshot `
        -ProjectRoot $productionRoot
    foreach ($rejectedSubject in $rejectedSubjects) {
        $rejectedItem = New-MuleSoftValidationItem `
            -EntryId ("rejected-" + [guid]::NewGuid().ToString("N")) `
            -MessageId ("<rejected-" + [guid]::NewGuid().ToString("N") + "@example.test>") `
            -Subject $rejectedSubject `
            -Body "REJECTED_BODY_MUST_NOT_BE_READ"
        $rejectedInbox = New-MuleSoftValidationInbox -Items @($rejectedItem)
        $rejectedIdentifier = Get-EmailProcessingIdentifier -Email (
            [PSCustomObject]@{
                InternetMessageId = $rejectedItem.PropertyAccessor.MessageId
                StoreID = $rejectedInbox.StoreID
                EntryID = $rejectedItem.EntryID
            }
        )
        $rejectedFingerprint = Get-MuleSoftIdentifierFingerprint `
            -Identifier $rejectedIdentifier
        $rejectedScratch = Join-Path `
            $tempRoot `
            ("rejected-scratch-" + [guid]::NewGuid().ToString("N"))
        $rejectionReason = ""
        try {
            $rejectedResult = Invoke-MuleSoftIsolatedEmailEvaluation `
                -Inbox $rejectedInbox `
                -TargetIdentifierSha256 $rejectedFingerprint `
                -ProjectRoot $productionRoot `
                -ScratchRoot $rejectedScratch
            Write-MuleSoftEvaluationReport `
                -ValidationResults @($rejectedResult) `
                -ProjectRoot $productionRoot |
                Out-Null
        }
        catch [System.IO.InvalidDataException] {
            $rejectionReason = $_.Exception.Message
        }
        finally {
            Remove-MuleSoftValidationScratch `
                -ProjectRoot $productionRoot `
                -ScratchRoot $rejectedScratch
        }

        Assert-MuleSoftValidationTest `
            -Condition (
                $rejectionReason.Contains("[TEST]") -and
                $rejectionReason.Contains("before body access") -and
                $rejectedItem.BodyReadCount -eq 0
            ) `
            -Name "Non-TEST subject is rejected before body access: $rejectedSubject"
    }
    $rejectionProductionUnchanged = Compare-MuleSoftProductionSnapshots `
        -Before $rejectionProductionBefore `
        -After (Get-MuleSoftProductionSnapshot -ProjectRoot $productionRoot)
    Assert-MuleSoftValidationTest `
        -Condition (
            -not (Test-Path -LiteralPath (
                Join-Path $productionRoot "reports\mulesoft-evaluations"
            )) -and
            $rejectionProductionUnchanged
        ) `
        -Name "Rejected candidates produce no evaluation report or production-file changes"

    $offsetItem = New-MuleSoftValidationItem `
        -EntryId "offset-entry" `
        -MessageId "<offset@example.test>" `
        -Subject "[TEST] MuleSoft Application Alert - OffsetApp" `
        -Body "Error Code: 400"
    $offsetItem.ReceivedTime = [datetimeoffset]::Parse(
        "2026-12-11T21:11:10.6123456-04:00",
        [System.Globalization.CultureInfo]::InvariantCulture
    )
    $offsetInbox = New-MuleSoftValidationInbox -Items @($offsetItem)
    $offsetIdentifier = Get-EmailProcessingIdentifier -Email (
        [PSCustomObject]@{
            InternetMessageId = "<offset@example.test>"
            StoreID = $offsetInbox.StoreID
            EntryID = "offset-entry"
        }
    )
    $offsetScratch = Join-Path $tempRoot "offset-scratch"
    $offsetExpected = $offsetItem.ReceivedTime.ToString(
        "o",
        [System.Globalization.CultureInfo]::InvariantCulture
    )
    try {
        $offsetResult = Invoke-MuleSoftIsolatedEmailEvaluation `
            -Inbox $offsetInbox `
            -TargetIdentifierSha256 (
                Get-MuleSoftIdentifierFingerprint -Identifier $offsetIdentifier
            ) `
            -ProjectRoot $productionRoot `
            -ScratchRoot $offsetScratch
    }
    finally {
        Remove-MuleSoftValidationScratch `
            -ProjectRoot $productionRoot `
            -ScratchRoot $offsetScratch
    }
    Assert-MuleSoftValidationTest `
        -Condition (
            $offsetResult.ReceivedTime -eq $offsetExpected -and
            $offsetResult.ReceivedTime.EndsWith("-04:00") -and
            $offsetItem.BodyReadCount -eq 1
        ) `
        -Name "Selected email ReceivedTime preserves its original UTC offset"

    $scratchText = Get-Content `
        -LiteralPath (Join-Path $scratchRoot "muleSoftEvaluation.json") `
        -Raw
    $productionUnchanged = Compare-MuleSoftProductionSnapshots `
        -Before $productionBefore `
        -After (Get-MuleSoftProductionSnapshot -ProjectRoot $productionRoot)
    Assert-MuleSoftValidationTest `
        -Condition (
            -not $scratchText.Contains("BODY_ONLY_SENTINEL_MUST_NOT_BE_PERSISTED") -and
            -not $scratchText.Contains("NON_TARGET_BODY_MUST_NOT_BE_READ") -and
            $productionUnchanged
        ) `
        -Name "Scratch output excludes the email body and production files remain unchanged"

    $invalidFingerprintRejected = $false
    try {
        Invoke-MuleSoftIsolatedEmailEvaluation `
            -Inbox $targetInbox `
            -TargetIdentifierSha256 "not-a-fingerprint" `
            -ProjectRoot $productionRoot `
            -ScratchRoot (Join-Path $tempRoot "invalid-fingerprint-scratch") |
            Out-Null
    }
    catch [System.ArgumentException] {
        $invalidFingerprintRejected = $true
    }
    Assert-MuleSoftValidationTest `
        -Condition (
            $invalidFingerprintRejected -and
            -not (Test-Path -LiteralPath (Join-Path $tempRoot "invalid-fingerprint-scratch")) -and
            @($targetInbox.Items.Values | Where-Object BodyReadCount -ne 0).Count -eq 1
        ) `
        -Name "Invalid fingerprints fail before creating scratch data or reading bodies"

    $mismatchRejected = $false
    try {
        Find-MuleSoftEmailByFingerprint `
            -Inbox $targetInbox `
            -TargetIdentifierSha256 (
                Get-MuleSoftIdentifierFingerprint -Identifier "InternetMessageId:<missing@example.test>"
            ) `
            -Configuration $configuration |
            Out-Null
    }
    catch [System.IO.InvalidDataException] {
        $mismatchRejected = $_.Exception.Message -like "*exactly one*"
    }
    Assert-MuleSoftValidationTest `
        -Condition (
            $mismatchRejected -and
            @($targetInbox.Items.Values | Where-Object BodyReadCount -ne 0).Count -eq 1
        ) `
        -Name "A fingerprint that matches no email fails before body access"

    $noCandidateScan = Get-MuleSoftRecentCandidatePreview `
        -Inbox (New-MuleSoftValidationInbox -Items @(
            (New-MuleSoftValidationItem `
                -EntryId "unrelated-entry" `
                -MessageId "<unrelated@example.test>" `
                -Subject "Unrelated synthetic email" `
                -Body "UNREAD_UNRELATED_BODY")
        )) `
        -Configuration $configuration
    Assert-MuleSoftValidationTest `
        -Condition (
            $noCandidateScan.CandidateCount -eq 0 -and
            $noCandidateScan.ReadErrors -eq 0
        ) `
        -Name "Discovery safely returns zero candidates when no subject matches"

    Remove-MuleSoftValidationScratch `
        -ProjectRoot $productionRoot `
        -ScratchRoot $scratchRoot
    Assert-MuleSoftValidationTest `
        -Condition (-not (Test-Path -LiteralPath $scratchRoot)) `
        -Name "Isolated scratch data is removed after results have been read"

    $ambiguousInbox = New-MuleSoftValidationInbox -Items @(
        $targetItem,
        (New-MuleSoftValidationItem `
            -EntryId "duplicate-entry" `
            -MessageId "<target@example.test>" `
            -Subject $targetSubject `
            -Body "MUST_NOT_BE_READ")
    )
    $ambiguousRejected = $false
    try {
        Find-MuleSoftEmailByFingerprint `
            -Inbox $ambiguousInbox `
            -TargetIdentifierSha256 $targetFingerprint `
            -Configuration $configuration |
            Out-Null
    }
    catch [System.IO.InvalidDataException] {
        $ambiguousRejected = $_.Exception.Message -like "*exactly one*"
    }
    Assert-MuleSoftValidationTest `
        -Condition (
            $ambiguousRejected -and
            $targetItem.BodyReadCount -eq 1
        ) `
        -Name "Ambiguous identifiers fail before reading any target body"

    $lockPath = Get-ExecutionLockPath -ProjectRoot $lockTestRoot
    [System.IO.File]::WriteAllText($lockPath, "SYNTHETIC_LOCK_SENTINEL")
    $lockContents = Get-Content -LiteralPath $lockPath -Raw
    $lockRejected = $false
    try {
        Enter-MuleSoftValidationExclusivity -ProjectRoot $lockTestRoot |
            Out-Null
    }
    catch [System.InvalidOperationException] {
        $lockRejected = $true
    }
    Assert-MuleSoftValidationTest `
        -Condition (
            $lockRejected -and
            (Get-Content -LiteralPath $lockPath -Raw) -eq $lockContents
        ) `
        -Name "Existing monitor lock causes fail-closed rejection without changing the lock"

    $outsideScratchRejected = $false
    try {
        Assert-MuleSoftScratchRoot `
            -ProjectRoot $productionRoot `
            -ScratchRoot (Join-Path $productionRoot "scratch")
    }
    catch [System.ArgumentException] {
        $outsideScratchRejected = $true
    }
    Assert-MuleSoftValidationTest `
        -Condition $outsideScratchRejected `
        -Name "Scratch writes under the production project root are rejected"
}
finally {
    if (Test-Path -LiteralPath $tempRoot -PathType Container) {
        Remove-Item -LiteralPath $tempRoot -Recurse -Force
    }
}

Write-Host ""
Write-Host "MuleSoft Inbox validation tests passed: $script:passed"
