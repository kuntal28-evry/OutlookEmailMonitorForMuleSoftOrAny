function Connect-PersistentRunningOutlook {

    $connection = Connect-Outlook
    if (
        $null -eq $connection -or
        $null -eq $connection.Outlook -or
        $null -eq $connection.Namespace -or
        $null -eq $connection.Inbox
    ) {
        throw [System.InvalidOperationException]::new(
            "The Classic Outlook connector did not return a complete connection."
        )
    }

    return $connection
}


function Get-PersistentExplorerActiveStatus {

    param(
        $Explorer,
        $ActiveExplorer
    )

    if ($null -eq $ActiveExplorer) {
        return "Unavailable"
    }
    if ([object]::ReferenceEquals($Explorer, $ActiveExplorer)) {
        return "Yes"
    }
    if (
        -not [System.Runtime.InteropServices.Marshal]::IsComObject($Explorer) -or
        -not [System.Runtime.InteropServices.Marshal]::IsComObject($ActiveExplorer)
    ) {
        return "No"
    }

    $explorerUnknown = [IntPtr]::Zero
    $activeUnknown = [IntPtr]::Zero
    try {
        $explorerUnknown =
            [System.Runtime.InteropServices.Marshal]::GetIUnknownForObject($Explorer)
        $activeUnknown =
            [System.Runtime.InteropServices.Marshal]::GetIUnknownForObject($ActiveExplorer)
        if ($explorerUnknown -eq $activeUnknown) {
            return "Yes"
        }
        return "No"
    }
    catch {
        return "Unavailable"
    }
    finally {
        if ($explorerUnknown -ne [IntPtr]::Zero) {
            [void][System.Runtime.InteropServices.Marshal]::Release(
                $explorerUnknown
            )
        }
        if ($activeUnknown -ne [IntPtr]::Zero) {
            [void][System.Runtime.InteropServices.Marshal]::Release(
                $activeUnknown
            )
        }
    }
}


function Get-PersistentExplorerSelectionSnapshot {

    param(
        [Parameter(Mandatory = $true)]
        $Outlook
    )

    if ($null -eq $Outlook) {
        throw [System.InvalidOperationException]::new(
            "The Outlook application is unavailable."
        )
    }

    try {
        $explorers = $Outlook.Explorers
        $explorerCount = [int]$explorers.Count
    }
    catch {
        throw [System.IO.IOException]::new(
            "Unable to inspect Outlook Explorer windows."
        )
    }
    if ($null -eq $explorers) {
        throw [System.InvalidOperationException]::new(
            "Open an Outlook Explorer and select the target email."
        )
    }

    $activeExplorer = $null
    try {
        $activeExplorer = $Outlook.ActiveExplorer()
    }
    catch {
        # Active Explorer state is diagnostic only; selected items are still enumerated.
    }

    $rows = [System.Collections.Generic.List[object]]::new()
    $errors = [System.Collections.Generic.List[object]]::new()
    for ($explorerIndex = 1; $explorerIndex -le $explorerCount; $explorerIndex++) {
        $explorer = $null
        try {
            $explorer = $explorers.Item($explorerIndex)
            if ($null -eq $explorer) {
                throw [System.IO.InvalidDataException]::new(
                    "Outlook returned an empty Explorer."
                )
            }
        }
        catch {
            $errors.Add([PSCustomObject]@{
                ExplorerIndex = $explorerIndex
                ErrorType = $_.Exception.GetType().Name
            })
            $rows.Add([PSCustomObject]@{
                ExplorerIndex = $explorerIndex
                IsActive = "Unavailable"
                SelectionCount = -1
                SelectedItemIndex = -1
                Subject = "Unavailable"
                ReceivedTime = $null
                IdentifierType = "Unavailable"
                Fingerprint = "Unavailable"
                IsMailItem = $false
                InspectionError = $true
                Item = $null
                StoreID = ""
            })
            continue
        }

        $activeStatus = Get-PersistentExplorerActiveStatus `
            -Explorer $explorer `
            -ActiveExplorer $activeExplorer
        $selection = $null
        try {
            $selection = $explorer.Selection
            if ($null -eq $selection) {
                throw [System.IO.InvalidDataException]::new(
                    "Outlook returned an empty Explorer selection."
                )
            }
            $selectionCount = [int]$selection.Count
        }
        catch {
            $errors.Add([PSCustomObject]@{
                ExplorerIndex = $explorerIndex
                ErrorType = $_.Exception.GetType().Name
            })
            $rows.Add([PSCustomObject]@{
                ExplorerIndex = $explorerIndex
                IsActive = $activeStatus
                SelectionCount = -1
                SelectedItemIndex = -1
                Subject = "Unavailable"
                ReceivedTime = $null
                IdentifierType = "Unavailable"
                Fingerprint = "Unavailable"
                IsMailItem = $false
                InspectionError = $true
                Item = $null
                StoreID = ""
            })
            continue
        }

        if ($selectionCount -eq 0) {
            $rows.Add([PSCustomObject]@{
                ExplorerIndex = $explorerIndex
                IsActive = $activeStatus
                SelectionCount = 0
                SelectedItemIndex = 0
                Subject = "<no selected item>"
                ReceivedTime = $null
                IdentifierType = "Unavailable"
                Fingerprint = "Unavailable"
                IsMailItem = $false
                InspectionError = $false
                Item = $null
                StoreID = ""
            })
            continue
        }

        for ($selectionIndex = 1; $selectionIndex -le $selectionCount; $selectionIndex++) {
            $item = $null
            try {
                $item = $selection.Item($selectionIndex)
                if ($null -eq $item) {
                    throw [System.IO.InvalidDataException]::new(
                        "Outlook returned an empty selected item."
                    )
                }

                $class = [int]$item.Class
                if ($class -ne 43) {
                    $subject = "Unavailable"
                    try {
                        $subject = [string]$item.Subject
                    }
                    catch {
                        # The subject is optional diagnostic metadata.
                    }
                    $rows.Add([PSCustomObject]@{
                        ExplorerIndex = $explorerIndex
                        IsActive = $activeStatus
                        SelectionCount = $selectionCount
                        SelectedItemIndex = $selectionIndex
                        Subject = $subject
                        ReceivedTime = $null
                        IdentifierType = "Not a MailItem"
                        Fingerprint = "Unavailable"
                        IsMailItem = $false
                        InspectionError = $false
                        Item = $item
                        StoreID = ""
                    })
                    continue
                }

                $storeID = Get-PersistentOutlookItemStoreId -Item $item
                $metadata = Get-SingleEmailItemMetadata `
                    -Item $item `
                    -StoreID $storeID
                $rows.Add([PSCustomObject]@{
                    ExplorerIndex = $explorerIndex
                    IsActive = $activeStatus
                    SelectionCount = $selectionCount
                    SelectedItemIndex = $selectionIndex
                    Subject = [string]$metadata.Subject
                    ReceivedTime = $metadata.ReceivedTime
                    IdentifierType = [string]$metadata.IdentifierType
                    Fingerprint = [string]$metadata.Fingerprint
                    IsMailItem = $true
                    InspectionError = $false
                    Item = $item
                    StoreID = $storeID
                })
            }
            catch {
                $errors.Add([PSCustomObject]@{
                    ExplorerIndex = $explorerIndex
                    ErrorType = $_.Exception.GetType().Name
                })
                $rows.Add([PSCustomObject]@{
                    ExplorerIndex = $explorerIndex
                    IsActive = $activeStatus
                    SelectionCount = $selectionCount
                    SelectedItemIndex = $selectionIndex
                    Subject = "Unavailable"
                    ReceivedTime = $null
                    IdentifierType = "Unavailable"
                    Fingerprint = "Unavailable"
                    IsMailItem = $false
                    InspectionError = $true
                    Item = $item
                    StoreID = ""
                })
            }
        }
    }

    return [PSCustomObject]@{
        ExplorerCount = $explorerCount
        Rows = @($rows.ToArray())
        Errors = @($errors.ToArray())
    }
}


function Write-PersistentExplorerSelectionDiagnostic {

    param(
        [Parameter(Mandatory = $true)]
        $Snapshot,

        [Parameter(Mandatory = $true)]
        [ValidatePattern("^[A-Fa-f0-9]{64}$")]
        [string]$TargetIdentifierSha256
    )

    Write-Host "Outlook Explorer selection diagnostic (metadata only):"
    foreach ($row in @($Snapshot.Rows)) {
        $selectionCount = if ($row.SelectionCount -lt 0) {
            "Unavailable"
        }
        else {
            [string]$row.SelectionCount
        }
        Write-Host (
            "Explorer index: {0} | Active: {1} | Selection count: {2}" -f
            $row.ExplorerIndex,
            $row.IsActive,
            $selectionCount
        )
        if ($row.SelectedItemIndex -gt 0) {
            $receivedTimeText = if ($row.ReceivedTime -is [datetime]) {
                $row.ReceivedTime.ToString("o")
            }
            else {
                "Unavailable"
            }
            Write-Host (
                "  Selected item index: {0}" -f $row.SelectedItemIndex
            )
            Write-Host (
                "  Selected email subject: {0}" -f $row.Subject
            )
            Write-Host (
                "  Selected email received time: {0}" -f $receivedTimeText
            )
            Write-Host (
                "  Selected email identifier type: {0}" -f $row.IdentifierType
            )
            Write-Host (
                "  Calculated selected-item SHA-256: {0}" -f $row.Fingerprint
            )
        }
        if ($row.InspectionError) {
            $matchingErrors = @(
                $Snapshot.Errors |
                    Where-Object { $_.ExplorerIndex -eq $row.ExplorerIndex }
            )
            $errorType = if ($matchingErrors.Count -gt 0) {
                [string]$matchingErrors[0].ErrorType
            }
            else {
                "Unknown"
            }
            Write-Host ("  Inspection error type: {0}" -f $errorType)
        }
    }
    Write-Host ("Supplied SHA-256: {0}" -f $TargetIdentifierSha256)
}


function Get-PersistentSelectedOutlookMailItem {

    param(
        [Parameter(Mandatory = $true)]
        $Outlook,

        [Parameter(Mandatory = $true)]
        [ValidatePattern("^[A-Fa-f0-9]{64}$")]
        [string]$TargetIdentifierSha256
    )

    $snapshot = Get-PersistentExplorerSelectionSnapshot -Outlook $Outlook
    Write-PersistentExplorerSelectionDiagnostic `
        -Snapshot $snapshot `
        -TargetIdentifierSha256 $TargetIdentifierSha256

    if (@($snapshot.Errors).Count -gt 0) {
        throw [System.IO.IOException]::new(
            "One or more Outlook Explorer selections could not be inspected; processing was refused."
        )
    }

    $matchingItems = @(
        $snapshot.Rows |
            Where-Object {
                $_.IsMailItem -and
                [string]::Equals(
                    [string]$_.Fingerprint,
                    $TargetIdentifierSha256,
                    [System.StringComparison]::OrdinalIgnoreCase
                )
            }
    )
    if ($matchingItems.Count -gt 1) {
        throw [System.InvalidOperationException]::new(
            "The supplied fingerprint matches multiple selected emails; select only one matching email."
        )
    }
    if ($matchingItems.Count -eq 1) {
        if ($matchingItems[0].SelectionCount -ne 1) {
            throw [System.InvalidOperationException]::new(
                "Select exactly one Outlook item in the Explorer containing the target email."
            )
        }
        return [PSCustomObject]@{
            Item = $matchingItems[0].Item
            StoreID = $matchingItems[0].StoreID
        }
    }

    if ($snapshot.ExplorerCount -eq 0) {
        throw [System.InvalidOperationException]::new(
            "Open an Outlook Explorer and select the target email."
        )
    }
    if (@($snapshot.Rows | Where-Object { $_.SelectionCount -gt 1 }).Count -gt 0) {
        throw [System.InvalidOperationException]::new(
            "No selected email matched, and at least one Explorer has multiple selected items. Select the intended email by itself."
        )
    }
    $selectedRows = @(
        $snapshot.Rows |
            Where-Object { $_.SelectedItemIndex -gt 0 }
    )
    if ($selectedRows.Count -eq 0) {
        throw [System.InvalidOperationException]::new(
            "No Outlook Explorer currently has a selected item."
        )
    }
    if (
        @($selectedRows | Where-Object { -not $_.IsMailItem }).Count -eq
        $selectedRows.Count
    ) {
        throw [System.InvalidOperationException]::new(
            "The selected Outlook item is not a MailItem."
        )
    }

    throw [System.IO.InvalidDataException]::new(
        "No selected MailItem in any open Outlook Explorer matches the supplied fingerprint."
    )
}


function Get-PersistentOutlookItemStoreId {

    param(
        [Parameter(Mandatory = $true)]
        $Item
    )

    try {
        return [string]$Item.Parent.StoreID
    }
    catch {
        return ""
    }
}


function Get-PersistentInboxTarget {

    param(
        [Parameter(Mandatory = $true)]
        $Inbox,

        [Parameter(Mandatory = $true)]
        [ValidatePattern("^[A-Fa-f0-9]{64}$")]
        [string]$TargetIdentifierSha256
    )

    if ($null -eq $Inbox) {
        throw [System.InvalidOperationException]::new(
            "The default Outlook Inbox is unavailable."
        )
    }

    $context = New-OutlookEmailBatchContext -Inbox $Inbox
    $target = Find-SingleEmailByIdentifierFingerprint `
        -Context $context `
        -TargetIdentifierSha256 $TargetIdentifierSha256
    return [PSCustomObject]@{
        Item = $target.Item
        Metadata = $target.Metadata
        StoreID = [string]$target.Metadata.Email.StoreID
    }
}


function Assert-PersistentEmailFingerprint {

    param(
        [Parameter(Mandatory = $true)]
        $Item,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$StoreID,

        [Parameter(Mandatory = $true)]
        [ValidatePattern("^[A-Fa-f0-9]{64}$")]
        [string]$TargetIdentifierSha256
    )

    $metadata = Get-SingleEmailItemMetadata `
        -Item $Item `
        -StoreID $StoreID

    if ([string]::IsNullOrWhiteSpace([string]$metadata.Fingerprint)) {
        throw [System.IO.InvalidDataException]::new(
            "The selected email has no reliable identifier."
        )
    }

    if (-not [string]::Equals(
            [string]$metadata.Fingerprint,
            $TargetIdentifierSha256,
            [System.StringComparison]::OrdinalIgnoreCase
        )) {
        $receivedTimeText = if ($metadata.ReceivedTime -is [datetime]) {
            $metadata.ReceivedTime.ToString("o")
        }
        else {
            "Unavailable"
        }

        Write-Host "Persistent email fingerprint verification failed."

        throw [System.IO.InvalidDataException]::new(
            "The selected email fingerprint does not match the supplied value."
        )
    }

    return $metadata
}


function New-PersistentSelectedEmailAdapter {

    param(
        [Parameter(Mandatory = $true)]
        $Item,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$StoreID,

        [Parameter(Mandatory = $true)]
        [ValidatePattern("^[A-Fa-f0-9]{64}$")]
        [string]$TargetIdentifierSha256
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

    $proxy = [PSCustomObject]@{
        Class = [int]$Item.Class
        EntryID = [string]$Item.EntryID
        PropertyAccessor = $Item.PropertyAccessor
        InternetMessageId = $internetMessageId
        StoreID = [string]$StoreID
        SenderName = [string]$Item.SenderName
        SenderEmailAddress = [string]$Item.SenderEmailAddress
        Subject = [string]$Item.Subject
        ReceivedTime = $Item.ReceivedTime
    }

    $sourceItem = $Item
    $sourceStoreID = $StoreID
    $expectedFingerprint = $TargetIdentifierSha256
    $bodyReadDiagnosticState = [hashtable]::Synchronized(@{
        Stage = "Fingerprint verification"
    })
    $bodyGetter = {
        $bodyReadDiagnosticState.Stage = "Fingerprint verification"
        $null = Assert-PersistentEmailFingerprint `
            -Item $sourceItem `
            -StoreID $sourceStoreID `
            -TargetIdentifierSha256 $expectedFingerprint

        $bodyReadDiagnosticState.Stage = "Outlook Body property access"
        return [string]$sourceItem.Body
    }.GetNewClosure()
    $bodyFormatGetter = {
        $bodyReadDiagnosticState.Stage = "Outlook BodyFormat property access"
        return $sourceItem.BodyFormat
    }.GetNewClosure()

    $proxy |
        Add-Member `
            -MemberType NoteProperty `
            -Name "BodyReadDiagnosticState" `
            -Value $bodyReadDiagnosticState
    $proxy |
        Add-Member `
            -MemberType NoteProperty `
            -Name "DeferredBodyGetter" `
            -Value $bodyGetter
    $proxy |
        Add-Member `
            -MemberType NoteProperty `
            -Name "DeferredBodyFormatGetter" `
            -Value $bodyFormatGetter

    return New-SingleItemInboxAdapter -Item $proxy -StoreID $StoreID
}


function Invoke-PersistentSingleEmailProcessing {

    param(
        [Parameter(Mandatory = $true)]
        $Outlook,

        [Parameter(Mandatory = $true)]
        $Namespace,

        [Parameter(Mandatory = $true)]
        $Inbox,

        [Parameter(Mandatory = $true)]
        [ValidatePattern("^[A-Fa-f0-9]{64}$")]
        [string]$TargetIdentifierSha256,

        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,

        [Parameter(Mandatory = $true)]
        $Configuration,

        $AIConfiguration,

        $PatternConfiguration,

        [switch]$Reevaluate,

        [string]$ReevaluationReason = ""
    )

    if ($Reevaluate -and [string]::IsNullOrWhiteSpace($ReevaluationReason)) {
        throw [System.ArgumentException]::new(
            "A reason is required when explicitly re-evaluating an email."
        )
    }
    if (
        -not $Reevaluate -and
        -not [string]::IsNullOrWhiteSpace($ReevaluationReason)
    ) {
        throw [System.ArgumentException]::new(
            "A re-evaluation reason requires the explicit -Reevaluate switch."
        )
    }

    if ($null -eq $Outlook -or $null -eq $Namespace -or $null -eq $Inbox) {
        throw [System.InvalidOperationException]::new(
            "The running Outlook connection is unavailable."
        )
    }

    $selected = Get-PersistentInboxTarget `
        -Inbox $Inbox `
        -TargetIdentifierSha256 $TargetIdentifierSha256

    $resolvedRoot = [System.IO.Path]::GetFullPath($ProjectRoot)
    $null = Assert-PersistentEmailFingerprint `
        -Item $selected.Item `
        -StoreID $selected.StoreID `
        -TargetIdentifierSha256 $TargetIdentifierSha256

    $lockAcquired = $false
    try {
        $null = Acquire-ExecutionLock -ProjectRoot $resolvedRoot
        $lockAcquired = $true

        $null = Assert-PersistentEmailFingerprint `
            -Item $selected.Item `
            -StoreID $selected.StoreID `
            -TargetIdentifierSha256 $TargetIdentifierSha256

        $singleItemInbox = New-PersistentSelectedEmailAdapter `
            -Item $selected.Item `
            -StoreID $selected.StoreID `
            -TargetIdentifierSha256 $TargetIdentifierSha256
        $alertCache = [System.Collections.Generic.Dictionary[string, object]]::new(
            [System.StringComparer]::Ordinal
        )
        $cycle = Invoke-MonitoringCycle `
            -Inbox $singleItemInbox `
            -Namespace $Namespace `
            -Configuration $Configuration `
            -ProjectRoot $resolvedRoot `
            -Limit 1 `
            -CycleTimestamp (Get-Date) `
            -AlertCache $alertCache `
            -AIConfiguration $AIConfiguration `
            -PatternConfiguration $PatternConfiguration `
            -ReevaluationFingerprint $(if ($Reevaluate) {
                $TargetIdentifierSha256
            }
            else {
                ""
            }) `
            -ReevaluationReason $(if ($Reevaluate) {
                $ReevaluationReason
            }
            else {
                ""
            })

        if ($cycle.EmailsRetrieved -ne 1) {
            throw [System.IO.InvalidDataException]::new(
                "Persistent processing did not retrieve exactly one target Inbox email."
            )
        }

        if (
            $cycle.ProcessingErrors -gt 0 -or
            $cycle.IncidentReportFailures -gt 0 -or
            $cycle.CycleErrors -gt 0
        ) {
            throw [System.IO.IOException]::new(
                "Persistent processing failed; inspect the monitoring error output."
            )
        }

        if ($cycle.DuplicatesSkipped -eq 1) {
            $status = "Duplicate"
        }
        elseif ($cycle.Processed -eq 1 -and $Reevaluate) {
            $status = "Reevaluated"
        }
        elseif ($cycle.Processed -eq 1) {
            $status = "Processed"
        }
        elseif ($cycle.UnconfiguredSkipped -eq 1) {
            $status = "SkippedUnconfigured"
        }
        else {
            throw [System.IO.InvalidDataException]::new(
                "Persistent processing returned an unexpected single-email result."
            )
        }

        $generalFailureReport = Write-GeneralFailureHtmlReport `
            -ProjectRoot $resolvedRoot

        return [PSCustomObject]@{
            Status = $status
            TargetIdentifierSha256 = $TargetIdentifierSha256.ToUpperInvariant()
            Reevaluated = [bool]$Reevaluate
            ReevaluationFingerprint = [string]$cycle.ReevaluationFingerprint
            PreviousClassification = [string]$cycle.ReevaluationPreviousClassification
            NewClassification = [string]$cycle.ReevaluationNewClassification
            ReevaluationReason = [string]$cycle.ReevaluationReason
            ReevaluationAuditPath = [string]$cycle.ReevaluationAuditPath
            CycleSummary = $cycle
            GeneralFailureHtmlReportPath = $generalFailureReport.ReportPath
        }
    }
    finally {
        if ($lockAcquired) {
            Release-ExecutionLock -ProjectRoot $resolvedRoot
        }
    }
}
