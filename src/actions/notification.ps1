
function Get-FailureAlertTemplateConfiguration {

    param(
        [string]$ProjectRoot = (Get-Location).Path
    )

    $templatePath = Join-Path $ProjectRoot "config/templates.json"

    if (!(Test-Path -LiteralPath $templatePath -PathType Leaf)) {
        throw [System.IO.FileNotFoundException]::new(
            "Required configuration file is missing: templates.json."
        )
    }

    try {
        $templateConfig = Get-Content `
            -LiteralPath $templatePath `
            -Raw `
            -ErrorAction Stop |
            ConvertFrom-Json -ErrorAction Stop
    }
    catch {
        throw [System.IO.InvalidDataException]::new(
            "Configuration file templates.json is unreadable or contains invalid JSON."
        )
    }

    if (
        $null -eq $templateConfig -or
        $null -eq $templateConfig.PSObject.Properties["templates"] -or
        $templateConfig.templates -isnot [array]
    ) {
        throw [System.IO.InvalidDataException]::new(
            "Configuration file templates.json must define a templates array."
        )
    }

    $template = $templateConfig.templates |
        Where-Object {
            $_.enabled -eq $true -and
            $_.id -eq "TEMPLATE001"
        } |
        Select-Object -First 1

    if (
        $null -eq $template -or
        [string]::IsNullOrWhiteSpace([string]$template.subject) -or
        [string]::IsNullOrWhiteSpace([string]$template.body)
    ) {
        throw [System.IO.InvalidDataException]::new(
            "templates.json must define an enabled TEMPLATE001 with subject and body."
        )
    }

    return $templateConfig
}


function Get-NotificationHistoryPath {

    param(
        [string]$ProjectRoot = (Get-Location).Path
    )

    return Join-Path $ProjectRoot "state\notificationHistory.json"
}


function Get-NotificationHistory {

    param(
        [string]$ProjectRoot = (Get-Location).Path
    )

    $historyPath = Get-NotificationHistoryPath -ProjectRoot $ProjectRoot

    if (-not (Test-Path -LiteralPath $historyPath -PathType Leaf)) {
        return [PSCustomObject]@{
            notifications = @()
        }
    }

    try {
        $history = Get-Content -LiteralPath $historyPath -Raw -ErrorAction Stop |
            ConvertFrom-Json -ErrorAction Stop
    }
    catch {
        throw [System.IO.InvalidDataException]::new(
            "Notification history is unreadable or contains invalid JSON; it was not changed."
        )
    }

    if (
        $null -eq $history -or
        $null -eq $history.PSObject.Properties["notifications"] -or
        $history.notifications -isnot [array]
    ) {
        throw [System.IO.InvalidDataException]::new(
            "Notification history must contain a notifications array; it was not changed."
        )
    }

    return [PSCustomObject]@{
        notifications = @($history.notifications)
    }
}


function Get-ReliableNotificationIdentifier {

    param(
        [Parameter(Mandatory = $true)]
        $Email
    )

    $internetMessageId = [string]$Email.InternetMessageId
    if (-not [string]::IsNullOrWhiteSpace($internetMessageId)) {
        return "InternetMessageId:$($internetMessageId.Trim())"
    }

    $storeId = [string]$Email.StoreID
    $entryId = [string]$Email.EntryID

    if (
        [string]::IsNullOrWhiteSpace($storeId) -or
        [string]::IsNullOrWhiteSpace($entryId)
    ) {
        throw [System.ArgumentException]::new(
            "Notification history requires a reliable email identifier."
        )
    }

    return "StoreID:$($storeId.Trim())|EntryID:$($entryId.Trim())"
}


function Save-NotificationHistory {

    param(
        [Parameter(Mandatory = $true)]
        $History,

        [string]$ProjectRoot = (Get-Location).Path
    )

    $stateDirectory = Join-Path $ProjectRoot "state"
    if (-not (Test-Path -LiteralPath $stateDirectory -PathType Container)) {
        New-Item -ItemType Directory -Path $stateDirectory -Force |
            Out-Null
    }

    $historyPath = Get-NotificationHistoryPath -ProjectRoot $ProjectRoot
    $temporaryPath = "$historyPath.tmp"

    $History |
        ConvertTo-Json -Depth 5 |
        Set-Content -LiteralPath $temporaryPath -Encoding UTF8

    Move-Item `
        -LiteralPath $temporaryPath `
        -Destination $historyPath `
        -Force
}


function Find-NotificationRecord {

    param(
        [array]$Notifications,

        [Parameter(Mandatory = $true)]
        [string]$Identifier
    )

    foreach ($notification in $Notifications) {
        if (
            [string]::Equals(
                [string]$notification.identifier,
                $Identifier,
                [System.StringComparison]::Ordinal
            )
        ) {
            return $notification
        }
    }

    return $null
}


function Start-FailureNotification {

    param(
        [Parameter(Mandatory = $true)]
        $Email,

        [Parameter(Mandatory = $true)]
        $Classification,

        [string]$ProjectRoot = (Get-Location).Path
    )

    if ([string]$Classification.Status -ine "FAILURE") {
        return [PSCustomObject]@{
            Status = "NOT_APPLICABLE"
            Identifier = $null
            Notification = $null
        }
    }

    $identifier = Get-ReliableNotificationIdentifier -Email $Email
    $history = Get-NotificationHistory -ProjectRoot $ProjectRoot
    $existing = Find-NotificationRecord `
        -Notifications @($history.notifications) `
        -Identifier $identifier

    if (
        $null -ne $existing -and
        ([string]$existing.status -ieq "Generated" -or
            [string]$existing.status -ieq "Suppressed as duplicate")
    ) {
        $suppressedRecord = [PSCustomObject]@{
            identifier = $identifier
            status = "Suppressed as duplicate"
            generatedAt = $null
            updatedAt = (Get-Date).ToUniversalTime().ToString("o")
            templateId = "TEMPLATE001"
            reason = [string]$Classification.Reason
        }

        $updatedNotifications = @()
        foreach ($record in @($history.notifications)) {
            if (
                [string]::Equals(
                    [string]$record.identifier,
                    $identifier,
                    [System.StringComparison]::Ordinal
                )
            ) {
                $updatedNotifications += $suppressedRecord
            }
            else {
                $updatedNotifications += $record
            }
        }

        Save-NotificationHistory `
            -History ([PSCustomObject]@{
                notifications = $updatedNotifications
            }) `
            -ProjectRoot $ProjectRoot

        return [PSCustomObject]@{
            Status = "Suppressed as duplicate"
            Identifier = $identifier
            Notification = $existing
        }
    }

    $now = (Get-Date).ToUniversalTime().ToString("o")
    $notification = [PSCustomObject]@{
        identifier = $identifier
        status = "Pending"
        generatedAt = $null
        updatedAt = $now
        templateId = "TEMPLATE001"
        reason = [string]$Classification.Reason
    }

    $updatedNotifications = @()
    foreach ($record in @($history.notifications)) {
        if (
            -not [string]::Equals(
                [string]$record.identifier,
                $identifier,
                [System.StringComparison]::Ordinal
            )
        ) {
            $updatedNotifications += $record
        }
    }
    $updatedNotifications += $notification

    Save-NotificationHistory `
        -History ([PSCustomObject]@{
            notifications = $updatedNotifications
        }) `
        -ProjectRoot $ProjectRoot

    return [PSCustomObject]@{
        Status = "Pending"
        Identifier = $identifier
        Notification = $notification
    }
}


function Complete-FailureNotification {

    param(
        [Parameter(Mandatory = $true)]
        [string]$Identifier,

        [string]$ProjectRoot = (Get-Location).Path
    )

    $history = Get-NotificationHistory -ProjectRoot $ProjectRoot
    $updatedNotifications = @()
    $found = $false
    $now = (Get-Date).ToUniversalTime().ToString("o")

    foreach ($record in @($history.notifications)) {
        if (
            [string]::Equals(
                [string]$record.identifier,
                $Identifier,
                [System.StringComparison]::Ordinal
            )
        ) {
            $updatedNotifications += [PSCustomObject]@{
                identifier = [string]$record.identifier
                status = "Generated"
                generatedAt = $now
                updatedAt = $now
                templateId = [string]$record.templateId
                reason = [string]$record.reason
            }
            $found = $true
        }
        else {
            $updatedNotifications += $record
        }
    }

    if (-not $found) {
        throw [System.InvalidOperationException]::new(
            "Notification history has no pending record to complete."
        )
    }

    Save-NotificationHistory `
        -History ([PSCustomObject]@{
            notifications = $updatedNotifications
        }) `
        -ProjectRoot $ProjectRoot
}


function Fail-FailureNotification {

    param(
        [Parameter(Mandatory = $true)]
        [string]$Identifier,

        [string]$ProjectRoot = (Get-Location).Path
    )

    $history = Get-NotificationHistory -ProjectRoot $ProjectRoot
    $updatedNotifications = @()
    $found = $false
    $now = (Get-Date).ToUniversalTime().ToString("o")

    foreach ($record in @($history.notifications)) {
        if (
            [string]::Equals(
                [string]$record.identifier,
                $Identifier,
                [System.StringComparison]::Ordinal
            )
        ) {
            $updatedNotifications += [PSCustomObject]@{
                identifier = [string]$record.identifier
                status = "Failed"
                generatedAt = $null
                updatedAt = $now
                templateId = [string]$record.templateId
                reason = [string]$record.reason
            }
            $found = $true
        }
        else {
            $updatedNotifications += $record
        }
    }

    if (-not $found) {
        return
    }

    Save-NotificationHistory `
        -History ([PSCustomObject]@{
            notifications = $updatedNotifications
        }) `
        -ProjectRoot $ProjectRoot
}


function New-FailureAlert {

    param(
        [Parameter(Mandatory = $true)]
        $Email,

        [Parameter(Mandatory = $true)]
        $Classification,

        [string]$JobName = "Not specified",

        [string]$ProjectRoot = (Get-Location).Path
    )

    # Only generate failure alerts for confirmed FAILURE classifications
    if ($Classification.Status -ne "FAILURE") {
        throw "Failure alert not generated. Classification is not FAILURE."
    }

    $templateConfig = Get-FailureAlertTemplateConfiguration `
        -ProjectRoot $ProjectRoot

    $template = $templateConfig.templates |
        Where-Object {
            $_.enabled -eq $true -and
            $_.id -eq "TEMPLATE001"
        } |
        Select-Object -First 1

    # Extract the first matched failure condition
    $failureCondition = "Not available"

    if ($Classification.MatchedFailures.Count -gt 0) {
        $failureCondition = (
            $Classification.MatchedFailures
        ) -join "; "
    }
    # Report recovery information without assuming recovery succeeded
    $recoveryStatus = "No recovery condition detected"

    if ($Classification.MatchedRecoveries.Count -gt 0) {
        $recoveryStatus = (
            $Classification.MatchedRecoveries
        ) -join "; "
    }

    # Format received time
    $receivedTime = "Not available"

    if ($null -ne $Email.ReceivedTime) {
        $receivedTime = ([datetime]$Email.ReceivedTime).ToString(
            "yyyy-MM-dd HH:mm:ss"
        )
    }

    # Prepare template replacement values
    $values = @{
        "{Status}"            = [string]$Classification.Status
        "{JobName}"           = $JobName
        "{Sender}"            = [string]$Email.SenderEmailAddress
        "{OriginalSubject}"   = [string]$Email.Subject
        "{ReceivedTime}"      = $receivedTime
        "{FailureCondition}"  = $failureCondition
        "{RecoveryStatus}"    = $recoveryStatus
        "{Reason}"            = [string]$Classification.Reason
    }

    $alertSubject = [string]$template.subject
    $alertBody = [string]$template.body

    foreach ($key in $values.Keys) {
        $alertSubject = $alertSubject.Replace(
            $key,
            $values[$key]
        )

        $alertBody = $alertBody.Replace(
            $key,
            $values[$key]
        )
    }

    # Return the prepared alert; do not send it
    return [PSCustomObject]@{
        TemplateId = $template.id
        Subject    = $alertSubject
        Body       = $alertBody
        GeneratedAt = Get-Date
        Sent       = $false
    }
}
