function New-OutlookEmailBatchContext {

    param(
        [Parameter(Mandatory = $true)]
        $Inbox
    )

    try {
        $items = $Inbox.Items
        $items.Sort("[ReceivedTime]", $false)
        $snapshotCount = [int]$items.Count
        $storeId = $null

        try {
            $storeId = [string]$Inbox.StoreID
        }
        catch {
            # StoreID is optional when the fallback identifier is unavailable.
        }

        return [PSCustomObject]@{
            Items = $items
            SnapshotCount = $snapshotCount
            StoreID = $storeId
        }
    }
    catch {
        throw [System.IO.IOException]::new(
            "Unable to prepare a stable Inbox item snapshot."
        )
    }
}


function Get-OutlookEmailBatch {

    param(
        [Parameter(Mandatory = $true)]
        $Context,

        [ValidateRange(0, 2147483647)]
        [int]$Offset = 0,

        [ValidateRange(1, 2147483647)]
        [int]$Limit = 10
    )

    if (
        $null -eq $Context.Items -or
        $Context.SnapshotCount -lt 0 -or
        $Offset -gt $Context.SnapshotCount
    ) {
        throw [System.IO.InvalidDataException]::new(
            "Inbox batch context or offset is invalid."
        )
    }

    $endOffset = [Math]::Min(
        [int]$Context.SnapshotCount,
        ($Offset + $Limit)
    )
    $emailResults = [System.Collections.Generic.List[object]]::new()

    try {
        for ($itemIndex = ($Offset + 1); $itemIndex -le $endOffset; $itemIndex++) {
            $item = $Context.Items.Item($itemIndex)

            # Outlook Class 43 represents a MailItem.
            if ($item.Class -ne 43) {
                continue
            }

            $internetMessageId = $null
            try {
                $internetMessageId = [string]$item.PropertyAccessor.GetProperty(
                    "http://schemas.microsoft.com/mapi/proptag/0x1035001F"
                )
            }
            catch {
                # EntryID and StoreID remain available as fallback identifiers.
            }

            $receivedTime = $null
            try {
                $receivedTime = $item.ReceivedTime
            }
            catch {
                # The original received time is unavailable for this item.
            }

            $emailResults.Add([PSCustomObject]@{
                EntryID = [string]$item.EntryID
                StoreID = [string]$Context.StoreID
                InternetMessageId = $internetMessageId
                SenderName = [string]$item.SenderName
                SenderEmailAddress = [string]$item.SenderEmailAddress
                Subject = [string]$item.Subject
                ReceivedTime = $receivedTime
                Body = [string]$item.Body
                BodyFormat = $item.BodyFormat
            })
        }
    }
    catch {
        throw [System.IO.IOException]::new(
            "Unable to read an Inbox item batch."
        )
    }

    return [PSCustomObject]@{
        Emails = @($emailResults.ToArray())
        StartOffset = $Offset
        NextOffset = $endOffset
        SnapshotCount = [int]$Context.SnapshotCount
        HasMore = ($endOffset -lt [int]$Context.SnapshotCount)
    }
}


function Get-OutlookEmails {

    param(
        [Parameter(Mandatory = $true)]
        $Inbox,

        [ValidateRange(1, 2147483647)]
        [int]$Limit = 10
    )

    Write-Host "Reading emails from Outlook..."

    $context = New-OutlookEmailBatchContext -Inbox $Inbox
    $batch = Get-OutlookEmailBatch `
        -Context $context `
        -Offset 0 `
        -Limit $Limit

    Write-Host "Emails retrieved:" $batch.Emails.Count -ForegroundColor Green
    return @($batch.Emails)
}


function ConvertTo-OutlookReceivedTimeOffset {

    param(
        [Parameter(Mandatory = $true)]
        $Value
    )

    if ($Value -is [datetimeoffset]) {
        return [datetimeoffset]$Value
    }

    if ($Value -is [datetime]) {
        $dateTime = [datetime]$Value
        if ($dateTime.Kind -eq [System.DateTimeKind]::Unspecified) {
            $offset = [System.TimeZoneInfo]::Local.GetUtcOffset($dateTime)
            return [datetimeoffset]::new($dateTime, $offset)
        }
        return [datetimeoffset]::new($dateTime)
    }

    $receivedTime = [datetimeoffset]::MinValue
    if (-not [datetimeoffset]::TryParse(
            [string]$Value,
            [System.Globalization.CultureInfo]::InvariantCulture,
            [System.Globalization.DateTimeStyles]::AssumeLocal,
            [ref]$receivedTime
        )) {
        throw [System.IO.InvalidDataException]::new(
            "Outlook returned an invalid ReceivedTime value."
        )
    }

    return $receivedTime
}


function Get-OutlookRecentMuleSoftEmails {

    param(
        [Parameter(Mandatory = $true)]
        $Inbox,

        [Parameter(Mandatory = $true)]
        [datetimeoffset]$Since,

        [Parameter(Mandatory = $true)]
        [datetimeoffset]$Until,

        [Parameter(Mandatory = $true)]
        $Configuration
    )

    try {
        $items = $Inbox.Items
        $items.Sort("[ReceivedTime]", $true)
        $itemCount = [int]$items.Count
    }
    catch {
        throw [System.IO.IOException]::new(
            "Unable to prepare a recent Inbox snapshot for the MuleSoft dashboard."
        )
    }

    $storeId = ""
    try {
        $storeId = [string]$Inbox.StoreID
    }
    catch {
        try {
            $storeId = [string]$Inbox.Store.StoreID
        }
        catch {
            $storeId = ""
        }
    }

    $emails = [System.Collections.Generic.List[object]]::new()
    $readErrors = 0
    for ($index = 1; $index -le $itemCount; $index++) {
        try {
            $item = $items.Item($index)
            if ($item.Class -ne 43) {
                continue
            }

            $receivedTime = ConvertTo-OutlookReceivedTimeOffset `
                -Value $item.ReceivedTime
            if ($receivedTime -lt $Since) {
                break
            }
            if ($receivedTime -gt $Until) {
                continue
            }

            $subject = [string]$item.Subject
            if ($null -eq (Find-MuleSoftEmailType `
                        -Subject $subject `
                        -Configuration $Configuration)) {
                continue
            }

            $internetMessageId = $null
            try {
                $internetMessageId = [string]$item.PropertyAccessor.GetProperty(
                    "http://schemas.microsoft.com/mapi/proptag/0x1035001F"
                )
            }
            catch {
                $internetMessageId = $null
            }

            $entryId = ""
            try {
                $entryId = [string]$item.EntryID
            }
            catch {
                $entryId = ""
            }

            $emails.Add([PSCustomObject]@{
                EntryID = $entryId
                StoreID = $storeId
                InternetMessageId = $internetMessageId
                Subject = $subject
                ReceivedTime = $receivedTime
                Body = [string]$item.Body
            })
        }
        catch {
            $readErrors++
        }
    }

    return [PSCustomObject]@{
        Emails = @($emails.ToArray())
        ReadErrors = $readErrors
        InboxItemCount = $itemCount
    }
}
