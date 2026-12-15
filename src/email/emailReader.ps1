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
        [int]$Limit = 10,

        [switch]$MetadataOnly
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
    $metadataErrors = [System.Collections.Generic.List[object]]::new()
    $nonMailItemsSkipped = 0

    try {
        for ($itemIndex = ($Offset + 1); $itemIndex -le $endOffset; $itemIndex++) {
            try {
                $item = $Context.Items.Item($itemIndex)
                if ($null -eq $item) {
                    throw [System.IO.InvalidDataException]::new(
                        "Outlook returned an empty item."
                    )
                }

                # Outlook Class 43 represents a MailItem.
                if ($item.Class -ne 43) {
                    $nonMailItemsSkipped++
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

                $email = [PSCustomObject]@{
                    EntryID = [string]$item.EntryID
                    StoreID = [string]$Context.StoreID
                    InternetMessageId = $internetMessageId
                    SenderName = [string]$item.SenderName
                    SenderEmailAddress = [string]$item.SenderEmailAddress
                    Subject = [string]$item.Subject
                    ReceivedTime = $receivedTime
                }
                if ($MetadataOnly) {
                    $email |
                        Add-Member `
                            -MemberType NoteProperty `
                            -Name "Body" `
                            -Value $null
                    $email |
                        Add-Member `
                            -MemberType NoteProperty `
                            -Name "BodyFormat" `
                            -Value $null
                    $email |
                        Add-Member `
                            -MemberType NoteProperty `
                            -Name "OutlookItem" `
                            -Value $item
                }
                else {
                    $email |
                        Add-Member `
                            -MemberType NoteProperty `
                            -Name "Body" `
                            -Value ([string]$item.Body)
                    $email |
                        Add-Member `
                            -MemberType NoteProperty `
                            -Name "BodyFormat" `
                            -Value $item.BodyFormat
                }
                $emailResults.Add($email)
            }
            catch {
                if (-not $MetadataOnly) {
                    throw [System.IO.IOException]::new(
                        "Unable to read an Inbox item batch."
                    )
                }

                $metadataErrors.Add([PSCustomObject]@{
                    ItemIndex = $itemIndex
                    ErrorType = $_.Exception.GetType().Name
                })
            }
        }
    }
    catch {
        throw [System.IO.IOException]::new(
            "Unable to read an Inbox item batch."
        )
    }

    return [PSCustomObject]@{
        Emails = @($emailResults.ToArray())
        MetadataErrors = @($metadataErrors.ToArray())
        NonMailItemsSkipped = $nonMailItemsSkipped
        StartOffset = $Offset
        NextOffset = $endOffset
        SnapshotCount = [int]$Context.SnapshotCount
        HasMore = ($endOffset -lt [int]$Context.SnapshotCount)
    }
}


function Get-GeneralEmailErrorCategory {

    param(
        [Parameter(Mandatory = $true)]
        $ExtractedFields,

        [Parameter(Mandatory = $true)]
        [ValidateSet("SUCCESS", "FAILURE", "UNKNOWN")]
        [string]$ClassificationStatus
    )

    $category = [string]$ExtractedFields.ErrorCodeCategory
    if ($category -eq "Application-specific") {
        if ($ClassificationStatus -eq "FAILURE") {
            return "Application Error"
        }
        return "Not captured"
    }
    if ([string]::IsNullOrWhiteSpace($category)) {
        return "Not captured"
    }
    return $category
}


function Get-GeneralEmailExtractedFields {

    param(
        [AllowNull()]
        [string]$Body
    )

    $fields = [ordered]@{
        Application = ""
        Environment = ""
        JobName = ""
        FlowName = ""
        Status = ""
        FinalStatus = ""
        ErrorCode = ""
        HttpStatusCode = ""
        ErrorCodeCategory = ""
        ErrorCodeValidationStatus = "Not captured"
        ErrorMessage = ""
        ErrorDescription = ""
    }
    if ([string]::IsNullOrWhiteSpace($Body)) {
        return [PSCustomObject]$fields
    }

    $labelAliases = [ordered]@{
        Application = @("Application", "Application Name", "App", "App Name")
        Environment = @("Environment", "Env")
        JobName = @("Job Name", "Job")
        FlowName = @("Flow Name", "Flow")
        Status = @("Status", "Execution Status")
        FinalStatus = @("Final Status", "Final Job Status")
        ErrorMessage = @(
            "Error Message",
            "ErrorMessage",
            "Failure Reason",
            "Exception Message",
            "Response Message"
        )
        ErrorDescription = @("Error Description", "ErrorDescription", "Description")
    }

    $normalized = [regex]::Replace($Body, "\r\n|\n|\r", "`n")
    foreach ($fieldName in $labelAliases.Keys) {
        foreach ($label in @($labelAliases[$fieldName])) {
            $escaped = [regex]::Escape([string]$label)
            $escaped = $escaped.Replace("\ ", "[ \t]+")
            $pattern = "(?im)^[ \t]*(?:[-*•][ \t]*)?(?:\*\*|__)?[ \t]*" +
                $escaped +
                "(?:\*\*|__)?[ \t]*(?:[:：＝=]|-[ \t]+)[ \t]*(?<value>[^\r\n]*)$"
            $match = [regex]::Match($normalized, $pattern)
            if ($match.Success) {
                $value = [string]$match.Groups["value"].Value
                $value = [regex]::Replace($value, "\s+", " ").Trim()
                $value = [regex]::Replace(
                    $value,
                    "\s*(?:\*\*|__|\*)\s*$",
                    ""
                ).Trim()
                if (-not [string]::IsNullOrWhiteSpace($value)) {
                    $fields[$fieldName] = $value
                    break
                }
            }
        }
    }

    $codeLabels = @(
        @{ Label = "HTTP Status Code"; Kind = "Http" },
        @{ Label = "HTTP Status"; Kind = "Http" },
        @{ Label = "Status Code"; Kind = "Http" },
        @{ Label = "Application Error Code"; Kind = "Application" },
        @{ Label = "Response Code"; Kind = "HttpOrApplication" },
        @{ Label = "Error Code"; Kind = "Generic" },
        @{ Label = "ErrorCode"; Kind = "Generic" }
    )
    foreach ($candidate in $codeLabels) {
        $escaped = [regex]::Escape([string]$candidate.Label).Replace(
            "\ ",
            "[ \t]+"
        )
        $pattern = "(?im)^[ \t]*(?:[-*•][ \t]*)?(?:\*\*|__)?[ \t]*" +
            $escaped +
            "(?:\*\*|__)?[ \t]*(?:[:：＝=]|-[ \t]+)[ \t]*(?<value>[^\r\n]*)$"
        $match = [regex]::Match($normalized, $pattern)
        if (-not $match.Success) {
            continue
        }

        $code = [regex]::Replace(
            [string]$match.Groups["value"].Value,
            "\s*(?:\*\*|__|\*)\s*$",
            ""
        ).Trim()
        $code = [regex]::Replace($code, "\s+", " ")
        if ([string]::IsNullOrWhiteSpace($code)) {
            continue
        }

        $fields.ErrorCode = $code
        $isHttpLabel = $candidate.Kind -eq "Http"
        $isApplicationLabel = $candidate.Kind -eq "Application"
        $isThreeDigitNumber = $code -match "^\d{3}$"
        $httpNumber = 0
        $isValidHttpStatus = (
            $isThreeDigitNumber -and
            [int]::TryParse(
                $code,
                [System.Globalization.NumberStyles]::None,
                [System.Globalization.CultureInfo]::InvariantCulture,
                [ref]$httpNumber
            ) -and
            $httpNumber -ge 100 -and
            $httpNumber -le 599
        )

        if ($isApplicationLabel) {
            $fields.ErrorCodeCategory = "Application-specific"
            $fields.ErrorCodeValidationStatus = "Application-specific code"
        }
        elseif ($isHttpLabel -and -not $isValidHttpStatus) {
            $fields.ErrorCodeCategory = "Invalid HTTP status code"
            $fields.ErrorCodeValidationStatus = "Invalid HTTP status code"
        }
        elseif ($isValidHttpStatus -and (
                $isHttpLabel -or
                $candidate.Kind -eq "Generic" -or
                $candidate.Kind -eq "HttpOrApplication"
            )) {
            $fields.HttpStatusCode = $code
            $fields.ErrorCodeCategory = if ($httpNumber -lt 400) {
                "Non-failure HTTP status"
            }
            elseif ($httpNumber -lt 500) {
                "Client Error"
            }
            else {
                "Server Error"
            }
            $fields.ErrorCodeValidationStatus = "Valid HTTP status code"
        }
        else {
            $fields.ErrorCodeCategory = "Application-specific"
            $fields.ErrorCodeValidationStatus = "Application-specific code"
        }
        break
    }

    return [PSCustomObject]$fields
}


function Get-OutlookEmailBody {

    param(
        [Parameter(Mandatory = $true)]
        $Email
    )

    $itemProperty = $Email.PSObject.Properties["OutlookItem"]
    if ($null -eq $itemProperty) {
        if ($null -eq $Email.PSObject.Properties["Body"]) {
            throw [System.IO.InvalidDataException]::new(
                "The selected email has no readable body source."
            )
        }


        return [string]$Email.Body
    }

    $bodyGetterProperty = $null
    $bodyFormatGetterProperty = $null
    $diagnosticStateProperty = $null
    if ($itemProperty.Value -is [System.Management.Automation.PSCustomObject]) {
        $bodyGetterProperty = $itemProperty.Value.PSObject.Properties[
            "DeferredBodyGetter"
        ]
        $bodyFormatGetterProperty = $itemProperty.Value.PSObject.Properties[
            "DeferredBodyFormatGetter"
        ]
        $diagnosticStateProperty = $itemProperty.Value.PSObject.Properties[
            "BodyReadDiagnosticState"
        ]
    }

    try {
        if ($null -ne $bodyGetterProperty) {
            $body = & $bodyGetterProperty.Value
        }
        else {
            $body = $itemProperty.Value.Body
        }
        if ($null -eq $body) {
            throw [System.IO.InvalidDataException]::new(
                "The selected Outlook email body is unavailable."
            )
        }
        $Email.Body = [string]$body
        if ($null -ne $bodyFormatGetterProperty) {
            $Email.BodyFormat = & $bodyFormatGetterProperty.Value
        }
        else {
            $Email.BodyFormat = $itemProperty.Value.BodyFormat
        }
        $Email.PSObject.Properties.Remove("OutlookItem")
        return [string]$Email.Body
    }
    catch {
        $diagnosticContext = "Selected Outlook email body retrieval"
        if ($null -ne $diagnosticStateProperty) {
            $diagnosticStage = [string]$diagnosticStateProperty.Value.Stage
            if (
                $diagnosticStage -in @(
                    "Fingerprint verification",
                    "Outlook Body property access",
                    "Outlook BodyFormat property access"
                )
            ) {
                $diagnosticContext = $diagnosticStage
            }
        }

        $bodyReadError = [System.IO.IOException]::new(
            "Unable to read the selected Outlook email body.",
            $_.Exception
        )
        $bodyReadError.Data["SafeDiagnosticContext"] = $diagnosticContext
        throw $bodyReadError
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

            if (-not $subject.StartsWith(
                    "[TEST]",
                    [System.StringComparison]::OrdinalIgnoreCase
                )) {
                continue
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
