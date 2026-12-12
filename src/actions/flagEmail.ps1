$script:EmailFlagPreviewCache = @{}


function Reset-EmailFlagPreviewCache {
    $script:EmailFlagPreviewCache = @{}
}


function Test-ShouldFlagEmail {

    param(
        [Parameter(Mandatory = $true)]
        $Classification
    )

    return (
        [string]$Classification.Status -ieq "FAILURE"
    )
}


function Get-EmailFlagIdentifier {

    param(
        [Parameter(Mandatory = $true)]
        $Email
    )

    $storeId = [string]$Email.StoreID
    $entryId = [string]$Email.EntryID

    if (
        [string]::IsNullOrWhiteSpace($storeId) -or
        [string]::IsNullOrWhiteSpace($entryId)
    ) {
        throw [System.ArgumentException]::new(
            "Email flagging requires StoreID and EntryID identifiers."
        )
    }

    $internetMessageId = [string]$Email.InternetMessageId
    if (-not [string]::IsNullOrWhiteSpace($internetMessageId)) {
        return "InternetMessageId:$($internetMessageId.Trim())"
    }

    return "StoreID:$($storeId.Trim())|EntryID:$($entryId.Trim())"
}


function Get-EmailFlagPreview {

    param(
        [Parameter(Mandatory = $true)]
        $Email,

        [Parameter(Mandatory = $true)]
        $Classification
    )

    if (-not (Test-ShouldFlagEmail -Classification $Classification)) {
        return [PSCustomObject]@{
            Status = "NOT_ELIGIBLE"
            Identifier = $null
            Modified = $false
        }
    }

    $identifier = Get-EmailFlagIdentifier -Email $Email

    if ($script:EmailFlagPreviewCache.ContainsKey($identifier)) {
        return [PSCustomObject]@{
            Status = "DUPLICATE_PREVIEW"
            Identifier = $identifier
            Modified = $false
        }
    }

    $script:EmailFlagPreviewCache[$identifier] = $true

    return [PSCustomObject]@{
        Status = "PREVIEW"
        Identifier = $identifier
        Modified = $false
    }
}


function Set-OutlookEmailFlag {

    param(
        [Parameter(Mandatory = $true)]
        $Email,

        [Parameter(Mandatory = $true)]
        $Classification,

        $Namespace,

        [switch]$Apply
    )

    if (-not $Apply) {
        return Get-EmailFlagPreview `
            -Email $Email `
            -Classification $Classification
    }

    if (-not (Test-ShouldFlagEmail -Classification $Classification)) {
        return [PSCustomObject]@{
            Status = "NOT_ELIGIBLE"
            Identifier = $null
            Modified = $false
        }
    }

    $storeId = [string]$Email.StoreID
    $entryId = [string]$Email.EntryID

    if (
        [string]::IsNullOrWhiteSpace($storeId) -or
        [string]::IsNullOrWhiteSpace($entryId)
    ) {
        throw [System.ArgumentException]::new(
            "Email flagging requires StoreID and EntryID identifiers."
        )
    }

    $identifier = Get-EmailFlagIdentifier -Email $Email
    if ($script:EmailFlagPreviewCache.ContainsKey($identifier)) {
        return [PSCustomObject]@{
            Status = "DUPLICATE_PREVIEW"
            Identifier = $identifier
            Modified = $false
        }
    }

    try {
        $mailItem = $Namespace.GetItemFromID($entryId, $storeId)
        if ($null -eq $mailItem) {
            throw [System.IO.IOException]::new(
                "Outlook lookup did not return the requested email."
            )
        }

        $mailItem.FlagStatus = 2
        $mailItem.Save()
    }
    catch {
        return [PSCustomObject]@{
            Status = "LOOKUP_FAILED"
            Identifier = $identifier
            Modified = $false
        }
    }

    $script:EmailFlagPreviewCache[$identifier] = $true

    return [PSCustomObject]@{
        Status = "FLAGGED"
        Identifier = $identifier
        Modified = $true
    }
}


function Invoke-EmailFlagging {

    param(
        [Parameter(Mandatory = $true)]
        $Email,

        [Parameter(Mandatory = $true)]
        $Classification,

        $Namespace,

        [switch]$Apply
    )

    return Set-OutlookEmailFlag `
        -Email $Email `
        -Classification $Classification `
        -Namespace $Namespace `
        -Apply:$Apply
}
