Write-Host "`nStarting Email Flagging Tests..." -ForegroundColor Cyan

$projectRoot = Split-Path -Parent $PSScriptRoot
. (Join-Path $projectRoot "src\actions\flagEmail.ps1")

$passed = 0
$failed = 0

function Test-Result {
    param(
        [string]$Name,
        [bool]$Condition
    )

    if ($Condition) {
        Write-Host "[PASS] $Name" -ForegroundColor Green
        $script:passed++
    }
    else {
        Write-Host "[FAIL] $Name" -ForegroundColor Red
        $script:failed++
    }
}

Reset-EmailFlagPreviewCache

$failureEmail = [PSCustomObject]@{
    InternetMessageId = "<failure-test@example.test>"
    StoreID = "mock-store"
    EntryID = "mock-entry-failure"
}

$failureClassification = [PSCustomObject]@{
    Status = "FAILURE"
}

$failurePreview = Get-EmailFlagPreview `
    -Email $failureEmail `
    -Classification $failureClassification

Test-Result `
    -Name "FAILURE is preview eligible" `
    -Condition (
        $failurePreview.Status -eq "PREVIEW" -and
        $failurePreview.Modified -eq $false
    )

$duplicatePreview = Get-EmailFlagPreview `
    -Email $failureEmail `
    -Classification $failureClassification

Test-Result `
    -Name "Duplicate preview is prevented" `
    -Condition ($duplicatePreview.Status -eq "DUPLICATE_PREVIEW")

foreach ($status in @("SUCCESS", "UNKNOWN")) {
    $classification = [PSCustomObject]@{
        Status = $status
    }

    $preview = Get-EmailFlagPreview `
        -Email $failureEmail `
        -Classification $classification

    Test-Result `
        -Name "$status is excluded from flagging" `
        -Condition (
            $preview.Status -eq "NOT_ELIGIBLE" -and
            $preview.Modified -eq $false
        )
}

$missingIdentifiers = [PSCustomObject]@{
    InternetMessageId = "<missing-test@example.test>"
    StoreID = ""
    EntryID = ""
}

$missingRejected = $false
try {
    Get-EmailFlagPreview `
        -Email $missingIdentifiers `
        -Classification $failureClassification |
        Out-Null
}
catch [System.ArgumentException] {
    $missingRejected = $true
}

Test-Result `
    -Name "Missing identifiers are rejected safely" `
    -Condition $missingRejected

$mockSaveCount = 0
$mockMailItem = [PSCustomObject]@{
    FlagStatus = 0
    Save = {
        $script:mockSaveCount++
    }
}

# Preview mode must remain read-only and never invoke Save.
Reset-EmailFlagPreviewCache
$previewWithNamespace = Set-OutlookEmailFlag `
    -Email $failureEmail `
    -Classification $failureClassification `
    -Namespace ([PSCustomObject]@{})

Test-Result `
    -Name "Preview mode is the default and does not modify Outlook" `
    -Condition (
        $previewWithNamespace.Status -eq "PREVIEW" -and
        $previewWithNamespace.Modified -eq $false
    )

$lookupNamespace = [PSCustomObject]@{
    GetItemFromID = {
        throw "Synthetic Outlook lookup failure."
    }
}

# Use a script method wrapper because COM namespaces are mocked through properties.
$lookupNamespace = New-Object -TypeName PSObject
$lookupNamespace | Add-Member -MemberType ScriptMethod -Name GetItemFromID -Value {
    param($EntryId, $StoreId)
    throw "Synthetic Outlook lookup failure."
}

Reset-EmailFlagPreviewCache
$lookupFailure = Set-OutlookEmailFlag `
    -Email ([PSCustomObject]@{
        InternetMessageId = "<lookup-test@example.test>"
        StoreID = "mock-store"
        EntryID = "mock-entry-lookup"
    }) `
    -Classification $failureClassification `
    -Namespace $lookupNamespace `
    -Apply

Test-Result `
    -Name "Outlook lookup failures are handled safely" `
    -Condition (
        $lookupFailure.Status -eq "LOOKUP_FAILED" -and
        $lookupFailure.Modified -eq $false
    )

Reset-EmailFlagPreviewCache
$mockNamespace = New-Object -TypeName PSObject
$mockNamespace | Add-Member -MemberType ScriptMethod -Name GetItemFromID -Value {
    param($EntryId, $StoreId)
    $mail = New-Object -TypeName PSObject
    $mail | Add-Member -MemberType NoteProperty -Name FlagStatus -Value 0
    $mail | Add-Member -MemberType ScriptMethod -Name Save -Value {
        $script:mockSaveCount++
    }
    return $mail
}

$actualPreview = Set-OutlookEmailFlag `
    -Email $failureEmail `
    -Classification $failureClassification `
    -Namespace $mockNamespace

Test-Result `
    -Name "No Namespace lookup occurs in preview mode" `
    -Condition (
        $actualPreview.Status -eq "PREVIEW" -and
        $mockSaveCount -eq 0
    )

Write-Host "`n--------------------------------"
Write-Host "EMAIL FLAGGING TEST SUMMARY"
Write-Host "--------------------------------"
Write-Host "Total tests : $($passed + $failed)"
Write-Host "Passed      : $passed"
Write-Host "Failed      : $failed"

if ($failed -gt 0) {
    throw "Email flagging tests failed."
}
