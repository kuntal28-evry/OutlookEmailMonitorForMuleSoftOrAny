class MockOutlookItems {
    [System.Collections.ArrayList]$Values
    [int]$Count

    MockOutlookItems() {
        $this.Values = [System.Collections.ArrayList]::new()
        $this.Count = 0
    }

    [int] Add([object]$item) {
        $this.Count++
        return $this.Values.Add($item)
    }

    [object] Item([int]$index) {
        return $this.Values[$index - 1]
    }

    [void] Sort([string]$property, [bool]$descending) {
        $sortedItems = @(
            $this.Values |
                Sort-Object -Property ReceivedTime -Descending:$descending
        )
        $this.Values.Clear()
        foreach ($item in $sortedItems) {
            $this.Values.Add($item) | Out-Null
        }
    }
}

class MockPropertyAccessor {
    [string]$MessageId
    [bool]$ShouldFail

    MockPropertyAccessor([string]$messageId, [bool]$shouldFail) {
        $this.MessageId = $messageId
        $this.ShouldFail = $shouldFail
    }

    [object] GetProperty([string]$propertyTag) {
        if ($propertyTag -ne "http://schemas.microsoft.com/mapi/proptag/0x1035001F") {
            throw "Unexpected MAPI property tag."
        }

        if ($this.ShouldFail) {
            throw "InternetMessageId is unavailable."
        }

        return $this.MessageId
    }
}

Write-Host "`nStarting Email Reader Tests..." -ForegroundColor Cyan

$projectRoot = Split-Path -Parent $PSScriptRoot
. (Join-Path $projectRoot "src\email\emailReader.ps1")

$readerReceivedTime = [datetime]::SpecifyKind(
    [datetime]::new(2026, 12, 11, 21, 11, 10),
    [System.DateTimeKind]::Unspecified
)
$items = [MockOutlookItems]::new()
$items.Add([PSCustomObject]@{
    Class = 43
    EntryID = "entry-with-message-id"
    PropertyAccessor = [MockPropertyAccessor]::new(
        "<reader-test@example.test>",
        $false
    )
    SenderName = "Test Sender"
    SenderEmailAddress = "sender@example.test"
    Subject = "Test"
    ReceivedTime = $readerReceivedTime
    Body = "Test body"
    BodyFormat = 1
}) | Out-Null
$items.Add([PSCustomObject]@{
    Class = 43
    EntryID = "entry-without-message-id"
    PropertyAccessor = [MockPropertyAccessor]::new($null, $true)
    SenderName = "Test Sender"
    SenderEmailAddress = "sender@example.test"
    Subject = "Test"
    ReceivedTime = Get-Date
    Body = "Test body"
    BodyFormat = 1
}) | Out-Null

$inbox = [PSCustomObject]@{
    Items = $items
    StoreID = "test-store"
}

$emails = @(Get-OutlookEmails -Inbox $inbox -Limit 5)

if ($emails.Count -ne 2) {
    throw "Expected the reader to return both test emails."
}

if (
    $emails[0].InternetMessageId -ne "<reader-test@example.test>" -or
    $emails[0].StoreID -ne "test-store" -or
    $emails[0].EntryID -ne "entry-with-message-id"
) {
    throw "The reader did not return the expected email identifiers."
}

$firstReadEmail = $emails |
    Where-Object { $_.EntryID -eq "entry-with-message-id" } |
    Select-Object -First 1
if (
    $firstReadEmail.ReceivedTime -ne $readerReceivedTime -or
    $firstReadEmail.ReceivedTime.Kind -ne [System.DateTimeKind]::Unspecified
) {
    throw "The reader did not preserve the original Outlook ReceivedTime."
}

if (
    -not [string]::IsNullOrWhiteSpace($emails[1].InternetMessageId) -or
    $emails[1].StoreID -ne "test-store" -or
    $emails[1].EntryID -ne "entry-without-message-id"
) {
    throw "The reader did not preserve fallback identifiers after property failure."
}

Write-Host "[PASS] MAPI InternetMessageId retrieval and safe fallback" `
    -ForegroundColor Green

$batchItems = [MockOutlookItems]::new()
foreach ($emailData in @(
    @{
        EntryID = "middle"
        ReceivedTime = [datetime]"2025-01-02T00:00:00"
    },
    @{
        EntryID = "newest"
        ReceivedTime = [datetime]"2025-01-03T00:00:00"
    },
    @{
        EntryID = "oldest"
        ReceivedTime = [datetime]"2025-01-01T00:00:00"
    }
)) {
    $batchItems.Add([PSCustomObject]@{
        Class = 43
        EntryID = $emailData.EntryID
        PropertyAccessor = [MockPropertyAccessor]::new($null, $true)
        SenderName = "Test Sender"
        SenderEmailAddress = "sender@example.test"
        Subject = "Test"
        ReceivedTime = $emailData.ReceivedTime
        Body = "Test body"
        BodyFormat = 1
    }) | Out-Null
}

$batchInbox = [PSCustomObject]@{
    Items = $batchItems
    StoreID = "batch-test-store"
}
$batchContext = New-OutlookEmailBatchContext -Inbox $batchInbox
$firstBatch = Get-OutlookEmailBatch `
    -Context $batchContext `
    -Offset 0 `
    -Limit 2
$secondBatch = Get-OutlookEmailBatch `
    -Context $batchContext `
    -Offset $firstBatch.NextOffset `
    -Limit 2

if (
    $batchContext.SnapshotCount -ne 3 -or
    $firstBatch.Emails.Count -ne 2 -or
    $firstBatch.Emails[0].EntryID -ne "oldest" -or
    $firstBatch.Emails[1].EntryID -ne "middle" -or
    -not $firstBatch.HasMore -or
    $secondBatch.Emails.Count -ne 1 -or
    $secondBatch.Emails[0].EntryID -ne "newest" -or
    $secondBatch.HasMore
) {
    throw "Oldest-first batching or batch boundaries were incorrect."
}

$batchItems.Add([PSCustomObject]@{
    Class = 43
    EntryID = "arrived-after-snapshot"
    PropertyAccessor = [MockPropertyAccessor]::new($null, $true)
    SenderName = "Test Sender"
    SenderEmailAddress = "sender@example.test"
    Subject = "Test"
    ReceivedTime = [datetime]"2025-01-04T00:00:00"
    Body = "Test body"
    BodyFormat = 1
}) | Out-Null
$snapshotFinalBatch = Get-OutlookEmailBatch `
    -Context $batchContext `
    -Offset $secondBatch.NextOffset `
    -Limit 2

if (
    $snapshotFinalBatch.Emails.Count -ne 0 -or
    $snapshotFinalBatch.HasMore -or
    $batchContext.SnapshotCount -ne 3
) {
    throw "An email arriving after snapshot creation entered the active scan."
}
$passed = 2
Write-Host "[PASS] Oldest-first bounded batches exclude post-snapshot arrivals" `
    -ForegroundColor Green
Write-Host "`nEmail Reader tests passed: $passed" -ForegroundColor Green
