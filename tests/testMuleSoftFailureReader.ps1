$ErrorActionPreference = "Stop"
$projectRoot = Split-Path -Parent $PSScriptRoot
. (Join-Path $projectRoot "src\engine\deduplication.ps1")
. (Join-Path $projectRoot "src\email\muleSoftEmailEvaluator.ps1")
. (Join-Path $projectRoot "src\email\emailReader.ps1")

$script:passed = 0
$script:bodyReads = @{}

function Assert-MuleSoftFailureReaderTest {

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


function New-MockMailItem {

    param(
        [string]$Subject,
        [datetimeoffset]$ReceivedTime,
        [string]$EntryId,
        [string]$InternetMessageId,
        [string]$Body,
        [switch]$BodyReadFails
    )

    $item = [PSCustomObject]@{
        Class = 43
        ReceivedTime = $ReceivedTime
        Subject = $Subject
        EntryID = $EntryId
        PropertyAccessor = $null
        BodyReadFails = [bool]$BodyReadFails
        SyntheticBody = $Body
    }
    $propertyAccessor = [PSCustomObject]@{
        InternetMessageId = $InternetMessageId
    }
    $propertyAccessor |
        Add-Member `
            -MemberType ScriptMethod `
            -Name GetProperty `
            -Value {
                param($PropertyName)
                return $this.InternetMessageId
            }
    $item.PropertyAccessor = $propertyAccessor
    $item |
        Add-Member `
            -MemberType ScriptProperty `
            -Name Body `
            -Value {
                if (-not $script:bodyReads.ContainsKey($this.EntryID)) {
                    $script:bodyReads[$this.EntryID] = 0
                }
                $script:bodyReads[$this.EntryID]++
                if ($this.BodyReadFails) {
                    throw "Synthetic body access failure."
                }
                return $this.SyntheticBody
            }
    return $item
}


$now = [datetimeoffset]::Parse(
    "2026-12-12T15:00:00+05:30",
    [System.Globalization.CultureInfo]::InvariantCulture
)
$cutoff = $now.AddDays(-7)
$oldCandidate = New-MockMailItem `
    -Subject "MuleSoft Application Alert (old-app)" `
    -ReceivedTime $cutoff.AddSeconds(-1) `
    -EntryId "old-item" `
    -InternetMessageId "<old@example.test>" `
    -Body "Error Code: 500"
$unrelated = New-MockMailItem `
    -Subject "General Inbox message" `
    -ReceivedTime $now.AddHours(-2) `
    -EntryId "unrelated-item" `
    -InternetMessageId "<unrelated@example.test>" `
    -Body "Do not read this body." `
    -BodyReadFails
$nonTestMuleSoftCandidate = New-MockMailItem `
    -Subject "MuleSoft Application Alert (non-test)" `
    -ReceivedTime $now.AddHours(-1) `
    -EntryId "non-test-mulesoft-item" `
    -InternetMessageId "<non-test-mulesoft@example.test>" `
    -Body "Do not read this non-test body." `
    -BodyReadFails
$recentCandidate = New-MockMailItem `
    -Subject "[TEST] MuleSoft Application Alert (recent-app)" `
    -ReceivedTime $cutoff `
    -EntryId "recent-item" `
    -InternetMessageId "<recent@example.test>" `
    -Body "Error Code: 500"
$newestCandidate = New-MockMailItem `
    -Subject "[TEST] MuleSoft Application Alert (newest-app)" `
    -ReceivedTime $now.AddMinutes(-1) `
    -EntryId "newest-item" `
    -InternetMessageId "<newest@example.test>" `
    -Body "Error Code: 400"

$items = [PSCustomObject]@{
    ItemList = @(
        $oldCandidate,
        $unrelated,
        $nonTestMuleSoftCandidate,
        $recentCandidate,
        $newestCandidate
    )
}
$items |
    Add-Member `
        -MemberType ScriptProperty `
        -Name Count `
        -Value { return $this.ItemList.Count }
$items |
    Add-Member `
        -MemberType ScriptMethod `
        -Name Sort `
        -Value {
            param($Property, $Descending)
            $this.ItemList = @(
                $this.ItemList |
                    Sort-Object ReceivedTime -Descending
            )
        }
$items |
    Add-Member `
        -MemberType ScriptMethod `
        -Name Item `
        -Value {
            param([int]$Index)
            return $this.ItemList[$Index - 1]
        }
$inbox = [PSCustomObject]@{
    Items = $items
    StoreID = "synthetic-store-id"
}
$configuration = Get-MuleSoftEmailConfiguration `
    -ConfigurationPath (Join-Path $projectRoot "config\muleSoftEmailEvaluation.json")

$scan = Get-OutlookRecentMuleSoftEmails `
    -Inbox $inbox `
    -Since $cutoff `
    -Until $now `
    -Configuration $configuration

Assert-MuleSoftFailureReaderTest `
    -Condition (
        $scan.ReadErrors -eq 0 -and
        $scan.Emails.Count -eq 2 -and
        $scan.Emails[0].EntryID -eq "newest-item" -and
        $scan.Emails[1].EntryID -eq "recent-item"
    ) `
    -Name "Metadata-first scan includes candidates through the exact 7-day boundary"
Assert-MuleSoftFailureReaderTest `
    -Condition (
        $script:bodyReads["newest-item"] -eq 1 -and
        $script:bodyReads["recent-item"] -eq 1 -and
        -not $script:bodyReads.ContainsKey("unrelated-item") -and
        -not $script:bodyReads.ContainsKey("non-test-mulesoft-item") -and
        -not $script:bodyReads.ContainsKey("old-item")
    ) `
    -Name "Bodies are read only for in-window MuleSoft candidates"
Assert-MuleSoftFailureReaderTest `
    -Condition (
        $scan.Emails[0].StoreID -eq "synthetic-store-id" -and
        $scan.Emails[0].InternetMessageId -eq "<newest@example.test>" -and
        $scan.Emails[0].ReceivedTime.ToString("o").EndsWith("+05:30")
    ) `
    -Name "Candidate identifiers and received-time offset are retained"
Assert-MuleSoftFailureReaderTest `
    -Condition (
        (Get-EmailIdentifierFingerprint -Identifier (
            Get-EmailProcessingIdentifier -Email $scan.Emails[0]
        )) -match "^[A-F0-9]{64}$"
    ) `
    -Name "Candidate identity uses the shared stable fingerprint helper"

Write-Host ("MuleSoft failure reader tests: {0}/{1} passed." -f
    $script:passed,
    4)
